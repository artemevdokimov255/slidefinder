"""Index (or update the index of) all PowerPoint decks in the configured folders.

    python -m slidefinder.indexer                 full update (new/changed/deleted decks + captions)
    python -m slidefinder.indexer --captions-only just collect/submit Claude captions
"""
import json
import logging
import os
import shutil
import sys
import tempfile
import time

from PIL import Image

from . import captions, config, db, embed, extract, render

log = logging.getLogger("slidefinder")

if sys.stdout is None or sys.stderr is None:  # running under pythonw.exe (no console)
    sys.stdout = sys.stderr = open(os.devnull, "w")
EXTS = (".pptx", ".pptm")


# ---------- lock & status ----------

class Lock:
    def __init__(self, path):
        self.path, self.f = path, None

    def acquire(self):
        os.makedirs(os.path.dirname(self.path), exist_ok=True)
        self.f = open(self.path, "a+")
        try:
            if config.IS_WINDOWS:
                import msvcrt
                self.f.seek(0)
                msvcrt.locking(self.f.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl
                fcntl.flock(self.f, fcntl.LOCK_EX | fcntl.LOCK_NB)
            return True
        except OSError:
            self.f.close()
            self.f = None
            return False

    def release(self):
        if self.f:
            self.f.close()
            self.f = None


def is_running():
    lk = Lock(config.LOCK_PATH)
    if lk.acquire():
        lk.release()
        return False
    return True


_status = {}


def status(**kw):
    _status.update(kw)
    _status["updated"] = time.time()
    tmp = config.STATUS_PATH + ".tmp"
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(_status, f)
        os.replace(tmp, config.STATUS_PATH)
    except OSError:
        pass


# ---------- scanning ----------

ALWAYS_SKIP = ["\\windows\\", "\\program files", "\\programdata\\", "\\appdata\\", "\\$recycle.bin",
               "\\onedrivetemp\\", "\\system volume information", "\\$windows.", "\\recovery\\"]


def scan(cfg):
    excl = [e.lower() for e in cfg.get("exclude", []) if e] + ALWAYS_SKIP
    found = {}
    for root in cfg["folders"]:
        if not os.path.isdir(root):
            log.warning("Folder not found: %s", root)
            continue
        for dirpath, dirnames, files in os.walk(root):
            dirnames[:] = [d for d in dirnames if not d.startswith(".")
                           and not any(e in (os.path.join(dirpath, d) + os.sep).lower() for e in excl)]
            for fn in files:
                if fn.startswith("~$") or not fn.lower().endswith(EXTS):
                    continue
                p = os.path.join(dirpath, fn)
                if any(e in p.lower() for e in excl):
                    continue
                try:
                    st = os.stat(p)
                except OSError:
                    continue
                found[p] = (st.st_mtime, st.st_size)
    return found


def remove_deck(con, deck_id):
    for r in con.execute("SELECT id FROM slides WHERE deck_id=?", (deck_id,)).fetchall():
        con.execute("DELETE FROM slides_fts WHERE rowid=?", (r["id"],))
    con.execute("DELETE FROM slides WHERE deck_id=?", (deck_id,))
    con.execute("DELETE FROM decks WHERE id=?", (deck_id,))
    for d in (config.IMG_DIR, config.THUMB_DIR):
        shutil.rmtree(os.path.join(d, str(deck_id)), ignore_errors=True)


# ---------- one deck ----------

def process_deck(con, cfg, renderer, path, mtime, size, label=""):
    row = con.execute("SELECT id FROM decks WHERE path=?", (path,)).fetchone()
    if row:
        deck_id = row["id"]
        for r in con.execute("SELECT id FROM slides WHERE deck_id=?", (deck_id,)).fetchall():
            con.execute("DELETE FROM slides_fts WHERE rowid=?", (r["id"],))
        con.execute("DELETE FROM slides WHERE deck_id=?", (deck_id,))
    else:
        cur = con.execute("INSERT INTO decks(path) VALUES(?)", (path,))
        deck_id = cur.lastrowid

    texts = extract.pptx_text(path)
    imgs = {}
    tmp = tempfile.mkdtemp(prefix="sf_r_")
    try:
        if renderer is not None:
            try:
                for num, hidden, p in renderer.render(path, tmp, cfg["render_width"]):
                    imgs[num] = (hidden, p)
            except Exception as e:
                log.warning("Render failed for %s: %s", path, e)
        if imgs and len(imgs) != len(texts):
            log.warning("Slide count mismatch in %s (text %d, images %d)", path, len(texts), len(imgs))

        img_dir = os.path.join(config.IMG_DIR, str(deck_id))
        th_dir = os.path.join(config.THUMB_DIR, str(deck_id))
        shutil.rmtree(img_dir, ignore_errors=True)
        shutil.rmtree(th_dir, ignore_errors=True)
        os.makedirs(img_dir, exist_ok=True)
        os.makedirs(th_dir, exist_ok=True)

        n = max(len(texts), len(imgs))
        tmap = {t[0]: t for t in texts}
        for num in range(1, n + 1):
            _, t_hidden, title, body, visual = tmap.get(num, (num, False, "", "", True))
            status(deck=f"{label}{os.path.basename(path)} (slide {num}/{n})")
            hidden = t_hidden
            img_p = th_p = None
            key = None
            if num in imgs:
                r_hidden, src = imgs[num]
                if r_hidden is not None:
                    hidden = r_hidden
                im = Image.open(src).convert("RGB")
                img_p = os.path.join(img_dir, f"{num}.jpg")
                th_p = os.path.join(th_dir, f"{num}.jpg")
                im.save(img_p, "JPEG", quality=85)
                th = im.copy()
                th.thumbnail((cfg["thumb_width"], cfg["thumb_width"]))
                th.save(th_p, "JPEG", quality=80)
                key = extract.content_key(im, (title or "") + " " + (body or ""))
            else:
                import hashlib
                key = "t" + hashlib.sha1(((title or "") + "|" + (body or "")).encode("utf-8")).hexdigest()[:39]

            con.execute("INSERT OR IGNORE INTO cache(key) VALUES(?)", (key,))
            if not visual or not img_p:
                # plain text slide: its text is already read directly, no OCR needed
                con.execute("UPDATE cache SET ocr='' WHERE key=? AND ocr IS NULL", (key,))
            cur = con.execute(
                "INSERT INTO slides(deck_id,num,hidden,title,body,key,img,thumb,visual) VALUES(?,?,?,?,?,?,?,?,?)",
                (deck_id, num, int(bool(hidden)), title, body, key, img_p, th_p, int(bool(visual))))
            db.refresh_fts(con, cur.lastrowid)

        if renderer is not None and n and not imgs:
            # text got indexed but no pictures: keep it searchable, retry rendering next run (max 3 tries)
            con.execute("UPDATE decks SET mtime=?, size=?, n_slides=?, status='noimg', error=?, "
                        "attempts=COALESCE(attempts,0)+1, indexed_at=? WHERE id=?",
                        (mtime, size, n, "slides could not be rendered", time.time(), deck_id))
        else:
            con.execute("UPDATE decks SET mtime=?, size=?, n_slides=?, status='ok', error=NULL, attempts=0, "
                        "indexed_at=? WHERE id=?", (mtime, size, n, time.time(), deck_id))
        con.commit()
        return n
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


# ---------- OCR (slowest step, done last and resumable) ----------

def run_ocr(con):
    rows = con.execute("""SELECT c.key, MIN(s.img) AS img FROM cache c JOIN slides s ON s.key=c.key
                          WHERE c.ocr IS NULL AND s.img IS NOT NULL GROUP BY c.key""").fetchall()
    t0 = time.time()
    last_collect = time.time()
    for i, r in enumerate(rows):
        if time.time() - last_collect > 15 * 60:
            # OCR can run for hours: keep pulling in finished Claude descriptions meanwhile
            last_collect = time.time()
            try:
                got = captions.collect(con)
                if got:
                    log.info("Collected %d captions", got)
                    refresh_caption_fts(con)
                    db.bump_version(con)
            except Exception:
                log.exception("Caption collection failed")
        eta = ""
        if i >= 5:
            left = (time.time() - t0) / i * (len(rows) - i)
            eta = f" (about {int(left // 3600)} h {int(left % 3600 // 60)} min left)"
        status(phase="Reading text inside pictures", done=i, total=len(rows), deck=eta.strip() or None)
        con.execute("UPDATE cache SET ocr=? WHERE key=?", (extract.ocr_image(r["img"]), r["key"]))
        for s in con.execute("SELECT id FROM slides WHERE key=?", (r["key"],)).fetchall():
            db.refresh_fts(con, s["id"])
        con.commit()
        if (i + 1) % 50 == 0:
            db.bump_version(con)
    db.bump_version(con)


# ---------- embeddings ----------

def update_embeddings(con):
    # CLIP image vectors per content key
    rows = con.execute("""SELECT c.key, MIN(s.img) AS img FROM cache c JOIN slides s ON s.key=c.key
                          WHERE c.clip IS NULL AND s.img IS NOT NULL GROUP BY c.key""").fetchall()
    for i in range(0, len(rows), 64):
        part = rows[i:i + 64]
        vecs = embed.clip_images([r["img"] for r in part])
        if vecs is None:
            break
        con.executemany("UPDATE cache SET clip=? WHERE key=?",
                        [(embed.to_blob(v), r["key"]) for v, r in zip(vecs, part)])
        con.commit()
        status(phase="Image embeddings", done=min(i + 64, len(rows)), total=len(rows))

    # Semantic text vectors per slide (text + OCR + caption)
    rows = con.execute("""SELECT s.id, s.title, s.body, s.sem_src, c.ocr, c.caption FROM slides s
                          LEFT JOIN cache c ON c.key=s.key""").fetchall()
    import hashlib
    need = []
    for r in rows:
        doc = " ".join(x for x in (r["title"], r["caption"], r["body"], r["ocr"]) if x)[:2000]
        h = hashlib.sha1(doc.encode("utf-8")).hexdigest()
        if doc and r["sem_src"] != h:
            need.append((r["id"], doc, h))
    for i in range(0, len(need), 128):
        part = need[i:i + 128]
        vecs = embed.sem_docs([d for _, d, _ in part])
        if vecs is None:
            break
        con.executemany("UPDATE slides SET sem=?, sem_src=? WHERE id=?",
                        [(embed.to_blob(v), h, sid) for v, (sid, _, h) in zip(vecs, part)])
        con.commit()
        status(phase="Text embeddings", done=min(i + 128, len(need)), total=len(need))


def refresh_caption_fts(con):
    rows = con.execute("""SELECT s.id FROM slides s JOIN cache c ON c.key=s.key
                          WHERE c.caption IS NOT NULL AND s.id NOT IN
                          (SELECT rowid FROM slides_fts WHERE caption != '')""").fetchall()
    for r in rows:
        db.refresh_fts(con, r["id"])
    con.commit()
    return len(rows)


# ---------- main ----------

def run(captions_only=False):
    os.makedirs(config.LOG_DIR, exist_ok=True)
    logging.basicConfig(
        level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s",
        handlers=[logging.FileHandler(os.path.join(config.LOG_DIR, "indexer.log"), encoding="utf-8"),
                  logging.StreamHandler(sys.stdout)])
    lock = Lock(config.LOCK_PATH)
    if not lock.acquire():
        print("Indexer already running.")
        return
    try:
        cfg = config.load()
        con = db.connect()
        status(running=True, started=time.time(), phase="Starting", done=0, total=0, error=None)

        if not con.execute("SELECT 1 FROM meta WHERE k='mig_noimg'").fetchone():
            # one-time repair: decks indexed while PowerPoint was unavailable get re-rendered
            n = con.execute("""UPDATE decks SET status='noimg', attempts=0 WHERE status='ok' AND n_slides>0
                               AND NOT EXISTS (SELECT 1 FROM slides s WHERE s.deck_id=decks.id
                                               AND s.img IS NOT NULL)""").rowcount
            con.execute("INSERT INTO meta(k,v) VALUES('mig_noimg','1')")
            con.commit()
            log.info("Marked %d decks without slide images for re-rendering", n)

        if not captions_only:
            found = scan(cfg)
            known = {r["path"]: r for r in con.execute("SELECT * FROM decks").fetchall()}
            for p, r in known.items():
                if p not in found:
                    log.info("Removed: %s", p)
                    remove_deck(con, r["id"])
            con.commit()
            def needs(p):
                m, s = found[p]
                k = known.get(p)
                if k is None:
                    return True
                if abs((k["mtime"] or 0) - m) > 1 or k["size"] != s:
                    return True
                return k["status"] != "ok" and (k["attempts"] or 0) < 3

            todo = [p for p in found if needs(p)]
            todo.sort(key=lambda p: -found[p][0])  # newest first
            log.info("%d decks found, %d to (re)index", len(found), len(todo))
            renderer = render.get_renderer() if todo else None
            try:
                for i, p in enumerate(todo):
                    status(phase="Reading decks", done=i, total=len(todo), deck=os.path.basename(p))
                    try:
                        n = process_deck(con, cfg, renderer, p, *found[p])
                        db.bump_version(con)
                        log.info("[%d/%d] %s: %d slides", i + 1, len(todo), p, n)
                    except Exception as e:
                        con.rollback()
                        log.exception("Failed: %s", p)
                        con.execute("INSERT OR IGNORE INTO decks(path) VALUES(?)", (p,))
                        con.execute("UPDATE decks SET status='failed', error=?, attempts=COALESCE(attempts,0)+1, "
                                    "mtime=?, size=? WHERE path=?", (str(e)[:500], found[p][0], found[p][1], p))
                        con.commit()
            finally:
                if renderer:
                    renderer.close()
            db.bump_version(con)

        status(phase="Claude captions", done=0, total=0, deck=None)
        try:
            got = captions.collect(con)
            if got:
                log.info("Collected %d captions", got)
            sent = captions.submit(con, cfg, progress=lambda d, t: status(phase="Claude captions", done=d, total=t))
            if sent:
                log.info("Sent %d slides for captioning", sent)
        except Exception as e:
            log.exception("Caption step failed")
            status(error=f"Captions: {e}")
        refresh_caption_fts(con)

        status(phase="Embeddings", done=0, total=0, deck=None)
        update_embeddings(con)
        db.bump_version(con)
        if not captions_only:
            run_ocr(con)
            status(phase="Embeddings", done=0, total=0, deck=None)
            update_embeddings(con)
            db.bump_version(con)
        status(running=False, finished=time.time(), phase="Idle", done=0, total=0, deck=None)
        log.info("Done.")
    except Exception as e:
        log.exception("Indexer crashed")
        status(running=False, finished=time.time(), phase="Error", error=str(e))
    finally:
        lock.release()


if __name__ == "__main__":
    run(captions_only="--captions-only" in sys.argv)
