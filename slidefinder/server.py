"""Local web server for the SlideFinder window (listens on 127.0.0.1 only)."""
import json
import logging
import os
import subprocess
import sys
import threading
import time

from flask import Flask, abort, jsonify, request, send_file, send_from_directory

from . import REPO, __version__, config, db, indexer, search

log = logging.getLogger("slidefinder")

if sys.stdout is None or sys.stderr is None:  # running under pythonw.exe (no console)
    sys.stdout = sys.stderr = open(os.devnull, "w")
HERE = os.path.dirname(os.path.abspath(__file__))
app = Flask(__name__, static_folder=None)
_con = None
_con_lock = threading.Lock()


def con():
    global _con
    if _con is None:
        _con = db.connect()
    return _con


def _python_cmd():
    exe = sys.executable
    if config.IS_WINDOWS and exe.lower().endswith("python.exe"):
        w = exe[:-10] + "pythonw.exe"
        if os.path.exists(w):
            exe = w
    return exe


def spawn_indexer(captions_only=False):
    if indexer.is_running():
        return False
    args = [_python_cmd(), "-m", "slidefinder.indexer"] + (["--captions-only"] if captions_only else [])
    kw = {"cwd": os.path.dirname(HERE)}
    if config.IS_WINDOWS:
        kw["creationflags"] = 0x08000000  # CREATE_NO_WINDOW
    subprocess.Popen(args, **kw)
    return True


# ---------- pages ----------

@app.get("/")
def index():
    return send_from_directory(os.path.join(HERE, "static"), "index.html")


@app.get("/api/ping")
def ping():
    return "slidefinder"


@app.get("/api/search")
def api_search():
    q = request.args.get("q", "")
    with _con_lock:
        res = search.search(con(), q, path_filter=request.args.get("path", ""),
                            limit=int(request.args.get("limit", 60)),
                            dedupe=request.args.get("dedupe", "1") == "1",
                            include_hidden=request.args.get("hidden", "1") == "1")
    return jsonify(res)


@app.get("/api/slide/<int:sid>")
def api_slide(sid):
    with _con_lock:
        d = search.slide_detail(con(), sid)
    if not d:
        abort(404)
    return jsonify(d)


@app.get("/img/<int:sid>")
def img(sid):
    with _con_lock:
        r = con().execute("SELECT img, thumb FROM slides WHERE id=?", (sid,)).fetchone()
    p = r and (r["thumb"] if request.args.get("size") == "thumb" else r["img"])
    if not p or not os.path.exists(p):
        return send_from_directory(os.path.join(HERE, "static"), "noimage.svg")
    resp = send_file(p, mimetype="image/jpeg")
    resp.headers["Cache-Control"] = "max-age=600"
    return resp


def _slide_path(sid):
    with _con_lock:
        r = con().execute("SELECT s.num, d.path FROM slides s JOIN decks d ON d.id=s.deck_id WHERE s.id=?",
                          (sid,)).fetchone()
    if not r:
        abort(404)
    return r["path"], r["num"]


def _same(a, b):
    return os.path.normcase(os.path.abspath(a)) == os.path.normcase(os.path.abspath(b))


@app.post("/api/open/<int:sid>")
def api_open(sid):
    path, num = _slide_path(sid)
    if not config.IS_WINDOWS:
        return jsonify(ok=False, error="Opening in PowerPoint only works on Windows")
    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        ppt = win32com.client.Dispatch("PowerPoint.Application")
        ppt.Visible = True
        pres = None
        for i in range(1, ppt.Presentations.Count + 1):
            p = ppt.Presentations(i)
            try:
                if _same(p.FullName, path):
                    pres = p
                    break
            except Exception:
                pass
        if pres is None:
            pres = ppt.Presentations.Open(path)
        win = pres.Windows(1)
        win.Activate()
        win.View.GotoSlide(num)
        try:
            ppt.Activate()
        except Exception:
            pass
        return jsonify(ok=True)
    except Exception as e:
        log.exception("open failed")
        try:
            os.startfile(path)
            return jsonify(ok=True, note="Opened the deck (couldn't jump to the slide).")
        except Exception:
            return jsonify(ok=False, error=str(e))


@app.post("/api/insert/<int:sid>")
def api_insert(sid):
    """Insert this slide into the deck you're currently editing, after the current slide."""
    path, num = _slide_path(sid)
    if not config.IS_WINDOWS:
        return jsonify(ok=False, error="Only works on Windows")
    try:
        import pythoncom
        import win32com.client
        pythoncom.CoInitialize()
        ppt = win32com.client.Dispatch("PowerPoint.Application")
        if ppt.Presentations.Count == 0:
            return jsonify(ok=False, error="Open the deck you want to add it to in PowerPoint first.")
        win = ppt.ActiveWindow
        pres = win.Presentation
        if _same(pres.FullName, path):
            return jsonify(ok=False, error="That slide is from the deck you're editing.")
        try:
            idx = win.View.Slide.SlideIndex
        except Exception:
            idx = pres.Slides.Count
        pres.Slides.InsertFromFile(path, idx, num, num)
        return jsonify(ok=True, note=f"Inserted into {pres.Name} after slide {idx}.")
    except Exception as e:
        log.exception("insert failed")
        return jsonify(ok=False, error=str(e))


@app.post("/api/reveal/<int:sid>")
def api_reveal(sid):
    path, _ = _slide_path(sid)
    if config.IS_WINDOWS:
        subprocess.Popen(f'explorer /select,"{path}"')
        return jsonify(ok=True)
    return jsonify(ok=False, error="Windows only")


# ---------- status & refresh ----------

@app.get("/api/status")
def api_status():
    st = {}
    try:
        with open(config.STATUS_PATH, encoding="utf-8") as f:
            st = json.load(f)
    except Exception:
        pass
    with _con_lock:
        c = con()
        st["decks"] = c.execute("SELECT COUNT(*) FROM decks WHERE status IN ('ok','noimg')").fetchone()[0]
        st["no_images"] = c.execute("SELECT COUNT(*) FROM decks WHERE status='noimg'").fetchone()[0]
        st["failed"] = c.execute("SELECT COUNT(*) FROM decks WHERE status='failed'").fetchone()[0]
        st["slides"] = c.execute("SELECT COUNT(*) FROM slides").fetchone()[0]
        st["captioned"] = c.execute(
            "SELECT COUNT(*) FROM slides s JOIN cache c ON c.key=s.key WHERE c.caption IS NOT NULL").fetchone()[0]
        st["caption_pending"] = c.execute(
            "SELECT COUNT(*) FROM slides s JOIN cache c ON c.key=s.key WHERE c.caption_status LIKE 'pending:%'"
        ).fetchone()[0]
    st["running"] = indexer.is_running()
    st["version"] = __version__
    st["latest"] = _update.get("latest")
    cfg = config.load()
    st["folders"] = cfg["folders"]
    st["captions_enabled"] = bool(cfg["captions"].get("enabled") and config.get_api_key())
    return jsonify(st)


@app.post("/api/refresh")
def api_refresh():
    return jsonify(ok=spawn_indexer())


@app.get("/api/config")
def api_config_get():
    c = config.load()
    c["_data_dir"] = config.DATA_DIR
    return jsonify(c)


@app.post("/api/config")
def api_config_set():
    cfg = config.load()
    data = request.get_json(force=True) or {}
    if "folders" in data:
        cfg["folders"] = [f for f in data["folders"] if f.strip()]
    if "exclude" in data:
        cfg["exclude"] = [f for f in data["exclude"] if f.strip()]
    if "caption_exclude" in data:
        cfg["captions"]["exclude"] = [f for f in data["caption_exclude"] if f.strip()]
    config.save(cfg)
    return jsonify(ok=True)


_update = {}


def _vtuple(v):
    try:
        return tuple(int(x) for x in v.lstrip("v").split("."))
    except Exception:
        return (0,)


def update_checker():
    """Twice a day, see whether a newer release exists on GitHub (no data is sent)."""
    import urllib.request
    while True:
        if REPO and "/" in REPO and not REPO.startswith("__"):
            try:
                req = urllib.request.Request(f"https://api.github.com/repos/{REPO}/releases/latest",
                                             headers={"User-Agent": "SlideFinder"})
                with urllib.request.urlopen(req, timeout=10) as r:
                    tag = json.load(r).get("tag_name", "")
                _update["latest"] = tag.lstrip("v") if _vtuple(tag) > _vtuple(__version__) else None
            except Exception:
                pass
        time.sleep(12 * 3600)


def caption_poller():
    """While the app is running, pick up finished caption batches every 20 minutes."""
    while True:
        time.sleep(20 * 60)
        try:
            with _con_lock:
                pending = con().execute("SELECT COUNT(*) FROM batches WHERE status='in_progress'").fetchone()[0]
            if pending:
                spawn_indexer(captions_only=True)
        except Exception:
            log.exception("poller")


def main():
    cfg = config.load()
    os.makedirs(config.LOG_DIR, exist_ok=True)
    logging.basicConfig(level=logging.INFO, filename=os.path.join(config.LOG_DIR, "server.log"),
                        format="%(asctime)s %(levelname)s %(message)s")
    threading.Thread(target=caption_poller, daemon=True).start()
    threading.Thread(target=update_checker, daemon=True).start()
    app.run(host="127.0.0.1", port=cfg["port"], threaded=True)


if __name__ == "__main__":
    main()
