"""Claude-written slide captions (Anthropic API, optionally via the half-price Batch API)."""
import base64
import io
import logging
import time

from PIL import Image

from . import config

log = logging.getLogger("slidefinder")

PROMPT = """You are indexing a PowerPoint archive{context} so slides can be found later by description.

Describe this slide in 2-4 plain sentences for search. Say what kind of slide it is (schematic/cartoon, workflow or process diagram, data plot or chart, table, photo, screenshot, chemical or technical drawing, text bullets, title slide), what is visually depicted, and the subject. Name visible labels, products, people's roles, methods, metrics and chart types. Describe only what is visible; do not speculate.
Then a final line starting with "Keywords:" and 5-12 comma-separated search keywords.

Deck file: {deck}
Slide text (may be partial): {text}"""

MAX_BATCH_BYTES = 90 * 1024 * 1024
MAX_BATCH_N = 5000


def _client():
    key = config.get_api_key()
    if not key:
        return None
    import anthropic
    return anthropic.Anthropic(api_key=key)


def _image_b64(path, max_side=1280):
    im = Image.open(path).convert("RGB")
    im.thumbnail((max_side, max_side))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=85)
    return base64.b64encode(buf.getvalue()).decode("ascii")


def _context(cfg):
    c = (cfg["captions"].get("context") or "").strip()
    return f" belonging to someone who works in {c}" if c else ""


def _params(cfg, img_path, deck, text):
    return {
        "model": cfg["captions"]["model"],
        "max_tokens": 400,
        "messages": [{
            "role": "user",
            "content": [
                {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg",
                                             "data": _image_b64(img_path)}},
                {"type": "text", "text": PROMPT.format(deck=deck, text=(text or "")[:1500], context=_context(cfg))},
            ],
        }],
    }


def _text_of(msg):
    return "".join(getattr(b, "text", "") for b in msg.content).strip()


def collect(con):
    """Pull results of finished batches into the cache. Returns number of new captions."""
    cl = None
    got = 0
    for b in con.execute("SELECT id FROM batches WHERE status='in_progress'").fetchall():
        cl = cl or _client()
        if cl is None:
            return got
        try:
            info = cl.messages.batches.retrieve(b["id"])
        except Exception as e:
            log.warning("Batch %s lookup failed: %s", b["id"], e)
            continue
        if info.processing_status != "ended":
            continue
        for r in cl.messages.batches.results(b["id"]):
            if r.result.type == "succeeded":
                con.execute("UPDATE cache SET caption=?, caption_status='done' WHERE key=?",
                            (_text_of(r.result.message), r.custom_id))
                got += 1
            else:
                con.execute("UPDATE cache SET caption_status=NULL WHERE key=?", (r.custom_id,))
        con.execute("UPDATE batches SET status='ended' WHERE id=?", (b["id"],))
        con.execute("UPDATE cache SET caption_status=NULL WHERE caption_status=?", ("pending:" + b["id"],))
        con.commit()
        log.info("Batch %s ended", b["id"])
    # Batches older than 30h are dead (API expires them at 24h)
    con.execute("UPDATE cache SET caption_status=NULL WHERE caption_status LIKE 'pending:%' AND "
                "substr(caption_status,9) IN (SELECT id FROM batches WHERE status='in_progress' AND submitted<?)",
                (time.time() - 30 * 3600,))
    con.execute("UPDATE batches SET status='expired' WHERE status='in_progress' AND submitted<?",
                (time.time() - 30 * 3600,))
    con.commit()
    return got


def todo(con, cfg):
    """One representative slide per content key that still needs a caption."""
    excl = [e.lower() for e in cfg["captions"].get("exclude", []) if e]
    rows = con.execute(
        """SELECT c.key, s.img, s.title, s.body, d.path FROM cache c
           JOIN slides s ON s.key=c.key JOIN decks d ON d.id=s.deck_id
           WHERE c.caption IS NULL AND c.caption_status IS NULL AND s.img IS NOT NULL
           GROUP BY c.key""").fetchall()
    return [r for r in rows if not any(e in r["path"].lower() for e in excl)]


def submit(con, cfg, progress=None):
    """Send uncaptioned slides to Claude. Returns number submitted."""
    if not cfg["captions"].get("enabled"):
        return 0
    cl = _client()
    if cl is None:
        log.info("No API key: skipping captions")
        return 0
    rows = todo(con, cfg)
    if not rows:
        return 0
    import os
    if not cfg["captions"].get("use_batch", True):
        n = 0
        for i, r in enumerate(rows):
            try:
                msg = cl.messages.create(**_params(cfg, r["img"], os.path.basename(r["path"]),
                                                   (r["title"] or "") + " " + (r["body"] or "")))
                con.execute("UPDATE cache SET caption=?, caption_status='done' WHERE key=?",
                            (_text_of(msg), r["key"]))
                con.commit()
                n += 1
            except Exception as e:
                log.warning("Caption failed for %s: %s", r["key"], e)
            if progress:
                progress(i + 1, len(rows))
        return n

    total = 0
    chunk, size = [], 0

    def flush():
        nonlocal chunk, size, total
        if not chunk:
            return
        b = cl.messages.batches.create(requests=[{"custom_id": k, "params": p} for k, p in chunk])
        con.execute("INSERT INTO batches(id,submitted,status,n) VALUES(?,?,?,?)",
                    (b.id, time.time(), "in_progress", len(chunk)))
        con.executemany("UPDATE cache SET caption_status=? WHERE key=?",
                        [("pending:" + b.id, k) for k, _ in chunk])
        con.commit()
        log.info("Submitted caption batch %s (%d slides)", b.id, len(chunk))
        total += len(chunk)
        chunk, size = [], 0

    for r in rows:
        try:
            p = _params(cfg, r["img"], os.path.basename(r["path"]),
                        (r["title"] or "") + " " + (r["body"] or ""))
        except Exception as e:
            log.warning("Could not prepare %s: %s", r["img"], e)
            continue
        sz = len(p["messages"][0]["content"][0]["source"]["data"]) + 4000
        if chunk and (size + sz > MAX_BATCH_BYTES or len(chunk) >= MAX_BATCH_N):
            flush()
        chunk.append((r["key"], p))
        size += sz
    flush()
    return total
