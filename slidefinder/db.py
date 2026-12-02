"""SQLite storage."""
import sqlite3
import time

from . import config

SCHEMA = """
CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT);
CREATE TABLE IF NOT EXISTS decks(
  id INTEGER PRIMARY KEY, path TEXT UNIQUE, mtime REAL, size INTEGER,
  n_slides INTEGER, status TEXT, error TEXT, attempts INTEGER DEFAULT 0, indexed_at REAL);
CREATE TABLE IF NOT EXISTS slides(
  id INTEGER PRIMARY KEY, deck_id INTEGER, num INTEGER, hidden INTEGER,
  title TEXT, body TEXT, key TEXT, img TEXT, thumb TEXT,
  sem BLOB, sem_src TEXT,
  UNIQUE(deck_id, num));
CREATE INDEX IF NOT EXISTS slides_key ON slides(key);
CREATE INDEX IF NOT EXISTS slides_deck ON slides(deck_id);
-- Per-content cache, keyed by slide content key: survives deck edits/copies.
CREATE TABLE IF NOT EXISTS cache(
  key TEXT PRIMARY KEY, ocr TEXT, clip BLOB, caption TEXT, caption_status TEXT);
CREATE TABLE IF NOT EXISTS batches(
  id TEXT PRIMARY KEY, submitted REAL, status TEXT, n INTEGER);
CREATE VIRTUAL TABLE IF NOT EXISTS slides_fts USING fts5(
  title, body, ocr, caption, deckname, tokenize='porter unicode61');
"""


def connect():
    import os
    os.makedirs(config.DATA_DIR, exist_ok=True)
    con = sqlite3.connect(config.DB_PATH, timeout=60, check_same_thread=False)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA synchronous=NORMAL")
    con.executescript(SCHEMA)
    cols = {r[1] for r in con.execute("PRAGMA table_info(slides)")}
    if "visual" not in cols:
        con.execute("ALTER TABLE slides ADD COLUMN visual INTEGER DEFAULT 1")
        con.commit()
    return con


def bump_version(con):
    con.execute("INSERT INTO meta(k,v) VALUES('version',?) ON CONFLICT(k) DO UPDATE SET v=excluded.v",
                (str(time.time()),))
    con.commit()


def get_version(con):
    r = con.execute("SELECT v FROM meta WHERE k='version'").fetchone()
    return r["v"] if r else "0"


def refresh_fts(con, slide_id):
    """Rewrite the FTS row for one slide from slides+cache+decks."""
    r = con.execute(
        """SELECT s.id, s.title, s.body, c.ocr, c.caption, d.path
           FROM slides s JOIN decks d ON d.id=s.deck_id LEFT JOIN cache c ON c.key=s.key
           WHERE s.id=?""", (slide_id,)).fetchone()
    con.execute("DELETE FROM slides_fts WHERE rowid=?", (slide_id,))
    if r:
        import os
        deckname = os.path.splitext(os.path.basename(r["path"]))[0]
        folder = os.path.basename(os.path.dirname(r["path"]))
        con.execute("INSERT INTO slides_fts(rowid,title,body,ocr,caption,deckname) VALUES(?,?,?,?,?,?)",
                    (r["id"], r["title"] or "", r["body"] or "", r["ocr"] or "",
                     r["caption"] or "", f"{deckname} {folder}"))
