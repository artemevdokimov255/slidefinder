"""Hybrid search: keywords (BM25) + semantic text vectors + CLIP image vectors, fused by rank."""
import os
import re
import threading

import numpy as np

from . import db, embed

_lock = threading.Lock()
_cache = {"version": None}


def _load(con):
    v = db.get_version(con)
    if _cache["version"] == v:
        return _cache
    with _lock:
        if _cache["version"] == v:
            return _cache
        rows = con.execute("""SELECT s.id, s.key, s.sem, c.clip FROM slides s
                              LEFT JOIN cache c ON c.key=s.key""").fetchall()
        sem_ids, sem_vecs, clip_ids, clip_vecs = [], [], [], []
        for r in rows:
            if r["sem"]:
                sem_ids.append(r["id"])
                sem_vecs.append(embed.from_blob(r["sem"]))
            if r["clip"]:
                clip_ids.append(r["id"])
                clip_vecs.append(embed.from_blob(r["clip"]))
        _cache.update(
            version=v,
            sem_ids=np.array(sem_ids), sem=np.vstack(sem_vecs) if sem_vecs else None,
            clip_ids=np.array(clip_ids), clip=np.vstack(clip_vecs) if clip_vecs else None,
        )
    return _cache


def _fts_query(q):
    toks = re.findall(r"[\w\-]+", q.lower())
    toks = [t for t in toks if len(t) > 1 or t.isdigit()]
    if not toks:
        return None
    parts = []
    for t in toks:
        t = t.replace('"', "")
        parts.append(f'"{t}"*' if len(t) >= 3 else f'"{t}"')
    return " OR ".join(parts)


def _vec_rank(ids, mat, qv, k):
    if mat is None or qv is None or len(ids) == 0:
        return []
    sims = mat @ qv
    k = min(k, len(sims))
    top = np.argpartition(-sims, k - 1)[:k]
    top = top[np.argsort(-sims[top])]
    return [int(ids[i]) for i in top]


def search(con, q, path_filter="", limit=60, dedupe=True, include_hidden=True):
    q = (q or "").strip()
    st = _load(con)
    K = 400
    ranked = []  # (weight, [ids])
    if q:
        fq = _fts_query(q)
        if fq:
            try:
                ids = [r[0] for r in con.execute(
                    "SELECT rowid FROM slides_fts WHERE slides_fts MATCH ? "
                    "ORDER BY bm25(slides_fts, 3.0, 1.0, 1.0, 1.5, 2.0) LIMIT ?", (fq, K))]
                ranked.append((1.0, ids))
            except Exception:
                pass
        ranked.append((1.0, _vec_rank(st["sem_ids"], st["sem"], embed.sem_query(q), K)))
        ranked.append((0.8, _vec_rank(st["clip_ids"], st["clip"], embed.clip_query(q), K)))
        score = {}
        for w, ids in ranked:
            for rank, sid in enumerate(ids):
                score[sid] = score.get(sid, 0.0) + w / (60.0 + rank)
        order = sorted(score, key=lambda s: -score[s])
    else:
        order = [r[0] for r in con.execute(
            "SELECT s.id FROM slides s JOIN decks d ON d.id=s.deck_id ORDER BY d.mtime DESC, s.num LIMIT 2000")]
        score = {}

    pf = [p.strip().lower() for p in (path_filter or "").split(",") if p.strip()]
    out, seen_keys, key_pos = [], set(), {}
    batch = 500
    for i in range(0, len(order), batch):
        chunk = order[i:i + batch]
        qmarks = ",".join("?" * len(chunk))
        rows = {r["id"]: r for r in con.execute(
            f"""SELECT s.id, s.num, s.hidden, s.title, s.key, d.path, d.mtime, c.caption
                FROM slides s JOIN decks d ON d.id=s.deck_id LEFT JOIN cache c ON c.key=s.key
                WHERE s.id IN ({qmarks})""", chunk)}
        for sid in chunk:
            r = rows.get(sid)
            if r is None:
                continue
            if pf and not all(p in r["path"].lower() for p in pf):
                continue
            if not include_hidden and r["hidden"]:
                continue
            if dedupe and r["key"] in seen_keys:
                out[key_pos[r["key"]]]["copies"] += 1
                continue
            seen_keys.add(r["key"])
            key_pos[r["key"]] = len(out)
            out.append(_row(r, score.get(sid)))
        if len(out) >= limit and not dedupe:
            break
        if len(out) >= limit * 2:
            break
    return out[:limit]


def _row(r, score):
    return {
        "id": r["id"], "num": r["num"], "hidden": bool(r["hidden"]),
        "title": r["title"] or "", "deck": os.path.basename(r["path"]),
        "folder": os.path.dirname(r["path"]), "path": r["path"], "mtime": r["mtime"],
        "caption": (r["caption"] or "").split("\nKeywords:")[0].strip(),
        "score": score, "copies": 1,
    }


def slide_detail(con, sid):
    r = con.execute("""SELECT s.*, d.path, d.mtime, c.ocr, c.caption FROM slides s
                       JOIN decks d ON d.id=s.deck_id LEFT JOIN cache c ON c.key=s.key
                       WHERE s.id=?""", (sid,)).fetchone()
    if not r:
        return None
    others = [{"id": o["id"], "num": o["num"], "deck": os.path.basename(o["path"]), "path": o["path"],
               "mtime": o["mtime"]}
              for o in con.execute("""SELECT s.id, s.num, d.path, d.mtime FROM slides s
                                      JOIN decks d ON d.id=s.deck_id WHERE s.key=? AND s.id!=?
                                      ORDER BY d.mtime DESC""", (r["key"], sid))]
    return {
        "id": r["id"], "num": r["num"], "hidden": bool(r["hidden"]), "title": r["title"] or "",
        "body": r["body"] or "", "ocr": r["ocr"] or "", "caption": r["caption"] or "",
        "deck": os.path.basename(r["path"]), "path": r["path"], "mtime": r["mtime"], "others": others,
    }
