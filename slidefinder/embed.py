"""Local embedding models (run on your PC; downloaded once on first use).

- CLIP: matches a text query against what a slide *looks like*.
- BGE-small: semantic match of a query against slide text + OCR + caption.
If the models can't be loaded, search still works (keyword + captions).
"""
import logging

import numpy as np

log = logging.getLogger("slidefinder")

CLIP_TEXT = "Qdrant/clip-ViT-B-32-text"
CLIP_IMAGE = "Qdrant/clip-ViT-B-32-vision"
SEM_MODEL = "BAAI/bge-small-en-v1.5"
BGE_QUERY_PREFIX = "Represent this sentence for searching relevant passages: "

_models = {}
_failed = set()


def _get(kind):
    if kind in _models:
        return _models[kind]
    if kind in _failed:
        return None
    import os
    if os.environ.get("SLIDEFINDER_NO_MODELS"):
        _failed.add(kind)
        return None
    try:
        from fastembed import ImageEmbedding, TextEmbedding
        from . import config
        cache = config.DATA_DIR + "/models"
        if kind == "clip_text":
            m = TextEmbedding(CLIP_TEXT, cache_dir=cache)
        elif kind == "clip_image":
            m = ImageEmbedding(CLIP_IMAGE, cache_dir=cache)
        else:
            m = TextEmbedding(SEM_MODEL, cache_dir=cache)
        _models[kind] = m
        return m
    except Exception as e:
        log.warning("Embedding model %s unavailable: %s", kind, e)
        _failed.add(kind)
        return None


def _norm(v):
    v = np.asarray(v, dtype=np.float32)
    n = np.linalg.norm(v, axis=-1, keepdims=True)
    return v / np.maximum(n, 1e-9)


def to_blob(v):
    return np.asarray(v, dtype=np.float32).tobytes()


def from_blob(b):
    return np.frombuffer(b, dtype=np.float32)


def clip_images(paths):
    m = _get("clip_image")
    if m is None:
        return None
    return _norm(np.array(list(m.embed(paths, batch_size=16))))


def clip_query(text):
    m = _get("clip_text")
    if m is None:
        return None
    return _norm(np.array(list(m.embed([text]))))[0]


def sem_docs(texts):
    m = _get("sem")
    if m is None:
        return None
    return _norm(np.array(list(m.embed(texts, batch_size=32))))


def sem_query(text):
    m = _get("sem")
    if m is None:
        return None
    return _norm(np.array(list(m.embed([BGE_QUERY_PREFIX + text]))))[0]
