"""Text extraction from .pptx, OCR, image hashing."""
import hashlib
import logging
import re

log = logging.getLogger("slidefinder")


def _shape_text(shape, out):
    try:
        if shape.shape_type == 6:  # group
            for s in shape.shapes:
                _shape_text(s, out)
            return
    except Exception:
        pass
    try:
        if getattr(shape, "has_text_frame", False) and shape.has_text_frame:
            t = shape.text_frame.text
            if t.strip():
                out.append(t)
        if getattr(shape, "has_table", False) and shape.has_table:
            for row in shape.table.rows:
                cells = [c.text for c in row.cells if c.text.strip()]
                if cells:
                    out.append(" | ".join(cells))
        if getattr(shape, "has_chart", False) and shape.has_chart:
            ch = shape.chart
            if ch.has_title and ch.chart_title.has_text_frame:
                out.append(ch.chart_title.text_frame.text)
    except Exception:
        pass


def pptx_text(path):
    """Return list of (num, hidden, title, body, visual) for each slide, in deck order.
    visual = slide contains pictures, charts, SmartArt or embedded objects (worth OCR-ing)."""
    from pptx import Presentation
    prs = Presentation(path)
    out = []
    for i, slide in enumerate(prs.slides, start=1):
        title = ""
        try:
            if slide.shapes.title is not None:
                title = slide.shapes.title.text_frame.text.strip()
        except Exception:
            pass
        parts = []
        for sh in slide.shapes:
            _shape_text(sh, parts)
        body = re.sub(r"\s+", " ", " ".join(parts)).strip()
        hidden = slide._element.get("show") == "0"
        out.append((i, hidden, title, body, _is_visual(slide._element)))
    return out


NS_P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
NS_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _is_visual(el):
    if next(el.iter(NS_P + "pic"), None) is not None:
        return True
    for gf in el.iter(NS_P + "graphicFrame"):
        gd = next(gf.iter(NS_A + "graphicData"), None)
        uri = gd.get("uri", "") if gd is not None else ""
        if not uri.endswith("/table"):
            return True
    return False


_ocr = None


def ocr_image(path):
    global _ocr
    if _ocr is None:
        from rapidocr_onnxruntime import RapidOCR
        _ocr = RapidOCR()
    try:
        res, _ = _ocr(path)
    except Exception as e:
        log.warning("OCR failed on %s: %s", path, e)
        return ""
    if not res:
        return ""
    return " ".join(r[1] for r in res if len(r) > 2 and float(r[2]) >= 0.5)


def dhash256(img):
    """256-bit difference hash of a PIL image (hex)."""
    g = img.convert("L").resize((17, 16))
    px = list(g.getdata())
    bits = 0
    for y in range(16):
        for x in range(16):
            bits = (bits << 1) | (px[y * 17 + x] > px[y * 17 + x + 1])
    return f"{bits:064x}"


def content_key(img, text):
    """Identity of a slide's content: same picture + same text => same key (reused across decks)."""
    norm = re.sub(r"\s+", " ", (text or "").lower()).strip()
    return hashlib.sha1((dhash256(img) + "|" + norm).encode("utf-8")).hexdigest()
