# -*- coding: utf-8 -*-
"""Shrink images in delivery copies (sources stay untouched).

PNG  -> 256-colour palette PNG (diagrams, logos and screenshots stay sharp; kept only when smaller)
JPEG -> re-encoded at quality 82 (kept only when smaller)
.docx / .pptx / .xlsx -> the same for every image under word/media, ppt/media or xl/media (same names, so
                          all references stay valid)
"""
import io, os, zipfile
from PIL import Image


def _png(data):
    im = Image.open(io.BytesIO(data))
    im.load()
    q = im.convert("RGBA").quantize(colors=256, method=Image.Quantize.FASTOCTREE) if im.mode in ("RGBA", "LA", "P") else im.convert("RGB").quantize(colors=256)
    out = io.BytesIO()
    q.save(out, "PNG", optimize=True)
    return out.getvalue() if out.tell() < len(data) else data


def _jpg(data):
    im = Image.open(io.BytesIO(data))
    out = io.BytesIO()
    im.convert("RGB").save(out, "JPEG", quality=82, optimize=True)
    return out.getvalue() if out.tell() < len(data) else data


def shrink_bytes(name, data):
    ext = name.lower().rsplit(".", 1)[-1]
    try:
        return _png(data) if ext == "png" else _jpg(data) if ext in ("jpg", "jpeg") else data
    except Exception:
        return data


def shrink_file(path):
    """Shrink one file in place; returns bytes saved."""
    before = os.path.getsize(path)
    ext = path.lower().rsplit(".", 1)[-1]
    if ext in ("png", "jpg", "jpeg"):
        data = open(path, "rb").read()
        new = shrink_bytes(path, data)
        if new is not data:
            open(path, "wb").write(new)
    elif ext in ("docx", "pptx", "xlsx"):
        src = zipfile.ZipFile(path)
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as dst:
            for i in src.infolist():
                data = src.read(i.filename)
                if "/media/" in i.filename:
                    data = shrink_bytes(i.filename, data)
                dst.writestr(i, data, compress_type=zipfile.ZIP_STORED if i.filename == "[Content_Types].xml" and False else zipfile.ZIP_DEFLATED)
        src.close()
        if buf.tell() < before:
            open(path, "wb").write(buf.getvalue())
    return before - os.path.getsize(path)


def shrink_tree(root):
    saved = n = 0
    for dp, _, fs in os.walk(root):
        for f in fs:
            if f.lower().rsplit(".", 1)[-1] in ("png", "jpg", "jpeg", "docx", "pptx", "xlsx") and not f.startswith("~$"):
                saved += shrink_file(os.path.join(dp, f))
                n += 1
    return n, saved
