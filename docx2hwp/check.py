"""Checks on the produced files: HWP container, PDF text, page previews."""
from __future__ import annotations

import os
import re

OLE_MAGIC = bytes.fromhex("D0CF11E0A1B11AE1")


def check_hwp(path: str) -> dict:
    """Current-format HWP is an OLE compound file (old HWP 3.x starts with 'HWP Document File')."""
    import olefile
    with open(path, "rb") as f:
        head = f.read(32)
    info = {"size": os.path.getsize(path), "ole": head[:8] == OLE_MAGIC,
            "legacy": head.startswith(b"HWP Document File")}
    if olefile.isOleFile(path):
        with olefile.OleFileIO(path) as ole:
            streams = ["/".join(s) for s in ole.listdir()]
        info["bindata"] = sum(1 for s in streams if s.startswith("BinData/"))
        info["preview"] = "PrvImage" in streams
        info["summary"] = "\x05HwpSummaryInformation" in streams
    return info


def _squash(s: str) -> str:
    return re.sub(r"\s+", "", s)


def pdf_contains(pdf: str, text: str) -> bool:
    import pymupdf
    with pymupdf.open(pdf) as doc:
        whole = _squash("".join(p.get_text() for p in doc))
    return _squash(text) in whole


def render_pages(pdf: str, outdir: str, dpi: int = 80) -> int:
    import pymupdf
    os.makedirs(outdir, exist_ok=True)
    with pymupdf.open(pdf) as doc:
        for i, page in enumerate(doc):
            page.get_pixmap(dpi=dpi).save(os.path.join(outdir, f"p{i + 1:02d}.png"))
        return len(doc)
