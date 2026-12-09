"""Read a .docx into a flat list of blocks (paragraphs, pictures, tables).

Only what the converter needs is kept: text runs with bold / italic / sub- and superscript,
inline pictures with their size, and simple tables (column spans and vertical merges included).
"""
from __future__ import annotations

import zipfile
from dataclasses import dataclass, field

from lxml import etree

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


@dataclass
class Run:
    text: str
    vert: str | None = None      # None | "sub" | "sup"
    bold: bool = False
    italic: bool = False


@dataclass
class Picture:
    target: str                  # path inside the docx zip, e.g. word/media/image1.png
    cx: int                      # EMU
    cy: int


@dataclass
class Para:
    runs: list[Run]
    style: str = ""              # Word paragraph style name, lower case
    pictures: list[Picture] = field(default_factory=list)

    @property
    def text(self) -> str:
        return "".join(r.text for r in self.runs)


@dataclass
class Cell:
    paras: list[Para]
    row: int
    col: int
    colspan: int = 1
    rowspan: int = 1


@dataclass
class Table:
    cells: list[Cell]
    grid: list[int]              # column widths (twips)
    nrows: int


def _on(el, tag) -> bool:
    e = el.find(tag) if el is not None else None
    return e is not None and e.get(W + "val") not in ("0", "false", "off")


class Docx:
    def __init__(self, path: str):
        self.zip = zipfile.ZipFile(path)
        self.doc = etree.fromstring(self.zip.read("word/document.xml"))
        names = set(self.zip.namelist())
        self.rels = {}
        if "word/_rels/document.xml.rels" in names:
            for r in etree.fromstring(self.zip.read("word/_rels/document.xml.rels")):
                t = r.get("Target") or ""
                if r.get("TargetMode") == "External":      # linked, not embedded: nothing to copy
                    continue
                t = t.lstrip("/") if t.startswith("/") else "word/" + t
                if t in names:
                    self.rels[r.get("Id")] = t
        self.styles = {}
        if "word/styles.xml" in self.zip.namelist():
            st = etree.fromstring(self.zip.read("word/styles.xml"))
            for s in st.iter(W + "style"):
                n = s.find(W + "name")
                self.styles[s.get(W + "styleId")] = (n.get(W + "val") if n is not None else "").lower()

    def read_bytes(self, target: str) -> bytes:
        return self.zip.read(target)

    # ------------------------------------------------------------------ runs
    def _runs(self, p) -> tuple[list[Run], list[Picture]]:
        runs: list[Run] = []
        pics: list[Picture] = []

        def add(text, vert, bold, italic):
            if not text:
                return
            if runs and (runs[-1].vert, runs[-1].bold, runs[-1].italic) == (vert, bold, italic):
                runs[-1].text += text
            else:
                runs.append(Run(text, vert, bold, italic))

        for r in p.iter(W + "r", M + "r"):
            if r.tag == M + "r":                        # equation editor text: kept as plain text
                add("".join(t.text or "" for t in r.iter(M + "t")), None, False, False)
                continue
            if any(a.tag == M + "r" for a in r.iterancestors()):
                continue
            rp = r.find(W + "rPr")
            va = rp.find(W + "vertAlign").get(W + "val") if rp is not None and rp.find(W + "vertAlign") is not None else None
            vert = {"subscript": "sub", "superscript": "sup"}.get(va)
            bold, italic = _on(rp, W + "b"), _on(rp, W + "i")
            for ch in r:
                if ch.tag == W + "t":
                    add(ch.text or "", vert, bold, italic)
                elif ch.tag == W + "tab":
                    add("\t", vert, bold, italic)
                elif ch.tag in (W + "br", W + "cr"):
                    add(" ", vert, bold, italic)
                elif ch.tag == W + "drawing":
                    blip = ch.find(".//" + A + "blip")
                    ext = ch.find(".//" + WP + "extent")
                    target = self.rels.get(blip.get(R + "embed")) if blip is not None else None
                    if target and ext is not None:
                        pics.append(Picture(target, int(ext.get("cx")), int(ext.get("cy"))))
        return runs, pics

    def _para(self, p) -> Para:
        runs, pics = self._runs(p)
        ps = p.find(W + "pPr/" + W + "pStyle")
        style = self.styles.get(ps.get(W + "val"), "") if ps is not None else ""
        return Para(runs, style, pics)

    # ------------------------------------------------------------------ tables
    def _table(self, tbl) -> Table:
        grid = [int(g.get(W + "w") or 0) for g in tbl.find(W + "tblGrid").findall(W + "gridCol")]
        cells: list[Cell] = []
        open_v: dict[int, Cell] = {}               # column -> cell that a vMerge continues
        rows = tbl.findall(W + "tr")
        for ri, tr in enumerate(rows):
            col = 0
            for tc in tr.findall(W + "tc"):
                pr = tc.find(W + "tcPr")
                span = int(pr.find(W + "gridSpan").get(W + "val")) if pr is not None and pr.find(W + "gridSpan") is not None else 1
                vm = pr.find(W + "vMerge") if pr is not None else None
                if vm is not None and vm.get(W + "val") in (None, "continue") and col in open_v:
                    open_v[col].rowspan += 1
                else:
                    c = Cell([self._para(p) for p in tc.findall(W + "p")], ri, col, span)
                    cells.append(c)
                    if vm is not None:
                        open_v[col] = c
                    else:
                        open_v.pop(col, None)
                col += span
        return Table(cells, grid, len(rows))

    # ------------------------------------------------------------------ blocks
    def blocks(self) -> list:
        out = []
        for el in self.doc.find(W + "body"):
            if el.tag == W + "p":
                p = self._para(el)
                if p.pictures or p.text.strip():
                    out.append(p)
            elif el.tag == W + "tbl":
                out.append(self._table(el))
        return out
