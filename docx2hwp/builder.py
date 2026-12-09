"""Fill a template HWPX with the blocks of a docx, using only the template's own styles.

How the template is used
- Paragraph/character shapes are looked up by *style name* (see profiles/*.json), so the
  result has exactly the template's fonts, sizes, letter spacing and paragraph widths.
- The template's figure example (transparent table + caption) and table example
  (caption + 3-line table) are deep-copied for every figure / table of the docx.
- The title table on the first page is kept and its cells are filled; the red guide
  texts are removed. Everything after the title paragraph (sample content) is replaced.
- The only things added to the header are sub/superscript (or bold/italic) copies of
  existing character shapes, plus one paragraph shape (the body shape with tab stops)
  for numbered equations.
"""
from __future__ import annotations

import copy
import io
import re
import zipfile

from lxml import etree

from .docx_reader import Docx, Para, Picture, Run, Table

HP = "{http://www.hancom.co.kr/hwpml/2011/paragraph}"
HH = "{http://www.hancom.co.kr/hwpml/2011/head}"
HC = "{http://www.hancom.co.kr/hwpml/2011/core}"
OPF = "{http://www.idpf.org/2007/opf/}"
HWPUNIT_PER_CM = 7200 / 2.54
EMU_PER_HWPUNIT = 127

MEDIA_TYPES = {"png": "image/png", "jpg": "image/jpg", "jpeg": "image/jpg", "gif": "image/gif",
               "bmp": "image/bmp", "emf": "image/emf", "wmf": "image/wmf", "tif": "image/tif", "tiff": "image/tif"}

SMALL_WORDS = {"of", "the", "and", "in", "on", "for", "a", "an", "to", "at", "by", "with", "&", "de", "la", "und"}


class BuildError(Exception):
    pass


def _title_case(seg: str) -> bool:
    words = [w for w in re.findall(r"[A-Za-z0-9][\w\-.'’:]*", seg) if w.lower() not in SMALL_WORDS]
    if not words:
        return False
    caps = sum(1 for w in words if w[0].isupper() or w[0].isdigit())
    return caps / len(words) >= 0.75


def reference_spans(text: str, journals: list[str]) -> list[tuple[int, int, str]]:
    """Split a reference into (start, end, kind) with kind in plain / italic / bold.

    Template rule: journal (or book) name in italics, publication year in bold.
    Explicit journal names win; otherwise a heuristic is used:
    authors end at the last initials ("Lee, S. H.,"), the year is the first ", 19xx/20xx",
    and the journal is the run of Title-Case comma-separated segments just before the year.
    For a book (nothing but '.' after the year) the first segment after the authors is italic.
    """
    n = len(text)
    m_year = re.search(r",\s*((?:19|20)\d{2})[a-z]?(?=\s*[,.;)]|\s*$)", text)
    ital = None
    for j in journals:
        i = text.find(j)
        if i >= 0:
            ital = (i, i + len(j))
            break
    if ital is None and m_year:
        head_end = m_year.start()
        pre = re.match(r"\s*\[\d+\]\s*", text)
        start = pre.end() if pre else 0
        inits = list(re.finditer(r"(?<![A-Za-z])[A-Z][a-z]?\.(?:\s?-?\s?[A-Z][a-z]?\.)*(?=,)", text[:head_end]))
        if inits:
            a_end = inits[-1].end() + 1
        else:
            c = text.find(",", start)
            a_end = c + 1 if 0 <= c < head_end else start
        segs = []                                   # (start, end) of ", " separated segments
        pos = a_end
        while pos < head_end:
            while pos < head_end and text[pos] == " ":
                pos += 1
            c = text.find(",", pos, head_end)
            e = c if c >= 0 else head_end
            if e > pos:
                segs.append((pos, e))
            pos = e + 1
        if segs:
            tail = text[m_year.end():]
            if re.fullmatch(r"\s*\.?\s*", tail):    # book: author, title, publisher, year.
                ital = segs[0]
            else:
                k = len(segs)
                while k - 1 >= 1 and _title_case(text[segs[k - 1][0]:segs[k - 1][1]]):
                    k -= 1
                if k < len(segs):
                    ital = (segs[k][0], segs[-1][1])
    marks = []
    if ital:
        marks.append((ital[0], ital[1], "italic"))
    if m_year and not (ital and ital[0] <= m_year.start(1) < ital[1]):
        marks.append((m_year.start(1), m_year.end(1), "bold"))
    marks.sort()
    spans, pos = [], 0
    for s, e, k in marks:
        if s > pos:
            spans.append((pos, s, "plain"))
        spans.append((s, e, k))
        pos = e
    if pos < n:
        spans.append((pos, n, "plain"))
    return spans


class Builder:
    def __init__(self, template_hwpx: str, docx_path: str, profile: dict, *, split_title: bool | str = False,
                 journals: list[str] | None = None):
        self.profile = profile
        self.split_title = split_title
        self.journals = journals or []
        self.warnings: list[str] = []
        self.tz = zipfile.ZipFile(template_hwpx)
        self.sec = etree.fromstring(self.tz.read("Contents/section0.xml"))
        self.hdr = etree.fromstring(self.tz.read("Contents/header.xml"))
        self.hpf = etree.fromstring(self.tz.read("Contents/content.hpf"))
        self.docx = Docx(docx_path)
        self.cprops = self.hdr.find(".//" + HH + "charProperties")
        self.pprops = self.hdr.find(".//" + HH + "paraProperties")
        self.tprops = self.hdr.find(".//" + HH + "tabProperties")
        self.cp_el = {c.get("id"): c for c in self.cprops}
        self._variants: dict = {}
        self._unnumbered: dict = {}
        self._next_id = 1900000001
        self.binitems: list[tuple[str, str, bytes, str]] = []
        self.pat = {k: re.compile(v) for k, v in profile["patterns"].items()}
        self.fig_ref = [re.compile(profile["figure_ref"][0]), profile["figure_ref"][1]] if profile.get("figure_ref") else None
        self.max_w = round(profile.get("max_picture_width_cm", 13) * HWPUNIT_PER_CM)
        self.stats = {"figures": 0, "tables": 0, "equations": 0, "references": 0, "paragraphs": 0}
        self.abstract_en_tail = ""
        self._load_styles()

    # ------------------------------------------------------------------ styles
    def _load_styles(self):
        by_name = {s.get("name"): s for s in self.hdr.iter(HH + "style")}
        self.st = {}
        for key, name in self.profile["styles"].items():
            s = by_name.get(name)
            if s is None:
                raise BuildError(f"양식에 '{name}' 스타일이 없습니다 (profile key: {key}).")
            self.st[key] = (int(s.get("id")), int(s.get("paraPrIDRef")), int(s.get("charPrIDRef")))
        self.guide_style_id = str(self.st["guide"][0])
        self.guide_cp = str(self.st["guide"][2])

    def sid(self, key):
        return self.st[key][0]

    def ppr(self, key):
        return self.st[key][1]

    def cpr(self, key):
        return self.st[key][2]

    def cp(self, base: int, vert=None, bold=False, italic=False) -> int:
        """Character shape id: the template's own one, or a copy with sub/sup/bold/italic added."""
        body = self.cpr("body")
        if base == body and not vert and bold != italic:
            return self.cpr("bold") if bold else self.cpr("italic")
        src = self.cp_el[str(base)]
        has_b = src.find(HH + "bold") is not None
        has_i = src.find(HH + "italic") is not None
        need_b, need_i = bold and not has_b, italic and not has_i
        if not (vert or need_b or need_i):
            return base
        key = (base, vert, need_b, need_i)
        if key in self._variants:
            return self._variants[key]
        new = copy.deepcopy(src)
        for t in ("subscript", "supscript"):
            for e in new.findall(HH + t):
                new.remove(e)
        ul = new.find(HH + "underline")
        if need_i:
            e = etree.Element(HH + "italic")
            (ul.addprevious(e) if ul is not None else new.append(e))
        if need_b:
            e = etree.Element(HH + "bold")
            (ul.addprevious(e) if ul is not None else new.append(e))
        if vert:
            etree.SubElement(new, HH + ("subscript" if vert == "sub" else "supscript"))
        nid = len(self.cprops)
        new.set("id", str(nid))
        self.cprops.append(new)
        self.cprops.set("itemCnt", str(len(self.cprops)))
        self.cp_el[str(nid)] = new
        self._variants[key] = nid
        return nid

    def _equation_para_shape(self):
        sec_pr = self.sec.find(".//" + HP + "secPr")
        page = sec_pr.find(HP + "pagePr")
        mg = page.find(HP + "margin")
        width = int(page.get("width")) - int(mg.get("left")) - int(mg.get("right")) - int(mg.get("gutter", 0))
        self.body_width = width
        tab = etree.SubElement(self.tprops, HH + "tabPr", id=str(len(self.tprops)), autoTabLeft="0", autoTabRight="0")
        tab.append(etree.fromstring(
            '<hp:switch xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head">'
            '<hp:case hp:required-namespace="http://www.hancom.co.kr/hwpml/2016/HwpUnitChar">'
            f'<hh:tabItem pos="{width // 2}" type="CENTER" leader="NONE" unit="HWPUNIT"/>'
            f'<hh:tabItem pos="{width}" type="RIGHT" leader="NONE" unit="HWPUNIT"/></hp:case>'
            f'<hp:default><hh:tabItem pos="{width}" type="CENTER" leader="NONE"/>'
            f'<hh:tabItem pos="{width * 2}" type="RIGHT" leader="NONE"/></hp:default></hp:switch>'))
        self.tprops.set("itemCnt", str(len(self.tprops)))
        eq = copy.deepcopy(self.pprops.find(HH + f'paraPr[@id="{self.ppr("body")}"]'))
        eq.set("id", str(len(self.pprops)))
        eq.set("tabPrIDRef", tab.get("id"))
        for e in eq.iter(HC + "intent"):
            e.set("value", "0")
        self.pprops.append(eq)
        self.pprops.set("itemCnt", str(len(self.pprops)))
        self.eq_ppr = int(eq.get("id"))

    # ------------------------------------------------------------------ xml helpers
    def nid(self) -> str:
        self._next_id += 1
        return str(self._next_id)

    def mkp(self, key=None, *, ppr=None, sid=None):
        p = etree.Element(HP + "p")
        p.set("id", "0")
        p.set("paraPrIDRef", str(ppr if ppr is not None else self.ppr(key)))
        p.set("styleIDRef", str(sid if sid is not None else self.sid(key)))
        for k in ("pageBreak", "columnBreak", "merged"):
            p.set(k, "0")
        return p

    @staticmethod
    def addrun(p, cp, text):
        r = etree.SubElement(p, HP + "run", charPrIDRef=str(cp))
        t = etree.SubElement(r, HP + "t")
        parts = text.split("\t")
        t.text = parts[0]
        for part in parts[1:]:
            tb = etree.SubElement(t, HP + "tab", width="4000", leader="0", type="1")
            tb.tail = part
        return r

    def norm(self, runs: list[Run], refs=True) -> list[Run]:
        out = []
        if getattr(self, "_literal", False):
            return [Run(r.text, r.vert, r.bold, r.italic) for r in runs if r.text]
        sub_us = self.profile.get("underscore_subscript", True)
        for r in runs:
            t = r.text
            if refs and self.fig_ref:
                t = self.fig_ref[0].sub(self.fig_ref[1], t)
            if sub_us and r.vert is None and re.search(r"(?<![A-Za-z0-9])([A-Za-z])_([A-Za-z0-9]+)", t):
                pos = 0
                for m in re.finditer(r"(?<![A-Za-z0-9])([A-Za-z])_([A-Za-z0-9]+)", t):
                    out.append(Run(t[pos:m.start()] + m.group(1), None, r.bold, r.italic))
                    out.append(Run(m.group(2), "sub", r.bold, r.italic))
                    pos = m.end()
                out.append(Run(t[pos:], None, r.bold, r.italic))
            else:
                out.append(Run(t, r.vert, r.bold, r.italic))
        return [r for r in out if r.text]

    def fill(self, p, runs, base, *, keep_bold=True, keep_italic=True, refs=True):
        for r in self.norm(runs, refs):
            self.addrun(p, self.cp(base, r.vert, r.bold and keep_bold, r.italic and keep_italic), r.text)
        if not len(p):
            etree.SubElement(p, HP + "run", charPrIDRef=str(base))
        return p

    def para(self, key, runs, *, keep_bold=True, refs=True):
        return self.fill(self.mkp(key), runs, self.cpr(key), keep_bold=keep_bold, refs=refs)

    @staticmethod
    def strip_prefix(runs: list[Run], rx) -> list[Run]:
        runs = [Run(r.text, r.vert, r.bold, r.italic) for r in runs]
        while runs and not runs[0].text.strip():
            runs.pop(0)
        if runs:
            m = rx.match(runs[0].text)
            if m:
                runs[0].text = runs[0].text[m.end():]
        return [r for r in runs if r.text]

    @staticmethod
    def rstrip_runs(runs: list[Run]) -> list[Run]:
        runs = [Run(r.text, r.vert, r.bold, r.italic) for r in runs]
        while runs and not runs[-1].text.rstrip():
            runs.pop()
        if runs:
            runs[-1].text = runs[-1].text.rstrip()
        return runs

    @staticmethod
    def set_cell(tc, paras):
        sl = tc.find(HP + "subList")
        for ch in list(sl):
            sl.remove(ch)
        for p in paras:
            sl.append(p)

    # ------------------------------------------------------------------ template examples
    def _find_examples(self, paras):
        cap_f, cap_t = str(self.sid("figure_caption")), str(self.sid("table_caption"))
        self.fig_src = self.tbl_src = None
        for p in paras:
            for tbl in p.findall(HP + "run/" + HP + "tbl"):
                styles = {x.get("styleIDRef") for x in tbl.iter(HP + "p")}
                if self.fig_src is None and cap_f in styles and tbl.find(".//" + HP + "pic") is not None:
                    self.fig_src = copy.deepcopy(p)
                if self.tbl_src is None and cap_t in styles and tbl.find(".//" + HP + "tbl") is not None:
                    self.tbl_src = copy.deepcopy(p)
        if self.fig_src is None or self.tbl_src is None:
            raise BuildError("양식에서 그림 예시(투명 표+그림번호-설명)나 표 예시(표번호-설명+표)를 찾지 못했습니다.")
        self.pic_src = self.fig_src.find(".//" + HP + "pic")
        self.inner_src = self.tbl_src.find(HP + "run/" + HP + "tbl").find(".//" + HP + "tbl")

    def _caption_row(self, outer, cap_sid):
        trs = outer.findall(HP + "tr")
        for i, tr in enumerate(trs):
            if any(x.get("styleIDRef") == str(cap_sid) for x in tr.iter(HP + "p")):
                return trs, i
        raise BuildError("예시 표에서 캡션 행을 찾지 못했습니다.")

    # ------------------------------------------------------------------ pictures
    def pic_el(self, pic: Picture, max_w: int):
        data = self.docx.read_bytes(pic.target)
        ext = pic.target.rsplit(".", 1)[-1].lower()
        k = len(self.binitems) + 1
        bid = f"image{k}"
        self.binitems.append((bid, f"BinData/{bid}.{ext}", data, MEDIA_TYPES.get(ext, "image/" + ext)))
        w, h = round(pic.cx / EMU_PER_HWPUNIT), round(pic.cy / EMU_PER_HWPUNIT)
        if w > max_w:
            h, w = round(h * max_w / w), max_w
        try:
            from PIL import Image
            pw, ph = Image.open(io.BytesIO(data)).size
            ow, oh = pw * 75, ph * 75
        except Exception:
            ow, oh = w, h
        pe = copy.deepcopy(self.pic_src)
        pe.set("id", self.nid())
        pe.set("instid", str(int(self.nid()) - 1000000000))
        pe.set("numberingType", "NONE")

        def setattrs(el, **kw):
            for a, v in kw.items():
                el.set(a, str(v))
        setattrs(pe.find(HP + "orgSz"), width=ow, height=oh)
        setattrs(pe.find(HP + "curSz"), width=w, height=h)
        setattrs(pe.find(HP + "rotationInfo"), centerX=w // 2, centerY=h // 2)
        setattrs(pe.find(HP + "renderingInfo/" + HC + "scaMatrix"), e1=f"{w / ow:.6f}", e5=f"{h / oh:.6f}")
        ir = pe.find(HP + "imgRect")
        for nm, (x, y) in zip(("pt0", "pt1", "pt2", "pt3"), ((0, 0), (ow, 0), (ow, oh), (0, oh))):
            setattrs(ir.find(HC + nm), x=x, y=y)
        setattrs(pe.find(HP + "imgClip"), left=0, right=ow, top=0, bottom=oh)
        setattrs(pe.find(HP + "imgDim"), dimwidth=ow, dimheight=oh)
        pe.find(HC + "img").set("binaryItemIDRef", bid)
        setattrs(pe.find(HP + "sz"), width=w, height=h)
        return pe, h

    def pics_para(self, pics: list[Picture]):
        p = self.mkp("center")
        r = etree.SubElement(p, HP + "run", charPrIDRef=str(self.cpr("center")))
        gap = 600
        each = (self.max_w - gap * (len(pics) - 1)) // len(pics)
        hmax = 0
        for i, pic in enumerate(pics):
            pe, h = self.pic_el(pic, each)
            r.append(pe)
            if i < len(pics) - 1:
                etree.SubElement(r, HP + "t").text = " "
            hmax = max(hmax, h)
        etree.SubElement(r, HP + "t")
        return p, hmax

    def caption_para(self, key, runs: list[Run]):
        """Caption with the template's automatic number, or - for supplementary numbers such as
        'Figure S2:' - the same shape without auto numbering and the label written out."""
        runs = self.rstrip_runs(runs)
        lead = runs[0].text.lstrip() if runs else ""
        m = self.pat[key].match(lead)
        sm = re.match(r"^\S+?\s*(S\d+)", lead) if m else None
        if not sm:
            return self.para(key, self.strip_prefix(runs, self.pat[key]))
        ppr_el = self.pprops.find(HH + f'paraPr[@id="{self.ppr(key)}"]')
        head = ppr_el.find(HH + "heading")
        if key not in self._unnumbered:
            clone = copy.deepcopy(ppr_el)
            clone.set("id", str(len(self.pprops)))
            clone.find(HH + "heading").attrib.update({"type": "NONE", "idRef": "0", "level": "0"})
            self.pprops.append(clone)
            self.pprops.set("itemCnt", str(len(self.pprops)))
            ph = self.hdr.find(".//" + HH + f'numbering[@id="{head.get("idRef")}"]/' + HH + 'paraHead[@level="1"]')
            fmt = (ph.text or "^1.") if ph is not None else "^1."
            cp = ph.get("charPrIDRef") if ph is not None else None
            label_cp = int(cp) if cp and cp != "4294967295" else self.cpr(key)
            self._unnumbered[key] = (int(clone.get("id")), fmt, label_cp)
        ppr, fmt, label_cp = self._unnumbered[key]
        p = self.mkp(ppr=ppr, sid=self.sid(key))
        self.addrun(p, label_cp, fmt.replace("^1", sm.group(1)) + " ")
        return self.fill(p, self.strip_prefix(runs, self.pat[key]), self.cpr(key))

    def figure_block(self, pics, caption: list[Run], content_para=None):
        blk = copy.deepcopy(self.fig_src)
        outer = blk.find(HP + "run/" + HP + "tbl")
        outer.set("id", self.nid())
        trs, ci = self._caption_row(outer, self.sid("figure_caption"))
        pp, h = content_para if content_para is not None else self.pics_para(pics)
        content = trs[1 - ci].find(HP + "tc")
        self.set_cell(content, [pp])
        content.find(HP + "cellSz").set("height", str(h + 600))
        cap = self.caption_para("figure_caption", caption)
        self.set_cell(trs[ci].find(HP + "tc"), [cap])
        outer.find(HP + "sz").set("height", str(h + 2100))
        self.stats["figures"] += 1
        return blk

    # ------------------------------------------------------------------ tables
    def data_table(self, t: Table, cell_key="table_cell", keep_bold=False):
        tbl = copy.deepcopy(self.inner_src)
        tbl.set("id", self.nid())
        rows = tbl.findall(HP + "tr")
        head_tc = rows[0].find(HP + "tc")
        first_tc = rows[1].find(HP + "tc") if len(rows) > 1 else head_tc
        mid_tc = rows[2].find(HP + "tc") if len(rows) > 3 else first_tc
        last_tc = rows[-1].find(HP + "tc")
        bf = {"head": head_tc.get("borderFillIDRef"), "first": first_tc.get("borderFillIDRef"),
              "mid": mid_tc.get("borderFillIDRef"), "last": last_tc.get("borderFillIDRef")}
        row_h = int(rows[-1].find(HP + "tc/" + HP + "cellSz").get("height"))
        for tr in rows:
            tbl.remove(tr)
        total = int(self.inner_src.find(HP + "sz").get("width"))
        grid = t.grid if sum(t.grid) else [1] * max(c.col + c.colspan for c in t.cells)
        ws = [round(total * g / sum(grid)) for g in grid]
        ws[-1] = total - sum(ws[:-1])
        nrow = t.nrows
        trs = [etree.SubElement(tbl, HP + "tr") for _ in range(nrow)]
        for c in t.cells:
            bottom = c.row + c.rowspan - 1
            if c.row == 0:
                kind, src, key = "head", head_tc, "table_head"
            else:
                kind = "last" if bottom == nrow - 1 else "first" if c.row == 1 else "mid"
                src, key = mid_tc, cell_key
            tc = copy.deepcopy(src)
            tc.set("borderFillIDRef", bf[kind])
            paras = [self.para(key, [Run(r.text, r.vert, keep_bold and r.bold, r.italic) for r in self.rstrip_runs(p.runs)])
                     for p in c.paras] or [self.para(key, [])]
            self.set_cell(tc, paras)
            tc.find(HP + "cellAddr").set("colAddr", str(c.col))
            tc.find(HP + "cellAddr").set("rowAddr", str(c.row))
            tc.find(HP + "cellSpan").set("colSpan", str(c.colspan))
            tc.find(HP + "cellSpan").set("rowSpan", str(c.rowspan))
            tc.find(HP + "cellSz").set("width", str(sum(ws[c.col:c.col + c.colspan])))
            tc.find(HP + "cellSz").set("height", str(row_h * c.rowspan))
            trs[c.row].append(tc)
        for tr in trs:
            if not len(tr):
                tbl.remove(tr)
        tbl.set("rowCnt", str(nrow))
        tbl.set("colCnt", str(len(grid)))
        tbl.find(HP + "sz").set("width", str(total))
        tbl.find(HP + "sz").set("height", str(row_h * nrow))
        return tbl, row_h * nrow

    def table_block(self, caption: list[Run] | None, t: Table):
        inner, h = self.data_table(t)
        pp = self.mkp("center")
        r = etree.SubElement(pp, HP + "run", charPrIDRef=str(self.cpr("center")))
        r.append(inner)
        etree.SubElement(r, HP + "t")
        self.stats["tables"] += 1
        if caption is None:
            return pp
        blk = copy.deepcopy(self.tbl_src)
        outer = blk.find(HP + "run/" + HP + "tbl")
        outer.set("id", self.nid())
        trs, ci = self._caption_row(outer, self.sid("table_caption"))
        cap = self.caption_para("table_caption", caption)
        self.set_cell(trs[ci].find(HP + "tc"), [cap])
        content = trs[1 - ci].find(HP + "tc")
        self.set_cell(content, [pp])
        content.find(HP + "cellSz").set("height", str(h + 600))
        outer.find(HP + "sz").set("height", str(h + 2400))
        return blk

    # ------------------------------------------------------------------ references
    def reference_para(self, runs: list[Run]):
        runs = self.rstrip_runs(runs)
        text = "".join(r.text for r in runs)
        p = self.mkp("reference")
        base = {"plain": self.cpr("reference"), "italic": self.cpr("italic"), "bold": self.cpr("bold")}
        for s, e, kind in reference_spans(text, self.journals):
            off = 0
            for r in runs:
                a, b = max(off, s), min(off + len(r.text), e)
                if a < b:
                    self.addrun(p, self.cp(base[kind], r.vert), text[a:b])
                off += len(r.text)
        self.stats["references"] += 1
        return p

    # ------------------------------------------------------------------ title table
    def _is_guide(self, run) -> bool:
        if run.get("charPrIDRef") == self.guide_cp:
            return True
        return any(t.get("charStyleIDRef") == self.guide_style_id for t in run.findall(HP + "t"))

    def set_runs(self, p, runs: list[Run]):
        """Replace the text of a template paragraph, keeping its controls and first char shape."""
        base = None
        for r in p.findall(HP + "run"):
            if r.find(HP + "ctrl") is not None or r.find(HP + "secPr") is not None:
                continue
            if base is None and r.find(HP + "t") is not None and not self._is_guide(r):
                base = int(r.get("charPrIDRef"))
            p.remove(r)
        if base is None:
            base = self.st_by_id.get(p.get("styleIDRef"), self.cpr("body"))
        for r in self.norm(runs, refs=False):
            self.addrun(p, self.cp(base, r.vert, False, r.italic), r.text)
        if not runs:
            etree.SubElement(p, HP + "run", charPrIDRef=str(base))

    def plain_text(self, p) -> str:
        return "".join(t.text or "" for r in p.findall(HP + "run") if not self._is_guide(r)
                       for t in r.iter(HP + "t")).strip()

    def fill_title_table(self, tbl, front: dict):
        prof = self.profile
        k_ko, k_en, k_au = (str(self.sid(k)) for k in ("title_ko", "title_en", "author"))
        k_ch = str(self.sid("chapter"))
        slots = []
        for p in tbl.iter(HP + "p"):
            s = p.get("styleIDRef")
            if s in (k_ko, k_en, k_au):
                slots.append((p, s))
        order = []
        part = "ko"
        n_au = {"ko": 0, "en": 0}
        for p, s in slots:
            if s == k_ko:
                part = "ko"; order.append((p, "ko_title"))
            elif s == k_en:
                part = "en"; order.append((p, "en_title"))
            else:
                n_au[part] += 1
                order.append((p, f"{part}_{'authors' if n_au[part] == 1 else 'school'}"))
        for p, slot in order:
            self.set_runs(p, front.get(slot, []))
        # abstract headings (chapter style inside the title table): drop the guide text
        for p in tbl.iter(HP + "p"):
            if p.get("styleIDRef") == k_ch:
                self.set_runs(p, [Run(self.plain_text(p))])
        # abstract bodies
        for key, slot in (("abstract_ko", "ko_abstract"), ("abstract_en", "en_abstract")):
            sid = str(self.sid(key))
            for tc in tbl.iter(HP + "tc"):
                old = [p for p in tc.find(HP + "subList").findall(HP + "p")]
                if old and any(p.get("styleIDRef") == sid for p in old):
                    ctrl = old[0].find(HP + "run")
                    ctrl = copy.deepcopy(ctrl) if ctrl is not None and ctrl.find(HP + "ctrl") is not None else None
                    newp = []
                    for i, rr in enumerate(front.get(slot, [])):
                        p = self.mkp(key)
                        if i == 0 and ctrl is not None:
                            p.append(ctrl)
                        self.fill(p, self.rstrip_runs(rr), self.cpr(key))
                        newp.append(p)
                    self.set_cell(tc, newp or [self.mkp(key)])
                    break
        if not front.get("en_abstract"):
            self.warnings.append("영문 초록(Abstract)을 찾지 못했습니다.")

    def split_title_table(self, tbl):
        """Cut the title table in two before the 'Abstract' heading row (an inline table cannot
        break inside a row, so a long abstract would otherwise be clipped at the page bottom)."""
        k_ch = str(self.sid("chapter"))
        trs = tbl.findall(HP + "tr")
        at = None
        for i, tr in enumerate(trs):
            for p in tr.iter(HP + "p"):
                if p.get("styleIDRef") == k_ch and self.pat["abstract_en_heading"].match(self.plain_text(p)):
                    at = i
        if not at:
            return None
        tail = copy.deepcopy(tbl)
        tail.set("id", self.nid())
        for tr in trs[at:]:
            tbl.remove(tr)
        for tr in tail.findall(HP + "tr")[:at]:
            tail.remove(tr)
        for t in (tbl, tail):
            rows = t.findall(HP + "tr")
            for j, tr in enumerate(rows):
                for tc in tr.findall(HP + "tc"):
                    ca = tc.find(HP + "cellAddr")
                    ca.set("rowAddr", str(int(ca.get("rowAddr")) - (at if t is tail else 0)))
            t.set("rowCnt", str(len(rows)))
            t.find(HP + "sz").set("height", str(sum(int(tr.find(HP + "tc/" + HP + "cellSz").get("height")) for tr in rows)))
        p = self.mkp(ppr=self.title_para.get("paraPrIDRef"), sid=self.title_para.get("styleIDRef"))
        r = etree.SubElement(p, HP + "run", charPrIDRef=str(self.cpr("body")))
        r.append(tail)
        etree.SubElement(r, HP + "t")
        return p

    # ------------------------------------------------------------------ front matter (docx side)
    def parse_front(self, blocks) -> dict:
        def text(b):
            return b.text.strip() if isinstance(b, Para) else ""
        i_ko = next((i for i, b in enumerate(blocks) if self.pat["abstract_ko_heading"].match(text(b))), None)
        i_en = next((i for i, b in enumerate(blocks) if self.pat["abstract_en_heading"].match(text(b))), None)
        front = {}
        head_end = i_ko if i_ko is not None else (i_en if i_en is not None else len(blocks))
        heads = [b for b in blocks[:head_end] if isinstance(b, Para) and b.text.strip()]
        if len(heads) >= 6:
            ko, en = heads[:3], heads[3:]
            front["ko_title"], front["ko_authors"], front["ko_school"] = (h.runs for h in ko)
            front["en_authors"], front["en_school"] = en[-2].runs, en[-1].runs
            joined = []
            for h in en[:-2]:
                if joined:
                    joined.append(Run(" "))
                joined.extend(self.rstrip_runs(h.runs))
            front["en_title"] = joined
        else:
            for slot, h in zip(("ko_title", "ko_authors", "ko_school", "en_title", "en_authors", "en_school"), heads):
                front[slot] = h.runs
            self.warnings.append(f"표지 줄이 {len(heads)}개뿐이라 순서대로 채웠습니다. 결과의 제목/저자 칸을 확인하세요.")
        if self.profile.get("join_authors"):
            for slot in ("ko_authors", "en_authors"):
                if slot in front:
                    front[slot] = [Run(self.join_authors("".join(r.text for r in front[slot])))]

        def body_paras(seg):
            out = []
            for b in seg:
                if isinstance(b, Table):
                    for c in sorted(b.cells, key=lambda c: (c.row, c.col)):
                        out.extend(p.runs for p in c.paras if p.text.strip())
                elif isinstance(b, Para) and b.text.strip():
                    out.append(b.runs)
            return out
        if i_ko is not None:
            front["ko_abstract"] = body_paras(blocks[i_ko + 1:i_en if i_en is not None else len(blocks)])
        if i_en is not None:
            front["en_abstract"] = body_paras(blocks[i_en + 1:])
            if front["en_abstract"]:
                self.abstract_en_tail = "".join(r.text for r in front["en_abstract"][-1])
        return front

    def abstract_lines(self, front: dict) -> int:
        """Rough line count of both abstracts, for deciding the title-table split without
        laying the page out: a wide (Hangul/CJK) character counts 1, anything else 1/2."""
        per_line = self.profile.get("abstract_line_units", 62)
        n = 0
        for slot in ("ko_abstract", "en_abstract"):
            for runs in front.get(slot, []):
                u = sum(1 if ord(c) > 0x2000 else 0.5 for r in runs for c in r.text)
                n += max(1, -(-int(u) // per_line))
        return n

    def join_authors(self, s: str) -> str:
        labels = self.profile.get("author_labels", [])
        parts = re.split(r"\s*[,.;·․]\s*", s)
        names = []
        for x in parts:
            for lb in labels:
                x = re.sub(rf"^{re.escape(lb)}\s*", "", x)
            x = x.strip()
            if x:
                names.append(x)
        return self.profile.get("author_separator", "․").join(names)

    # ------------------------------------------------------------------ main
    def heading_kind(self, b: Para) -> str | None:
        k = self.profile.get("word_heading_styles", {}).get(b.style)
        if k:
            return k
        t = b.text.strip()
        if not t or not all(r.bold for r in b.runs if r.text.strip()):
            return None
        for kind in ("chapter", "section", "subsection"):
            if self.pat[kind].match(t):
                return kind
        return None

    def build(self, out_path: str):
        self._equation_para_shape()
        self.st_by_id = {str(v[0]): v[2] for v in self.st.values()}
        tps = self.sec.findall(HP + "p")
        self._find_examples(tps)

        # title paragraph = first paragraph whose table holds the Korean-title style
        k_ko = str(self.sid("title_ko"))
        ti = next((i for i, p in enumerate(tps) if any(x.get("styleIDRef") == k_ko for x in p.iter(HP + "p"))), None)
        blocks = self.docx.blocks()
        first_ch = next((i for i, b in enumerate(blocks) if isinstance(b, Para) and self.heading_kind(b) == "chapter"), 0)
        out = []
        if ti is not None:
            self.title_para = tps[ti]
            tbl = next(t for t in tps[ti].iter(HP + "tbl") if any(x.get("styleIDRef") == k_ko for x in t.iter(HP + "p")))
            front = self.parse_front(blocks[:first_ch])
            self.fill_title_table(tbl, front)
            if self.split_title == "estimate":
                self.split_title = self.abstract_lines(front) > self.profile.get("split_title_lines", 24)
            if self.split_title:
                tail = self.split_title_table(tbl)
                if tail is not None:
                    out.append(tail)
            keep = ti
        else:
            self.warnings.append("양식에서 표지 표를 찾지 못해 표지 내용을 본문으로 넣었습니다.")
            first_ch, keep = 0, 0
        for p in tps[keep + 1:]:
            self.sec.remove(p)

        out.extend(self.body(blocks[first_ch:]))
        for p in out:
            self.sec.append(p)
        for la in list(self.sec.iter(HP + "linesegarray")):
            la.getparent().remove(la)
        self._write(out_path)
        return self.stats

    def body(self, blocks):
        out = []
        in_refs = False
        k = 0
        while k < len(blocks):
            b = blocks[k]
            nxt = blocks[k + 1] if k + 1 < len(blocks) else None
            if isinstance(b, Table):
                if isinstance(nxt, Para) and self.pat["figure_caption"].match(nxt.text.strip()):
                    # a table used as a figure (e.g. code listing) with the caption below it
                    key = "table_cell_left" if "table_cell_left" in self.st else "table_cell"
                    self._literal = True            # code: no V_set -> subscript, no Figure -> Fig
                    inner, h = self.data_table(b, key, keep_bold=True)
                    self._literal = False
                    pp = self.mkp("center")
                    r = etree.SubElement(pp, HP + "run", charPrIDRef=str(self.cpr("center")))
                    r.append(inner)
                    etree.SubElement(r, HP + "t")
                    out.append(self.figure_block(None, nxt.runs, content_para=(pp, h)))
                    k += 2
                else:
                    out.append(self.table_block(None, b))
                    k += 1
                continue
            t = b.text.strip()
            if b.pictures:
                if isinstance(nxt, Para) and self.pat["figure_caption"].match(nxt.text.strip()):
                    out.append(self.figure_block(b.pictures, nxt.runs))
                    k += 2
                else:
                    out.append(self.pics_para(b.pictures)[0])
                    k += 1
                if t:
                    out.append(self.para("body", self.rstrip_runs(b.runs)))
                continue
            if self.pat["table_caption"].match(t) and isinstance(nxt, Table):
                out.append(self.table_block(b.runs, nxt))
                k += 2
                continue
            kind = self.heading_kind(b)
            runs = self.rstrip_runs([Run(r.text.replace("\t", " ") if kind else r.text, r.vert, r.bold, r.italic) for r in b.runs])
            if kind == "chapter":
                if self.profile.get("spacer_before_chapter"):
                    out.append(self.para("spacer", []))
                out.append(self.para("chapter", self.strip_prefix(runs, re.compile(r"\s*")), keep_bold=False))
                in_refs = bool(self.pat["references_chapter"].search(t))
            elif kind in ("section", "subsection"):
                out.append(self.para(kind, self.strip_prefix(runs, re.compile(r"\s*")), keep_bold=False))
            elif b.text.startswith("\t") and re.search(r"\t\s*\(\d+\)\s*$", b.text):
                out.append(self.equation(b.runs))
            elif in_refs and self.pat["reference_item"].match(t):
                out.append(self.reference_para(b.runs))
            else:
                runs = [Run(r.text.replace("\t", ""), r.vert, r.bold, r.italic) for r in b.runs]
                out.append(self.para("body", self.strip_prefix(self.rstrip_runs(runs), re.compile(r"\s*"))))
                self.stats["paragraphs"] += 1
            k += 1
        return out

    def equation(self, runs: list[Run]):
        text = "".join(r.text for r in runs)
        m = re.search(r"\t\s*(\(\d+\))\s*$", text)
        lead = len(text) - len(text.lstrip("\t"))
        body, pos = [], 0
        for r in runs:
            a, b = max(pos, lead), min(pos + len(r.text), m.start())
            if a < b:
                body.append(Run(text[a:b].replace("\t", " "), r.vert, r.bold, r.italic))
            pos += len(r.text)
        p = self.mkp(ppr=self.eq_ppr, sid=self.sid("body"))
        base = self.cpr("body")
        self.addrun(p, base, "\t")
        self.fill(p, self.rstrip_runs(body), base)
        self.addrun(p, base, "\t" + m.group(1))
        self.stats["equations"] += 1
        return p

    # ------------------------------------------------------------------ output
    def _write(self, out_path):
        man = self.hpf.find(OPF + "manifest")
        for it in list(man):
            if it.get("href", "").startswith("BinData/"):
                man.remove(it)
        anchor = man.find(OPF + 'item[@id="header"]')
        pos = list(man).index(anchor) + 1 if anchor is not None else 0
        for j, (bid, zn, _, mt) in enumerate(self.binitems):
            it = etree.Element(OPF + "item", id=bid, href=zn)
            it.set("media-type", mt)
            it.set("isEmbeded", "1")
            man.insert(pos + j, it)

        def ser(e):
            return etree.tostring(e, xml_declaration=True, encoding="UTF-8", standalone=True)
        repl = {"Contents/section0.xml": ser(self.sec), "Contents/header.xml": ser(self.hdr),
                "Contents/content.hpf": ser(self.hpf)}
        names = self.tz.namelist()
        with zipfile.ZipFile(out_path, "w") as zo:
            if "mimetype" in names:                         # must be first and stored
                zo.writestr(zipfile.ZipInfo("mimetype"), self.tz.read("mimetype"), compress_type=zipfile.ZIP_STORED)
            for n in names:
                if n == "mimetype" or n.startswith("BinData/"):
                    continue
                zo.writestr(n, repl.get(n, self.tz.read(n)), compress_type=zipfile.ZIP_DEFLATED)
            for _, zn, data, _ in self.binitems:
                zo.writestr(zn, data, compress_type=zipfile.ZIP_DEFLATED)
