#!/usr/bin/env python3
"""
build_report.py - Markdown -> Thai academic report (.docx)

Usage:
  python build_report.py report.md -o report.docx [--profile report-th|thesis-th|path.json]

Why this exists: Thai Word documents break in predictable ways (the complex-script font
and size are set separately from the Latin ones, Thai justification is a different
alignment value, page numbers need Thai-letter formats, headings fed by hand-typed
numbers drift). This builder sets every one of those explicitly, so the file looks the
same on every machine that has the font installed.

Markdown subset (see references/markdown-syntax.md for the full list):
  front matter (--- ... ---), # / ## / ### headings with {-} {front} {appendix},
  **bold** *italic* `code` ^sup^ ~sub~ [text](url), bullet/numbered lists (3 levels),
  pipe tables with "Table: caption" line above, ![caption](img.png){width=12cm},
  > block quote, ``` code ```, $$ latex $$ equations (needs pandoc),
  <!-- pagebreak -->, "ที่มา:" / "Source:" note lines.
"""
import argparse
import copy
import json
import os
import re
import subprocess
import sys
import tempfile
import zipfile
import datetime
from pathlib import Path

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_BREAK, WD_LINE_SPACING
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt

THAI_RE = re.compile(r"[฀-๿]")
THAI_LEADING_VOWELS = "เแโใไ"
APPENDIX_LETTERS = "กขคงจฉชซฌญดตถทธนบปผพภมยรลวศษสหอฮ"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
SCRIPT_DIR = Path(__file__).resolve().parent
PROFILE_DIR = SCRIPT_DIR.parent / "profiles"


# ----------------------------------------------------------------------------- utils
def deep_merge(a, b):
    out = copy.deepcopy(a)
    for k, v in b.items():
        if isinstance(v, dict) and isinstance(out.get(k), dict):
            out[k] = deep_merge(out[k], v)
        else:
            out[k] = v
    return out


def load_profile(name_or_path):
    base = json.loads((PROFILE_DIR / "report-th.json").read_text(encoding="utf-8"))
    if not name_or_path or name_or_path == "report-th":
        return base
    p = Path(name_or_path)
    if not p.exists():
        p = PROFILE_DIR / (name_or_path if name_or_path.endswith(".json") else name_or_path + ".json")
    if not p.exists():
        sys.exit(f"ไม่พบ profile: {name_or_path}")
    return deep_merge(base, json.loads(p.read_text(encoding="utf-8")))


def cm_to_twips(cm):
    return int(round(cm * 566.929))


def join_lines(lines):
    """Join soft-wrapped markdown lines. Thai has no spaces, so never insert one between Thai chars."""
    out = lines[0].strip()
    for ln in lines[1:]:
        ln = ln.strip()
        if not ln:
            continue
        if out and THAI_RE.match(out[-1]) and THAI_RE.match(ln[0]):
            out += ln
        else:
            out += " " + ln
    return out


def parse_front_matter(text):
    fm = {}
    if not text.startswith("---"):
        return fm, text
    lines = text.split("\n")
    end = None
    for i in range(1, len(lines)):
        if lines[i].strip() == "---":
            end = i
            break
    if end is None:
        return fm, text
    cur = None
    for ln in lines[1:end]:
        if not ln.strip() or ln.strip().startswith("#"):
            continue
        m = re.match(r"^\s+-\s+(.*)$", ln)
        if m and cur:
            fm.setdefault(cur, [])
            if not isinstance(fm[cur], list):
                fm[cur] = []
            fm[cur].append(m.group(1).strip())
            continue
        m = re.match(r"^([A-Za-z_][\w-]*)\s*:\s*(.*)$", ln)
        if m:
            cur = m.group(1)
            val = m.group(2).strip().strip('"').strip("'")
            if val.lower() in ("true", "yes"):
                val = True
            elif val.lower() in ("false", "no"):
                val = False
            fm[cur] = val if val != "" else []
    return fm, "\n".join(lines[end + 1:])


# ----------------------------------------------------------------------------- xml helpers
def make_rpr(font, size=None, bold=False, italic=False, color=None, lang=False):
    rpr = OxmlElement("w:rPr")
    rf = OxmlElement("w:rFonts")
    for a in ("ascii", "hAnsi", "eastAsia", "cs"):
        rf.set(qn("w:" + a), font)
    rpr.append(rf)
    if bold:
        rpr.append(OxmlElement("w:b"))
        rpr.append(OxmlElement("w:bCs"))
    if italic:
        rpr.append(OxmlElement("w:i"))
        rpr.append(OxmlElement("w:iCs"))
    c = OxmlElement("w:color")
    c.set(qn("w:val"), color or "000000")
    rpr.append(c)
    if size:
        for tag in ("w:sz", "w:szCs"):          # szCs = size of Thai (complex-script) text
            s = OxmlElement(tag)
            s.set(qn("w:val"), str(int(round(size * 2))))
            rpr.append(s)
    if lang:
        lg = OxmlElement("w:lang")
        lg.set(qn("w:val"), "en-US")
        lg.set(qn("w:eastAsia"), "th-TH")
        lg.set(qn("w:bidi"), "th-TH")
        rpr.append(lg)
    return rpr


def insert_before_any(parent, new, successors):
    for tag in successors:
        el = parent.find(qn(tag))
        if el is not None:
            el.addprevious(new)
            return
    parent.append(new)


def set_jc(pPr, val):
    jc = pPr.get_or_add_jc()
    jc.set(qn("w:val"), val)


def add_fld_char(p_el, kind):
    r = OxmlElement("w:r")
    f = OxmlElement("w:fldChar")
    f.set(qn("w:fldCharType"), kind)
    r.append(f)
    p_el.append(r)


def add_field(paragraph, instr, placeholder="", bold=False):
    p = paragraph._p
    add_fld_char(p, "begin")
    r = OxmlElement("w:r")
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instr} "
    r.append(it)
    p.append(r)
    add_fld_char(p, "separate")
    run = paragraph.add_run(placeholder)
    if bold:
        set_run_style(run, bold=True)
    add_fld_char(p, "end")
    return run


def set_run_style(run, bold=False, italic=False):
    """Bold/italic for BOTH Latin (b/i) and Thai complex-script (bCs/iCs) text."""
    if bold:
        run.bold = True
        rpr = run._r.rPr
        if rpr.find(qn("w:bCs")) is None:
            rpr.find(qn("w:b")).addnext(OxmlElement("w:bCs"))
    if italic:
        run.italic = True
        rpr = run._r.rPr
        if rpr.find(qn("w:iCs")) is None:
            rpr.find(qn("w:i")).addnext(OxmlElement("w:iCs"))


def add_hyperlink(paragraph, text, url):
    r_id = paragraph.part.relate_to(url, RT.HYPERLINK, is_external=True)
    h = OxmlElement("w:hyperlink")
    h.set(qn("r:id"), r_id)
    r = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    col = OxmlElement("w:color")
    col.set(qn("w:val"), "0563C1")
    u = OxmlElement("w:u")
    u.set(qn("w:val"), "single")
    rpr.append(col)
    rpr.append(u)
    r.append(rpr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    h.append(r)
    paragraph._p.append(h)


INLINE_RE = re.compile(
    r"(\*\*\*(?P<bi>.+?)\*\*\*"
    r"|\*\*(?P<b>.+?)\*\*"
    r"|\*(?=\S)(?P<i>[^*]+?)(?<=\S)\*"
    r"|`(?P<c>[^`]+)`"
    r"|\[(?P<lt>[^\]]+)\]\((?P<lu>[^)\s]+)\)"
    r"|\^(?P<sup>[^^\s]+)\^"
    r"|~(?P<sub>[^~\s]+)~"
    r"|(?P<br><br\s*/?>))"
)


def parse_inline(text):
    pos = 0
    out = []
    for m in INLINE_RE.finditer(text):
        if m.start() > pos:
            out.append(("t", text[pos:m.start()], {}))
        if m.group("bi"):
            out.append(("t", m.group("bi"), {"b": 1, "i": 1}))
        elif m.group("b"):
            out.append(("t", m.group("b"), {"b": 1}))
        elif m.group("i"):
            out.append(("t", m.group("i"), {"i": 1}))
        elif m.group("c"):
            out.append(("t", m.group("c"), {"code": 1}))
        elif m.group("lt"):
            out.append(("link", m.group("lt"), {"url": m.group("lu")}))
        elif m.group("sup"):
            out.append(("t", m.group("sup"), {"sup": 1}))
        elif m.group("sub"):
            out.append(("t", m.group("sub"), {"sub": 1}))
        elif m.group("br"):
            out.append(("br", "", {}))
        pos = m.end()
    if pos < len(text):
        out.append(("t", text[pos:], {}))
    return out


# ----------------------------------------------------------------------------- block parser
def parse_attrs(s):
    if not s:
        return {}
    items = re.split(r"[\s,]+", s.strip("{} "))
    attrs = {}
    for it in items:
        it = it.strip(".#")
        if not it:
            continue
        if "=" in it:
            k, v = it.split("=", 1)
            attrs[k] = v
        else:
            attrs[it] = True
    return attrs


def split_row(line):
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|") and not s.endswith("\\|"):
        s = s[:-1]
    return [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", s)]


SEP_RE = re.compile(r"^\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?\s*$")
LIST_RE = re.compile(r"^(\s*)([-*+]|\d+[.)])\s+(.*)$")


def parse_blocks(text):
    lines = text.split("\n")
    i = 0
    blocks, para = [], []
    pending_caption = None
    warnings = []

    def flush():
        if para:
            blocks.append({"t": "para", "text": join_lines(para)})
            para.clear()

    while i < len(lines):
        raw = lines[i].rstrip()
        s = raw.strip()
        if not s:
            flush()
            i += 1
            continue
        if s.startswith("```"):
            flush()
            i += 1
            buf = []
            while i < len(lines) and not lines[i].strip().startswith("```"):
                buf.append(lines[i].rstrip("\n"))
                i += 1
            i += 1
            blocks.append({"t": "code", "lines": buf})
            continue
        if re.match(r"^<!--\s*page-?break\s*-->$", s):
            flush()
            blocks.append({"t": "pagebreak"})
            i += 1
            continue
        if s.startswith("<!--"):
            flush()
            while i < len(lines) and "-->" not in lines[i]:
                i += 1
            i += 1
            continue
        m = re.match(r"^(#{1,4})\s+(.*?)\s*(\{[^}]*\})?\s*$", raw)
        if m:
            flush()
            blocks.append({"t": "h", "level": len(m.group(1)), "text": m.group(2), "attrs": parse_attrs(m.group(3))})
            i += 1
            continue
        if s.startswith("$$"):
            flush()
            body = s[2:]
            if body.endswith("$$") and len(body) >= 2:
                tex = body[:-2]
                i += 1
            else:
                buf = [body] if body else []
                i += 1
                while i < len(lines) and "$$" not in lines[i]:
                    buf.append(lines[i])
                    i += 1
                if i < len(lines):
                    buf.append(lines[i].split("$$")[0])
                i += 1
                tex = "\n".join(buf)
            blocks.append({"t": "eq", "tex": tex.strip()})
            continue
        if s.startswith("|") and i + 1 < len(lines) and SEP_RE.match(lines[i + 1].strip()):
            flush()
            header = split_row(s)
            aligns = []
            for c in split_row(lines[i + 1]):
                c = c.strip()
                aligns.append("center" if c.startswith(":") and c.endswith(":") else "right" if c.endswith(":") else "left")
            i += 2
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(split_row(lines[i]))
                i += 1
            blocks.append({"t": "table", "header": header, "aligns": aligns, "rows": rows, "caption": pending_caption})
            pending_caption = None
            continue
        m = re.match(r"^(?:Table|ตาราง)\s*:\s*(.+)$", s)
        if m:
            flush()
            if pending_caption:
                warnings.append(f"caption ตารางไม่มีตารางตามหลัง: {pending_caption}")
            pending_caption = m.group(1).strip()
            i += 1
            continue
        m = re.match(r"^!\[(.*?)\]\((.+?)\)\s*(\{[^}]*\})?$", s)
        if m:
            flush()
            blocks.append({"t": "img", "caption": m.group(1).strip(), "path": m.group(2).strip(), "attrs": parse_attrs(m.group(3))})
            i += 1
            continue
        if s.startswith(">"):
            flush()
            buf = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                buf.append(lines[i].strip().lstrip(">").strip())
                i += 1
            blocks.append({"t": "quote", "text": join_lines(buf)})
            continue
        m = LIST_RE.match(raw)
        if m:
            flush()
            items = []
            while i < len(lines):
                mm = LIST_RE.match(lines[i].rstrip())
                if not mm:
                    # continuation line (indented, non-empty) belongs to previous item
                    if lines[i].startswith("  ") and lines[i].strip() and items:
                        items[-1]["text"] = join_lines([items[-1]["text"], lines[i]])
                        i += 1
                        continue
                    break
                items.append({"indent": len(mm.group(1).replace("\t", "    ")),
                              "ordered": bool(re.match(r"\d", mm.group(2))),
                              "text": mm.group(3).strip()})
                i += 1
            blocks.append({"t": "list", "items": items})
            continue
        para.append(raw)
        i += 1
    flush()
    if pending_caption:
        warnings.append(f"caption ตารางไม่มีตารางตามหลัง: {pending_caption}")
    return blocks, warnings


# ----------------------------------------------------------------------------- builder
class Builder:
    def __init__(self, prof, base_dir, fm):
        self.pf = prof
        self.base = Path(base_dir)
        self.fm = fm
        self.doc = Document()
        self.pending_break = False
        self.tbl_n = 0
        self.fig_n = 0
        self.ch = 0
        self.h2 = 0
        self.h3 = 0
        self.appx = 0
        self.sec_count = 0
        self.warn = []
        self.font = prof["font"]["name"]
        self.sz = prof["size"]
        self.text_width_twips = None
        self._num_next = None
        self.setup()

    # ---- document-level setup
    def setup(self):
        d = self.doc
        pg = self.pf["page"]
        sec = d.sections[0]
        self.apply_page(sec)
        self.text_width_twips = cm_to_twips(21.0 - pg["left_cm"] - pg["right_cm"])

        # docDefaults: remove theme fonts, set Thai-aware fonts + language
        dd = d.styles.element.find(qn("w:docDefaults"))
        if dd is not None:
            rpr_def = dd.find(qn("w:rPrDefault"))
            if rpr_def is None:
                rpr_def = OxmlElement("w:rPrDefault")
                dd.insert(0, rpr_def)
            for ch in list(rpr_def):
                rpr_def.remove(ch)
            rpr_def.append(make_rpr(self.font, self.sz["body"], lang=True))

        self.define_styles()
        self.define_numbering()
        self.define_toc_styles()
        self.patch_settings()
        self.patch_font_table()
        cp = d.core_properties
        cp.title = str(self.fm.get("title", ""))
        authors = self.fm.get("authors") or []
        if isinstance(authors, list) and authors:
            cp.author = authors[0].split("|")[0].strip()
        cp.language = "th-TH"
        cp.created = datetime.datetime.now()

    def apply_page(self, sec):
        pg = self.pf["page"]
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(pg["top_cm"])
        sec.bottom_margin = Cm(pg["bottom_cm"])
        sec.left_margin = Cm(pg["left_cm"])
        sec.right_margin = Cm(pg["right_cm"])
        sec.header_distance = Cm(pg["header_cm"])
        sec.footer_distance = Cm(pg["footer_cm"])

    def style_rpr(self, style, size, bold=False, italic=False, font=None):
        el = style.element
        old = el.find(qn("w:rPr"))
        if old is not None:
            el.remove(old)
        el.append(make_rpr(font or self.font, size, bold, italic))

    def get_style(self, name, base="Normal"):
        styles = self.doc.styles
        try:
            return styles[name]
        except KeyError:
            s = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
            s.base_style = styles[base]
            s.quick_style = True
            return s

    def fmt(self, style, size, bold=False, italic=False, align="left", first=0.0, left=0.0,
            before=0, after=0, line=None, keep_next=False, keep_lines=False, font=None, right=0.0):
        self.style_rpr(style, size, bold, italic, font)
        pf = style.paragraph_format
        pf.first_line_indent = Cm(first)
        pf.left_indent = Cm(left)
        pf.right_indent = Cm(right)
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        pf.line_spacing = line if line else self.pf["paragraph"]["line_spacing"]
        pf.keep_with_next = keep_next
        pf.keep_together = keep_lines
        pf.widow_control = True
        set_jc(style.element.get_or_add_pPr(), align)

    def define_styles(self):
        S = self.doc.styles
        P = self.pf
        sz = self.sz
        hd = P["heading"]
        para = P["paragraph"]
        body_align = para["alignment"]
        self.fmt(S["Normal"], sz["body"], align="left", after=0)
        self.fmt(self.get_style("ThaiBody"), sz["body"], align=body_align, first=para["first_line_cm"],
                 before=para["space_before_pt"], after=para["space_after_pt"])
        self.fmt(self.get_style("ThaiList"), sz["body"], align="left", after=3)
        self.fmt(S["Heading 1"], sz["h1"], bold=True, align=hd["h1_align"], before=0, after=hd["h1_space_after"],
                 keep_next=True, keep_lines=True)
        S["Heading 1"].paragraph_format.page_break_before = True
        self.fmt(S["Heading 2"], sz["h2"], bold=True, align="left", before=hd["h2_space_before"],
                 after=hd["h2_space_after"], keep_next=True, keep_lines=True)
        self.fmt(S["Heading 3"], sz["h3"], bold=True, align="left", before=hd["h3_space_before"],
                 after=hd["h3_space_after"], keep_next=True, keep_lines=True)
        self.fmt(S["Heading 4"], sz["h3"], bold=True, italic=True, align="left", before=6, after=3,
                 keep_next=True, keep_lines=True)
        cap = S["Caption"]
        self.fmt(cap, sz["caption"], align="left", before=6, after=6, keep_lines=True)
        self.fmt(self.get_style("SourceNote"), sz["note"], align="left", before=2, after=8)
        self.fmt(self.get_style("TableText"), sz["table"], align="left", before=2, after=2, keep_lines=True)
        self.fmt(self.get_style("ThaiQuote"), sz["body"], align=body_align, left=1.27, right=1.27, after=6)
        self.fmt(self.get_style("CodeBlock"), 12, align="left", left=0.5, after=0, font=P["font"]["code"])
        self.fmt(self.get_style("Reference"), sz["body"], align="left", first=-1.27, left=1.27, after=6)
        self.fmt(self.get_style("FrontTitle"), sz["h1"], bold=True, align="center", after=12, keep_next=True)
        self.doc.styles["FrontTitle"].paragraph_format.page_break_before = True
        self.fmt(self.get_style("CoverLine"), sz["cover"], align="center", after=0)
        self.fmt(self.get_style("CoverTitle"), sz["cover_title"], bold=True, align="center", after=0)
        self.fmt(self.get_style("EquationLine"), sz["body"], align="center", before=6, after=6)
        hdr_sz = sz["page_number"]
        for nm in ("Header", "Footer"):
            self.fmt(S[nm], hdr_sz, align="right" if nm == "Header" else "center", after=0)

    def define_toc_styles(self):
        el = self.doc.styles.element
        w = self.text_width_twips
        specs = [("TOC1", "toc 1", 0), ("TOC2", "toc 2", 454), ("TOC3", "toc 3", 908), ("TableofFigures", "table of figures", 0)]
        size = int(self.sz["toc"] * 2)
        for sid, name, ind in specs:
            if el.xpath(f"w:style[@w:styleId='{sid}']"):
                continue
            xml = (
                f'<w:style {nsdecls("w")} w:type="paragraph" w:styleId="{sid}">'
                f'<w:name w:val="{name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/>'
                f'<w:uiPriority w:val="39"/><w:unhideWhenUsed/>'
                f'<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="{w}"/></w:tabs>'
                f'<w:spacing w:before="0" w:after="60"/><w:ind w:left="{ind}"/><w:jc w:val="left"/></w:pPr>'
                f'<w:rPr><w:rFonts w:ascii="{self.font}" w:hAnsi="{self.font}" w:eastAsia="{self.font}" w:cs="{self.font}"/>'
                f'<w:sz w:val="{size}"/><w:szCs w:val="{size}"/></w:rPr></w:style>'
            )
            el.append(parse_xml(xml))

    def define_numbering(self):
        num_el = self.doc.part.numbering_part.element
        bullets = [("", "Symbol"), ("o", "Courier New"), ("", "Wingdings")]
        lv = []
        for i, (ch, fnt) in enumerate(bullets):
            left = 1077 + 360 * i
            lv.append(
                f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="{ch}"/>'
                f'<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{left}" w:hanging="360"/></w:pPr>'
                f'<w:rPr><w:rFonts w:ascii="{fnt}" w:hAnsi="{fnt}" w:hint="default"/></w:rPr></w:lvl>'
            )
        bullet_xml = (f'<w:abstractNum {nsdecls("w")} w:abstractNumId="90"><w:multiLevelType w:val="hybridMultilevel"/>'
                      + "".join(lv) + "</w:abstractNum>")
        fmts = [("decimal", "%1."), ("thaiLetters", "%2."), ("decimal", "(%3)")]
        lv = []
        for i, (nf, txt) in enumerate(fmts):
            left = 1077 + 360 * i
            lv.append(
                f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{nf}"/><w:lvlText w:val="{txt}"/>'
                f'<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{left}" w:hanging="360"/></w:pPr></w:lvl>'
            )
        ordered_xml = (f'<w:abstractNum {nsdecls("w")} w:abstractNumId="91"><w:multiLevelType w:val="hybridMultilevel"/>'
                       + "".join(lv) + "</w:abstractNum>")
        first_num = num_el.find(qn("w:num"))
        for xml in (bullet_xml, ordered_xml):
            node = parse_xml(xml)
            if first_num is not None:
                first_num.addprevious(node)
            else:
                num_el.append(node)
        ids = [int(n.get(qn("w:numId"))) for n in num_el.findall(qn("w:num"))]
        self._num_next = (max(ids) if ids else 0) + 1
        self.bullet_num = self.new_num(90, restart=False)

    def new_num(self, abstract_id, restart=True):
        num_el = self.doc.part.numbering_part.element
        nid = self._num_next
        self._num_next += 1
        ov = "".join(f'<w:lvlOverride w:ilvl="{i}"><w:startOverride w:val="1"/></w:lvlOverride>' for i in range(3)) if restart else ""
        num_el.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{nid}"><w:abstractNumId w:val="{abstract_id}"/>{ov}</w:num>'))
        return nid

    def patch_settings(self):
        st = self.doc.settings.element
        uf = OxmlElement("w:updateFields")
        uf.set(qn("w:val"), "true")
        insert_before_any(st, uf, ["w:hdrShapeDefaults", "w:footnotePr", "w:endnotePr", "w:compat", "w:docVars", "w:rsids",
                                   "m:mathPr", "w:attachedSchema", "w:themeFontLang", "w:clrSchemeMapping",
                                   "w:doNotIncludeSubdocsInStats", "w:doNotAutoCompressPictures", "w:forceUpgrade",
                                   "w:captions", "w:readModeInkLockDown", "w:smartTagType", "w:schemaLibrary",
                                   "w:shapeDefaults", "w:doNotEmbedSmartTags", "w:decimalSymbol", "w:listSeparator"])
        zm = st.find(qn("w:zoom"))
        if zm is not None and zm.get(qn("w:percent")) is None:
            zm.set(qn("w:percent"), "100")
        tfl = st.find(qn("w:themeFontLang"))
        if tfl is not None:
            tfl.set(qn("w:bidi"), "th-TH")

    def patch_font_table(self):
        try:
            for part in self.doc.part.package.iter_parts():
                if str(part.partname) == "/word/fontTable.xml":
                    xml = part.blob.decode("utf-8")
                    name = self.font
                    if f'w:name="{name}"' not in xml:
                        alt = self.pf["font"].get("alt_name", "")
                        entry = (f'<w:font w:name="{name}"><w:altName w:val="{alt}"/><w:charset w:val="DE"/>'
                                 f'<w:family w:val="swiss"/><w:pitch w:val="variable"/></w:font>')
                        xml = xml.replace("</w:fonts>", entry + "</w:fonts>")
                        part._blob = xml.encode("utf-8")
        except Exception as e:  # never fail the build for this
            self.warn.append(f"font table not patched: {e}")

    # ---- sections
    def begin_section(self, kind):
        d = self.doc
        if self.sec_count == 0:
            sec = d.sections[0]
        else:
            sec = d.add_section(WD_SECTION.NEW_PAGE)
        self.sec_count += 1
        self.apply_page(sec)
        numcfg = self.pf["numbering"]
        sectPr = sec._sectPr
        for old in sectPr.findall(qn("w:pgNumType")):
            sectPr.remove(old)
        fmt = None
        if kind == "front":
            fmt = numcfg["front"]
        elif kind == "body":
            fmt = "decimal"
        show = kind in ("front", "body") and fmt != "none"
        if kind != "cover" and fmt and fmt != "none":
            pn = OxmlElement("w:pgNumType")
            pn.set(qn("w:fmt"), fmt)
            pn.set(qn("w:start"), "1")
            insert_before_any(sectPr, pn, ["w:cols", "w:formProt", "w:vAlign", "w:noEndnote", "w:titlePg",
                                           "w:textDirection", "w:bidi", "w:rtlGutter", "w:docGrid"])
        pos = numcfg.get("position", "header-right")
        for part_name in ("header", "footer"):
            part = getattr(sec, part_name)
            part.is_linked_to_previous = False
            if show and ((part_name == "header" and pos == "header-right") or (part_name == "footer" and pos == "footer-center")):
                p = part.paragraphs[0]
                p.style = d.styles["Header" if part_name == "header" else "Footer"]
                add_field(p, "PAGE", "1")
        return sec

    # ---- primitives
    def new_par(self, style, text=None):
        p = self.doc.add_paragraph(style=style)
        if self.pending_break:
            p.paragraph_format.page_break_before = True
            self.pending_break = False
        if getattr(self, "after_table", False):
            self.after_table = False
            if style != "SourceNote":
                p.paragraph_format.space_before = Pt(8)
        if text is not None:
            self.add_inline(p, text)
        return p

    def add_inline(self, p, text, bold=False, italic=False):
        for kind, t, f in parse_inline(text):
            if kind == "br":
                p.add_run().add_break(WD_BREAK.LINE)
                continue
            if kind == "link":
                add_hyperlink(p, t, f["url"])
                continue
            r = p.add_run(t)
            if bold or f.get("b"):
                set_run_style(r, bold=True)
            if italic or f.get("i"):
                set_run_style(r, italic=True)
            if f.get("code"):
                rpr = r._r.get_or_add_rPr()
                rf = rpr.find(qn("w:rFonts"))
                if rf is None:
                    rf = OxmlElement("w:rFonts")
                    rpr.insert(0, rf)
                for a in ("ascii", "hAnsi", "eastAsia", "cs"):
                    rf.set(qn("w:" + a), self.pf["font"]["code"])
            if f.get("sup"):
                r.font.superscript = True
            if f.get("sub"):
                r.font.subscript = True

    def caption_par(self, label, seq, number, text, align, keep_next):
        p = self.new_par("Caption")
        set_jc(p._p.get_or_add_pPr(), align)
        p.paragraph_format.keep_with_next = keep_next
        r = p.add_run(label + " ")
        set_run_style(r, bold=True)
        add_field(p, f"SEQ {seq} \\* ARABIC", str(number), bold=True)
        if text:
            self.add_inline(p, " " + text)
        return p

    # ---- block renderers
    def r_heading(self, b, kind):
        lvl, text, attrs = b["level"], b["text"], b["attrs"]
        P = self.pf
        if lvl == 1:
            self.h2 = self.h3 = 0
            p = self.new_par("Heading 1")
            if "appendix" in attrs:
                self.appx += 1
                letter = APPENDIX_LETTERS[(self.appx - 1) % len(APPENDIX_LETTERS)]
                p.add_run(f'{P["labels"]["appendix"]} {letter}')
                p.add_run().add_break(WD_BREAK.LINE)
                self.add_inline(p, text)
            elif kind == "body" and "-" not in attrs and text not in P["references_titles"]:
                self.ch += 1
                p.add_run(f'{P["heading"]["chapter_label"]} {self.ch}')
                p.add_run().add_break(WD_BREAK.LINE)
                self.add_inline(p, text)
            else:
                self.add_inline(p, text)
            return
        numbered = kind == "body" and self.ch > 0 and not self.in_unnumbered and P["heading"]["number_h2"]
        if lvl == 2:
            self.h2 += 1
            self.h3 = 0
            label = f"{self.ch}.{self.h2} " if numbered else ""
            p = self.new_par("Heading 2")
        elif lvl == 3:
            self.h3 += 1
            label = f"{self.ch}.{self.h2}.{self.h3} " if numbered else ""
            p = self.new_par("Heading 3")
        else:
            label = ""
            p = self.new_par("Heading 4")
        self.add_inline(p, label + text)

    def r_para(self, b):
        t = b["text"]
        if re.match(r"^(ที่มา|หมายเหตุ|Source|Note)\s*[:：]", t):
            p = self.new_par("SourceNote")
            m = re.match(r"^([^:：]+[:：])\s*(.*)$", t)
            r = p.add_run(m.group(1) + " ")
            set_run_style(r, italic=True)
            self.add_inline(p, m.group(2))
            return
        style = "Reference" if self.in_refs else "ThaiBody"
        self.new_par(style, t)

    def r_list(self, b):
        stack = []
        ordered_num = None
        for it in b["items"]:
            while stack and it["indent"] < stack[-1]:
                stack.pop()
            if not stack or it["indent"] > stack[-1]:
                stack.append(it["indent"])
            lvl = min(len(stack) - 1, 2)
            if it["ordered"]:
                if ordered_num is None:
                    ordered_num = self.new_num(91, restart=True)   # one numId per list => numbering restarts per list
                num_id = ordered_num
            else:
                num_id = self.bullet_num
            p = self.new_par("ThaiList", it["text"])
            numPr = p._p.get_or_add_pPr().get_or_add_numPr()
            numPr.get_or_add_ilvl().val = lvl
            numPr.get_or_add_numId().val = num_id

    def col_widths(self, header, rows):
        n = len(header)
        score = []
        for c in range(n):
            lens = [len(header[c])] + [len(r[c]) if c < len(r) else 0 for r in rows]
            score.append(max(6, min(45, max(lens) * 0.8 + 4)))
        tot = sum(score)
        w = [int(self.text_width_twips * s / tot) for s in score]
        w[-1] += self.text_width_twips - sum(w)
        return w

    def r_table(self, b):
        self.tbl_n += 1
        cap = b["caption"]
        P = self.pf
        if cap is not None:
            self.caption_par(P["caption"]["table_label"], "Table", self.tbl_n, cap, P["caption"]["table_align"], True)
        else:
            self.warn.append(f"ตารางที่ {self.tbl_n} ไม่มี caption (เพิ่มบรรทัด 'Table: ...' เหนือตาราง)")
        header, rows, aligns = b["header"], b["rows"], b["aligns"]
        ncol = len(header)
        tbl = self.doc.add_table(rows=1 + len(rows), cols=ncol)
        widths = self.col_widths(header, rows)
        three = P["table"]["style"] == "three-line"
        tblPr = tbl._tbl.tblPr
        for ch in list(tblPr):
            tblPr.remove(ch)
        edges = []
        for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
            if three:
                spec = 'w:val="single" w:sz="8" w:space="0" w:color="000000"' if e in ("top", "bottom") else 'w:val="nil"'
            else:
                spec = 'w:val="single" w:sz="4" w:space="0" w:color="000000"'
            edges.append(f"<w:{e} {spec}/>")
        tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{self.text_width_twips}" w:type="dxa"/>'))
        tblPr.append(parse_xml(f'<w:jc {nsdecls("w")} w:val="center"/>'))
        tblPr.append(parse_xml(f'<w:tblBorders {nsdecls("w")}>{"".join(edges)}</w:tblBorders>'))
        tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
        tblPr.append(parse_xml(f'<w:tblCellMar {nsdecls("w")}><w:top w:w="40" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>'
                               f'<w:bottom w:w="40" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar>'))
        grid = tbl._tbl.tblGrid
        for gc, w in zip(grid.findall(qn("w:gridCol")), widths):
            gc.set(qn("w:w"), str(w))
        all_rows = [header] + rows
        for ri, row in enumerate(tbl.rows):
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            if ri == 0:
                trPr.append(OxmlElement("w:tblHeader"))
            cells = all_rows[ri]
            for ci in range(ncol):
                cell = row.cells[ci]
                tc = cell._tc
                old = tc.find(qn("w:tcPr"))
                if old is not None:
                    tc.remove(old)
                bd = ""
                if ri == 0 and three:
                    bd = '<w:tcBorders><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tcBorders>'
                tcPr = parse_xml(f'<w:tcPr {nsdecls("w")}><w:tcW w:w="{widths[ci]}" w:type="dxa"/>{bd}<w:vAlign w:val="center"/></w:tcPr>')
                tc.insert(0, tcPr)
                txt = cells[ci] if ci < len(cells) else ""
                p = cell.paragraphs[0]
                p.style = self.doc.styles["TableText"]
                al = "center" if ri == 0 else aligns[ci] if ci < len(aligns) else "left"
                set_jc(p._p.get_or_add_pPr(), al)
                if ri < len(all_rows) - 1 and (len(all_rows) <= 12 or ri < 2):
                    p.paragraph_format.keep_with_next = True
                self.add_inline(p, txt, bold=(ri == 0 and P["table"]["header_bold"]))
        self.after_table = True

    def r_image(self, b):
        P = self.pf
        path = Path(b["path"])
        if not path.is_absolute():
            path = self.base / path
        if not path.exists():
            self.warn.append(f"ไม่พบไฟล์ภาพ: {b['path']}")
            return
        self.fig_n += 1
        p = self.new_par("Normal")
        set_jc(p._p.get_or_add_pPr(), "center")
        p.paragraph_format.keep_with_next = True
        p.paragraph_format.space_before = Pt(6)
        width_cm = (self.text_width_twips / 566.929)
        w = b["attrs"].get("width")
        if w:
            m = re.match(r"([\d.]+)\s*(cm|%)?", str(w))
            if m:
                val = float(m.group(1))
                width_cm = width_cm * val / 100 if m.group(2) == "%" else min(val, width_cm)
        else:
            width_cm = min(width_cm, 14.0)
        run = p.add_run()
        shape = run.add_picture(str(path), width=Cm(width_cm))
        shape._inline.docPr.set("descr", b["caption"] or path.stem)
        shape._inline.docPr.set("title", b["caption"] or path.stem)
        self.caption_par(P["caption"].get("figure_label", "ภาพที่"), "Figure", self.fig_n, b["caption"],
                         P["caption"]["figure_align"], False)

    def r_quote(self, b):
        self.new_par("ThaiQuote", b["text"])

    def r_code(self, b):
        for ln in b["lines"] or [""]:
            p = self.new_par("CodeBlock")
            r = p.add_run(ln if ln else " ")

    def r_eq(self, b):
        tex = b["tex"]
        p = self.new_par("EquationLine")
        frag = None
        if shutil_which("pandoc"):
            try:
                with tempfile.TemporaryDirectory() as td:
                    md = Path(td) / "e.md"
                    md.write_text(f"$${tex}$$\n", encoding="utf-8")
                    out = Path(td) / "e.docx"
                    subprocess.run(["pandoc", "-f", "markdown", "-t", "docx", str(md), "-o", str(out)],
                                   check=True, capture_output=True, timeout=60)
                    with zipfile.ZipFile(out) as z:
                        x = z.read("word/document.xml").decode("utf-8")
                    m = re.search(r"<m:oMathPara>.*?</m:oMathPara>", x, re.S)
                    if m:
                        frag = m.group(0)
                        # pandoc writes endChr before sepChr; the OOXML schema requires begChr, sepChr, endChr
                        frag = re.sub(r"(<m:endChr [^>]*/>)(<m:sepChr [^>]*/>)", r"\2\1", frag)
            except Exception as e:
                self.warn.append(f"สมการแปลงไม่ได้ ({e}); ใช้ข้อความธรรมดาแทน")
        if frag:
            el = parse_xml(f'<root xmlns:m="{M_NS}" xmlns:w="{W_NS}">{frag}</root>')[0]
            p._p.append(el)
        else:
            r = p.add_run(tex)
            set_run_style(r, italic=True)
            if not shutil_which("pandoc"):
                self.warn.append("ไม่พบ pandoc: สมการแสดงเป็นข้อความ ไม่ใช่สมการ Word")

    def r_pagebreak(self, b):
        self.pending_break = True

    def render(self, blocks, kind):
        """kind: front | body"""
        self.in_refs = False
        self.in_unnumbered = False
        buf_refs = None
        refs_has_sub = False

        def flush_refs():
            nonlocal buf_refs
            if buf_refs is None:
                return
            items = buf_refs
            if self.fm.get("sort_refs", True) and not refs_has_sub:
                items = sorted(items, key=ref_sort_key)
            for it in items:
                self.r_para(it)
            buf_refs = None

        for b in blocks:
            t = b["t"]
            if t == "h":
                if b["level"] == 1:
                    flush_refs()
                    is_ref = b["text"] in self.pf["references_titles"]
                    self.in_refs = is_ref
                    self.in_unnumbered = kind == "front" or "-" in b["attrs"] or is_ref or "appendix" in b["attrs"]
                    if is_ref:
                        buf_refs = []
                        refs_has_sub = False
                else:
                    if self.in_refs:
                        refs_has_sub = True
                self.r_heading(b, kind)
                continue
            if self.in_refs and t == "para":
                if refs_has_sub:
                    self.r_para(b)
                else:
                    buf_refs.append(b)
                continue
            if self.in_refs and buf_refs:
                flush_refs()
                buf_refs = []
            getattr(self, "r_" + {"para": "para", "list": "list", "table": "table", "img": "image", "quote": "quote",
                                  "code": "code", "eq": "eq", "pagebreak": "pagebreak"}[t])(b)
        flush_refs()
        self.in_refs = False

    # ---- cover / toc
    def cover_line(self, text, before=0, size=None, bold=False, style="CoverLine"):
        p = self.new_par(style)
        p.paragraph_format.space_before = Pt(before)
        self.add_inline(p, text, bold=bold)
        return p

    def build_cover(self):
        fm, L = self.fm, self.pf["labels"]
        rtype = L["thesis"] if str(fm.get("report_type", "report")) == "thesis" else L["report"]
        first = True
        logo = fm.get("logo")
        if logo:
            lp = self.base / str(logo)
            if lp.exists():
                p = self.new_par("CoverLine")
                p.paragraph_format.space_before = Pt(24)
                r = p.add_run()
                sh = r.add_picture(str(lp), height=Cm(3.5))
                sh._inline.docPr.set("descr", "ตราสถาบัน")
                first = False
            else:
                self.warn.append(f"ไม่พบโลโก้: {logo}")
        self.cover_line(rtype, before=40 if first else 12, style="CoverTitle")
        if fm.get("title"):
            self.cover_line(f'{L["subject"]} {fm["title"]}', before=6, style="CoverTitle")
        if fm.get("title_en"):
            self.cover_line(str(fm["title_en"]), before=6, style="CoverLine")
        if fm.get("course") or fm.get("course_code"):
            self.cover_line(f'{L["course"]} {fm.get("course_code", "")} {fm.get("course", "")}'.replace("  ", " ").strip(), before=18)
        authors = fm.get("authors") or []
        if authors:
            self.cover_line(L["by"], before=30)
            for a in authors:
                parts = [x.strip() for x in a.split("|")]
                line = parts[0] + (f'   {L["student_id"]} {parts[1]}' if len(parts) > 1 and parts[1] else "")
                self.cover_line(line, before=2)
        if fm.get("advisor"):
            self.cover_line(L["submitted_to"], before=24)
            self.cover_line(str(fm["advisor"]), before=2)
        tail = [fm.get("department"), fm.get("faculty"), fm.get("university"), fm.get("semester")]
        tail = [str(x) for x in tail if x]
        for i, x in enumerate(tail):
            self.cover_line(x, before=36 if i == 0 else 2)

    def build_front_lists(self, n_tables, n_figures):
        T = self.pf["toc"]
        levels = T["levels"]
        if self.fm.get("toc", True):
            self.new_par("FrontTitle", T["title"])
            p = self.new_par("toc 1")
            add_field(p, f'TOC \\o "{levels}" \\h \\z \\u', "คลิกขวาที่บรรทัดนี้ แล้วเลือก Update Field > Update entire table (หรือกด F9) เพื่อสร้างสารบัญ")
        if n_tables and self.fm.get("lot", True):
            self.new_par("FrontTitle", T["tables_title"])
            p = self.new_par("table of figures")
            add_field(p, 'TOC \\h \\z \\c "Table"', "คลิกขวา > Update Field เพื่อสร้างสารบัญตาราง")
        if n_figures and self.fm.get("lof", True):
            self.new_par("FrontTitle", T["figures_title"])
            p = self.new_par("table of figures")
            add_field(p, 'TOC \\h \\z \\c "Figure"', "คลิกขวา > Update Field เพื่อสร้างสารบัญภาพ")


def shutil_which(cmd):
    from shutil import which
    return which(cmd)


def ref_sort_key(block):
    t = block["text"].lstrip("*_ ").strip()
    thai = bool(t) and bool(THAI_RE.match(t[0]))
    k = t.lstrip(THAI_LEADING_VOWELS) if thai else t.lower()
    return (0 if thai else 1, k)


def build(md_path, out_path, profile_name):
    md_path = Path(md_path)
    text = md_path.read_text(encoding="utf-8")
    fm, body_text = parse_front_matter(text)
    prof = load_profile(fm.get("profile") if profile_name is None else profile_name)
    blocks, warns = parse_blocks(body_text)

    front, body, mode = [], [], "body"
    for b in blocks:
        if b["t"] == "h" and b["level"] == 1:
            mode = "front" if "front" in b["attrs"] else "body"
        (front if mode == "front" else body).append(b)

    n_tables = sum(1 for b in blocks if b["t"] == "table" and b["caption"])
    n_figs = sum(1 for b in blocks if b["t"] == "img")

    bd = Builder(prof, md_path.parent, fm)
    bd.warn.extend(warns)
    has_cover = fm.get("cover", True) is not False and bool(fm.get("title"))
    has_front = bool(front) or fm.get("toc", True)
    if has_cover:
        bd.begin_section("cover")
        bd.build_cover()
    if has_front:
        bd.begin_section("front")
        bd.render(front, "front")
        bd.build_front_lists(n_tables, n_figs)
    bd.begin_section("body")
    bd.render(body, "body")
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    bd.doc.save(str(out_path))
    return bd


def main():
    ap = argparse.ArgumentParser(description="Markdown -> Thai academic .docx")
    ap.add_argument("markdown")
    ap.add_argument("-o", "--output", required=True)
    ap.add_argument("--profile", default=None, help="report-th | thesis-th | path to .json (default: front matter 'profile' or report-th)")
    a = ap.parse_args()
    bd = build(a.markdown, a.output, a.profile)
    print(f"OK  -> {a.output}")
    print(f"     บท={bd.ch}  ตาราง={bd.tbl_n}  ภาพ={bd.fig_n}  ภาคผนวก={bd.appx}")
    for w in bd.warn:
        print("WARN:", w)
    print("หมายเหตุ: เปิดใน Word แล้วกด Yes เมื่อถามให้อัปเดตฟิลด์ (สารบัญ/เลขตาราง/เลขหน้า)")


if __name__ == "__main__":
    main()
