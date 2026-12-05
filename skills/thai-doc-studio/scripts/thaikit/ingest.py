"""Multi-source DOCX & PDF ingestion with strict XML Coverage Invariants (`ING-01..07`)."""
from __future__ import annotations

import hashlib
import zipfile
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET

from .model import (
    CoverageStats,
    DocumentModel,
    ResolvedParagraph,
    ResolvedRun,
    SectionModel,
    TableCellModel,
    TableModel,
    TableRowModel,
)

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
DCTERMS_NS = "http://purl.org/dc/terms/"


def _w(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _a(tag: str) -> str:
    return f"{{{A_NS}}}{tag}"


def _mc(tag: str) -> str:
    return f"{{{MC_NS}}}{tag}"


def _m(tag: str) -> str:
    return f"{{{M_NS}}}{tag}"


def file_sha256(path: str | Path) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _twips_to_cm(val: str | None, default: float = 0.0) -> float:
    if not val:
        return default
    try:
        return round(int(val) / 567.0, 3)
    except ValueError:
        return default


def _twips_to_pt(val: str | None, default: float = 0.0) -> float:
    if not val:
        return default
    try:
        return round(int(val) / 20.0, 2)
    except ValueError:
        return default


def _halfpt_to_pt(val: str | None) -> float | None:
    if not val:
        return None
    try:
        return round(int(val) / 2.0, 2)
    except ValueError:
        return None


def _bool_prop(parent: ET.Element | None, tag: str) -> bool | None:
    if parent is None:
        return None
    el = parent.find(_w(tag))
    if el is None:
        return None
    val = el.get(_w("val"))
    if val is None:
        return True
    return val.lower() not in {"0", "false", "off", "none"}


def _parse_rpr(rpr: ET.Element | None, theme_fonts: dict[str, str]) -> dict[str, Any]:
    if rpr is None:
        return {}
    out: dict[str, Any] = {}
    rf = rpr.find(_w("rFonts"))
    if rf is not None:
        for attr, key in (("ascii", "font_ascii"), ("hAnsi", "font_hansi"), ("cs", "font_cs"), ("eastAsia", "font_eastasia")):
            v = rf.get(_w(attr))
            if v:
                out[key] = v
            else:
                th = rf.get(_w(f"{attr}Theme"))
                if th and th in theme_fonts:
                    out[key] = theme_fonts[th]
    sz = rpr.find(_w("sz"))
    if sz is not None:
        v = _halfpt_to_pt(sz.get(_w("val")))
        if v is not None:
            out["size_pt"] = v
    szcs = rpr.find(_w("szCs"))
    if szcs is not None:
        v = _halfpt_to_pt(szcs.get(_w("val")))
        if v is not None:
            out["size_cs_pt"] = v
    for tag, key in (("b", "bold"), ("bCs", "bold_cs"), ("i", "italic"), ("iCs", "italic_cs"), ("vanish", "vanish")):
        bv = _bool_prop(rpr, tag)
        if bv is not None:
            out[key] = bv
    u = rpr.find(_w("u"))
    if u is not None and (u.get(_w("val")) or "single") != "none":
        out["underline"] = True
    col = rpr.find(_w("color"))
    if col is not None and col.get(_w("val")):
        out["color"] = col.get(_w("val"))
    hl = rpr.find(_w("highlight"))
    if hl is not None and hl.get(_w("val")) and hl.get(_w("val")) != "none":
        out["highlight"] = hl.get(_w("val"))
    lang = rpr.find(_w("lang"))
    if lang is not None:
        if lang.get(_w("val")):
            out["lang_val"] = lang.get(_w("val"))
        if lang.get(_w("bidi")):
            out["lang_bidi"] = lang.get(_w("bidi"))
    return out


def _parse_ppr(ppr: ET.Element | None) -> dict[str, Any]:
    if ppr is None:
        return {}
    out: dict[str, Any] = {}
    pstyle = ppr.find(_w("pStyle"))
    if pstyle is not None and pstyle.get(_w("val")):
        out["style_id"] = pstyle.get(_w("val"))
    jc = ppr.find(_w("jc"))
    if jc is not None and jc.get(_w("val")):
        out["alignment"] = jc.get(_w("val"))
    ol = ppr.find(_w("outlineLvl"))
    if ol is not None and ol.get(_w("val")) is not None:
        try:
            out["outline_lvl"] = int(ol.get(_w("val")))
        except ValueError:
            pass
    ind = ppr.find(_w("ind"))
    if ind is not None:
        if ind.get(_w("firstLine")):
            out["first_line_cm"] = _twips_to_cm(ind.get(_w("firstLine")))
        if ind.get(_w("left")):
            out["left_indent_cm"] = _twips_to_cm(ind.get(_w("left")))
    sp = ppr.find(_w("spacing"))
    if sp is not None:
        if sp.get(_w("before")):
            out["space_before_pt"] = _twips_to_pt(sp.get(_w("before")))
        if sp.get(_w("after")):
            out["space_after_pt"] = _twips_to_pt(sp.get(_w("after")))
    for tag, key in (("keepNext", "keep_next"), ("keepLines", "keep_lines"), ("widowControl", "widow_control")):
        bv = _bool_prop(ppr, tag)
        if bv is not None:
            out[key] = bv
    numpr = ppr.find(_w("numPr"))
    if numpr is not None:
        out["has_numpr"] = True
        nid = numpr.find(_w("numId"))
        ilvl = numpr.find(_w("ilvl"))
        if nid is not None:
            out["num_id"] = nid.get(_w("val"))
        if ilvl is not None and ilvl.get(_w("val")) is not None:
            try:
                out["ilvl"] = int(ilvl.get(_w("val")))
            except ValueError:
                pass
    return out


class StyleResolver:
    """Resolve Word style inheritance chain: run -> charStyle -> paraStyle -> tableStyle -> docDefaults -> theme."""

    def __init__(self, styles_root: ET.Element | None, theme_fonts: dict[str, str]):
        self.theme_fonts = theme_fonts
        self.doc_default_rpr: dict[str, Any] = {}
        self.doc_default_ppr: dict[str, Any] = {}
        self.styles: dict[str, dict[str, Any]] = {}
        self.default_para_style_id: str | None = None
        if styles_root is not None:
            dd = styles_root.find(_w("docDefaults"))
            if dd is not None:
                rdef = dd.find(_w("rPrDefault"))
                if rdef is not None:
                    self.doc_default_rpr = _parse_rpr(rdef.find(_w("rPr")), theme_fonts)
                pdef = dd.find(_w("pPrDefault"))
                if pdef is not None:
                    self.doc_default_ppr = _parse_ppr(pdef.find(_w("pPr")))
            for st in styles_root.findall(_w("style")):
                sid = st.get(_w("styleId"))
                if not sid:
                    continue
                stype = st.get(_w("type"), "paragraph")
                name_el = st.find(_w("name"))
                sname = name_el.get(_w("val")) if name_el is not None else sid
                based_el = st.find(_w("basedOn"))
                based = based_el.get(_w("val")) if based_el is not None else None
                if stype == "paragraph" and st.get(_w("default")) == "1":
                    self.default_para_style_id = sid
                self.styles[sid] = {
                    "type": stype,
                    "name": sname,
                    "based_on": based,
                    "ppr": _parse_ppr(st.find(_w("pPr"))),
                    "rpr": _parse_rpr(st.find(_w("rPr")), theme_fonts),
                }

    def style_name(self, style_id: str | None) -> str | None:
        sid = style_id or self.default_para_style_id
        if sid and sid in self.styles:
            return self.styles[sid]["name"]
        return sid

    def _chain(self, style_id: str | None) -> list[dict[str, Any]]:
        out: list[dict[str, Any]] = []
        seen: set[str] = set()
        cur = style_id
        while cur and cur in self.styles and cur not in seen:
            seen.add(cur)
            out.append(self.styles[cur])
            cur = self.styles[cur].get("based_on")
        out.reverse()
        return out

    def resolve_ppr(self, direct_ppr_el: ET.Element | None) -> dict[str, Any]:
        direct = _parse_ppr(direct_ppr_el)
        sid = direct.get("style_id") or self.default_para_style_id
        merged: dict[str, Any] = dict(self.doc_default_ppr)
        for st in self._chain(sid):
            merged.update(st["ppr"])
        merged.update(direct)
        merged["style_id"] = sid
        merged["style_name"] = self.style_name(sid)
        return merged

    def resolve_rpr(
        self,
        direct_rpr_el: ET.Element | None,
        para_style_id: str | None,
        table_style_id: str | None = None,
    ) -> dict[str, Any]:
        merged: dict[str, Any] = {}
        # Lowest precedence: theme minor fonts as fallback
        if "minorHAnsi" in self.theme_fonts:
            merged.setdefault("font_ascii", self.theme_fonts["minorHAnsi"])
            merged.setdefault("font_hansi", self.theme_fonts["minorHAnsi"])
        if "minorBidi" in self.theme_fonts:
            merged.setdefault("font_cs", self.theme_fonts["minorBidi"])
        merged.update(self.doc_default_rpr)
        if table_style_id:
            for st in self._chain(table_style_id):
                merged.update(st["rpr"])
        psid = para_style_id or self.default_para_style_id
        for st in self._chain(psid):
            merged.update(st["rpr"])
        # Character style on run
        if direct_rpr_el is not None:
            rstyle = direct_rpr_el.find(_w("rStyle"))
            if rstyle is not None and rstyle.get(_w("val")):
                for st in self._chain(rstyle.get(_w("val"))):
                    merged.update(st["rpr"])
            merged.update(_parse_rpr(direct_rpr_el, self.theme_fonts))
        return merged


def _read_theme_fonts(zf: zipfile.ZipFile) -> dict[str, str]:
    fonts: dict[str, str] = {}
    theme_files = [n for n in zf.namelist() if n.startswith("word/theme/theme") and n.endswith(".xml")]
    if not theme_files:
        return fonts
    try:
        root = ET.fromstring(zf.read(theme_files[0]))
    except ET.ParseError:
        return fonts
    for grp, prefix in (("majorFont", "major"), ("minorFont", "minor")):
        g = root.find(f".//{_a(grp)}")
        if g is None:
            continue
        lat = g.find(_a("latin"))
        if lat is not None and lat.get("typeface"):
            fonts[f"{prefix}Ascii"] = lat.get("typeface")
            fonts[f"{prefix}HAnsi"] = lat.get("typeface")
        cs = g.find(_a("cs"))
        if cs is not None and cs.get("typeface"):
            fonts[f"{prefix}Bidi"] = cs.get("typeface")
        ea = g.find(_a("ea"))
        if ea is not None and ea.get("typeface"):
            fonts[f"{prefix}EastAsia"] = ea.get("typeface")
    return fonts


def _read_metadata(zf: zipfile.ZipFile) -> dict[str, Any]:
    meta: dict[str, Any] = {}
    if "docProps/core.xml" in zf.namelist():
        try:
            root = ET.fromstring(zf.read("docProps/core.xml"))
            mapping = {
                "title": (DC_NS, "title"),
                "creator": (DC_NS, "creator"),
                "subject": (DC_NS, "subject"),
                "lastModifiedBy": (CP_NS, "lastModifiedBy"),
                "created": (DCTERMS_NS, "created"),
                "modified": (DCTERMS_NS, "modified"),
            }
            for k, (ns, local) in mapping.items():
                el = root.find(f"{{{ns}}}{local}")
                if el is not None and el.text:
                    meta[k] = el.text.strip()
        except ET.ParseError:
            pass
    if "docProps/app.xml" in zf.namelist():
        try:
            root = ET.fromstring(zf.read("docProps/app.xml"))
            for ch in root:
                local = ch.tag.split("}")[-1]
                if local in {"Company", "Application", "Pages", "Words"} and ch.text:
                    meta[local.lower()] = ch.text.strip()
        except ET.ParseError:
            pass
    return meta


def _collect_logical_textboxes(root: ET.Element) -> tuple[list[ET.Element], int]:
    """Collect `<w:txbxContent>` while skipping duplicate `<mc:Fallback>` when `<mc:Choice>` exists."""
    found: list[ET.Element] = []
    skipped_fallbacks = 0

    def walk(el: ET.Element):
        nonlocal skipped_fallbacks
        if el.tag == _mc("AlternateContent"):
            choice = el.find(_mc("Choice"))
            fallback = el.find(_mc("Fallback"))
            if choice is not None:
                walk(choice)
                if fallback is not None:
                    skipped_fallbacks += len(fallback.findall(f".//{_w('txbxContent')}"))
                return
        if el.tag == _w("txbxContent"):
            found.append(el)
            return
        for ch in el:
            walk(ch)

    walk(root)
    return found, skipped_fallbacks


def _extract_direct_runs(p_el: ET.Element) -> list[ET.Element]:
    """Extract all `<w:r>` belonging to paragraph `p_el` (incl. inside hyperlinks & `<w:ins>`), excluding nested textboxes."""
    runs: list[ET.Element] = []

    def walk(el: ET.Element):
        for ch in el:
            if ch.tag == _w("txbxContent"):
                continue
            if ch.tag == _mc("AlternateContent"):
                choice = ch.find(_mc("Choice"))
                if choice is not None:
                    walk(choice)
                else:
                    fb = ch.find(_mc("Fallback"))
                    if fb is not None:
                        walk(fb)
                continue
            if ch.tag == _w("r"):
                runs.append(ch)
            elif ch.tag in {_w("hyperlink"), _w("ins"), _w("sdt"), _w("sdtContent"), _w("smartTag"), _w("fldSimple")}:
                walk(ch)

    walk(p_el)
    return runs


def _count_xml_runs_in_paragraph(p_el: ET.Element) -> int:
    """Independent XML count of logical `<w:r>` inside `p_el` (excluding textboxes, mc:Fallback, and <w:del>)."""
    cnt = 0

    def walk(el: ET.Element):
        nonlocal cnt
        for ch in el:
            if ch.tag in {_w("txbxContent"), _w("del"), _w("pPr"), _w("rPrChange"), _w("pPrChange")}:
                continue
            if ch.tag == _mc("AlternateContent"):
                choice = ch.find(_mc("Choice"))
                if choice is not None:
                    walk(choice)
                else:
                    fb = ch.find(_mc("Fallback"))
                    if fb is not None:
                        walk(fb)
                continue
            if ch.tag == _w("r"):
                cnt += 1
            else:
                walk(ch)

    walk(p_el)
    return cnt


def _paragraph_has_special_content(p_el: ET.Element) -> bool:
    """Return True if paragraph holds non-text structural/visual elements (sectPr, drawings, equations, breaks, fields)."""
    ppr = p_el.find(_w("pPr"))
    if ppr is not None and ppr.find(_w("sectPr")) is not None:
        return True
    special_tags = (
        _w("drawing"),
        _w("pict"),
        _w("object"),
        _w("fldSimple"),
        _w("instrText"),
        _w("br"),
        _w("bookmarkStart"),
        _m("oMath"),
        _m("oMathPara"),
    )
    for tag in special_tags:
        if p_el.find(f".//{tag}") is not None:
            return True
    return False


def _build_paragraph(
    p_el: ET.Element,
    index: int,
    source: str,
    location: str,
    resolver: StyleResolver,
    coverage: CoverageStats,
    hidden_texts: list[dict[str, str]],
    table_style_id: str | None = None,
) -> ResolvedParagraph:
    ppr = resolver.resolve_ppr(p_el.find(_w("pPr")))
    para_sid = ppr.get("style_id")

    field_instrs: list[str] = []
    for fld in p_el.findall(f".//{_w('fldSimple')}"):
        instr = fld.get(_w("instr"), "")
        if instr:
            field_instrs.append(instr.strip())
    for instr_el in p_el.findall(f".//{_w('instrText')}"):
        if instr_el.text and instr_el.text.strip():
            field_instrs.append(instr_el.text.strip())

    coverage.runs_xml += _count_xml_runs_in_paragraph(p_el)
    r_els = _extract_direct_runs(p_el)
    runs: list[ResolvedRun] = []
    text_parts: list[str] = []
    for r_el in r_els:
        coverage.runs_scanned += 1
        direct_rpr = r_el.find(_w("rPr"))
        resolved = resolver.resolve_rpr(direct_rpr, para_sid, table_style_id)
        # Collect text inside run (skipping nested drawings/textboxes)
        r_txt_parts: list[str] = []
        has_br = False
        has_tab = False
        for ch in r_el:
            if ch.tag == _w("t") and ch.text:
                r_txt_parts.append(ch.text)
            elif ch.tag == _w("tab"):
                r_txt_parts.append("\t")
                has_tab = True
            elif ch.tag == _w("br"):
                has_br = True
                r_txt_parts.append("\n")
            elif ch.tag == _w("noBreakHyphen"):
                r_txt_parts.append("-")
        r_txt = "".join(r_txt_parts)
        text_parts.append(r_txt)
        is_vanish = bool(resolved.get("vanish", False))
        if is_vanish and r_txt.strip():
            coverage.hidden_runs += 1
            hidden_texts.append({"location": location, "text": r_txt[:120]})

        direct_b = _bool_prop(direct_rpr, "b") is not None
        direct_bcs = _bool_prop(direct_rpr, "bCs") is not None
        direct_i = _bool_prop(direct_rpr, "i") is not None
        direct_ics = _bool_prop(direct_rpr, "iCs") is not None
        direct_sz = direct_rpr is not None and direct_rpr.find(_w("sz")) is not None
        direct_szcs = direct_rpr is not None and direct_rpr.find(_w("szCs")) is not None

        runs.append(
            ResolvedRun(
                text=r_txt,
                source=source,
                location=location,
                font_ascii=resolved.get("font_ascii"),
                font_hansi=resolved.get("font_hansi"),
                font_cs=resolved.get("font_cs"),
                font_eastasia=resolved.get("font_eastasia"),
                size_pt=resolved.get("size_pt"),
                size_cs_pt=resolved.get("size_cs_pt"),
                bold=bool(resolved.get("bold", False)),
                bold_cs=bool(resolved.get("bold_cs", False)),
                italic=bool(resolved.get("italic", False)),
                italic_cs=bool(resolved.get("italic_cs", False)),
                underline=bool(resolved.get("underline", False)),
                color=resolved.get("color"),
                highlight=resolved.get("highlight"),
                lang_val=resolved.get("lang_val"),
                lang_bidi=resolved.get("lang_bidi"),
                vanish=is_vanish,
                has_direct_bold=direct_b,
                has_direct_bold_cs=direct_bcs,
                has_direct_italic=direct_i,
                has_direct_italic_cs=direct_ics,
                has_direct_sz=direct_sz,
                has_direct_sz_cs=direct_szcs,
                has_line_break=has_br,
                has_tab=has_tab,
            )
        )

    return ResolvedParagraph(
        index=index,
        source=source,
        location=location,
        text="".join(text_parts),
        style_id=ppr.get("style_id"),
        style_name=ppr.get("style_name"),
        outline_lvl=ppr.get("outline_lvl"),
        alignment=ppr.get("alignment"),
        first_line_cm=float(ppr.get("first_line_cm", 0.0)),
        left_indent_cm=float(ppr.get("left_indent_cm", 0.0)),
        space_before_pt=float(ppr.get("space_before_pt", 0.0)),
        space_after_pt=float(ppr.get("space_after_pt", 0.0)),
        keep_next=bool(ppr.get("keep_next", False)),
        keep_lines=bool(ppr.get("keep_lines", False)),
        widow_control=ppr.get("widow_control"),
        has_numpr=bool(ppr.get("has_numpr", False)),
        num_id=ppr.get("num_id"),
        ilvl=ppr.get("ilvl"),
        has_field=bool(field_instrs),
        field_instrs=field_instrs,
        has_special_content=_paragraph_has_special_content(p_el),
        runs=runs,
    )


def _extract_table(
    tbl_el: ET.Element,
    tables_out: list[TableModel],
    depth: int,
    preceding_text: str,
    resolver: StyleResolver,
    coverage: CoverageStats,
    hidden_texts: list[dict[str, str]],
    section_index: int = 1,
) -> TableModel:
    t_idx = len(tables_out) + 1
    loc = f"table#{t_idx}" if depth == 0 else f"nested-table#{t_idx}(d={depth})"

    tbl_pr = tbl_el.find(_w("tblPr"))
    tbl_style_id = None
    tbl_w_twips = None
    tbl_w_type = None
    layout_type = None
    has_borders = True
    fp_parts: list[str] = []

    if tbl_pr is not None:
        st_el = tbl_pr.find(_w("tblStyle"))
        if st_el is not None:
            tbl_style_id = st_el.get(_w("val"))
            fp_parts.append(f"style={tbl_style_id}")
        w_el = tbl_pr.find(_w("tblW"))
        if w_el is not None:
            tbl_w_type = w_el.get(_w("type"))
            if tbl_w_type == "dxa" and w_el.get(_w("w")):
                try:
                    tbl_w_twips = int(w_el.get(_w("w")))
                except ValueError:
                    pass
        lay_el = tbl_pr.find(_w("tblLayout"))
        if lay_el is not None:
            layout_type = lay_el.get(_w("type"))
        b_el = tbl_pr.find(_w("tblBorders"))
        if b_el is not None:
            vals = [ch.get(_w("val"), "none") for ch in b_el]
            has_borders = any(v not in {"none", "nil"} for v in vals)
            b_sig = ",".join(f"{ch.tag.split('}')[-1]}:{ch.get(_w('val'))}:{ch.get(_w('sz'))}:{ch.get(_w('color'))}" for ch in b_el)
            fp_parts.append(f"borders={b_sig}")
        cm_el = tbl_pr.find(_w("tblCellMar"))
        if cm_el is not None:
            c_sig = ",".join(f"{ch.tag.split('}')[-1]}:{ch.get(_w('w'))}" for ch in cm_el)
            fp_parts.append(f"mar={c_sig}")

    grid_cols: list[int] = []
    tgrid = tbl_el.find(_w("tblGrid"))
    if tgrid is not None:
        for gc in tgrid.findall(_w("gridCol")):
            if gc.get(_w("w")):
                try:
                    grid_cols.append(int(gc.get(_w("w"))))
                except ValueError:
                    pass

    t_model = TableModel(
        index=t_idx,
        location=loc,
        depth=depth,
        grid_cols_twips=grid_cols,
        tbl_w_twips=tbl_w_twips,
        tbl_w_type=tbl_w_type,
        layout_type=layout_type,
        has_borders=has_borders,
        style_fingerprint="|".join(fp_parts),
        preceding_paragraph_text=preceding_text,
        section_index=section_index,
    )
    tables_out.append(t_model)

    for r_idx, tr_el in enumerate(tbl_el.findall(_w("tr"))):
        tr_pr = tr_el.find(_w("trPr"))
        is_hdr = _bool_prop(tr_pr, "tblHeader") is True
        cant_split = _bool_prop(tr_pr, "cantSplit") is True
        row_model = TableRowModel(row_idx=r_idx, is_header=is_hdr, cant_split=cant_split)

        for c_idx, tc_el in enumerate(tr_el.findall(_w("tc"))):
            coverage.table_cells_scanned += 1
            tc_pr = tc_el.find(_w("tcPr"))
            grid_span = 1
            v_merge = None
            tc_w = None
            tc_w_type = None
            shading = None
            if tc_pr is not None:
                gs = tc_pr.find(_w("gridSpan"))
                if gs is not None and gs.get(_w("val")):
                    try:
                        grid_span = int(gs.get(_w("val")))
                    except ValueError:
                        pass
                vm = tc_pr.find(_w("vMerge"))
                if vm is not None:
                    v_merge = vm.get(_w("val")) or "continue"
                tw = tc_pr.find(_w("tcW"))
                if tw is not None:
                    tc_w_type = tw.get(_w("type"))
                    if tc_w_type == "dxa" and tw.get(_w("w")):
                        try:
                            tc_w = int(tw.get(_w("w")))
                        except ValueError:
                            pass
                shd = tc_pr.find(_w("shd"))
                if shd is not None and shd.get(_w("fill")):
                    shading = shd.get(_w("fill"))

            cell_paras: list[ResolvedParagraph] = []
            nested_cnt = 0
            p_local = 0
            for ch in tc_el:
                if ch.tag == _w("p"):
                    p_local += 1
                    cell_paras.append(
                        _build_paragraph(
                            ch,
                            p_local,
                            "table",
                            f"{loc}[r{r_idx+1},c{c_idx+1}]",
                            resolver,
                            coverage,
                            hidden_texts,
                            table_style_id=tbl_style_id,
                        )
                    )
                elif ch.tag == _w("tbl"):
                    nested_cnt += 1
                    _extract_table(ch, tables_out, depth + 1, "", resolver, coverage, hidden_texts, section_index=section_index)

            row_model.cells.append(
                TableCellModel(
                    row_idx=r_idx,
                    col_idx=c_idx,
                    grid_span=grid_span,
                    v_merge=v_merge,
                    tc_w_twips=tc_w,
                    tc_w_type=tc_w_type,
                    shading=shading,
                    paragraphs=cell_paras,
                    nested_table_count=nested_cnt,
                )
            )
        t_model.rows.append(row_model)

    return t_model


def _extract_sections(body: ET.Element) -> list[SectionModel]:
    sect_els: list[ET.Element] = []
    for p in body.findall(_w("p")):
        ppr = p.find(_w("pPr"))
        if ppr is not None:
            sp = ppr.find(_w("sectPr"))
            if sp is not None:
                sect_els.append(sp)
    tail_sp = body.find(_w("sectPr"))
    if tail_sp is not None:
        sect_els.append(tail_sp)

    out: list[SectionModel] = []
    for idx, sp in enumerate(sect_els, start=1):
        pgsz = sp.find(_w("pgSz"))
        pgmar = sp.find(_w("pgMar"))
        w = _twips_to_cm(pgsz.get(_w("w")) if pgsz is not None else None, 21.0)
        h = _twips_to_cm(pgsz.get(_w("h")) if pgsz is not None else None, 29.7)
        orient = (pgsz.get(_w("orient")) if pgsz is not None else None) or ("landscape" if w > h else "portrait")
        mt = _twips_to_cm(pgmar.get(_w("top")) if pgmar is not None else None, 2.54)
        mb = _twips_to_cm(pgmar.get(_w("bottom")) if pgmar is not None else None, 2.54)
        ml = _twips_to_cm(pgmar.get(_w("left")) if pgmar is not None else None, 2.54)
        mr = _twips_to_cm(pgmar.get(_w("right")) if pgmar is not None else None, 2.54)
        out.append(SectionModel(idx, w, h, mt, mb, ml, mr, orient))
    return out


def ingest_docx(path: str | Path) -> DocumentModel:
    """Ingest every XML source of a `.docx` file and verify strict `ING-04` coverage invariants."""
    p = Path(path)
    model = DocumentModel(path=str(p), file_type="docx", sha256=file_sha256(p))
    cov = model.coverage

    with zipfile.ZipFile(p, "r") as zf:
        names = set(zf.namelist())
        model.metadata = _read_metadata(zf)
        theme_fonts = _read_theme_fonts(zf)
        styles_root = ET.fromstring(zf.read("word/styles.xml")) if "word/styles.xml" in names else None
        resolver = StyleResolver(styles_root, theme_fonts)

        doc_root = ET.fromstring(zf.read("word/document.xml"))
        body = doc_root.find(_w("body"))
        if body is None:
            model.intake_warnings.append("Missing word/document.xml <w:body>")
            return model

        model.sections = _extract_sections(body)
        cov.images_count = len([n for n in names if n.startswith("word/media/")])

        # Independent XML ground-truth counts for Coverage Invariants (ING-04)
        direct_body_ps = [ch for ch in body if ch.tag == _w("p")]
        cov.body_paragraphs_xml = len(direct_body_ps)
        # Count every <w:tc> in body tables (excluding inside textboxes which are counted separately)
        def _count_body_tcs(el: ET.Element) -> int:
            cnt = 0
            for ch in el:
                if ch.tag == _w("txbxContent"):
                    continue
                if ch.tag == _w("tc"):
                    cnt += 1
                cnt += _count_body_tcs(ch)
            return cnt

        cov.table_cells_xml = _count_body_tcs(body)

        # Tracked changes anywhere in document.xml
        for ins in body.findall(f".//{_w('ins')}"):
            txt = "".join(t.text or "" for t in ins.findall(f".//{_w('t')}")).strip()
            cov.tracked_insertions += 1
            model.tracked_changes.append({"type": "ins", "author": ins.get(_w("author"), ""), "text": txt[:120]})
        for dele in body.findall(f".//{_w('del')}"):
            txt = "".join(t.text or "" for t in dele.findall(f".//{_w('delText')}")).strip()
            cov.tracked_deletions += 1
            model.tracked_changes.append({"type": "del", "author": dele.get(_w("author"), ""), "text": txt[:120]})

        # Walk top-level children of body (paragraphs & tables)
        p_idx = 0
        cur_sec = 1
        last_para_text = ""
        for ch in body:
            if ch.tag == _w("p"):
                p_idx += 1
                rp = _build_paragraph(ch, p_idx, "body", f"para#{p_idx}", resolver, cov, model.hidden_texts)
                model.paragraphs.append(cov_p := rp)
                cov.body_paragraphs_scanned += 1
                if cov_p.text.strip():
                    last_para_text = cov_p.text.strip()
                ppr_el = ch.find(_w("pPr"))
                if ppr_el is not None and ppr_el.find(_w("sectPr")) is not None:
                    cur_sec += 1
            elif ch.tag == _w("tbl"):
                _extract_table(ch, model.tables, 0, last_para_text, resolver, cov, model.hidden_texts, section_index=cur_sec)

        # Textboxes / Shapes (mc:AlternateContent deduplicated cleanly)
        tb_els, skipped_fb = _collect_logical_textboxes(body)
        cov.textboxes_xml = len(tb_els)
        cov.fallback_textboxes_skipped = skipped_fb
        tb_p_idx = 0
        for ti, tb in enumerate(tb_els, start=1):
            cov.textboxes_scanned += 1
            for tp in tb.findall(f".//{_w('p')}"):
                tb_p_idx += 1
                model.textbox_paragraphs.append(
                    _build_paragraph(tp, tb_p_idx, "textbox", f"textbox#{ti}.p{tb_p_idx}", resolver, cov, model.hidden_texts)
                )

        # Headers & Footers
        hf_files = sorted(n for n in names if n.startswith("word/header") or n.startswith("word/footer"))
        cov.headers_footers_xml = len(hf_files)
        hf_p_idx = 0
        for hf in hf_files:
            src = "header" if "header" in hf else "footer"
            try:
                hroot = ET.fromstring(zf.read(hf))
            except ET.ParseError:
                model.intake_warnings.append(f"Failed parsing {hf}")
                continue
            cov.headers_footers_scanned += 1
            for hp in hroot.findall(f".//{_w('p')}"):
                hf_p_idx += 1
                model.header_footer_paragraphs.append(
                    _build_paragraph(hp, hf_p_idx, src, f"{Path(hf).name}.p{hf_p_idx}", resolver, cov, model.hidden_texts)
                )

        # Footnotes & Endnotes (excluding separator / continuationSeparator)
        fn_p_idx = 0
        for fname, tag in (("word/footnotes.xml", "footnote"), ("word/endnotes.xml", "endnote")):
            if fname not in names:
                continue
            try:
                froot = ET.fromstring(zf.read(fname))
            except ET.ParseError:
                continue
            notes = [n for n in froot.findall(_w(tag)) if n.get(_w("type")) not in {"separator", "continuationSeparator"}]
            cov.footnotes_endnotes_xml += len(notes)
            for n in notes:
                cov.footnotes_endnotes_scanned += 1
                nid = n.get(_w("id"), "?")
                for fp in n.findall(f".//{_w('p')}"):
                    fn_p_idx += 1
                    model.footnote_paragraphs.append(
                        _build_paragraph(fp, fn_p_idx, tag, f"{tag}#{nid}.p{fn_p_idx}", resolver, cov, model.hidden_texts)
                    )

        # Comments
        if "word/comments.xml" in names:
            try:
                croot = ET.fromstring(zf.read("word/comments.xml"))
                c_els = croot.findall(_w("comment"))
                cov.comments_xml = len(c_els)
                for cel in c_els:
                    cov.comments_scanned += 1
                    txt = "".join(t.text or "" for t in cel.findall(f".//{_w('t')}")).strip()
                    model.comments.append({
                        "id": cel.get(_w("id"), ""),
                        "author": cel.get(_w("author"), ""),
                        "date": cel.get(_w("date"), ""),
                        "text": txt[:200],
                    })
            except ET.ParseError:
                model.intake_warnings.append("Failed parsing word/comments.xml")

    return model


def ingest_pdf(path: str | Path) -> DocumentModel:
    """Ingest a `.pdf` file via PyMuPDF (`fitz`) with bounding boxes, embedded fonts, and text-layer confidence."""
    try:
        import pymupdf as fitz
    except ImportError:
        import fitz

    p = Path(path)
    model = DocumentModel(path=str(p), file_type="pdf", sha256=file_sha256(p))
    doc = fitz.open(str(p))
    try:
        model.metadata = dict(doc.metadata or {})
        font_seen: dict[tuple[str, bool], dict[str, Any]] = {}
        for idx, page in enumerate(doc, start=1):
            rect = page.rect
            text = page.get_text("text") or ""
            pdict = page.get_text("dict") or {}
            spans_out: list[dict[str, Any]] = []
            for blk in pdict.get("blocks", []):
                if blk.get("type") != 0:
                    continue
                for line in blk.get("lines", []):
                    for sp in line.get("spans", []):
                        stxt = sp.get("text", "")
                        if not stxt.strip():
                            continue
                        spans_out.append({
                            "text": stxt,
                            "font": sp.get("font", ""),
                            "size": round(float(sp.get("size", 0.0)), 2),
                            "flags": int(sp.get("flags", 0)),
                            "color": sp.get("color", 0),
                            "bbox": [round(float(x), 2) for x in sp.get("bbox", [0, 0, 0, 0])],
                        })
            for f in page.get_fonts(full=True):
                # (xref, ext, type, basefont, name, encoding, referencer)
                basefont = f[3] or f[4] or ""
                embedded = "+" in basefont or bool(f[1] and f[1] != "n/a")
                key = (basefont, embedded)
                if key not in font_seen:
                    font_seen[key] = {"name": basefont, "ext": f[1], "type": f[2], "embedded": embedded}

            has_images = len(page.get_images(full=True)) > 0
            text_chars = len(text.strip())
            confidence = 1.0 if text_chars >= 20 else (0.2 if has_images else 0.0)
            if text_chars < 10 and has_images:
                model.intake_warnings.append(f"Page {idx} appears scanned/image-only (no text layer)")

            model.pdf_pages.append({
                "page": idx,
                "width_pt": round(rect.width, 2),
                "height_pt": round(rect.height, 2),
                "text": text,
                "text_chars": text_chars,
                "spans": spans_out,
                "image_count": len(page.get_images(full=True)),
                "confidence": confidence,
            })
        model.pdf_fonts = list(font_seen.values())
    finally:
        doc.close()
    return model


def ingest(path: str | Path) -> DocumentModel:
    ext = Path(path).suffix.lower()
    if ext == ".docx":
        return ingest_docx(path)
    if ext == ".pdf":
        return ingest_pdf(path)
    raise ValueError(f"Unsupported file type: {ext} (supported: .docx, .pdf)")


def format_intake_report(model: DocumentModel) -> str:
    """Human-readable Intake Report (`ING-07`)."""
    lines = [
        "=== INTAKE REPORT (ING-07) ===",
        f"File     : {Path(model.path).name} ({model.file_type.upper()})",
        f"SHA-256  : {model.sha256[:16]}...",
    ]
    if model.metadata:
        author = model.metadata.get("creator") or model.metadata.get("author") or "-"
        mod_by = model.metadata.get("lastModifiedBy") or "-"
        mod_dt = model.metadata.get("modified") or model.metadata.get("modDate") or "-"
        lines.append(f"Metadata : creator={author} | lastModifiedBy={mod_by} | modified={mod_dt}")
    if model.file_type == "docx":
        c = model.coverage
        lines.append(
            f"Coverage : body_p={c.body_paragraphs_scanned}/{c.body_paragraphs_xml} · "
            f"cells={c.table_cells_scanned}/{c.table_cells_xml} · "
            f"runs={c.runs_scanned}/{c.runs_xml} · "
            f"textboxes={c.textboxes_scanned}/{c.textboxes_xml} · "
            f"hf={c.headers_footers_scanned}/{c.headers_footers_xml} · "
            f"fn={c.footnotes_endnotes_scanned}/{c.footnotes_endnotes_xml} · "
            f"comments={c.comments_scanned}/{c.comments_xml}"
        )
        lines.append(
            f"Extras   : tables={len(model.tables)} · images={c.images_count} · "
            f"tracked_ins={c.tracked_insertions} · tracked_del={c.tracked_deletions} · hidden={c.hidden_runs}"
        )
        if not c.is_complete:
            lines.append(f"[ERROR ING-04] Coverage mismatch: {', '.join(c.mismatches())}")
    else:
        lines.append(f"PDF Pages: {len(model.pdf_pages)} | Embedded/Used Fonts: {len(model.pdf_fonts)}")
    if model.intake_warnings:
        for w in model.intake_warnings:
            lines.append(f"[WARN] {w}")
    return "\n".join(lines)
