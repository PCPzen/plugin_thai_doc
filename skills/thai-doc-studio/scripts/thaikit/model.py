"""Unified Document Intermediate Representation (IR) with Word style inheritance resolution."""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any


@dataclass
class ResolvedRun:
    text: str
    source: str  # body | table | textbox | header | footer | footnote | endnote | comment
    location: str
    font_ascii: str | None = None
    font_hansi: str | None = None
    font_cs: str | None = None
    font_eastasia: str | None = None
    size_pt: float | None = None
    size_cs_pt: float | None = None
    bold: bool = False
    bold_cs: bool = False
    italic: bool = False
    italic_cs: bool = False
    underline: bool = False
    color: str | None = None
    highlight: str | None = None
    lang_val: str | None = None
    lang_bidi: str | None = None
    vanish: bool = False
    has_direct_bold: bool = False
    has_direct_bold_cs: bool = False
    has_direct_italic: bool = False
    has_direct_italic_cs: bool = False
    has_direct_sz: bool = False
    has_direct_sz_cs: bool = False
    has_line_break: bool = False
    has_tab: bool = False


@dataclass
class ResolvedParagraph:
    index: int
    source: str
    location: str
    text: str
    style_id: str | None = None
    style_name: str | None = None
    outline_lvl: int | None = None
    alignment: str | None = None
    first_line_cm: float = 0.0
    left_indent_cm: float = 0.0
    space_before_pt: float = 0.0
    space_after_pt: float = 0.0
    keep_next: bool = False
    keep_lines: bool = False
    widow_control: bool | None = None
    has_numpr: bool = False
    num_id: str | None = None
    ilvl: int | None = None
    has_field: bool = False
    field_instrs: list[str] = field(default_factory=list)
    has_special_content: bool = False
    runs: list[ResolvedRun] = field(default_factory=list)


@dataclass
class TableCellModel:
    row_idx: int
    col_idx: int
    grid_span: int
    v_merge: str | None  # restart | continue | None
    tc_w_twips: int | None
    tc_w_type: str | None
    shading: str | None
    paragraphs: list[ResolvedParagraph] = field(default_factory=list)
    nested_table_count: int = 0

    @property
    def text(self) -> str:
        return "\n".join(p.text for p in self.paragraphs if p.text).strip()


@dataclass
class TableRowModel:
    row_idx: int
    is_header: bool
    cant_split: bool
    cells: list[TableCellModel] = field(default_factory=list)


@dataclass
class TableModel:
    index: int
    location: str
    depth: int  # 0 = top-level, >0 = nested
    grid_cols_twips: list[int] = field(default_factory=list)
    tbl_w_twips: int | None = None
    tbl_w_type: str | None = None
    layout_type: str | None = None  # fixed | autofit | None
    has_borders: bool = True
    style_fingerprint: str = ""
    rows: list[TableRowModel] = field(default_factory=list)
    preceding_paragraph_text: str = ""
    section_index: int = 1

    @property
    def logical_cell_count(self) -> int:
        return sum(len(r.cells) for r in self.rows)


@dataclass
class SectionModel:
    index: int
    width_cm: float
    height_cm: float
    margin_top_cm: float
    margin_bottom_cm: float
    margin_left_cm: float
    margin_right_cm: float
    orientation: str  # portrait | landscape

    @property
    def printable_width_cm(self) -> float:
        return max(0.0, round(self.width_cm - self.margin_left_cm - self.margin_right_cm, 3))

    @property
    def printable_width_twips(self) -> int:
        return int(round(self.printable_width_cm * 567.0))


@dataclass
class CoverageStats:
    body_paragraphs_scanned: int = 0
    body_paragraphs_xml: int = 0
    table_cells_scanned: int = 0
    table_cells_xml: int = 0
    runs_scanned: int = 0
    runs_xml: int = 0
    textboxes_scanned: int = 0
    textboxes_xml: int = 0
    headers_footers_scanned: int = 0
    headers_footers_xml: int = 0
    footnotes_endnotes_scanned: int = 0
    footnotes_endnotes_xml: int = 0
    comments_scanned: int = 0
    comments_xml: int = 0
    tracked_insertions: int = 0
    tracked_deletions: int = 0
    hidden_runs: int = 0
    fallback_textboxes_skipped: int = 0
    images_count: int = 0

    @property
    def is_complete(self) -> bool:
        return (
            self.body_paragraphs_scanned == self.body_paragraphs_xml
            and self.table_cells_scanned == self.table_cells_xml
            and self.runs_scanned == self.runs_xml
            and self.textboxes_scanned == self.textboxes_xml
            and self.headers_footers_scanned == self.headers_footers_xml
            and self.footnotes_endnotes_scanned == self.footnotes_endnotes_xml
            and self.comments_scanned == self.comments_xml
        )

    def mismatches(self) -> list[str]:
        checks = [
            ("body_paragraphs", self.body_paragraphs_scanned, self.body_paragraphs_xml),
            ("table_cells", self.table_cells_scanned, self.table_cells_xml),
            ("runs", self.runs_scanned, self.runs_xml),
            ("textboxes", self.textboxes_scanned, self.textboxes_xml),
            ("headers_footers", self.headers_footers_scanned, self.headers_footers_xml),
            ("footnotes_endnotes", self.footnotes_endnotes_scanned, self.footnotes_endnotes_xml),
            ("comments", self.comments_scanned, self.comments_xml),
        ]
        return [f"{k}: scanned={s} != xml={x}" for k, s, x in checks if s != x]


@dataclass
class DocumentModel:
    path: str
    file_type: str  # docx | pdf
    sha256: str
    metadata: dict[str, Any] = field(default_factory=dict)
    sections: list[SectionModel] = field(default_factory=list)
    paragraphs: list[ResolvedParagraph] = field(default_factory=list)  # top-level body paragraphs
    tables: list[TableModel] = field(default_factory=list)  # all tables incl. nested
    textbox_paragraphs: list[ResolvedParagraph] = field(default_factory=list)
    header_footer_paragraphs: list[ResolvedParagraph] = field(default_factory=list)
    footnote_paragraphs: list[ResolvedParagraph] = field(default_factory=list)
    comments: list[dict[str, str]] = field(default_factory=list)
    tracked_changes: list[dict[str, str]] = field(default_factory=list)
    hidden_texts: list[dict[str, str]] = field(default_factory=list)
    coverage: CoverageStats = field(default_factory=CoverageStats)
    pdf_pages: list[dict[str, Any]] = field(default_factory=list)
    pdf_fonts: list[dict[str, Any]] = field(default_factory=list)
    intake_warnings: list[str] = field(default_factory=list)

    def all_paragraphs(self) -> list[ResolvedParagraph]:
        out: list[ResolvedParagraph] = []
        out.extend(self.paragraphs)
        for tbl in self.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    out.extend(cell.paragraphs)
        out.extend(self.textbox_paragraphs)
        out.extend(self.header_footer_paragraphs)
        out.extend(self.footnote_paragraphs)
        return out

    def visible_body_text(self) -> str:
        """All visible text from body, tables, and textboxes (for DOCX<->PDF round-trip)."""
        parts: list[str] = []
        for p in self.paragraphs:
            parts.append("".join(r.text for r in p.runs if not r.vanish))
        for tbl in self.tables:
            if tbl.depth == 0:
                for row in tbl.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            parts.append("".join(r.text for r in p.runs if not r.vanish))
            else:
                for row in tbl.rows:
                    for cell in row.cells:
                        for p in cell.paragraphs:
                            parts.append("".join(r.text for r in p.runs if not r.vanish))
        for p in self.textbox_paragraphs:
            parts.append("".join(r.text for r in p.runs if not r.vanish))
        return "\n".join(x for x in parts if x.strip())
