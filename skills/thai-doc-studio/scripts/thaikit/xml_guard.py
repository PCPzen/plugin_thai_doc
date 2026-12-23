"""Pre/Post-Save OOXML Health Guard (`thaikit xml-check`).

Validates that a `.docx` archive is structurally sound, uses valid OOXML namespaces
(catching stdlib ElementTree `ns0:` corruption), has intact required parts, and no
duplicate bookmark IDs that could trigger Microsoft Word repair prompts.
"""
from __future__ import annotations

import re
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from lxml import etree as ET

REQUIRED_PARTS = (
    "[Content_Types].xml",
    "_rels/.rels",
    "word/document.xml",
    "word/styles.xml",
)

BAD_NS_PREFIX_RE = re.compile(rb"<\s*/?\s*ns\d+:")
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


@dataclass
class XmlHealthReport:
    file_path: str
    is_valid: bool
    parts_checked: int = 0
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def validate_docx_xml(docx_path: str | Path) -> XmlHealthReport:
    """Validate `.docx` ZIP + lxml XML parseability + OOXML namespace & bookmark integrity."""
    p = Path(docx_path)
    errors: list[str] = []
    warnings: list[str] = []
    parts_checked = 0

    if not p.exists():
        return XmlHealthReport(str(p), False, 0, [f"File not found: {p}"])
    if not zipfile.is_zipfile(p):
        return XmlHealthReport(str(p), False, 0, [f"Not a valid ZIP/DOCX archive: {p}"])

    try:
        with zipfile.ZipFile(p, "r") as zf:
            names = set(zf.namelist())
            for req in REQUIRED_PARTS:
                if req not in names:
                    errors.append(f"Missing required OOXML part: {req}")

            for name in sorted(names):
                if not (name.endswith(".xml") or name.endswith(".rels")):
                    continue
                raw = zf.read(name)
                parts_checked += 1
                if BAD_NS_PREFIX_RE.search(raw):
                    errors.append(f"Corrupted stdlib ElementTree namespace prefix (ns0:) detected in {name}")
                try:
                    root = ET.fromstring(raw)
                except ET.XMLSyntaxError as exc:
                    errors.append(f"XML syntax error in {name}: {exc}")
                    continue

                if name == "word/document.xml":
                    body = root.find(f"{{{W_NS}}}body")
                    if body is None:
                        errors.append("word/document.xml missing <w:body>")
                    else:
                        seen_bm: dict[str, int] = {}
                        for bm in body.iter(f"{{{W_NS}}}bookmarkStart"):
                            bid = bm.get(f"{{{W_NS}}}id")
                            if bid is not None:
                                seen_bm[bid] = seen_bm.get(bid, 0) + 1
                        dups = [k for k, v in seen_bm.items() if v > 1]
                        if dups:
                            warnings.append(f"Duplicate bookmarkStart w:id detected: {dups[:5]}")
    except zipfile.BadZipFile as exc:
        errors.append(f"Corrupted ZIP archive: {exc}")

    return XmlHealthReport(
        file_path=str(p),
        is_valid=len(errors) == 0,
        parts_checked=parts_checked,
        errors=errors,
        warnings=warnings,
    )


def format_xml_health_report(rep: XmlHealthReport) -> str:
    status = "PASS" if rep.is_valid else "FAIL"
    lines = [
        f"=== THAIKIT XML GUARD [{status}] ===",
        f"File          : {rep.file_path}",
        f"Parts Checked : {rep.parts_checked}",
    ]
    for e in rep.errors:
        lines.append(f"  [ERROR] {e}")
    for w in rep.warnings:
        lines.append(f"  [WARN]  {w}")
    return "\n".join(lines)
