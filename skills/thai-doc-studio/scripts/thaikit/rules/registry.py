"""Central rule registry, finding dataclass, severity escalation, and auto-catalog generator."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
from typing import Any, Callable

from ..model import DocumentModel


@dataclass
class RuleDef:
    rule_id: str
    pillar: str  # FNT | PAR | TBL | PKG | ING | RND
    title: str
    default_severity: str  # ERROR | WARN | INFO
    auto_fixable: bool
    description: str


@dataclass
class Finding:
    rule_id: str
    severity: str  # ERROR | WARN | INFO
    message: str
    location: str = ""
    root_cause_key: str = ""
    auto_fixable: bool = False
    details: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


RULES: dict[str, RuleDef] = {}


def register_rule(
    rule_id: str,
    pillar: str,
    title: str,
    default_severity: str,
    auto_fixable: bool,
    description: str,
) -> None:
    RULES[rule_id] = RuleDef(
        rule_id=rule_id,
        pillar=pillar,
        title=title,
        default_severity=default_severity,
        auto_fixable=auto_fixable,
        description=description,
    )


def effective_severity(rule_id: str, base_sev: str, profile: dict[str, Any]) -> str:
    strictness = (profile.get("strictness") or "standard").lower()
    if base_sev == "ERROR":
        return "ERROR"
    if strictness == "strict" and base_sev == "WARN":
        # Escalate key typography, table, and Thai text WARNs in strict mode
        if rule_id in {"FNT-02", "FNT-04", "FNT-06", "PAR-05", "PAR-07", "TBL-02", "TBL-03", "TBL-04", "TBL-09"}:
            return "ERROR"
    if strictness == "lenient" and base_sev == "WARN":
        if rule_id in {"FNT-06", "FNT-08", "PAR-02", "PAR-03", "TBL-06", "TBL-09"}:
            return "INFO"
    return base_sev


def run_all_xml_rules(model: DocumentModel, profile: dict[str, Any]) -> list[Finding]:
    from . import academic, colors, consistency, duplicates, fonts, package, paragraphs, sad_logic, tables

    findings: list[Finding] = []
    for mod in (fonts, paragraphs, tables, package, duplicates, colors, academic, consistency, sad_logic):
        findings.extend(mod.check(model, profile))
    # Apply profile strictness adjustment
    for f in findings:
        f.severity = effective_severity(f.rule_id, f.severity, profile)
        if not f.root_cause_key:
            f.root_cause_key = f.rule_id
    return findings


def generate_rules_catalog_md() -> str:
    """Auto-generate `references/rules-catalog.md` directly from registered rules."""
    # Ensure all rule modules are imported so RULES is populated
    from . import academic, colors, consistency, duplicates, fonts, package, paragraphs, sad_logic, tables  # noqa: F401

    lines = [
        "# Thai Doc Studio v4.0 — Rules Catalog (Auto-Generated)",
        "",
        "> ไฟล์นี้สร้างอัตโนมัติจากโค้ดใน `scripts/thaikit/rules/` ด้วยคำสั่ง `python -m thaikit catalog` ห้ามแก้ไขด้วยมือเพื่อป้องกันคลาดเคลื่อนจากโค้ด",
        "",
        "| รหัส | เสา | ชื่อกฎ | ระดับตั้งต้น | แก้อัตโนมัติ | รายละเอียด |",
        "| :--- | :---: | :--- | :---: | :---: | :--- |",
    ]
    for rid in sorted(RULES.keys()):
        r = RULES[rid]
        fix_str = "ได้ (allow-list)" if r.auto_fixable else "ไม่ได้ (รายงาน)"
        lines.append(f"| `{r.rule_id}` | {r.pillar} | {r.title} | **{r.default_severity}** | {fix_str} | {r.description} |")
    lines.append("")
    return "\n".join(lines)
