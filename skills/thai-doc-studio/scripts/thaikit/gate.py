"""Pillar 5 — Fail-Closed 6-Gate Engine (`G0–G5`) & Export Certificate Generator."""
from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from . import __version__
from .ingest import ingest
from .model import DocumentModel
from .profiles import load_profile
from .render import RenderResult, run_render_gate
from .rules.registry import Finding, run_all_xml_rules


@dataclass
class GateStatus:
    gate_id: str
    name: str
    status: str  # PASS | WARN | PARTIAL | FAIL
    summary: str


@dataclass
class Waiver:
    rule_id: str
    reason: str
    approver: str = "user"


@dataclass
class ExportCertificate:
    file_name: str
    file_path: str
    sha256: str
    profile_name: str
    strictness: str
    rules_version: str
    timestamp: str
    render_summary: str
    coverage_summary: str
    gates: list[GateStatus] = field(default_factory=list)
    final_status: str = "NOT_READY"  # READY | CONDITIONAL | NOT_READY
    top_findings: list[Finding] = field(default_factory=list)
    all_findings: list[Finding] = field(default_factory=list)
    grouped_info: dict[str, int] = field(default_factory=dict)
    waivers_applied: list[Waiver] = field(default_factory=list)
    unchecked_items: list[str] = field(default_factory=list)
    contact_sheet_path: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "file_name": self.file_name,
            "file_path": self.file_path,
            "sha256": self.sha256,
            "profile_name": self.profile_name,
            "strictness": self.strictness,
            "rules_version": self.rules_version,
            "timestamp": self.timestamp,
            "render_summary": self.render_summary,
            "coverage_summary": self.coverage_summary,
            "final_status": self.final_status,
            "gates": [asdict(g) for g in self.gates],
            "waivers_applied": [asdict(w) for w in self.waivers_applied],
            "unchecked_items": self.unchecked_items,
            "contact_sheet_path": self.contact_sheet_path,
            "grouped_info": self.grouped_info,
            "top_findings": [f.to_dict() for f in self.top_findings],
            "all_findings": [f.to_dict() for f in self.all_findings],
        }


def run_gate(
    file_path: str | Path,
    profile_name: str = "org-worksheet",
    *,
    strictness: str | None = None,
    external_pdf: str | Path | None = None,
    png_dir: str | Path | None = None,
    pdf_out: str | Path | None = None,
    no_render: bool = False,
    pages: str | None = None,
    smart_sample: bool = False,
    use_cache: bool = True,
    update_toc: bool = False,
    waivers: list[Waiver] | None = None,
    visual_notes: str | None = None,
    forbidden_terms: list[str] | None = None,
) -> ExportCertificate:
    """Run all 6 fail-closed gates (G0–G5) and issue an Export Certificate."""
    profile = load_profile(profile_name, strictness=strictness)
    if forbidden_terms:
        existing = list(profile.get("forbidden_terms") or [])
        profile["forbidden_terms"] = existing + [t for t in forbidden_terms if t not in existing]
    model: DocumentModel = ingest(file_path)
    waiver_map = {w.rule_id.upper(): w for w in (waivers or [])}

    all_findings: list[Finding] = []
    unchecked: list[str] = []
    gates: list[GateStatus] = []

    # --- G0: Intake & Coverage Invariants (ING-04) ---
    if model.file_type == "docx":
        c = model.coverage
        cov_str = (
            f"paragraphs {c.body_paragraphs_scanned}/{c.body_paragraphs_xml} · "
            f"cells {c.table_cells_scanned}/{c.table_cells_xml} · "
            f"runs {c.runs_scanned}/{c.runs_xml} · "
            f"textboxes {c.textboxes_scanned}/{c.textboxes_xml} · "
            f"hf {c.headers_footers_scanned}/{c.headers_footers_xml} · "
            f"comments {c.comments_scanned}/{c.comments_xml}"
        )
        if not c.is_complete:
            f = Finding("ING-04", "ERROR", f"Coverage invariant ล้มเหลว: {', '.join(c.mismatches())}", "document", "ING-04:coverage", False)
            all_findings.append(f)
            gates.append(GateStatus("G0", "อินพุตและ Coverage", "FAIL", f"อ่านไม่ครบ ({', '.join(c.mismatches())})"))
        else:
            gates.append(GateStatus("G0", "อินพุตและ Coverage", "PASS", "อ่านครบ 100% ทุกแหล่ง XML"))
    else:
        cov_str = f"pdf_pages {len(model.pdf_pages)} · fonts {len(model.pdf_fonts)}"
        gates.append(GateStatus("G0", "อินพุตและ Coverage", "PASS" if model.pdf_pages else "FAIL", f"PDF {len(model.pdf_pages)} หน้า"))

    # Run all XML rules on DOCX
    xml_findings = run_all_xml_rules(model, profile) if model.file_type == "docx" else []
    all_findings.extend(xml_findings)

    # Helper to classify findings with waiver support (ERROR can NEVER be waived!)
    applied_waivers: list[Waiver] = []
    seen_waivers: set[str] = set()

    def _split_waived(items: list[Finding]) -> tuple[list[Finding], list[Finding], list[Finding]]:
        errs, warns, infos = [], [], []
        for f in items:
            if f.severity == "ERROR":
                errs.append(f)
            elif f.severity == "WARN":
                if f.rule_id.upper() in waiver_map:
                    if f.rule_id.upper() not in seen_waivers:
                        applied_waivers.append(waiver_map[f.rule_id.upper()])
                        seen_waivers.add(f.rule_id.upper())
                else:
                    warns.append(f)
            else:
                infos.append(f)
        return errs, warns, infos

    # --- G1: Placeholders & Numeric Consistency ---
    g1_items = [f for f in xml_findings if f.rule_id in {"PKG-05", "TBL-07"}]
    g1_e, g1_w, _ = _split_waived(g1_items)
    if g1_e:
        gates.append(GateStatus("G1", "ข้อมูล/ตัวเลข/Placeholder", "FAIL", f"พบข้อผิดพลาด {len(g1_e)} รายการ ({', '.join(f.rule_id for f in g1_e)})"))
    elif g1_w:
        gates.append(GateStatus("G1", "ข้อมูล/ตัวเลข/Placeholder", "WARN", f"พบคำเตือน {len(g1_w)} รายการ"))
    else:
        gates.append(GateStatus("G1", "ข้อมูล/ตัวเลข/Placeholder", "PASS", "ไม่พบ Placeholder ค้างและตัวเลขแถวรวมถูกต้อง"))

    # --- G2: Structural XML Rules (FNT / PAR / TBL / DUP / CLR / ACA / XREF / SAD) ---
    g2_items = [
        f
        for f in xml_findings
        if f.rule_id.startswith(("FNT-", "PAR-", "TBL-", "DUP-", "CLR-", "ACA-", "XREF-", "SAD-")) and f.rule_id != "TBL-07"
    ]
    g2_e, g2_w, g2_i = _split_waived(g2_items)
    if g2_e:
        gates.append(GateStatus("G2", "ฟอร์แมตโครงสร้าง XML", "FAIL", f"ERROR {len(g2_e)} · WARN {len(g2_w)}"))
    elif g2_w:
        gates.append(GateStatus("G2", "ฟอร์แมตโครงสร้าง XML", "WARN", f"WARN {len(g2_w)} รายการ (ต้องแก้หรือ waiver พร้อมเหตุผล)"))
    else:
        gates.append(GateStatus("G2", "ฟอร์แมตโครงสร้าง XML", "PASS", f"ผ่านครบทุกกฎ XML (INFO {len(g2_i)})"))

    # --- G3: Real Render & Round-Trip ---
    rnd: RenderResult = run_render_gate(
        model,
        profile,
        external_pdf=external_pdf,
        png_dir=png_dir,
        pdf_out=pdf_out,
        no_render=no_render,
        pages=pages,
        smart_sample=smart_sample,
        use_cache=use_cache,
        update_toc=update_toc,
    )
    all_findings.extend(rnd.findings)
    g3_e, g3_w, _ = _split_waived(rnd.findings)
    if rnd.status == "UNAVAILABLE":
        render_summary = f"ไม่ได้เรนเดอร์ ({'; '.join(rnd.notes[:1])})"
        unchecked.append("G3 เรนเดอร์จริง DOCX→PDF (ยังไม่ได้เรนเดอร์)")
        gates.append(GateStatus("G3", "เรนเดอร์จริง & Round-Trip", "PARTIAL", "ไม่ได้เรนเดอร์จริง"))
    else:
        font_tag = "ฟอนต์จริงครบ" if rnd.true_font_verified else "ฟอนต์เทียบเคียง (ยังไม่พบ TH Sarabun จริงใน PDF)"
        render_summary = f"{rnd.backend} → PDF {rnd.page_count} หน้า · {font_tag} · Round-trip {rnd.roundtrip_ratio*100:.1f}%"
        if not rnd.true_font_verified:
            unchecked.append("FNT-05 ฟอนต์จริง (TH Sarabun New/PSK ยังไม่ติดตั้งบนเครื่องเรนเดอร์)")
        if g3_e:
            gates.append(GateStatus("G3", "เรนเดอร์จริง & Round-Trip", "FAIL", f"ERROR {len(g3_e)} ({', '.join(f.rule_id for f in g3_e)})"))
        elif g3_w or not rnd.true_font_verified:
            gates.append(GateStatus("G3", "เรนเดอร์จริง & Round-Trip", "PARTIAL", f"{rnd.page_count} หน้า · {font_tag}"))
        else:
            gates.append(GateStatus("G3", "เรนเดอร์จริง & Round-Trip", "PASS", f"{rnd.page_count} หน้า · ฟอนต์จริงครบ · ข้อความครบ 100%"))

    # --- G4: Visual Layout Audit ---
    if visual_notes and visual_notes.strip():
        gates.append(GateStatus("G4", "ตรวจภาพด้วยสายตา", "PASS", visual_notes.strip()[:90]))
    else:
        unchecked.append("G4 ตรวจภาพหน้ากระดาษด้วยสายตา (ยังไม่แนบผล layout-inspector)")
        hint = f"สร้างภาพแล้ว ({len(rnd.png_paths)} หน้า) รอตรวจสายตา" if rnd.png_paths else "ยังไม่ได้ตรวจภาพหน้ากระดาษ"
        gates.append(GateStatus("G4", "ตรวจภาพด้วยสายตา", "PARTIAL", hint))

    # --- G5: Package Hygiene ---
    g5_items = [f for f in xml_findings if f.rule_id in {"PKG-01", "PKG-02", "PKG-03", "PKG-04"}]
    g5_e, g5_w, _ = _split_waived(g5_items)
    if g5_e:
        gates.append(GateStatus("G5", "ความสะอาดแพ็กเกจส่งงาน", "FAIL", f"พบปัญหา {len(g5_e)} รายการ ({', '.join(f.rule_id for f in g5_e)})"))
    elif g5_w:
        gates.append(GateStatus("G5", "ความสะอาดแพ็กเกจส่งงาน", "WARN", f"พบคำเตือน {len(g5_w)} รายการ ({', '.join(f.rule_id for f in g5_w)})"))
    else:
        gates.append(GateStatus("G5", "ความสะอาดแพ็กเกจส่งงาน", "PASS", "สะอาด ไม่มีคอมเมนต์/tracked changes/ข้อความซ่อน"))

    # Final Fail-Closed Status
    all_e, all_w, all_i = _split_waived(all_findings)
    has_fail = any(g.status == "FAIL" for g in gates) or len(all_e) > 0
    has_unwaived_warn = len(all_w) > 0
    has_partial = any(g.status == "PARTIAL" for g in gates) or len(unchecked) > 0

    if has_fail or has_unwaived_warn:
        final_status = "NOT_READY"
    elif has_partial:
        final_status = "CONDITIONAL"
    else:
        final_status = "READY"

    # Root-cause grouped INFO summary + Top-10 Triage (ERROR first, then unwaived WARN)
    grouped_info: dict[str, int] = {}
    for f in all_i:
        grouped_info[f.root_cause_key] = grouped_info.get(f.root_cause_key, 0) + 1

    triage_pool = all_e + all_w
    top_findings = triage_pool[:10]

    return ExportCertificate(
        file_name=Path(file_path).name,
        file_path=str(Path(file_path).resolve()),
        sha256=model.sha256,
        profile_name=profile["name"],
        strictness=profile.get("strictness", "standard"),
        rules_version=__version__,
        timestamp=datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        render_summary=render_summary,
        coverage_summary=cov_str,
        gates=gates,
        final_status=final_status,
        top_findings=top_findings,
        all_findings=all_findings,
        grouped_info=grouped_info,
        waivers_applied=applied_waivers,
        unchecked_items=unchecked,
        contact_sheet_path=rnd.contact_sheet_path,
    )


def format_certificate(cert: ExportCertificate) -> str:
    """Render human-readable Export Certificate matching v2.1 spec."""
    status_label = {
        "READY": "READY (พร้อมส่ง — ผ่านครบทุกด่านจริง)",
        "CONDITIONAL": "CONDITIONAL (ผ่านแบบมีเงื่อนไข — ดูรายการตรวจไม่ได้/ตรวจบางส่วนด้านล่าง)",
        "NOT_READY": "NOT_READY (ไม่พร้อมส่ง — ต้องแก้ไขหรือ waiver รายการที่ค้างก่อน)",
    }.get(cert.final_status, cert.final_status)

    lines = [
        "======================================================================",
        "EXPORT CERTIFICATE — THAI DOC STUDIO v3.1",
        "======================================================================",
        f"ไฟล์      : {cert.file_name}   sha256: {cert.sha256[:16]}...",
        f"โปรไฟล์   : {cert.profile_name} / {cert.strictness}   กฎเวอร์ชัน: {cert.rules_version}",
        f"เวลาตรวจ  : {cert.timestamp}",
        f"เรนเดอร์  : {cert.render_summary}",
        f"COVERAGE : {cert.coverage_summary}",
        "----------------------------------------------------------------------",
    ]
    for g in cert.gates:
        lines.append(f"{g.gate_id:<3} {g.name:<26} [{g.status:<7}] {g.summary}")
    lines.append("----------------------------------------------------------------------")
    lines.append(f"สถานะสุดท้าย: {status_label}")
    if cert.top_findings:
        lines.append("")
        lines.append(f"รายการที่ต้องจัดการก่อนส่ง (Top {len(cert.top_findings)} Triage):")
        for idx, f in enumerate(cert.top_findings, start=1):
            fix_hint = " [แก้ได้ด้วย thaikit fix]" if f.auto_fixable else ""
            lines.append(f"  {idx}. [{f.severity} {f.rule_id}] {f.message}{fix_hint}")
    if cert.waivers_applied:
        lines.append("")
        lines.append("ข้อยกเว้นที่ได้รับอนุมัติ (Waivers):")
        for w in cert.waivers_applied:
            lines.append(f"  - {w.rule_id}: {w.reason} (ผู้อนุมัติ: {w.approver})")
    if cert.unchecked_items:
        lines.append("")
        lines.append("รายการที่ยังตรวจไม่ได้ / ตรวจบางส่วน:")
        for u in cert.unchecked_items:
            lines.append(f"  - {u}")
    if cert.grouped_info:
        lines.append("")
        lines.append("สรุป INFO (จัดกลุ่มตามรากสาเหตุ): " + ", ".join(f"{k}({v})" for k, v in cert.grouped_info.items()))
    if cert.contact_sheet_path:
        lines.append(f"Contact Sheet: {cert.contact_sheet_path}")
    lines.append("======================================================================")
    return "\n".join(lines)


def format_certificate_compact(cert: ExportCertificate) -> str:
    """Token-efficient (~70% shorter) Export Certificate for agent loops while preserving all fail-closed facts."""
    gate_str = " ".join(f"{g.gate_id}:{g.status}" for g in cert.gates)
    lines = [
        f"[THAIKIT v{cert.rules_version}] {cert.file_name} | status={cert.final_status} | profile={cert.profile_name}/{cert.strictness}",
        f"GATES: {gate_str}",
        f"RENDER: {cert.render_summary}",
        f"COV: {cert.coverage_summary}",
    ]
    if cert.top_findings:
        lines.append(f"TRIAGE ({len(cert.top_findings)}):")
        for f in cert.top_findings:
            fix = " [fixable]" if f.auto_fixable else ""
            lines.append(f"  - {f.severity} {f.rule_id}@{f.location}: {f.message[:110]}{fix}")
    if cert.unchecked_items:
        lines.append("UNCHECKED: " + " | ".join(cert.unchecked_items))
    if cert.grouped_info:
        lines.append("INFO: " + ", ".join(f"{k}({v})" for k, v in cert.grouped_info.items()))
    if cert.contact_sheet_path:
        lines.append(f"SHEET: {cert.contact_sheet_path}")
    return "\n".join(lines)
