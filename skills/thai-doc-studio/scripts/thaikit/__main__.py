"""Unified CLI entry point (`python -m thaikit <command>`)."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from .compact import compact_docx_sections, format_compact_report
from .diagram import check_svg_overlaps, render_diagram_from_spec
from .doctor import format_doctor_report, run_doctor
from .fix import format_fix_report, run_safe_fix
from .format_book import format_book_docx, format_book_report
from .gate import Waiver, format_certificate, format_certificate_compact, run_gate
from .ingest import format_intake_report, ingest
from .merge import MergeItem, format_merge_report, load_merge_manifest, merge_docx_files
from .profiles import learn_profile_from_docx, list_profiles, load_profile, save_profile_yaml
from .rules.registry import generate_rules_catalog_md
from .xml_guard import format_xml_health_report, validate_docx_xml


def _parse_waivers(raw_list: list[str] | None) -> list[Waiver]:
    out: list[Waiver] = []
    for item in raw_list or []:
        p = Path(item)
        if p.exists() and p.is_file():
            data = json.loads(p.read_text(encoding="utf-8"))
            for row in data if isinstance(data, list) else [data]:
                out.append(Waiver(rule_id=row["rule_id"], reason=row["reason"], approver=row.get("approver", "user")))
        elif "=" in item:
            rid, reason = item.split("=", 1)
            out.append(Waiver(rule_id=rid.strip(), reason=reason.strip(), approver="user"))
    return out


def main(argv: list[str] | None = None) -> int:
    # Ensure UTF-8 console output on Windows
    if hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8")
            sys.stderr.reconfigure(encoding="utf-8")
        except Exception:
            pass

    ap = argparse.ArgumentParser(prog="thaikit", description="Thai Doc Studio v4.0 CLI")
    sub = ap.add_subparsers(dest="cmd", required=True)

    # doctor
    p_doc = sub.add_parser("doctor", help="Check Python packages, Word COM/LibreOffice, and Thai fonts")
    p_doc.add_argument("--json", action="store_true")

    # intake
    p_in = sub.add_parser("intake", help="Run multi-source ingestion and print Intake Report (ING-07)")
    p_in.add_argument("file")

    # gate
    p_gate = sub.add_parser("gate", help="Run fail-closed 6-gate audit (G0-G5) and issue Export Certificate")
    p_gate.add_argument("file")
    p_gate.add_argument("--profile", default="org-worksheet", help=f"Profile name or YAML path ({', '.join(list_profiles())})")
    p_gate.add_argument("--strictness", choices=["lenient", "standard", "strict"], default=None)
    p_gate.add_argument("--pdf", default=None, help="Existing exported PDF from Word to verify against DOCX")
    p_gate.add_argument("--pdf-out", default=None, help="Save rendered PDF to this path")
    p_gate.add_argument("--png-dir", default=None, help="Directory to render page PNGs and contact_sheet.png")
    p_gate.add_argument("--pages", default=None, help="Selective page ranges to render as PNGs (e.g. '1-6,12,20-25')")
    p_gate.add_argument("--g4-sample", choices=["all", "smart"], default="all", help="Smart G4 sampling renders only high-risk pages (saves 60-75% tokens/time)")
    p_gate.add_argument("--no-cache", action="store_true", help="Bypass SHA-256 PDF render cache")
    p_gate.add_argument("--update-toc", action="store_true", help="Update TOC/fields via Word COM and save DOCX before exporting PDF")
    p_gate.add_argument("--no-render", action="store_true", help="Skip DOCX->PDF rendering (Gate G3 becomes PARTIAL)")
    p_gate.add_argument("--format", dest="out_format", choices=["full", "compact", "json"], default="full", help="Output verbosity (compact saves ~70% tokens)")
    p_gate.add_argument("--waiver", action="append", help="Waive WARN as 'RULE_ID=reason' or path to JSON file")
    p_gate.add_argument("--forbidden-terms", default=None, help="Comma-separated retired/forbidden terms to scan across the entire book (SAD-03)")
    p_gate.add_argument("--visual-notes", default=None, help="Summary from layout-inspector visual check to mark G4 PASS")
    p_gate.add_argument("--cert-out", default=None, help="Save text certificate to path")
    p_gate.add_argument("--json-out", default=None, help="Save JSON certificate to path")

    # fix
    p_fix = sub.add_parser("fix", help="Safe allow-list auto-fixer (dry-run by default)")
    p_fix.add_argument("file")
    p_fix.add_argument("--profile", default="org-worksheet")
    p_fix.add_argument("--apply", action="store_true", help="Apply fixes (creates .bak.docx backup + log + re-runs gate)")
    p_fix.add_argument("--only", default=None, help="Comma-separated rule IDs to fix (e.g., FNT-03,PAR-07,CLR-01,DUP-01,TBL-02)")
    p_fix.add_argument("--bw", action="store_true", help="Force pure Black & White (#000000 text/styles/TOC + #F2F2F2 shadings)")
    p_fix.add_argument("--merge-split-tables", action="store_true", help="Merge split tables separated by identical repeated headings (DUP-01)")
    p_fix.add_argument("--fit-tables", action="store_true", help="Proportionally scale oversized tables to fit printable width (TBL-02)")
    p_fix.add_argument("--prevent-orphans", action="store_true", help="Add keepNext to table Row 0 & caption/step headings (LAY-01)")
    p_fix.add_argument("--wire-lot-lof", action="store_true", help="Wire TableCaption/FigureCaption styles to LOT & LOF fields (TOC-01)")
    p_fix.add_argument("--repair-toc", action="store_true", help="Restore missing _Toc bookmarks referenced by TOC entries (TOC-01)")
    p_fix.add_argument("--unify-table-style", action="store_true", help="Harmonize borders & cell margins across bordered data tables (TBL-09)")
    p_fix.add_argument("--thai-wrap", action="store_true", help="Add natural Thai clause spacing & NBSP after list numbers for Word en-us (PAR-13)")
    p_fix.add_argument("--appendix-dividers", action="store_true", help="Format standalone appendix divider pages to 20pt bold centered black (LAY-02)")
    p_fix.add_argument("--format", dest="out_format", choices=["full", "compact", "json"], default="full")
    p_fix.add_argument("--no-render", action="store_true", help="Skip render during post-fix gate re-run")

    # ship (one-shot v3.1 pipeline: fix -> update-toc -> gate -> export-pdf)
    p_ship = sub.add_parser("ship", help="One-shot v3.1 pipeline: safe fix -> TOC/LOT/LOF update -> 6-gate audit -> PDF export")
    p_ship.add_argument("file")
    p_ship.add_argument("--profile", default="report-th", help=f"Profile name or YAML path ({', '.join(list_profiles())})")
    p_ship.add_argument("--bw", action="store_true", help="Apply pure Black & White academic print mode")
    p_ship.add_argument("--merge-split-tables", action="store_true", help="Merge split tables with duplicate headings")
    p_ship.add_argument("--fit-tables", action="store_true", help="Auto-fit oversized tables inside margins")
    p_ship.add_argument("--prevent-orphans", action="store_true", help="Prevent orphaned table headers & step headings")
    p_ship.add_argument("--wire-lot-lof", action="store_true", help="Wire LOT/LOF TableCaption/FigureCaption styles")
    p_ship.add_argument("--repair-toc", action="store_true", help="Restore missing _Toc bookmarks")
    p_ship.add_argument("--unify-table-style", action="store_true", help="Harmonize table borders & cell margins (TBL-09)")
    p_ship.add_argument("--thai-wrap", action="store_true", help="Apply natural Thai clause spacing & NBSP for Word en-us (PAR-13)")
    p_ship.add_argument("--appendix-dividers", action="store_true", help="Standardize appendix divider pages (LAY-02)")
    p_ship.add_argument("--forbidden-terms", default=None, help="Comma-separated retired/forbidden terms to check (SAD-03)")
    p_ship.add_argument("--update-toc", action="store_true", help="Refresh TOC/fields via Word COM before exporting PDF")
    p_ship.add_argument("--pdf-out", default=None, help="Export final PDF to this path")
    p_ship.add_argument("--png-dir", default=None, help="Directory for rendered PNG previews")
    p_ship.add_argument("--g4-sample", choices=["all", "smart"], default="smart", help="Default 'smart' renders high-risk pages only")
    p_ship.add_argument("--no-render", action="store_true", help="Skip Word COM/LibreOffice render")
    p_ship.add_argument("--format", dest="out_format", choices=["full", "compact", "json"], default="compact")

    # diagram-check (SVG text-on-line collision checker)
    p_diag = sub.add_parser("diagram-check", help="Check an SVG diagram for text-on-line/arrow collisions before rendering")
    p_diag.add_argument("svg_file")

    # diagram (v4.0 built-in B&W SAD diagram generator: dfd-l1 | context | org-chart)
    p_dgen = sub.add_parser("diagram", help="Generate pure B&W SAD diagram (dfd-l1, context, org-chart) from JSON spec with 0-collision guard")
    p_dgen.add_argument("spec_json", help="Path to diagram specification JSON file")
    p_dgen.add_argument("-o", "--out", required=True, help="Output .svg or .png path")

    # compact (v4.0 section-scoped layout compactor with zero-data-loss proof)
    p_cmp = sub.add_parser("compact", help="Compact layout in targeted sections (e.g. appendices) with 100% zero-data-loss integrity proof")
    p_cmp.add_argument("file")
    p_cmp.add_argument("-o", "--out", default=None, help="Output .docx path (default: in-place with .bak.docx)")
    p_cmp.add_argument("--sections", default=None, help="Comma-separated section heading prefixes (e.g. 'ภาคผนวก จ,ภาคผนวก ฉ')")
    p_cmp.add_argument("--table-font", type=float, default=12.5, help="Table font size in pt (default: 12.5)")
    p_cmp.add_argument("--prose-font", type=float, default=14.0, help="Prose font size in pt (default: 14.0)")
    p_cmp.add_argument("--two-up-images", action="store_true", help="Scale images in targeted sections to fit 2 per page")
    p_cmp.add_argument("--dry-run", action="store_true", help="Preview compaction counts without saving")

    # xml-check (v4.0 OOXML health guard)
    p_xml = sub.add_parser("xml-check", help="Validate DOCX ZIP/OOXML structure, namespaces, and bookmark integrity")
    p_xml.add_argument("file")
    p_xml.add_argument("--json", action="store_true")

    # format (document formatter / typesetter)
    p_fmt = sub.add_parser("format", help="Format/typeset an existing .docx into a clean Thai book/worksheet per profile")
    p_fmt.add_argument("file")
    p_fmt.add_argument("-o", "--out", default=None, help="Output .docx path (default: in-place with .bak.docx backup)")
    p_fmt.add_argument("--profile", default="org-worksheet", help=f"Profile name or YAML path ({', '.join(list_profiles())})")
    p_fmt.add_argument("--dry-run", action="store_true", help="Preview formatting actions without modifying files")
    p_fmt.add_argument("--page-numbers", choices=["auto", "header-right", "footer-center", "book", "none"], default="auto")
    p_fmt.add_argument("--chapter-page-break", action="store_true", help="Force pageBreakBefore on Heading 1")
    p_fmt.add_argument("--first-line-cm", type=float, default=None, help="Optional first-line indent (e.g. 1.27) for prose paragraphs")
    p_fmt.add_argument("--gate", action="store_true", help="Run Export Gate after formatting")
    p_fmt.add_argument("--no-render", action="store_true", help="Skip render during post-format gate")

    # merge (document binder / merger)
    p_mrg = sub.add_parser("merge", help="Merge multiple .docx files (or a YAML manifest) into a single book")
    p_mrg.add_argument("files", nargs="*", help="Input .docx files in order (or use --manifest)")
    p_mrg.add_argument("--manifest", default=None, help="YAML manifest defining roles (cover/front/body/appendix) & orientations")
    p_mrg.add_argument("-o", "--out", required=True, help="Output merged .docx path")
    p_mrg.add_argument("--profile", default=None, help="Profile name or YAML path (default: manifest profile or report-th)")
    p_mrg.add_argument("--toc", action="store_true", help="Insert automatic Table of Contents (สารบัญ)")
    p_mrg.add_argument("--lot", action="store_true", help="Insert automatic List of Tables (สารบัญตาราง)")
    p_mrg.add_argument("--lof", action="store_true", help="Insert automatic List of Figures (สารบัญภาพ)")
    p_mrg.add_argument("--page-pos", choices=["header-right", "footer-center"], default=None)
    p_mrg.add_argument("--format", dest="do_format", action="store_true", help="Run full book formatter after merging")
    p_mrg.add_argument("--gate", action="store_true", help="Run Export Gate after merging")
    p_mrg.add_argument("--no-render", action="store_true", help="Skip render during post-merge gate")

    # profile
    p_prof = sub.add_parser("profile", help="Learn a custom YAML profile from a lecturer template .docx")
    p_prof.add_argument("template_docx")
    p_prof.add_argument("-o", "--out", required=True, help="Output YAML path")
    p_prof.add_argument("--name", default="custom-teacher")

    # catalog
    p_cat = sub.add_parser("catalog", help="Generate references/rules-catalog.md directly from rule registry")
    p_cat.add_argument("-o", "--out", default=None)

    args = ap.parse_args(argv)

    if args.cmd == "doctor":
        rep = run_doctor()
        print(json.dumps(rep.to_dict(), ensure_ascii=False, indent=2) if args.json else format_doctor_report(rep))
        return 0

    if args.cmd == "intake":
        model = ingest(args.file)
        print(format_intake_report(model))
        return 0 if model.coverage.is_complete else 2

    if args.cmd == "gate":
        f_terms = [x.strip() for x in args.forbidden_terms.split(",") if x.strip()] if args.forbidden_terms else None
        cert = run_gate(
            args.file,
            profile_name=args.profile,
            strictness=args.strictness,
            external_pdf=args.pdf,
            png_dir=args.png_dir,
            pdf_out=args.pdf_out,
            no_render=args.no_render,
            pages=args.pages,
            smart_sample=(args.g4_sample == "smart"),
            use_cache=not args.no_cache,
            update_toc=args.update_toc,
            waivers=_parse_waivers(args.waiver),
            visual_notes=args.visual_notes,
            forbidden_terms=f_terms,
        )
        if args.out_format == "json":
            txt = json.dumps(cert.to_dict(), ensure_ascii=False, indent=2)
        elif args.out_format == "compact":
            txt = format_certificate_compact(cert)
        else:
            txt = format_certificate(cert)
        print(txt)
        if args.cert_out:
            Path(args.cert_out).write_text(format_certificate(cert), encoding="utf-8")
        if args.json_out:
            Path(args.json_out).write_text(json.dumps(cert.to_dict(), ensure_ascii=False, indent=2), encoding="utf-8")
        return 0 if cert.final_status in {"READY", "CONDITIONAL"} else 1

    if args.cmd == "fix":
        prof = load_profile(args.profile)
        only = {x.strip() for x in args.only.split(",") if x.strip()} if args.only else None
        rep = run_safe_fix(
            args.file,
            prof,
            apply=args.apply,
            only_rules=only,
            bw=args.bw,
            merge_split_tables=args.merge_split_tables,
            fit_tables=args.fit_tables,
            prevent_orphans=args.prevent_orphans,
            wire_lot_lof=args.wire_lot_lof,
            repair_toc=args.repair_toc,
            unify_table_style=args.unify_table_style,
            thai_wrap=args.thai_wrap,
            appendix_dividers=args.appendix_dividers,
        )
        print(format_fix_report(rep))
        if args.apply:
            target_file = rep.saved_path or args.file
            print("\nRe-running full gate after apply...")
            cert = run_gate(target_file, profile_name=args.profile, no_render=args.no_render)
            print(format_certificate_compact(cert) if args.out_format == "compact" else format_certificate(cert))
            return 0 if cert.final_status in {"READY", "CONDITIONAL"} else 1
        return 0

    if args.cmd == "ship":
        prof = load_profile(args.profile)
        f_terms = [x.strip() for x in args.forbidden_terms.split(",") if x.strip()] if args.forbidden_terms else None
        rep = run_safe_fix(
            args.file,
            prof,
            apply=True,
            bw=args.bw,
            merge_split_tables=args.merge_split_tables,
            fit_tables=args.fit_tables,
            prevent_orphans=args.prevent_orphans,
            wire_lot_lof=args.wire_lot_lof,
            repair_toc=args.repair_toc,
            unify_table_style=args.unify_table_style,
            thai_wrap=args.thai_wrap,
            appendix_dividers=args.appendix_dividers,
        )
        target_file = rep.saved_path or args.file
        print(f"[SHIP] fix applied: {len(rep.actions)} action(s) | target: {target_file}" + (f" | backup: {rep.backup_path}" if rep.backup_path else ""))
        cert = run_gate(
            target_file,
            profile_name=args.profile,
            png_dir=args.png_dir,
            pdf_out=args.pdf_out,
            no_render=args.no_render,
            smart_sample=(args.g4_sample == "smart"),
            update_toc=args.update_toc,
            forbidden_terms=f_terms,
        )
        if args.out_format == "json":
            print(json.dumps(cert.to_dict(), ensure_ascii=False, indent=2))
        elif args.out_format == "compact":
            print(format_certificate_compact(cert))
        else:
            print(format_certificate(cert))
        return 0 if cert.final_status in {"READY", "CONDITIONAL"} else 1

    if args.cmd == "diagram-check":
        cols = check_svg_overlaps(args.svg_file)
        if not cols:
            print(f"[PASS] 0 text-on-line collisions in {args.svg_file}")
            return 0
        print(f"[FAIL] {len(cols)} text-on-line collision(s) in {args.svg_file}:")
        for c in cols:
            print(f"  - '{c.text}' bbox={c.text_bbox} collides with segment={c.segment}")
        return 1

    if args.cmd == "diagram":
        dest, cols = render_diagram_from_spec(args.spec_json, args.out)
        if cols:
            print(f"[FAIL] Generated {dest} but detected {len(cols)} text-on-line collision(s):")
            for c in cols:
                print(f"  - '{c.text}' bbox={c.text_bbox} collides with segment={c.segment}")
            return 1
        print(f"[PASS] Generated B&W diagram (0 collisions): {dest}")
        return 0

    if args.cmd == "compact":
        secs = [s.strip() for s in args.sections.split(",") if s.strip()] if args.sections else None
        rep = compact_docx_sections(
            args.file,
            output_path=args.out,
            sections=secs,
            table_font_pt=args.table_font,
            prose_font_pt=args.prose_font,
            two_up_images=args.two_up_images,
            apply=not args.dry_run,
        )
        print(format_compact_report(rep))
        return 0 if (rep.integrity_passed and rep.xml_valid) else 1

    if args.cmd == "xml-check":
        rep = validate_docx_xml(args.file)
        print(json.dumps(rep.to_dict(), ensure_ascii=False, indent=2) if args.json else format_xml_health_report(rep))
        return 0 if rep.is_valid else 1

    if args.cmd == "format":
        prof = load_profile(args.profile)
        rep = format_book_docx(
            args.file,
            prof,
            output_path=args.out,
            apply=not args.dry_run,
            page_numbers=args.page_numbers,
            chapter_page_break=args.chapter_page_break,
            first_line_cm=args.first_line_cm,
        )
        print(format_book_report(rep))
        if not args.dry_run and args.gate:
            target = args.out or args.file
            print("\nRe-running Export Gate after format...")
            cert = run_gate(target, profile_name=args.profile, no_render=args.no_render)
            print(format_certificate(cert))
            return 0 if cert.final_status in {"READY", "CONDITIONAL"} else 1
        return 0

    if args.cmd == "merge":
        if args.manifest:
            items, opts = load_merge_manifest(args.manifest)
            prof_name = args.profile or opts["profile"]
            ins_toc = args.toc or opts["insert_toc"]
            ins_lot = args.lot or opts["insert_lot"]
            ins_lof = args.lof or opts["insert_lof"]
            page_pos = args.page_pos or opts["page_number_position"]
            do_fmt = args.do_format or opts["format_after_merge"]
        else:
            if not args.files:
                ap.error("Provide input .docx files or --manifest <book.yaml>")
            items = [MergeItem(path=f) for f in args.files]
            prof_name = args.profile or "report-th"
            ins_toc, ins_lot, ins_lof = args.toc, args.lot, args.lof
            page_pos = args.page_pos or "header-right"
            do_fmt = args.do_format
        prof = load_profile(prof_name)
        rep = merge_docx_files(
            items,
            args.out,
            prof,
            insert_toc=ins_toc,
            insert_lot=ins_lot,
            insert_lof=ins_lof,
            page_number_position=page_pos,
            format_after_merge=do_fmt,
        )
        print(format_merge_report(rep))
        if args.gate:
            print("\nRunning Export Gate on merged book...")
            cert = run_gate(args.out, profile_name=prof_name, no_render=args.no_render)
            print(format_certificate(cert))
            return 0 if cert.final_status in {"READY", "CONDITIONAL"} else 1
        return 0

    if args.cmd == "profile":
        prof = learn_profile_from_docx(args.template_docx, profile_name=args.name)
        dest = save_profile_yaml(prof, args.out)
        print(f"Saved learned profile to: {dest}")
        print(json.dumps(prof, ensure_ascii=False, indent=2))
        return 0

    if args.cmd == "catalog":
        md = generate_rules_catalog_md()
        if args.out:
            out_p = Path(args.out)
            out_p.parent.mkdir(parents=True, exist_ok=True)
            out_p.write_text(md, encoding="utf-8")
            print(f"Generated rules catalog: {out_p}")
        else:
            print(md)
        return 0

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
