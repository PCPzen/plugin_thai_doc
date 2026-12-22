---
name: thai-doc-studio
description: Production Thai Word (.docx) & PDF document studio (v3.1). Use whenever creating, formatting/typesetting books, merging .docx files, enforcing pure B&W print, auditing duplicates/XREF/academic traceability, preventing orphan headers/broken TOCs, checking SVG diagram overlaps, auto-fixing, or certifying Thai worksheets, SAD/SRR workbooks, reports, or theses. Features hardened cached Word COM/LibreOffice rendering, parallel PyMuPDF, smart G4 visual sampling, lock-safe saving, token-efficient compact output, and one-shot `thaikit ship`.
---

# Thai Doc Studio v3.1

> Core rule: **ห้ามบอกว่า "พร้อมส่ง" จนกว่าจะมี Export Certificate ที่ผ่านครบทุกด่านจริง** (Fail-Closed).

Run CLI with `PYTHONPATH="<skill_dir>/scripts" python -m thaikit <command>`. Load detailed specs from `references/` only when needed (lazy-load to save tokens).

## 1. Quick Commands (Token-Efficient v3.0)

- **Preflight (once):** `python -m thaikit doctor`
- **One-shot pipeline (recommended):**
  ```powershell
  python -m thaikit ship "report.docx" --profile report-th --bw --merge-split-tables --fit-tables --prevent-orphans --wire-lot-lof --repair-toc --unify-table-style --update-toc --pdf-out "report.pdf" --png-dir "preview" --g4-sample smart --format compact
  ```
- **SVG Diagram Pre-Check (0.1s):** `python -m thaikit diagram-check "diagram.svg"`
- **Gate audit (fast & compact):**
  ```powershell
  python -m thaikit gate "report.docx" --profile report-th --png-dir "preview" --g4-sample smart --format compact
  ```
  Useful flags: `--pdf-out <path>`, `--pages 1-6,15-20`, `--update-toc`, `--no-cache`, `--no-render`, `--format full|compact|json`, `--waiver RULE_ID=reason`, `--visual-notes "..."`.
- **Safe Auto-Fixer (dry-run by default):**
  ```powershell
  python -m thaikit fix "report.docx" --profile report-th --bw --merge-split-tables --fit-tables
  python -m thaikit fix "report.docx" --profile report-th --bw --merge-split-tables --fit-tables --apply --format compact
  ```
- **Format / Merge / Learn Profile / Catalog:**
  - `python -m thaikit format "doc.docx" --profile report-th --dry-run` (remove `--dry-run` to apply)
  - `python -m thaikit merge a.docx b.docx -o book.docx --profile report-th --toc --format --gate`
  - `python -m thaikit profile "template.docx" -o custom.yaml --name custom`
  - `python -m thaikit catalog -o references/rules-catalog.md`

## 2. Profiles (`profiles/`)
- `org-worksheet` (ใบงานขาว-ดำ, `left`, 18/16/15 pt)
- `sad-worksheet` (ใบงาน SAD ตารางเยอะ)
- `report-th` (รายงานวิชาการ, ขอบซ้าย 3.81 ซม., สารบัญ + APA 7)
- `thesis-th` (`strict` mode)

## 3. New v3.0 Rule Groups (Auto-Run in `gate`)
- **Duplicate & Redundancy (`DUP-01..04`):** duplicate/split-table headings (`DUP-01`, auto-fixable `--merge-split-tables`), duplicate figure/table captions (`DUP-02`), duplicate table rows (`DUP-03`), near-duplicate prose / AI boilerplate (`DUP-04`).
- **Pure B&W Academic Print (`CLR-01`):** detects non-black text/styles/TOC & colored cell shadings (auto-fixable `--bw`).
- **Academic Traceability (`ACA-01..03`):** Won't/Out-of-Scope leakage in FR tables & A/B/C structure (`ACA-01`), In-Scope human-role vs system-verb lint (`ACA-02`), sample-size sum consistency (`ACA-03`).

## 4. Three-Role Workflow
1. **Writer:** `thaikit intake <src>` → build via `scripts/build_report.py` or `thaikit merge` / `format`. Never invent facts, stats, or signatures; use `[ต้องการข้อมูล: ...]`.
2. **Auditor:** Run `thaikit gate --g4-sample smart --format compact` (uses SHA-256 PDF render cache + parallel PyMuPDF + hardened Word COM).
3. **Layout Inspector (G4):** Delegate PNG inspection in `preview/` (only ~12–18 high-risk pages with `--g4-sample smart`) to a read-only subagent returning **text-only** findings, then re-run `gate --visual-notes "..."`.

## 5. Lazy References (`references/`)
- `rules-catalog.md` (auto-generated full rule list) · `report-structure.md` · `markdown-syntax.md` · `thai-typography.md` · `citation-apa-th.md` · `analysis-guide.md`.
