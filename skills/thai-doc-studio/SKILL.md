---
name: thai-doc-studio
description: Production Thai Word (.docx) & PDF document studio (v2.2). Use whenever creating, formatting/typesetting books, merging multiple .docx files into a single book, auditing, auto-fixing, or certifying Thai worksheets, SAD workbooks, course reports, or theses. Enforces fail-closed 6-gate verification (G0-G5), real Word COM/LibreOffice rendering via PyMuPDF, 100% XML coverage invariants, safe dry-run auto-fixing, and Export Certificates.
---

# Thai Doc Studio v2.2

> Core rule: **ห้ามบอกว่า "พร้อมส่ง" จนกว่าจะมี Export Certificate ที่ผ่านครบทุกด่านจริง** (Fail-Closed).

All paths below are relative to this skill folder (`skills/thai-doc-studio/`). Run `thaikit` with `PYTHONPATH="<skill_dir>/scripts" python -m thaikit <command>`.

## 1. Environment Preflight (Run Once per Machine)

```powershell
$env:PYTHONPATH = "$env:USERPROFILE\.gemini\config\plugins\thai-doc-studio\skills\thai-doc-studio\scripts"
python -m thaikit doctor
```

Check `render_backend` (`word-com` on Windows, `libreoffice` fallback) and `has_true_sarabun`. If `TH Sarabun New` / `TH SarabunPSK` is not installed on the OS, rendered PDFs use substitute fonts and `FNT-05` honestly reports `PARTIAL (เรนเดอร์เทียบเคียง)`.

## 2. Select or Learn a Profile

Built-in YAML profiles in `profiles/`:
- `org-worksheet`: ใบงานขาว-ดำ (`TH Sarabun New`, 18/16/15 pt, จัดชิดซ้าย `left` ป้องกันตัวอักษรไทยแตก, ไม่บังคับสารบัญ/บรรณานุกรม/Caption ตาราง, รายชื่อสมาชิกแบบ Tab Stop ไม่ใส่ตาราง)
- `sad-worksheet`: ใบงานวิเคราะห์ระบบ (SAD) เน้นตารางเยอะ (`TH SarabunPSK`/`TH Sarabun New`, จัดชิดซ้าย, ตรวจความถูกต้องตารางเข้มข้น)
- `report-th`: รายงานวิชาการทั่วไป (มีสารบัญ, Caption ตาราง, บรรณานุกรม APA 7, ขอบซ้าย 3.81 ซม.)
- `thesis-th`: วิทยานิพนธ์/โปรเจกต์จบ (`strict` mode — ยกระดับ WARN หลักเป็น ERROR)

If the lecturer provides a template `.docx`, extract a custom profile first and confirm the extracted values with the user:
```powershell
python -m thaikit profile "path\to\lecturer_template.docx" -o custom-teacher.yaml --name custom-teacher
```

## 3. Three-Role Workflow (Writer · Auditor · Layout Inspector)

### Role A — Writer (Build & Safe Fix)
1. **Intake**: Run `python -m thaikit intake <source_file>` on any existing `.docx`/`.pdf` sources. Verify `ING-04` coverage is 100%. Never fabricate facts, statistics, citations, or student IDs; use `[ต้องการข้อมูล: ...]` if missing.
2. **Build**:
   - For structured academic reports (`report-th` / `thesis-th`): write Markdown per `references/markdown-syntax.md` and build with `python scripts/build_report.py report.md -o out.docx --profile report-th`.
   - For data analysis: run `python scripts/analyze_data.py data.csv --outdir analysis` (see `references/analysis-guide.md`).
   - For worksheets (`org-worksheet` / `sad-worksheet`): use `Builder` from `scripts/build_report.py` with `left` alignment, `1.27 cm` first-line indent, monochrome `#000000`, `w:bCs`/`w:iCs`/`w:szCs`, `w:lang="th-TH"`, fixed table widths, `w:tblHeader`, and `w:cantSplit`.
3. **Never declare "พร้อมส่ง" directly** — pass the file to the Export Gate.

### Role B — Auditor (Fail-Closed Gates G0–G5)
Run the full gate with PNG rendering enabled (use `--pdf <word_exported.pdf>` if the user already exported PDF from Word):
```powershell
python -m thaikit gate "out.docx" --profile org-worksheet --png-dir "render_preview"
```
- **G0 (Intake & Coverage)**: Verifies `scanned == xml` across paragraphs, table cells (including nested/merged), runs, textboxes, headers/footers, footnotes, and comments (`ING-04`). Any mismatch blocks immediately.
- **G1 (Data & Placeholders)**: Blocks `[ต้องการข้อมูล]` / `TODO` (`PKG-05`) and numeric sum mismatches in `รวม`/`Total` rows (`TBL-07`).
- **G2 (XML Rules)**: Checks `FNT`, `PAR`, `TBL` rules (see auto-generated `references/rules-catalog.md`).
- **G3 (Real Render & Round-Trip)**: Converts `.docx → .pdf` via **Microsoft Word COM** (or LibreOffice fallback), inspects real embedded fonts (`FNT-05`), blank pages, margin overflow (`TBL-05`), tofu glyphs (`FNT-07`), and DOCX↔PDF round-trip text parity (`ING-06`).
- **G4 (Visual Layout Audit)**: Delegates `render_preview/contact_sheet.png` + flagged pages to **Role C (Layout Inspector)** — a read-only subagent returning **text-only** page findings (preserves main context & prompt cache). Once inspected, pass `--visual-notes "Checked N/N pages: ..."` to finalize G4.
- **G5 (Package Hygiene & Certificate)**: Blocks leftover comments (`PKG-02`), tracked changes (`PKG-03`), hidden text (`PKG-04`), and flags machine-default author metadata (`PKG-01`).

### Safe Auto-Fix Loop (`fix.py`), Book Formatter (`format_book.py`) & Book Merger (`merge.py`)
1. **Safe Auto-Fix** (allow-listed mechanical fixes: `FNT-03/04/06/11`, `PAR-01/05/07`, `TBL-03/04`, `PKG-01`):
   ```powershell
   python -m thaikit fix "out.docx" --profile org-worksheet            # dry-run first
   python -m thaikit fix "out.docx" --profile org-worksheet --apply    # backup + fix + re-gate
   ```
2. **Book / Document Formatter (`thaikit format`)** — จัดรูปเล่มไฟล์ `.docx` ดิบให้ได้มาตรฐานทั้งหน้ากระดาษ ฟอนต์ไทยทุกสคริปต์ สไตล์หัวข้อ ตาราง `fixed` และเลขหน้าโดยไม่แตะเนื้อหา:
   ```powershell
   python -m thaikit format "draft.docx" -o "formatted.docx" --profile report-th --dry-run
   python -m thaikit format "draft.docx" -o "formatted.docx" --profile report-th --page-numbers book --chapter-page-break --gate
   ```
3. **Document Merger / Binder (`thaikit merge`)** — รวมไฟล์ `.docx` หลายไฟล์เป็นเล่มเดียวพร้อม re-map รูปภาพ, Hyperlink, Numbering, Styles, Section Break และเลขหน้าแยกส่วน (`cover` → `front` ก ข ค → `body` 1 2 3):
   ```powershell
   python -m thaikit merge cover.docx ch1.docx ch2.docx refs.docx -o book.docx --profile report-th --toc --format --gate
   python -m thaikit merge --manifest book.yaml -o book.docx --gate
   ```

## 4. Delivery Policy
Always include the **Export Certificate** summary when delivering:
- **`READY` (พร้อมส่ง)**: All 6 gates `PASS`, zero `ERROR`, zero unwaived `WARN`, zero unchecked items.
- **`CONDITIONAL` (ผ่านแบบมีเงื่อนไข)**: Zero `ERROR` and zero unwaived `WARN`, but lists every `PARTIAL`/unchecked condition (e.g., substitute font or skipped visual check).
- **`NOT_READY` (ไม่พร้อมส่ง)**: Any `ERROR` or unwaived `WARN`. Present the Top-10 Triage items clearly.
- Note: `ERROR` can **never** be waived. `WARN` may be waived only with `--waiver "RULE_ID=explicit reason"`.

## Files
- `scripts/thaikit/` — v2.2 engine (`doctor`, `ingest`, `normalize`, `model`, `rules/`, `render`, `fix`, `format_book`, `merge`, `gate`, `profiles`)
- `scripts/build_report.py`, `scripts/analyze_data.py` — Markdown-to-DOCX academic builder & statistical analyzer
- `profiles/` — YAML gate profiles (`org-worksheet`, `sad-worksheet`, `report-th`, `thesis-th`) + JSON builder profiles
- `references/rules-catalog.md` — Auto-generated rule catalog (`python -m thaikit catalog -o references/rules-catalog.md`)
- `tests/test_thaikit.py` — Mutation, property, and fail-closed gate verification suite
