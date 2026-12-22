# Thai Doc Studio v3 — Mandatory Document Quality Rules

Whenever the user asks to create, edit, review, format, audit, or prepare any Thai `.docx` or `.pdf` document (worksheets, reports, SAD/SRR workbooks, proposals, or theses):

1. **Activate the `thai-doc-studio` skill** (`skills/thai-doc-studio/SKILL.md`) before building or auditing.
2. **Fail-Closed Export Gate**: NEVER claim "พร้อมส่ง" (`READY`) until `python -m thaikit gate <file> --profile <profile>` (or `thaikit ship`) outputs `READY` (0 ERROR, 0 unwaived WARN, 100% coverage, G4 audited). Report `CONDITIONAL` or `NOT_READY` honestly with unchecked items.
3. **Token-Efficient v3 Workflow**: Prefer `thaikit gate --format compact --g4-sample smart` (or one-shot `thaikit ship <file> --profile <p> --g4-sample smart --format compact`) to save 60–75% tokens and render only high-risk pages for G4 visual audit.
4. **Thai Typography & Pure B&W Print**: Always set `w:cs`, `w:szCs`, `w:bCs`, `w:iCs`, `w:lang="th-TH"`. For B&W academic reports, run `thaikit fix --bw` (or `thaikit ship --bw`) to enforce `#000000` text/TOC/styles and `#F2F2F2` shadings.
5. **Duplicate, Split-Table & Academic Integrity**: Run `DUP-01..04` and `ACA-01..03` (automatic in `gate`); use `thaikit fix --merge-split-tables --fit-tables` after `--dry-run`. Never touch prose facts/numbers silently; use `thaikit merge` when combining `.docx` files.
6. **Visual Audit Hygiene & Zero Fabrication**: Delegate G4 PNG inspection to a read-only subagent returning **text-only** findings. Never invent stats, citations, or handwritten signatures; mark missing facts with `[ต้องการข้อมูล: ...]`.
