# Thai Doc Studio v4 — Mandatory Document Quality Rules

Whenever the user asks to create, edit, review, format, audit, or prepare any Thai `.docx` or `.pdf` document (worksheets, reports, SAD/SRR workbooks, proposals, or theses):

1. **Activate the `thai-doc-studio` skill** (`skills/thai-doc-studio/SKILL.md`) before building or auditing.
2. **Fail-Closed Export Gate**: NEVER claim "พร้อมส่ง" (`READY`) until `python -m thaikit gate <file> --profile <profile>` (or `thaikit ship`) outputs `READY` (0 ERROR, 0 unwaived WARN, 100% coverage, G4 audited). Report `CONDITIONAL` or `NOT_READY` honestly with unchecked items.
3. **Token-Efficient v4 Workflow**: Prefer `thaikit gate --format compact --g4-sample smart` (or one-shot `thaikit ship <file> --profile <p> --g4-sample smart --format compact`) to save 60–75% tokens and render only high-risk pages for G4 visual audit.
4. **Thai Typography, Word `en-us` Wrap & Pure B&W Print**: Always set `w:cs`, `w:szCs`, `w:bCs`, `w:iCs`, `w:lang="th-TH"`. For B&W academic reports, run `thaikit fix --bw --thai-wrap --prevent-orphans` (or `thaikit ship --bw --thai-wrap`) and verify OOXML health via `thaikit xml-check`.
5. **Zero-Data-Loss Compaction, B&W Diagrams & SAD Logic**: Use `thaikit compact --sections "..." --two-up-images` to reduce page count without losing data, `thaikit diagram` for collision-free B&W Gane-Sarson DFD/Context/Org charts, and `--forbidden-terms` for `SAD-01..03` / `DUP-01..04` / `ACA-01..03` audits.
6. **Visual Audit Hygiene & Zero Fabrication**: Delegate G4 PNG inspection to a read-only subagent returning **text-only** findings. Never invent stats, citations, or handwritten signatures; mark missing facts with `[ต้องการข้อมูล: ...]`.
