# Thai Doc Studio v2 — Mandatory Document Quality Rules

Whenever the user asks to create, edit, review, format, audit, or prepare any Thai `.docx` or `.pdf` document (worksheets, reports, SAD workbooks, proposals, or theses):

1. **Activate the `thai-doc-studio` skill** (`skills/thai-doc-studio/SKILL.md`) before building or auditing the document.
2. **Fail-Closed Export Gate**: NEVER tell the user a document is "พร้อมส่ง" (ready to submit) until `python -m thaikit gate <file> --profile <profile>` has been executed and its **Export Certificate** shows `READY` (zero `ERROR`, all `WARN` fixed or explicitly waived with reason, and `ING-04` coverage 100%). If render or visual inspection was skipped or used substitute fonts, report status honestly as `CONDITIONAL` or `NOT_READY` and list every unchecked item.
3. **Thai Typography Safety**:
   - Always set Thai complex-script properties (`w:cs`, `w:szCs`, `w:bCs`, `w:iCs`, `w:lang="th-TH"`).
   - For worksheets (`org-worksheet`, `sad-worksheet`), default to left alignment (`left`) instead of `thaiDistribute` to prevent stretched Thai characters on machines without `TH Sarabun New` installed.
4. **Safe Auto-Fix, Book Formatting & Merging Discipline**: Always run `thaikit fix` or `thaikit format` in `--dry-run` mode first before mutating files, never touch user prose/facts/numbers silently, use `thaikit merge` (never naive copy-paste) when combining multiple `.docx` files so images/hyperlinks/numbering/sections stay intact, and always re-run the full `gate` afterward.
5. **Visual Audit Context Hygiene**: When inspecting rendered PNG pages (Gate `G4`), delegate visual inspection to a read-only subagent that returns **text-only** page findings so multi-page screenshots do not bloat the main conversation context.
6. **Zero Fabrication**: Never invent statistics, references, citations, DOIs, or group member names. Mark missing facts with visible `[ต้องการข้อมูล: ...]` placeholders (caught automatically by Gate `G1`).
