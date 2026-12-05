# Thai Doc Studio v2 (`thai-doc-studio`)

ปลั๊กอิน Antigravity สำหรับสร้าง ตรวจคุณภาพ แก้ไขอัตโนมัติแบบปลอดภัย และออกใบรับรองก่อนส่งงานเอกสารภาษาไทย (`.docx` / `.pdf`) ใช้ได้กับทุกโปรเจกต์ ทั้งใบงาน, ใบงาน SAD, รายงานวิชาการ และวิทยานิพนธ์

## ความสามารถหลัก (v2.2)

- **อ่านข้อมูลครบ 100% ทุกแหล่ง (`ING-01..07`)**: อ่านย่อหน้า, ตารางซ้อน/เซลล์ผสาน, กล่องข้อความ, หัว-ท้ายกระดาษ, เชิงอรรถ, คอมเมนต์, tracked changes, ข้อความซ่อน และ metadata พร้อมตรวจ Coverage Invariants (`ING-04`)
- **ตัวจัดรูปเล่มอัตโนมัติ (`thaikit format`)**: จัดหน้ากระดาษ A4/ระยะขอบ, ฟอนต์ไทยทุกสคริปต์ (`ascii/hAnsi/cs/eastAsia`), สไตล์หัวข้อ, ตาราง `fixed` + `tblHeader` + `cantSplit` และเลขหน้าแบบรูปเล่มโดยไม่แตะเนื้อหา
- **ตัวรวมเล่ม (`thaikit merge`)**: รวมไฟล์ `.docx` หลายไฟล์ (หรือผ่าน `--manifest book.yaml`) พร้อม re-map รูปภาพ, Hyperlink, Numbering, Styles, Section แนวตั้ง/แนวนอน, สารบัญอัตโนมัติ (`--toc`/`--lot`/`--lof`) และเลขหน้าแยกส่วน (`ปก` → `ก ข ค` → `1 2 3`)
- **เรนเดอร์จริงก่อนส่ง (`G3`)**: ใช้ **Microsoft Word COM** บน Windows (หรือ **LibreOffice** บน Mac/Linux) + ตรวจผ่าน **PyMuPDF** เช็กฟอนต์จริง (`FNT-05`), ข้อความ/ตารางล้นขอบ (`TBL-05`), หน้าว่าง และ Round-trip ข้อความ DOCX↔PDF (`ING-06`)
- **โปรไฟล์แยกตามประเภทงาน + Profile Learner**: มีโปรไฟล์สำเร็จรูป `org-worksheet`, `sad-worksheet`, `report-th`, `thesis-th` และสกัดโปรไฟล์ใหม่จากไฟล์ตัวอย่างอาจารย์ได้ทันที
- **ตัวแก้อัตโนมัติแบบปลอดภัย (`fix.py`)**: `dry-run` เป็นค่าเริ่มต้น, แก้เฉพาะ allow-list (ห้ามแตะเนื้อหา/ตัวเลข/ข้อเท็จจริง), สำรองไฟล์ `.bak.docx` และรันเกตซ้ำอัตโนมัติ
- **ด่านตรวจก่อนส่งออก Fail-Closed (`G0–G5`)**: ออก **Export Certificate** แสดงสถานะ `READY` / `CONDITIONAL` / `NOT_READY` พร้อม Top-10 Triage

---

## วิธีติดตั้งสำหรับเพื่อน (ใช้เวลาไม่ถึง 1 นาที)

### วิธีที่ 1: ติดตั้งจากไฟล์ `.zip` (ง่ายที่สุด)

**บน Windows (PowerShell):**
1. แตกไฟล์ `thai-doc-studio-v2.1.0.zip`
2. เปิด PowerShell ในโฟลเดอร์ `thai-doc-studio` ที่แตกออกมา แล้วรัน:
   ```powershell
   powershell -ExecutionPolicy Bypass -File .\install.ps1
   ```
3. เปิด Antigravity ปลั๊กอิน **Thai Doc Studio v2** จะโหลดใช้งานให้อัตโนมัติทันที!

**บน macOS / Linux:**
1. แตกไฟล์ `thai-doc-studio-v2.1.0.zip`
2. เปิด Terminal ในโฟลเดอร์ `thai-doc-studio` แล้วรัน:
   ```bash
   chmod +x install.sh && ./install.sh
   ```

### วิธีที่ 2: ติดตั้งแบบ Manual (คัดลอกโฟลเดอร์เอง)
1. คัดลอกโฟลเดอร์ `thai-doc-studio` ไปวางไว้ที่:
   - Windows: `C:\Users\<ชื่อผู้ใช้>\.gemini\config\plugins\thai-doc-studio`
   - macOS / Linux: `~/.gemini/config/plugins/thai-doc-studio`
2. ติดตั้งแพ็กเกจ Python ที่จำเป็น:
   ```bash
   pip install -r requirements.txt
   ```

> **แนะนำเพิ่มเติม:** ติดตั้งฟอนต์ **TH Sarabun New** (ฟรีจาก SIPA/สำนักงานส่งเสริมอุตสาหกรรมซอฟต์แวร์ฯ) ลงในเครื่อง เพื่อให้การเรนเดอร์ PDF ผ่านด่านฟอนต์จริง `FNT-05` แบบ 100%

---

## ตัวอย่างคำสั่ง CLI (`thaikit`)

```powershell
$env:PYTHONPATH = "$env:USERPROFILE\.gemini\config\plugins\thai-doc-studio\skills\thai-doc-studio\scripts"
python -m thaikit doctor
python -m thaikit gate "path\to\doc.docx" --profile org-worksheet --png-dir preview
python -m thaikit fix "path\to\doc.docx" --profile org-worksheet            # dry-run
python -m thaikit fix "path\to\doc.docx" --profile org-worksheet --apply    # apply + backup + re-gate
python -m thaikit format "draft.docx" -o "formatted.docx" --profile report-th --page-numbers book --gate
python -m thaikit merge cover.docx ch1.docx ch2.docx -o "book.docx" --profile report-th --toc --format --gate
python -m thaikit profile "path\to\template.docx" -o custom-teacher.yaml
```
