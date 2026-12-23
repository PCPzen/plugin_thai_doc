# Thai Doc Studio v4.0 (`thai-doc-studio`)

ปลั๊กอิน Antigravity สำหรับสร้าง ตรวจคุณภาพ แก้ไขอัตโนมัติแบบปลอดภัย บีบเลย์เอาต์ลดหน้าแบบข้อมูลครบ 100% วาดแผนภาพ SAD ขาว-ดำมาตรฐานสากล และออกใบรับรองก่อนส่งงานเอกสารภาษาไทย (`.docx` / `.pdf`) ใช้ได้กับทุกโปรเจกต์ ทั้งใบงาน, ใบงาน SAD/SRR, รายงานวิชาการ และวิทยานิพนธ์

## ความสามารถหลัก (v4.0)

- **อ่านข้อมูลครบ 100% ทุกแหล่ง (`ING-01..07`) + OOXML Health Guard (`thaikit xml-check`)**: ตรวจโครงสร้าง ZIP/XML/Namespace ป้องกันไฟล์เสียจาก `ElementTree` (`ns0:`) อัตโนมัติหลังบันทึกทุกครั้ง
- **แก้ตัดคำไทยสำหรับ Word `en-us` (`--thai-wrap` / `PAR-13`) + ป้องกันหัวตารางค้างท้ายหน้า (`TBL-10` / `--prevent-orphans`)**: เว้นวรรคตามวลีธรรมชาติและผูกเลขข้อด้วย NBSP (`\u00A0`) ลดคำขาดกลางคำบน Word ที่ไม่มี Thai Proofing
- **บีบเลย์เอาต์เฉพาะส่วนแบบ 0% ข้อมูลหาย (`thaikit compact`)**: ลดจำนวนหน้าภาคผนวก/ใบงาน (`--sections "ภาคผนวก จ,ภาคผนวก ฉ" --two-up-images`) พร้อมพิสูจน์ Content Fingerprint ก่อน–หลัง (อักขระ ตาราง เซลล์ รูปภาพ ต้องตรงกัน 100%)
- **วาดแผนภาพ SAD ขาว-ดำในตัว (`thaikit diagram`)**: สร้าง Gane-Sarson DFD Level 1, Context Diagram (DFD Level 0), และ Org Chart จาก JSON พร้อม Auto XML Escape และ Collision Guard (`0` ข้อความทับเส้น)
- **ตรวจตรรกะ SAD & คำต้องห้ามข้ามเล่ม (`SAD-01..03`, `--forbidden-terms`)**: ตรวจภาษาคน vs ภาษาระบบใน In-Scope, โครงสร้าง A/B/C ของตาราง FR และสแกนคำเก่าที่ตัดออกจากเล่มแล้ว
- **ตัวจัดรูปเล่ม (`thaikit format`) / ตัวรวมเล่ม (`thaikit merge`) / หน้าคั่นภาคผนวก (`--appendix-dividers`) / One-Shot (`thaikit ship`)**: ขาว-ดำล้วน (`--bw`), อัปเดตสารบัญ TOC/LOT/LOF อัตโนมัติ, เรนเดอร์จริง Word COM/LibreOffice + Smart G4 Sampling + Fail-Closed Export Certificate (`G0–G5`)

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
