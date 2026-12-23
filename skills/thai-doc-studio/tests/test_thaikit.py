"""Mutation, Property & Integration Test Suite for Thai Doc Studio v2.1 (`python -m unittest`)."""
from __future__ import annotations

import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

SCRIPTS_DIR = Path(__file__).resolve().parents[1] / "scripts"
sys.path.insert(0, str(SCRIPTS_DIR))

from thaikit.fix import run_safe_fix  # noqa: E402
from thaikit.format_book import format_book_docx  # noqa: E402
from thaikit.gate import Waiver, run_gate  # noqa: E402
from thaikit.ingest import ingest_docx  # noqa: E402
from thaikit.merge import MergeItem, merge_docx_files  # noqa: E402
from thaikit.normalize import detect_thai_defects, normalize_thai  # noqa: E402
from thaikit.profiles import learn_profile_from_docx, load_profile  # noqa: E402
from thaikit.rules.registry import generate_rules_catalog_md, run_all_xml_rules  # noqa: E402


def _make_clean_worksheet(path: Path) -> Path:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = int(21.0 * 360000)
    sec.page_height = int(29.7 * 360000)
    sec.top_margin = int(2.54 * 360000)
    sec.bottom_margin = int(2.54 * 360000)
    sec.left_margin = int(2.54 * 360000)
    sec.right_margin = int(2.54 * 360000)

    # Set clean docDefaults
    styles_el = doc.styles.element
    dd = styles_el.find(qn("w:docDefaults"))
    if dd is None:
        dd = OxmlElement("w:docDefaults")
        styles_el.insert(0, dd)
    rdef = dd.find(qn("w:rPrDefault"))
    if rdef is None:
        rdef = OxmlElement("w:rPrDefault")
        dd.append(rdef)
    old_rpr = rdef.find(qn("w:rPr"))
    if old_rpr is not None:
        rdef.remove(old_rpr)
    rdef.append(
        parse_xml(
            f'<w:rPr {nsdecls("w")}>'
            '<w:rFonts w:ascii="TH Sarabun New" w:hAnsi="TH Sarabun New" w:cs="TH Sarabun New" w:eastAsia="TH Sarabun New"/>'
            '<w:sz w:val="32"/><w:szCs w:val="32"/><w:color w:val="000000"/><w:lang w:val="th-TH" w:bidi="th-TH"/>'
            "</w:rPr>"
        )
    )

    # Add page number field in header
    hp = sec.header.paragraphs[0]
    fld = parse_xml(f'<w:fldSimple {nsdecls("w")} w:instr="PAGE"/>')
    hp._p.append(fld)

    # Heading with keepNext
    h = doc.add_heading("ใบงานทดสอบมาตรฐาน", level=2)
    h._p.get_or_add_pPr().append(OxmlElement("w:keepNext"))
    for r in h.runs:
        rpr = r._r.get_or_add_rPr()
        rpr.append(parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="TH Sarabun New" w:hAnsi="TH Sarabun New" w:cs="TH Sarabun New"/>'))
        rpr.append(parse_xml(f'<w:sz {nsdecls("w")} w:val="36"/>'))
        rpr.append(parse_xml(f'<w:szCs {nsdecls("w")} w:val="36"/>'))
        rpr.append(OxmlElement("w:b"))
        rpr.append(OxmlElement("w:bCs"))
        rpr.append(parse_xml(f'<w:color {nsdecls("w")} w:val="000000"/>'))

    p = doc.add_paragraph("เอกสารตัวอย่างสำหรับทดสอบระบบตรวจคุณภาพภาษาไทยอย่างครบถ้วนและถูกต้อง")
    p._p.get_or_add_pPr().append(parse_xml(f'<w:jc {nsdecls("w")} w:val="left"/>'))

    # Clean fixed-layout data table with tblHeader, cantSplit, valid numeric total
    tbl = doc.add_table(rows=4, cols=2)
    tblPr = tbl._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="9000" w:type="dxa"/>'))
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    for gc in tbl._tbl.tblGrid.findall(qn("w:gridCol")):
        gc.set(qn("w:w"), "4500")
    data = [["รายการ", "จำนวน"], ["รายการที่ 1", "100"], ["รายการที่ 2", "150"], ["รวม", "250"]]
    for ri, row in enumerate(tbl.rows):
        trPr = row._tr.get_or_add_trPr()
        trPr.append(OxmlElement("w:cantSplit"))
        if ri == 0:
            trPr.append(OxmlElement("w:tblHeader"))
        for ci, val in enumerate(data[ri]):
            row.cells[ci].paragraphs[0].text = val

    doc.core_properties.author = "กลุ่มทดสอบ"
    doc.core_properties.last_modified_by = "กลุ่มทดสอบ"
    doc.save(str(path))
    return path


class TestThaiKitV2(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.prof = load_profile("org-worksheet")

    def tearDown(self):
        self.tmp.cleanup()

    def test_clean_document_passes_xml_rules_zero_error_warn(self):
        fp = _make_clean_worksheet(self.root / "clean.docx")
        model = ingest_docx(fp)
        self.assertTrue(model.coverage.is_complete, f"Coverage mismatch: {model.coverage.mismatches()}")
        findings = run_all_xml_rules(model, self.prof)
        errs_warns = [f for f in findings if f.severity in {"ERROR", "WARN"}]
        self.assertEqual(errs_warns, [], f"Unexpected findings on clean doc: {errs_warns}")

    def test_coverage_invariants_merged_and_nested_tables_no_id_bug(self):
        """Property test: merged cells + nested table must scan 100% of XML <w:tc> nodes without skipping."""
        fp = _make_clean_worksheet(self.root / "nested.docx")
        doc = Document(str(fp))
        tbl = doc.add_table(rows=3, cols=3)
        # Merge cells horizontally & vertically
        tbl.cell(0, 0).merge(tbl.cell(0, 1))
        tbl.cell(1, 2).merge(tbl.cell(2, 2))
        tbl.cell(0, 0).text = "หัวผสาน"
        tbl.cell(1, 0).text = "คำลับในเซลล์ปกติ"
        # Nested table inside cell(2, 0)
        nested = tbl.cell(2, 0).add_table(rows=2, cols=2)
        nested.cell(0, 0).text = "NESTED_SENTINEL_1"
        nested.cell(1, 1).text = "NESTED_SENTINEL_2"
        doc.save(str(fp))

        model = ingest_docx(fp)
        self.assertTrue(model.coverage.is_complete, model.coverage.mismatches())
        all_txt = "\n".join(p.text for p in model.all_paragraphs())
        self.assertIn("NESTED_SENTINEL_1", all_txt)
        self.assertIn("NESTED_SENTINEL_2", all_txt)
        self.assertIn("คำลับในเซลล์ปกติ", all_txt)

    def test_mutation_fnt03_missing_bcs_and_safe_fix(self):
        fp = _make_clean_worksheet(self.root / "mut_bcs.docx")
        doc = Document(str(fp))
        p = doc.add_paragraph()
        r = p.add_run("ข้อความตัวหนาที่ขาดแท็กไทย")
        r._r.get_or_add_rPr().append(OxmlElement("w:b"))  # intentionally omit w:bCs
        doc.save(str(fp))

        model = ingest_docx(fp)
        rids = {f.rule_id for f in run_all_xml_rules(model, self.prof)}
        self.assertIn("FNT-03", rids)

        # Dry-run must NOT mutate file
        dry = run_safe_fix(fp, self.prof, apply=False, only_rules={"FNT-03"})
        self.assertTrue(any(a.rule_id == "FNT-03" for a in dry.actions))
        self.assertIsNone(dry.backup_path)
        self.assertIn("FNT-03", {f.rule_id for f in run_all_xml_rules(ingest_docx(fp), self.prof)})

        # Apply must create backup + resolve FNT-03
        applied = run_safe_fix(fp, self.prof, apply=True, only_rules={"FNT-03"})
        self.assertIsNotNone(applied.backup_path)
        self.assertTrue(Path(applied.backup_path).exists())
        self.assertNotIn("FNT-03", {f.rule_id for f in run_all_xml_rules(ingest_docx(fp), self.prof)})

    def test_mutation_thai_defects_and_normalization(self):
        bad = "ค\u0e4d\u0e32ทดสอบ  ซ้อน ต่าง ๆ และ\u200bซ่อน"
        defects = dict(detect_thai_defects(bad))
        self.assertIn("decomposed_sara_am", defects)
        self.assertIn("double_space", defects)
        self.assertIn("space_before_maiyamok", defects)
        self.assertIn("zero_width_or_bom", defects)

        norm = normalize_thai(bad)
        self.assertEqual(norm.normalized, "คำทดสอบ ซ้อน ต่างๆ และซ่อน")
        self.assertEqual(detect_thai_defects(norm.normalized), [])

    def test_mutation_tbl07_numeric_sum_mismatch_is_error(self):
        fp = _make_clean_worksheet(self.root / "mut_sum.docx")
        doc = Document(str(fp))
        # Corrupt total cell from 250 -> 999
        doc.tables[0].rows[3].cells[1].paragraphs[0].text = "999"
        doc.save(str(fp))

        findings = run_all_xml_rules(ingest_docx(fp), self.prof)
        sum_errs = [f for f in findings if f.rule_id == "TBL-07" and f.severity == "ERROR"]
        self.assertEqual(len(sum_errs), 1)
        self.assertEqual(sum_errs[0].details["calculated"], 250.0)

    def test_mutation_pkg_placeholder_and_hidden_text_block_gate(self):
        fp = _make_clean_worksheet(self.root / "mut_pkg.docx")
        doc = Document(str(fp))
        doc.add_paragraph("ข้อมูลที่ยังขาด [ต้องการข้อมูล: ยอดขายปี 2569]")
        p2 = doc.add_paragraph()
        r = p2.add_run("ข้อความลับที่ซ่อนไว้")
        r._r.get_or_add_rPr().append(OxmlElement("w:vanish"))
        doc.save(str(fp))

        cert = run_gate(fp, profile_name="org-worksheet", no_render=True)
        self.assertEqual(cert.final_status, "NOT_READY")
        rids = {f.rule_id for f in cert.all_findings}
        self.assertIn("PKG-05", rids)
        self.assertIn("PKG-04", rids)

    def test_fail_closed_cannot_waive_error_and_partial_is_conditional(self):
        fp = _make_clean_worksheet(self.root / "clean_gate.docx")
        # Even clean XML with --no-render must be CONDITIONAL (not READY!)
        cert = run_gate(fp, profile_name="org-worksheet", no_render=True)
        self.assertEqual(cert.final_status, "CONDITIONAL")
        self.assertTrue(len(cert.unchecked_items) >= 2)

        # Inject ERROR (thaiDistribute in org-worksheet) and try waiving it -> MUST STAY NOT_READY
        doc = Document(str(fp))
        p = doc.add_paragraph("ทดสอบจัดกระจายไทย")
        p._p.get_or_add_pPr().append(parse_xml(f'<w:jc {nsdecls("w")} w:val="thaiDistribute"/>'))
        doc.save(str(fp))
        cert2 = run_gate(
            fp,
            profile_name="org-worksheet",
            no_render=True,
            waivers=[Waiver("FNT-11", "attempted illegal error waiver")],
        )
        self.assertEqual(cert2.final_status, "NOT_READY")

    def test_profile_learner_and_catalog_generation(self):
        fp = _make_clean_worksheet(self.root / "tpl.docx")
        learned = learn_profile_from_docx(fp, "learned-test")
        self.assertEqual(learned["typography"]["font_name"], "TH Sarabun New")
        self.assertTrue(learned["typography"]["monochrome_only"])
        md = generate_rules_catalog_md()
        self.assertIn("`FNT-01`", md)
        self.assertIn("`TBL-07`", md)
        self.assertIn("`PKG-05`", md)

    def test_metadata_last_modified_by_detected_by_pkg01(self):
        fp = _make_clean_worksheet(self.root / "meta_lmb.docx")
        doc = Document(str(fp))
        doc.core_properties.author = "ทีมวิจัย"
        doc.core_properties.last_modified_by = "WINDOWS 11"
        doc.save(str(fp))

        model = ingest_docx(fp)
        self.assertEqual(model.metadata.get("lastModifiedBy"), "WINDOWS 11")
        findings = run_all_xml_rules(model, self.prof)
        self.assertTrue(any(f.rule_id == "PKG-01" and "lastModifiedBy" in f.message for f in findings))

    def test_par01_preserves_sectpr_and_math_paragraphs(self):
        fp = _make_clean_worksheet(self.root / "special_empty.docx")
        doc = Document(str(fp))
        # Add a second section (creates an empty paragraph holding <w:sectPr>)
        doc.add_section()
        doc.add_paragraph("ข้อความในส่วนที่สอง")
        # Add an equation-only paragraph (<m:oMathPara>)
        eq_p = doc.add_paragraph()
        eq_p._p.append(
            parse_xml(
                '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">'
                "<m:oMath><m:r><m:t>E=mc^2</m:t></m:r></m:oMath></m:oMathPara>"
            )
        )
        # Add one genuinely empty spacer paragraph
        doc.add_paragraph("")
        doc.save(str(fp))

        run_safe_fix(fp, self.prof, apply=True, only_rules={"PAR-01"})
        doc_after = Document(str(fp))
        self.assertEqual(len(doc_after.sections), 2, "Section break must not be deleted by PAR-01!")
        self.assertIn("oMathPara", doc_after.element.xml, "Equation paragraph must not be deleted by PAR-01!")

    def test_fnt03_fixes_inherited_style_bold_without_bcs(self):
        fp = _make_clean_worksheet(self.root / "style_bcs.docx")
        doc = Document(str(fp))
        # Ensure Heading 1 style has <w:b/> without <w:bCs/>
        h1_style = doc.styles["Heading 1"].element
        rpr = h1_style.find(qn("w:rPr"))
        if rpr is None:
            rpr = OxmlElement("w:rPr")
            h1_style.append(rpr)
        for old in list(rpr.findall(qn("w:bCs"))):
            rpr.remove(old)
        if rpr.find(qn("w:b")) is None:
            rpr.append(OxmlElement("w:b"))
        p = doc.add_paragraph("หัวข้อที่สืบทอดตัวหนาจากสไตล์", style="Heading 1")
        p._p.get_or_add_pPr().append(OxmlElement("w:keepNext"))
        doc.save(str(fp))

        rids_before = {f.rule_id for f in run_all_xml_rules(ingest_docx(fp), self.prof)}
        self.assertIn("FNT-03", rids_before)

        run_safe_fix(fp, self.prof, apply=True, only_rules={"FNT-03"})
        rids_after = {f.rule_id for f in run_all_xml_rules(ingest_docx(fp), self.prof)}
        self.assertNotIn("FNT-03", rids_after)

    def test_tbl07_gridspan_total_row_and_landscape_section(self):
        fp = _make_clean_worksheet(self.root / "gridspan_land.docx")
        doc = Document(str(fp))
        # Add landscape section 2 with a wide table whose total row merges cols 0+1
        from docx.enum.section import WD_ORIENT
        from docx.shared import Cm

        sec2 = doc.add_section()
        sec2.orientation = WD_ORIENT.LANDSCAPE
        sec2.page_width = Cm(29.7)
        sec2.page_height = Cm(21.0)
        sec2.left_margin = Cm(2.54)
        sec2.right_margin = Cm(2.54)

        tbl = doc.add_table(rows=4, cols=3)
        tblPr = tbl._tbl.tblPr
        tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="13000" w:type="dxa"/>'))
        tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
        for gc in tbl._tbl.tblGrid.findall(qn("w:gridCol")):
            gc.set(qn("w:w"), "4333")
        rows_data = [
            ["รหัส", "รายการ", "ยอดเงิน"],
            ["01", "ค่าวัสดุ", "120"],
            ["02", "ค่าอุปกรณ์", "180"],
            ["รวมทั้งสิ้น", "", "300"],
        ]
        for ri, row in enumerate(tbl.rows):
            trPr = row._tr.get_or_add_trPr()
            trPr.append(OxmlElement("w:cantSplit"))
            if ri == 0:
                trPr.append(OxmlElement("w:tblHeader"))
            for ci, val in enumerate(rows_data[ri]):
                row.cells[ci].paragraphs[0].text = val
        # Merge cols 0 and 1 on total row
        tbl.cell(3, 0).merge(tbl.cell(3, 1))
        tbl.cell(3, 0).paragraphs[0].text = "รวมทั้งสิ้น"
        doc.save(str(fp))

        findings = run_all_xml_rules(ingest_docx(fp), self.prof)
        tbl07 = [f for f in findings if f.rule_id == "TBL-07"]
        tbl02_overflow = [f for f in findings if f.rule_id == "TBL-02" and "overflow" in f.root_cause_key]
        self.assertEqual(tbl07, [], f"False TBL-07 on gridSpan total row: {tbl07}")
        self.assertEqual(tbl02_overflow, [], f"False TBL-02 width overflow in landscape section: {tbl02_overflow}")

    def test_format_book_turns_messy_docx_into_clean_doc(self):
        messy = self.root / "messy.docx"
        doc = Document()
        doc.core_properties.author = "User"
        p1 = doc.add_heading("หัวข้อทดสอบจัดรูปเล่ม", level=2)
        p2 = doc.add_paragraph()
        p2._p.get_or_add_pPr().append(parse_xml(f'<w:jc {nsdecls("w")} w:val="thaiDistribute"/>'))
        r = p2.add_run("  ข้อความที่มี  ช่องว่างซ้อน ต่าง ๆ และสระอ\u0e4d\u0e32")
        r._r.get_or_add_rPr().append(parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Tahoma"/>'))
        r._r.get_or_add_rPr().append(OxmlElement("w:b"))
        doc.add_paragraph("")
        tbl = doc.add_table(rows=2, cols=2)
        tbl.cell(0, 0).text = "หัวข้อ"
        tbl.cell(0, 1).text = "ค่า"
        tbl.cell(1, 0).text = "ก"
        tbl.cell(1, 1).text = "100"
        doc.save(str(messy))

        out = self.root / "formatted.docx"
        rep = format_book_docx(messy, self.prof, output_path=out, apply=True)
        self.assertTrue(out.exists())
        self.assertGreater(len(rep.actions), 0)

        model = ingest_docx(out)
        self.assertTrue(model.coverage.is_complete, model.coverage.mismatches())
        findings = run_all_xml_rules(model, self.prof)
        errs_warns = [f for f in findings if f.severity in {"ERROR", "WARN"}]
        self.assertEqual(errs_warns, [], f"Formatted doc should have 0 ERROR/WARN, got: {errs_warns}")

    def test_merge_docx_files_with_images_hyperlinks_and_toc(self):
        from docx.opc.constants import RELATIONSHIP_TYPE as RT
        from PIL import Image

        img_path = self.root / "sample.png"
        Image.new("RGB", (60, 40), (30, 120, 200)).save(img_path)

        f_cover = self.root / "01_cover.docx"
        d1 = Document()
        d1.add_paragraph("หน้าปกรายงานทดสอบระบบรวมเล่ม")
        d1.save(str(f_cover))

        f_ch1 = self.root / "02_ch1.docx"
        d2 = Document()
        d2.add_heading("บทที่ 1 บทนำ", level=1)
        p = d2.add_paragraph("เนื้อหาบทที่หนึ่งพร้อมรูปภาพและลิงก์อ้างอิง")
        # Add external hyperlink
        rid = p.part.relate_to("https://example.org", RT.HYPERLINK, is_external=True)
        h = OxmlElement("w:hyperlink")
        h.set(qn("r:id"), rid)
        hr = OxmlElement("w:r")
        ht = OxmlElement("w:t")
        ht.text = "Example"
        hr.append(ht)
        h.append(hr)
        p._p.append(h)
        # Add image
        d2.add_picture(str(img_path))
        d2.save(str(f_ch1))

        f_appx = self.root / "03_appendix.docx"
        d3 = Document()
        d3.add_heading("ภาคผนวก ก ตารางแนวนอน", level=1)
        d3.add_paragraph("ข้อมูลภาคผนวก")
        d3.save(str(f_appx))

        merged_out = self.root / "book_merged.docx"
        rep = merge_docx_files(
            [
                MergeItem(str(f_cover), role="cover"),
                MergeItem(str(f_ch1), role="body"),
                MergeItem(str(f_appx), role="appendix", orientation="landscape"),
            ],
            merged_out,
            self.prof,
            insert_toc=True,
            format_after_merge=True,
        )
        self.assertTrue(merged_out.exists())
        self.assertEqual(rep.items_merged, 3)
        self.assertEqual(rep.images_copied, 1)
        self.assertEqual(rep.hyperlinks_copied, 1)
        self.assertTrue(rep.toc_inserted)
        self.assertTrue(rep.formatted)

        model = ingest_docx(merged_out)
        self.assertTrue(model.coverage.is_complete, model.coverage.mismatches())
        self.assertGreaterEqual(model.coverage.images_count, 1)
        all_txt = "\n".join(p.text for p in model.all_paragraphs())
        self.assertIn("หน้าปกรายงานทดสอบระบบรวมเล่ม", all_txt)
        self.assertIn("บทที่ 1 บทนำ", all_txt)
        self.assertIn("ภาคผนวก ก ตารางแนวนอน", all_txt)
        self.assertEqual(model.sections[-1].orientation, "landscape")

    # --- v3.0 Regression & Feature Tests ---

    def test_v3_duplicate_detection_and_merge_split_tables(self):
        p = self.root / "dup_test.docx"
        doc = Document()
        doc.add_paragraph("ขั้นที่ 2 : ระบุหน่วยงานและบุคลากรที่เกี่ยวข้องกับระบบ")
        t1 = doc.add_table(rows=2, cols=2)
        t1.cell(0, 0).text = "ลำดับ"
        t1.cell(0, 1).text = "หน่วยงาน"
        t1.cell(1, 0).text = "1"
        t1.cell(1, 1).text = "เกษตรกรสมาชิก"
        doc.add_paragraph("ขั้นที่ 2 : ระบุหน่วยงานและบุคลากรที่เกี่ยวข้องกับระบบ")
        t2 = doc.add_table(rows=1, cols=2)
        t2.cell(0, 0).text = "2"
        t2.cell(0, 1).text = "ฝ่ายบัญชีกลุ่ม"
        doc.add_paragraph("ภาพที่ 2.1 แผนผังโครงสร้างองค์กร")
        doc.add_paragraph("ภาพที่ 2.1 แผนผังโครงสร้างองค์กรซ้ำ")
        doc.save(str(p))

        model = ingest_docx(p)
        rids = {f.rule_id for f in run_all_xml_rules(model, self.prof)}
        self.assertIn("DUP-01", rids)
        self.assertIn("DUP-02", rids)

        rep = run_safe_fix(p, self.prof, apply=True, merge_split_tables=True)
        self.assertTrue(any(a.rule_id == "DUP-01" for a in rep.actions))
        model2 = ingest_docx(p)
        self.assertEqual(len(model2.tables), 1)
        self.assertEqual(len(model2.tables[0].rows), 3)

    def test_v3_bw_detection_and_auto_fix(self):
        p = self.root / "color_test.docx"
        doc = Document()
        para = doc.add_paragraph()
        r = para.add_run("หัวข้อสีน้ำเงินทดสอบ")
        r._r.get_or_add_rPr().append(parse_xml(f'<w:color {nsdecls("w")} w:val="1B5E20"/>'))
        tbl = doc.add_table(rows=1, cols=1)
        tbl.cell(0, 0).text = "หัวตารางสีเขียว"
        tbl.cell(0, 0)._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:fill="E8F5EC"/>'))
        doc.save(str(p))

        prof_bw = dict(self.prof)
        prof_bw["typography"] = dict(self.prof.get("typography", {}), require_bw=True)
        f1 = [f for f in run_all_xml_rules(ingest_docx(p), prof_bw) if f.rule_id == "CLR-01"]
        self.assertTrue(f1 and f1[0].severity == "WARN")

        run_safe_fix(p, prof_bw, apply=True, bw=True)
        f2 = [f for f in run_all_xml_rules(ingest_docx(p), prof_bw) if f.rule_id == "CLR-01"]
        self.assertEqual(f2, [])

    def test_v3_academic_rules_aca01_aca02_aca03(self):
        p = self.root / "aca_test.docx"
        doc = Document()
        doc.add_paragraph("1.3.1 ขอบเขตการทำงานของระบบ (In-Scope)")
        doc.add_paragraph("1. เกษตรกรสมาชิก: บันทึกข้อมูลแปลงเพาะปลูก")
        doc.add_paragraph("1.3.2 ขอบเขตนอกเหนือระบบ (Out of Scope)")
        doc.add_paragraph("เก็บข้อมูลจากกลุ่มตัวอย่างรวม 31 ราย แบ่งเป็น เกษตรกร 10 ราย เจ้าหน้าที่ 5 ราย ผู้ซื้อ 10 ราย")
        tbl = doc.add_table(rows=2, cols=3)
        tbl.cell(0, 0).text = "รหัส"
        tbl.cell(0, 1).text = "ความต้องการเชิงหน้าที่ (Functional Requirements)"
        tbl.cell(0, 2).text = "ระยะพัฒนา"
        tbl.cell(1, 0).text = "FR-009"
        tbl.cell(1, 1).text = "เชื่อมเครื่องชั่งดิจิทัล (Won't นอกขอบเขต)"
        tbl.cell(1, 2).text = "Won't"
        doc.save(str(p))

        rids = {f.rule_id for f in run_all_xml_rules(ingest_docx(p), self.prof)}
        self.assertIn("ACA-01", rids)
        self.assertIn("ACA-02", rids)
        self.assertIn("ACA-03", rids)

    def test_v3_compact_certificate_and_page_spec(self):
        from thaikit.gate import format_certificate, format_certificate_compact
        from thaikit.render import parse_page_spec

        self.assertEqual(parse_page_spec("1-3,7,10-11", 12), [1, 2, 3, 7, 10, 11])
        p = _make_clean_worksheet(self.root / "compact_ok.docx")
        cert = run_gate(p, profile_name="org-worksheet", no_render=True)
        full_txt = format_certificate(cert)
        comp_txt = format_certificate_compact(cert)
        self.assertIn("THAIKIT v4.0.1", comp_txt)
        self.assertLess(len(comp_txt), len(full_txt))

    # --- v3.1 Regression & Feature Tests ---

    def test_v31_xref_consistency_rules(self):
        p = self.root / "xref_test.docx"
        doc = Document()
        doc.add_paragraph("ขั้นตอนการทำงานเดิม ดังแสดงในภาพที่ 2.1")
        doc.add_paragraph("ภาพที่ 2.2 แผนภาพกระบวนการทำงานเดิม")
        doc.add_paragraph("บทที่ 3 ศึกษาเอกสารอ้างอิงจริง 2 รายการ")
        doc.add_paragraph("บทที่ 6 สรุปผลการศึกษาเอกสารเดิม 5 ฉบับ และอ้างอิง FR-009")
        tbl = doc.add_table(rows=2, cols=3)
        tbl.cell(0, 0).text = "รหัส"
        tbl.cell(0, 1).text = "ความต้องการเชิงหน้าที่ (Functional Requirements)"
        tbl.cell(0, 2).text = "ระยะพัฒนา"
        tbl.cell(1, 0).text = "FR-001"
        tbl.cell(1, 1).text = "A. บันทึกต้นทุน B. AC: 30s C. ตรวจยอด"
        tbl.cell(1, 2).text = "Must"
        doc.save(str(p))

        rids = {f.rule_id for f in run_all_xml_rules(ingest_docx(p), self.prof)}
        self.assertIn("XREF-01", rids)
        self.assertIn("XREF-02", rids)
        self.assertIn("XREF-03", rids)

    def test_v31_prevent_orphans_wire_lot_lof_and_unify_table(self):
        p = self.root / "v31_fix.docx"
        doc = Document()
        doc.add_paragraph("บทที่ 1 บทนำ")
        doc.add_paragraph("ตารางที่ 1.1 ข้อมูลทดสอบ")
        t = doc.add_table(rows=2, cols=2)
        t.cell(0, 0).text = "รหัส"
        t.cell(0, 1).text = "ชื่อ"
        t.cell(1, 0).text = "1"
        t.cell(1, 1).text = "ข้าวหอมมะลิ"
        doc.add_paragraph("ภาพที่ 1.1 แผนภาพทดสอบ")
        doc.add_paragraph("ขั้นที่ 1 : ศึกษาข้อมูลทั่วไป")
        doc.save(str(p))

        rep = run_safe_fix(
            p,
            self.prof,
            apply=True,
            prevent_orphans=True,
            wire_lot_lof=True,
            unify_table_style=True,
        )
        rids = {a.rule_id for a in rep.actions}
        self.assertIn("LAY-01", rids)
        self.assertIn("TOC-01", rids)
        self.assertIn("TBL-09", rids)

        d2 = Document(str(p))
        # Row 0 header paragraph must now have keepNext
        row0_p = d2.tables[0].rows[0].cells[0].paragraphs[0]._p
        self.assertIsNotNone(row0_p.find(qn("w:pPr")).find(qn("w:keepNext")))
        # TableCaption style must be applied to ตารางที่ 1.1
        self.assertEqual(d2.paragraphs[1].style.name, "TableCaption")

    def test_v31_svg_diagram_overlap_checker(self):
        from thaikit.diagram import check_svg_overlaps

        bad_svg = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 600 400">'
            '<path d="M300 50 L300 350" stroke="#000"/>'
            '<text x="200" y="200" font-size="16">ข้อความยาวพาดผ่านเส้นแนวตั้งเต็มๆ</text>'
            "</svg>"
        )
        good_svg = (
            '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 600 400">'
            '<path d="M300 50 L300 350" stroke="#000"/>'
            '<text x="320" y="200" font-size="16">ข้อความอยู่ด้านขวาไม่ทับเส้น</text>'
            "</svg>"
        )
        self.assertGreaterEqual(len(check_svg_overlaps(bad_svg)), 1)
        self.assertEqual(len(check_svg_overlaps(good_svg)), 0)

    def test_v40_xml_guard_valid_and_corrupted(self):
        from thaikit.xml_guard import validate_docx_xml

        p = _make_clean_worksheet(self.root / "xml_ok.docx")
        rep = validate_docx_xml(p)
        self.assertTrue(rep.is_valid, rep.errors)
        self.assertGreaterEqual(rep.parts_checked, 4)

        # Simulate stdlib ElementTree ns0: corruption inside word/document.xml
        bad = self.root / "xml_corrupt.docx"
        with zipfile.ZipFile(p, "r") as zin, zipfile.ZipFile(bad, "w") as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename == "word/document.xml":
                    data = data.replace(b"<w:document", b"<ns0:document").replace(b"</w:document>", b"</ns0:document>")
                zout.writestr(item, data)
        rep_bad = validate_docx_xml(bad)
        self.assertFalse(rep_bad.is_valid)
        self.assertTrue(any("ns0:" in e for e in rep_bad.errors))

    def test_v40_thai_wrap_par13_and_appendix_dividers(self):
        p = self.root / "wrap_div.docx"
        doc = Document()
        doc.add_paragraph("1. ระบบสามารถบันทึกต้นทุนการผลิตและคำนวณกำไรสุทธิรวมถึงจุดคุ้มทุนเพื่อช่วยเกษตรกรตัดสินใจขายผลผลิตได้อย่างแม่นยำ")
        doc.add_paragraph("ภาคผนวก ก")
        doc.save(str(p))

        rids = {f.rule_id for f in run_all_xml_rules(ingest_docx(p), self.prof)}
        self.assertIn("PAR-13", rids)

        rep = run_safe_fix(p, self.prof, apply=True, thai_wrap=True, appendix_dividers=True)
        fixed_rids = {a.rule_id for a in rep.actions}
        self.assertIn("PAR-13", fixed_rids)
        self.assertIn("LAY-02", fixed_rids)

        d2 = Document(str(p))
        self.assertIn("\u00A0", d2.paragraphs[0].text)
        self.assertIn(" ", d2.paragraphs[0].text)
        # Appendix divider must be centered 20pt (sz=40) bold black
        div_p = d2.paragraphs[1]._p
        self.assertEqual(div_p.find(qn("w:pPr")).find(qn("w:jc")).get(qn("w:val")), "center")

    def test_v40_sad_logic_and_forbidden_terms(self):
        p = self.root / "sad_logic.docx"
        doc = Document()
        doc.add_paragraph("1.3.1 ขอบเขตของระบบ (In-Scope)")
        doc.add_paragraph("1. เกษตรกรสามารถบันทึกต้นทุนและดูผลกำไรได้เอง")
        doc.add_paragraph("1.3.2 ขอบเขตนอกเหนือระบบ (Out of Scope)")
        doc.add_paragraph("บทที่ 3 เก็บแบบสอบถาม 31 ชุดจากกลุ่มเป้าหมาย")
        tbl = doc.add_table(rows=3, cols=2)
        tbl.cell(0, 0).text = "รหัส"
        tbl.cell(0, 1).text = "ความต้องการเชิงหน้าที่ (Functional Requirements)"
        tbl.cell(1, 0).text = "FR-001"
        tbl.cell(1, 1).text = "A. บันทึกแปลงเพาะปลูก B. กรอกข้อมูลได้"
        tbl.cell(2, 0).text = "FR-002"
        tbl.cell(2, 1).text = "A. บันทึกต้นทุน B. แยกหมวดได้"
        doc.save(str(p))

        prof = dict(self.prof)
        prof["forbidden_terms"] = ["31 ชุด", "แบบสอบถาม"]
        findings = run_all_xml_rules(ingest_docx(p), prof)
        rids = {f.rule_id for f in findings}
        self.assertIn("SAD-01", rids)
        self.assertIn("SAD-02", rids)
        self.assertIn("SAD-03", rids)
        self.assertIn("TBL-10", rids)

    def test_v40_compact_sections_zero_data_loss(self):
        from thaikit.compact import compact_docx_sections

        p = self.root / "compact_src.docx"
        out = self.root / "compact_out.docx"
        doc = Document()
        doc.add_paragraph("บทที่ 1 บทนำ")
        doc.add_paragraph("เนื้อหาบทที่หนึ่งต้องไม่ถูกแตะต้อง")
        doc.add_paragraph("ภาคผนวก จ ใบงานที่ 1–11")
        doc.add_paragraph("รายละเอียดใบงานที่ 1 ต้องอยู่ครบทุกตัวอักษร")
        t = doc.add_table(rows=2, cols=2)
        t.cell(0, 0).text = "หัวข้อ"
        t.cell(0, 1).text = "รายละเอียด"
        t.cell(1, 0).text = "1"
        t.cell(1, 1).text = "ข้อมูลใบงานครบ 100%"
        doc.save(str(p))

        rep = compact_docx_sections(p, output_path=out, sections=["ภาคผนวก จ"], table_font_pt=12.5, prose_font_pt=14.0)
        self.assertTrue(rep.integrity_passed)
        self.assertTrue(rep.xml_valid)
        self.assertEqual(rep.tables_compacted, 1)
        self.assertEqual(rep.before.non_ws_chars, rep.after.non_ws_chars)
        self.assertEqual(rep.before.table_cells, rep.after.table_cells)

    def test_v40_diagram_studio_bw_zero_collisions(self):
        from thaikit.diagram import generate_diagram_svg

        dfd_spec = {
            "type": "dfd-l1",
            "title": "DFD Level 1 — กระบวนการ 1.0 สมัครสมาชิก & ยืนยันสิทธิ์",
            "subtitle": "มาตรฐาน Gane-Sarson ขาว-ดำ",
            "rows": [
                {
                    "entity": "เกษตรกรสมาชิก",
                    "flow_in": "ข้อมูลสมัคร/PIN",
                    "rev_in": "สิทธิ์เข้าใช้งาน",
                    "proc_id": "1.1",
                    "proc_name": "ลงทะเบียนสมาชิกใหม่",
                    "flow_out": "บันทึกบัญชี (pending)",
                    "store_id": "D1",
                    "store_name": "users",
                }
            ],
        }
        svg1, cols1 = generate_diagram_svg(dfd_spec)
        self.assertIn("&amp;", svg1)
        self.assertEqual(cols1, [])

        ctx_spec = {
            "type": "context",
            "title": "Context Diagram",
            "system_name": "ระบบเกษตรปลอดภัย",
            "entities": [
                {"name": "เกษตรกร", "in": "ต้นทุน/แปลง", "out": "สรุปกำไร"},
                {"name": "ผู้ซื้อ", "in": "คำสั่งซื้อ", "out": "สถานะจัดส่ง"},
            ],
        }
        _, cols2 = generate_diagram_svg(ctx_spec)
        self.assertEqual(cols2, [])

        org_spec = {
            "type": "org-chart",
            "title": "โครงสร้างองค์กร",
            "root": "ประธานกลุ่ม",
            "children": [{"name": "เกษตรกร", "role": "Farmer"}, {"name": "ฝ่ายตรวจรับ", "role": "QC"}],
        }
        _, cols3 = generate_diagram_svg(org_spec)
        self.assertEqual(cols3, [])

    def test_v40_doctor_reports_svg_and_lxml(self):
        from thaikit.doctor import run_doctor

        rep = run_doctor()
        self.assertIn("lxml", rep.packages)
        self.assertIn(rep.svg_renderer, {"playwright", "cairosvg", "resvg", "svg-only"})
        self.assertTrue(rep.temp_writable)

    def test_v401_tbl09_skips_borderless_toc_table(self):
        p = self.root / "toc_tbl.docx"
        doc = Document()
        # Borderless TOC-style table (no tblBorders and no TableGrid style)
        t_toc = doc.add_table(rows=2, cols=2)
        t_toc.cell(0, 0).text = "เรื่อง"
        t_toc.cell(0, 1).text = "หน้า"
        t_toc.cell(1, 0).text = "บทที่ 1"
        t_toc.cell(1, 1).text = "1"
        # Bordered data table
        t_data = doc.add_table(rows=2, cols=2)
        t_data.style = "Table Grid"
        t_data.cell(0, 0).text = "รหัส"
        t_data.cell(0, 1).text = "รายการ"
        doc.save(str(p))

        run_safe_fix(p, self.prof, apply=True, unify_table_style=True)
        d2 = Document(str(p))
        # TOC table must stay borderless (no tblBorders added)
        self.assertIsNone(d2.tables[0]._tbl.tblPr.find(qn("w:tblBorders")))
        # Data table must have unified borders applied
        self.assertIsNotNone(d2.tables[1]._tbl.tblPr.find(qn("w:tblBorders")))


if __name__ == "__main__":
    unittest.main()
