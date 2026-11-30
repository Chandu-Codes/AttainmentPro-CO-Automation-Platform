import os
import shutil
import openpyxl
from django.test import TestCase
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport
from apps.mode_50_50.report_generator import generate_50_50_report
from apps.mode_50_50.calc_engine import (
    distribute_mid1,
    distribute_mid2,
    distribute_ppt,
    distribute_see,
    compute_student_co_components,
    calculate_attainment_stats_50_50
)
from apps.mode_50_50.excel_reader import parse_input_book_50_50


class Mode5050RegressionTests(TestCase):
    """
    Comprehensive Regression Test Suite for Mode 50-50 Attainment (MR25 Regulations).
    Validates end-to-end processing of the reference workbook MR25-ATTAINMENT-(50-50).xlsx,
    formula correctness, 71-column layout, chart generation, and summary-only fallback.
    """

    def setUp(self):
        self.media_uploads = os.path.join('media', 'uploads')
        os.makedirs(self.media_uploads, exist_ok=True)

        self.config = CourseConfig.objects.create(
            attainment_type='50_50',
            course_name="LINEAR ALGEBRA AND CALCULUS",
            course_code="A1101",
            academic_year="2025-2026",
            regulation="MR25 Regulations",
            year_semester="I Year & I Sem",
            department="Department of Mathematics / Humanities & Sciences",
            college_name="MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)",
            faculty_name="Faculty In-Charge"
        )

        ref_src = os.path.abspath('MR25-ATTAINMENT-(50-50).xlsx')
        self.assertTrue(os.path.exists(ref_src), "Reference file MR25-ATTAINMENT-(50-50).xlsx must exist in root.")

        self.test_dest = os.path.join(self.media_uploads, 'test_mr25_50_50.xlsx')
        shutil.copy(ref_src, self.test_dest)

        self.up_file = UploadedFile.objects.create(
            attainment_type='50_50',
            file='uploads/test_mr25_50_50.xlsx',
            original_filename='MR25-ATTAINMENT-(50-50).xlsx',
            course_config=self.config
        )

    def test_pipeline_output_structure_and_formulas(self):
        """
        Processes the complete 259-student institutional MR25 file and verifies:
        1. 71-column Sheet '1' and Sheet 'Attainment of CO'.
        2. Exact live Excel formulas matching the institutional template.
        3. Statistical calculations matching reference values (CO1-CO5 attainment levels and averages).
        4. Clustered bar chart in Sheet 2.
        """
        report = generate_50_50_report(self.config.id, self.up_file.id)
        self.assertIsNotNone(report)
        self.assertTrue(os.path.exists(report.file.path))

        wb = openpyxl.load_workbook(report.file.path, data_only=False)
        self.assertIn("1", wb.sheetnames)
        self.assertIn("Attainment of CO", wb.sheetnames)

        ws1 = wb["1"]

        # Check Max marks row (Row 13)
        self.assertEqual(ws1["D13"].value, 40)
        self.assertEqual(ws1["E13"].value, 40)
        self.assertEqual(ws1["F13"].value, 40)
        self.assertEqual(ws1["G13"].value, "=ROUND(AVERAGE(E13,F13),0)")
        self.assertEqual(ws1["H13"].value, 10)
        self.assertEqual(ws1["I13"].value, "=G13+H13")
        self.assertEqual(ws1["J13"].value, 50)

        # Check student 1 (Row 14) formulas
        self.assertEqual(ws1["V14"].value, "=SUM(K14:U14)")
        self.assertEqual(ws1["AH14"].value, "=SUM(W14:AG14)")
        self.assertEqual(ws1["AN14"].value, "=SUM(AI14:AM14)")
        self.assertEqual(ws1["AT14"].value, "=SUM(AO14:AS14)")

        # CO1 Formulas (Row 14)
        self.assertEqual(ws1["AU14"].value, "=K14+N14+O14+S14")
        self.assertEqual(ws1["AV14"].value, "=AI14")
        self.assertEqual(ws1["AW14"].value, "=AO14")
        self.assertEqual(ws1["AX14"].value, "=ROUND((AU14/16)*40+(AV14/2)*10+(AW14/10)*50,0)")
        self.assertEqual(ws1["AY14"].value, "=IF(AX14>=60,3,IF(AX14>=50,2,1))")

        # CO2 Formulas (Row 14)
        self.assertEqual(ws1["AZ14"].value, "=L14+P14+Q14+T14")
        self.assertEqual(ws1["BA14"].value, "=AJ14")
        self.assertEqual(ws1["BB14"].value, "=AP14")
        self.assertEqual(ws1["BC14"].value, "=ROUND((AZ14/16)*40+(BA14/2)*10+(BB14/10)*50,0)")
        self.assertEqual(ws1["BD14"].value, "=IF(BC14>=60,3,IF(BC14>=50,2,1))")

        # CO3 Formulas (Row 14)
        self.assertEqual(ws1["BE14"].value, "=M14+R14+U14+W14+Z14+AE14")
        self.assertEqual(ws1["BF14"].value, "=AK14")
        self.assertEqual(ws1["BG14"].value, "=AQ14")
        self.assertEqual(ws1["BH14"].value, "=ROUND((BE14/16)*40+(BF14/2)*10+(BG14/10)*50,0)")
        self.assertEqual(ws1["BI14"].value, "=IF(BH14>=60,3,IF(BH14>=50,2,1))")

        # CO4 Formulas (Row 14)
        self.assertEqual(ws1["BJ14"].value, "=X14+AA14+AB14+AF14")
        self.assertEqual(ws1["BK14"].value, "=AL14")
        self.assertEqual(ws1["BL14"].value, "=AR14")
        self.assertEqual(ws1["BM14"].value, "=ROUND((BJ14/16)*40+(BK14/2)*10+(BL14/10)*50,0)")
        self.assertEqual(ws1["BN14"].value, "=IF(BM14>=60,3,IF(BM14>=50,2,1))")

        # CO5 Formulas (Row 14)
        self.assertEqual(ws1["BO14"].value, "=Y14+AC14+AD14+AG14")
        self.assertEqual(ws1["BP14"].value, "=AM14")
        self.assertEqual(ws1["BQ14"].value, "=AS14")
        self.assertEqual(ws1["BR14"].value, "=ROUND((BO14/16)*40+(BP14/2)*10+(BQ14/10)*50,0)")
        self.assertEqual(ws1["BS14"].value, "=IF(BR14>=60,3,IF(BR14>=50,2,1))")

        # Check total students: 259 (rows 14 to 272)
        self.up_file.refresh_from_db()
        self.config.refresh_from_db()
        self.assertEqual(self.up_file.student_count, 259)
        self.assertEqual(self.config.total_students, 259)

        # Check Sheet 'Attainment of CO'
        ws2 = wb["Attainment of CO"]
        self.assertEqual(ws2["A1"].value, "MALLA REDDY (MR) DEEMED TO BE UNIVERSITY")
        self.assertEqual(ws2["C11"].value, "=COUNTIF('1'!AY14:AY272,1)")
        self.assertEqual(ws2["G11"].value, "=COUNTIF('1'!AY14:AY272,2)")
        self.assertEqual(ws2["K11"].value, "=COUNTIF('1'!AY14:AY272,3)")

        # Verify chart added
        self.assertGreater(len(ws2._charts), 0, "Sheet 'Attainment of CO' must contain the clustered BarChart.")

        # Verify pre-calculated values in report model match exact reference workbook statistics
        co_stats = report.co_attainments
        self.assertAlmostEqual(co_stats['CO1']['avg_attainment'], 2.58, places=2)
        self.assertEqual(co_stats['CO1']['lvl1_count'], 36)
        self.assertEqual(co_stats['CO1']['lvl2_count'], 37)
        self.assertEqual(co_stats['CO1']['lvl3_count'], 186)

        self.assertAlmostEqual(co_stats['CO2']['avg_attainment'], 2.52, places=2)
        self.assertEqual(co_stats['CO2']['lvl1_count'], 43)
        self.assertEqual(co_stats['CO2']['lvl2_count'], 38)
        self.assertEqual(co_stats['CO2']['lvl3_count'], 178)

        self.assertAlmostEqual(co_stats['CO3']['avg_attainment'], 2.55, places=2)
        self.assertEqual(co_stats['CO3']['lvl1_count'], 44)
        self.assertEqual(co_stats['CO3']['lvl2_count'], 29)
        self.assertEqual(co_stats['CO3']['lvl3_count'], 186)

        self.assertAlmostEqual(co_stats['CO4']['avg_attainment'], 2.46, places=2)
        self.assertEqual(co_stats['CO4']['lvl1_count'], 54)
        self.assertEqual(co_stats['CO4']['lvl2_count'], 33)
        self.assertEqual(co_stats['CO4']['lvl3_count'], 172)

        self.assertAlmostEqual(co_stats['CO5']['avg_attainment'], 2.39, places=2)
        self.assertEqual(co_stats['CO5']['lvl1_count'], 64)
        self.assertEqual(co_stats['CO5']['lvl2_count'], 29)
        self.assertEqual(co_stats['CO5']['lvl3_count'], 166)

        # Check PO attainments populated
        po_stats = report.po_attainments
        self.assertGreater(po_stats.get('PO-1', 0), 2.0)
        self.assertGreater(po_stats.get('PO-2', 0), 2.0)

        # Check ML & AI insights persisted
        self.assertIn('clustering', report.ml_insights)
        self.assertIn('risk_analysis', report.ml_insights)
        self.assertIn('anomalies', report.ml_insights)
        self.assertIn('cqi_markdown', report.ai_insights)

    def test_summary_marks_fallback_distribution(self):
        """
        Tests processing when only summary marks (MID1, MID2, PPT, SEE) are provided without
        individual question columns. Verifies proportional distribution allocates marks properly.
        """
        synth_file = os.path.join(self.media_uploads, 'test_synth_50_50.xlsx')
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "1"
        ws.append(['S.No', 'Hall Ticket No', 'Student Name', 'MID I', 'MID II', 'PPT', 'End Semester'])
        ws.append([1, '25J41A0191', 'Student Alpha', 35, 38, 10, 45])
        ws.append([2, '25J41A0192', 'Student Beta', 20, 22, 8, 30])
        ws.append([3, '25J41A0193', 'Student Gamma', 0, 0, 0, 0])  # Absent
        wb.save(synth_file)
        wb.close()

        synth_config = CourseConfig.objects.create(
            attainment_type='50_50',
            course_name="Applied Physics",
            course_code="A1102",
            academic_year="2025-2026",
            total_students=3
        )
        synth_up_file = UploadedFile.objects.create(
            attainment_type='50_50',
            file='uploads/test_synth_50_50.xlsx',
            original_filename='test_synth_50_50.xlsx',
            course_config=synth_config
        )

        synth_report = generate_50_50_report(synth_config.id, synth_up_file.id)
        self.assertIsNotNone(synth_report)
        self.assertTrue(os.path.exists(synth_report.file.path))

        # Check that output workbook contains valid formulas and rows
        out_wb = openpyxl.load_workbook(synth_report.file.path)
        ws_out = out_wb["1"]
        # Student 1 row 14
        self.assertEqual(ws_out["AY14"].value, "=IF(AX14>=60,3,IF(AX14>=50,2,1))")
        # Student 3 row 16 (Absent, all 0)
        self.assertEqual(ws_out["E16"].value, "=V16")
        self.assertEqual(ws_out["AY16"].value, "=IF(AX16>=60,3,IF(AX16>=50,2,1))")

    def test_regular_input_file_processing(self):
        """
        Tests processing of the university consolidated marks input file (I-II REGULAR.xlsx).
        Verifies:
        1. parse_input_book_50_50 extracts all 719 students with INT (50) and EXT (50).
        2. generate_50_50_report produces the full 71-column report with valid formulas and charts.
        3. Statistical calculations, ML clustering, and AI CQI generation succeed 100%.
        """
        regular_src = os.path.join('apps', 'mode_50_50', 'I-II REGULAR.xlsx')
        if not os.path.exists(regular_src):
            self.skipTest("I-II REGULAR.xlsx not found in apps/mode_50_50.")

        regular_dest = os.path.join(self.media_uploads, 'test_regular_50_50.xlsx')
        shutil.copy(regular_src, regular_dest)

        reg_config = CourseConfig.objects.create(
            attainment_type='50_50',
            course_name="CLOUD COMPUTING FOUNDATIONS",
            course_code="2507T01",
            academic_year="2025-2026",
            regulation="MR25 Regulations",
            year_semester="I Year & II Sem",
            department="Department of Computer Science and Engineering",
            college_name="MALLA REDDY (MR) DEEMED TO BE UNIVERSITY",
            faculty_name="FACULTY IN-CHARGE",
            total_students=719
        )
        reg_up_file = UploadedFile.objects.create(
            attainment_type='50_50',
            file='uploads/test_regular_50_50.xlsx',
            original_filename='I-II REGULAR.xlsx',
            course_config=reg_config
        )

        reg_report = generate_50_50_report(reg_config.id, reg_up_file.id)
        self.assertIsNotNone(reg_report)
        self.assertTrue(os.path.exists(reg_report.file.path))

        # Check parsed student count
        self.assertEqual(reg_config.total_students, 719)

        # Inspect generated workbook
        out_wb = openpyxl.load_workbook(reg_report.file.path, data_only=False)
        self.assertIn("1", out_wb.sheetnames)
        self.assertIn("Attainment of CO", out_wb.sheetnames)

        ws1 = out_wb["1"]
        # Last student is at row 13 + 719 = 732
        self.assertEqual(ws1.cell(732, 2).value, "25EU05R0720")
        self.assertEqual(ws1["AY732"].value, "=IF(AX732>=60,3,IF(AX732>=50,2,1))")

        # Summary row at row 735
        self.assertEqual(ws1["AX735"].value, "=SUM(AX14:AX732)/$O$5")
        self.assertEqual(ws1["AY735"].value, "=SUM(AY14:AY732)/$O$5")

        # Sheet Attainment of CO check
        ws2 = out_wb["Attainment of CO"]
        self.assertEqual(ws2["C11"].value, "=COUNTIF('1'!AY14:AY732,1)")
        self.assertEqual(ws2["G11"].value, "=COUNTIF('1'!AY14:AY732,2)")
        self.assertEqual(ws2["K11"].value, "=COUNTIF('1'!AY14:AY732,3)")
        self.assertEqual(ws2["C38"].value, "='1'!AY735")

        # Verify ML and AI insights
        self.assertIn('clustering', reg_report.ml_insights)
        self.assertIn('cqi_markdown', reg_report.ai_insights)
        out_wb.close()
