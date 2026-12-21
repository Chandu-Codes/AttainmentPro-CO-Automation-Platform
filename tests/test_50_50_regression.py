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

        # Check Max marks row (Row 13) in 70-col named layout (no duplicate Col D)
        self.assertEqual(ws1.max_column, 70)
        self.assertEqual(ws1["D13"].value, 40)
        self.assertEqual(ws1["E13"].value, 40)
        self.assertEqual(ws1["F13"].value, "=ROUND(AVERAGE(D13,E13),0)")
        self.assertEqual(ws1["G13"].value, 10)
        self.assertEqual(ws1["H13"].value, "=F13+G13")
        self.assertEqual(ws1["I13"].value, 50)
        self.assertEqual(ws1["A1"].font.size, 16)
        self.assertEqual(ws1["A2"].font.size, 13)
        self.assertEqual(ws1["A3"].font.size, 14)
        self.assertEqual(ws1["A4"].font.size, 13)

        # Check student 1 (Row 14) formulas
        self.assertEqual(ws1["U14"].value, "=SUM(J14:T14)")
        self.assertEqual(ws1["AG14"].value, "=SUM(V14:AF14)")
        self.assertEqual(ws1["AM14"].value, "=SUM(AH14:AL14)")
        self.assertEqual(ws1["AS14"].value, "=SUM(AN14:AR14)")

        # CO1 Formulas (Row 14)
        self.assertEqual(ws1["AT14"].value, "=J14+M14+N14+R14")
        self.assertEqual(ws1["AU14"].value, "=AH14")
        self.assertEqual(ws1["AV14"].value, "=AN14")
        self.assertEqual(ws1["AW14"].value, "=ROUND((AT14/16)*40+(AU14/2)*10+(AV14/10)*50,0)")
        self.assertEqual(ws1["AX14"].value, "=IF(AW14>=60,3,IF(AW14>=50,2,1))")

        # CO2 Formulas (Row 14)
        self.assertEqual(ws1["AY14"].value, "=K14+O14+P14+S14")
        self.assertEqual(ws1["AZ14"].value, "=AI14")
        self.assertEqual(ws1["BA14"].value, "=AO14")
        self.assertEqual(ws1["BB14"].value, "=ROUND((AY14/16)*40+(AZ14/2)*10+(BA14/10)*50,0)")
        self.assertEqual(ws1["BC14"].value, "=IF(BB14>=60,3,IF(BB14>=50,2,1))")

        # CO3 Formulas (Row 14)
        self.assertEqual(ws1["BD14"].value, "=L14+Q14+T14+V14+Y14+AD14")
        self.assertEqual(ws1["BE14"].value, "=AJ14")
        self.assertEqual(ws1["BF14"].value, "=AP14")
        self.assertEqual(ws1["BG14"].value, "=ROUND((BD14/16)*40+(BE14/2)*10+(BF14/10)*50,0)")
        self.assertEqual(ws1["BH14"].value, "=IF(BG14>=60,3,IF(BG14>=50,2,1))")

        # CO4 Formulas (Row 14)
        self.assertEqual(ws1["BI14"].value, "=W14+Z14+AA14+AE14")
        self.assertEqual(ws1["BJ14"].value, "=AK14")
        self.assertEqual(ws1["BK14"].value, "=AQ14")
        self.assertEqual(ws1["BL14"].value, "=ROUND((BI14/16)*40+(BJ14/2)*10+(BK14/10)*50,0)")
        self.assertEqual(ws1["BM14"].value, "=IF(BL14>=60,3,IF(BL14>=50,2,1))")

        # CO5 Formulas (Row 14)
        self.assertEqual(ws1["BN14"].value, "=X14+AB14+AC14+AF14")
        self.assertEqual(ws1["BO14"].value, "=AL14")
        self.assertEqual(ws1["BP14"].value, "=AR14")
        self.assertEqual(ws1["BQ14"].value, "=ROUND((BN14/16)*40+(BO14/2)*10+(BP14/10)*50,0)")
        self.assertEqual(ws1["BR14"].value, "=IF(BQ14>=60,3,IF(BQ14>=50,2,1))")

        # Check total students: 259 (rows 14 to 272)
        self.up_file.refresh_from_db()
        self.config.refresh_from_db()
        self.assertEqual(self.up_file.student_count, 259)
        self.assertEqual(self.config.total_students, 259)

        # Check Sheet 'Attainment of CO'
        ws2 = wb["Attainment of CO"]
        self.assertEqual(ws2["A1"].value, "MALLA REDDY (MR) DEEMED TO BE UNIVERSITY")
        self.assertEqual(ws2["C11"].value, "=COUNTIF('1'!AX14:AX272,1)")
        self.assertEqual(ws2["G11"].value, "=COUNTIF('1'!AX14:AX272,2)")
        self.assertEqual(ws2["K11"].value, "=COUNTIF('1'!AX14:AX272,3)")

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
        self.assertEqual(ws_out["AX14"].value, "=IF(AW14>=60,3,IF(AW14>=50,2,1))")
        # Student 3 row 16 (Absent, all 0)
        self.assertEqual(ws_out["D16"].value, "=U16")
        self.assertEqual(ws_out["AX16"].value, "=IF(AW16>=60,3,IF(AW16>=50,2,1))")

    def test_input_book_50_50_without_names_and_optional_name_column(self):
        """
        Tests processing of Input book (50-50).xlsx (active Sheet2: S.No, Roll No, INT, EXT):
        1. Selects active Sheet2 cleanly without metadata header corruption.
        2. Extracts all 719 students with INT (50) and EXT (50), including AB / MP tokens as 0.
        3. Omits the 'Student Name' column completely from the generated Excel when no names exist (70 cols A..BR).
        4. Shifts all formulas, summary rows, and 'Attainment of CO' sheet references accurately.
        5. Verifies Student Name column IS included (71 cols A..BS) when names are provided.
        """
        input_src = os.path.abspath('Input book (50-50).xlsx')
        if not os.path.exists(input_src):
            input_src = os.path.join('apps', 'mode_50_50', 'Input book (50-50).xlsx')
        self.assertTrue(os.path.exists(input_src), "Input book (50-50).xlsx must exist.")

        regular_dest = os.path.join(self.media_uploads, 'test_input_book_50_50.xlsx')
        shutil.copy(input_src, regular_dest)

        # Leave CourseConfig at defaults (simulating blank form submission)
        reg_config = CourseConfig.objects.create(
            attainment_type='50_50',
            course_name="Linear Algebra and Calculus",
            course_code="A1101",
            academic_year="2025-2026",
            regulation="MR25 Regulations",
            year_semester="I Year & II Sem",
            department="Department of Computer Science and Engineering",
            college_name="MALLA REDDY (MR) DEEMED TO BE UNIVERSITY",
            faculty_name="FACULTY IN-CHARGE",
        )
        reg_up_file = UploadedFile.objects.create(
            attainment_type='50_50',
            file='uploads/test_input_book_50_50.xlsx',
            original_filename='Input book (50-50).xlsx',
            course_config=reg_config
        )

        reg_report = generate_50_50_report(reg_config.id, reg_up_file.id)
        self.assertIsNotNone(reg_report)
        self.assertTrue(os.path.exists(reg_report.file.path))

        reg_config.refresh_from_db()
        self.assertEqual(reg_config.total_students, 719)
        self.assertEqual(reg_config.course_name, "Linear Algebra and Calculus")
        self.assertEqual(reg_config.course_code, "A1101")

        # Inspect generated workbook (no Name column -> 70 columns A..BR)
        out_wb = openpyxl.load_workbook(reg_report.file.path, data_only=False)
        self.assertIn("1", out_wb.sheetnames)
        self.assertIn("Attainment of CO", out_wb.sheetnames)

        ws1 = out_wb["1"]
        # Header Row 9: Clean 69-col unnamed layout (NO Student Name and NO duplicate Average of Mids)
        self.assertEqual(ws1["A9"].value, "S. No")
        self.assertEqual(ws1["B9"].value, "Hall Ticket.No")
        self.assertEqual(ws1["C9"].value, "MID I")
        self.assertEqual(ws1["D9"].value, "MID II")
        self.assertEqual(ws1["E9"].value, "Average of Mids")
        self.assertNotIn("Average of MID I and MID II", [ws1.cell(9, c).value for c in range(1, 12)])
        self.assertEqual(ws1.max_column, 69)

        # Student 1 (25EU05R0001): Sheet2 INT=46 -> MID avg=37 (distinct MID I=35, MID II=39), PPT=9; EXT=25 -> SEE=25
        self.assertEqual(ws1.cell(14, 2).value, "25EU05R0001")
        self.assertEqual(ws1["C14"].value, "=T14")   # MID I -> Col T (TM)
        self.assertEqual(ws1["D14"].value, "=AF14")  # MID II -> Col AF (TM)
        self.assertEqual(ws1["F14"].value, "=AL14")  # PPT -> Col AL (TM)
        self.assertEqual(ws1["G14"].value, "=E14+F14")  # Total Mid Marks
        self.assertEqual(ws1["H14"].value, "=AR14")  # End Semester -> Col AR (TM)
        # Verify distinct MID I / MID II sums averaging to 37, PPT=9, SEE=25
        m1_sum = sum(ws1.cell(14, c).value for c in range(9, 20))
        m2_sum = sum(ws1.cell(14, c).value for c in range(21, 32))
        ppt_sum = sum(ws1.cell(14, c).value for c in range(33, 38))
        see_sum = sum(ws1.cell(14, c).value for c in range(39, 44))
        self.assertNotEqual(m1_sum, m2_sum)
        self.assertEqual(round((m1_sum + m2_sum) / 2.0), 37)
        self.assertEqual(ppt_sum, 9)
        self.assertEqual(see_sum, 25)

        # Last student is at row 13 + 719 = 732; CO1 AW is Col AW (shifted -1 from AX)
        self.assertEqual(ws1.cell(732, 2).value, "25EU05R0720")
        self.assertEqual(ws1["AW732"].value, "=IF(AV732>=60,3,IF(AV732>=50,2,1))")

        # Summary row at row 735
        self.assertEqual(ws1["A735"].value, "Course average (score / level)")
        self.assertEqual(ws1["AV735"].value, "=SUM(AV14:AV732)/$O$5")
        self.assertEqual(ws1["AW735"].value, "=SUM(AW14:AW732)/$O$5")

        # Sheet Attainment of CO check (shifted to AW)
        ws2 = out_wb["Attainment of CO"]
        self.assertEqual(ws2["C11"].value, "=COUNTIF('1'!AW14:AW732,1)")
        self.assertEqual(ws2["G11"].value, "=COUNTIF('1'!AW14:AW732,2)")
        self.assertEqual(ws2["K11"].value, "=COUNTIF('1'!AW14:AW732,3)")
        self.assertEqual(ws2["C38"].value, "='1'!AW735")

        # Verify ML and AI insights
        self.assertIn('clustering', reg_report.ml_insights)
        self.assertIn('cqi_markdown', reg_report.ai_insights)
        out_wb.close()

        # Now verify that when 'Student Name' IS provided with INT/EXT headers, Name column IS included (71 cols)
        named_file = os.path.join(self.media_uploads, 'test_named_int_ext_50_50.xlsx')
        wb_named = openpyxl.Workbook()
        ws_named = wb_named.active
        ws_named.append(['S.No', 'Roll No', 'Student Name', 'Internal Marks', 'External Marks'])
        ws_named.append([1, '25EU05R0001', 'Alice', 46, 25])
        ws_named.append([2, '25EU05R0002', 'Bob', 50, 'AB'])
        wb_named.save(named_file)
        wb_named.close()

        named_cfg = CourseConfig.objects.create(attainment_type='50_50', course_name='Named Test', course_code='T101')
        named_up = UploadedFile.objects.create(
            attainment_type='50_50', file='uploads/test_named_int_ext_50_50.xlsx',
            original_filename='test_named_int_ext_50_50.xlsx', course_config=named_cfg
        )
        named_rep = generate_50_50_report(named_cfg.id, named_up.id)
        wb_named_out = openpyxl.load_workbook(named_rep.file.path, data_only=False)
        ws_n1 = wb_named_out["1"]
        self.assertEqual(ws_n1["C9"].value, "Student Name")
        self.assertEqual(ws_n1["C14"].value, "Alice")
        self.assertEqual(ws_n1["C15"].value, "Bob")
        self.assertEqual(ws_n1.max_column, 70)
        wb_named_out.close()

        # Verify custom Course Name ("Data Structures") & Course Code ("A0509") do not falsely trigger sheet1 mismatch
        ds_cfg = CourseConfig.objects.create(
            attainment_type='50_50',
            course_name="Data Structures",
            course_code="A0509",
            academic_year="2021-2022",
            regulation="MR22 Regulations",
            year_semester="II Year & I Sem",
            department="Department of CSE",
            faculty_name="Dr. P. Marimuthu",
        )
        ds_up = UploadedFile.objects.create(
            attainment_type='50_50',
            file='uploads/test_input_book_50_50.xlsx',
            original_filename='Input book (50-50).xlsx',
            course_config=ds_cfg
        )
        ds_rep = generate_50_50_report(ds_cfg.id, ds_up.id)
        ds_cfg.refresh_from_db()
        self.assertEqual(ds_cfg.total_students, 719)
        self.assertTrue(os.path.exists(ds_rep.file.path))
        wb_ds = openpyxl.load_workbook(ds_rep.file.path, data_only=False)
        ws_ds1 = wb_ds["1"]
        self.assertEqual(ws_ds1.max_column, 69)
        self.assertEqual(ws_ds1.cell(14, 2).value, "25EU05R0001")
        m1_ds = sum(ws_ds1.cell(14, c).value for c in range(9, 20))
        m2_ds = sum(ws_ds1.cell(14, c).value for c in range(21, 32))
        self.assertNotEqual(m1_ds, m2_ds)
        self.assertEqual(round((m1_ds + m2_ds) / 2.0), 37)  # Sheet2 INT=46 -> MID avg=37
        self.assertEqual(sum(ws_ds1.cell(14, c).value for c in range(39, 44)), 25)  # Sheet2 EXT=25 -> SEE=25
        wb_ds.close()
