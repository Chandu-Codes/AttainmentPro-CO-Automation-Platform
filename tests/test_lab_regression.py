import os
import shutil
import tempfile
import openpyxl
from django.test import TestCase, override_settings
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport
from apps.mode_lab.report_generator import generate_lab_report


class ModeLabRegressionTests(TestCase):
    def setUp(self):
        self.temp_media = tempfile.mkdtemp()
        self._media_override = override_settings(MEDIA_ROOT=self.temp_media)
        self._media_override.enable()

        self.config = CourseConfig.objects.create(
            attainment_type='LAB',
            course_name="AC Machines Lab",
            course_code="C0213",
            academic_year="2025-2026",
            regulation="MR22",
            year_admitted="2025  -  2026",
            class_name="III YEAR /V SEM",
            department="B.Tech. - EEE",
            faculty_name="Dr. P. Marimuthu",
            total_students=66
        )

        sample_src = os.path.abspath(os.path.join(
            os.path.dirname(__file__), 'fixtures', 'Input-Book_LAB.xlsx'
        ))
        self.assertTrue(os.path.exists(sample_src), f"Sample source {sample_src} does not exist")

        media_uploads = os.path.join(self.temp_media, 'uploads')
        os.makedirs(media_uploads, exist_ok=True)
        dest = os.path.join(media_uploads, 'test_input_lab.xlsx')
        shutil.copy(sample_src, dest)

        self.up_file = UploadedFile.objects.create(
            attainment_type='LAB',
            file='uploads/test_input_lab.xlsx',
            original_filename='Input-Book LAB.xlsx',
            course_config=self.config
        )

    def tearDown(self):
        self._media_override.disable()
        shutil.rmtree(self.temp_media, ignore_errors=True)

    def test_pipeline_output_structure_and_formulas(self):
        report = generate_lab_report(self.config.id, self.up_file.id)
        self.assertIsNotNone(report)
        self.assertTrue(os.path.exists(report.file.path))
        
        wb = openpyxl.load_workbook(report.file.path, data_only=False)
        self.assertIn("1", wb.sheetnames)
        self.assertIn("Assessment Table & Graph", wb.sheetnames)
        
        ws1 = wb["1"]
        # Student row 9
        self.assertEqual(ws1["E9"].value, "=ROUND(D9/4,0)")
        self.assertEqual(ws1["F9"].value, "=ROUND(D9/4,0)")
        self.assertEqual(ws1["G9"].value, "=ROUND(D9/4,0)")
        self.assertEqual(ws1["H9"].value, "=ROUND(D9/4,0)")
        self.assertEqual(ws1["J9"].value, "=ROUND((E9+F9+G9+H9+I9),0)")
        self.assertEqual(ws1["K9"].value, "=IF((J9>=80),3,IF(AND(J9<80,J9>=60),2,IF(J9<60,1)))")
        
        # Verify student count is 66
        self.up_file.refresh_from_db()
        self.assertEqual(self.up_file.student_count, 66)
        
        # Test Sheet 2
        ws2 = wb["Assessment Table & Graph"]
        self.assertEqual(ws2["A1"].value, "MALLA REDDY ENGINEERING COLLEGE  (Autonomous)")
        self.assertEqual(ws2["A2"].value, "B.Tech. - EEE")
        self.assertGreater(len(ws2._charts), 0)
        
        # Check COUNTIF formulas on Sheet 2
        self.assertEqual(ws2["F11"].value, "=COUNTIF('1'!J9:J74, \">=80\")")
        self.assertEqual(ws2["H11"].value, "=COUNTIF('1'!J9:J74, \">=60\")-COUNTIF('1'!J9:J74, \">=80\")")
        self.assertEqual(ws2["J11"].value, "=COUNTIF('1'!J9:J74, \"<60\")")


class ModeLabOptionalNameAndFormatTests(TestCase):
    """Self-contained tests verifying optional Name column, dynamic headers, Excel ROUND parity, and department banner in Lab mode."""

    def test_unnamed_lab_sheet_omits_name_and_matches_excel_round(self):
        import io
        from django.core.files.uploadedfile import SimpleUploadedFile

        wb_in = openpyxl.Workbook()
        ws = wb_in.active
        # Note: 18/4 = 4.5 -> Excel ROUND(4.5,0) = 5 -> 5*4 + 60 = 80 -> Level 3 (tests half-up parity!)
        ws.append(["S. No", "Roll No", "Int (40)", "End sem Exam (60)"])
        ws.append([1, "23J41A0201", 18, 60])
        ws.append([2, "23J41A0202", 24, 40])
        buf = io.BytesIO()
        wb_in.save(buf)

        cfg = CourseConfig.objects.create(
            attainment_type="LAB",
            course_name="Data Structures Lab",
            course_code="A0512",
            academic_year="2025-2026",
            regulation="MR22",
            year_admitted="2025  -  2026",
            class_name="II YEAR / I SEM",
            department="Department of Computer Science and Engineering",
            faculty_name="Prof. Lab",
            survey_inputs={"CO1": "=((46/50)*3+(4/50)*2)", "CO2": "2.8", "CO3": "2.7", "CO4": "2.9", "CO5": "2.6"},
        )
        up = UploadedFile.objects.create(
            attainment_type="LAB",
            course_config=cfg,
            file=SimpleUploadedFile("unnamed_lab.xlsx", buf.getvalue()),
            original_filename="unnamed_lab.xlsx",
        )

        report = generate_lab_report(cfg.id, up.id)
        self.assertIsNotNone(report)

        # Verify Excel ROUND half-away-from-zero: student 1 (18 -> 5*4+60=80 -> L3), student 2 (24 -> 6*4+40=64 -> L2) -> avg 2.5
        self.assertAlmostEqual(report.co_attainments["direct_avg"], 2.5, places=2)

        wb_f = openpyxl.load_workbook(report.file.path, data_only=False)
        wb_v = openpyxl.load_workbook(report.file.path, data_only=True)
        ws1 = wb_f["1"]
        ws2 = wb_f["Assessment Table & Graph"]

        self.assertEqual(ws1.max_column, 18)
        self.assertEqual(ws1["A2"].value, "Department of Computer Science and Engineering")
        self.assertEqual(ws2["A2"].value, "Department of Computer Science and Engineering")
        headers_r8 = [ws1.cell(8, c).value for c in range(1, ws1.max_column + 1)]
        self.assertNotIn("Name", headers_r8)
        self.assertEqual(headers_r8[:4], ["Sl. No.", "Reg. No.", "Int (40)", "Viva  (10)"])

        # Shifted formulas in 18-col unnamed layout
        self.assertEqual(ws1["D9"].value, "=ROUND(C9/4,0)")
        self.assertEqual(ws1["I9"].value, "=ROUND((D9+E9+F9+G9+H9),0)")
        self.assertEqual(ws1["J9"].value, "=IF((I9>=80),3,IF(AND(I9<80,I9>=60),2,IF(I9<60,1)))")
        self.assertEqual(ws1["J17"].value, "=((46/50)*3+(4/50)*2)")
        self.assertEqual(wb_v["1"]["D9"].value, 5)
        self.assertEqual(wb_v["1"]["I9"].value, 80)
        self.assertEqual(wb_v["1"]["J9"].value, 3)

        self.assertEqual(ws2["F11"].value, "=COUNTIF('1'!I9:I10, \">=80\")")
        self.assertEqual(ws2["C34"].value, "='1'!J19")
        self.assertIsNotNone(wb_v["Assessment Table & Graph"]["D39"].value)
