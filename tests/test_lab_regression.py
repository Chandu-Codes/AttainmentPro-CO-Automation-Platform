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
        self.assertIn("SHEET1", wb.sheetnames)
        self.assertIn("Sheet2", wb.sheetnames)

        ws1 = wb["SHEET1"]
        # Input-Book_LAB.xlsx has Name -> shifted 49-col layout (C = Student Name, D = Internal, J = Total Marks)
        self.assertEqual(ws1.max_column, 49)
        self.assertEqual(ws1["G11"].value, "=2*D11-F11")
        self.assertEqual(ws1["H11"].value, "=(F11*(5/3))")
        self.assertEqual(ws1["K11"].value, "=IF(J11-D11>0,J11-D11,0)")
        self.assertEqual(ws1["O11"].value, "=SUM(L11:N11)")
        self.assertEqual(ws1["AE11"].value, "=ROUND((AD11*0.5)+(Y11*0.5),0)")
        self.assertEqual(ws1["AF11"].value, "=ROUNDUP((AE11/11*100),0)")
        self.assertEqual(ws1["AG11"].value, "=IF((AF11>=80),3,IF((AF11>=70),2,1))")

        # Verify student count is 66
        self.up_file.refresh_from_db()
        self.assertEqual(self.up_file.student_count, 66)

        # Test Sheet2
        ws2 = wb["Sheet2"]
        self.assertGreater(len(ws2._charts), 0)
        self.assertEqual(ws2["D6"].value, 66)
        self.assertEqual(ws2["C11"].value, "=COUNTIF(SHEET1!AG11:AG76,1)")
        self.assertEqual(ws2["G11"].value, "=COUNTIF(SHEET1!AG11:AG76,2)")
        self.assertEqual(ws2["K11"].value, "=COUNTIF(SHEET1!AG11:AG76,3)")
        self.assertEqual(ws2["C40"].value, "=SHEET1!AG78")


class ModeLabOptionalNameAndFormatTests(TestCase):
    """Self-contained tests verifying 48-col unnamed Lab Sheet1/Sheet2, Grade input, and Excel ROUND parity."""

    def test_unnamed_lab_sheet_48_cols_and_formulas(self):
        import io
        from django.core.files.uploadedfile import SimpleUploadedFile

        wb_in = openpyxl.Workbook()
        ws = wb_in.active
        ws.append(["S. No", "Roll No", "Internal", "External"])
        ws.append([1, "23J41A0201", 38, 56])
        ws.append([2, "23J41A0202", 24, 40])
        buf = io.BytesIO()
        wb_in.save(buf)

        cfg = CourseConfig.objects.create(
            attainment_type="LAB",
            course_name="Data Structures Lab",
            course_code="A0512",
            academic_year="2025-2026",
            regulation="MR22",
            department="Department of Computer Science and Engineering",
            faculty_name="Prof. Lab",
        )
        up = UploadedFile.objects.create(
            attainment_type="LAB",
            course_config=cfg,
            file=SimpleUploadedFile("unnamed_lab.xlsx", buf.getvalue()),
            original_filename="unnamed_lab.xlsx",
        )

        report = generate_lab_report(cfg.id, up.id)
        self.assertIsNotNone(report)
        self.assertGreater(report.co_attainments["direct_avg"], 1.0)

        wb_f = openpyxl.load_workbook(report.file.path, data_only=False)
        wb_v = openpyxl.load_workbook(report.file.path, data_only=True)
        ws1 = wb_f["SHEET1"]
        ws2 = wb_f["Sheet2"]

        self.assertEqual(ws1.max_column, 48)
        self.assertIn("Department of Computer Science and Engineering", ws1["A2"].value)
        self.assertEqual(ws2["A2"].value, "Department of Computer Science and Engineering")
        headers_r8 = [ws1.cell(8, c).value for c in range(1, ws1.max_column + 1)]
        self.assertNotIn("Student Name", headers_r8)
        self.assertEqual(headers_r8[:4], ["S. No", "H. No.", "Internal", "External"])

        # Exact 48-col Sheet1 formulas matching Lab Actual Sheet.xlsx (with fixed typos)
        self.assertEqual(ws1["F11"].value, "=2*C11-E11")
        self.assertEqual(ws1["J11"].value, "=IF(I11-C11>0,I11-C11,0)")
        self.assertEqual(ws1["N11"].value, "=SUM(K11:M11)")
        self.assertEqual(ws1["AQ11"].value, "=ROUNDUP((AP11/11*100),0)")
        self.assertEqual(ws1["AU11"].value, "=ROUNDUP((AT11/11*100),0)")
        self.assertEqual(ws1["AF14"].value, "=SUM(AF11:AF12)/Sheet2!$D$6")

        self.assertEqual(ws2["C11"].value, "=COUNTIF(SHEET1!AF11:AF12,1)")
        self.assertEqual(ws2["C40"].value, "=SHEET1!AF14")
        self.assertEqual(ws2["D48"].value, "=(C40*D40)+(C41*D41)+(C42*D42)+(C43*D43)+(C44*D44)")
        self.assertIsNotNone(wb_v["Sheet2"]["D49"].value)

    def test_grade_input_and_actual_lab_sheet_supported(self):
        import io
        from django.core.files.uploadedfile import SimpleUploadedFile

        wb_in = openpyxl.Workbook()
        ws = wb_in.active
        ws.append(["S. No", "H. No.", "Internal", "External"])
        ws.append([1, "20J41A0501", 34, "O"])
        ws.append([2, "20J41A0502", 25, "A"])
        ws.append([3, "20J41A0503", 12, "F"])
        buf = io.BytesIO()
        wb_in.save(buf)

        cfg = CourseConfig.objects.create(attainment_type="LAB", course_name="Grade Lab")
        up = UploadedFile.objects.create(
            attainment_type="LAB",
            course_config=cfg,
            file=SimpleUploadedFile("grade_lab.xlsx", buf.getvalue()),
            original_filename="grade_lab.xlsx",
        )
        report = generate_lab_report(cfg.id, up.id)
        wb_f = openpyxl.load_workbook(report.file.path, data_only=False)
        ws1 = wb_f["SHEET1"]
        self.assertEqual(ws1["D11"].value, "O")
        self.assertEqual(ws1["D12"].value, "A")
        self.assertEqual(ws1["D13"].value, "F")
        self.assertEqual(ws1.max_column, 48)
