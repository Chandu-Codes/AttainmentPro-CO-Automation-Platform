import os
import shutil
import openpyxl
from django.test import TestCase
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport
from apps.mode_lab.report_generator import generate_lab_report

class ModeLabRegressionTests(TestCase):
    def setUp(self):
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
            os.path.dirname(__file__), '..', '..', 'CO Attainment LAB Automation', 'Input-Book LAB.xlsx'
        ))
        self.assertTrue(os.path.exists(sample_src), f"Sample source {sample_src} does not exist")
        
        media_uploads = os.path.join('media', 'uploads')
        os.makedirs(media_uploads, exist_ok=True)
        dest = os.path.join(media_uploads, 'test_input_lab.xlsx')
        shutil.copy(sample_src, dest)
        
        self.up_file = UploadedFile.objects.create(
            attainment_type='LAB',
            file='uploads/test_input_lab.xlsx',
            original_filename='Input-Book LAB.xlsx',
            course_config=self.config
        )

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
