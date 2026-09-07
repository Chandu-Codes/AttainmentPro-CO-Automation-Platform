import os
import shutil
import openpyxl
from django.test import TestCase
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport
from apps.mode_70_30.report_generator import generate_70_30_report

class Mode7030RegressionTests(TestCase):
    def setUp(self):
        self.config = CourseConfig.objects.create(
            attainment_type='70_30',
            course_name="Data Structures",
            course_code="A0509",
            academic_year="2021-2022",
            regulation="MR20 Regulations",
            year_semester="II Year & I Sem",
            department="Department of Computer Science and Engineering",
            college_name="MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)",
            college_address="Maisammaguda, Dhulappally (via), Kompally (PO), Secunderabad -500100"
        )
        
        sample_src = os.path.abspath(os.path.join(
            os.path.dirname(__file__), '..', '..', 'CO PO Attainment Project (70-30)', 'sample_data', 'Input Book - DS.xlsx'
        ))
        self.assertTrue(os.path.exists(sample_src), f"Sample source {sample_src} does not exist")
        
        media_uploads = os.path.join('media', 'uploads')
        os.makedirs(media_uploads, exist_ok=True)
        dest = os.path.join(media_uploads, 'test_input_70_30.xlsx')
        shutil.copy(sample_src, dest)
        
        self.up_file = UploadedFile.objects.create(
            attainment_type='70_30',
            file='uploads/test_input_70_30.xlsx',
            original_filename='Input Book - DS.xlsx',
            course_config=self.config
        )

    def test_pipeline_output_structure_and_formulas(self):
        report = generate_70_30_report(self.config.id, self.up_file.id, exact_match=True)
        self.assertIsNotNone(report)
        self.assertTrue(os.path.exists(report.file.path))
        
        wb = openpyxl.load_workbook(report.file.path, data_only=False)
        self.assertIn("1", wb.sheetnames)
        self.assertIn("Attainment of CO", wb.sheetnames)
        
        ws1 = wb["1"]
        self.assertEqual(ws1["C13"].value, 50)
        self.assertEqual(ws1["D13"].value, 50)
        self.assertEqual(ws1["G13"].value, 70)
        
        # Test student row 14 formulas
        self.assertEqual(ws1["AL14"].value, "=H14+K14+L14+P14")
        self.assertEqual(ws1["AM14"].value, "=AF14")
        self.assertEqual(ws1["AN14"].value, "=ROUND((AL14/20)*30+(AM14/14)*70,0)")
        self.assertEqual(ws1["AO14"].value, "=IF((AN14>=60),3,IF(AND(AN14<60,AN14>=50),2,IF(AN14<50,1)))")
        
        # Verify student count is 262
        self.up_file.refresh_from_db()
        self.config.refresh_from_db()
        self.assertEqual(self.up_file.student_count, 262)
        self.assertEqual(self.config.total_students, 262)
        
        # Test Sheet 2
        ws2 = wb["Attainment of CO"]
        self.assertEqual(ws2["A1"].value, "MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)")
        self.assertEqual(ws2["B8"].value, "Course Outcomes")
        self.assertEqual(ws2["C11"].value, "=COUNTIF('1'!AO14:AO275,1)")
        self.assertEqual(ws2["G11"].value, "=COUNTIF('1'!AO14:AO275,2)")
        self.assertEqual(ws2["K11"].value, "=COUNTIF('1'!AO14:AO275,3)")
        
        # Verify chart added
        self.assertGreater(len(ws2._charts), 0)
