import os
import shutil
import openpyxl
from django.test import TestCase
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport
from apps.mode_60_40.report_generator import generate_60_40_report

class Mode6040RegressionTests(TestCase):
    def setUp(self):
        self.config = CourseConfig.objects.create(
            attainment_type='60_40',
            course_name='AC Machines',
            course_code='C0211',
            academic_year='2025-26',
            year_semester='III & V',
            regulation='MR22 Regulations',
            department='Department of Electrical and Electronics Engineering',
            faculty_name='Dr. P. Marimuthu',
            total_students=66
        )
        
        sample_src = os.path.abspath(os.path.join(
            os.path.dirname(__file__), '..', '..', 'CO Attainment Automation (60-40)', 'Input-Book1 -(60-40).xlsx'
        ))
        self.assertTrue(os.path.exists(sample_src), f"Sample source {sample_src} does not exist")
        
        media_uploads = os.path.join('media', 'uploads')
        os.makedirs(media_uploads, exist_ok=True)
        dest = os.path.join(media_uploads, 'test_input_60_40.xlsx')
        shutil.copy(sample_src, dest)
        
        self.up_file = UploadedFile.objects.create(
            attainment_type='60_40',
            file='uploads/test_input_60_40.xlsx',
            original_filename='Input-Book1 -(60-40).xlsx',
            course_config=self.config
        )

    def test_pipeline_output_structure_and_formulas(self):
        report = generate_60_40_report(self.config.id, self.up_file.id)
        self.assertIsNotNone(report)
        self.assertTrue(os.path.exists(report.file.path))
        
        wb = openpyxl.load_workbook(report.file.path, data_only=False)
        self.assertIn('1', wb.sheetnames)
        self.assertIn('Attainment of CO', wb.sheetnames)
        
        ws1 = wb['1']
        # Check student row 14 formulas
        self.assertEqual(ws1['F14'].value, '=ROUND((D14+E14)/2,0)')
        self.assertEqual(ws1['H14'].value, '=F14+G14')
        self.assertEqual(ws1['AX14'].value, '=J14+M14+N14+R14+AS14')
        self.assertEqual(ws1['AY14'].value, '=AH14+AM14')
        self.assertEqual(ws1['AZ14'].value, '=ROUND((AX14/15)*40+(AY14/12)*60,0)')
        self.assertEqual(ws1['BA14'].value, '=IF((AZ14>=60),3,IF(AND(AZ14<60,AZ14>=50),2,IF(AZ14<50,1)))')
        
        # Verify student count is 66
        self.up_file.refresh_from_db()
        self.assertEqual(self.up_file.student_count, 66)
        
        # Check Sheet 2
        ws2 = wb['Attainment of CO']
        self.assertGreater(len(ws2._charts), 0)
        self.assertEqual(ws2['A1'].value, 'MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)')
        self.assertEqual(ws2['C11'].value, "=COUNTIF('1'!BA14:BA79,1)")
        self.assertEqual(ws2['G11'].value, "=COUNTIF('1'!BA14:BA79,2)")
        self.assertEqual(ws2['K11'].value, "=COUNTIF('1'!BA14:BA79,3)")

    def test_pipeline_result_sheet_format(self):
        daa_src = os.path.abspath(os.path.join(
            os.path.dirname(__file__), '..', '..', 'CO Attainment Automation (60-40)', 'DAA RESULT.xlsx'
        ))
        if not os.path.exists(daa_src):
            return

        media_uploads = os.path.join('media', 'uploads')
        os.makedirs(media_uploads, exist_ok=True)
        dest = os.path.join(media_uploads, 'test_daa_result.xlsx')
        shutil.copy(daa_src, dest)

        up_file_daa = UploadedFile.objects.create(
            attainment_type='60_40',
            file='uploads/test_daa_result.xlsx',
            original_filename='DAA RESULT.xlsx',
            course_config=self.config
        )

        report = generate_60_40_report(self.config.id, up_file_daa.id)
        self.assertIsNotNone(report)
        self.assertTrue(os.path.exists(report.file.path))
        up_file_daa.refresh_from_db()
        self.assertEqual(up_file_daa.student_count, 507)
