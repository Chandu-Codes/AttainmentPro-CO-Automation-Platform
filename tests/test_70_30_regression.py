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
            os.path.dirname(__file__), '..', 'media', 'uploads', 'Input_Book_-_DS.xlsx'
        ))
        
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
        self.assertEqual(ws1["E13"].value, 50)
        self.assertEqual(ws1["F13"].value, 50)
        self.assertEqual(ws1["I13"].value, 70)
        
        # Test student row 14 formulas in 59-column layout
        self.assertEqual(ws1["AN14"].value, "=J14+M14+N14+R14")
        self.assertEqual(ws1["AO14"].value, "=AH14")
        self.assertEqual(ws1["AP14"].value, "=ROUND((AN14/20)*30+(AO14/14)*70,0)")
        self.assertEqual(ws1["AQ14"].value, "=IF((AP14>=60),3,IF(AND(AP14<60,AP14>=50),2,IF(AP14<50,1)))")
        
        # Verify student count is 262
        self.up_file.refresh_from_db()
        self.config.refresh_from_db()
        self.assertEqual(self.up_file.student_count, 262)
        self.assertEqual(self.config.total_students, 262)
        
        # Test Sheet 2
        ws2 = wb["Attainment of CO"]
        self.assertEqual(ws2["A1"].value, "MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)")
        self.assertEqual(ws2["B8"].value, "Course Outcomes")
        self.assertEqual(ws2["C11"].value, "=COUNTIF('1'!AQ14:AQ275,1)")
        self.assertEqual(ws2["G11"].value, "=COUNTIF('1'!AQ14:AQ275,2)")
        self.assertEqual(ws2["K11"].value, "=COUNTIF('1'!AQ14:AQ275,3)")
        
        # Verify chart added
        self.assertGreater(len(ws2._charts), 0)

    def test_reference_workbook_zero_discrepancies(self):
        """
        End-to-End audit test verifying that processing ProgrammingforProblemSolving-1.xlsx
        produces ZERO discrepancies across all question marks, student 20J41A05N4, and CO scores.
        """
        ref_path = os.path.abspath('ProgrammingforProblemSolving-1.xlsx')
        self.assertTrue(os.path.exists(ref_path), "Reference file ProgrammingforProblemSolving-1.xlsx must exist")
        
        pps_config = CourseConfig.objects.create(
            attainment_type='70_30',
            course_name="ProgrammingforProblemSolving",
            course_code="A0501",
            academic_year="2020-2021",
            year_semester="I Year & I Sem"
        )
        
        pps_dest = os.path.join('media', 'uploads', 'test_pps_regression.xlsx')
        shutil.copy(ref_path, pps_dest)
        
        pps_up_file = UploadedFile.objects.create(
            attainment_type='70_30',
            file='uploads/test_pps_regression.xlsx',
            original_filename='ProgrammingforProblemSolving-1.xlsx',
            course_config=pps_config
        )
        
        report = generate_70_30_report(pps_config.id, pps_up_file.id, exact_match=True)
        self.assertIsNotNone(report)
        
        wb_gen = openpyxl.load_workbook(report.file.path, data_only=True)
        ws_gen = wb_gen['1']
        wb_ref = openpyxl.load_workbook(ref_path, data_only=True)
        ws_ref = wb_ref['1']
        
        diff_q = 0
        diff_totals = 0
        
        for r in range(14, 254):
            ht_ref = ws_ref.cell(r, 2).value
            ht_gen = ws_gen.cell(r, 2).value
            self.assertEqual(ht_ref, ht_gen)
            
            # Totals
            ref_m1 = ws_ref.cell(r, 21).value
            gen_m1 = ws_gen.cell(r, 5).value
            if ref_m1 != gen_m1:
                diff_totals += 1
                
            # Questions
            for q in range(11):
                if ws_ref.cell(r, 10 + q).value != ws_gen.cell(r, 10 + q).value:
                    diff_q += 1
            for q in range(11):
                if ws_ref.cell(r, 22 + q).value != ws_gen.cell(r, 22 + q).value:
                    diff_q += 1
            for q in range(5):
                if ws_ref.cell(r, 34 + q).value != ws_gen.cell(r, 34 + q).value:
                    diff_q += 1
                    
        self.assertEqual(diff_q, 0, f"Expected 0 question discrepancies, got {diff_q}")
        self.assertEqual(diff_totals, 0, f"Expected 0 total discrepancies, got {diff_totals}")
        
        # Verify student 20J41A05N4 (row 237)
        self.assertEqual(ws_gen.cell(237, 2).value, "20J41A05N4")
        self.assertEqual(ws_gen.cell(237, 5).value, 47)
        self.assertEqual([ws_gen.cell(237, 10 + i).value for i in range(11)], [8, 8, 4, 2, 5, 5, 5, 5, 2, 2, 1])
