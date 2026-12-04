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
        self.assertEqual(ws1.max_column, 57)
        headers_r9 = [ws1.cell(9, c).value for c in range(1, 10)]
        self.assertNotIn("Student Name", headers_r9)
        self.assertNotIn("Average of MID I and MID II", headers_r9)
        self.assertEqual(headers_r9.count("Average of Mids"), 1)
        self.assertEqual(ws1["C13"].value, 50)
        self.assertEqual(ws1["D13"].value, 50)
        self.assertEqual(ws1["G13"].value, 70)
        
        # Test student row 14 formulas in clean 57-column unnamed layout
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
            gen_m1 = ws_gen.cell(r, 3).value
            if ref_m1 != gen_m1:
                diff_totals += 1
                
            # Questions
            for q in range(11):
                if ws_ref.cell(r, 10 + q).value != ws_gen.cell(r, 8 + q).value:
                    diff_q += 1
            for q in range(11):
                if ws_ref.cell(r, 22 + q).value != ws_gen.cell(r, 20 + q).value:
                    diff_q += 1
            for q in range(5):
                if ws_ref.cell(r, 34 + q).value != ws_gen.cell(r, 32 + q).value:
                    diff_q += 1
                    
        self.assertEqual(diff_q, 0, f"Expected 0 question discrepancies, got {diff_q}")
        self.assertEqual(diff_totals, 0, f"Expected 0 total discrepancies, got {diff_totals}")
        
        # Verify student 20J41A05N4 (row 237)
        self.assertEqual(ws_gen.cell(237, 2).value, "20J41A05N4")
        self.assertEqual(ws_gen.cell(237, 3).value, 47)
        self.assertEqual([ws_gen.cell(237, 8 + i).value for i in range(11)], [8, 8, 4, 2, 5, 5, 5, 5, 2, 2, 1])

    def test_input_book1_proc_c_and_optional_name_column(self):
        from django.conf import settings
        from django.core.files.uploadedfile import SimpleUploadedFile
        from apps.core.models import CourseConfig, UploadedFile

        input_path = os.path.join(settings.BASE_DIR, "apps", "mode_70_30", "Input-Book1(Pro-C).xlsx")
        if not os.path.exists(input_path):
            self.skipTest("Input-Book1(Pro-C).xlsx not found")

        with open(input_path, "rb") as f:
            content = f.read()

        proc_config = CourseConfig.objects.create(
            course_name="Programming for Problem Solving",
            course_code="A0501",
            academic_year="2020-21",
            year_semester="I B.Tech I Sem",
            regulation="MR20",
            college_name="MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)",
            department="Department of Computer Science and Engineering",
            faculty_name="Dr. Faculty",
            attainment_type="70_30",
        )
        proc_file = UploadedFile.objects.create(
            attainment_type="70_30",
            course_config=proc_config,
            file=SimpleUploadedFile("Input-Book1(Pro-C).xlsx", content),
            original_filename="Input-Book1(Pro-C).xlsx",
        )
        report = generate_70_30_report(proc_config.id, proc_file.id, exact_match=True)
        self.assertIsNotNone(report)

        wb_f = openpyxl.load_workbook(report.file.path, data_only=False)
        wb_v = openpyxl.load_workbook(report.file.path, data_only=True)
        ws1_f = wb_f["1"]
        ws1_v = wb_v["1"]
        ws2_f = wb_f["Attainment of CO"]
        ws2_v = wb_v["Attainment of CO"]

        self.assertEqual(ws1_f.max_column, 57)
        headers_r9 = [ws1_f.cell(9, c).value for c in range(1, 10)]
        self.assertEqual(headers_r9[:7], ["S. No", "Hall Ticket.No", "MID I", "MID II", "Average of Mids", "Mid marks scaled down to 30 marks", "End Semester"])
        self.assertNotIn("Student Name", headers_r9)
        self.assertNotIn("Average of MID I and MID II", headers_r9)

        self.assertEqual(ws1_f["A1"].value, "MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)")
        self.assertIn("Maisammaguda", str(ws1_f["A2"].value))
        self.assertEqual(ws1_f["E5"].value, "Programming for Problem Solving")
        self.assertEqual(ws1_f["E6"].value, "A0501")
        self.assertEqual(ws1_f["N5"].value, 240)
        self.assertIn(ws1_v["AO14"].value, (1, 2, 3))
        self.assertIn(ws1_v["BE14"].value, (1, 2, 3))
        self.assertIsNotNone(ws1_v["BD14"].value)
        self.assertEqual(ws2_f["C11"].value, "=COUNTIF('1'!AO14:AO253,1)")
        self.assertIsNotNone(ws2_v["C11"].value)
        self.assertEqual(ws2_f["A43"].value, "Attainment Values")
        self.assertIsNotNone(ws2_v["D43"].value)

        # Synthetic workbook WITH Student Name column -> 58 columns (A..BF), no duplicate Average column
        wb_named = openpyxl.Workbook()
        ws_named = wb_named.active
        ws_named.append(["S.No", "Hall Ticket.No", "Student Name", "MID I", "MID II", "End Semester"])
        ws_named.append([1, "20J41A0501", "Alice Rao", 42, 44, 58])
        ws_named.append([2, "20J41A0502", "Bob Nair", 35, 38, 45])
        import io
        buf = io.BytesIO()
        wb_named.save(buf)

        named_cfg = CourseConfig.objects.create(
            course_name="Named Course",
            course_code="CS101",
            academic_year="2025-26",
            year_semester="II B.Tech I Sem",
            regulation="MR22",
            college_name="MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)",
            department="CSE",
            faculty_name="Prof. Test",
            attainment_type="70_30",
        )
        named_file = UploadedFile.objects.create(
            attainment_type="70_30",
            course_config=named_cfg,
            file=SimpleUploadedFile("named_70_30.xlsx", buf.getvalue()),
            original_filename="named_70_30.xlsx",
        )
        named_report = generate_70_30_report(named_cfg.id, named_file.id, exact_match=False)
        wb_out = openpyxl.load_workbook(named_report.file.path, data_only=False)
        ws_out = wb_out["1"]
        self.assertEqual(ws_out.max_column, 58)
        out_headers = [ws_out.cell(9, c).value for c in range(1, 10)]
        self.assertEqual(out_headers[:8], ["S. No", "Hall Ticket.No", "Student Name", "MID I", "MID II", "Average of Mids", "Mid marks scaled down to 30 marks", "End Semester"])
        self.assertEqual(ws_out["C14"].value, "Alice Rao")
        self.assertNotIn("Average of MID I and MID II", out_headers)
        self.assertEqual(wb_out["Attainment of CO"]["C11"].value, "=COUNTIF('1'!AP14:AP15,1)")
