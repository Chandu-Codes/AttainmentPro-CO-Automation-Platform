import os
import shutil
import tempfile
import openpyxl
from django.test import TestCase, override_settings
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport
from apps.mode_60_40.report_generator import generate_60_40_report


class Mode6040RegressionTests(TestCase):
    def setUp(self):
        self.temp_media = tempfile.mkdtemp()
        self._media_override = override_settings(MEDIA_ROOT=self.temp_media)
        self._media_override.enable()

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
            os.path.dirname(__file__), 'fixtures', 'Input-Book1-(60-40).xlsx'
        ))
        self.assertTrue(os.path.exists(sample_src), f"Sample source {sample_src} does not exist")

        media_uploads = os.path.join(self.temp_media, 'uploads')
        os.makedirs(media_uploads, exist_ok=True)
        dest = os.path.join(media_uploads, 'test_input_60_40.xlsx')
        shutil.copy(sample_src, dest)

        self.up_file = UploadedFile.objects.create(
            attainment_type='60_40',
            file='uploads/test_input_60_40.xlsx',
            original_filename='Input-Book1 -(60-40).xlsx',
            course_config=self.config
        )

    def tearDown(self):
        self._media_override.disable()
        shutil.rmtree(self.temp_media, ignore_errors=True)

    def test_pipeline_output_structure_and_formulas(self):
        report = generate_60_40_report(self.config.id, self.up_file.id)
        self.assertIsNotNone(report)
        self.assertTrue(os.path.exists(report.file.path))
        
        wb = openpyxl.load_workbook(report.file.path, data_only=False)
        self.assertIn('1', wb.sheetnames)
        self.assertIn('Attainment of CO', wb.sheetnames)
        
        ws1 = wb['1']
        # Verify 70-30 matching header banner fonts (16pt), full-sheet center merge, and unclipped metadata cells
        merged_strs = {str(m) for m in ws1.merged_cells.ranges}
        for r in range(1, 5):
            self.assertEqual(ws1[f'A{r}'].font.size, 16)
            self.assertIn(f'A{r}:BQ{r}', merged_strs)
        self.assertEqual(ws1['E5'].value, 'AC Machines')
        self.assertEqual(ws1['N5'].value, 66)
        self.assertEqual(ws1['N6'].value, '2025-26')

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
        media_uploads = os.path.join(self.temp_media, 'uploads')
        os.makedirs(media_uploads, exist_ok=True)
        dest = os.path.join(media_uploads, 'test_daa_result.xlsx')

        local_fixture = os.path.abspath(os.path.join(os.path.dirname(__file__), 'fixtures', 'DAA_RESULT.xlsx'))
        daa_src = os.path.abspath(os.path.join(
            os.path.dirname(__file__), '..', '..', 'CO Attainment Automation (60-40)', 'DAA RESULT.xlsx'
        ))
        copied = False
        expected_count = 507
        for src in (local_fixture, daa_src):
            try:
                if os.path.exists(src):
                    shutil.copy(src, dest)
                    copied = True
                    break
            except (PermissionError, OSError):
                continue

        if not copied:
            wb_syn = openpyxl.Workbook()
            ws_syn = wb_syn.active
            ws_syn.title = 'RESULT'
            ws_syn.append(['S.No', 'Roll No', 'INT', 'EXT'])
            expected_count = 25
            for i in range(1, expected_count + 1):
                ws_syn.append([i, f'22J41A05{i:02d}', 28 + (i % 10), 40 + (i % 18)])
            wb_syn.save(dest)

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
        self.assertEqual(up_file_daa.student_count, expected_count)


class Mode6040OptionalNameAndFormatTests(TestCase):
    """Self-contained tests verifying optional Student Name, header hygiene, and formula correctness in 60-40."""

    def test_unnamed_book1_omits_student_name_and_validates(self):
        import io
        from django.core.files.uploadedfile import SimpleUploadedFile

        wb_in = openpyxl.Workbook()
        ws = wb_in.active
        ws.append(["S. No", "Hall Ticket.No", "MID I (Max: 35)", "MID II (Max: 35)", "End Semester (Max: 60)"])
        ws.append([1, "23J41A0201", 32, 30, 52])
        ws.append([2, "23J41A0202", 18, 22, "AB"])
        buf = io.BytesIO()
        wb_in.save(buf)

        cfg = CourseConfig.objects.create(
            attainment_type="60_40",
            course_name="Power Systems",
            course_code="EE301",
            academic_year="2025-26",
            year_semester="III & I",
            regulation="MR22 Regulations",
            department="Department of Electrical and Electronics Engineering",
            faculty_name="Dr. Faculty",
            survey_co1="=((48/52)*3+(4/52)*2)",
        )
        up = UploadedFile.objects.create(
            attainment_type="60_40",
            course_config=cfg,
            file=SimpleUploadedFile("unnamed_60_40.xlsx", buf.getvalue()),
            original_filename="unnamed_60_40.xlsx",
        )

        report = generate_60_40_report(cfg.id, up.id)
        self.assertIsNotNone(report)

        wb_f = openpyxl.load_workbook(report.file.path, data_only=False)
        wb_v = openpyxl.load_workbook(report.file.path, data_only=True)
        ws1 = wb_f["1"]
        ws2 = wb_f["Attainment of CO"]

        self.assertEqual(ws1.max_column, 68)
        headers_r9 = [ws1.cell(9, c).value for c in range(1, 10)]
        self.assertNotIn("Student Name", headers_r9)
        self.assertEqual(headers_r9[:8], [
            "S. No", "Hall Ticket.No", "MID I", "MID II", "Average of Mids",
            "PPT Presentation (05)", "Total Internal (40)", "End Semester (60)"
        ])
        # Shifted formulas in unnamed 68-col layout
        self.assertEqual(ws1["E14"].value, "=ROUND((C14+D14)/2,0)")
        self.assertEqual(ws1["G14"].value, "=E14+F14")
        self.assertEqual(ws1["AW14"].value, "=I14+L14+M14+Q14+AR14")
        self.assertEqual(ws1["AX14"].value, "=AG14+AL14")
        self.assertEqual(ws1["AY14"].value, "=ROUND((AW14/15)*40+(AX14/12)*60,0)")
        self.assertEqual(ws1["AZ14"].value, "=IF((AY14>=60),3,IF(AND(AY14<60,AY14>=50),2,IF(AY14<50,1)))")
        # Survey formula must not start with '=='
        self.assertEqual(ws1["AZ22"].value, "=((48/52)*3+(4/52)*2)")
        self.assertEqual(ws2["C11"].value, "=COUNTIF('1'!AZ14:AZ15,1)")
        self.assertIsNotNone(wb_v["Attainment of CO"]["D43"].value)

    def test_unnamed_int_ext_result_sheet(self):
        import io
        from django.core.files.uploadedfile import SimpleUploadedFile

        wb_in = openpyxl.Workbook()
        ws = wb_in.active
        ws.append(["S.No", "Roll No", "INT", "EXT"])
        ws.append([1, "24J41A0501", 39, 50])
        ws.append([2, "24J41A0502", 20, "MP"])
        buf = io.BytesIO()
        wb_in.save(buf)

        cfg = CourseConfig.objects.create(
            attainment_type="60_40",
            course_name="Design and Analysis of Algorithms",
            course_code="CS501",
            academic_year="2025-26",
        )
        up = UploadedFile.objects.create(
            attainment_type="60_40",
            course_config=cfg,
            file=SimpleUploadedFile("unnamed_result_60_40.xlsx", buf.getvalue()),
            original_filename="unnamed_result_60_40.xlsx",
        )
        report = generate_60_40_report(cfg.id, up.id)
        wb_f = openpyxl.load_workbook(report.file.path, data_only=False)
        ws1 = wb_f["1"]
        self.assertEqual(ws1.max_column, 68)
        self.assertEqual(ws1["C9"].value, "MID I")
        self.assertEqual(ws1["H15"].value, "MP")  # MP preserved in display cell
        self.assertEqual(ws1["AQ15"].value, 0)    # Numeric calculation uses 0 for MP

    def test_skips_footer_coordinator_rows(self):
        import io
        from apps.mode_60_40.excel_reader import validate_and_read_input_file

        wb_in = openpyxl.Workbook()
        ws = wb_in.active
        ws.append(["S.No", "Hall Ticket.No", "Student Name", "MID I", "MID II", "End Semester Exam"])
        ws.append([1, "24J41A0501", "Alice", 28, 30, 48])
        ws.append([None, None, "Coordinator", None, None, None])
        ws.append([None, "", "Course Average", None, None, None])
        buf = io.BytesIO()
        wb_in.save(buf)

        with tempfile.TemporaryDirectory() as tmpdir:
            tmp_path = os.path.join(tmpdir, "footer_check.xlsx")
            with open(tmp_path, "wb") as fp:
                fp.write(buf.getvalue())

            students, _ = validate_and_read_input_file(tmp_path)
        self.assertEqual(len(students), 1)
        self.assertEqual(students[0]["hall_ticket"], "24J41A0501")
