import json
import os
import shutil
import tempfile
import openpyxl

from django.conf import settings
from django.contrib.auth.models import User
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase, Client, override_settings
from django.urls import reverse

from apps.core.models import UploadedFile, GeneratedReport


def _make_int_ext_xlsx(headers, rows):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Marks"
    ws.append(headers)
    for r in rows:
        ws.append(r)

    fd, path = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    try:
        wb.save(path)
        wb.close()
        with open(path, "rb") as f:
            return f.read()
    finally:
        if os.path.exists(path):
            os.remove(path)


class AllModesConsolidatedIntExtTests(TestCase):
    def setUp(self):
        self.tmp_media = tempfile.mkdtemp()
        self.client = Client()
        self.user = User.objects.create_user(username="int_ext_tester", password="Password123!")
        self.client.login(username="int_ext_tester", password="Password123!")

    def tearDown(self):
        shutil.rmtree(self.tmp_media, ignore_errors=True)

    def _run_mode(self, mode_code, headers, rows, course_name="Test Subject"):
        xlsx_bytes = _make_int_ext_xlsx(headers, rows)
        upload = SimpleUploadedFile(
            f"test_{mode_code}.xlsx",
            xlsx_bytes,
            content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        if mode_code == "CUSTOM":
            resp = self.client.post(
                reverse("custom_attainment"),
                {
                    "attainment_type": "CUSTOM",
                    "custom_rules_json": json.dumps({
                        "internal_weight": 80,
                        "external_weight": 20,
                        "internal_max": 50,
                        "external_max": 50,
                    }),
                    "course_name": course_name,
                    "course_code": "CS101",
                    "file": upload,
                },
                follow=True,
            )
        else:
            resp = self.client.post(
                reverse("workflow_upload", args=[mode_code]),
                {
                    "attainment_type": mode_code,
                    "course_name": course_name,
                    "course_code": "CS101",
                    "file": upload,
                },
                follow=True,
            )
        self.assertEqual(resp.status_code, 200)
        up_file = UploadedFile.objects.filter(attainment_type=mode_code).order_by("-uploaded_at").first()
        self.assertIsNotNone(up_file, f"{mode_code} did not create UploadedFile")

        proc_resp = self.client.post(reverse("workflow_process", args=[up_file.id]), follow=True)
        self.assertEqual(proc_resp.status_code, 200)
        report = GeneratedReport.objects.get(uploaded_file=up_file)
        self.assertTrue(os.path.exists(report.file.path))
        return report

    def test_all_modes_process_rollno_int_ext(self):
        with override_settings(MEDIA_ROOT=self.tmp_media):
            # 1. Mode 70-30 with INT (30-scale) & EXT (70-scale), no Student Name
            r_70 = self._run_mode(
                "70_30",
                ["Roll No", "INT", "EXT"],
                [
                    ["22R11A0501", 27, 60],
                    ["22R11A0502", 18, 35],
                    ["22R11A0503", "AB", 45],
                ],
                course_name="DSA 70-30",
            )
            wb = openpyxl.load_workbook(r_70.file.path, data_only=False)
            ws1 = wb["1"]
            self.assertEqual(ws1.max_column, 57)  # full 57-col layout without empty Student Name
            m1_val = ws1["C14"].value
            m2_val = ws1["D14"].value
            self.assertNotEqual(m1_val, m2_val)  # MID I and MID II must be distinct
            self.assertEqual(round(((m1_val + m2_val) / 2.0) * 0.6), 27)  # matches INT=27
            self.assertEqual(ws1["G14"].value, 60)  # SEE
            wb.close()

            # 2. Mode 60-40 with Hall Ticket No, Internal, External (40 / 60), no Student Name
            r_60 = self._run_mode(
                "60_40",
                ["Hall Ticket No", "Internal", "External"],
                [
                    ["22R11A0501", 36, 54],
                    ["22R11A0502", 24, 30],
                ],
                course_name="CN 60-40",
            )
            wb = openpyxl.load_workbook(r_60.file.path, data_only=True)
            self.assertIn("Attainment of CO", wb.sheetnames)
            co1_60 = r_60.co_attainments["CO1"]
            co1_val = co1_60["final"] if isinstance(co1_60, dict) else co1_60
            self.assertGreater(float(co1_val), 0)
            self.assertEqual(wb["1"].max_column, 68)  # full 68-col 60-40 without empty Student Name
            wb.close()

            # 3. Mode 50-50 with RollNo, Internal Marks, External Marks (50 / 50)
            r_50 = self._run_mode(
                "50_50",
                ["RollNo", "Internal Marks", "External Marks"],
                [
                    ["22R11A0501", 45, 42],
                    ["22R11A0502", 30, 28],
                ],
                course_name="LAC 50-50",
            )
            wb = openpyxl.load_workbook(r_50.file.path, data_only=False)
            self.assertEqual(wb["1"].max_column, 69)  # clean 69-col MR25 without empty Student Name or duplicate Avg
            wb.close()

            # 4. Mode LAB with RollNo, INT, EXT (40 / 60)
            r_lab = self._run_mode(
                "LAB",
                ["RollNo", "INT", "EXT"],
                [
                    ["22R11A0501", 38, 56],
                    ["22R11A0502", 25, 35],
                ],
                course_name="Python Lab",
            )
            wb = openpyxl.load_workbook(r_lab.file.path, data_only=True)
            self.assertIn("SHEET1", wb.sheetnames)
            self.assertIn("Sheet2", wb.sheetnames)
            self.assertEqual(wb["SHEET1"].max_column, 48)
            wb.close()

            # 5. Mode CUSTOM with Hall Ticket No, Internal, External (50 / 50)
            r_cust = self._run_mode(
                "CUSTOM",
                ["Hall Ticket No", "Internal", "External"],
                [
                    ["22R11A0501", 45, 40],
                    ["22R11A0502", 28, 30],
                ],
                course_name="Cloud Custom",
            )
            wb = openpyxl.load_workbook(r_cust.file.path, data_only=False)
            self.assertEqual(wb["1"].max_column, 57)
            wb.close()

    def test_input_files_folder_end_to_end_all_modes(self):
        """Processes real Test_70_30.xlsx, test_60_40.xlsx, and test_50_50.xlsx across modes."""
        input_dir = os.path.join(settings.BASE_DIR, "Input files")
        pairs = [
            ("Test_70_30.xlsx", "70_30", 258, 57),
            ("Test_70_30.xlsx", "LAB", 258, 48),
            ("Test_70_30.xlsx", "CUSTOM", 258, 57),
            ("test_60_40.xlsx", "60_40", 4078, 68),
            ("test_50_50.xlsx", "50_50", 5752, 69),
        ]
        with override_settings(MEDIA_ROOT=self.tmp_media):
            for fname, mode_code, expected_rows, expected_cols in pairs:
                fpath = os.path.join(input_dir, fname)
                if not os.path.exists(fpath):
                    self.skipTest(f"Missing {fpath}")
                with open(fpath, "rb") as fh:
                    upload = SimpleUploadedFile(
                        fname,
                        fh.read(),
                        content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                if mode_code == "CUSTOM":
                    self.client.post(
                        reverse("custom_attainment"),
                        {
                            "attainment_type": "CUSTOM",
                            "custom_rules_json": json.dumps({
                                "internal_weight": 80,
                                "external_weight": 20,
                                "internal_max": 30,
                                "external_max": 70,
                            }),
                            "course_name": f"Real {fname}",
                            "file": upload,
                        },
                        follow=True,
                    )
                else:
                    self.client.post(
                        reverse("workflow_upload", args=[mode_code]),
                        {
                            "attainment_type": mode_code,
                            "course_name": f"Real {fname}",
                            "file": upload,
                        },
                        follow=True,
                    )
                up_file = UploadedFile.objects.filter(attainment_type=mode_code).order_by("-uploaded_at").first()
                self.client.post(reverse("workflow_process", args=[up_file.id]), follow=True)
                report = GeneratedReport.objects.get(uploaded_file=up_file)
                self.assertEqual(report.course_config.total_students, expected_rows, f"{fname} -> {mode_code}")
                wb = openpyxl.load_workbook(report.file.path, read_only=True, data_only=False)
                expected_first_sheet = "SHEET1" if mode_code == "LAB" else "1"
                self.assertIn(expected_first_sheet, wb.sheetnames)
                if fname == "Test_70_30.xlsx" and mode_code == "70_30":
                    ws1_r = wb["1"]
                    m1 = ws1_r["C14"].value
                    m2 = ws1_r["D14"].value
                    self.assertNotEqual(m1, m2)
                    self.assertEqual(round(((m1 + m2) / 2.0) * 0.6), 21)
                wb.close()

    def test_empty_to_zero_and_ab_mp_preserved_across_all_modes(self):
        """
        Verifies across all 5 modes (70_30, 60_40, 50_50, LAB, CUSTOM):
        - Empty mark cells (None / '') become 0 in both calculation and output display.
        - 'AB' and 'MP' mark cells stay 'AB' / 'MP' in output display while evaluating as 0 in calculations & formulas.
        """
        with override_settings(MEDIA_ROOT=self.tmp_media):
            rows = [
                ["22R11A0501", None, ""],      # Empty -> 0 and 0
                ["22R11A0502", "AB", "MP"],    # AB & MP preserved
                ["22R11A0503", 25, "AB"],      # Mixed numeric + AB
            ]

            # 1. 70-30
            r70 = self._run_mode("70_30", ["Roll No", "INT", "EXT"], rows, course_name="ABMP 70-30")
            wb70 = openpyxl.load_workbook(r70.file.path, data_only=False)
            ws70 = wb70["1"]
            self.assertEqual(ws70["C14"].value, 0)
            self.assertEqual(ws70["D14"].value, 0)
            self.assertEqual(ws70["G14"].value, 0)
            self.assertEqual(ws70["C15"].value, "AB")
            self.assertEqual(ws70["D15"].value, "AB")
            self.assertEqual(ws70["E15"].value, "=SUM(C15,D15)/2")
            self.assertEqual(ws70["G15"].value, "MP")
            self.assertEqual(ws70["G16"].value, "AB")
            wb70.close()

            # 2. 60-40
            r60 = self._run_mode("60_40", ["Roll No", "INT", "EXT"], rows, course_name="ABMP 60-40")
            wb60 = openpyxl.load_workbook(r60.file.path, data_only=False)
            ws60 = wb60["1"]
            self.assertEqual(ws60["C14"].value, 0)
            self.assertEqual(ws60["H14"].value, 0)
            self.assertEqual(ws60["C15"].value, "AB")
            self.assertEqual(ws60["F15"].value, "AB")
            self.assertEqual(ws60["H15"].value, "MP")
            self.assertEqual(ws60["AQ15"].value, 0)
            wb60.close()

            # 3. 50-50 (69 cols unnamed without duplicate Avg of Mids)
            r50 = self._run_mode("50_50", ["Roll No", "INT", "EXT"], rows, course_name="ABMP 50-50")
            wb50 = openpyxl.load_workbook(r50.file.path, data_only=False)
            wb50_v = openpyxl.load_workbook(r50.file.path, data_only=True)
            ws50 = wb50["1"]
            self.assertEqual(ws50["C14"].value, "=T14")
            self.assertEqual(ws50["D14"].value, "=AF14")
            self.assertEqual(ws50["H14"].value, "=AR14")
            self.assertEqual(wb50_v["1"]["C14"].value, 0)
            self.assertEqual(wb50_v["1"]["H14"].value, 0)
            self.assertEqual(ws50["C15"].value, "AB")
            self.assertEqual(ws50["D15"].value, "AB")
            self.assertEqual(ws50["E15"].value, "=ROUND(SUM(C15,D15)/2,0)")
            self.assertEqual(ws50["F15"].value, "AB")
            self.assertEqual(ws50["H15"].value, "MP")
            self.assertEqual(wb50_v["1"]["AR15"].value, 0)  # numeric SEE sum 0
            wb50_v.close()
            wb50.close()

            # 4. LAB
            rlab = self._run_mode("LAB", ["Roll No", "INT", "EXT"], rows, course_name="ABMP LAB")
            wblab = openpyxl.load_workbook(rlab.file.path, data_only=False)
            wslab = wblab["SHEET1"]
            self.assertEqual(wslab["C11"].value, 0)
            self.assertEqual(wslab["D11"].value, 0)
            self.assertEqual(wslab["C12"].value, "AB")
            self.assertEqual(wslab["D12"].value, "MP")
            self.assertEqual(wslab["F12"].value, "=2*N(C12)-E12")
            self.assertEqual(wslab["J12"].value, "=IF(N(I12)-N(C12)>0,N(I12)-N(C12),0)")
            wblab.close()

            # 5. CUSTOM
            rcust = self._run_mode("CUSTOM", ["Roll No", "INT", "EXT"], rows, course_name="ABMP CUSTOM")
            wbcust = openpyxl.load_workbook(rcust.file.path, data_only=False)
            wscust = wbcust["1"]
            self.assertEqual(wscust["C14"].value, 0)
            self.assertEqual(wscust["G14"].value, 0)
            self.assertEqual(wscust["C15"].value, "AB")
            self.assertEqual(wscust["E15"].value, "=SUM(C15,D15)/2")
            self.assertEqual(wscust["G15"].value, "MP")
            wbcust.close()
