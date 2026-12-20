import json
import os
import tempfile
import shutil
import openpyxl

from django.conf import settings
from django.contrib.auth.models import User
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase, Client, override_settings
from django.urls import reverse

from apps.core.models import UploadedFile, GeneratedReport
from apps.mode_custom.calc_engine import (
    normalize_custom_rules,
    distribute_to_cos,
    compute_student_co_from_questions,
)


def _build_custom_xlsx_bytes(rows, headers=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Marks"
    ws.append(headers or ["S.No", "Roll No", "Internal Marks", "External Marks"])
    for row in rows:
        ws.append(row)

    fd, tmp_path = tempfile.mkstemp(suffix=".xlsx")
    os.close(fd)
    try:
        wb.save(tmp_path)
        wb.close()
        with open(tmp_path, "rb") as f:
            return f.read()
    finally:
        if os.path.exists(tmp_path):
            os.remove(tmp_path)


class CustomCalcEngineTests(TestCase):
    def test_odd_split_and_non_divisible_max(self):
        rules = normalize_custom_rules({
            "internal_weight": 27,
            "external_weight": 73,
            "internal_max": 27,
            "external_max": 43,
            "l3_cutoff": 65,
            "l2_cutoff": 45,
        }, strict=True)

        self.assertEqual(rules["internal_weight"], 27)
        self.assertEqual(rules["external_weight"], 73)
        self.assertEqual(sum(rules["mid1_q_max"]), 27)
        self.assertEqual(sum(rules["mid2_q_max"]), 27)
        self.assertEqual(sum(rules["co_max_external"]), 43)

        m1_q = distribute_to_cos(27, rules["mid1_q_max"])
        m2_q = distribute_to_cos(27, rules["mid2_q_max"])
        see_q = distribute_to_cos(43, rules["co_max_external"])
        res = compute_student_co_from_questions(m1_q, m2_q, see_q, rules)
        self.assertEqual(res["ts"], [100, 100, 100, 100, 100])
        self.assertEqual(res["aw"], [3, 3, 3, 3, 3])

    def test_boundary_100_0_avoids_zero_division(self):
        rules = normalize_custom_rules({
            "internal_weight": 100,
            "external_weight": 0,
            "internal_max": 50,
            "external_max": 0,
        }, strict=True)
        m1_q = distribute_to_cos(40, rules["mid1_q_max"])
        m2_q = distribute_to_cos(40, rules["mid2_q_max"])
        see_q = distribute_to_cos(0, rules["co_max_external"])
        res = compute_student_co_from_questions(m1_q, m2_q, see_q, rules)
        self.assertEqual(res["ts"], [80, 80, 80, 80, 80])
        self.assertEqual(res["aw"], [3, 3, 3, 3, 3])

    def test_invalid_weight_sum_rejected(self):
        with self.assertRaises(ValueError):
            normalize_custom_rules({
                "internal_weight": 60,
                "external_weight": 30,
                "internal_max": 50,
                "external_max": 50,
            }, strict=True)

        with self.assertRaises(ValueError):
            normalize_custom_rules({
                "internal_weight": 80,
                "external_weight": 20,
                "internal_max": 50,
                "external_max": 50,
                "l3_cutoff": 40,
                "l2_cutoff": 50,
            }, strict=True)


class CustomWebWorkflowTests(TestCase):
    def setUp(self):
        self.tmp_media = tempfile.mkdtemp()
        self.client = Client()
        self.user = User.objects.create_user(username="custom_tester", password="Password123!")
        self.client.login(username="custom_tester", password="Password123!")

    def tearDown(self):
        shutil.rmtree(self.tmp_media, ignore_errors=True)

    def test_custom_page_renders(self):
        resp = self.client.get(reverse("custom_attainment"))
        self.assertEqual(resp.status_code, 200)
        html = resp.content.decode("utf-8")
        self.assertIn("splitRangeSlider", html)
        self.assertIn("customRulesJsonInput", html)
        self.assertIn("80–20", html)

    def test_invalid_post_weight_sum_blocks_report(self):
        xlsx_bytes = _build_custom_xlsx_bytes([[1, "25R11A0501", 40, 35]])
        upload = SimpleUploadedFile("custom_80_20.xlsx", xlsx_bytes, content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        rules_bad = json.dumps({
            "internal_weight": 70,
            "external_weight": 20,
            "internal_max": 50,
            "external_max": 50,
        })
        resp = self.client.post(reverse("custom_attainment"), {
            "attainment_type": "CUSTOM",
            "custom_rules_json": rules_bad,
            "course_name": "Invalid Split Test",
            "file": upload,
        })
        self.assertEqual(resp.status_code, 200)
        self.assertIn("must equal 100%", resp.content.decode("utf-8"))
        self.assertEqual(UploadedFile.objects.filter(attainment_type="CUSTOM").count(), 0)

    def test_80_20_institutional_57col_no_name_and_pdf(self):
        with override_settings(MEDIA_ROOT=self.tmp_media):
            xlsx_bytes = _build_custom_xlsx_bytes([
                [1, "25R11A0501", 45, 40],
                [2, "25R11A0502", 25, 25],
                [3, "25R11A0503", 15, 10],
                [4, "25R11A0504", "AB", 45],
            ])
            upload = SimpleUploadedFile(
                "input_80_20.xlsx",
                xlsx_bytes,
                content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            rules_json = json.dumps({
                "internal_weight": 80,
                "external_weight": 20,
                "internal_max": 50,
                "external_max": 50,
                "direct_weight": 80,
                "indirect_weight": 20,
                "l3_cutoff": 60,
                "l2_cutoff": 50,
            })

            self.client.post(reverse("custom_attainment"), {
                "attainment_type": "CUSTOM",
                "custom_rules_json": rules_json,
                "course_name": "Cloud Architecture",
                "course_code": "CS801",
                "file": upload,
            }, follow=True)

            up_file = UploadedFile.objects.get(attainment_type="CUSTOM")
            proc_resp = self.client.post(reverse("workflow_process", args=[up_file.id]), follow=True)
            self.assertEqual(proc_resp.status_code, 200)

            report = GeneratedReport.objects.get(uploaded_file=up_file)
            self.assertEqual(report.attainment_type, "CUSTOM")
            self.assertTrue(os.path.exists(report.file.path))

            # Inspect institutional 57-col layout (Student Name omitted cleanly)
            wb_f = openpyxl.load_workbook(report.file.path, data_only=False)
            s1_f = wb_f["1"]
            self.assertEqual(s1_f.max_column, 57)
            headers_r9 = [s1_f.cell(9, c).value for c in range(1, s1_f.max_column + 1)]
            self.assertNotIn("Student Name", headers_r9)
            self.assertIn("MID I", headers_r9)
            self.assertIn("MID II", headers_r9)
            self.assertIn("Average of Mids", headers_r9)
            self.assertIn("End Semester", headers_r9)
            self.assertEqual(s1_f["Q5"].value, "FORMULAS:")
            # CO1 TS formula on unnamed 57-col layout is AN (col 40) -> AP shifted -2 = AN
            self.assertEqual(s1_f["AN9"].value, "TS")
            self.assertEqual(s1_f["AO9"].value, "AW")
            self.assertTrue(str(s1_f["AN14"].value).startswith("=ROUND("))
            self.assertIn("*80", str(s1_f["AN14"].value))
            self.assertIn("*20", str(s1_f["AN14"].value))
            self.assertTrue(str(s1_f["AO14"].value).startswith("=IF("))
            wb_f.close()

            wb_v = openpyxl.load_workbook(report.file.path, data_only=True)
            s1_v = wb_v["1"]
            # Verify cached TS agrees exactly with CO1 MID (AL14) & CO1 SEE (AM14)
            co1_mid = s1_v["AL14"].value
            co1_see = s1_v["AM14"].value
            expected_ts1 = int(round((co1_mid / 20.0) * 80 + (co1_see / 10.0) * 20))
            self.assertEqual(s1_v["AN14"].value, expected_ts1)
            self.assertEqual(s1_v["AO14"].value, 3)
            # Student 4: AB internal = 0, external CO1 SEE (AM17) out of 10 -> 20% weight
            expected_ts4 = int(round((s1_v["AM17"].value / 10.0) * 20))
            self.assertEqual(s1_v["AN17"].value, expected_ts4)
            self.assertEqual(s1_v["AO17"].value, 1)
            wb_v.close()

            dl_xlsx = self.client.get(reverse("download_report", args=[report.id]))
            self.assertEqual(dl_xlsx.status_code, 200)
            dl_pdf = self.client.get(reverse("download_report_pdf", args=[report.id]))
            self.assertEqual(dl_pdf.status_code, 200)
            self.assertTrue(dl_pdf.content.startswith(b"%PDF-"))

    def test_100_0_with_student_names_58col_layout(self):
        with override_settings(MEDIA_ROOT=self.tmp_media):
            xlsx_bytes = _build_custom_xlsx_bytes(
                [
                    [1, "25R11A0501", "Alice", 40, 0],
                    [2, "25R11A0502", "Bob", 26, 0],
                ],
                headers=["S.No", "Roll No", "Student Name", "Internal Marks", "External Marks"],
            )
            upload = SimpleUploadedFile(
                "input_100_0.xlsx",
                xlsx_bytes,
                content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )
            rules_json = json.dumps({
                "internal_weight": 100,
                "external_weight": 0,
                "internal_max": 50,
                "external_max": 0,
            })
            self.client.post(reverse("custom_attainment"), {
                "attainment_type": "CUSTOM",
                "custom_rules_json": rules_json,
                "course_name": "Internal Capstone",
                "file": upload,
            }, follow=True)

            up_file = UploadedFile.objects.get(attainment_type="CUSTOM")
            self.client.post(reverse("workflow_process", args=[up_file.id]), follow=True)
            report = GeneratedReport.objects.get(uploaded_file=up_file)

            wb_f = openpyxl.load_workbook(report.file.path, data_only=False)
            s1_f = wb_f["1"]
            self.assertEqual(s1_f.cell(9, 3).value, "Student Name")
            self.assertEqual(s1_f.max_column, 58)
            # With Student Name present (58 cols), CO1 TS is at AP - 1 = AO
            self.assertEqual(s1_f["AO9"].value, "TS")
            self.assertIn("*100", str(s1_f["AO14"].value))
            self.assertNotIn("/0", str(s1_f["AO14"].value))
            wb_f.close()

    def test_real_70_30_input_book_with_custom_30_70_and_auto_max(self):
        """
        Verifies real Input-Book1(Pro-C).xlsx (240 students, MID I/II=50, SEE=70)
        generates the full 57-col sheet accurately without truncating raw marks
        even if configured max was set lower than sheet Row 5 max hints.
        """
        sample_path = os.path.join(settings.BASE_DIR, "apps", "mode_70_30", "Input-Book1(Pro-C).xlsx")
        if not os.path.exists(sample_path):
            self.skipTest("Input-Book1(Pro-C).xlsx fixture missing")

        with override_settings(MEDIA_ROOT=self.tmp_media):
            with open(sample_path, "rb") as f:
                upload = SimpleUploadedFile(
                    "Input-Book1(Pro-C).xlsx",
                    f.read(),
                    content_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            rules_json = json.dumps({
                "internal_weight": 30,
                "external_weight": 70,
                "internal_max": 30,  # deliberately lower than sheet Row 5 (50) to verify auto-detection
                "external_max": 70,
            })
            self.client.post(reverse("custom_attainment"), {
                "attainment_type": "CUSTOM",
                "custom_rules_json": rules_json,
                "course_name": "Data Structures",
                "course_code": "A0509",
                "file": upload,
            }, follow=True)

            up_file = UploadedFile.objects.get(attainment_type="CUSTOM")
            self.client.post(reverse("workflow_process", args=[up_file.id]), follow=True)
            report = GeneratedReport.objects.get(uploaded_file=up_file)

            self.assertEqual(report.course_config.total_students, 240)
            self.assertEqual(report.course_config.custom_rules["internal_max"], 50)
            self.assertEqual(report.course_config.custom_rules["external_max"], 70)

            wb_f = openpyxl.load_workbook(report.file.path, data_only=False)
            s1_f = wb_f["1"]
            self.assertEqual(s1_f.max_column, 57)
            # First student 20J41A0501: MID I = 48, MID II = 45, SEE = 55
            self.assertEqual(s1_f["C14"].value, 48)
            self.assertEqual(s1_f["D14"].value, 45)
            self.assertEqual(s1_f["E14"].value, "=AVERAGE(C14,D14)")
            self.assertEqual(s1_f["G14"].value, 55)
            wb_f.close()
