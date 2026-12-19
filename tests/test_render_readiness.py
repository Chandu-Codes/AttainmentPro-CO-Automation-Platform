import json
import os
import shutil
import tempfile
from django.contrib.auth.models import User
from django.core.files.uploadedfile import SimpleUploadedFile
from django.test import TestCase, override_settings
from django.urls import reverse
from apps.core.excel_utils import safe_eval_math
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport, UserProfile
from apps.ml_engine.risk_predictor import predict_student_risk


class RenderReadinessAndSecurityTests(TestCase):
    def setUp(self):
        self.user = User.objects.create_user(
            username='render_tester',
            email='render_tester@example.com',
            password='StrongPassword123!'
        )
        self.other_user = User.objects.create_user(
            username='other_faculty',
            email='other@example.com',
            password='StrongPassword123!'
        )
        self.temp_media = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.temp_media, ignore_errors=True)

    def test_healthz_endpoint_returns_ok_without_login(self):
        resp = self.client.get(reverse('health_check'))
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.json(), {'status': 'ok', 'service': 'attainmentpro'})

    def test_safe_eval_math_blocks_power_dos_and_allows_arithmetic(self):
        self.assertAlmostEqual(safe_eval_math("((48/52)*3+(4/52)*2)"), (48 / 52) * 3 + (4 / 52) * 2, places=6)
        self.assertEqual(safe_eval_math("9**9999999"), 0.0)
        self.assertEqual(safe_eval_math("__import__('os').system('echo hi')"), 0.0)

    def test_signup_persists_department_and_role_profile(self):
        resp = self.client.post(reverse('signup'), {
            'full_name': 'Dr. Anita Rao',
            'email': 'anita.rao@mrec.ac.in',
            'department': 'Computer Science',
            'role': 'HOD',
            'password': 'StrongPassword123',
            'confirm_password': 'StrongPassword123',
        })
        self.assertEqual(resp.status_code, 302)
        u = User.objects.get(email='anita.rao@mrec.ac.in')
        self.assertEqual(u.profile.department, 'Computer Science')
        self.assertEqual(u.profile.role, 'HOD')

    def test_download_report_survives_ephemeral_disk_loss_via_db_blob_and_pdf_export(self):
        with override_settings(MEDIA_ROOT=self.temp_media):
            reports_dir = os.path.join(self.temp_media, 'reports')
            os.makedirs(reports_dir, exist_ok=True)
            sample_bytes = b'PK\x03\x04dummy_xlsx_workbook_content_123456'
            disk_path = os.path.join(reports_dir, 'demo_report.xlsx')
            with open(disk_path, 'wb') as fh:
                fh.write(sample_bytes)

            cfg = CourseConfig.objects.create(
                created_by=self.user,
                attainment_type='50_50',
                course_name='Data Structures',
                course_code='A0509',
                total_students=120,
            )
            up = UploadedFile.objects.create(
                created_by=self.user,
                attainment_type='50_50',
                file='uploads/demo.xlsx',
                original_filename='demo.xlsx',
                course_config=cfg,
                status='completed'
            )
            report = GeneratedReport.objects.create(
                created_by=self.user,
                attainment_type='50_50',
                uploaded_file=up,
                course_config=cfg,
                file='reports/demo_report.xlsx',
                filename='Data Structures.xlsx',
                co_attainments={'CO1': 2.5, 'CO2': 1.8, 'CO3': 2.1, 'CO4': 2.4, 'CO5': 2.2},
                po_attainments={'PO-1': 2.2, 'PSO-1': 2.3},
            )

            self.assertEqual(bytes(report.report_blob), sample_bytes)

            # Simulate Render Free ephemeral disk wipe
            os.remove(disk_path)
            self.assertFalse(os.path.exists(disk_path))

            # Owner can download via DB blob and PDF summary
            self.client.force_login(self.user)
            resp = self.client.get(reverse('download_report', kwargs={'report_id': report.id}))
            self.assertEqual(resp.status_code, 200)
            self.assertEqual(b''.join(resp.streaming_content), sample_bytes)

            pdf_resp = self.client.get(reverse('download_report_pdf', kwargs={'report_id': report.id}))
            self.assertEqual(pdf_resp.status_code, 200)
            self.assertTrue(pdf_resp.content.startswith(b'%PDF-1.4'))

            # Results page shows both Attained and Target Not Met badges dynamically
            res_page = self.client.get(reverse('workflow_results', kwargs={'report_id': report.id}))
            self.assertEqual(res_page.status_code, 200)
            self.assertContains(res_page, 'Attained')
            self.assertContains(res_page, 'Target Not Met')

            # Unrelated faculty member is blocked (IDOR isolation)
            self.client.force_login(self.other_user)
            blocked = self.client.get(reverse('download_report', kwargs={'report_id': report.id}))
            self.assertEqual(blocked.status_code, 404)

            # Owner can delete report cleanly
            self.client.force_login(self.user)
            del_resp = self.client.post(reverse('delete_report', kwargs={'report_id': report.id}))
            self.assertEqual(del_resp.status_code, 302)
            self.assertFalse(GeneratedReport.objects.filter(id=report.id).exists())

    def test_70_30_risk_predictor_normalizes_high_scorers_accurately(self):
        # Top student scoring 45/50 MID and 63/70 SEE => TS = (45/50)*30 + (63/70)*70 = 27 + 63 = 90% => Low Risk
        res = predict_student_risk(
            [{'hall_ticket_no': 'HT001', 'mid1': 45, 'mid2': 45, 'see': 63}],
            mode='70_30'
        )
        self.assertEqual(res['summary']['low_risk'], 1)
        self.assertEqual(res['summary']['high_risk'], 0)

    def test_legacy_xls_upload_rejected_cleanly(self):
        self.client.force_login(self.user)
        fake_xls = SimpleUploadedFile('legacy.xls', b'\xd0\xcf\x11\xe0dummy', content_type='application/vnd.ms-excel')
        resp = self.client.post(reverse('workflow_upload', args=['70_30']), {'file': fake_xls})
        self.assertEqual(resp.status_code, 200)
        self.assertContains(resp, 'Save As')

    def test_update_settings_and_custom_co_po_mapping_submission(self):
        with override_settings(MEDIA_ROOT=self.temp_media):
            self.client.force_login(self.user)
            s_resp = self.client.post(reverse('update_settings'), {
                'target_threshold': '2.4',
                'default_college': 'CUSTOM INSTITUTE',
                'department': 'AI & DS',
            })
            self.assertEqual(s_resp.status_code, 302)
            self.user.profile.refresh_from_db()
            self.assertEqual(self.user.profile.target_threshold, 2.4)
            self.assertEqual(self.user.profile.default_college, 'CUSTOM INSTITUTE')

            custom_map = {'CO1': {'PO-1': 3, 'PO-2': 1}}
            xlsx_path = os.path.join(os.path.dirname(__file__), 'fixtures', 'Input-Book_70_30.xlsx')
            with open(xlsx_path, 'rb') as fh:
                up = SimpleUploadedFile('Input-Book_70_30.xlsx', fh.read(), content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            u_resp = self.client.post(reverse('workflow_upload', args=['70_30']), {
                'file': up,
                'course_name': 'Compiler Design',
                'co_po_mapping_json': json.dumps(custom_map),
            })
            self.assertEqual(u_resp.status_code, 302)
            cfg = CourseConfig.objects.filter(course_name='Compiler Design').latest('created_at')
            self.assertEqual(cfg.created_by, self.user)
            self.assertEqual(cfg.co_po_mapping['CO1']['PO-1'], 3)
