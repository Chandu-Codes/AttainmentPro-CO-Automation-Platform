import os
import shutil
import tempfile
from django.contrib.auth.models import User
from django.test import TestCase, override_settings
from django.urls import reverse
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport


class RenderReadinessAndPersistenceTests(TestCase):
    def setUp(self):
        self.user = User.objects.create_user(
            username='render_tester',
            email='render_tester@example.com',
            password='StrongPassword123!'
        )
        self.temp_media = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.temp_media, ignore_errors=True)

    def test_healthz_endpoint_returns_ok_without_login(self):
        resp = self.client.get(reverse('health_check'))
        self.assertEqual(resp.status_code, 200)
        self.assertEqual(resp.json(), {'status': 'ok', 'service': 'attainmentpro'})

    def test_download_report_survives_ephemeral_disk_loss_via_db_blob(self):
        with override_settings(MEDIA_ROOT=self.temp_media):
            reports_dir = os.path.join(self.temp_media, 'reports')
            os.makedirs(reports_dir, exist_ok=True)
            sample_bytes = b'PK\x03\x04dummy_xlsx_workbook_content_123456'
            disk_path = os.path.join(reports_dir, 'demo_report.xlsx')
            with open(disk_path, 'wb') as fh:
                fh.write(sample_bytes)

            cfg = CourseConfig.objects.create(
                attainment_type='50_50',
                course_name='Data Structures',
                course_code='A0509'
            )
            up = UploadedFile.objects.create(
                attainment_type='50_50',
                file='uploads/demo.xlsx',
                original_filename='demo.xlsx',
                course_config=cfg,
                status='completed'
            )
            report = GeneratedReport.objects.create(
                attainment_type='50_50',
                uploaded_file=up,
                course_config=cfg,
                file='reports/demo_report.xlsx',
                filename='Data Structures.xlsx',
            )

            self.assertEqual(bytes(report.report_blob), sample_bytes)

            # Simulate Render Free ephemeral disk wipe
            os.remove(disk_path)
            self.assertFalse(os.path.exists(disk_path))

            self.client.force_login(self.user)
            resp = self.client.get(reverse('download_report', kwargs={'report_id': report.id}))
            self.assertEqual(resp.status_code, 200)
            body = b''.join(resp.streaming_content)
            self.assertEqual(body, sample_bytes)
