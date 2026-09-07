import os
import shutil
from django.test import TestCase, Client
from django.urls import reverse
from django.contrib.auth.models import User
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport


class UnifiedWorkflowIntegrationTests(TestCase):
    def setUp(self):
        self.client = Client()
        # Create a test user for protected endpoint testing
        self.password = "StrongPassword123"
        self.user = User.objects.create_user(
            username="testfaculty",
            email="testfaculty@institution.edu",
            password=self.password,
            first_name="Test",
            last_name="Faculty"
        )
        # Authenticate client by default for internal app tests
        self.client.login(username="testfaculty", password=self.password)

    # --------------------------------------------------------------------------
    # Landing Page & Public Access Tests
    # --------------------------------------------------------------------------
    def test_landing_page_public(self):
        # Even unauthenticated users should see the landing page
        unauth_client = Client()
        response = unauth_client.get(reverse('landing'))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "From marks to")
        self.assertContains(response, "meaningful outcomes")
        self.assertContains(response, "Solutions")
        self.assertContains(response, "How It Works")
        self.assertContains(response, "Features")

    def test_unauthenticated_protected_routes_redirect(self):
        unauth_client = Client()
        # Direct access to dashboard should redirect to login
        res_dash = unauth_client.get(reverse('dashboard'))
        self.assertEqual(res_dash.status_code, 302)
        self.assertIn('/login/', res_dash.url)

        # Direct access to select_mode should redirect to login
        res_mode = unauth_client.get(reverse('select_mode'))
        self.assertEqual(res_mode.status_code, 302)
        self.assertIn('/login/', res_mode.url)

        # Direct access to upload should redirect to login
        res_upload = unauth_client.get(reverse('workflow_upload', args=['70_30']))
        self.assertEqual(res_upload.status_code, 302)
        self.assertIn('/login/', res_upload.url)

    # --------------------------------------------------------------------------
    # Authentication (Signup, Login, Logout) Tests
    # --------------------------------------------------------------------------
    def test_signup_validation_and_creation(self):
        unauth_client = Client()

        # 1. Weak password rejected
        res_weak = unauth_client.post(reverse('signup'), {
            'full_name': 'New Professor',
            'email': 'newprof@college.edu',
            'password': 'weak',
            'confirm_password': 'weak',
        })
        self.assertEqual(res_weak.status_code, 200)
        self.assertFalse(User.objects.filter(email='newprof@college.edu').exists())

        # 2. Password mismatch rejected
        res_mismatch = unauth_client.post(reverse('signup'), {
            'full_name': 'New Professor',
            'email': 'newprof@college.edu',
            'password': 'SecurePass123',
            'confirm_password': 'DifferentPass123',
        })
        self.assertEqual(res_mismatch.status_code, 200)
        self.assertFalse(User.objects.filter(email='newprof@college.edu').exists())

        # 3. Valid signup succeeds and redirects to dashboard
        res_valid = unauth_client.post(reverse('signup'), {
            'full_name': 'New Professor',
            'email': 'newprof@college.edu',
            'department': 'Computer Science',
            'role': 'Faculty',
            'password': 'ValidPassword123',
            'confirm_password': 'ValidPassword123',
        })
        self.assertEqual(res_valid.status_code, 302)
        self.assertIn(reverse('dashboard'), res_valid.url)
        self.assertTrue(User.objects.filter(email='newprof@college.edu').exists())

    def test_login_and_logout_flow(self):
        unauth_client = Client()

        # 1. Invalid login
        res_invalid = unauth_client.post(reverse('login'), {
            'username_or_email': 'testfaculty@institution.edu',
            'password': 'WrongPassword999',
        })
        self.assertEqual(res_invalid.status_code, 200)
        self.assertContains(res_invalid, "Incorrect email/username or password")

        # 2. Valid login with 'next' redirect
        target_url = reverse('workflow_upload', args=['60_40'])
        res_valid = unauth_client.post(f"{reverse('login')}?next={target_url}", {
            'username_or_email': 'testfaculty@institution.edu',
            'password': self.password,
        })
        self.assertEqual(res_valid.status_code, 302)
        self.assertEqual(res_valid.url, target_url)

        # 3. Logout invalidates session
        res_logout = unauth_client.get(reverse('logout'))
        self.assertEqual(res_logout.status_code, 302)
        self.assertEqual(res_logout.url, reverse('landing'))

    def test_auth_api_endpoints(self):
        unauth_client = Client()
        res_unauth = unauth_client.get(reverse('api_me'))
        self.assertEqual(res_unauth.status_code, 401)

        res_auth = self.client.get(reverse('api_me'))
        self.assertEqual(res_auth.status_code, 200)
        data = res_auth.json()
        self.assertTrue(data.get('authenticated'))
        self.assertEqual(data.get('user', {}).get('username'), 'testfaculty')

    # --------------------------------------------------------------------------
    # Attainment Workflow & Calculation Tests (Authenticated)
    # --------------------------------------------------------------------------
    def test_dashboard_view(self):
        response = self.client.get(reverse('dashboard'))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "AttainSync")
        self.assertContains(response, "70-30 Attainment")
        self.assertContains(response, "60-40 Attainment")
        self.assertContains(response, "Lab Attainment")

    def test_select_mode_view(self):
        response = self.client.get(reverse('select_mode'))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Select Attainment Type")
        self.assertContains(response, "70–30")
        self.assertContains(response, "60–40")
        self.assertContains(response, "LAB")

    def test_workflow_upload_renders_per_mode(self):
        # 70-30
        res_70_30 = self.client.get(reverse('workflow_upload', args=['70_30']))
        self.assertEqual(res_70_30.status_code, 200)
        self.assertContains(res_70_30, "70-30 Attainment")

        # 60-40
        res_60_40 = self.client.get(reverse('workflow_upload', args=['60_40']))
        self.assertEqual(res_60_40.status_code, 200)
        self.assertContains(res_60_40, "60-40 Attainment")
        self.assertContains(res_60_40, "Course End Survey")

        # Lab
        res_lab = self.client.get(reverse('workflow_upload', args=['LAB']))
        self.assertEqual(res_lab.status_code, 200)
        self.assertContains(res_lab, "Lab Attainment")
        self.assertContains(res_lab, "Year Admitted")

    def test_reports_list_view(self):
        response = self.client.get(reverse('reports_list'))
        self.assertEqual(response.status_code, 200)
        self.assertContains(response, "Generated Reports")

    def test_subject_name_download_and_sanitization(self):
        # 1. Config with standard course/subject name
        config = CourseConfig.objects.create(
            course_name="Machine Learning & Deep Learning",
            course_code="CS401",
            attainment_type="70_30"
        )
        up_file = UploadedFile.objects.create(
            original_filename="input.xlsx",
            course_config=config,
            attainment_type="70_30"
        )
        report = GeneratedReport.objects.create(
            uploaded_file=up_file,
            course_config=config,
            attainment_type="70_30",
            filename="Machine Learning & Deep Learning.xlsx"
        )
        self.assertEqual(report.clean_download_name, "Machine Learning & Deep Learning.xlsx")

        # 2. Config with invalid filename characters (slashes, colons, quotes)
        config_messy = CourseConfig.objects.create(
            course_name='Compiler Design / Principles: "Theory & Practice"',
            course_code="CS502",
            attainment_type="60_40"
        )
        report.course_config = config_messy
        self.assertEqual(report.clean_download_name, "Compiler Design Principles Theory & Practice.xlsx")

        # 3. Fallback to course code if course name is blank
        config_empty_name = CourseConfig.objects.create(
            course_name="",
            course_code="IT304",
            attainment_type="LAB"
        )
        report.course_config = config_empty_name
        self.assertEqual(report.clean_download_name, "IT304.xlsx")
