import os
import re
from django.test import TestCase, Client
from django.urls import reverse
from django.contrib.auth.models import User

class UploadFormCleanDefaultsTest(TestCase):
    def setUp(self):
        self.client = Client()
        self.user = User.objects.create_user(
            username='prof_test',
            email='prof@test.com',
            password='TestPassword123'
        )
        self.client.login(username='prof_test', password='TestPassword123')

    def test_all_attainment_modes_have_empty_header_textboxes(self):
        """Verifies all text inputs in Course Details & Header section are completely empty."""
        tested_fields = [
            'course_name',
            'course_code',
            'academic_year',
            'regulation',
            'year_semester',
            'faculty_name',
            'department',
            'college_name',
        ]
        
        for mode in ['70_30', '60_40', '50_50', 'LAB']:
            res = self.client.get(reverse('workflow_upload', args=[mode]))
            self.assertEqual(res.status_code, 200)
            html = res.content.decode('utf-8')
            
            for field in tested_fields:
                pattern = rf'<input[^>]+name="{field}"[^>]*>'
                matches = re.findall(pattern, html)
                self.assertTrue(len(matches) > 0, f"Field {field} not found in mode {mode}")
                for inp_tag in matches:
                    val_match = re.search(r'value="([^"]*)"', inp_tag)
                    val = val_match.group(1) if val_match else ''
                    self.assertEqual(
                        val, '',
                        f"Mode {mode} field {field} was not empty! Found: '{val}' in tag: {inp_tag}"
                    )
                    # Verify placeholder exists
                    self.assertIn('placeholder=', inp_tag, f"Mode {mode} field {field} missing placeholder!")

    def test_course_end_survey_formulas_are_prefilled(self):
        """Verifies Course End Survey (Indirect Attainment) formula fields are pre-populated with respective formulas across all modes."""
        for mode in ['70_30', '60_40', '50_50']:
            res = self.client.get(reverse('workflow_upload', args=[mode]))
            self.assertEqual(res.status_code, 200)
            html = res.content.decode('utf-8')
            self.assertIn('Course End Survey (Indirect Attainment)', html, f"Mode {mode} missing formulas section heading")
            self.assertIn('((48/52)*3+(4/52)*2)', html, f"Mode {mode} missing CO1 formula")
            self.assertIn('((44/52)*3+(6/52)*2+(2/52)*1)', html, f"Mode {mode} missing CO2 formula")
            self.assertIn('((40/52)*3+(8/52)*2+(4/52))', html, f"Mode {mode} missing CO3 formula")
            self.assertIn('((46/52)*3+(4/52)*2+(2/52))', html, f"Mode {mode} missing CO4 formula")
            self.assertIn('((42/52)*3+(7/52)*2+(3/52))', html, f"Mode {mode} missing CO5 formula")

        # Test LAB formulas
        res_lab = self.client.get(reverse('workflow_upload', args=['LAB']))
        self.assertEqual(res_lab.status_code, 200)
        html_lab = res_lab.content.decode('utf-8')
        self.assertIn('Course End Survey (Indirect Attainment)', html_lab, "LAB mode missing formulas section heading")
        self.assertIn('((46/50)*3+(4/50)*2)', html_lab)
        self.assertIn('((45/50)*3+(5/50)*2+(0/52)*1)', html_lab)
        self.assertIn('((42/50)*3+(8/50)*2+(0/52))', html_lab)
        self.assertIn('((46/50)*3+(2/50)*2+(2/50))', html_lab)
        self.assertIn('((42/50)*3+(5/50)*2+(3/50))', html_lab)
