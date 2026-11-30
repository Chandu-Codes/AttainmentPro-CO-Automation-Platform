import os
from django.test import TestCase, Client
from django.urls import reverse
from django.contrib.auth.models import User
from apps.web.views import MODE_INFO


class ModeSwitchingNavigationTests(TestCase):
    """
    Validates mode selection and switching across all attainment methodologies:
    - 70-30 Theory Course
    - 60-40 Theory + Survey
    - 50-50 MR25 Autonomous
    - LAB Attainment
    Ensures 1-click navigation, switch mode dropdowns, and form accessibility.
    """

    def setUp(self):
        self.client = Client()
        self.user = User.objects.create_user(
            username='faculty_user',
            email='faculty@institution.edu',
            password='Password123'
        )
        self.client.login(username='faculty_user', password='Password123')

    def test_select_mode_page_has_direct_links_for_all_modes(self):
        """Verifies select-mode renders direct clickable links to all 4 attainment modes."""
        response = self.client.get(reverse('select_mode'))
        self.assertEqual(response.status_code, 200)

        content = response.content.decode('utf-8')
        for mode_code in ['70_30', '60_40', '50_50', 'LAB']:
            expected_url = reverse('workflow_upload', args=[mode_code])
            self.assertIn(expected_url, content, f"Missing direct link for mode {mode_code}")
            self.assertIn(f'id="cardMode{mode_code.replace("_", "") if "_" in mode_code else mode_code.capitalize()}"', content)

    def test_workflow_upload_has_switch_mode_button_navigating_to_select_mode(self):
        """Verifies workflow_upload has a single direct switch mode button navigating to select_mode without dropdown menu."""
        for current_mode in ['70_30', '60_40', '50_50', 'LAB']:
            response = self.client.get(reverse('workflow_upload', args=[current_mode]))
            self.assertEqual(response.status_code, 200)

            content = response.content.decode('utf-8')
            self.assertIn('Switch Mode', content)
            self.assertIn(f'href="{reverse("select_mode")}"', content)
            # Ensure dropdown menu for switch mode is removed
            self.assertNotIn('switchModeDropdown', content)
            self.assertIn('id="btnSwitchMode"', content)

    def test_end_to_end_mode_switching_flow(self):
        """
        Simulates the user journey:
        1. User selects 60-40 mode on select-mode -> loads /upload/60_40/
        2. User clicks 'Switch Mode' button -> navigates directly to /select-mode/
        3. User selects 50-50 mode card -> loads /upload/50_50/
        4. User clicks 'Switch Mode' button -> navigates back to /select-mode/
        5. User selects 70-30 mode card -> loads /upload/70_30/
        6. User clicks 'Switch Mode' button -> navigates back to /select-mode/
        7. User selects LAB mode card -> loads /upload/LAB/
        """
        # 1. Start at select_mode
        res1 = self.client.get(reverse('select_mode'))
        self.assertEqual(res1.status_code, 200)

        # 2. Navigate to 60-40 upload
        res2 = self.client.get(reverse('workflow_upload', args=['60_40']))
        self.assertEqual(res2.status_code, 200)
        self.assertIn('60-40 Attainment', res2.content.decode('utf-8'))
        self.assertIn(f'href="{reverse("select_mode")}"', res2.content.decode('utf-8'))

        # 3. User clicks 'Switch Mode' button -> back to select_mode
        res3 = self.client.get(reverse('select_mode'))
        self.assertEqual(res3.status_code, 200)

        # 4. User clicks 50-50 card on select_mode
        res4 = self.client.get(reverse('workflow_upload', args=['50_50']))
        self.assertEqual(res4.status_code, 200)
        self.assertIn('50-50 Attainment', res4.content.decode('utf-8'))
        self.assertIn('MR25 Regulations', res4.content.decode('utf-8'))

        # 5. User clicks 'Switch Mode' -> back to select_mode
        res5 = self.client.get(reverse('select_mode'))
        self.assertEqual(res5.status_code, 200)

        # 6. User clicks 70-30 card
        res6 = self.client.get(reverse('workflow_upload', args=['70_30']))
        self.assertEqual(res6.status_code, 200)
        self.assertIn('70-30 Attainment', res6.content.decode('utf-8'))

        # 7. User clicks 'Switch Mode' -> back to select_mode
        res7 = self.client.get(reverse('select_mode'))
        self.assertEqual(res7.status_code, 200)

        # 8. User clicks LAB card
        res8 = self.client.get(reverse('workflow_upload', args=['LAB']))
        self.assertEqual(res8.status_code, 200)
        self.assertIn('Lab Attainment', res8.content.decode('utf-8'))
