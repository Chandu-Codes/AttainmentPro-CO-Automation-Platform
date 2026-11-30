from django.test import TestCase, Client
from django.urls import reverse

class PasswordVisibilityToggleTest(TestCase):
    def setUp(self):
        self.client = Client()

    def test_login_page_has_password_eye_toggle(self):
        """Verifies login page contains password input with eye icon toggle button."""
        res = self.client.get(reverse('login'))
        self.assertEqual(res.status_code, 200)
        html = res.content.decode('utf-8')
        
        # Check input inside password-input-group
        self.assertIn('password-input-group', html)
        self.assertIn('password-toggle-btn', html)
        self.assertIn('fa-regular fa-eye', html)
        self.assertIn('loginPassword', html)
        # Check native Edge reveal button is suppressed to prevent duplicate eye icons
        self.assertIn('::-ms-reveal', html)

    def test_signup_page_has_password_eye_toggle(self):
        """Verifies signup page contains eye icon toggle button for both password and confirm password."""
        res = self.client.get(reverse('signup'))
        self.assertEqual(res.status_code, 200)
        html = res.content.decode('utf-8')

        # Check both password fields have toggle buttons
        self.assertIn('password-input-group', html)
        self.assertIn('password-toggle-btn', html)
        self.assertIn('signupPassword', html)
        self.assertIn('signupConfirmPassword', html)
        
        # Should have at least 2 toggle buttons on signup page
        self.assertGreaterEqual(html.count('password-toggle-btn'), 2)
        self.assertGreaterEqual(html.count('fa-regular fa-eye'), 2)
        # Check native Edge reveal button is suppressed to prevent duplicate eye icons
        self.assertIn('::-ms-reveal', html)
