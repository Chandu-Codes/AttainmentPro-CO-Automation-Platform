import re
from django import forms
from django.contrib.auth.models import User
from apps.core.models import CourseConfig, ATTAINMENT_TYPES


class SignUpForm(forms.Form):
    full_name = forms.CharField(
        max_length=100,
        required=True,
        widget=forms.TextInput(attrs={
            'class': 'form-control',
            'placeholder': 'e.g. Dr. John Doe',
            'id': 'signupFullName'
        })
    )
    email = forms.EmailField(
        required=True,
        widget=forms.EmailInput(attrs={
            'class': 'form-control',
            'placeholder': 'name@institution.edu',
            'id': 'signupEmail'
        })
    )
    department = forms.CharField(
        max_length=150,
        required=False,
        widget=forms.TextInput(attrs={
            'class': 'form-control',
            'placeholder': 'Department of Computer Science & Engineering',
            'id': 'signupDepartment'
        })
    )
    role = forms.ChoiceField(
        choices=[
            ('Faculty', 'Faculty / Professor'),
            ('HOD', 'Head of Department (HOD)'),
            ('Coordinator', 'Accreditation / OBE Coordinator'),
            ('Administrator', 'Institutional Administrator'),
        ],
        required=False,
        widget=forms.Select(attrs={
            'class': 'form-select',
            'id': 'signupRole'
        })
    )
    password = forms.CharField(
        required=True,
        widget=forms.PasswordInput(attrs={
            'class': 'form-control',
            'placeholder': 'Minimum 8 characters with letters & numbers',
            'id': 'signupPassword'
        })
    )
    confirm_password = forms.CharField(
        required=True,
        widget=forms.PasswordInput(attrs={
            'class': 'form-control',
            'placeholder': 'Confirm your password',
            'id': 'signupConfirmPassword'
        })
    )

    def clean_full_name(self):
        name = self.cleaned_data.get('full_name', '').strip()
        if len(name) < 2:
            raise forms.ValidationError("Full Name must be at least 2 characters.")
        return name

    def clean_email(self):
        email = self.cleaned_data.get('email', '').strip().lower()
        if User.objects.filter(email__iexact=email).exists():
            raise forms.ValidationError("An account with this email address already exists.")
        return email

    def clean_password(self):
        password = self.cleaned_data.get('password', '')
        if len(password) < 8:
            raise forms.ValidationError("Password must be at least 8 characters long.")
        if not re.search(r'[A-Z]', password):
            raise forms.ValidationError("Password must contain at least one uppercase letter.")
        if not re.search(r'[a-z]', password):
            raise forms.ValidationError("Password must contain at least one lowercase letter.")
        if not re.search(r'\d', password):
            raise forms.ValidationError("Password must contain at least one number.")
        return password

    def clean(self):
        cleaned_data = super().clean()
        password = cleaned_data.get('password')
        confirm_password = cleaned_data.get('confirm_password')

        if password and confirm_password and password != confirm_password:
            self.add_error('confirm_password', "Passwords do not match. Please verify your password.")
        return cleaned_data


class LoginForm(forms.Form):
    username_or_email = forms.CharField(
        max_length=150,
        required=True,
        widget=forms.TextInput(attrs={
            'class': 'form-control',
            'placeholder': 'Enter your email or username',
            'id': 'loginEmail',
            'autocomplete': 'username'
        })
    )
    password = forms.CharField(
        required=True,
        widget=forms.PasswordInput(attrs={
            'class': 'form-control',
            'placeholder': 'Enter your password',
            'id': 'loginPassword',
            'autocomplete': 'current-password'
        })
    )
    remember_me = forms.BooleanField(
        required=False,
        widget=forms.CheckboxInput(attrs={'class': 'form-check-input'})
    )


class ModeSelectionForm(forms.Form):
    attainment_type = forms.ChoiceField(
        choices=ATTAINMENT_TYPES,
        widget=forms.RadioSelect(attrs={'class': 'mode-radio-input'})
    )


class UploadWorkflowForm(forms.ModelForm):
    file = forms.FileField(
        widget=forms.FileInput(attrs={
            'class': 'form-control-file d-none',
            'id': 'excelFileInput',
            'accept': '.xlsx'
        })
    )
    co_po_mapping_json = forms.CharField(
        required=False,
        widget=forms.HiddenInput(attrs={'id': 'coPoMappingJsonInput'})
    )
    custom_rules_json = forms.CharField(
        required=False,
        widget=forms.HiddenInput(attrs={'id': 'customRulesJsonInput'})
    )

    class Meta:
        model = CourseConfig
        fields = [
            'attainment_type',
            'course_name',
            'course_code',
            'academic_year',
            'regulation',
            'year_semester',
            'department',
            'college_name',
            'faculty_name',
            # 60-40 survey fields
            'survey_co1',
            'survey_co2',
            'survey_co3',
            'survey_co4',
            'survey_co5',
            # Lab metadata
            'year_admitted',
            'class_name',
        ]
        widgets = {
            'attainment_type': forms.HiddenInput(),
            'course_name': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. Data Structures / AC Machines'}),
            'course_code': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. A0509 / C0211'}),
            'academic_year': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. 2025-2026'}),
            'regulation': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. MR22 / MR25 Regulations'}),
            'year_semester': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. III Year & I Sem'}),
            'department': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. Department of Computer Science and Engineering'}),
            'college_name': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. Engineering College / University Name'}),
            'faculty_name': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. Faculty In-Charge / Dr. Name'}),
            'survey_co1': forms.TextInput(attrs={'class': 'form-control font-monospace', 'placeholder': 'e.g. ((48/52)*3+(4/52)*2)'}),
            'survey_co2': forms.TextInput(attrs={'class': 'form-control font-monospace', 'placeholder': 'e.g. ((44/52)*3+(6/52)*2+(2/52)*1)'}),
            'survey_co3': forms.TextInput(attrs={'class': 'form-control font-monospace', 'placeholder': 'e.g. ((40/52)*3+(8/52)*2+(4/52))'}),
            'survey_co4': forms.TextInput(attrs={'class': 'form-control font-monospace', 'placeholder': 'e.g. ((46/52)*3+(4/52)*2+(2/52))'}),
            'survey_co5': forms.TextInput(attrs={'class': 'form-control font-monospace', 'placeholder': 'e.g. ((42/52)*3+(7/52)*2+(3/52))'}),
            'year_admitted': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. 2025 - 2026'}),
            'class_name': forms.TextInput(attrs={'class': 'form-control', 'placeholder': 'e.g. III YEAR / V SEM'}),
        }

    def __init__(self, *args, **kwargs):
        super().__init__(*args, **kwargs)
        # Only course details header textboxes should start completely blank
        course_metadata_fields = [
            'course_name', 'course_code', 'academic_year', 'regulation',
            'year_semester', 'department', 'college_name', 'faculty_name',
        ]
        for field_name in self.fields:
            self.fields[field_name].required = False

        if not self.is_bound:
            for field_name in course_metadata_fields:
                if field_name in self.fields:
                    self.fields[field_name].initial = ''

    def clean_file(self):
        uploaded_file = self.cleaned_data.get('file')
        if not uploaded_file:
            raise forms.ValidationError("Please select an Excel file to upload.")
        name = uploaded_file.name.lower()
        if name.endswith('.xls'):
            raise forms.ValidationError("Legacy binary '.xls' format is not supported directly. Please Save As '.xlsx' in Excel and upload again.")
        if not name.endswith('.xlsx'):
            raise forms.ValidationError("Only Microsoft Excel (.xlsx) files are supported.")
        return uploaded_file
