import os
import uuid
from django.contrib.auth.models import User
from django.db import models
from django.db.models.signals import post_delete
from django.dispatch import receiver

ATTAINMENT_TYPES = (
    ('70_30', '70-30 Attainment'),
    ('60_40', '60-40 Attainment'),
    ('50_50', '50-50 Attainment'),
    ('LAB', 'Lab Attainment'),
    ('CUSTOM', 'Custom Dynamic Attainment'),
)

def get_default_70_30_po_mapping():
    return {
        "CO1": {"PO-1": 2, "PO-2": 3, "PO-3": 2, "PO-4": None, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": None, "PSO-1": 2, "PSO-2": 3, "PSO-3": None},
        "CO2": {"PO-1": 2, "PO-2": 2, "PO-3": 3, "PO-4": None, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": None, "PSO-1": 3, "PSO-2": 2, "PSO-3": None},
        "CO3": {"PO-1": None, "PO-2": 2, "PO-3": 2, "PO-4": None, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": None, "PSO-1": None, "PSO-2": 2, "PSO-3": 1},
        "CO4": {"PO-1": None, "PO-2": 2, "PO-3": 3, "PO-4": None, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": None, "PSO-1": 2, "PSO-2": 3, "PSO-3": None},
        "CO5": {"PO-1": 2, "PO-2": 3, "PO-3": 3, "PO-4": None, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": None, "PSO-1": 2, "PSO-2": 3, "PSO-3": None},
    }

def get_default_60_40_po_mapping():
    return {
        'CO1': {'PO1': 3, 'PO2': 3, 'PO3': 3, 'PO4': 3, 'PO12': 3, 'PSO1': 1, 'PSO3': 1},
        'CO2': {'PO1': 3, 'PO2': 3, 'PO3': 3, 'PO4': 3, 'PO12': 3, 'PSO1': 1, 'PSO3': 1},
        'CO3': {'PO1': 3, 'PO2': 3, 'PO3': 3, 'PO4': 3, 'PO12': 3, 'PSO1': 1, 'PSO3': 1},
        'CO4': {'PO1': 3, 'PO2': 3, 'PO3': 3, 'PO4': 3, 'PO12': 3, 'PSO1': 1, 'PSO3': 1},
        'CO5': {'PO1': 3, 'PO2': 3, 'PO3': 3, 'PO4': 3, 'PO12': 3, 'PSO1': 1, 'PSO3': 1},
    }

def get_default_50_50_po_mapping():
    return {
        "CO1": {"PO-1": 2, "PO-2": 1, "PO-3": 2, "PO-4": 1, "PO-5": 1, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 3, "PSO-1": 2, "PSO-2": 1, "PSO-3": 1},
        "CO2": {"PO-1": 1, "PO-2": 1, "PO-3": 1, "PO-4": 1, "PO-5": 1, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 2, "PSO-1": 2, "PSO-2": 2, "PSO-3": 1},
        "CO3": {"PO-1": 1, "PO-2": 2, "PO-3": 2, "PO-4": 1, "PO-5": 1, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 2, "PSO-1": 2, "PSO-2": 2, "PSO-3": 1},
        "CO4": {"PO-1": 2, "PO-2": 2, "PO-3": 2, "PO-4": 1, "PO-5": 1, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 3, "PSO-1": 2, "PSO-2": 2, "PSO-3": 1},
        "CO5": {"PO-1": 2, "PO-2": 2, "PO-3": 1, "PO-4": 1, "PO-5": 1, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 3, "PSO-1": 2, "PSO-2": 1, "PSO-3": 1},
    }

def get_default_lab_po_mapping():
    return {
        "CO1": {"PO-1": 3.0, "PO-2": 3.0, "PO-3": 3.0, "PO-4": 3.0, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 3.0, "PSO-1": 1.0, "PSO-2": None, "PSO-3": 1.0},
        "CO2": {"PO-1": 3.0, "PO-2": 3.0, "PO-3": 3.0, "PO-4": 3.0, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 3.0, "PSO-1": 1.0, "PSO-2": None, "PSO-3": 1.0},
        "CO3": {"PO-1": 3.0, "PO-2": 3.0, "PO-3": 3.0, "PO-4": 3.0, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 3.0, "PSO-1": 1.0, "PSO-2": None, "PSO-3": 1.0},
        "CO4": {"PO-1": 3.0, "PO-2": 3.0, "PO-3": 3.0, "PO-4": 3.0, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 3.0, "PSO-1": 1.0, "PSO-2": None, "PSO-3": None},
        "CO5": {"PO-1": 3.0, "PO-2": 3.0, "PO-3": 3.0, "PO-4": 3.0, "PO-5": None, "PO-6": None, "PO-7": None, "PO-8": None, "PO-9": None, "PO-10": None, "PO-11": None, "PO-12": 3.0, "PSO-1": 1.0, "PSO-2": None, "PSO-3": 1.0},
    }

def get_default_lab_survey_inputs():
    return {
        "CO1": "((46/50)*3+(4/50)*2)",
        "CO2": "((45/50)*3+(5/50)*2+(0/52)*1)",
        "CO3": "((42/50)*3+(8/50)*2+(0/52))",
        "CO4": "((46/50)*3+(2/50)*2+(2/50))",
        "CO5": "((42/50)*3+(5/50)*2+(3/50))"
    }

class UserProfile(models.Model):
    ROLE_CHOICES = (
        ('Faculty', 'Faculty / Professor'),
        ('HOD', 'Head of Department (HOD)'),
        ('Coordinator', 'Accreditation / OBE Coordinator'),
        ('Administrator', 'Institutional Administrator'),
    )
    user = models.OneToOneField(User, on_delete=models.CASCADE, related_name='profile')
    department = models.CharField(max_length=150, default='', blank=True)
    role = models.CharField(max_length=40, choices=ROLE_CHOICES, default='Faculty')
    target_threshold = models.FloatField(default=2.0)
    default_college = models.CharField(max_length=250, default='MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)', blank=True)

    def __str__(self):
        return f"{self.user.username} ({self.role})"


class CourseConfig(models.Model):
    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    created_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL, related_name='course_configs')
    attainment_type = models.CharField(max_length=20, choices=ATTAINMENT_TYPES, default='70_30')
    course_name = models.CharField(max_length=200, default='', blank=True)
    course_code = models.CharField(max_length=50, default='', blank=True)
    academic_year = models.CharField(max_length=50, default='', blank=True)
    regulation = models.CharField(max_length=50, default='', blank=True)
    year_semester = models.CharField(max_length=100, default='', blank=True)
    department = models.CharField(max_length=250, default='', blank=True)
    college_name = models.CharField(max_length=250, default='', blank=True)
    college_address = models.CharField(max_length=300, default='', blank=True)
    faculty_name = models.CharField(max_length=200, default='', blank=True)
    total_students = models.IntegerField(default=0)

    # 60-40 specific Course End Survey formulas
    survey_co1 = models.CharField(max_length=150, default='((48/52)*3+(4/52)*2)', blank=True)
    survey_co2 = models.CharField(max_length=150, default='((44/52)*3+(6/52)*2+(2/52)*1)', blank=True)
    survey_co3 = models.CharField(max_length=150, default='((40/52)*3+(8/52)*2+(4/52))', blank=True)
    survey_co4 = models.CharField(max_length=150, default='((46/52)*3+(4/52)*2+(2/52))', blank=True)
    survey_co5 = models.CharField(max_length=150, default='((42/52)*3+(7/52)*2+(3/52))', blank=True)

    # Lab specific metadata
    year_admitted = models.CharField(max_length=50, default='2025  -  2026', blank=True)
    class_name = models.CharField(max_length=100, default='III YEAR /V SEM', blank=True)
    survey_inputs = models.JSONField(default=get_default_lab_survey_inputs, blank=True)

    # Dynamic CO-PO/PSO mapping & Custom 1-100 rules
    co_po_mapping = models.JSONField(default=dict, blank=True)
    custom_rules = models.JSONField(default=dict, blank=True)

    @property
    def po_mapping(self):
        return self.co_po_mapping

    @po_mapping.setter
    def po_mapping(self, val):
        self.co_po_mapping = val

    created_at = models.DateTimeField(auto_now_add=True)
    updated_at = models.DateTimeField(auto_now=True)

    def save(self, *args, **kwargs):
        if not self.co_po_mapping:
            if self.attainment_type == '70_30':
                self.co_po_mapping = get_default_70_30_po_mapping()
            elif self.attainment_type == '60_40':
                self.co_po_mapping = get_default_60_40_po_mapping()
            elif self.attainment_type == '50_50':
                self.co_po_mapping = get_default_50_50_po_mapping()
            elif self.attainment_type == 'LAB':
                self.co_po_mapping = get_default_lab_po_mapping()
            elif self.attainment_type == 'CUSTOM':
                self.co_po_mapping = get_default_70_30_po_mapping()
        super().save(*args, **kwargs)

    def __str__(self):
        return f"[{self.get_attainment_type_display()}] {self.course_code} - {self.course_name} ({self.academic_year})"


class UploadedFile(models.Model):
    STATUS_CHOICES = (
        ('uploaded', 'Uploaded'),
        ('processing', 'Processing'),
        ('completed', 'Completed'),
        ('failed', 'Failed'),
    )

    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    created_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL, related_name='uploaded_files')
    attainment_type = models.CharField(max_length=20, choices=ATTAINMENT_TYPES, default='70_30')
    file = models.FileField(upload_to='uploads/')
    original_filename = models.CharField(max_length=255)
    course_config = models.ForeignKey(CourseConfig, on_delete=models.CASCADE, related_name='uploads')
    status = models.CharField(max_length=20, choices=STATUS_CHOICES, default='uploaded')
    student_count = models.IntegerField(default=0)
    error_message = models.TextField(blank=True, default='')
    uploaded_at = models.DateTimeField(auto_now_add=True)

    def __str__(self):
        return f"{self.original_filename} [{self.get_attainment_type_display()}] - {self.status}"


def sanitize_filename(name: str) -> str:
    """Sanitize a string to be safely used as a filename across Windows/Linux/macOS."""
    if not name:
        return ""
    cleaned = str(name).strip()
    if cleaned.lower().endswith('.xlsx'):
        cleaned = cleaned[:-5]
    elif cleaned.lower().endswith('.xls'):
        cleaned = cleaned[:-4]
    # Replace illegal filename characters: \ / : * ? " < > | ;
    import re
    cleaned = re.sub(r'[\\/*?:"<>|;]', ' ', cleaned)
    cleaned = re.sub(r'[\r\n\t]+', ' ', cleaned)
    cleaned = re.sub(r'\s+', ' ', cleaned).strip('. ')
    return cleaned


class GeneratedReport(models.Model):
    id = models.UUIDField(primary_key=True, default=uuid.uuid4, editable=False)
    created_by = models.ForeignKey(User, null=True, blank=True, on_delete=models.SET_NULL, related_name='generated_reports')
    attainment_type = models.CharField(max_length=20, choices=ATTAINMENT_TYPES, default='70_30')
    uploaded_file = models.OneToOneField(UploadedFile, on_delete=models.CASCADE, related_name='report')
    course_config = models.ForeignKey(CourseConfig, on_delete=models.CASCADE, related_name='reports')
    file = models.FileField(upload_to='reports/')
    filename = models.CharField(max_length=255)
    created_at = models.DateTimeField(auto_now_add=True)

    # Metrics snapshot
    co_attainments = models.JSONField(default=dict, blank=True)
    po_attainments = models.JSONField(default=dict, blank=True)
    ml_insights = models.JSONField(default=dict, blank=True)
    ai_insights = models.JSONField(default=dict, blank=True)
    report_blob = models.BinaryField(null=True, blank=True)

    def save(self, *args, **kwargs):
        # Cache generated .xlsx bytes in DB so downloads survive ephemeral container restarts
        if self.file:
            try:
                file_path = self.file.path
                if os.path.exists(file_path):
                    with open(file_path, 'rb') as fh:
                        self.report_blob = fh.read()
            except Exception:
                pass
        super().save(*args, **kwargs)

    @property
    def clean_download_name(self):
        config = self.course_config
        subject = ""
        if config and config.course_name:
            subject = sanitize_filename(config.course_name)
        if not subject and config and config.course_code:
            subject = sanitize_filename(config.course_code)
        if not subject:
            subject = "CO_PO_Attainment"
        return f"{subject}.xlsx"

    def __str__(self):
        return f"Report: {self.filename} ({self.created_at.strftime('%Y-%m-%d %H:%M')})"


def _delete_field_file(field):
    if field:
        try:
            path = field.path
            if path and os.path.isfile(path):
                os.remove(path)
        except Exception:
            pass


@receiver(post_delete, sender=UploadedFile)
def cleanup_uploaded_file_on_delete(sender, instance, **kwargs):
    _delete_field_file(instance.file)


@receiver(post_delete, sender=GeneratedReport)
def cleanup_generated_report_on_delete(sender, instance, **kwargs):
    _delete_field_file(instance.file)
