import os
import io
import json
import logging
from django.shortcuts import render, redirect, get_object_or_404
from django.http import FileResponse, HttpResponse, Http404, JsonResponse
from django.contrib import messages
from django.contrib.auth import login, logout, authenticate
from django.contrib.auth.models import User
from django.contrib.auth.decorators import login_required
from django.views.decorators.http import require_POST, require_http_methods
from django.views.decorators.csrf import csrf_exempt
from django.utils.http import url_has_allowed_host_and_scheme
from django.db.models import Q, Sum

from apps.core.models import (
    CourseConfig, UploadedFile, GeneratedReport, UserProfile, ATTAINMENT_TYPES,
    get_default_70_30_po_mapping, get_default_60_40_po_mapping,
    get_default_50_50_po_mapping, get_default_lab_po_mapping, sanitize_filename,
)
from apps.core.pdf_utils import build_report_summary_pdf
from apps.web.forms import UploadWorkflowForm, SignUpForm, LoginForm
from apps.mode_70_30.report_generator import generate_70_30_report
from apps.mode_60_40.report_generator import generate_60_40_report
from apps.mode_lab.report_generator import generate_lab_report
from apps.mode_50_50.report_generator import generate_50_50_report
from apps.mode_custom.report_generator import generate_custom_report
from apps.mode_custom.calc_engine import normalize_custom_rules

logger = logging.getLogger(__name__)


def _get_user_profile(user):
    if not user or not user.is_authenticated:
        return None
    profile, _ = UserProfile.objects.get_or_create(user=user)
    return profile


def _can_view_all_reports(user):
    if user.is_superuser or user.is_staff:
        return True
    prof = _get_user_profile(user)
    return bool(prof and prof.role in ('Coordinator', 'Administrator'))


def _accessible_reports_qs(user):
    qs = GeneratedReport.objects.select_related('course_config', 'uploaded_file')
    if _can_view_all_reports(user):
        return qs
    return qs.filter(Q(created_by=user) | Q(created_by__isnull=True))


def _get_authorized_report(user, report_id):
    report = get_object_or_404(GeneratedReport.objects.select_related('course_config', 'uploaded_file'), id=report_id)
    if report.created_by and report.created_by != user and not _can_view_all_reports(user):
        raise Http404("Report not found.")
    return report


def _default_po_mapping_for_mode(attainment_type):
    if attainment_type == '60_40':
        return get_default_60_40_po_mapping()
    if attainment_type == '50_50':
        return get_default_50_50_po_mapping()
    if attainment_type == 'LAB':
        return get_default_lab_po_mapping()
    return get_default_70_30_po_mapping()

MODE_INFO = {
    '70_30': {
        'code': '70_30',
        'title': '70-30 Attainment',
        'badge': 'Theory Course (70:30)',
        'badge_class': 'mode-7030',
        'description': 'Calculate CO and PO attainment using the 70-30 methodology (70% External Semester Exam + 30% Continuous Internal Evaluation).',
        'formula_badge': 'TS = (MID/20)*30 + (SEE/14)*70',
        'icon': 'fa-solid fa-chart-pie',
        'color': '#1a73e8',
        'default_course': 'Data Structures',
        'default_code': 'A0509',
        'default_dept': 'Department of Computer Science and Engineering',
        'default_reg': 'MR20 Regulations',
        'default_ay': '2021-2022',
        'default_sem': 'II Year & I Sem',
        'columns_required': [
            'Roll No / Hall Ticket.No',
            'INT / Internal Marks (Max: 30 or 50)  [or MID I (50) & MID II (50)]',
            'EXT / External Marks (Max: 70)  [or End Semester / SEE (70)]',
            'S. No (Optional — auto-assigned)',
            'Student Name (Optional — included in output only if provided)',
        ],
        'sample_filename': 'Input-Book1(Pro-C).xlsx',
    },
    '60_40': {
        'code': '60_40',
        'title': '60-40 Attainment',
        'badge': 'Theory Course (60:40 + Survey)',
        'badge_class': 'mode-6040',
        'description': 'Calculate CO and PO attainment using the 60-40 methodology (60% External SEE + 40% Internal CIE) combined with 80:20 Direct & Indirect Survey attainment.',
        'formula_badge': 'TS = (MID/15)*40 + (SEE/12)*60 | Final = 0.8*Direct + 0.2*Survey',
        'icon': 'fa-solid fa-calculator',
        'color': '#059669',
        'default_course': 'AC Machines',
        'default_code': 'C0211',
        'default_dept': 'Department of Electrical and Electronics Engineering',
        'default_reg': 'MR22 Regulations',
        'default_ay': '2025-26',
        'default_sem': 'III & V',
        'columns_required': [
            'Roll No / Hall Ticket.No',
            'INT / Internal Marks (Max: 40)  [or MID I (35), MID II (35), PPT (05 - Optional)]',
            'EXT / External Marks (Max: 60)  [or End Semester / SEE (60)]',
            'S. No (Optional — auto-assigned)',
            'Student Name (Optional — included in output only if provided)',
        ],
        'sample_filename': 'Input-Book1 -(60-40).xlsx',
    },
    '50_50': {
        'code': '50_50',
        'title': '50-50 Attainment',
        'badge': 'MR25 Regulations (50:50)',
        'badge_class': 'mode-5050',
        'description': 'Calculate CO and PO attainment using the 50-50 methodology under MR25 Regulations (50 Marks CIE from MID + PPT & 50 Marks SEE).',
        'formula_badge': 'TS = ROUND((MID/16)*40 + (PPT/2)*10 + (SEE/10)*50, 0)',
        'icon': 'fa-solid fa-graduation-cap',
        'color': '#0284c7',
        'default_course': 'Linear Algebra and Calculus',
        'default_code': 'A1101',
        'default_dept': 'Department of Mathematics / Humanities & Sciences',
        'default_reg': 'MR25 Regulations',
        'default_ay': '2025-2026',
        'default_sem': 'I Year & I Sem',
        'columns_required': [
            'Roll No / Hall Ticket No',
            'INT / Internal Marks (Max: 50)  [or MID I (40), MID II (40), PPT (10)]',
            'EXT / External Marks (Max: 50)  [or End Semester / SEE (50)]',
            'S.No (Optional — auto-assigned)',
            'Student Name (Optional — included in output only if provided)',
        ],
        'sample_filename': 'Input book (50-50).xlsx',
    },
    'LAB': {
        'code': 'LAB',
        'title': 'Lab Attainment',
        'badge': 'Laboratory Practical',
        'badge_class': 'mode-lab',
        'description': 'Calculate laboratory CO/PO attainment using continuous internal assessment (Viva, Day-to-Day, Internal Exam, Lab Project) and End Semester Lab Exam.',
        'formula_badge': 'Total = Int(40) + EndSem(60) | Rubric: ≥80 (L3), ≥60 (L2), <60 (L1)',
        'icon': 'fa-solid fa-flask-vial',
        'color': '#7c3aed',
        'default_course': 'AC Machines Lab',
        'default_code': 'C0213',
        'default_dept': 'Department of Electrical and Electronics Engineering',
        'default_reg': 'MR22',
        'default_ay': '2025-2026',
        'default_sem': 'III YEAR / V SEM',
        'columns_required': [
            'Roll No / Hall Ticket No / Reg. No.',
            'INT / Internal Marks (Max: 40)  [or Viva (10), Day-to-Day (10), Int (10), Lab Project (10)]',
            'EXT / External Marks (Max: 60)  [or End Sem (60)]',
            'Sl. No. (Optional — auto-assigned)',
            'Student Name / Name (Optional — included in output only if provided)',
        ],
        'sample_filename': 'Input-Book LAB.xlsx',
    },
    'CUSTOM': {
        'code': 'CUSTOM',
        'title': 'Custom Dynamic Attainment (1-100%)',
        'badge': 'Flexible Dynamic Split (1-100%)',
        'badge_class': 'mode-custom',
        'description': 'Configure any Internal / External percentage split from 1 to 100%, custom raw max marks, Direct:Indirect survey ratio, and CO cutoff levels.',
        'formula_badge': 'TS = ROUND((Int_CO/Int_Max)*W_int + (Ext_CO/Ext_Max)*W_ext, 0)',
        'icon': 'fa-solid fa-sliders',
        'color': '#d97706',
        'default_course': 'Custom OBE Course',
        'default_code': 'C101',
        'default_dept': 'Department of Computer Science and Engineering',
        'default_reg': 'Custom OBE Regulation',
        'default_ay': '2025-2026',
        'default_sem': 'I Year & II Sem',
        'columns_required': [
            'Roll No / Hall Ticket No',
            'INT / Internal Marks (configured Raw MID/INT Max)  [or MID I & MID II]',
            'EXT / External Marks (configured Raw SEE/EXT Max)  [or End Semester / SEE]',
            'S.No (Optional — auto-assigned)',
            'Student Name (Optional — included in output only if provided)',
        ],
        'sample_filename': 'Input book (50-50).xlsx',
    },
}


# ==============================================================================
# Public Landing Page View
# ==============================================================================

def landing(request):
    """
    Public Interactive Landing Page (Application Root /)
    Google-inspired educational SaaS showcase with product features, workflows, and CTA.
    """
    total_reports = GeneratedReport.objects.count()
    context = {
        'total_reports': total_reports,
        'mode_info': MODE_INFO,
    }
    return render(request, 'landing.html', context)


# ==============================================================================
# Authentication Views (Signup, Login, Logout)
# ==============================================================================

def signup_view(request):
    """
    Public Signup Page.
    Validates user credentials, creates User account with hashed password, and establishes session.
    """
    if request.user.is_authenticated:
        return redirect('dashboard')

    next_url = request.GET.get('next', request.POST.get('next', ''))

    if request.method == 'POST':
        form = SignUpForm(request.POST)
        if form.is_valid():
            full_name = form.cleaned_data['full_name']
            email = form.cleaned_data['email']
            password = form.cleaned_data['password']

            # Parse first and last names
            name_parts = full_name.split(' ', 1)
            first_name = name_parts[0]
            last_name = name_parts[1] if len(name_parts) > 1 else ''

            # Generate unique username from email
            base_username = email.split('@')[0]
            username = base_username
            counter = 1
            while User.objects.filter(username=username).exists():
                username = f"{base_username}{counter}"
                counter += 1

            # Create User (hashes password via PBKDF2 SHA-256)
            user = User.objects.create_user(
                username=username,
                email=email,
                password=password,
                first_name=first_name,
                last_name=last_name
            )
            UserProfile.objects.create(
                user=user,
                department=(form.cleaned_data.get('department') or '').strip(),
                role=form.cleaned_data.get('role') or 'Faculty',
            )

            # Authenticate and establish session
            login(request, user)
            messages.success(request, f"Welcome to AttainmentPro, {first_name}! Your account is ready.")

            if next_url and url_has_allowed_host_and_scheme(next_url, allowed_hosts={request.get_host()}):
                return redirect(next_url)
            return redirect('dashboard')
        else:
            for field, err_list in form.errors.items():
                for err in err_list:
                    messages.error(request, err)
    else:
        form = SignUpForm()

    return render(request, 'signup.html', {'form': form, 'next': next_url})


def login_view(request):
    """
    Public Login Page.
    Authenticates by email or username, preserves `next` parameter, and logs user in.
    """
    if request.user.is_authenticated:
        return redirect('dashboard')

    next_url = request.GET.get('next', request.POST.get('next', ''))

    if request.method == 'POST':
        form = LoginForm(request.POST)
        if form.is_valid():
            ident = form.cleaned_data['username_or_email'].strip()
            password = form.cleaned_data['password']
            remember_me = form.cleaned_data.get('remember_me', False)

            # Support login with either email or username
            user_obj = None
            if '@' in ident:
                user_obj = User.objects.filter(email__iexact=ident).first()
                if user_obj:
                    username_to_auth = user_obj.username
                else:
                    username_to_auth = ident
            else:
                username_to_auth = ident

            user = authenticate(request, username=username_to_auth, password=password)

            if user is not None:
                if user.is_active:
                    login(request, user)
                    if not remember_me:
                        # Session expires when browser closes
                        request.session.set_expiry(0)
                    else:
                        # 2 weeks session
                        request.session.set_expiry(1209600)

                    messages.success(request, f"Welcome back, {user.first_name or user.username}!")

                    if next_url and url_has_allowed_host_and_scheme(next_url, allowed_hosts={request.get_host()}):
                        return redirect(next_url)
                    return redirect('dashboard')
                else:
                    messages.error(request, "This account is inactive. Please contact support.")
            else:
                messages.error(request, "Incorrect email/username or password. Please try again.")
        else:
            messages.error(request, "Please enter both your email/username and password.")
    else:
        form = LoginForm()

    return render(request, 'login.html', {'form': form, 'next': next_url})


def logout_view(request):
    """
    Logs out user, invalidates session, and redirects to public landing page.
    """
    logout(request)
    messages.info(request, "You have been logged out.")
    return redirect('landing')


# ==============================================================================
# REST API Endpoints for Authentication (JSON)
# ==============================================================================

@require_POST
def api_signup(request):
    """JSON API endpoint for user registration."""
    try:
        data = json.loads(request.body.decode('utf-8'))
    except Exception:
        return JsonResponse({'status': 'error', 'message': 'Invalid JSON body.'}, status=400)

    form = SignUpForm(data)
    if form.is_valid():
        full_name = form.cleaned_data['full_name']
        email = form.cleaned_data['email']
        password = form.cleaned_data['password']

        name_parts = full_name.split(' ', 1)
        first_name = name_parts[0]
        last_name = name_parts[1] if len(name_parts) > 1 else ''

        base_username = email.split('@')[0]
        username = base_username
        counter = 1
        while User.objects.filter(username=username).exists():
            username = f"{base_username}{counter}"
            counter += 1

        user = User.objects.create_user(
            username=username,
            email=email,
            password=password,
            first_name=first_name,
            last_name=last_name
        )
        UserProfile.objects.create(
            user=user,
            department=(form.cleaned_data.get('department') or '').strip(),
            role=form.cleaned_data.get('role') or 'Faculty',
        )
        login(request, user)
        return JsonResponse({
            'status': 'success',
            'message': 'Account created successfully.',
            'user': {
                'id': user.id,
                'username': user.username,
                'email': user.email,
                'name': user.get_full_name()
            }
        }, status=201)
    else:
        errors = {field: err[0] for field, err in form.errors.items()}
        return JsonResponse({'status': 'error', 'errors': errors}, status=400)


@require_POST
def api_login(request):
    """JSON API endpoint for user authentication."""
    try:
        data = json.loads(request.body.decode('utf-8'))
    except Exception:
        return JsonResponse({'status': 'error', 'message': 'Invalid JSON body.'}, status=400)

    ident = data.get('username_or_email', '').strip()
    password = data.get('password', '')

    if not ident or not password:
        return JsonResponse({'status': 'error', 'message': 'Email/username and password are required.'}, status=400)

    if '@' in ident:
        user_obj = User.objects.filter(email__iexact=ident).first()
        username_to_auth = user_obj.username if user_obj else ident
    else:
        username_to_auth = ident

    user = authenticate(request, username=username_to_auth, password=password)
    if user is not None and user.is_active:
        login(request, user)
        return JsonResponse({
            'status': 'success',
            'message': 'Login successful.',
            'user': {
                'id': user.id,
                'username': user.username,
                'email': user.email,
                'name': user.get_full_name()
            }
        })
    else:
        return JsonResponse({'status': 'error', 'message': 'Invalid credentials.'}, status=401)


@require_POST
def api_logout(request):
    """JSON API endpoint for logout."""
    logout(request)
    return JsonResponse({'status': 'success', 'message': 'Logged out successfully.'})


def api_me(request):
    """JSON API endpoint returning current authenticated user profile."""
    if not request.user.is_authenticated:
        return JsonResponse({'authenticated': False}, status=401)
    return JsonResponse({
        'authenticated': True,
        'user': {
            'id': request.user.id,
            'username': request.user.username,
            'email': request.user.email,
            'name': request.user.get_full_name()
        }
    })


# ==============================================================================
# Protected Application Workflow Views
# ==============================================================================

@login_required(login_url='login')
def dashboard(request):
    """Unified application dashboard (protected)."""
    scoped = _accessible_reports_qs(request.user)
    recent_reports = scoped.order_by('-created_at')[:8]
    total_reports = scoped.count()
    total_students_processed = scoped.aggregate(total=Sum('course_config__total_students'))['total'] or 0
    total_courses = scoped.values('course_config_id').distinct().count()
    reports_70_30 = scoped.filter(attainment_type='70_30').count()
    reports_60_40 = scoped.filter(attainment_type='60_40').count()
    reports_50_50 = scoped.filter(attainment_type='50_50').count()
    reports_lab = scoped.filter(attainment_type='LAB').count()

    context = {
        'recent_reports': recent_reports,
        'total_reports': total_reports,
        'total_students_processed': total_students_processed,
        'total_courses': total_courses,
        'reports_70_30': reports_70_30,
        'reports_60_40': reports_60_40,
        'reports_50_50': reports_50_50,
        'reports_lab': reports_lab,
        'mode_info': MODE_INFO,
        'user_profile': _get_user_profile(request.user),
    }
    return render(request, 'dashboard.html', context)


@login_required(login_url='login')
def select_mode(request):
    """First screen for user to select attainment methodology (protected)."""
    if request.method == 'POST':
        mode = request.POST.get('attainment_type')
        if mode in MODE_INFO:
            return redirect('workflow_upload', attainment_type=mode)
        messages.error(request, "Please select a valid attainment methodology.")

    return render(request, 'select_mode.html', {'modes': MODE_INFO})


@login_required(login_url='login')
def workflow_upload(request, attainment_type):
    """Dynamic upload workflow screen tailored to selected mode (protected)."""
    if attainment_type == 'CUSTOM':
        return redirect('custom_attainment')
    if attainment_type not in MODE_INFO:
        messages.warning(request, f"Unknown attainment mode '{attainment_type}'. Defaulting to 70-30.")
        return redirect('workflow_upload', attainment_type='70_30')

    mode = MODE_INFO[attainment_type]
    profile = _get_user_profile(request.user)

    if request.method == 'POST':
        form = UploadWorkflowForm(request.POST, request.FILES)
        if form.is_valid():
            uploaded_excel = form.cleaned_data['file']

            config = form.save(commit=False)
            config.created_by = request.user
            config.attainment_type = attainment_type

            # Use submitted custom metadata or fall back gracefully if left blank
            config.course_name = form.cleaned_data.get('course_name') or mode.get('default_course', 'Course')
            config.course_code = form.cleaned_data.get('course_code') or mode.get('default_code', '')
            config.academic_year = form.cleaned_data.get('academic_year') or mode.get('default_ay', '2025-2026')
            config.regulation = form.cleaned_data.get('regulation') or mode.get('default_reg', 'Regulations')
            config.year_semester = form.cleaned_data.get('year_semester') or mode.get('default_sem', '')
            config.department = form.cleaned_data.get('department') or (profile.department if profile and profile.department else mode.get('default_dept', ''))
            default_college_name = (
                'MALLA REDDY (MR) DEEMED TO BE UNIVERSITY'
                if attainment_type == '50_50'
                else (profile.default_college if profile and profile.default_college else 'MALLA REDDY ENGINEERING COLLEGE (AUTONOMOUS)')
            )
            config.college_name = form.cleaned_data.get('college_name') or default_college_name
            if not config.college_address:
                config.college_address = 'Maisammaguda, Dhulappally (via), Kompally (PO), Secunderabad -500100'
            config.faculty_name = form.cleaned_data.get('faculty_name') or (request.user.get_full_name() or 'Faculty In-Charge')

            # Parse interactive 5x15 CO-PO/PSO mapping matrix if customized in UI
            raw_mapping = (form.cleaned_data.get('co_po_mapping_json') or '').strip()
            if raw_mapping:
                try:
                    parsed_map = json.loads(raw_mapping)
                    if isinstance(parsed_map, dict) and any(k in parsed_map for k in ('CO1', 'CO2', 'CO3', 'CO4', 'CO5')):
                        config.co_po_mapping = parsed_map
                except Exception:
                    pass

            # Save survey formulas across all modes
            config.survey_co1 = form.cleaned_data.get('survey_co1') or (
                "((46/50)*3+(4/50)*2)" if attainment_type == 'LAB' else "((48/52)*3+(4/52)*2)"
            )
            config.survey_co2 = form.cleaned_data.get('survey_co2') or (
                "((45/50)*3+(5/50)*2+(0/52)*1)" if attainment_type == 'LAB' else "((44/52)*3+(6/52)*2+(2/52)*1)"
            )
            config.survey_co3 = form.cleaned_data.get('survey_co3') or (
                "((42/50)*3+(8/50)*2+(0/52))" if attainment_type == 'LAB' else "((40/52)*3+(8/52)*2+(4/52))"
            )
            config.survey_co4 = form.cleaned_data.get('survey_co4') or (
                "((46/50)*3+(2/50)*2+(2/50))" if attainment_type == 'LAB' else "((46/52)*3+(4/52)*2+(2/52))"
            )
            config.survey_co5 = form.cleaned_data.get('survey_co5') or (
                "((42/50)*3+(5/50)*2+(3/50))" if attainment_type == 'LAB' else "((42/52)*3+(7/52)*2+(3/52))"
            )

            if attainment_type == 'LAB':
                config.year_admitted = form.cleaned_data.get('year_admitted') or '2025  -  2026'
                config.class_name = form.cleaned_data.get('class_name') or 'III YEAR / V SEM'
                config.survey_inputs = {
                    'CO1': config.survey_co1,
                    'CO2': config.survey_co2,
                    'CO3': config.survey_co3,
                    'CO4': config.survey_co4,
                    'CO5': config.survey_co5,
                }
            config.save()

            up_file = UploadedFile.objects.create(
                created_by=request.user,
                attainment_type=attainment_type,
                file=uploaded_excel,
                original_filename=uploaded_excel.name,
                course_config=config,
                status='uploaded'
            )

            return redirect('workflow_process', upload_id=up_file.id)
        else:
            for field_errs in form.errors.values():
                for err in field_errs:
                    messages.error(request, err)
            if not form.errors:
                messages.error(request, "Please correct the errors in the form before submitting.")
    else:
        # Pre-populate attainment-specific Course End Survey formulas across all modes while keeping course header details blank
        initial_data = {'attainment_type': attainment_type}
        if attainment_type == 'LAB':
            initial_data['survey_co1'] = '((46/50)*3+(4/50)*2)'
            initial_data['survey_co2'] = '((45/50)*3+(5/50)*2+(0/52)*1)'
            initial_data['survey_co3'] = '((42/50)*3+(8/50)*2+(0/52))'
            initial_data['survey_co4'] = '((46/50)*3+(2/50)*2+(2/50))'
            initial_data['survey_co5'] = '((42/50)*3+(5/50)*2+(3/50))'
            initial_data['year_admitted'] = '2025  -  2026'
            initial_data['class_name'] = 'III YEAR / V SEM'
        else:
            # 70-30, 60-40, and 50-50 theory models
            initial_data['survey_co1'] = '((48/52)*3+(4/52)*2)'
            initial_data['survey_co2'] = '((44/52)*3+(6/52)*2+(2/52)*1)'
            initial_data['survey_co3'] = '((40/52)*3+(8/52)*2+(4/52))'
            initial_data['survey_co4'] = '((46/52)*3+(4/52)*2+(2/52))'
            initial_data['survey_co5'] = '((42/52)*3+(7/52)*2+(3/52))'

        form = UploadWorkflowForm(initial=initial_data)

    context = {
        'mode': mode,
        'form': form,
        'all_modes': MODE_INFO,
        'default_po_mapping_json': json.dumps(_default_po_mapping_for_mode(attainment_type)),
        'po_labels': ['PO-1', 'PO-2', 'PO-3', 'PO-4', 'PO-5', 'PO-6', 'PO-7', 'PO-8', 'PO-9', 'PO-10', 'PO-11', 'PO-12', 'PSO-1', 'PSO-2', 'PSO-3'],
        'user_profile': profile,
    }
    return render(request, 'workflow_upload.html', context)


@login_required(login_url='login')
def custom_attainment_view(request):
    """Dedicated Custom Dynamic Attainment (1-100%) configuration & upload page."""
    mode = MODE_INFO['CUSTOM']
    profile = _get_user_profile(request.user)
    default_rules = normalize_custom_rules(None)

    if request.method == 'POST':
        form = UploadWorkflowForm(request.POST, request.FILES)
        raw_rules_json = (request.POST.get('custom_rules_json') or '').strip()
        parsed_rules = None
        rules_error = None
        try:
            if raw_rules_json:
                parsed_rules = normalize_custom_rules(raw_rules_json, strict=True)
            else:
                # Support direct form POST fields as well as JSON payload
                parsed_rules = normalize_custom_rules({
                    'internal_weight': request.POST.get('internal_weight', 80),
                    'external_weight': request.POST.get('external_weight', 20),
                    'internal_max': request.POST.get('internal_max', 50),
                    'external_max': request.POST.get('external_max', 50),
                    'direct_weight': request.POST.get('direct_weight', 80),
                    'indirect_weight': request.POST.get('indirect_weight', 20),
                    'l3_cutoff': request.POST.get('l3_cutoff', 60),
                    'l2_cutoff': request.POST.get('l2_cutoff', 50),
                }, strict=True)
        except Exception as exc:
            rules_error = str(exc)

        if rules_error:
            messages.error(request, rules_error)
        elif form.is_valid():
            uploaded_excel = form.cleaned_data['file']
            config = form.save(commit=False)
            config.created_by = request.user
            config.attainment_type = 'CUSTOM'
            config.custom_rules = parsed_rules

            config.course_name = form.cleaned_data.get('course_name') or mode.get('default_course', 'Custom OBE Course')
            config.course_code = form.cleaned_data.get('course_code') or mode.get('default_code', 'C101')
            config.academic_year = form.cleaned_data.get('academic_year') or mode.get('default_ay', '2025-2026')
            config.regulation = form.cleaned_data.get('regulation') or f"{parsed_rules['internal_weight']}:{parsed_rules['external_weight']} Custom OBE"
            config.year_semester = form.cleaned_data.get('year_semester') or mode.get('default_sem', '')
            config.department = form.cleaned_data.get('department') or (profile.department if profile and profile.department else mode.get('default_dept', ''))
            config.college_name = form.cleaned_data.get('college_name') or (profile.default_college if profile and profile.default_college else 'MALLA REDDY (MR) DEEMED TO BE UNIVERSITY')
            if not config.college_address:
                config.college_address = 'Maisammaguda, Dhulappally (via), Kompally (PO), Secunderabad -500100'
            config.faculty_name = form.cleaned_data.get('faculty_name') or (request.user.get_full_name() or 'Faculty In-Charge')

            raw_mapping = (form.cleaned_data.get('co_po_mapping_json') or '').strip()
            if raw_mapping:
                try:
                    parsed_map = json.loads(raw_mapping)
                    if isinstance(parsed_map, dict) and any(k in parsed_map for k in ('CO1', 'CO2', 'CO3', 'CO4', 'CO5')):
                        config.co_po_mapping = parsed_map
                except Exception:
                    pass

            config.survey_co1 = form.cleaned_data.get('survey_co1') or "((48/52)*3+(4/52)*2)"
            config.survey_co2 = form.cleaned_data.get('survey_co2') or "((44/52)*3+(6/52)*2+(2/52)*1)"
            config.survey_co3 = form.cleaned_data.get('survey_co3') or "((40/52)*3+(8/52)*2+(4/52))"
            config.survey_co4 = form.cleaned_data.get('survey_co4') or "((46/52)*3+(4/52)*2+(2/52))"
            config.survey_co5 = form.cleaned_data.get('survey_co5') or "((42/52)*3+(7/52)*2+(3/52))"
            config.save()

            up_file = UploadedFile.objects.create(
                created_by=request.user,
                attainment_type='CUSTOM',
                file=uploaded_excel,
                original_filename=uploaded_excel.name,
                course_config=config,
                status='uploaded',
            )
            return redirect('workflow_process', upload_id=up_file.id)

        current_rules = parsed_rules or default_rules
    else:
        initial_data = {
            'attainment_type': 'CUSTOM',
            'survey_co1': '((48/52)*3+(4/52)*2)',
            'survey_co2': '((44/52)*3+(6/52)*2+(2/52)*1)',
            'survey_co3': '((40/52)*3+(8/52)*2+(4/52))',
            'survey_co4': '((46/52)*3+(4/52)*2+(2/52))',
            'survey_co5': '((42/52)*3+(7/52)*2+(3/52))',
        }
        form = UploadWorkflowForm(initial=initial_data)
        current_rules = default_rules

    context = {
        'mode': mode,
        'form': form,
        'rules': current_rules,
        'rules_json': json.dumps(current_rules),
        'default_po_mapping_json': json.dumps(get_default_70_30_po_mapping()),
        'po_labels': ['PO-1', 'PO-2', 'PO-3', 'PO-4', 'PO-5', 'PO-6', 'PO-7', 'PO-8', 'PO-9', 'PO-10', 'PO-11', 'PO-12', 'PSO-1', 'PSO-2', 'PSO-3'],
        'user_profile': profile,
    }
    return render(request, 'custom_attainment.html', context)


@login_required(login_url='login')
def workflow_process(request, upload_id):
    """Processing stage view running calculation engine (protected)."""
    up_file = get_object_or_404(UploadedFile, id=upload_id)
    if up_file.created_by and up_file.created_by != request.user and not _can_view_all_reports(request.user):
        raise Http404("Upload not found.")
    mode = MODE_INFO.get(up_file.attainment_type, MODE_INFO['70_30'])

    if up_file.status == 'completed' and hasattr(up_file, 'report'):
        return redirect('workflow_results', report_id=up_file.report.id)

    error_msg = None
    if request.method == 'POST' or request.GET.get('run') == '1':
        try:
            if up_file.attainment_type == '70_30':
                report = generate_70_30_report(up_file.course_config.id, up_file.id)
            elif up_file.attainment_type == '60_40':
                report = generate_60_40_report(up_file.course_config.id, up_file.id)
            elif up_file.attainment_type == '50_50':
                report = generate_50_50_report(up_file.course_config.id, up_file.id)
            elif up_file.attainment_type == 'LAB':
                report = generate_lab_report(up_file.course_config.id, up_file.id)
            elif up_file.attainment_type == 'CUSTOM':
                report = generate_custom_report(up_file.course_config.id, up_file.id)
            else:
                raise ValueError(f"Unsupported attainment type: {up_file.attainment_type}")

            return redirect('workflow_results', report_id=report.id)
        except Exception as e:
            logger.exception("Error executing calculation pipeline")
            up_file.status = 'failed'
            up_file.error_message = str(e)
            up_file.save(update_fields=['status', 'error_message'])
            error_msg = str(e)

    context = {
        'upload': up_file,
        'mode': mode,
        'error_msg': error_msg,
    }
    return render(request, 'workflow_process.html', context)


@login_required(login_url='login')
def workflow_results(request, report_id):
    """Results screen showing calculation outcomes, charts, ML insights, and AI CQI (protected)."""
    report = _get_authorized_report(request.user, report_id)
    config = report.course_config
    mode = dict(MODE_INFO.get(report.attainment_type, MODE_INFO['70_30']))
    if report.attainment_type == 'CUSTOM':
        r_rules = normalize_custom_rules(config.custom_rules)
        mode['title'] = f"{r_rules['internal_weight']}-{r_rules['external_weight']} Custom Attainment"
        mode['badge'] = f"Custom ({r_rules['internal_weight']}% Int : {r_rules['external_weight']}% Ext)"
        mode['formula_badge'] = f"TS = (Int/{r_rules['internal_max']})*{r_rules['internal_weight']} + (Ext/{r_rules['external_max']})*{r_rules['external_weight']} | L3>={r_rules['l3_cutoff']}%, L2>={r_rules['l2_cutoff']}%"
    profile = _get_user_profile(request.user)
    default_target = float(profile.target_threshold if profile else 2.0)

    co_data = report.co_attainments or {}
    co_labels = ['CO1', 'CO2', 'CO3', 'CO4', 'CO5']
    co_values = []

    for lbl in co_labels:
        val = 0.0
        if lbl in co_data:
            if isinstance(co_data[lbl], dict):
                val = float(co_data[lbl].get('avg_attainment', co_data[lbl].get('final', 0.0)))
            else:
                try:
                    val = float(co_data[lbl])
                except (ValueError, TypeError):
                    val = 0.0
        co_values.append(round(val, 2))

    po_data = report.po_attainments or {}

    # Ensure ML and AI insights are populated if absent
    if not report.ml_insights or not report.ai_insights:
        try:
            from apps.ml_engine.ml_service import generate_comprehensive_ml_insights
            from apps.ai_engine.cqi_generator import generate_cqi_action_plan

            students = []
            if report.uploaded_file and report.uploaded_file.file and os.path.exists(report.uploaded_file.file.path):
                file_path = report.uploaded_file.file.path
                if report.attainment_type == '70_30':
                    from apps.mode_70_30.excel_reader import parse_input_book
                    parsed = parse_input_book(file_path)
                    students = parsed.get('students', [])
                elif report.attainment_type == '60_40':
                    from apps.mode_60_40.excel_reader import read_input_file
                    students = read_input_file(file_path)
                elif report.attainment_type == '50_50':
                    from apps.mode_50_50.excel_reader import parse_input_book_50_50
                    parsed = parse_input_book_50_50(
                        file_path,
                        target_course_code=config.course_code,
                        target_course_name=config.course_name
                    )
                    students = parsed.get('students', [])
                elif report.attainment_type == 'LAB':
                    from apps.mode_lab.excel_reader import read_input_excel
                    students = read_input_excel(file_path)
                elif report.attainment_type == 'CUSTOM':
                    from apps.mode_custom.excel_reader import parse_input_book_custom
                    r_rules = normalize_custom_rules(config.custom_rules)
                    parsed = parse_input_book_custom(file_path, r_rules)
                    students = parsed.get('students', [])

            if not report.ml_insights:
                report.ml_insights = generate_comprehensive_ml_insights(students, mode=report.attainment_type, co_stats=co_data)
            if not report.ai_insights:
                report.ai_insights = generate_cqi_action_plan(
                    course_name=config.course_name,
                    course_code=config.course_code,
                    co_attainments=co_data,
                    po_attainments=po_data,
                    target_threshold=default_target,
                )
            report.save(update_fields=['ml_insights', 'ai_insights'])
        except Exception as e:
            logger.warning("Error generating ML/AI insights in workflow_results: %s", e)

    ml_insights = report.ml_insights or {}
    ai_insights = report.ai_insights or {}
    active_target = float(ai_insights.get('target_threshold') or default_target or 2.0)

    co_rows = [
        {
            'label': lbl,
            'score': val,
            'target': active_target,
            'attained': val >= active_target,
        }
        for lbl, val in zip(co_labels, co_values)
    ]

    context = {
        'report': report,
        'config': config,
        'mode': mode,
        'co_labels_json': json.dumps(co_labels),
        'co_values_json': json.dumps(co_values),
        'co_rows': co_rows,
        'active_target': active_target,
        'po_data': po_data,
        'co_data': co_data,
        'ml_insights': ml_insights,
        'ai_insights': ai_insights,
        'clustering_json': json.dumps(ml_insights.get('clustering', {})),
        'risk_json': json.dumps(ml_insights.get('risk_analysis', {})),
        'user_profile': profile,
    }
    return render(request, 'workflow_results.html', context)


@login_required(login_url='login')
def download_report(request, report_id, filename=None):
    """Download the generated Excel report (protected), with DB blob fallback."""
    report = _get_authorized_report(request.user, report_id)
    download_name = report.clean_download_name
    if not download_name.lower().endswith('.xlsx'):
        download_name += '.xlsx'

    xlsx_content_type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'

    file_handle = None
    if report.file:
        try:
            if os.path.exists(report.file.path):
                file_handle = open(report.file.path, 'rb')
        except Exception:
            file_handle = None

    if file_handle is None and report.report_blob:
        file_handle = io.BytesIO(bytes(report.report_blob))

    if file_handle is None:
        raise Http404("The requested Excel report file does not exist on the server.")

    response = FileResponse(
        file_handle,
        as_attachment=True,
        filename=download_name,
        content_type=xlsx_content_type
    )
    response['Content-Disposition'] = f'attachment; filename="{download_name}"'
    return response


@login_required(login_url='login')
def download_report_pdf(request, report_id):
    """Export an NBA/NAAC CO-PO & CQI executive summary PDF for a generated report."""
    report = _get_authorized_report(request.user, report_id)
    profile = _get_user_profile(request.user)
    target = float((report.ai_insights or {}).get('target_threshold') or (profile.target_threshold if profile else 2.0) or 2.0)
    pdf_bytes = build_report_summary_pdf(report, target_threshold=target)
    base_name = sanitize_filename(report.course_config.course_name) or sanitize_filename(report.course_config.course_code) or "CO_PO_Summary"
    pdf_filename = f"{base_name}_OBE_Summary.pdf"
    response = HttpResponse(pdf_bytes, content_type='application/pdf')
    response['Content-Disposition'] = f'attachment; filename="{pdf_filename}"'
    return response


def health_check(request):
    """Lightweight unauthenticated readiness probe for Render health checks."""
    return JsonResponse({'status': 'ok', 'service': 'attainmentpro'})


@login_required(login_url='login')
def reports_list(request):
    """List of all generated reports with filtering (protected)."""
    filter_mode = request.GET.get('mode', '')
    all_reports = _accessible_reports_qs(request.user).order_by('-created_at')
    total_reports_count = all_reports.count()
    reports = all_reports

    if filter_mode in MODE_INFO:
        reports = reports.filter(attainment_type=filter_mode)

    context = {
        'reports': reports,
        'total_reports_count': total_reports_count,
        'filter_mode': filter_mode,
        'modes': MODE_INFO,
        'user_profile': _get_user_profile(request.user),
    }
    return render(request, 'reports_list.html', context)


@login_required(login_url='login')
@require_POST
def delete_report(request, report_id):
    """Delete an owned report and clean up its uploaded file & disk workbooks."""
    report = _get_authorized_report(request.user, report_id)
    title = report.course_config.course_name or report.filename
    up_file = report.uploaded_file
    cfg = report.course_config
    report.delete()
    if up_file:
        up_file.delete()
    if cfg and not cfg.reports.exists():
        cfg.delete()
    messages.success(request, f"Deleted report '{title}' and cleaned up associated files.")
    return redirect('reports_list')


@login_required(login_url='login')
@require_POST
def update_settings(request):
    """Persist faculty target threshold & institutional banner preferences."""
    profile = _get_user_profile(request.user)
    try:
        target = float(request.POST.get('target_threshold', profile.target_threshold))
        target = max(1.0, min(3.0, round(target, 2)))
    except (ValueError, TypeError):
        target = profile.target_threshold

    default_college = (request.POST.get('default_college') or '').strip()
    department = (request.POST.get('department') or '').strip()
    profile.target_threshold = target
    if default_college:
        profile.default_college = default_college
    if department:
        profile.department = department
    profile.save()
    messages.success(request, f"Saved institutional settings (Target Threshold: {target:.2f} / 3.00).")
    next_url = request.POST.get('next') or request.META.get('HTTP_REFERER') or ''
    if next_url and url_has_allowed_host_and_scheme(next_url, allowed_hosts={request.get_host()}):
        return redirect(next_url)
    return redirect('dashboard')


@login_required(login_url='login')
def report_detail(request, report_id):
    """Detailed view for a past report (protected)."""
    return workflow_results(request, report_id)


# ==============================================================================
# AI & ML API Endpoints
# ==============================================================================

@login_required(login_url='login')
@require_POST
def api_ai_chat(request, report_id):
    """RAG-powered interactive conversational assistant for a course report."""
    report = _get_authorized_report(request.user, report_id)
    try:
        data = json.loads(request.body.decode('utf-8'))
        query = str(data.get('query') or data.get('message') or '').strip()
    except Exception:
        query = request.POST.get('query', '').strip()

    if not query:
        return JsonResponse({'status': 'error', 'message': 'Query cannot be empty.'}, status=400)

    from apps.ai_engine.rag_copilot import ask_course_copilot
    report_data = {
        'config': {
            'course_name': report.course_config.course_name,
            'course_code': report.course_config.course_code,
            'academic_year': report.course_config.academic_year,
            'year_semester': report.course_config.year_semester,
            'regulation': report.course_config.regulation,
            'department': report.course_config.department,
            'faculty_name': report.course_config.faculty_name,
            'total_students': report.course_config.total_students,
        },
        'attainment_type': report.attainment_type,
        'co_attainments': report.co_attainments or {},
        'po_attainments': report.po_attainments or {},
        'ml_insights': report.ml_insights or {},
    }
    copilot_res = ask_course_copilot(query, report_data)
    return JsonResponse({'status': 'success', **copilot_res})


@login_required(login_url='login')
@require_POST
def api_ai_cqi(request, report_id):
    """Regenerates or tunes the Continuous Quality Improvement (CQI) Action Plan."""
    report = _get_authorized_report(request.user, report_id)
    try:
        data = json.loads(request.body.decode('utf-8'))
        target = float(data.get('target', 2.0))
    except Exception:
        target = 2.0
    target = max(1.0, min(3.0, target))

    from apps.ai_engine.cqi_generator import generate_cqi_action_plan
    ai_insights = generate_cqi_action_plan(
        course_name=report.course_config.course_name,
        course_code=report.course_config.course_code,
        co_attainments=report.co_attainments or {},
        po_attainments=report.po_attainments or {},
        target_threshold=target
    )
    report.ai_insights = ai_insights
    report.save(update_fields=['ai_insights'])
    return JsonResponse({'status': 'success', 'ai_insights': ai_insights})


@login_required(login_url='login')
@require_POST
def api_ai_classify_question(request):
    """Classifies exam questions into Bloom's Taxonomy cognitive levels and recommended CO."""
    try:
        data = json.loads(request.body.decode('utf-8'))
        question = data.get('question', '').strip()
    except Exception:
        question = request.POST.get('question', '').strip()

    if not question:
        return JsonResponse({'status': 'error', 'message': 'Question text is required.'}, status=400)

    from apps.ai_engine.blooms_classifier import classify_question_text
    classification = classify_question_text(question)
    return JsonResponse({'status': 'success', 'classification': classification})


@login_required(login_url='login')
def api_ml_insights(request, report_id):
    """Returns the ML analytics snapshot (cohort clustering, at-risk students, anomalies)."""
    report = _get_authorized_report(request.user, report_id)
    return JsonResponse({'status': 'success', 'ml_insights': report.ml_insights or {}})

