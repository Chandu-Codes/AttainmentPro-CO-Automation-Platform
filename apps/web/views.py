import os
import json
import logging
from django.shortcuts import render, redirect, get_object_or_404
from django.http import FileResponse, Http404, JsonResponse
from django.contrib import messages
from django.contrib.auth import login, logout, authenticate
from django.contrib.auth.models import User
from django.contrib.auth.decorators import login_required
from django.views.decorators.http import require_POST, require_http_methods
from django.views.decorators.csrf import csrf_exempt
from django.utils.http import url_has_allowed_host_and_scheme

from apps.core.models import CourseConfig, UploadedFile, GeneratedReport, ATTAINMENT_TYPES
from apps.web.forms import UploadWorkflowForm, SignUpForm, LoginForm
from apps.mode_70_30.report_generator import generate_70_30_report
from apps.mode_60_40.report_generator import generate_60_40_report
from apps.mode_lab.report_generator import generate_lab_report

logger = logging.getLogger(__name__)

MODE_INFO = {
    '70_30': {
        'code': '70_30',
        'title': '70-30 Attainment',
        'badge': 'Theory Course (70:30)',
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
            'S. No', 'Hall Ticket.No / Roll No', 'MID I (Max: 50)', 'MID II (Max: 50)', 'End Semester / SEE (Max: 70)'
        ],
        'sample_filename': 'Input Book - DS.xlsx',
    },
    '60_40': {
        'code': '60_40',
        'title': '60-40 Attainment',
        'badge': 'Theory Course (60:40 + Survey)',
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
            'Hall Ticket / Roll No', 'Student Name', 'MID I (Max: 35)', 'MID II (Max: 35)', 'End Semester (Max: 60)', 'PPT Viva (05 - Optional)'
        ],
        'sample_filename': 'Input-Book1 -(60-40).xlsx',
    },
    'LAB': {
        'code': 'LAB',
        'title': 'Lab Attainment',
        'badge': 'Laboratory Practical',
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
            'Sl. No.', 'Reg. No.', 'Name', 'Int (40)', 'End Sem (60)'
        ],
        'sample_filename': 'Input-Book LAB.xlsx',
    }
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
    recent_reports = GeneratedReport.objects.select_related('course_config').order_by('-created_at')[:8]
    total_reports = GeneratedReport.objects.count()
    reports_70_30 = GeneratedReport.objects.filter(attainment_type='70_30').count()
    reports_60_40 = GeneratedReport.objects.filter(attainment_type='60_40').count()
    reports_lab = GeneratedReport.objects.filter(attainment_type='LAB').count()

    context = {
        'recent_reports': recent_reports,
        'total_reports': total_reports,
        'reports_70_30': reports_70_30,
        'reports_60_40': reports_60_40,
        'reports_lab': reports_lab,
        'mode_info': MODE_INFO,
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
    if attainment_type not in MODE_INFO:
        messages.warning(request, f"Unknown attainment mode '{attainment_type}'. Defaulting to 70-30.")
        return redirect('workflow_upload', attainment_type='70_30')

    mode = MODE_INFO[attainment_type]

    if request.method == 'POST':
        form = UploadWorkflowForm(request.POST, request.FILES)
        if form.is_valid():
            uploaded_excel = form.cleaned_data['file']

            config = form.save(commit=False)
            config.attainment_type = attainment_type

            if attainment_type == 'LAB':
                config.survey_inputs = {
                    'CO1': form.cleaned_data.get('survey_co1') or "((46/50)*3+(4/50)*2)",
                    'CO2': form.cleaned_data.get('survey_co2') or "((45/50)*3+(5/50)*2+(0/52)*1)",
                    'CO3': form.cleaned_data.get('survey_co3') or "((42/50)*3+(8/50)*2+(0/52))",
                    'CO4': form.cleaned_data.get('survey_co4') or "((46/50)*3+(2/50)*2+(2/50))",
                    'CO5': form.cleaned_data.get('survey_co5') or "((42/50)*3+(5/50)*2+(3/50))",
                }
            config.save()

            up_file = UploadedFile.objects.create(
                attainment_type=attainment_type,
                file=uploaded_excel,
                original_filename=uploaded_excel.name,
                course_config=config,
                status='uploaded'
            )

            return redirect('workflow_process', upload_id=up_file.id)
        else:
            messages.error(request, "Please correct the errors in the form before submitting.")
    else:
        initial_data = {
            'attainment_type': attainment_type,
            'course_name': mode['default_course'],
            'course_code': mode['default_code'],
            'academic_year': mode['default_ay'],
            'regulation': mode['default_reg'],
            'year_semester': mode['default_sem'],
            'department': mode['default_dept'],
            'faculty_name': request.user.get_full_name() or ('Dr. P. Marimuthu' if attainment_type != '70_30' else 'Faculty In-Charge'),
        }
        if attainment_type == 'LAB':
            initial_data['year_admitted'] = '2025  -  2026'
            initial_data['class_name'] = 'III YEAR / V SEM'
            initial_data['survey_co1'] = '((46/50)*3+(4/50)*2)'
            initial_data['survey_co2'] = '((45/50)*3+(5/50)*2+(0/52)*1)'
            initial_data['survey_co3'] = '((42/50)*3+(8/50)*2+(0/52))'
            initial_data['survey_co4'] = '((46/50)*3+(2/50)*2+(2/50))'
            initial_data['survey_co5'] = '((42/50)*3+(5/50)*2+(3/50))'

        form = UploadWorkflowForm(initial=initial_data)

    context = {
        'mode': mode,
        'form': form,
        'all_modes': MODE_INFO,
    }
    return render(request, 'workflow_upload.html', context)


@login_required(login_url='login')
def workflow_process(request, upload_id):
    """Processing stage view running calculation engine (protected)."""
    up_file = get_object_or_404(UploadedFile, id=upload_id)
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
            elif up_file.attainment_type == 'LAB':
                report = generate_lab_report(up_file.course_config.id, up_file.id)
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
    """Results screen showing calculation outcomes, charts, and download (protected)."""
    report = get_object_or_404(GeneratedReport, id=report_id)
    config = report.course_config
    mode = MODE_INFO.get(report.attainment_type, MODE_INFO['70_30'])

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

    context = {
        'report': report,
        'config': config,
        'mode': mode,
        'co_labels_json': json.dumps(co_labels),
        'co_values_json': json.dumps(co_values),
        'po_data': po_data,
        'co_data': co_data,
    }
    return render(request, 'workflow_results.html', context)


@login_required(login_url='login')
def download_report(request, report_id, filename=None):
    """Download the generated Excel report (protected)."""
    report = get_object_or_404(GeneratedReport, id=report_id)
    if not report.file or not os.path.exists(report.file.path):
        raise Http404("The requested Excel report file does not exist on the server.")

    download_name = report.clean_download_name
    if not download_name.lower().endswith('.xlsx'):
        download_name += '.xlsx'

    response = FileResponse(
        open(report.file.path, 'rb'),
        as_attachment=True,
        filename=download_name,
        content_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )
    response['Content-Disposition'] = f'attachment; filename="{download_name}"'
    return response


@login_required(login_url='login')
def reports_list(request):
    """List of all generated reports with filtering (protected)."""
    filter_mode = request.GET.get('mode', '')
    reports = GeneratedReport.objects.select_related('course_config', 'uploaded_file').order_by('-created_at')

    if filter_mode in MODE_INFO:
        reports = reports.filter(attainment_type=filter_mode)

    context = {
        'reports': reports,
        'filter_mode': filter_mode,
        'modes': MODE_INFO,
    }
    return render(request, 'reports_list.html', context)


@login_required(login_url='login')
def report_detail(request, report_id):
    """Detailed view for a past report (protected)."""
    return workflow_results(request, report_id)
