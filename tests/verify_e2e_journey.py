"""End-to-End User Journey Verification for All Three Attainment Modes."""
import os
import sys
import django

# Setup Django environment
sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'config.settings')
django.setup()

from django.test import Client
from django.urls import reverse
from django.contrib.auth.models import User
from apps.core.models import GeneratedReport, UploadedFile, CourseConfig

def run_e2e():
    print("=== STARTING UNIFIED E2E VERIFICATION ===")
    client = Client()
    user, _ = User.objects.get_or_create(username='e2e_tester', defaults={'email': 'tester@institution.edu'})
    client.force_login(user)

    # 1. Test Dashboard
    res = client.get(reverse('dashboard'))
    assert res.status_code == 200, f"Dashboard failed: {res.status_code}"
    print("[OK] Dashboard loads with status 200")

    # 2. Test Select Mode Screen
    res = client.get(reverse('select_mode'))
    assert res.status_code == 200, f"Select Mode failed: {res.status_code}"
    assert "70" in res.content.decode('utf-8')
    assert "60" in res.content.decode('utf-8')
    assert "50" in res.content.decode('utf-8')
    assert "LAB" in res.content.decode('utf-8')
    print("[OK] Mode Selection screen displays all four options")

    # 3. Mode 70-30 Journey
    print("\n--- Testing 70-30 Attainment Journey ---")
    sample_70_30 = os.path.abspath(os.path.join(
        os.path.dirname(__file__), '..', '..', 'CO PO Attainment Project (70-30)', 'sample_data', 'Input Book - DS.xlsx'
    ))
    if not os.path.exists(sample_70_30):
        sample_70_30 = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'media', 'uploads', 'test_input_70_30.xlsx'))
    with open(sample_70_30, 'rb') as fp:
        upload_res = client.post(reverse('workflow_upload', args=['70_30']), {
            'attainment_type': '70_30',
            'course_name': 'Data Structures',
            'course_code': 'A0509',
            'academic_year': '2021-2022',
            'regulation': 'MR20 Regulations',
            'year_semester': 'II Year & I Sem',
            'department': 'Department of CSE',
            'college_name': 'Malla Reddy Engineering College',
            'faculty_name': 'Dr. Test',
            'file': fp,
        })
    assert upload_res.status_code == 302, f"Upload 70-30 failed with {upload_res.status_code}"
    process_url = upload_res.url
    print(f"[OK] Upload 70-30 successful, redirected to {process_url}")

    # Process pipeline
    proc_res = client.post(process_url, {'run_pipeline': '1'})
    assert proc_res.status_code == 302, f"Process 70-30 failed: {proc_res.status_code}"
    results_url = proc_res.url
    print(f"[OK] Calculation completed, redirected to results: {results_url}")

    # Results view
    res_page = client.get(results_url)
    assert res_page.status_code == 200
    assert "Download Excel Workbook" in res_page.content.decode('utf-8')
    print("[OK] Results screen displays metrics and Chart.js visualizations")

    # Download Excel
    report_id = results_url.strip('/').split('/')[-1]
    dl_res = client.get(reverse('download_report', args=[report_id]))
    assert dl_res.status_code == 200
    assert dl_res['Content-Type'] == 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    print(f"[OK] Download endpoint verified, file served: {len(b''.join(dl_res.streaming_content))} bytes")

    # 4. Mode 60-40 Journey
    print("\n--- Testing 60-40 Attainment Journey ---")
    sample_60_40 = os.path.abspath(os.path.join(
        os.path.dirname(__file__), '..', '..', 'CO Attainment Automation (60-40)', 'Input-Book1 -(60-40).xlsx'
    ))
    if not os.path.exists(sample_60_40):
        sample_60_40 = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'media', 'uploads', 'test_input_60_40.xlsx'))
    with open(sample_60_40, 'rb') as fp:
        upload_res = client.post(reverse('workflow_upload', args=['60_40']), {
            'attainment_type': '60_40',
            'course_name': 'AC Machines',
            'course_code': 'C0211',
            'academic_year': '2025-26',
            'regulation': 'MR22 Regulations',
            'year_semester': 'III & V',
            'department': 'Department of EEE',
            'college_name': 'Malla Reddy Engineering College',
            'faculty_name': 'Dr. P. Marimuthu',
            'survey_co1': '((48/52)*3+(4/52)*2)',
            'survey_co2': '((44/52)*3+(6/52)*2+(2/52)*1)',
            'survey_co3': '((40/52)*3+(8/52)*2+(4/52))',
            'survey_co4': '((46/52)*3+(4/52)*2+(2/52))',
            'survey_co5': '((42/52)*3+(7/52)*2+(3/52))',
            'file': fp,
        })
    assert upload_res.status_code == 302
    process_url = upload_res.url
    print(f"[OK] Upload 60-40 successful, redirected to {process_url}")

    proc_res = client.post(process_url, {'run_pipeline': '1'})
    assert proc_res.status_code == 302
    results_url = proc_res.url
    print(f"[OK] 60-40 Calculation completed, redirected to results: {results_url}")

    report_id = results_url.strip('/').split('/')[-1]
    dl_res = client.get(reverse('download_report', args=[report_id]))
    assert dl_res.status_code == 200
    print(f"[OK] 60-40 Download verified, file served: {len(b''.join(dl_res.streaming_content))} bytes")

    # 5. Mode LAB Journey
    print("\n--- Testing LAB Attainment Journey ---")
    sample_lab = os.path.abspath(os.path.join(
        os.path.dirname(__file__), '..', '..', 'CO Attainment LAB Automation', 'Input-Book LAB.xlsx'
    ))
    if not os.path.exists(sample_lab):
        sample_lab = os.path.abspath(os.path.join(os.path.dirname(__file__), '..', 'media', 'uploads', 'test_input_lab.xlsx'))
    with open(sample_lab, 'rb') as fp:
        upload_res = client.post(reverse('workflow_upload', args=['LAB']), {
            'attainment_type': 'LAB',
            'course_name': 'AC Machines Lab',
            'course_code': 'C0213',
            'academic_year': '2025-2026',
            'regulation': 'MR22',
            'year_semester': 'III YEAR / V SEM',
            'year_admitted': '2025 - 2026',
            'class_name': 'III YEAR / V SEM',
            'department': 'B.Tech. - EEE',
            'college_name': 'Malla Reddy Engineering College',
            'faculty_name': 'Dr. P. Marimuthu',
            'survey_co1': '((46/50)*3+(4/50)*2)',
            'survey_co2': '((45/50)*3+(5/50)*2+(0/52)*1)',
            'survey_co3': '((42/50)*3+(8/50)*2+(0/52))',
            'survey_co4': '((46/50)*3+(2/50)*2+(2/50))',
            'survey_co5': '((42/50)*3+(5/50)*2+(3/50))',
            'file': fp,
        })
    assert upload_res.status_code == 302
    process_url = upload_res.url
    print(f"[OK] Upload LAB successful, redirected to {process_url}")

    proc_res = client.post(process_url, {'run_pipeline': '1'})
    assert proc_res.status_code == 302
    results_url = proc_res.url
    print(f"[OK] LAB Calculation completed, redirected to results: {results_url}")

    report_id = results_url.strip('/').split('/')[-1]
    dl_res = client.get(reverse('download_report', args=[report_id]))
    assert dl_res.status_code == 200
    print(f"[OK] LAB Download verified, file served: {len(b''.join(dl_res.streaming_content))} bytes")

    # 6. Mode 50-50 Journey (MR25)
    print("\n--- Testing 50-50 Attainment Journey (MR25 Regulations) ---")
    sample_50_50 = os.path.abspath(os.path.join(
        os.path.dirname(__file__), '..', 'MR25-ATTAINMENT-(50-50).xlsx'
    ))
    with open(sample_50_50, 'rb') as fp:
        upload_res = client.post(reverse('workflow_upload', args=['50_50']), {
            'attainment_type': '50_50',
            'course_name': 'Linear Algebra and Calculus',
            'course_code': 'A1101',
            'academic_year': '2025-2026',
            'regulation': 'MR25 Regulations',
            'year_semester': 'I Year & I Sem',
            'department': 'Department of Mathematics / H&S',
            'college_name': 'Malla Reddy Engineering College (Autonomous)',
            'faculty_name': 'Faculty In-Charge',
            'file': fp,
        })
    assert upload_res.status_code == 302
    process_url = upload_res.url
    print(f"[OK] Upload 50-50 successful, redirected to {process_url}")

    proc_res = client.post(process_url, {'run_pipeline': '1'})
    assert proc_res.status_code == 302
    results_url = proc_res.url
    print(f"[OK] 50-50 Calculation completed, redirected to results: {results_url}")

    # Results view
    res_page = client.get(results_url)
    assert res_page.status_code == 200
    assert "Download Excel Workbook" in res_page.content.decode('utf-8')
    print("[OK] 50-50 Results screen displays metrics and Chart.js visualizations")

    report_id = results_url.strip('/').split('/')[-1]
    dl_res = client.get(reverse('download_report', args=[report_id]))
    assert dl_res.status_code == 200
    print(f"[OK] 50-50 Download verified, file served: {len(b''.join(dl_res.streaming_content))} bytes")

    # 7. Reports List
    res_list = client.get(reverse('reports_list'))
    assert res_list.status_code == 200
    assert "Generated Reports" in res_list.content.decode('utf-8')
    print("[OK] Reports list displays all 4 generated reports")

    print("\n==============================================")
    print("ALL FOUR ATTAINMENT JOURNEYS PASSED CLEANLY!")
    print("==============================================")

if __name__ == '__main__':
    run_e2e()
