import os
import logging
from django.conf import settings
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport, sanitize_filename
from .excel_reader import parse_input_book_50_50
from .excel_writer import write_excel_report_50_50
from .calc_engine import (
    distribute_mid1,
    distribute_mid2,
    distribute_ppt,
    distribute_see,
    compute_student_co_components,
    calculate_attainment_stats_50_50,
)
from .validator import validate_50_50_integrity

logger = logging.getLogger(__name__)


def generate_50_50_report(config_id, uploaded_file_id, exact_match=True):
    """
    Central pipeline orchestrator for 50-50 mode (MR25 Regulations):
    1. Loads CourseConfig and UploadedFile from DB.
    2. Parses input excel file via excel_reader (supporting full question breakdowns & summary sheets).
    3. Preserves original question marks or distributes marks proportionally.
    4. Computes CO scores and runs python attainment statistics calculator.
    5. Validates system integrity and consistency.
    6. Saves output Excel via excel_writer with live formulas and chart.
    7. Generates ML analytics and AI CQI insights.
    8. Persists report metrics to Django database GeneratedReport.
    """
    config = CourseConfig.objects.get(pk=config_id)
    up_file = UploadedFile.objects.get(pk=uploaded_file_id)

    # 1. Parse Excel
    input_path = up_file.file.path
    target_code = config.course_code if config.course_code and config.course_code != 'A1101' else None
    target_name = config.course_name if config.course_name and config.course_name != 'Linear Algebra and Calculus' else None
    parsed_data = parse_input_book_50_50(
        input_path,
        target_course_code=target_code,
        target_course_name=target_name
    )
    students = parsed_data["students"]

    # Synchronize metadata from input Excel if available
    meta = parsed_data.get("metadata", {})
    update_fields = ['total_students']
    config.total_students = parsed_data.get("student_strength", len(students))

    if meta.get("course_name") and (not config.course_name or config.course_name in ('Course', 'Linear Algebra and Calculus')):
        config.course_name = meta["course_name"]
        update_fields.append("course_name")
    if meta.get("course_code") and (not config.course_code or config.course_code == 'A1101'):
        config.course_code = meta["course_code"]
        update_fields.append("course_code")
    if meta.get("academic_year"):
        config.academic_year = meta["academic_year"]
        update_fields.append("academic_year")
    if meta.get("year_semester"):
        config.year_semester = meta["year_semester"]
        update_fields.append("year_semester")
    if meta.get("faculty_name"):
        config.faculty_name = meta["faculty_name"]
        update_fields.append("faculty_name")
    if meta.get("college_name"):
        config.college_name = meta["college_name"]
        update_fields.append("college_name")
    if meta.get("department"):
        config.department = meta["department"]
        update_fields.append("department")
    if meta.get("regulation"):
        config.regulation = meta["regulation"]
        update_fields.append("regulation")

    # If course config has no PO mapping but excel provided one, copy it
    parsed_mapping = parsed_data.get("co_po_mapping")
    if parsed_mapping and (not config.co_po_mapping or not any(config.co_po_mapping.values())):
        config.co_po_mapping = parsed_mapping
        update_fields.append("co_po_mapping")

    config.save(update_fields=list(set(update_fields)))

    up_file.student_count = len(students)
    up_file.save(update_fields=['student_count'])

    # 2. Preserve Extracted Question Marks or Fallback to Proportional Distribution
    has_qs = parsed_data.get("has_question_marks", False)
    if not has_qs:
        for s in students:
            if s.get("mid1_q_wise") is None:
                s["mid1_q_wise"] = distribute_mid1(s.get("mid1", 0))
            if s.get("mid2_q_wise") is None:
                s["mid2_q_wise"] = distribute_mid2(s.get("mid2", 0))
            if s.get("ppt_q_wise") is None:
                s["ppt_q_wise"] = distribute_ppt(s.get("ppt", 10))
            if s.get("see_q_wise") is None:
                s["see_q_wise"] = distribute_see(s.get("see", 0))

    # Ensure all students have co components computed
    for s in students:
        if 'aw_list' not in s or s['aw_list'] is None:
            res = compute_student_co_components(
                s['mid1_q_wise'], s['mid2_q_wise'], s['ppt_q_wise'], s['see_q_wise']
            )
            s['mids'] = res['mids']
            s['ppts'] = res['ppts']
            s['sees'] = res['sees']
            s['ts_list'] = res['ts']
            s['aw_list'] = res['aw']

    # Log any reconciliation audit items
    audit_logs = parsed_data.get("audit_logs", [])
    for log_item in audit_logs:
        logger.warning("Audit Log [50-50]: %s", log_item.get("message"))

    # 3. Calculate metrics for Django dashboard
    co_attainments, po_attainments = calculate_attainment_stats_50_50(students, config)

    # 3b. Automated Validation Integrity Pre-Flight Check
    validate_50_50_integrity(students, config, co_stats=co_attainments, po_stats=po_attainments, has_question_marks=has_qs)

    # 4. Generate report workbook file
    subject_label = sanitize_filename(config.course_name) or sanitize_filename(config.course_code) or "Subject"
    subject_slug = subject_label.replace(" ", "_")
    output_filename = f"{subject_slug}_{up_file.id}.xlsx"
    media_processed_dir = os.path.join(settings.MEDIA_ROOT, 'reports')
    os.makedirs(media_processed_dir, exist_ok=True)
    output_path = os.path.join(media_processed_dir, output_filename)

    write_excel_report_50_50(config, students, output_path, exact_match=exact_match)

    # 4b. Generate ML Cohort Clustering & AI Continuous Quality Improvement (CQI) Insights
    try:
        from apps.ml_engine.ml_service import generate_comprehensive_ml_insights
        from apps.ai_engine.cqi_generator import generate_cqi_action_plan
        ml_insights = generate_comprehensive_ml_insights(students, mode='50_50', co_stats=co_attainments)
        ai_insights = generate_cqi_action_plan(
            course_name=config.course_name,
            course_code=config.course_code,
            co_attainments=co_attainments,
            po_attainments=po_attainments
        )
    except Exception as e:
        logger.warning("ML/AI insights generation encountered a non-fatal error: %s", e)
        ml_insights = {}
        ai_insights = {}

    # 5. Save Report to DB
    rel_path = os.path.join('reports', output_filename)
    report, created = GeneratedReport.objects.update_or_create(
        uploaded_file=up_file,
        defaults={
            'created_by': config.created_by,
            'attainment_type': '50_50',
            'course_config': config,
            'file': rel_path,
            'filename': f"{subject_label}.xlsx",
            'co_attainments': co_attainments,
            'po_attainments': po_attainments,
            'ml_insights': ml_insights,
            'ai_insights': ai_insights,
        }
    )

    up_file.status = 'completed'
    up_file.save(update_fields=['status'])

    return report
