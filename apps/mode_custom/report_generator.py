"""
Pipeline Orchestrator for Custom Dynamic Attainment (1-100%).
"""

import os
import logging
from django.conf import settings

from apps.core.models import CourseConfig, UploadedFile, GeneratedReport, sanitize_filename
from .calc_engine import (
    normalize_custom_rules,
    distribute_to_cos,
    compute_student_co_from_questions,
    calculate_attainment_stats_custom,
)
from .excel_reader import parse_input_book_custom
from .excel_writer import write_excel_report_custom

logger = logging.getLogger(__name__)


def generate_custom_report(config_id, uploaded_file_id):
    """Executes the full institutional rule-driven Custom Attainment pipeline."""
    config = CourseConfig.objects.get(pk=config_id)
    up_file = UploadedFile.objects.get(pk=uploaded_file_id)

    rules = normalize_custom_rules(config.custom_rules, strict=True)
    parsed_data = parse_input_book_custom(up_file.file.path, rules)
    students = parsed_data["students"]

    # Synchronize effective rules (e.g., if sheet raw exam max exceeded configured max)
    effective_rules = parsed_data.get("effective_rules") or rules
    rules = effective_rules
    if config.custom_rules != rules:
        config.custom_rules = rules

    # Synchronize empty metadata from Excel banner if available
    meta = parsed_data.get("metadata", {})
    update_fields = ["total_students", "custom_rules"]
    config.total_students = parsed_data.get("student_strength", len(students))

    if meta.get("course_name") and (not config.course_name or config.course_name == "Custom OBE Course"):
        config.course_name = meta["course_name"]
        update_fields.append("course_name")
    if meta.get("course_code") and (not config.course_code or config.course_code == "C101"):
        config.course_code = meta["course_code"]
        update_fields.append("course_code")
    if meta.get("academic_year") and not config.academic_year:
        config.academic_year = meta["academic_year"]
        update_fields.append("academic_year")
    if meta.get("year_semester") and not config.year_semester:
        config.year_semester = meta["year_semester"]
        update_fields.append("year_semester")
    if meta.get("faculty_name") and not config.faculty_name:
        config.faculty_name = meta["faculty_name"]
        update_fields.append("faculty_name")

    parsed_mapping = parsed_data.get("co_po_mapping")
    if parsed_mapping and (not config.co_po_mapping or not any(config.co_po_mapping.values())):
        config.co_po_mapping = parsed_mapping
        update_fields.append("co_po_mapping")

    config.save(update_fields=list(set(update_fields)))

    up_file.student_count = len(students)
    up_file.save(update_fields=["student_count"])

    mid1_q_max = rules["mid1_q_max"]
    mid2_q_max = rules["mid2_q_max"]
    see_q_max = rules["co_max_external"]

    for stu in students:
        if stu.get("mid1_q_wise") is None:
            stu["mid1_q_wise"] = distribute_to_cos(stu.get("mid1", 0), mid1_q_max)
        if stu.get("mid2_q_wise") is None:
            stu["mid2_q_wise"] = distribute_to_cos(stu.get("mid2", 0), mid2_q_max)
        if stu.get("see_q_wise") is None:
            stu["see_q_wise"] = distribute_to_cos(stu.get("see", 0), see_q_max)

        res = compute_student_co_from_questions(
            stu["mid1_q_wise"], stu["mid2_q_wise"], stu["see_q_wise"], rules
        )
        stu["co_mids"] = res["co_mids"]
        stu["co_sees"] = res["co_sees"]
        stu["ts_list"] = res["ts"]
        stu["aw_list"] = res["aw"]

    co_attainments, po_attainments = calculate_attainment_stats_custom(students, config, rules)

    subject_label = sanitize_filename(config.course_name) or sanitize_filename(config.course_code) or "Custom_Course"
    subject_slug = subject_label.replace(" ", "_")
    split_tag = f"{rules['internal_weight']}_{rules['external_weight']}"
    output_filename = f"{subject_slug}_{split_tag}_{up_file.id}.xlsx"
    media_processed_dir = os.path.join(settings.MEDIA_ROOT, "reports")
    os.makedirs(media_processed_dir, exist_ok=True)
    output_path = os.path.join(media_processed_dir, output_filename)

    write_excel_report_custom(config, students, rules, output_path)

    # ML Cohort Clustering, Risk Analysis & AI CQI Action Plan
    try:
        from apps.ml_engine.ml_service import generate_comprehensive_ml_insights
        from apps.ai_engine.cqi_generator import generate_cqi_action_plan

        ml_insights = generate_comprehensive_ml_insights(students, mode="CUSTOM", co_stats=co_attainments)
        ai_insights = generate_cqi_action_plan(
            course_name=config.course_name or "Course",
            course_code=config.course_code or "",
            co_attainments=co_attainments,
            po_attainments=po_attainments,
        )
    except Exception as exc:
        logger.warning("ML/AI insights generation encountered a non-fatal error: %s", exc)
        ml_insights = {}
        ai_insights = {}

    rel_path = os.path.join("reports", output_filename)
    report, _ = GeneratedReport.objects.update_or_create(
        uploaded_file=up_file,
        defaults={
            "created_by": config.created_by,
            "attainment_type": "CUSTOM",
            "course_config": config,
            "file": rel_path,
            "filename": f"{subject_label} ({split_tag}).xlsx",
            "co_attainments": co_attainments,
            "po_attainments": po_attainments,
            "ml_insights": ml_insights,
            "ai_insights": ai_insights,
        },
    )

    up_file.status = "completed"
    up_file.save(update_fields=["status"])

    return report
