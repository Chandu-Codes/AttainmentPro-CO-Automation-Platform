import os
import logging
from django.conf import settings
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport, sanitize_filename
from apps.core.excel_utils import excel_round, norm_po_key
from .excel_reader import parse_input_book
from .excel_writer import write_excel_report
from .calc_engine import distribute_mid1, distribute_mid2, distribute_see
from .validator import validate_70_30_integrity

logger = logging.getLogger(__name__)

def calculate_attainment_stats(students, config, exact_match=True):
    """
    Computes CO and PO attainment stats for 70-30 mode to persist in DB
    for rapid dashboard and analytics visualization.
    """
    co_stats = {}
    N = len(students)
    if N == 0:
        return {}, {}

    # 1. Calculate CO statistics
    for co_idx in range(1, 6):
        levels = []
        for s in students:
            m1 = s["mid1_q_wise"]
            m2 = s["mid2_q_wise"]
            see = s["see_q_wise"]
            
            # Map question scores to Course Outcomes:
            # CO1: MID I Q1(8), Q4(5), Q5(5), Q9(2) = 20 | SEE Q1 = 14
            # CO2: MID I Q2(8), Q6(5), Q7(5), Q10(2) = 20 | SEE Q2 = 14
            # CO3: MID I Q3(4), Q8(5), Q11(1) + MID II Q1(4), Q4(5), Q9(1) = 20 | SEE Q3 = 14
            # CO4: MID II Q2(8), Q5(5), Q6(5), Q10(2) = 20 | SEE Q4 = 14
            # CO5: MID II Q3(8), Q7(5), Q8(5), Q11(2) = 20 | SEE Q5 = 14
            if co_idx == 1:
                mid_score = m1[0] + m1[3] + m1[4] + m1[8]
                see_score = see[0]
            elif co_idx == 2:
                mid_score = m1[1] + m1[5] + m1[6] + m1[9]
                see_score = see[1]
            elif co_idx == 3:
                mid_score = m1[2] + m1[7] + m1[10] + m2[0] + m2[3] + m2[8]
                see_score = see[2]
            elif co_idx == 4:
                mid_score = m2[1] + m2[4] + m2[5] + m2[9]
                see_score = see[3]
            elif co_idx == 5:
                mid_score = m2[2] + m2[6] + m2[7] + m2[10]
                see_score = see[4]

            # Total scaled score: Excel ROUND((MID/20)*30 + (SEE/14)*70, 0)
            ts = excel_round((mid_score / 20.0) * 30.0 + (see_score / 14.0) * 70.0, 0)
            s.setdefault("ts_list", [0] * 5)[co_idx - 1] = ts
            
            # Attainment Level: >=60 -> Level 3; >=50 and <60 -> Level 2; <50 -> Level 1
            if ts >= 60:
                aw = 3
            elif ts >= 50:
                aw = 2
            else:
                aw = 1
            levels.append(aw)

        # Count levels
        c1 = levels.count(1)
        c2 = levels.count(2)
        c3 = levels.count(3)

        co_stats[f"CO{co_idx}"] = {
            "avg_attainment": sum(levels) / N,
            "lvl1_count": c1,
            "lvl1_pct": (c1 / N) * 100,
            "lvl2_count": c2,
            "lvl2_pct": (c2 / N) * 100,
            "lvl3_count": c3,
            "lvl3_pct": (c3 / N) * 100,
        }

    # 2. Calculate PO & PSO attainments based on config mappings
    po_stats = {}
    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    
    mapping = config.co_po_mapping or {}
    for po in po_labels:
        numerator = 0.0
        denominator = 0.0
        for co_idx in range(1, 6):
            co_key = f"CO{co_idx}"
            attained_co = co_stats[co_key]["avg_attainment"]
            
            co_map = mapping.get(co_key, {})
            n_map = {norm_po_key(k): v for k, v in co_map.items()}
            weight = n_map.get(norm_po_key(po))
            
            if weight is not None and str(weight).strip() != "" and str(weight).lower() != "none":
                try:
                    w_val = float(weight)
                    numerator += attained_co * w_val
                    denominator += w_val
                except ValueError:
                    pass
        
        if denominator == 0.0:
            po_stats[po] = 0.0
        else:
            po_stats[po] = numerator / denominator

    return co_stats, po_stats

def generate_70_30_report(config_id, uploaded_file_id, exact_match=True):
    """
    Central pipeline orchestrator for 70-30 mode:
    1. Loads CourseConfig and UploadedFile from DB.
    2. Parses input excel file via excel_reader.
    3. Preserves original question marks or distributes scores if summary-only.
    4. Runs python attainment statistics calculator.
    5. Saves output Excel via excel_writer.
    6. Saves metrics to Django database GeneratedReport.
    """
    config = CourseConfig.objects.get(pk=config_id)
    up_file = UploadedFile.objects.get(pk=uploaded_file_id)
    
    # 1. Parse Excel
    input_path = up_file.file.path
    parsed_data = parse_input_book(input_path)
    students = parsed_data["students"]
    
    # Synchronize metadata from input Excel if available
    meta = parsed_data.get("metadata", {})
    update_fields = ['total_students']
    config.total_students = parsed_data["student_strength"]
    
    if meta.get("course_name"):
        config.course_name = meta["course_name"]
        update_fields.append("course_name")
    if meta.get("course_code"):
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
    if meta.get("college_address"):
        config.college_address = meta["college_address"]
        update_fields.append("college_address")
    if meta.get("department"):
        config.department = meta["department"]
        update_fields.append("department")
    if meta.get("regulation"):
        config.regulation = meta["regulation"]
        update_fields.append("regulation")

    parsed_mapping = parsed_data.get("co_po_mapping")
    if parsed_mapping and (not config.co_po_mapping or not any(config.co_po_mapping.values())):
        config.co_po_mapping = parsed_mapping
        update_fields.append("co_po_mapping")
        
    config.save(update_fields=list(set(update_fields)))
    
    up_file.student_count = len(students)
    up_file.save(update_fields=['student_count'])
    
    # 2. Preserve Extracted Question Marks or Fallback to Mathematical Distribution
    has_qs = parsed_data.get("has_question_marks", False)
    if not has_qs:
        prev_mid1_dist = None
        prev_mid2_dist = None
        for s in students:
            if s.get("mid1_q_wise") is None:
                s["mid1_q_wise"] = distribute_mid1(s["mid1"], prev_dist=prev_mid1_dist, exact_match=exact_match)
            if s.get("mid2_q_wise") is None:
                s["mid2_q_wise"] = distribute_mid2(s["mid2"], prev_dist=prev_mid2_dist, exact_match=exact_match)
            if s.get("see_q_wise") is None:
                s["see_q_wise"] = distribute_see(s["see"], prev_dist=None, exact_match=exact_match)
            
            prev_mid1_dist = s["mid1_q_wise"]
            prev_mid2_dist = s["mid2_q_wise"]

    # Log any reconciliation audit items
    audit_logs = parsed_data.get("audit_logs", [])
    for log_item in audit_logs:
        logger.warning("Audit Log: %s", log_item.get("message"))
        
    # 3. Calculate metrics for Django dashboard
    co_attainments, po_attainments = calculate_attainment_stats(students, config, exact_match=exact_match)
    
    # 3b. Automated Validation Integrity Pre-Flight Check
    validate_70_30_integrity(students, config, co_stats=co_attainments, po_stats=po_attainments, has_question_marks=has_qs)
    
    # 4. Generate report workbook file
    subject_label = sanitize_filename(config.course_name) or sanitize_filename(config.course_code) or "Subject"
    subject_slug = subject_label.replace(" ", "_")
    output_filename = f"{subject_slug}_{up_file.id}.xlsx"
    media_processed_dir = os.path.join(settings.MEDIA_ROOT, 'reports')
    os.makedirs(media_processed_dir, exist_ok=True)
    output_path = os.path.join(media_processed_dir, output_filename)
    
    write_excel_report(config, students, output_path, exact_match=exact_match)
    
    # 4b. Generate ML Cohort Clustering & AI Continuous Quality Improvement (CQI) Insights
    try:
        from apps.ml_engine.ml_service import generate_comprehensive_ml_insights
        from apps.ai_engine.cqi_generator import generate_cqi_action_plan
        ml_insights = generate_comprehensive_ml_insights(students, mode='70_30', co_stats=co_attainments)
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
            'attainment_type': '70_30',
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

