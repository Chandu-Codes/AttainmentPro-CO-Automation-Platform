import os
import logging
from django.conf import settings
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport, sanitize_filename
from .excel_reader import parse_input_book
from .excel_writer import write_excel_report
from .calc_engine import distribute_mid1, distribute_mid2, distribute_see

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
            
            # Map question scores to Course Outcomes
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

            # Total scaled score: Round((MID/20)*30 + (SEE/14)*70, 0)
            ts = int(round((mid_score / 20.0) * 30.0 + (see_score / 14.0) * 70.0))
            
            # Attainment Level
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
            weight = co_map.get(po)
            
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
    3. Runs math engine to distribute scores.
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
    
    # Update student strength in CourseConfig
    config.total_students = parsed_data["student_strength"]
    config.save(update_fields=['total_students'])
    
    up_file.student_count = len(students)
    up_file.save(update_fields=['student_count'])
    
    # 2. Mathematical Distribution
    prev_mid1_dist = None
    prev_mid2_dist = None
    for s in students:
        s["mid1_q_wise"] = distribute_mid1(s["mid1"], prev_dist=prev_mid1_dist, exact_match=exact_match)
        s["mid2_q_wise"] = distribute_mid2(s["mid2"], prev_dist=prev_mid2_dist, exact_match=exact_match)
        s["see_q_wise"] = distribute_see(s["see"], prev_dist=None, exact_match=exact_match)
        
        prev_mid1_dist = s["mid1_q_wise"]
        prev_mid2_dist = s["mid2_q_wise"]
        
    # 3. Calculate metrics for Django dashboard
    co_attainments, po_attainments = calculate_attainment_stats(students, config, exact_match=exact_match)
    
    # 4. Generate report workbook file
    subject_label = sanitize_filename(config.course_name) or sanitize_filename(config.course_code) or "Subject"
    subject_slug = subject_label.replace(" ", "_")
    output_filename = f"{subject_slug}_{up_file.id}.xlsx"
    media_processed_dir = os.path.join(settings.MEDIA_ROOT, 'reports')
    os.makedirs(media_processed_dir, exist_ok=True)
    output_path = os.path.join(media_processed_dir, output_filename)
    
    write_excel_report(config, students, output_path, exact_match=exact_match)
    
    # 5. Save Report to DB
    rel_path = os.path.join('reports', output_filename)
    report, created = GeneratedReport.objects.update_or_create(
        uploaded_file=up_file,
        defaults={
            'attainment_type': '70_30',
            'course_config': config,
            'file': rel_path,
            'filename': f"{subject_label}.xlsx",
            'co_attainments': co_attainments,
            'po_attainments': po_attainments,
        }
    )
    
    up_file.status = 'completed'
    up_file.save(update_fields=['status'])
    
    return report
