import os
from django.conf import settings
from apps.core.models import CourseConfig, UploadedFile, GeneratedReport, sanitize_filename
from .excel_reader import parse_lab_input_excel
from .calc_engine import calculate_co_attainment, calculate_po_attainment
from .excel_writer import write_output_excel

def generate_lab_report(config_id, uploaded_file_id):
    """
    Unified orchestration pipeline for Lab Attainment:
    1. Retrieve the UploadedFile and CourseConfig
    2. Extract student rows from the uploaded sheet using excel_reader
    3. Run pure Python calculations using calc_engine
    4. Construct the styled output workbook using excel_writer (with formulas)
    5. Save metrics into GeneratedReport and flag completion status
    """
    uploaded_file = UploadedFile.objects.get(id=uploaded_file_id)
    uploaded_file.status = 'processing'
    uploaded_file.save()
    
    config = CourseConfig.objects.get(id=config_id)
    input_path = uploaded_file.file.path
    
    # 1. Read input rows
    students, sheet_info = parse_lab_input_excel(input_path)
    
    # 2. Update Student Count & empty metadata in UploadedFile & Config
    uploaded_file.student_count = len(students)
    uploaded_file.save(update_fields=['student_count'])
    meta = sheet_info.get('metadata', {})
    update_fields = ['total_students']
    config.total_students = len(students)
    for attr in ('course_name', 'course_code', 'academic_year', 'faculty_name', 'year_semester'):
        if meta.get(attr) and not getattr(config, attr, ''):
            setattr(config, attr, meta[attr])
            update_fields.append(attr)
    if sheet_info.get('co_po_mapping') and not config.co_po_mapping:
        config.co_po_mapping = sheet_info['co_po_mapping']
        update_fields.append('co_po_mapping')
    config.save(update_fields=update_fields)
    
    if len(students) == 0:
        raise ValueError("No student records could be successfully parsed from the uploaded Excel sheet. Please verify row structures.")
        
    # 3. Calculate float outcomes in Python for DB/Charts
    survey_inputs = config.survey_inputs or {}
    analysis = calculate_co_attainment(students, survey_inputs)
    attainments = analysis['attainments']
    po_attainments = calculate_po_attainment(attainments, config.co_po_mapping)
    
    # 4. Write fully styled output workbook with live Excel formulas and embedded chart
    subject_label = sanitize_filename(config.course_name) or sanitize_filename(config.course_code) or "Subject"
    subject_slug = subject_label.replace(" ", "_")
    output_filename = f"{subject_slug}_{uploaded_file.id}.xlsx"
    output_dir = os.path.join(settings.MEDIA_ROOT, 'reports')
    os.makedirs(output_dir, exist_ok=True)
    
    output_path = os.path.join(output_dir, output_filename)
    write_output_excel(students, config, output_path)
    
    # 4b. Generate ML Cohort Clustering & AI CQI Insights
    co_simple = {
        'CO1': attainments['CO1']['final'],
        'CO2': attainments['CO2']['final'],
        'CO3': attainments['CO3']['final'],
        'CO4': attainments['CO4']['final'],
        'CO5': attainments['CO5']['final'],
    }
    try:
        from apps.ml_engine.ml_service import generate_comprehensive_ml_insights
        from apps.ai_engine.cqi_generator import generate_cqi_action_plan
        import logging
        logger = logging.getLogger(__name__)
        ml_insights = generate_comprehensive_ml_insights(students, mode='LAB', co_stats=co_simple)
        ai_insights = generate_cqi_action_plan(
            course_name=config.course_name,
            course_code=config.course_code,
            co_attainments=co_simple,
            po_attainments=po_attainments
        )
    except Exception as e:
        ml_insights = {}
        ai_insights = {}

    # 5. Populate GeneratedReport ORM entry
    report_file_rel = os.path.join('reports', output_filename)
    
    report, created = GeneratedReport.objects.update_or_create(
        uploaded_file=uploaded_file,
        defaults={
            'created_by': config.created_by,
            'attainment_type': 'LAB',
            'course_config': config,
            'file': report_file_rel,
            'filename': f"{subject_label}.xlsx",
            'co_attainments': {
                'CO1': attainments['CO1']['final'],
                'CO2': attainments['CO2']['final'],
                'CO3': attainments['CO3']['final'],
                'CO4': attainments['CO4']['final'],
                'CO5': attainments['CO5']['final'],
                'direct_avg': analysis.get('direct_avg', 0.0),
                'details': attainments,
            },
            'po_attainments': po_attainments,
            'ml_insights': ml_insights,
            'ai_insights': ai_insights,
        }
    )

    
    uploaded_file.status = 'completed'
    uploaded_file.save(update_fields=['status'])
    
    return report
