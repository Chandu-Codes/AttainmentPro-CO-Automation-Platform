"""
Unified ML Service Coordinator.
Bridges calculation engines and views to run K-Means clustering, risk predictions,
and anomaly scans on student data sets.
"""

from .clustering import perform_cohort_clustering
from .risk_predictor import predict_student_risk
from .anomaly_detector import detect_grading_anomalies


def generate_comprehensive_ml_insights(students, mode='70_30', co_stats=None):
    """
    Orchestrates the entire ML analytics pipeline for a course dataset.
    
    Args:
        students: List of student dictionaries with scores.
        mode: Attainment mode ('70_30', '60_40', or 'LAB').
        co_stats: Precomputed CO statistics dictionary if available.
        
    Returns:
        dict: Complete serialized ML insights ready to be saved in GeneratedReport.ml_insights.
    """
    if not students:
        return {
            'clustering': {},
            'risk_analysis': {},
            'anomalies': {'total_anomalies': 0, 'anomalies': []}
        }

    # 1. Prepare Feature Vectors for Clustering
    # Each row is [CO1, CO2, CO3, CO4, CO5]
    feature_vectors = []
    identifiers = []

    for idx, s in enumerate(students):
        htno = s.get('hall_ticket') or s.get('hall_ticket_no') or s.get('reg_no') or f'S{idx+1}'
        name = s.get('name') or s.get('student_name') or f'Student {idx+1}'
        
        # Check if individual CO scores exist (from 60-40, 70-30, 50-50, or Lab calculations)
        co_vec = []
        if s.get('ts_list') and len(s.get('ts_list')) == 5:
            co_vec = [float(val) for val in s['ts_list']]
        else:
            for i in range(1, 6):
                # Check for direct TS (Total Score) in student dictionary
                co_ts = s.get(f'co{i}_ts')
                if co_ts is not None:
                    co_vec.append(float(co_ts))
                else:
                    # Check for other conventions
                    co_val = s.get(f'CO{i}')
                    if isinstance(co_val, (int, float)):
                        co_vec.append(float(co_val))
                    elif isinstance(co_val, dict) and 'final' in co_val:
                        co_vec.append(float(co_val['final']))

        # If individual student COs not available, construct from exam components
        if len(co_vec) < 5:
            m1 = float(s.get('mid1') or s.get('int_40') or 0)
            m2 = float(s.get('mid2') or m1)
            ppt = float(s.get('ppt') or 10.0)
            see = float(s.get('see') or s.get('end_sem_60') or 0)
            
            # Synthesize balanced vector reflecting internal/external distribution
            if mode == '70_30':
                mid_scaled = (m1 / 50.0) * 30.0 if m1 <= 50 else (m1 / 35.0) * 30.0
                see_scaled = (see / 70.0) * 70.0
                base_score = round(mid_scaled + see_scaled, 1)
            elif mode == '60_40':
                mid_scaled = ((m1 + m2) / 70.0) * 40.0
                see_scaled = (see / 60.0) * 60.0
                base_score = round(mid_scaled + see_scaled, 1)
            elif mode == '50_50':
                mid_scaled = ((m1 + m2) / 80.0) * 40.0 + (ppt / 10.0) * 10.0
                see_scaled = (see / 50.0) * 50.0
                base_score = round(mid_scaled + see_scaled, 1)
            else: # LAB
                base_score = round(m1 + see, 1)
                
            # Create slight realistic variation per CO if uniform proxy
            co_vec = [
                min(100.0, max(0.0, base_score + (i - 2) * 1.5))
                for i in range(5)
            ]

        feature_vectors.append(co_vec)
        identifiers.append({'id': idx + 1, 'roll_no': htno, 'name': name})

    # 2. Run K-Means Clustering & 2D Projection
    clustering_results = perform_cohort_clustering(feature_vectors, identifiers, n_clusters=4)

    # 3. Run Risk Prediction Engine
    risk_results = predict_student_risk(students, mode=mode)

    # 4. Run Grading Anomaly Detection
    anomaly_results = detect_grading_anomalies(students)

    return {
        'clustering': clustering_results,
        'risk_analysis': risk_results,
        'anomalies': anomaly_results
    }
