"""
Academic Grading & Score Anomaly Detection Module.
Detects statistical outliers, inconsistent score variations, and potential data-entry
irregularities across student assessment components.
"""

import numpy as np


def detect_grading_anomalies(students_data):
    """
    Scans student marks records for anomalies and flags them with explanation.
    
    Args:
        students_data: List of student dicts containing marks components.
        
    Returns:
        dict: List of flagged anomalies, anomaly counts, and severity rankings.
    """
    if not students_data:
        return {'total_anomalies': 0, 'anomalies': []}

    anomalies = []

    for idx, s in enumerate(students_data):
        htno = s.get('hall_ticket') or s.get('hall_ticket_no') or s.get('reg_no') or f'Student {idx+1}'
        name = s.get('name') or s.get('student_name') or 'Student'

        m1 = s.get('mid1')
        m2 = s.get('mid2')
        see = s.get('see') or s.get('end_sem_60')
        int_40 = s.get('int_40')

        # Check 1: Sharp divergence between MID I and MID II (e.g. delta > 25 out of 35 or 50)
        if isinstance(m1, (int, float)) and isinstance(m2, (int, float)):
            delta = abs(m1 - m2)
            max_mid = 50.0 if m1 > 35 or m2 > 35 else 35.0
            ratio_delta = delta / max_mid
            
            if ratio_delta >= 0.55 and min(m1, m2) > 0:
                anomalies.append({
                    'hall_ticket': htno,
                    'name': name,
                    'type': 'Internal Exam Score Divergence',
                    'severity': 'Warning',
                    'badge_color': '#f59e0b',
                    'details': f"Significant swing between MID I ({m1}) and MID II ({m2}) [Δ = {delta} marks]. Check for possible recording typo or student medical absence."
                })

        # Check 2: Severe Internal vs External Disparity
        # e.g., 90%+ internal marks, but scored < 20% in Semester End Exam
        if isinstance(m1, (int, float)) and isinstance(see, (int, float)) and see > 0:
            see_max = 70.0 if see > 60 else 60.0
            mid_max = 50.0 if (m1 > 35 or (m2 and m2 > 35)) else 35.0
            m2_val = m2 if isinstance(m2, (int, float)) else m1
            avg_mid = (m1 + m2_val) / 2.0
            
            mid_pct = (avg_mid / mid_max) * 100.0
            see_pct = (see / see_max) * 100.0

            if mid_pct >= 80.0 and see_pct <= 30.0:
                anomalies.append({
                    'hall_ticket': htno,
                    'name': name,
                    'type': 'Internal-External Discrepancy',
                    'severity': 'High',
                    'badge_color': '#ef4444',
                    'details': f"High Internal average ({round(mid_pct, 1)}%) contrasted with very low External score ({round(see_pct, 1)}%). Student may require remedial counseling."
                })
            elif mid_pct <= 30.0 and see_pct >= 80.0:
                anomalies.append({
                    'hall_ticket': htno,
                    'name': name,
                    'type': 'Unexpected High External Performance',
                    'severity': 'Info',
                    'badge_color': '#3b82f6',
                    'details': f"Low Internal average ({round(mid_pct, 1)}%) followed by exceptional External score ({round(see_pct, 1)}%). Marked recovery or independent study."
                })

        # Check 3: Component mark out of reasonable range
        for comp_name, val, max_lim in [('MID I', m1, 50), ('MID II', m2, 50), ('SEE', see, 70), ('Internal', int_40, 40)]:
            if isinstance(val, (int, float)) and (val < 0 or val > max_lim):
                anomalies.append({
                    'hall_ticket': htno,
                    'name': name,
                    'type': 'Mark Out of Permitted Range',
                    'severity': 'Critical',
                    'badge_color': '#dc2626',
                    'details': f"{comp_name} score ({val}) exceeds valid bounds [0, {max_lim}]."
                })

    return {
        'total_anomalies': len(anomalies),
        'anomalies': anomalies
    }
