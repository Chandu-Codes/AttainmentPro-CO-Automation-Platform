"""
Predictive Analytics & Early At-Risk Detection Module.
Evaluates student marks, predicts final attainment level, and identifies
vulnerable students requiring targeted academic intervention before semester completion.
"""

import numpy as np


def predict_student_risk(students_data, mode='70_30'):
    """
    Evaluates students and identifies early at-risk indicators.
    
    Args:
        students_data: List of student dictionaries containing 'sno' / 's_no',
                       'hall_ticket' / 'reg_no', 'name', 'mid1', 'mid2', 'see' / 'end_sem',
                       and computed CO values if available.
                       
    Returns:
        dict: Risk statistics, list of high/moderate risk students, and intervention recommendations.
    """
    if not students_data:
        return {
            'summary': {'high_risk': 0, 'moderate_risk': 0, 'low_risk': 0, 'total': 0},
            'at_risk_students': [],
            'co_risk_distribution': {}
        }

    at_risk_list = []
    counts = {'high_risk': 0, 'moderate_risk': 0, 'low_risk': 0}
    co_struggle_counts = {f'CO{i}': 0 for i in range(1, 6)}

    for s in students_data:
        htno = s.get('hall_ticket') or s.get('hall_ticket_no') or s.get('reg_no') or 'UNKNOWN'
        name = s.get('name') or s.get('student_name') or 'Student'
        
        # Extract CO TS scores (0 to 100) or calculate proxy from mid/see
        co_scores = []
        if s.get('ts_list') and len(s.get('ts_list')) == 5:
            co_scores = [float(v) for v in s['ts_list']]
        else:
            for i in range(1, 6):
                co_key = f'co{i}_ts'
                if co_key in s:
                    co_scores.append(float(s[co_key]))
                elif f'CO{i}' in s and isinstance(s[f'CO{i}'], (int, float)):
                    co_scores.append(float(s[f'CO{i}']))

        # If individual CO scores not present, approximate normalized 0-100 score from available marks
        if len(co_scores) < 5:
            m1 = float(s.get('mid1') or s.get('int_40') or 0)
            m2 = float(s.get('mid2') or m1)
            ppt = float(s.get('ppt') or 10.0)
            see = float(s.get('see') or s.get('end_sem_60') or 0)
            if mode == '70_30':
                avg_mid = (m1 + m2) / 2.0
                mid_scaled = (avg_mid / 50.0) * 30.0
                see_scaled = (see / 70.0) * 70.0
                proxy_score = mid_scaled + see_scaled
            elif mode == '60_40':
                avg_mid = (m1 + m2) / 2.0
                proxy_score = (avg_mid / 35.0) * 40.0 + (see / 60.0) * 60.0
            elif mode == '50_50':
                avg_mid = (m1 + m2) / 2.0
                proxy_score = (avg_mid / 40.0) * 40.0 + (ppt / 10.0) * 10.0 + (see / 50.0) * 50.0
            else:  # LAB
                proxy_score = m1 + see
            proxy_score = min(100.0, max(0.0, proxy_score))
            co_scores = [proxy_score] * 5

        mean_score = float(np.mean(co_scores))
        min_score = float(np.min(co_scores))
        weakest_co_idx = int(np.argmin(co_scores)) + 1
        weakest_co = f'CO{weakest_co_idx}'

        # Risk Classification Logic
        # Level 1 is < 50%, Level 2 is 50-59%, Level 3 is >= 60%
        level1_cos = sum(1 for sc in co_scores if sc < 50)
        level2_cos = sum(1 for sc in co_scores if 50 <= sc < 60)

        if level1_cos >= 2 or mean_score < 48:
            risk_category = 'High Risk'
            risk_badge = 'Critical Attention'
            risk_color = '#ef4444' # Red
            counts['high_risk'] += 1
            priority = 1
        elif level1_cos == 1 or level2_cos >= 2 or mean_score < 58:
            risk_category = 'Moderate Risk'
            risk_badge = 'Borderline Vulnerable'
            risk_color = '#f59e0b' # Amber
            counts['moderate_risk'] += 1
            priority = 2
        else:
            risk_category = 'Low Risk'
            risk_badge = 'On Track (Level 3)'
            risk_color = '#10b981' # Green
            counts['low_risk'] += 1
            priority = 3

        if risk_category in ['High Risk', 'Moderate Risk']:
            co_struggle_counts[weakest_co] += 1
            
            # Action suggestion based on weakest outcome
            action = f"Targeted coaching in {weakest_co} concepts; review Mid-Exam answer script and assign remedial practice problems."
            
            at_risk_list.append({
                'hall_ticket': htno,
                'name': name,
                'mean_score': round(mean_score, 1),
                'min_score': round(min_score, 1),
                'weakest_co': weakest_co,
                'level1_count': level1_cos,
                'risk_category': risk_category,
                'risk_badge': risk_badge,
                'risk_color': risk_color,
                'priority': priority,
                'recommended_action': action,
                'co_scores': [round(sc, 1) for sc in co_scores]
            })

    # Sort at-risk students by priority (High Risk first), then by lowest mean score
    at_risk_list.sort(key=lambda x: (x['priority'], x['mean_score']))

    total = len(students_data)
    summary = {
        'total': total,
        'high_risk': counts['high_risk'],
        'high_risk_pct': round((counts['high_risk'] / total) * 100, 1) if total else 0,
        'moderate_risk': counts['moderate_risk'],
        'moderate_risk_pct': round((counts['moderate_risk'] / total) * 100, 1) if total else 0,
        'low_risk': counts['low_risk'],
        'low_risk_pct': round((counts['low_risk'] / total) * 100, 1) if total else 0,
    }

    return {
        'summary': summary,
        'at_risk_students': at_risk_list,
        'co_struggle_distribution': co_struggle_counts
    }
