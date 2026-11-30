"""
Independent Reference Calculation Engine for Attainment Automation Audit.
This module does NOT call or import any production calculation engines.
It implements the institutional mathematics from first principles to provide
an uncompromised, objective baseline for verification.
"""

import math

def approx_equal(val1, val2, tolerance=0.01):
    """Checks if two values are equal within acceptable numerical tolerance."""
    if val1 is None or val2 is None:
        return val1 == val2
    return abs(float(val1) - float(val2)) <= tolerance


def ref_proportional_distribution(total, max_marks):
    """
    Independent largest-remainder proportional distribution.
    Guarantees sum == total, and 0 <= allocated[i] <= max_marks[i].
    """
    M = sum(max_marks)
    if total <= 0 or M <= 0:
        return [0] * len(max_marks)
    if total >= M:
        return list(max_marks)

    raw = [(total * m) / M for m in max_marks]
    floors = [math.floor(r) for r in raw]
    remainder_needed = int(round(total - sum(floors)))

    remainders = [(raw[i] - floors[i], max_marks[i], -i, i) for i in range(len(max_marks))]
    remainders.sort(reverse=True)

    for i in range(remainder_needed):
        idx = remainders[i][3]
        floors[idx] += 1

    for i in range(len(floors)):
        floors[i] = min(floors[i], max_marks[i])

    return floors


# ==============================================================================
# 1. Reference 70-30 Engine
# ==============================================================================
MID1_MAX_7030 = [8, 8, 4, 5, 5, 5, 5, 5, 2, 2, 1]  # Sum = 50
MID2_MAX_7030 = [4, 8, 8, 5, 5, 5, 5, 5, 1, 2, 2]  # Sum = 50
SEE_MAX_7030 = [14, 14, 14, 14, 14]                 # Sum = 70

def ref_calc_70_30_student(mid1, mid2, see):
    """Computes reference 70-30 marks and attainment levels for a student."""
    m1 = ref_proportional_distribution(mid1, MID1_MAX_7030)
    m2 = ref_proportional_distribution(mid2, MID2_MAX_7030)
    s = ref_proportional_distribution(see, SEE_MAX_7030)

    # Question groupings to COs
    co_mid = [
        m1[0] + m1[3] + m1[4] + m1[8],                  # CO1: 8+5+5+2 = 20
        m1[1] + m1[5] + m1[6] + m1[9],                  # CO2: 8+5+5+2 = 20
        m1[2] + m1[7] + m1[10] + m2[0] + m2[3] + m2[8],# CO3: 4+5+1 + 4+5+1 = 20
        m2[1] + m2[4] + m2[5] + m2[9],                  # CO4: 8+5+5+2 = 20
        m2[2] + m2[6] + m2[7] + m2[10],                 # CO5: 8+5+5+2 = 20
    ]
    co_see = s  # Each out of 14

    ts = []
    aw = []
    for mid_m, see_m in zip(co_mid, co_see):
        # TS = Round((MID/20)*30 + (SEE/14)*70, 0)
        score = math.floor((mid_m / 20.0) * 30.0 + (see_m / 14.0) * 70.0 + 0.5)
        level = 3 if score >= 60 else (2 if score >= 50 else 1)
        ts.append(int(score))
        aw.append(level)

    return {
        'mid1_dist': m1,
        'mid2_dist': m2,
        'see_dist': s,
        'co_mid': co_mid,
        'co_see': co_see,
        'ts': ts,
        'aw': aw
    }


def ref_calc_70_30_course(students_records, po_mapping=None):
    """Computes course-level CO attainment, percentages, and PO attainments for 70-30."""
    N = len(students_records)
    if N == 0:
        return {'co_stats': {}, 'po_stats': {}}

    student_results = [ref_calc_70_30_student(r['mid1'], r['mid2'], r['see']) for r in students_records]

    co_stats = {}
    for co_idx in range(5):
        levels = [res['aw'][co_idx] for res in student_results]
        c1 = levels.count(1)
        c2 = levels.count(2)
        c3 = levels.count(3)
        avg_att = sum(levels) / N
        co_stats[f"CO{co_idx+1}"] = {
            'avg_attainment': avg_att,
            'lvl1_count': c1,
            'lvl1_pct': (c1 / N) * 100.0,
            'lvl2_count': c2,
            'lvl2_pct': (c2 / N) * 100.0,
            'lvl3_count': c3,
            'lvl3_pct': (c3 / N) * 100.0,
        }

    po_stats = {}
    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    if po_mapping:
        for po in po_labels:
            num = 0.0
            den = 0.0
            for co_idx in range(5):
                co_k = f"CO{co_idx+1}"
                att = co_stats[co_k]['avg_attainment']
                w = po_mapping.get(co_k, {}).get(po)
                if w is not None and str(w).strip() not in ('', 'None'):
                    w_float = float(w)
                    num += att * w_float
                    den += w_float
            po_stats[po] = (num / den) if den > 0 else 0.0

    return {
        'student_results': student_results,
        'co_stats': co_stats,
        'po_stats': po_stats
    }


# ==============================================================================
# 2. Reference 60-40 Engine
# ==============================================================================
MID1_MAX_6040 = [4, 4, 2, 4, 4, 4, 4, 4, 2, 2, 1]  # Sum = 35
MID2_MAX_6040 = [2, 4, 4, 4, 4, 4, 4, 4, 1, 2, 2]  # Sum = 35
SEE_MAX_A_6040 = [2, 2, 2, 2, 2]                   # Sum = 10
SEE_MAX_B_6040 = [10, 10, 10, 10, 10]               # Sum = 50

def ref_calc_60_40_student(mid1, mid2, ppt, see):
    """Computes reference 60-40 marks and attainment levels for a student."""
    avg_mids = math.floor((mid1 + mid2) / 2.0 + 0.5)
    total_internal = avg_mids + ppt

    m1 = ref_proportional_distribution(mid1, MID1_MAX_6040)
    m2 = ref_proportional_distribution(mid2, MID2_MAX_6040)
    see_alloc = ref_proportional_distribution(see, SEE_MAX_A_6040 + SEE_MAX_B_6040)
    see_a = see_alloc[:5]
    see_b = see_alloc[5:]
    ppt_per_co = math.floor(ppt / 5.0 + 0.5)

    co_mid = [
        m1[0] + m1[3] + m1[4] + m1[8] + ppt_per_co,                  # CO1: 4+4+4+2 + 1 = 15
        m1[1] + m1[5] + m1[6] + m1[9] + ppt_per_co,                  # CO2: 4+4+4+2 + 1 = 15
        m1[2] + m1[7] + m1[10] + m2[0] + m2[3] + m2[8] + ppt_per_co,# CO3: 2+4+1 + 2+4+1 + 1 = 15
        m2[1] + m2[4] + m2[5] + m2[9] + ppt_per_co,                  # CO4: 4+4+4+2 + 1 = 15
        m2[2] + m2[6] + m2[7] + m2[10] + ppt_per_co,                 # CO5: 4+4+4+2 + 1 = 15
    ]
    co_see = [see_a[i] + see_b[i] for i in range(5)]  # Each out of 12

    ts = []
    aw = []
    for mid_m, see_m in zip(co_mid, co_see):
        score = math.floor((mid_m / 15.0) * 40.0 + (see_m / 12.0) * 60.0 + 0.5)
        level = 3 if score >= 60 else (2 if score >= 50 else 1)
        ts.append(int(score))
        aw.append(level)

    return {
        'avg_mids': avg_mids,
        'total_internal': total_internal,
        'co_mid': co_mid,
        'co_see': co_see,
        'ts': ts,
        'aw': aw
    }


def ref_calc_60_40_course(students_records, survey_values, po_mapping=None):
    """Computes course-level direct, survey, 80:20 final and PO attainments for 60-40."""
    N = len(students_records)
    if N == 0:
        return {'co_summary': {}, 'po_stats': {}}

    student_results = [ref_calc_60_40_student(r['mid1'], r['mid2'], r.get('ppt', 5), r['see']) for r in students_records]

    co_summary = {}
    for co_idx in range(5):
        co_k = f"CO{co_idx+1}"
        levels = [res['aw'][co_idx] for res in student_results]
        direct = sum(levels) / N
        survey = float(survey_values.get(co_k, 0.0))
        final = round(0.8 * direct + 0.2 * survey, 2)
        co_summary[co_k] = {
            'direct': round(direct, 2),
            'survey': survey,
            'final': final,
            'lvl1_count': levels.count(1),
            'lvl2_count': levels.count(2),
            'lvl3_count': levels.count(3),
        }

    po_stats = {}
    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    if po_mapping:
        for po in po_labels:
            norm_po = po.replace('-', '').replace(' ', '').upper()
            num = 0.0
            den = 0.0
            for co_idx in range(5):
                co_k = f"CO{co_idx+1}"
                final_co = co_summary[co_k]['final']
                
                # Check mapping
                row_map = po_mapping.get(co_k, {})
                w = None
                for k, v in row_map.items():
                    if k.replace('-', '').replace(' ', '').upper() == norm_po:
                        w = v
                        break
                if w is not None and str(w).strip() not in ('', 'None'):
                    w_float = float(w)
                    num += final_co * w_float
                    den += w_float
            po_stats[po] = round(num / den, 2) if den > 0 else 0.0

    return {
        'student_results': student_results,
        'co_summary': co_summary,
        'po_stats': po_stats
    }


# ==============================================================================
# 3. Reference Lab Engine
# ==============================================================================
def ref_calc_lab_student(int_40, end_sem_60):
    """Computes reference Lab marks and attainment level for a student."""
    comp = math.floor(int_40 / 4.0 + 0.5)
    total_mark = math.floor(4 * comp + end_sem_60 + 0.5)
    
    # Lab Threshold Rubric: >=80 is Level 3, >=60 is Level 2, <60 is Level 1
    if total_mark >= 80:
        lvl = 3
    elif total_mark >= 60:
        lvl = 2
    else:
        lvl = 1

    return {
        'comp': comp,
        'total_mark': total_mark,
        'level': lvl
    }


def ref_calc_lab_course(students_records, survey_values, po_mapping=None):
    """Computes course-level direct, survey, 80:20 final and PO attainments for Lab."""
    N = len(students_records)
    if N == 0:
        return {'co_summary': {}, 'po_stats': {}}

    student_results = [ref_calc_lab_student(r['int_40'], r['end_sem_60']) for r in students_records]
    direct_avg = sum(s['level'] for s in student_results) / N

    co_summary = {}
    for co_idx in range(5):
        co_k = f"CO{co_idx+1}"
        survey = float(survey_values.get(co_k, 0.0))
        final = 0.8 * direct_avg + 0.2 * survey
        co_summary[co_k] = {
            'direct': round(direct_avg, 4),
            'survey': round(survey, 4),
            'final': round(final, 4),
        }

    po_stats = {}
    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    if po_mapping:
        for po in po_labels:
            norm_po = po.replace('-', '').replace(' ', '').upper()
            num = 0.0
            den = 0.0
            for co_idx in range(5):
                co_k = f"CO{co_idx+1}"
                final_co = co_summary[co_k]['final']
                row_map = po_mapping.get(co_k, {})
                w = None
                for k, v in row_map.items():
                    if k.replace('-', '').replace(' ', '').upper() == norm_po:
                        w = v
                        break
                if w is not None and str(w).strip() not in ('', 'None'):
                    w_float = float(w)
                    num += final_co * w_float
                    den += w_float
            po_stats[po] = round(num / den, 2) if den > 0 else 0.0

    return {
        'student_results': student_results,
        'direct_avg': round(direct_avg, 4),
        'co_summary': co_summary,
        'po_stats': po_stats
    }


# ==============================================================================
# 4. Reference 50-50 Engine (MR25 Regulations)
# ==============================================================================
MID1_MAX_5050 = [4, 4, 2, 5, 5, 5, 5, 5, 2, 2, 1]  # Sum = 40
MID2_MAX_5050 = [2, 4, 4, 5, 5, 5, 5, 5, 1, 2, 2]  # Sum = 40
PPT_MAX_5050 = [2, 2, 2, 2, 2]                     # Sum = 10
SEE_MAX_5050 = [10, 10, 10, 10, 10]                # Sum = 50


def ref_calc_50_50_student(mid1, mid2, ppt=10, see=0, m1_q=None, m2_q=None, ppt_q=None, see_q=None):
    """Computes reference 50-50 marks and attainment levels for a student under MR25."""
    m1 = m1_q if m1_q is not None else ref_proportional_distribution(mid1, MID1_MAX_5050)
    m2 = m2_q if m2_q is not None else ref_proportional_distribution(mid2, MID2_MAX_5050)
    p = ppt_q if ppt_q is not None else ref_proportional_distribution(ppt, PPT_MAX_5050)
    s = see_q if see_q is not None else ref_proportional_distribution(see, SEE_MAX_5050)

    co_mid = [
        m1[0] + m1[3] + m1[4] + m1[8],                  # CO1: 4+5+5+2 = 16
        m1[1] + m1[5] + m1[6] + m1[9],                  # CO2: 4+5+5+2 = 16
        m1[2] + m1[7] + m1[10] + m2[0] + m2[3] + m2[8],# CO3: 2+5+1 + 2+5+1 = 16
        m2[1] + m2[4] + m2[5] + m2[9],                  # CO4: 4+5+5+2 = 16
        m2[2] + m2[6] + m2[7] + m2[10],                 # CO5: 4+5+5+2 = 16
    ]
    co_ppt = p
    co_see = s

    ts = []
    aw = []
    for mid_m, ppt_m, see_m in zip(co_mid, co_ppt, co_see):
        # TS = Round((MID/16)*40 + (PPT/2)*10 + (SEE/10)*50, 0)
        score = int(round((mid_m / 16.0) * 40.0 + (ppt_m / 2.0) * 10.0 + (see_m / 10.0) * 50.0 + 1e-9))
        level = 3 if score >= 60 else (2 if score >= 50 else 1)
        ts.append(score)
        aw.append(level)

    return {
        'mid1_dist': m1,
        'mid2_dist': m2,
        'ppt_dist': p,
        'see_dist': s,
        'co_mid': co_mid,
        'co_ppt': co_ppt,
        'co_see': co_see,
        'ts': ts,
        'aw': aw
    }


def ref_calc_50_50_course(students_records, po_mapping=None):
    """Computes course-level CO attainment, percentages, and PO attainments for 50-50."""
    N = len(students_records)
    if N == 0:
        return {'co_stats': {}, 'po_stats': {}}

    student_results = [
        ref_calc_50_50_student(
            r.get('mid1', 0),
            r.get('mid2', 0),
            r.get('ppt', 10),
            r.get('see', 0),
            m1_q=r.get('mid1_q_wise'),
            m2_q=r.get('mid2_q_wise'),
            ppt_q=r.get('ppt_q_wise'),
            see_q=r.get('see_q_wise')
        )
        for r in students_records
    ]

    co_stats = {}
    for co_idx in range(5):
        levels = [res['aw'][co_idx] for res in student_results]
        c1 = levels.count(1)
        c2 = levels.count(2)
        c3 = levels.count(3)
        co_k = f"CO{co_idx+1}"
        co_stats[co_k] = {
            'avg_attainment': sum(levels) / N,
            'lvl1_count': c1,
            'lvl1_pct': (c1 / N) * 100,
            'lvl2_count': c2,
            'lvl2_pct': (c2 / N) * 100,
            'lvl3_count': c3,
            'lvl3_pct': (c3 / N) * 100,
        }

    po_stats = {}
    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    if po_mapping:
        for po in po_labels:
            norm_po = po.replace('-', '').replace(' ', '').upper()
            num = 0.0
            den = 0.0
            for co_idx in range(5):
                co_k = f"CO{co_idx+1}"
                attained_co = co_stats[co_k]['avg_attainment']
                row_map = po_mapping.get(co_k, {})
                w = None
                for k, v in row_map.items():
                    if k.replace('-', '').replace(' ', '').upper() == norm_po:
                        w = v
                        break
                if w is not None and str(w).strip() not in ('', 'None'):
                    try:
                        w_float = float(w)
                        num += attained_co * w_float
                        den += w_float
                    except (ValueError, TypeError):
                        pass
            po_stats[po] = (num / den) if den > 0 else 0.0

    return {
        'student_results': student_results,
        'co_stats': co_stats,
        'po_stats': po_stats
    }
