"""
Calculation Engine for 50-50 Attainment (MR25 Regulations).
Implements institutional formulas:
  - MID I Max: 40 (Formative: 10, Subjective: 25, Assignment: 5)
  - MID II Max: 40 (Formative: 10, Subjective: 25, Assignment: 5)
  - PPT Max: 10 (2 marks per CO)
  - SEE Part A Max: 50 (10 marks per CO)
  - Total Scaled: TS = ROUND((MID/16)*40 + (PPT/2)*10 + (SEE/10)*50, 0)
  - Attainment Level: AW = 3 (if TS >= 60), 2 (if 50 <= TS < 60), 1 (if TS < 50)
"""

import math
from functools import lru_cache
from apps.core.excel_utils import excel_round

# Question max marks specifications for 50-50 (MR25)
# MID I: FA 1&2(4), FA 3&4(4), FA 5(2), Q1(5), Q2(5), Q3(5), Q4(5), Q5(5), Ass1,2(2), Ass3,4(2), Ass5(1)
MID1_Q_MAX = [4, 4, 2, 5, 5, 5, 5, 5, 2, 2, 1]  # Sum = 40

# MID II: FA 6(2), FA 7&8(4), FA 9&10(4), Q1(5), Q2(5), Q3(5), Q4(5), Q5(5), Ass1(1), Ass2,3(2), Ass4,5(2)
MID2_Q_MAX = [2, 4, 4, 5, 5, 5, 5, 5, 1, 2, 2]  # Sum = 40

# PPT Viva: CO1(2), CO2(2), CO3(2), CO4(2), CO5(2)
PPT_Q_MAX = [2, 2, 2, 2, 2]                     # Sum = 10

# SEE Part A: Q1/Q2(10), Q3/Q4(10), Q5/Q6(10), Q7/Q8(10), Q9/Q10(10)
SEE_Q_MAX = [10, 10, 10, 10, 10]                # Sum = 50


@lru_cache(maxsize=4096)
def _distribute_marks_cached(total_int, max_marks):
    total_max = sum(max_marks)
    if total_max == 0 or total_int <= 0:
        return (0,) * len(max_marks)
    if total_int >= total_max:
        return tuple(max_marks)

    exact = [total_int * (m / total_max) for m in max_marks]
    floors = [math.floor(e) for e in exact]
    remainder_needed = int(round(total_int - sum(floors)))

    diffs = [(exact[i] - floors[i], max_marks[i], -i, i) for i in range(len(max_marks))]
    diffs.sort(reverse=True)

    for i in range(remainder_needed):
        idx = diffs[i][3]
        floors[idx] += 1

    for i in range(len(floors)):
        floors[i] = min(floors[i], max_marks[i])

    return tuple(floors)


def distribute_marks_proportional(total, max_marks):
    """
    Distributes a total score across component questions proportionally based on weights.
    Uses the largest remainder method with capacity constraints:
      1. sum(allocated) == total
      2. 0 <= allocated[i] <= max_marks[i]
    """
    total_max = sum(max_marks)
    total_int = max(0, min(int(round(total)) if isinstance(total, (int, float)) else 0, total_max))
    return list(_distribute_marks_cached(total_int, tuple(max_marks)))


def distribute_mid1(total):
    """Distribute MID I total score out of 40."""
    return distribute_marks_proportional(total, MID1_Q_MAX)


def distribute_mid2(total):
    """Distribute MID II total score out of 40."""
    return distribute_marks_proportional(total, MID2_Q_MAX)


def distribute_ppt(total):
    """Distribute PPT total score out of 10."""
    return distribute_marks_proportional(total, PPT_Q_MAX)


def distribute_see(total):
    """Distribute SEE total score out of 50."""
    return distribute_marks_proportional(total, SEE_Q_MAX)


def compute_student_co_components(m1_q, m2_q, ppt_q, see_q):
    """
    Computes component marks (MID out of 16, PPT out of 2, SEE out of 10),
    Total Scaled (TS out of 100), and Attainment Level (AW 1-3) for all 5 COs.
    """
    # CO1: MID = K + N + O + S | PPT = AI | SEE = AO
    co1_mid = m1_q[0] + m1_q[3] + m1_q[4] + m1_q[8]
    co1_ppt = ppt_q[0]
    co1_see = see_q[0]

    # CO2: MID = L + P + Q + T | PPT = AJ | SEE = AP
    co2_mid = m1_q[1] + m1_q[5] + m1_q[6] + m1_q[9]
    co2_ppt = ppt_q[1]
    co2_see = see_q[1]

    # CO3: MID = M + R + U + W + Z + AE | PPT = AK | SEE = AQ
    co3_mid = m1_q[2] + m1_q[7] + m1_q[10] + m2_q[0] + m2_q[3] + m2_q[8]
    co3_ppt = ppt_q[2]
    co3_see = see_q[2]

    # CO4: MID = X + AA + AB + AF | PPT = AL | SEE = AR
    co4_mid = m2_q[1] + m2_q[4] + m2_q[5] + m2_q[9]
    co4_ppt = ppt_q[3]
    co4_see = see_q[3]

    # CO5: MID = Y + AC + AD + AG | PPT = AM | SEE = AS
    co5_mid = m2_q[2] + m2_q[6] + m2_q[7] + m2_q[10]
    co5_ppt = ppt_q[4]
    co5_see = see_q[4]

    mids = [co1_mid, co2_mid, co3_mid, co4_mid, co5_mid]
    ppts = [co1_ppt, co2_ppt, co3_ppt, co4_ppt, co5_ppt]
    sees = [co1_see, co2_see, co3_see, co4_see, co5_see]

    ts_list = []
    aw_list = []

    for m, p, s in zip(mids, ppts, sees):
        # TS = ROUND((MID/16)*40 + (PPT/2)*10 + (SEE/10)*50, 0)
        ts_val = excel_round((m / 16.0) * 40.0 + (p / 2.0) * 10.0 + (s / 10.0) * 50.0, 0)
        if ts_val >= 60:
            aw_val = 3
        elif ts_val >= 50:
            aw_val = 2
        else:
            aw_val = 1
        ts_list.append(ts_val)
        aw_list.append(aw_val)

    return {
        'mids': mids,
        'ppts': ppts,
        'sees': sees,
        'ts': ts_list,
        'aw': aw_list
    }


def calculate_attainment_stats_50_50(students, config):
    """
    Computes course-level CO attainment distributions, percentages,
    and PO/PSO weighted attainments for mode 50-50.
    """
    N = len(students)
    if N == 0:
        return {}, {}

    co_stats = {}
    for co_idx in range(1, 6):
        levels = []
        for s in students:
            aw_vals = s.get('aw_list')
            if aw_vals is not None:
                levels.append(aw_vals[co_idx - 1])
            else:
                m1_q = s.get('mid1_q_wise') or distribute_mid1(s.get('mid1', 0))
                m2_q = s.get('mid2_q_wise') or distribute_mid2(s.get('mid2', 0))
                ppt_q = s.get('ppt_q_wise') or distribute_ppt(s.get('ppt', 10))
                see_q = s.get('see_q_wise') or distribute_see(s.get('see', 0))
                res = compute_student_co_components(m1_q, m2_q, ppt_q, see_q)
                levels.append(res['aw'][co_idx - 1])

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

    po_stats = {}
    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]

    def _norm_po_key(k):
        return str(k).upper().replace('-', '').replace(' ', '').replace('_', '')

    mapping = config.co_po_mapping or {}
    for po in po_labels:
        norm_po = _norm_po_key(po)
        numerator = 0.0
        denominator = 0.0
        for co_idx in range(1, 6):
            co_key = f"CO{co_idx}"
            attained_co = co_stats[co_key]["avg_attainment"]
            co_map = mapping.get(co_key, {})
            norm_co_map = {_norm_po_key(k): v for k, v in co_map.items()}
            weight = norm_co_map.get(norm_po)

            if weight is not None and str(weight).strip() != "" and str(weight).lower() != "none":
                try:
                    w_val = float(weight)
                    numerator += attained_co * w_val
                    denominator += w_val
                except (ValueError, TypeError):
                    pass

        if denominator == 0.0:
            po_stats[po] = 0.0
        else:
            po_stats[po] = numerator / denominator

    return co_stats, po_stats
