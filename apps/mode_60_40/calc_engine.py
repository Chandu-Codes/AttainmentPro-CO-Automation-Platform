"""CO Attainment calculation engine - computes all values from raw marks."""
import math
from functools import lru_cache


def excel_round(val, decimals=0):
    """Excel-compatible ROUND function (round half away from zero)."""
    if val is None:
        return 0
    factor = 10 ** decimals
    if val >= 0:
        res = math.floor(val * factor + 0.5)
    else:
        res = math.ceil(val * factor - 0.5)
    return res / factor if decimals > 0 else int(res)


def calc_avg_mids(mid1, mid2):
    """Average of MID I and MID II, rounded like Excel =ROUND((D+E)/2,0)."""
    if isinstance(mid1, str) or isinstance(mid2, str):
        m1 = 0 if isinstance(mid1, str) else mid1
        m2 = 0 if isinstance(mid2, str) else mid2
        return excel_round((m1 + m2) / 2)
    return excel_round((mid1 + mid2) / 2)


def calc_total_internal(avg_mids, ppt):
    """Total Internal = Average of Mids + PPT."""
    return avg_mids + ppt


@lru_cache(maxsize=4096)
def _reconcile_marks_cached(total_int, max_marks):
    m_sum = sum(max_marks)
    if total_int <= 0 or m_sum <= 0:
        return (0,) * len(max_marks)
    if total_int >= m_sum:
        return tuple(max_marks)

    raw = [(total_int / m_sum) * m for m in max_marks]
    base = [int(r) for r in raw]
    remainders = [r - b for r, b in zip(raw, base)]
    deficit = total_int - sum(base)

    # Sort indices by remainder descending, then by larger max_mark, then original index
    indices = sorted(range(len(max_marks)), key=lambda i: (remainders[i], max_marks[i], -i), reverse=True)
    allocated = list(base)
    for idx in indices:
        if deficit <= 0:
            break
        if allocated[idx] < max_marks[idx]:
            allocated[idx] += 1
            deficit -= 1

    if deficit > 0:
        for idx in range(len(max_marks)):
            while deficit > 0 and allocated[idx] < max_marks[idx]:
                allocated[idx] += 1
                deficit -= 1

    return tuple(allocated)


def reconcile_marks(total, max_marks):
    """Dynamically allocate a total score across component questions proportionally,
    guaranteeing that:
    1. sum(components) == total
    2. 0 <= component <= max_mark for every component
    3. Allocations adhere to the largest remainder principle with capacity constraints.
    """
    total_int = int(excel_round(total)) if total is not None else 0
    return list(_reconcile_marks_cached(total_int, tuple(max_marks)))


def distribute_mid1_marks(mid1_total, max_marks=None):
    """Distribute MID-I marks (out of 35) into question-wise CO marks matching total exactly."""
    if max_marks is None:
        max_marks = [4, 4, 2, 4, 4, 4, 4, 4, 2, 2, 1]
    return reconcile_marks(mid1_total, max_marks)


def distribute_mid2_marks(mid2_total, max_marks=None):
    """Distribute MID-II marks (out of 35) into question-wise CO marks matching total exactly."""
    if max_marks is None:
        max_marks = [2, 4, 4, 4, 4, 4, 4, 4, 1, 2, 2]
    return reconcile_marks(mid2_total, max_marks)


def distribute_see_marks(see_total, max_marks_a=None, max_marks_b=None):
    """Distribute SEE marks into Part A and Part B question-wise marks matching total exactly."""
    if max_marks_a is None:
        max_marks_a = [2, 2, 2, 2, 2]
    if max_marks_b is None:
        max_marks_b = [10, 10, 10, 10, 10]
    all_maxes = max_marks_a + max_marks_b
    allocated = reconcile_marks(see_total, all_maxes)
    return allocated[:len(max_marks_a)], allocated[len(max_marks_a):]


def distribute_ppt_marks(ppt):
    """PPT viva distributed equally across all 5 COs. Each out of 1."""
    return [excel_round(ppt / 5)] * 5


def compute_co_values(student):
    """Compute all CO attainment values for a single student.

    Returns dict with all computed columns matching the Excel layout.
    """
    mid1 = student['mid1'] if not isinstance(student['mid1'], str) else 0
    mid2 = student['mid2'] if not isinstance(student['mid2'], str) else 0
    ppt = student['ppt'] if not isinstance(student['ppt'], str) else 5
    see_raw = student.get('see_raw', student['see'])
    see = 0 if (isinstance(see_raw, str) and see_raw.strip().upper() == 'AB') else student['see']

    avg_mids = calc_avg_mids(mid1, mid2)
    total_internal = calc_total_internal(avg_mids, ppt)

    # MID-I distribution (V = mid1 total)
    m1 = distribute_mid1_marks(mid1)
    # K,L,M, N,O,P,Q,R, S,T,U
    v_total = mid1  # V13 column = sum of all mid1 parts = mid1

    # MID-II distribution (AH = mid2 total)
    m2 = distribute_mid2_marks(mid2)
    ah_total = mid2

    # SEE distribution
    see_a, see_b = distribute_see_marks(see)
    as_total = see  # AS column = SEE total

    # PPT distribution
    ppt_dist = distribute_ppt_marks(ppt)

    # CO1: MID = K + N + O + S + AT,  SEE = AI + AN
    co1_mid = m1[0] + m1[3] + m1[4] + m1[8] + ppt_dist[0]
    co1_see = see_a[0] + see_b[0]

    # CO2: MID = L + P + Q + T + AU,  SEE = AJ + AO
    co2_mid = m1[1] + m1[5] + m1[6] + m1[9] + ppt_dist[1]
    co2_see = see_a[1] + see_b[1]

    # CO3: MID = M + R + U + W + Z + AE + AV,  SEE = AK + AP
    co3_mid = m1[2] + m1[7] + m1[10] + m2[0] + m2[3] + m2[8] + ppt_dist[2]
    co3_see = see_a[2] + see_b[2]

    # CO4: MID = X + AA + AB + AF + AW,  SEE = AL + AQ
    co4_mid = m2[1] + m2[4] + m2[5] + m2[9] + ppt_dist[3]
    co4_see = see_a[3] + see_b[3]

    # CO5: MID = Y + AC + AD + AG + AX,  SEE = AM + AR
    co5_mid = m2[2] + m2[6] + m2[7] + m2[10] + ppt_dist[4]
    co5_see = see_a[4] + see_b[4]

    # TS = ROUND((MID/15)*40 + (SEE/12)*60, 0)
    def calc_ts(mid_val, see_val):
        if mid_val == 0 and see_val == 0:
            return 0
        return excel_round((mid_val / 15) * 40 + (see_val / 12) * 60)

    # AW (attainment level): >=60 => 3, >=50 => 2, <50 => 1
    def calc_aw(ts):
        if ts >= 60:
            return 3
        elif ts >= 50:
            return 2
        else:
            return 1

    co_data = {}
    for i, (mid_v, see_v, prefix) in enumerate([
        (co1_mid, co1_see, 'co1'),
        (co2_mid, co2_see, 'co2'),
        (co3_mid, co3_see, 'co3'),
        (co4_mid, co4_see, 'co4'),
        (co5_mid, co5_see, 'co5'),
    ]):
        ts = calc_ts(mid_v, see_v)
        aw = calc_aw(ts)
        co_data[f'{prefix}_mid'] = mid_v
        co_data[f'{prefix}_see'] = see_v
        co_data[f'{prefix}_ts'] = ts
        co_data[f'{prefix}_aw'] = aw

    return {
        'avg_mids': avg_mids,
        'total_internal': total_internal,
        'mid1_dist': m1,
        'v_total': v_total,
        'mid2_dist': m2,
        'ah_total': ah_total,
        'see_a': see_a,
        'see_b': see_b,
        'as_total': as_total,
        'ppt_dist': ppt_dist,
        **co_data,
    }


def compute_summary(all_co_data, total_students, survey_values):
    """Compute summary rows: averages, survey, and final 80-20 attainment.

    survey_values: dict with keys 'co1'..'co5' containing float values.
    """
    co_keys = ['co1', 'co2', 'co3', 'co4', 'co5']
    n = total_students

    summary = {}
    for co in co_keys:
        ts_sum = sum(d[f'{co}_ts'] for d in all_co_data)
        aw_sum = sum(d[f'{co}_aw'] for d in all_co_data)
        summary[f'{co}_ts_avg'] = round(ts_sum / n, 2) if n else 0
        summary[f'{co}_aw_avg'] = round(aw_sum / n, 2) if n else 0

        # Count levels
        levels = [d[f'{co}_aw'] for d in all_co_data]
        summary[f'{co}_l1_count'] = levels.count(1)
        summary[f'{co}_l2_count'] = levels.count(2)
        summary[f'{co}_l3_count'] = levels.count(3)
        summary[f'{co}_l1_pct'] = round((levels.count(1) / n) * 100, 1) if n else 0
        summary[f'{co}_l2_pct'] = round((levels.count(2) / n) * 100, 1) if n else 0
        summary[f'{co}_l3_pct'] = round((levels.count(3) / n) * 100, 1) if n else 0

    # Survey values and 80-20 attainment
    for co in co_keys:
        sv = survey_values.get(co, 0)
        aw_sum = sum(d[f'{co}_aw'] for d in all_co_data)
        direct = (aw_sum / n) if n else 0.0
        summary[f'{co}_survey'] = sv
        summary[f'{co}_final_exact'] = 0.8 * direct + 0.2 * sv
        summary[f'{co}_final'] = round(0.8 * direct + 0.2 * sv, 2)

    return summary
