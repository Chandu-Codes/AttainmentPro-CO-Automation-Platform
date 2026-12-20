"""
Rule-Driven Calculation Engine for Custom Dynamic Attainment (1-100%).

Supports any user-defined Internal / External percentage split whose weights sum
to 100% (e.g., 80-20, 75-25, 40-60, 73-27, 100-0, 0-100), configurable raw max
marks, Direct:Indirect (Survey) split, Level 3 / Level 2 cutoff thresholds, and
the full 11+11+5 institutional question-wise distribution matching mode_70_30.
"""

import json
import math
from decimal import Decimal, ROUND_HALF_UP
from functools import lru_cache


DEFAULT_CUSTOM_RULES = {
    "internal_weight": 80,
    "external_weight": 20,
    "internal_max": 50,
    "external_max": 50,
    "direct_weight": 80,
    "indirect_weight": 20,
    "l3_cutoff": 60,
    "l2_cutoff": 50,
}

# Institutional MID I (11 question slots) and MID II (11 question slots) weights
# At Max=50:
#   MID1 = [8, 8, 4, 5, 5, 5, 5, 5, 2, 2, 1] -> CO1=20, CO2=20, CO3=10 (Total=50)
#   MID2 = [4, 8, 8, 5, 5, 5, 5, 5, 1, 2, 2] -> CO3=10, CO4=20, CO5=20 (Total=50)
BASE_MID1_Q_WEIGHTS = [8, 8, 4, 5, 5, 5, 5, 5, 2, 2, 1]
BASE_MID2_Q_WEIGHTS = [4, 8, 8, 5, 5, 5, 5, 5, 1, 2, 2]


def excel_round(val, ndigits=0):
    """Exact replica of Excel's ROUND (half away from zero)."""
    if val is None:
        return 0 if ndigits == 0 else 0.0
    d = Decimal(str(float(val)))
    if ndigits == 0:
        return int(d.quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    fmt = "1." + ("0" * ndigits) if ndigits > 0 else "1"
    return float(d.quantize(Decimal(fmt), rounding=ROUND_HALF_UP))


def _to_number(val, default=0.0):
    if val is None or val == "":
        return default
    try:
        return float(val)
    except (ValueError, TypeError):
        return default


def _clean_num(val):
    if isinstance(val, (int, float)) and float(val).is_integer():
        return int(val)
    return round(float(val), 2)


@lru_cache(maxsize=4096)
def _reconcile_marks_cached(total_int, weights):
    n = len(weights)
    if n == 0:
        return ()
    total_w = sum(weights)
    if total_w <= 0 or total_int <= 0:
        return (0,) * n

    exact = [total_int * (w / total_w) for w in weights]
    floors = [math.floor(e) for e in exact]
    rem = int(round(total_int - sum(floors)))

    order = sorted(range(n), key=lambda i: (exact[i] - floors[i], weights[i], -i), reverse=True)
    for k in range(rem):
        floors[order[k % n]] += 1
    return tuple(floors)


def reconcile_marks(total, weights):
    """
    Distributes an integer `total` across len(weights) bins using Hamilton's
    largest-remainder method.
    """
    return list(_reconcile_marks_cached(int(total), tuple(weights)))


def build_co_max_split(total_max):
    """Builds per-CO SEE question max marks [Q1..Q5] summing exactly to total_max."""
    if not total_max or total_max <= 0:
        return [0, 0, 0, 0, 0]
    if float(total_max).is_integer() and total_max >= 5:
        return reconcile_marks(int(total_max), [1, 1, 1, 1, 1])

    each = round(float(total_max) / 5.0, 4)
    vals = [each] * 4
    vals.append(max(0.0001, round(float(total_max) - sum(vals), 4)))
    return vals


def build_mid_q_max(internal_max, base_weights):
    """
    Builds 11 question-slot maximums for MID I or MID II summing to internal_max.
    Guarantees every CO mapped to those slots has a positive cap whenever internal_max > 0.
    """
    if not internal_max or internal_max <= 0:
        return [0] * len(base_weights)

    if float(internal_max).is_integer() and internal_max >= 20:
        return reconcile_marks(int(internal_max), base_weights)

    total_w = sum(base_weights)
    scaled = [round(float(internal_max) * (w / total_w), 4) for w in base_weights]
    diff = round(float(internal_max) - sum(scaled), 4)
    scaled[0] = max(0.0001, round(scaled[0] + diff, 4))
    return scaled


def normalize_custom_rules(raw_rules=None, strict=False):
    """Normalizes and validates custom attainment rules."""
    if isinstance(raw_rules, str):
        raw_rules = raw_rules.strip()
        data = json.loads(raw_rules) if raw_rules else {}
    elif isinstance(raw_rules, dict):
        data = dict(raw_rules)
    else:
        data = {}

    int_w_raw = data.get("internal_weight", DEFAULT_CUSTOM_RULES["internal_weight"])
    ext_w_raw = data.get("external_weight", None)

    int_w = excel_round(_to_number(int_w_raw, 80), 0)
    if ext_w_raw is None or ext_w_raw == "":
        ext_w = 100 - int_w
    else:
        ext_w = excel_round(_to_number(ext_w_raw, 100 - int_w), 0)

    if strict:
        if not (0 <= int_w <= 100) or not (0 <= ext_w <= 100):
            raise ValueError("Internal and External weights must each be between 0 and 100.")
        if int_w + ext_w != 100:
            raise ValueError(f"Internal ({int_w}%) + External ({ext_w}%) must equal 100%.")
    else:
        int_w = max(0, min(100, int_w))
        ext_w = 100 - int_w

    int_max_val = _to_number(data.get("internal_max", DEFAULT_CUSTOM_RULES["internal_max"]), 50)
    ext_max_val = _to_number(data.get("external_max", DEFAULT_CUSTOM_RULES["external_max"]), 50)

    if strict:
        if int_w > 0 and int_max_val <= 0:
            raise ValueError("Internal Max Marks must be greater than 0 when Internal Weight > 0%.")
        if ext_w > 0 and ext_max_val <= 0:
            raise ValueError("External Max Marks must be greater than 0 when External Weight > 0%.")
        if int_max_val < 0 or ext_max_val < 0:
            raise ValueError("Max marks cannot be negative.")
    else:
        int_max_val = max(0.0, int_max_val)
        ext_max_val = max(0.0, ext_max_val)
        if int_w > 0 and int_max_val <= 0:
            int_max_val = 50.0
        if ext_w > 0 and ext_max_val <= 0:
            ext_max_val = 50.0

    int_max = _clean_num(int_max_val)
    ext_max = _clean_num(ext_max_val)

    dir_w_raw = data.get("direct_weight", DEFAULT_CUSTOM_RULES["direct_weight"])
    ind_w_raw = data.get("indirect_weight", None)
    dir_w = excel_round(_to_number(dir_w_raw, 80), 0)
    if ind_w_raw is None or ind_w_raw == "":
        ind_w = 100 - dir_w
    else:
        ind_w = excel_round(_to_number(ind_w_raw, 100 - dir_w), 0)

    if strict:
        if not (0 <= dir_w <= 100) or not (0 <= ind_w <= 100) or (dir_w + ind_w != 100):
            raise ValueError("Direct % and Indirect (Survey) % must be 0-100 and sum to 100%.")
    else:
        dir_w = max(0, min(100, dir_w))
        ind_w = 100 - dir_w

    l3_raw = _to_number(data.get("l3_cutoff", DEFAULT_CUSTOM_RULES["l3_cutoff"]), 60)
    l2_raw = _to_number(data.get("l2_cutoff", DEFAULT_CUSTOM_RULES["l2_cutoff"]), 50)

    if strict:
        if not (1 <= l3_raw <= 100) or not (0 <= l2_raw < l3_raw):
            raise ValueError("Cutoffs must satisfy 0 <= Level 2 Cutoff < Level 3 Cutoff <= 100.")
    else:
        l3_raw = max(2.0, min(100.0, l3_raw))
        l2_raw = max(0.0, min(l3_raw - 1.0, l2_raw))

    l3_cutoff = _clean_num(l3_raw)
    l2_cutoff = _clean_num(l2_raw)

    mid1_q_max = build_mid_q_max(int_max, BASE_MID1_Q_WEIGHTS)
    mid2_q_max = build_mid_q_max(int_max, BASE_MID2_Q_WEIGHTS)
    see_q_max = build_co_max_split(ext_max)

    co_max_internal = [
        _clean_num(mid1_q_max[0] + mid1_q_max[3] + mid1_q_max[4] + mid1_q_max[8]),
        _clean_num(mid1_q_max[1] + mid1_q_max[5] + mid1_q_max[6] + mid1_q_max[9]),
        _clean_num(mid1_q_max[2] + mid1_q_max[7] + mid1_q_max[10] + mid2_q_max[0] + mid2_q_max[3] + mid2_q_max[8]),
        _clean_num(mid2_q_max[1] + mid2_q_max[4] + mid2_q_max[5] + mid2_q_max[9]),
        _clean_num(mid2_q_max[2] + mid2_q_max[6] + mid2_q_max[7] + mid2_q_max[10]),
    ]

    return {
        "internal_weight": int_w,
        "external_weight": ext_w,
        "internal_max": int_max,
        "external_max": ext_max,
        "direct_weight": dir_w,
        "indirect_weight": ind_w,
        "l3_cutoff": l3_cutoff,
        "l2_cutoff": l2_cutoff,
        "mid1_q_max": mid1_q_max,
        "mid2_q_max": mid2_q_max,
        "co_max_internal": co_max_internal,
        "co_max_external": see_q_max,
        "model_label": f"{int_w}-{ext_w} Custom",
    }


def distribute_to_cos(score, cap_list):
    """
    Distributes a student's raw total score across len(cap_list) bins bounded by cap_list.
    Used for both 5-slot SEE breakdown and 11-slot MID I / MID II question breakdowns.
    Guarantees 0 <= out[i] <= cap_list[i] and sum(out) == clamped score.
    """
    n = len(cap_list)
    total_cap = sum(cap_list)
    if total_cap <= 0:
        return [0] * n

    score_num = max(0.0, min(float(score or 0.0), float(total_cap)))
    if score_num == 0.0:
        return [0] * n
    if abs(score_num - total_cap) < 1e-6:
        return list(cap_list)

    all_int_caps = all(float(c).is_integer() for c in cap_list)
    if all_int_caps and float(score_num).is_integer():
        target = int(round(score_num))
        exact = [target * (cap / total_cap) for cap in cap_list]
        floors = [min(int(cap_list[i]), math.floor(exact[i])) for i in range(n)]
        rem = target - sum(floors)
        order = sorted(range(n), key=lambda i: (exact[i] - floors[i], cap_list[i], -i), reverse=True)
        guard = 0
        while rem > 0 and guard < 100:
            progressed = False
            for idx in order:
                if rem == 0:
                    break
                if floors[idx] < int(cap_list[idx]):
                    floors[idx] += 1
                    rem -= 1
                    progressed = True
            if not progressed:
                break
            guard += 1
        return floors

    vals = []
    for cap in cap_list:
        v = round(score_num * (float(cap) / float(total_cap)), 2)
        vals.append(min(float(cap), max(0.0, v)))
    diff = round(score_num - sum(vals), 2)
    if abs(diff) > 0:
        for i in range(n):
            cand = round(vals[i] + diff, 2)
            if 0.0 <= cand <= float(cap_list[i]):
                vals[i] = cand
                break
    return vals


def compute_student_co_from_questions(m1_q, m2_q, see_q, rules):
    """
    Computes exact per-CO MID sums (matching institutional 11+11 question mapping),
    SEE marks (matching Part B Q1..Q5), Total Scaled TS (0..100), and Attainment Level AW (1..3).
    Matches Excel Sheet '1' formulas cell-for-cell.
    """
    co1_mid = _clean_num(m1_q[0] + m1_q[3] + m1_q[4] + m1_q[8])
    co2_mid = _clean_num(m1_q[1] + m1_q[5] + m1_q[6] + m1_q[9])
    co3_mid = _clean_num(m1_q[2] + m1_q[7] + m1_q[10] + m2_q[0] + m2_q[3] + m2_q[8])
    co4_mid = _clean_num(m2_q[1] + m2_q[4] + m2_q[5] + m2_q[9])
    co5_mid = _clean_num(m2_q[2] + m2_q[6] + m2_q[7] + m2_q[10])

    co_mids = [co1_mid, co2_mid, co3_mid, co4_mid, co5_mid]
    co_sees = [_clean_num(v) for v in see_q]

    int_w = float(rules["internal_weight"])
    ext_w = float(rules["external_weight"])
    int_caps = rules["co_max_internal"]
    ext_caps = rules["co_max_external"]
    l3 = float(rules["l3_cutoff"])
    l2 = float(rules["l2_cutoff"])

    ts_list = []
    aw_list = []
    for i in range(5):
        int_term = (float(co_mids[i]) / float(int_caps[i])) * int_w if (int_w > 0 and float(int_caps[i]) > 0) else 0.0
        ext_term = (float(co_sees[i]) / float(ext_caps[i])) * ext_w if (ext_w > 0 and float(ext_caps[i]) > 0) else 0.0
        ts_val = max(0, min(100, excel_round(int_term + ext_term, 0)))

        if ts_val >= l3:
            aw_val = 3
        elif ts_val >= l2:
            aw_val = 2
        else:
            aw_val = 1

        ts_list.append(ts_val)
        aw_list.append(aw_val)

    return {
        "co_mids": co_mids,
        "co_sees": co_sees,
        "ts": ts_list,
        "aw": aw_list,
    }


def calculate_attainment_stats_custom(students, config, rules):
    """Computes CO attainment distributions (L1/L2/L3 counts, %, avg) and PO/PSO attainment."""
    n_students = len(students)
    if n_students == 0:
        return {}, {}

    co_stats = {}
    for co_idx in range(1, 6):
        levels = [s["aw_list"][co_idx - 1] for s in students]
        c1 = levels.count(1)
        c2 = levels.count(2)
        c3 = levels.count(3)
        co_stats[f"CO{co_idx}"] = {
            "avg_attainment": sum(levels) / n_students,
            "lvl1_count": c1,
            "lvl1_pct": (c1 / n_students) * 100.0,
            "lvl2_count": c2,
            "lvl2_pct": (c2 / n_students) * 100.0,
            "lvl3_count": c3,
            "lvl3_pct": (c3 / n_students) * 100.0,
        }

    po_stats = {}
    po_labels = [
        "PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6",
        "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12",
        "PSO-1", "PSO-2", "PSO-3",
    ]

    def _norm_po_key(k):
        return str(k).upper().replace("-", "").replace(" ", "").replace("_", "")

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

        po_stats[po] = (numerator / denominator) if denominator > 0.0 else 0.0

    return co_stats, po_stats
