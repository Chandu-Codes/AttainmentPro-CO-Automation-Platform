import math
from apps.core.excel_utils import excel_round, norm_po_key, safe_eval_math


def excel_round_up(val):
    """Excel ROUNDUP(val, 0) for non-negative numbers."""
    if val is None or val <= 0:
        return 0
    return int(math.ceil(float(val) - 1e-9))


def excel_round_down(val):
    """Excel ROUNDDOWN(val, 0) for non-negative numbers."""
    if val is None or val <= 0:
        return 0
    return int(math.floor(float(val) + 1e-9))


def safe_eval_survey(formula_str):
    """Safely evaluate survey arithmetic via shared AST-based evaluator."""
    return safe_eval_math(formula_str)


def _split_mid_components(rescaled_50, idx):
    """
    Deterministically decompose a rescaled 0..50 score into:
      K/O: Day-to-Day Evaluation (0..20)
      L/P: Lab Marks (0..20)
      M/Q: Viva Voice (0..10), where M = rescaled_50 - K - L
    Guarantees 0 <= K <= 20, 0 <= L <= 20, and 0 <= M <= 10.
    """
    r = max(0.0, min(50.0, float(rescaled_50)))
    m_floor = min(10, int(math.floor(r * 0.2 + 1e-9)))
    kl_target = int(math.floor(r + 1e-9)) - m_floor
    # Ensure M = r - kl_target stays <= 10.0
    if (r - kl_target) > 10.0 + 1e-9:
        kl_target = int(math.ceil(r - 10.0 - 1e-9))
    kl_target = max(0, min(40, kl_target))

    half = kl_target // 2
    offsets = (-1, 1, -2, 2, 0, 1, -1, 2)
    d = offsets[idx % len(offsets)]
    k = max(0, min(20, half + d))
    l = kl_target - k
    if l > 20:
        l = 20
        k = kl_target - 20
    elif l < 0:
        l = 0
        k = kl_target
    m = max(0.0, min(10.0, r - k - l))
    return int(k), int(l), m


def decompose_student_lab(student, idx=0):
    """
    Compute exact deterministic SHEET1 components & CO1..CO5 attainment metrics
    matching Actual Sheets/Lab Actual Sheet.xlsx (48-col format).
    """
    int_40 = max(0.0, min(40.0, float(student.get('int_40', 0) or 0)))
    ext_60 = max(0.0, min(60.0, float(student.get('end_sem_60', 0) or 0)))
    total_marks = int_40 + ext_60
    if isinstance(total_marks, float) and total_marks.is_integer():
        total_marks = int(total_marks)

    # Split 2 * int_40 deterministically into E (Internal I, 0..30) and F (Internal II, 0..30)
    two_c = 2.0 * int_40
    min_e = max(0.0, two_c - 30.0)
    max_e = min(30.0, two_c)
    e_base = min(30.0, max(0.0, int_40))
    offsets = (-2, 3, -1, 2, -3, 1, 2, -1)
    delta = offsets[idx % len(offsets)]
    e_val = max(min_e, min(max_e, round(e_base + delta)))
    if abs(e_val - int_40) < 1e-6 and (max_e - min_e) >= 2:
        if e_val + 1 <= max_e:
            e_val += 1
        elif e_val - 1 >= min_e:
            e_val -= 1
    f_val = two_c - e_val
    if isinstance(e_val, float) and e_val.is_integer():
        e_val = int(e_val)
    if isinstance(f_val, float) and f_val.is_integer():
        f_val = int(f_val)

    g_rescaled = e_val * (5.0 / 3.0)
    h_rescaled = f_val * (5.0 / 3.0)

    k, l, m = _split_mid_components(g_rescaled, idx)
    o, p, q = _split_mid_components(h_rescaled, idx + 3)

    # Internals S..W (matching Lab Actual Sheet formulas)
    base_mid_avg = (k * 0.25) + (l * 0.25) + (o * 0.25) + (p * 0.25)
    s_co1 = excel_round_up(base_mid_avg)
    t_co2 = excel_round_up(base_mid_avg)
    u_co3 = excel_round_down(base_mid_avg)
    v_co4 = excel_round_up(base_mid_avg)
    w_co5 = m + q + excel_round_up((k * 0.2) + (o * 0.2))

    # Externals X..AB: ROUNDUP(J * 0.2, 0)
    ext_per_co = excel_round_up(ext_60 * 0.2) if ext_60 > 0 else 0
    x_list = [ext_per_co] * 5

    # CO1: M=S*0.5, T=ROUND(M*0.5+X*0.5,0), P=ROUNDUP(T/11*100,0), AW: >=80->3, >=70->2, else 1
    ac = s_co1 * 0.5
    ad = excel_round((ac * 0.5) + (x_list[0] * 0.5), 0)
    ae = excel_round_up((ad / 11.0) * 100.0)
    af = 3 if ae >= 80 else (2 if ae >= 70 else 1)

    # CO2: M=ROUNDUP(T*0.5,0), AW: >=80->3, >=70->2, else 1
    ag = excel_round_up(t_co2 * 0.5)
    ah = excel_round((ag * 0.5) + (x_list[1] * 0.5), 0)
    ai = excel_round_up((ah / 11.0) * 100.0)
    aj = 3 if ai >= 80 else (2 if ai >= 70 else 1)

    # CO3: M=ROUNDUP(U*0.5,0), AW: >=80->3, >=70->2, else 1
    ak = excel_round_up(u_co3 * 0.5)
    al = excel_round((ak * 0.5) + (x_list[2] * 0.5), 0)
    am = excel_round_up((al / 11.0) * 100.0)
    an = 3 if am >= 80 else (2 if am >= 70 else 1)

    # CO4: M=ROUNDUP(V*0.5,0), AW: >=70->3, >=60->2, else 1
    ao = excel_round_up(v_co4 * 0.5)
    ap = excel_round((ao * 0.5) + (x_list[3] * 0.5), 0)
    aq = excel_round_up((ap / 11.0) * 100.0)
    ar = 3 if aq >= 70 else (2 if aq >= 60 else 1)

    # CO5: M=ROUNDUP(W*0.5,0), AW: >=60->3, >=50->2, else 1
    as_v = excel_round_up(w_co5 * 0.5)
    at_v = excel_round((as_v * 0.5) + (x_list[4] * 0.5), 0)
    au = excel_round_up((at_v / 11.0) * 100.0)
    av = 3 if au >= 60 else (2 if au >= 50 else 1)

    return {
        'int_40': int_40,
        'grade': student.get('grade') or 'F',
        'e_int1': e_val,
        'f_int2': f_val,
        'g_rescaled': g_rescaled,
        'h_rescaled': h_rescaled,
        'total_marks': total_marks,
        'ext_60': ext_60,
        'k': k, 'l': l, 'm': m, 'n': k + l + m,
        'o': o, 'p': p, 'q': q, 'r': o + p + q,
        'internals': [s_co1, t_co2, u_co3, v_co4, w_co5],
        'externals': x_list,
        'co_m': [ac, ag, ak, ao, as_v],
        'co_t': [ad, ah, al, ap, at_v],
        'co_p': [ae, ai, am, aq, au],
        'co_aw': [af, aj, an, ar, av],
    }


def calculate_co_attainment(students, survey_inputs=None):
    """
    Computes exact per-CO attainments (direct average 1..3 + Level 1/2/3 counts & %)
    matching Actual Sheets/Lab Actual Sheet.xlsx.
    Also sets student['ts_list'] for ML risk profiling.
    """
    total_students = len(students)
    if total_students == 0:
        return {
            'student_count': 0,
            'direct_avg': 0.0,
            'attainments': {
                f"CO{i}": {
                    'direct': 0.0, 'indirect': 0.0, 'final': 0.0,
                    'avg_attainment': 0.0,
                    'lvl1_count': 0, 'lvl1_pct': 0.0,
                    'lvl2_count': 0, 'lvl2_pct': 0.0,
                    'lvl3_count': 0, 'lvl3_pct': 0.0,
                } for i in range(1, 6)
            },
        }

    aw_lists = [[] for _ in range(5)]
    p_lists = [[] for _ in range(5)]
    for idx, s in enumerate(students):
        comp = decompose_student_lab(s, idx=idx)
        s['lab_comp'] = comp
        s['ts_list'] = [min(100.0, max(0.0, float(p))) for p in comp['co_p']]
        for i in range(5):
            aw_lists[i].append(comp['co_aw'][i])
            p_lists[i].append(comp['co_p'][i])

    survey_inputs = survey_inputs or {}
    co_outcomes = {}
    for i in range(1, 6):
        co_key = f"CO{i}"
        levels = aw_lists[i - 1]
        direct_val = sum(levels) / total_students
        indirect_val = safe_eval_survey(survey_inputs.get(co_key, "0"))
        c1, c2, c3 = levels.count(1), levels.count(2), levels.count(3)
        co_outcomes[co_key] = {
            'direct': round(direct_val, 4),
            'indirect': round(indirect_val, 4),
            'final': round(direct_val, 4),
            'avg_attainment': round(direct_val, 4),
            'p_avg': round(sum(p_lists[i - 1]) / total_students, 2),
            'lvl1_count': c1,
            'lvl1_pct': round((c1 / total_students) * 100.0, 2),
            'lvl2_count': c2,
            'lvl2_pct': round((c2 / total_students) * 100.0, 2),
            'lvl3_count': c3,
            'lvl3_pct': round((c3 / total_students) * 100.0, 2),
        }

    overall_direct = sum(co_outcomes[f"CO{i}"]['direct'] for i in range(1, 6)) / 5.0
    return {
        'student_count': total_students,
        'direct_avg': round(overall_direct, 4),
        'attainments': co_outcomes,
    }


def calculate_po_attainment(co_outcomes, co_po_mapping):
    """
    Computes weighted PO and PSO attainments matching Sheet2 rows 48-49 of Lab Actual Sheet.xlsx:
    PO_attainment = sum(CO_attained * Weight) / sum(Weight).
    """
    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    mapping = co_po_mapping or {}
    po_stats = {}

    for po in po_labels:
        norm_po = norm_po_key(po)
        numerator = 0.0
        denominator = 0.0
        for i in range(1, 6):
            co_key = f"CO{i}"
            co_data = co_outcomes.get(co_key, {})
            final_co = co_data.get('final', 0.0) if isinstance(co_data, dict) else float(co_data)

            row_map = mapping.get(co_key, {})
            w_val = None
            for k, v in row_map.items():
                if norm_po_key(k) == norm_po:
                    w_val = v
                    break

            if w_val is not None and str(w_val).strip() != "" and str(w_val).lower() != "none":
                try:
                    w = float(w_val)
                    numerator += final_co * w
                    denominator += w
                except (ValueError, TypeError):
                    pass

        po_stats[po] = round(numerator / denominator, 2) if denominator > 0 else 0.0

    return po_stats
