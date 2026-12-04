import math
import re


def excel_round(val):
    """Excel-compatible half-away-from-zero integer rounding."""
    if val is None:
        return 0
    if val >= 0:
        return int(math.floor(float(val) + 0.5))
    return int(math.ceil(float(val) - 0.5))


def safe_eval_survey(formula_str):
    """
    Safely evaluates basic algebraic mathematical expressions representing 
    indirect attainment survey inputs (e.g. '((46/50)*3+(4/50)*2)').
    Only permits mathematical operators, parentheses, decimal numbers, and whitespaces.
    """
    if not formula_str:
        return 0.0
        
    formula_str = str(formula_str).replace('=', '').strip()
    
    # Safe validation using whitelist characters
    allowed_chars = set("0123456789.+-*/() ")
    if not all(c in allowed_chars for c in formula_str):
        return 0.0
        
    try:
        # Evaluate in an isolated context with absolutely no builtins
        val = eval(formula_str, {"__builtins__": None}, {})
        return float(val)
    except Exception:
        return 0.0

def calculate_co_attainment(students, survey_inputs):
    """
    Performs pure Python calculations of direct, indirect, and combined CO attainments.
    Useful for populating the database and rendering Chart.js visualizations dynamically.
    """
    total_students = len(students)
    if total_students == 0:
        return {
            'student_count': 0,
            'direct': 0.0,
            'attainments': {f"CO{i}": {'direct': 0.0, 'indirect': 0.0, 'final': 0.0} for i in range(1, 6)}
        }
        
    # Calculate direct levels for each student based on their marks sum
    direct_levels = []
    for s in students:
        div4 = excel_round(s['int_40'] / 4.0) if 'int_40' in s else 0
        v10 = s.get('viva_10', div4)
        d10 = s.get('day_to_day_10', div4)
        i10 = s.get('int_10', div4)
        p10 = s.get('lab_project_10', div4)
        tot_mark = excel_round(v10 + d10 + i10 + p10 + s['end_sem_60'])
        
        # Threshold logic: >=80 is Level 3, >=60 is Level 2, <60 is Level 1
        if tot_mark >= 80:
            lvl = 3
        elif tot_mark >= 60:
            lvl = 2
        else:
            lvl = 1
        direct_levels.append(lvl)
        
    # Direct Attainment Average (same for all COs in this LAB scheme)
    direct_avg = sum(direct_levels) / total_students
    
    # Calculate outcomes for each of the 5 COs
    co_outcomes = {}
    for i in range(1, 6):
        co_key = f"CO{i}"
        survey_formula = survey_inputs.get(co_key, "0")
        indirect_val = safe_eval_survey(survey_formula)
        
        final_val = 0.8 * direct_avg + 0.2 * indirect_val
        
        co_outcomes[co_key] = {
            'direct': round(direct_avg, 4),
            'indirect': round(indirect_val, 4),
            'final': round(final_val, 4)
        }
        
    return {
        'student_count': total_students,
        'direct_avg': round(direct_avg, 4),
        'attainments': co_outcomes
    }

def calculate_po_attainment(co_outcomes, co_po_mapping):
    """
    Computes weighted PO and PSO attainments for Lab mode:
    PO_attainment = sum(CO_final * Weight) / sum(Weight) for mapped COs.
    """
    po_labels = ["PO-1", "PO-2", "PO-3", "PO-4", "PO-5", "PO-6", "PO-7", "PO-8", "PO-9", "PO-10", "PO-11", "PO-12", "PSO-1", "PSO-2", "PSO-3"]
    mapping = co_po_mapping or {}
    po_stats = {}

    def norm_key(k):
        return str(k).upper().replace('-', '').replace(' ', '').replace('_', '')

    for po in po_labels:
        norm_po = norm_key(po)
        numerator = 0.0
        denominator = 0.0
        for i in range(1, 6):
            co_key = f"CO{i}"
            co_data = co_outcomes.get(co_key, {})
            final_co = co_data.get('final', 0.0) if isinstance(co_data, dict) else float(co_data)
            
            row_map = mapping.get(co_key, {})
            w_val = None
            for k, v in row_map.items():
                if norm_key(k) == norm_po:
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
