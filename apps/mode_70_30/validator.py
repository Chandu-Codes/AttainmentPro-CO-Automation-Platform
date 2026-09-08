"""
Automated Validation Engine for Mode 70-30 Attainment Automation.
Performs pre-flight integrity audits on students, raw marks, question distributions,
CO scores, attainment levels, and PO/PSO downstream aggregations.
"""

import logging
from .calc_engine import MID1_Q_MAX, MID2_Q_MAX, SEE_Q_MAX

logger = logging.getLogger(__name__)

class ValidationError(Exception):
    """Raised when an integrity or validation check fails in mode 70-30."""
    pass

def validate_70_30_integrity(students, config, co_stats=None, po_stats=None, has_question_marks=False):
    """
    Performs comprehensive pre-generation validation checks.
    Raises ValidationError if critical discrepancies or invalid states are detected.
    Returns a validation report dict with counts and audit results.
    """
    report = {
        "student_count": len(students),
        "unique_students": len(set(s.get("hall_ticket_no") for s in students)),
        "question_cells_checked": 0,
        "calculated_cells_checked": 0,
        "co_scores_checked": 0,
        "errors": [],
        "warnings": []
    }

    # 1. Student Validation
    if len(students) == 0:
        raise ValidationError("Student validation failed: No student records found.")

    ht_set = set()
    for idx, s in enumerate(students, start=1):
        ht = str(s.get("hall_ticket_no", "")).strip()
        if not ht:
            report["errors"].append(f"Student at index {idx} has an empty Hall Ticket / Roll Number.")
        if ht in ht_set:
            report["warnings"].append(f"Duplicate Hall Ticket Number detected: {ht}")
        ht_set.add(ht)

    # 2. Exam Totals & Question Validation
    for s in students:
        ht = s.get("hall_ticket_no", "UNKNOWN")
        m1 = s.get("mid1", 0)
        m2 = s.get("mid2", 0)
        see = s.get("see", 0)

        # Mark bounds checks
        if not (0 <= m1 <= 50):
            report["errors"].append(f"Student {ht} MID-I total mark ({m1}) out of valid range [0, 50].")
        if not (0 <= m2 <= 50):
            report["errors"].append(f"Student {ht} MID-II total mark ({m2}) out of valid range [0, 50].")
        if not (0 <= see <= 70):
            report["errors"].append(f"Student {ht} SEE total mark ({see}) out of valid range [0, 70].")

        # Question marks validation
        m1_q = s.get("mid1_q_wise")
        m2_q = s.get("mid2_q_wise")
        see_q = s.get("see_q_wise")

        if m1_q is not None:
            report["question_cells_checked"] += len(m1_q)
            if len(m1_q) != 11:
                report["errors"].append(f"Student {ht} MID-I question list has {len(m1_q)} items; expected 11.")
            else:
                for q_idx, (q_val, q_max) in enumerate(zip(m1_q, MID1_Q_MAX)):
                    if not (0 <= q_val <= q_max):
                        report["errors"].append(f"Student {ht} MID-I Q{q_idx+1} mark {q_val} exceeds max {q_max} or is negative.")
                if sum(m1_q) != m1:
                    report["warnings"].append(f"Student {ht} MID-I questions sum ({sum(m1_q)}) differs from total ({m1}).")

        if m2_q is not None:
            report["question_cells_checked"] += len(m2_q)
            if len(m2_q) != 11:
                report["errors"].append(f"Student {ht} MID-II question list has {len(m2_q)} items; expected 11.")
            else:
                for q_idx, (q_val, q_max) in enumerate(zip(m2_q, MID2_Q_MAX)):
                    if not (0 <= q_val <= q_max):
                        report["errors"].append(f"Student {ht} MID-II Q{q_idx+1} mark {q_val} exceeds max {q_max} or is negative.")
                if sum(m2_q) != m2:
                    report["warnings"].append(f"Student {ht} MID-II questions sum ({sum(m2_q)}) differs from total ({m2}).")

        if see_q is not None:
            report["question_cells_checked"] += len(see_q)
            if len(see_q) != 5:
                report["errors"].append(f"Student {ht} SEE question list has {len(see_q)} items; expected 5.")
            else:
                for q_idx, (q_val, q_max) in enumerate(zip(see_q, SEE_Q_MAX)):
                    if not (0 <= q_val <= q_max):
                        report["errors"].append(f"Student {ht} SEE Q{q_idx+1} mark {q_val} exceeds max {q_max} or is negative.")
                if sum(see_q) != see:
                    report["warnings"].append(f"Student {ht} SEE questions sum ({sum(see_q)}) differs from total ({see}).")

        # 3. CO Raw and Scaled Attainment Validation
        if m1_q and m2_q and see_q:
            co_mids = [
                m1_q[0] + m1_q[3] + m1_q[4] + m1_q[8],
                m1_q[1] + m1_q[5] + m1_q[6] + m1_q[9],
                m1_q[2] + m1_q[7] + m1_q[10] + m2_q[0] + m2_q[3] + m2_q[8],
                m2_q[1] + m2_q[4] + m2_q[5] + m2_q[9],
                m2_q[2] + m2_q[6] + m2_q[7] + m2_q[10],
            ]
            for co_idx, (c_mid, c_see) in enumerate(zip(co_mids, see_q), start=1):
                report["co_scores_checked"] += 1
                if not (0 <= c_mid <= 20):
                    report["errors"].append(f"Student {ht} CO{co_idx} MID component {c_mid} out of range [0, 20].")
                if not (0 <= c_see <= 14):
                    report["errors"].append(f"Student {ht} CO{co_idx} SEE component {c_see} out of range [0, 14].")
                ts = int(round((c_mid / 20.0) * 30.0 + (c_see / 14.0) * 70.0 + 1e-9))
                if not (0 <= ts <= 100):
                    report["errors"].append(f"Student {ht} CO{co_idx} total scaled score {ts} out of range [0, 100].")

    # 4. Downstream CO & PO Summary Validation
    if co_stats:
        for co_name, stats in co_stats.items():
            tot_count = stats.get("lvl1_count", 0) + stats.get("lvl2_count", 0) + stats.get("lvl3_count", 0)
            if tot_count != len(students):
                report["errors"].append(f"{co_name} level count sum ({tot_count}) does not equal total students ({len(students)}).")
            avg = stats.get("avg_attainment", 0)
            if not (1.0 <= avg <= 3.0):
                report["errors"].append(f"{co_name} average attainment ({avg}) out of range [1.0, 3.0].")

    if po_stats:
        for po_name, val in po_stats.items():
            if val is not None and not (0.0 <= val <= 3.0):
                report["errors"].append(f"PO/PSO {po_name} attainment ({val}) out of range [0.0, 3.0].")

    if report["errors"]:
        logger.error("Automated 70-30 validation detected %d error(s): %s", len(report["errors"]), report["errors"][:5])
        raise ValidationError(f"Validation failed with {len(report['errors'])} error(s): {report['errors'][0]}")

    logger.info("Automated 70-30 validation passed: %d students, %d question cells checked.", report["student_count"], report["question_cells_checked"])
    return report
