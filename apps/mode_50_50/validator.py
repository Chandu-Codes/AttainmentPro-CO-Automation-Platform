"""
Automated Validation Engine for Mode 50-50 Attainment (MR25 Regulations).
Performs pre-flight integrity audits on students, raw marks, question distributions,
CO components, total scaled scores, attainment levels, and PO/PSO aggregations.
"""

import logging
from .calc_engine import MID1_Q_MAX, MID2_Q_MAX, PPT_Q_MAX, SEE_Q_MAX

logger = logging.getLogger(__name__)


class ValidationError(Exception):
    """Raised when an integrity check fails in Mode 50-50."""
    pass


def validate_50_50_integrity(students, config, co_stats=None, po_stats=None, has_question_marks=False):
    """
    Performs comprehensive pre-generation validation checks for mode 50-50.
    Raises ValidationError if critical discrepancies or invalid states are detected.
    """
    report = {
        "student_count": len(students),
        "unique_students": len(set(s.get("hall_ticket_no") for s in students)),
        "question_cells_checked": 0,
        "co_scores_checked": 0,
        "errors": [],
        "warnings": []
    }

    # 1. Student Identity Validation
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

    # 2. Exam Totals & Question Marks Bounds
    for s in students:
        ht = s.get("hall_ticket_no", "UNKNOWN")
        m1 = s.get("mid1", 0)
        m2 = s.get("mid2", 0)
        ppt = s.get("ppt", 10)
        see = s.get("see", 0)

        if not (0 <= m1 <= 40):
            report["errors"].append(f"Student {ht} MID-I total mark ({m1}) out of valid range [0, 40].")
        if not (0 <= m2 <= 40):
            report["errors"].append(f"Student {ht} MID-II total mark ({m2}) out of valid range [0, 40].")
        if not (0 <= ppt <= 10):
            report["errors"].append(f"Student {ht} PPT mark ({ppt}) out of valid range [0, 10].")
        if not (0 <= see <= 50):
            report["errors"].append(f"Student {ht} SEE total mark ({see}) out of valid range [0, 50].")

        # Question marks validation
        m1_q = s.get("mid1_q_wise")
        m2_q = s.get("mid2_q_wise")
        ppt_q = s.get("ppt_q_wise")
        see_q = s.get("see_q_wise")

        if m1_q is not None:
            report["question_cells_checked"] += len(m1_q)
            if len(m1_q) != 11:
                report["errors"].append(f"Student {ht} MID-I question list has {len(m1_q)} items; expected 11.")
            else:
                for q_idx, (q_val, q_max) in enumerate(zip(m1_q, MID1_Q_MAX)):
                    if not (0 <= q_val <= q_max):
                        report["errors"].append(f"Student {ht} MID-I Q{q_idx+1} mark {q_val} exceeds max {q_max} or is negative.")

        if m2_q is not None:
            report["question_cells_checked"] += len(m2_q)
            if len(m2_q) != 11:
                report["errors"].append(f"Student {ht} MID-II question list has {len(m2_q)} items; expected 11.")
            else:
                for q_idx, (q_val, q_max) in enumerate(zip(m2_q, MID2_Q_MAX)):
                    if not (0 <= q_val <= q_max):
                        report["errors"].append(f"Student {ht} MID-II Q{q_idx+1} mark {q_val} exceeds max {q_max} or is negative.")

        if ppt_q is not None:
            report["question_cells_checked"] += len(ppt_q)
            if len(ppt_q) != 5:
                report["errors"].append(f"Student {ht} PPT question list has {len(ppt_q)} items; expected 5.")
            else:
                for q_idx, (q_val, q_max) in enumerate(zip(ppt_q, PPT_Q_MAX)):
                    if not (0 <= q_val <= q_max):
                        report["errors"].append(f"Student {ht} PPT CO{q_idx+1} mark {q_val} exceeds max {q_max} or is negative.")

        if see_q is not None:
            report["question_cells_checked"] += len(see_q)
            if len(see_q) != 5:
                report["errors"].append(f"Student {ht} SEE question list has {len(see_q)} items; expected 5.")
            else:
                for q_idx, (q_val, q_max) in enumerate(zip(see_q, SEE_Q_MAX)):
                    if not (0 <= q_val <= q_max):
                        report["errors"].append(f"Student {ht} SEE Q{q_idx+1} mark {q_val} exceeds max {q_max} or is negative.")

        # CO score components
        co_mids = s.get("co_mids")
        co_ppts = s.get("co_ppts")
        co_sees = s.get("co_sees")
        ts_list = s.get("ts_list")
        aw_list = s.get("aw_list")

        if co_mids and co_ppts and co_sees and ts_list and aw_list:
            for co_idx in range(5):
                report["co_scores_checked"] += 1
                c_m = co_mids[co_idx]
                c_p = co_ppts[co_idx]
                c_s = co_sees[co_idx]
                c_ts = ts_list[co_idx]
                c_aw = aw_list[co_idx]

                if not (0 <= c_m <= 16):
                    report["errors"].append(f"Student {ht} CO{co_idx+1} MID component {c_m} out of range [0, 16].")
                if not (0 <= c_p <= 2):
                    report["errors"].append(f"Student {ht} CO{co_idx+1} PPT component {c_p} out of range [0, 2].")
                if not (0 <= c_s <= 10):
                    report["errors"].append(f"Student {ht} CO{co_idx+1} SEE component {c_s} out of range [0, 10].")
                if not (0 <= c_ts <= 100):
                    report["errors"].append(f"Student {ht} CO{co_idx+1} TS {c_ts} out of range [0, 100].")
                if c_aw not in (1, 2, 3):
                    report["errors"].append(f"Student {ht} CO{co_idx+1} AW {c_aw} invalid; expected 1, 2, or 3.")

    # 3. Downstream CO & PO Summary Validation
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
        logger.error("Automated 50-50 validation detected %d error(s): %s", len(report["errors"]), report["errors"][:5])
        raise ValidationError(f"Validation failed with {len(report['errors'])} error(s): {report['errors'][0]}")

    logger.info("Automated 50-50 validation passed: %d students, %d question cells checked.", report["student_count"], report["question_cells_checked"])
    return report
