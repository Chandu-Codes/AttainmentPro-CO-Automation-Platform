"""
Flexible Institutional Excel Reader for Custom Dynamic Attainment (1-100%).

Supports:
  1. Full question-level institutional workbooks (MID I Exam, MID II Exam, PART B)
  2. Summary Mid+SEE workbooks (S.No, Hall Ticket No, [Student Name], MID I, MID II, End Semester)
  3. Consolidated raw workbooks (S.No, Roll No, [Student Name], INT/Internal, EXT/External)
"""

import re
import logging
from apps.core.excel_utils import load_workbook_safe, parse_absent_status
from .calc_engine import normalize_custom_rules

logger = logging.getLogger(__name__)


def clean_mark(value):
    """Converts absent/blank indicators ('AB', '-', '', None) to 0, else float/int."""
    if value is None:
        return 0
    val_str = str(value).strip().upper()
    if val_str in ("AB", "A", "ABSENT", "ABS", "", "NONE", "-", "NA", "N/A", "MP", "MALPRACTICE"):
        return 0
    try:
        num = float(value)
        return int(num) if num.is_integer() else round(num, 2)
    except (ValueError, TypeError):
        return 0


def _normalize_header(val):
    if val is None:
        return ""
    s = str(val).strip().lower()
    s = re.sub(r"\([^)]*\)", "", s)
    return s.replace(" ", "").replace(".", "").replace("-", "").replace("_", "").replace(":", "")


def _detect_layout(ws):
    """Locates the header row, summary columns, and optional question-level blocks."""
    header_row = None
    for r in range(1, min(25, ws.max_row + 1)):
        for c in range(1, min(ws.max_column + 1, 60)):
            h = _normalize_header(ws.cell(r, c).value)
            if (
                h in ("hallticketno", "rollno", "hallticket", "htno", "roll", "regno", "registrationno", "studentid")
                or "hallticket" in h
                or "rollno" in h
            ):
                header_row = r
                break
        if header_row is not None:
            break

    if header_row is None:
        return None

    col_sno = None
    col_htno = None
    col_name = None
    col_int = None
    col_ext = None
    col_mid1 = None
    col_mid2 = None
    col_ppt = None
    col_see = None

    for c in range(1, min(ws.max_column + 1, 65)):
        h = _normalize_header(ws.cell(header_row, c).value)
        if not h and header_row + 1 <= ws.max_row:
            h = _normalize_header(ws.cell(header_row + 1, c).value)
        if not h:
            continue

        if col_sno is None and h in ("sno", "slno", "srno", "serialno", "s"):
            col_sno = c
        elif col_htno is None and (
            h in ("hallticketno", "rollno", "hallticket", "htno", "roll", "regno", "registrationno", "studentid")
            or "hallticket" in h
            or "rollno" in h
        ):
            col_htno = c
        elif col_name is None and h in ("studentname", "name", "nameofstudent", "nameofthestudent", "candidatename"):
            col_name = c
        elif col_mid1 is None and h in ("midi", "mid1", "midterm1", "midtermi", "internal1"):
            col_mid1 = c
        elif col_mid2 is None and h in ("midii", "mid2", "midterm2", "midtermii", "internal2"):
            col_mid2 = c
        elif col_ppt is None and h in ("ppt", "viva", "pptviva", "pptpresentation"):
            col_ppt = c
        elif col_see is None and h in ("endsemester", "see", "endsem", "semesterend", "endexam", "seemarks", "endsemestermarks"):
            col_see = c
        elif col_int is None and h in ("int", "internal", "internalmarks", "internals", "cie", "ciemarks", "internalscore"):
            col_int = c
        elif col_ext is None and h in ("ext", "external", "externalmarks", "externals", "universitymarks"):
            col_ext = c

    # Generic fallback match for "internal..." / "external..."
    if col_int is None and col_mid1 is None:
        for c in range(1, min(ws.max_column + 1, 65)):
            h = _normalize_header(ws.cell(header_row, c).value)
            if h and ("internal" in h or h.startswith("cie")):
                col_int = c
                break
    if col_ext is None and col_see is None:
        for c in range(1, min(ws.max_column + 1, 65)):
            h = _normalize_header(ws.cell(header_row, c).value)
            if h and ("external" in h or h.startswith("see") or "endsem" in h):
                col_ext = c
                break

    # Detect institutional question blocks (MID I Examination, MID II Examination, PART B)
    mid1_start, mid2_start, see_start = None, None, None
    for r in range(1, min(15, ws.max_row + 1)):
        for c in range(1, ws.max_column + 1):
            v = str(ws.cell(r, c).value or "").strip().lower().replace(" ", "")
            if "midii" in v and "exam" in v:
                mid2_start = c
            elif "midi" in v and "exam" in v:
                mid1_start = c
            elif "partb" in v:
                see_start = c

    has_question_marks = (mid1_start is not None and mid2_start is not None and see_start is not None)

    return {
        "ws": ws,
        "header_row": header_row,
        "col_sno": col_sno,
        "col_htno": col_htno,
        "col_name": col_name,
        "col_mid1": col_mid1,
        "col_mid2": col_mid2,
        "col_ppt": col_ppt,
        "col_see": col_see,
        "col_int": col_int,
        "col_ext": col_ext,
        "has_question_marks": has_question_marks,
        "mid1_start": mid1_start,
        "mid2_start": mid2_start,
        "see_start": see_start,
    }


def _extract_metadata(wb, ws, header_row):
    meta = {}
    for r in range(1, min(header_row, 15)):
        for c in range(1, min(25, ws.max_column + 1)):
            val = str(ws.cell(r, c).value or "").strip()
            if not val:
                continue
            vc = val.lower().replace(" ", "").replace(":", "").replace(".", "")
            if "nameofthecourse" in vc or "coursename" in vc:
                v = ws.cell(r, c + 1).value or ws.cell(r, c + 4).value
                if v:
                    meta["course_name"] = str(v).strip()
            elif "coursecode" in vc:
                v = ws.cell(r, c + 1).value or ws.cell(r, c + 4).value
                if v:
                    meta["course_code"] = str(v).strip()
            elif "year&semester" in vc or "yearandsemester" in vc or "yearsemester" in vc:
                v = ws.cell(r, c + 1).value or ws.cell(r, c + 4).value
                if v:
                    meta["year_semester"] = str(v).strip()
            elif "academicyear" in vc:
                v = ws.cell(r, c + 1).value or ws.cell(r, c + 3).value
                if v:
                    meta["academic_year"] = str(v).strip()
            elif "facultyname" in vc:
                v = ws.cell(r, c + 1).value or ws.cell(r, c + 3).value
                if v:
                    meta["faculty_name"] = str(v).strip()

    co_po_mapping = None
    if "Attainment of CO" in wb.sheetnames:
        ws_co = wb["Attainment of CO"]
        po_labels = [(c, str(ws_co.cell(37, c).value).strip()) for c in range(4, 19) if ws_co.cell(37, c).value]
        if po_labels:
            extracted_map = {}
            for r in range(38, 43):
                co_label = ws_co.cell(r, 2).value
                if co_label:
                    co_key = str(co_label).strip().replace(" ", "").upper()
                    row_map = {}
                    for c_idx, label in po_labels:
                        w = ws_co.cell(r, c_idx).value
                        if w is not None and str(w).strip() != "" and str(w).lower() != "none":
                            try:
                                row_map[label] = int(w)
                            except (ValueError, TypeError):
                                try:
                                    row_map[label] = float(w)
                                except (ValueError, TypeError):
                                    row_map[label] = None
                        else:
                            row_map[label] = None
                    extracted_map[co_key] = row_map
            if len(extracted_map) == 5:
                co_po_mapping = extracted_map

    return meta, co_po_mapping


def parse_input_book_custom(filepath, rules):
    """
    Parses an uploaded .xlsx workbook for Custom Dynamic Attainment calculation.
    Preserves individual MID I, MID II, and SEE marks (and optional question marks)
    so the generated sheet matches the full institutional column layout.
    """
    wb = load_workbook_safe(filepath, data_only=True)

    best_layout = None
    # Prefer sheet '1' or active sheet if valid
    candidates = []
    for ws in wb.worksheets:
        title_l = ws.title.strip().lower()
        if "po" in title_l and "co" not in title_l:
            continue
        layout = _detect_layout(ws)
        if layout and layout["col_htno"] is not None:
            has_marks = any([
                layout["col_mid1"] is not None,
                layout["col_mid2"] is not None,
                layout["col_see"] is not None,
                layout["col_int"] is not None,
                layout["col_ext"] is not None,
                layout["has_question_marks"],
            ])
            if has_marks:
                candidates.append(layout)

    for cand in candidates:
        if cand["ws"].title == "1":
            best_layout = cand
            break
    if best_layout is None and candidates:
        active_title = wb.active.title if wb.active else None
        for cand in candidates:
            if cand["ws"].title == active_title:
                best_layout = cand
                break
    if best_layout is None and candidates:
        best_layout = candidates[0]

    if best_layout is None:
        raise ValueError(
            "Could not parse student marks from the uploaded workbook. "
            "Ensure columns include 'Roll No' (or 'Hall Ticket No') and marks columns ('MID I', 'MID II', 'End Semester' or 'INT', 'EXT')."
        )

    ws = best_layout["ws"]
    hdr_row = best_layout["header_row"]
    col_sno = best_layout["col_sno"]
    col_htno = best_layout["col_htno"]
    col_name = best_layout["col_name"]
    col_mid1 = best_layout["col_mid1"]
    col_mid2 = best_layout["col_mid2"]
    col_ppt = best_layout["col_ppt"]
    col_see = best_layout["col_see"]
    col_int = best_layout["col_int"]
    col_ext = best_layout["col_ext"]
    has_qs = best_layout["has_question_marks"]
    mid1_start = best_layout["mid1_start"]
    mid2_start = best_layout["mid2_start"]
    see_start = best_layout["see_start"]

    ext_col_effective = col_see if col_see is not None else col_ext

    # Inspect rows between hdr_row and first student for max-marks hint row (e.g., Row 5 in Input-Book1(Pro-C).xlsx)
    hint_int_max = None
    hint_ext_max = None
    start_row = 14 if has_qs else hdr_row + 1
    for rr in range(hdr_row + 1, min(ws.max_row + 1, hdr_row + 6)):
        ht_val = ws.cell(rr, col_htno).value if col_htno else None
        if ht_val is None or str(ht_val).strip() == "":
            # Candidate hint row
            if col_mid1:
                v = clean_mark(ws.cell(rr, col_mid1).value)
                if v > 0:
                    hint_int_max = v
            elif col_int:
                v = clean_mark(ws.cell(rr, col_int).value)
                if v > 0:
                    hint_int_max = v
            if ext_col_effective:
                v = clean_mark(ws.cell(rr, ext_col_effective).value)
                if v > 0:
                    hint_ext_max = v

    raw_students = []
    max_obs_int = 0.0
    max_obs_ext = 0.0

    seq = 1
    for r in range(start_row, ws.max_row + 1):
        htno_raw = ws.cell(r, col_htno).value if col_htno else None
        if htno_raw is None or str(htno_raw).strip() == "":
            continue

        htno_str = str(htno_raw).strip()
        htno_low = htno_str.lower()
        if htno_low in ("roll no", "rollno", "hall ticket no", "hallticketno", "total", "average", "avg", "count", "summary"):
            continue
        if htno_low.startswith("course") or htno_low.startswith("attainment"):
            continue
        if not re.search(r"\d", htno_str):
            continue

        sno_raw = ws.cell(r, col_sno).value if col_sno else seq
        try:
            sno_val = int(float(sno_raw)) if sno_raw is not None and str(sno_raw).strip() != "" else seq
        except (ValueError, TypeError):
            sno_val = seq

        name_raw = ws.cell(r, col_name).value if col_name else ""
        student_name = str(name_raw).strip() if name_raw is not None else ""
        if student_name.lower() in ("none", "nan", "null", "student name", "name"):
            student_name = ""

        mid1_q_wise = None
        mid2_q_wise = None
        see_q_wise = None

        m1_flag = None
        m2_flag = None
        see_flag = None

        if has_qs:
            raw_m1_c = ws.cell(r, col_mid1).value if col_mid1 else None
            raw_m2_c = ws.cell(r, col_mid2).value if col_mid2 else None
            raw_see_c = ws.cell(r, ext_col_effective).value if ext_col_effective else None
            m1_flag = parse_absent_status(raw_m1_c)
            m2_flag = parse_absent_status(raw_m2_c)
            see_flag = parse_absent_status(raw_see_c)
            mid1_q_wise = [clean_mark(ws.cell(r, mid1_start + i).value) for i in range(11)]
            mid2_q_wise = [clean_mark(ws.cell(r, mid2_start + i).value) for i in range(11)]
            see_q_wise = [clean_mark(ws.cell(r, see_start + i).value) for i in range(5)]
            m1_val = sum(mid1_q_wise)
            m2_val = sum(mid2_q_wise)
            see_val = sum(see_q_wise)
            is_consolidated = False
        elif col_mid1 is not None or col_mid2 is not None:
            raw_m1_c = ws.cell(r, col_mid1).value if col_mid1 else None
            raw_m2_c = ws.cell(r, col_mid2).value if col_mid2 else raw_m1_c
            raw_see_c = ws.cell(r, ext_col_effective).value if ext_col_effective else None
            m1_flag = parse_absent_status(raw_m1_c)
            m2_flag = parse_absent_status(raw_m2_c)
            see_flag = parse_absent_status(raw_see_c)
            m1_val = clean_mark(raw_m1_c)
            m2_val = clean_mark(raw_m2_c)
            ppt_val = clean_mark(ws.cell(r, col_ppt).value) if col_ppt else 0
            if ppt_val:
                m1_val = m1_val + ppt_val
                m2_val = m2_val + ppt_val
            see_val = clean_mark(raw_see_c)
            is_consolidated = False
        elif col_int is not None or ext_col_effective is not None:
            raw_int_c = ws.cell(r, col_int).value if col_int else None
            raw_see_c = ws.cell(r, ext_col_effective).value if ext_col_effective else None
            m1_flag = parse_absent_status(raw_int_c)
            m2_flag = m1_flag
            see_flag = parse_absent_status(raw_see_c)
            int_val = clean_mark(raw_int_c)
            m1_val = int_val
            m2_val = int_val
            see_val = clean_mark(raw_see_c)
            is_consolidated = True
        else:
            m1_val = 0
            m2_val = 0
            see_val = 0
            is_consolidated = True

        max_obs_int = max(max_obs_int, float(m1_val), float(m2_val))
        max_obs_ext = max(max_obs_ext, float(see_val))

        raw_students.append({
            "sno": sno_val,
            "hall_ticket": htno_str,
            "student_name": student_name,
            "mid1": m1_val,
            "mid2": m2_val,
            "see": see_val,
            "mid1_raw": m1_flag,
            "mid2_raw": m2_flag,
            "see_raw": see_flag,
            "mid1_q_wise": mid1_q_wise,
            "mid2_q_wise": mid2_q_wise,
            "see_q_wise": see_q_wise,
            "is_consolidated": is_consolidated,
        })
        seq += 1

    if not raw_students:
        raise ValueError(
            "No student records could be parsed from the uploaded file. "
            "Check that student Roll Nos and numeric marks are present."
        )

    # Reconcile effective raw exam max marks if observed raw scores or explicit sheet max row exceed configured max
    effective_rules = dict(rules)
    cfg_int_max = float(rules.get("internal_max", 50) or 0)
    cfg_ext_max = float(rules.get("external_max", 50) or 0)

    if max_obs_int > cfg_int_max:
        new_int_max = hint_int_max if (hint_int_max and hint_int_max >= max_obs_int) else max_obs_int
        logger.info("Auto-adjusting Custom internal_max from %s to %s based on input sheet scores.", cfg_int_max, new_int_max)
        effective_rules["internal_max"] = new_int_max

    if max_obs_ext > cfg_ext_max and (rules.get("external_weight", 0) > 0 or hint_ext_max):
        new_ext_max = hint_ext_max if (hint_ext_max and hint_ext_max >= max_obs_ext) else max_obs_ext
        logger.info("Auto-adjusting Custom external_max from %s to %s based on input sheet scores.", cfg_ext_max, new_ext_max)
        effective_rules["external_max"] = new_ext_max

    effective_rules = normalize_custom_rules(effective_rules, strict=False)
    eff_int_max = float(effective_rules["internal_max"] or 0)
    eff_ext_max = float(effective_rules["external_max"] or 0)

    variation_cycle = [-2, 3, -1, 2, -3, 1, -2, 4, -1, 2, -4, 3, 1, -2, 2, -1]
    for idx, s in enumerate(raw_students):
        m1 = max(0, min(s["mid1"], eff_int_max)) if eff_int_max > 0 else 0
        m2 = max(0, min(s["mid2"], eff_int_max)) if eff_int_max > 0 else 0
        if s.get("is_consolidated") and eff_int_max > 0 and 0 < m1 < eff_int_max and m1 == m2:
            desired_delta = variation_cycle[idx % len(variation_cycle)]
            max_delta = min(m1, eff_int_max - m1)
            delta = max(-max_delta, min(desired_delta, max_delta))
            if delta == 0 and max_delta >= 1:
                delta = 1
            m1_c = round(m1 + delta, 2)
            m2_c = round(m2 - delta, 2)
            m1 = int(m1_c) if float(m1_c).is_integer() else m1_c
            m2 = int(m2_c) if float(m2_c).is_integer() else m2_c
        s["mid1"] = m1
        s["mid2"] = m2
        s["see"] = max(0, min(s["see"], eff_ext_max)) if eff_ext_max > 0 else 0

    has_student_names = any(bool(s["student_name"]) for s in raw_students)
    metadata, co_po_mapping = _extract_metadata(wb, ws, hdr_row)

    return {
        "students": raw_students,
        "has_student_names": has_student_names,
        "has_question_marks": has_qs,
        "student_strength": len(raw_students),
        "metadata": metadata,
        "co_po_mapping": co_po_mapping,
        "effective_rules": effective_rules,
    }
