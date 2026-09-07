import openpyxl

def clean_mark(value):
    """
    Cleans raw mark value from excel sheet.
    Converts 'AB', 'A', None, or empty string to 0.
    Otherwise converts to integer.
    """
    if value is None:
        return 0
    val_str = str(value).strip().upper()
    if val_str in ('AB', 'A', 'ABSENT', 'ABS', '', 'NONE'):
        return 0
    try:
        return int(round(float(value)))
    except ValueError:
        return 0

def parse_input_book(filepath):
    """
    Parses the raw input Excel file for 70-30 mode.
    Expects sheet with columns: S. No, Hall Ticket / Roll No, MID I, MID II, End Semester.
    Returns a dictionary with parsed students and metadata.
    """
    wb = openpyxl.load_workbook(filepath, data_only=True)
    sheet = wb.active
    
    students = []
    headers = {}
    header_row_idx = -1
    
    # 1. Locate the header row by searching for 'Hall Ticket' or 'Roll No'
    for r in range(1, 15):
        row_vals = [str(sheet.cell(row=r, column=c).value).strip() if sheet.cell(row=r, column=c).value is not None else "" for c in range(1, sheet.max_column + 1)]
        for idx, val in enumerate(row_vals):
            val_clean = val.lower().replace(" ", "").replace(".", "").replace("-", "")
            if "hallticket" in val_clean or "rollno" in val_clean:
                header_row_idx = r
                break
        if header_row_idx != -1:
            break
            
    if header_row_idx == -1:
        header_row_idx = 1
        
    for col in range(1, sheet.max_column + 1):
        val = sheet.cell(row=header_row_idx, column=col).value
        if val is not None:
            col_name = str(val).strip().lower().replace(" ", "").replace(".", "").replace("-", "")
            headers[col_name] = col
            
    col_htno = headers.get("hallticketno", headers.get("rollno", headers.get("hallticket", 2)))
    col_mid1 = headers.get("midi", headers.get("mid1", 3))
    col_mid2 = headers.get("midii", headers.get("mid2", 4))
    col_see = headers.get("endsemester", headers.get("see", headers.get("endsem", 5)))

    start_row = header_row_idx + 1
    
    for r in range(start_row, sheet.max_row + 1):
        htno = sheet.cell(row=r, column=col_htno).value
        if htno is None or str(htno).strip() == "" or str(htno).strip().lower() in ("s. no", "hall ticket.no", "total", "average", "none", "roll no"):
            continue
            
        mid1_raw = sheet.cell(row=r, column=col_mid1).value
        mid2_raw = sheet.cell(row=r, column=col_mid2).value
        see_raw = sheet.cell(row=r, column=col_see).value
        
        students.append({
            "sno": len(students) + 1,
            "hall_ticket_no": str(htno).strip(),
            "mid1": clean_mark(mid1_raw),
            "mid2": clean_mark(mid2_raw),
            "see": clean_mark(see_raw),
            "mid1_raw": mid1_raw if mid1_raw is not None else "AB",
            "mid2_raw": mid2_raw if mid2_raw is not None else "AB",
            "see_raw": see_raw if see_raw is not None else "AB",
        })
        
    if len(students) == 0:
        raise ValueError("No student records could be parsed from the 70-30 input sheet. Please check headers ('Hall Ticket.No', 'MID I', 'MID II', 'End Semester').")

    return {
        "students": students,
        "student_strength": len(students)
    }
