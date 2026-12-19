"""Dependency-free PDF 1.4 summary report generator for OBE CO-PO Accreditation Dossiers."""
import io
import textwrap


def _pdf_escape(text: str) -> str:
    cleaned = str(text or '').encode('latin-1', errors='replace').decode('latin-1')
    return cleaned.replace('\\', '\\\\').replace('(', '\\(').replace(')', '\\)')


def _build_pdf_document(pages_ops: list) -> bytes:
    """Assemble valid multi-page PDF 1.4 bytes with standard Helvetica / Helvetica-Bold fonts."""
    objects = []

    def add_obj(body: bytes) -> int:
        objects.append(body)
        return len(objects)

    font_reg_id = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>")
    font_bold_id = add_obj(b"<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold >>")

    content_ids = []
    for ops in pages_ops:
        stream_bytes = ops.encode('latin-1', errors='replace')
        c_body = (
            f"<< /Length {len(stream_bytes)} >>\nstream\n".encode('ascii')
            + stream_bytes
            + b"\nendstream"
        )
        content_ids.append(add_obj(c_body))

    pages_placeholder_id = len(objects) + 1
    page_ids = []
    for cid in content_ids:
        p_obj = (
            f"<< /Type /Page /Parent {pages_placeholder_id} 0 R "
            f"/MediaBox [0 0 595 842] "
            f"/Resources << /Font << /F1 {font_reg_id} 0 R /F2 {font_bold_id} 0 R >> >> "
            f"/Contents {cid} 0 R >>"
        ).encode('ascii')
        page_ids.append(add_obj(p_obj))

    kids_str = " ".join(f"{pid} 0 R" for pid in page_ids)
    pages_obj = f"<< /Type /Pages /Kids [ {kids_str} ] /Count {len(page_ids)} >>".encode('ascii')
    # Insert pages object at its reserved ID
    objects.insert(pages_placeholder_id - 1, pages_obj)

    catalog_id = add_obj(f"<< /Type /Catalog /Pages {pages_placeholder_id} 0 R >>".encode('ascii'))

    out = io.BytesIO()
    out.write(b"%PDF-1.4\n%\xe2\xe3\xcf\xd3\n")
    offsets = []
    for idx, obj in enumerate(objects, start=1):
        offsets.append(out.tell())
        out.write(f"{idx} 0 obj\n".encode('ascii'))
        out.write(obj)
        out.write(b"\nendobj\n")

    xref_pos = out.tell()
    out.write(f"xref\n0 {len(objects) + 1}\n".encode('ascii'))
    out.write(b"0000000000 65535 f \n")
    for off in offsets:
        out.write(f"{off:010d} 00000 n \n".encode('ascii'))
    out.write(
        f"trailer\n<< /Size {len(objects) + 1} /Root {catalog_id} 0 R >>\nstartxref\n{xref_pos}\n%%EOF".encode('ascii')
    )
    return out.getvalue()


def build_report_summary_pdf(report, target_threshold: float = 2.0) -> bytes:
    """Build an institutional CO-PO & CQI summary PDF directly from GeneratedReport."""
    cfg = report.course_config
    co_data = report.co_attainments or {}
    po_data = report.po_attainments or {}
    ml = report.ml_insights or {}
    ai = report.ai_insights or {}

    lines_ops = []
    y = 795

    def text_cmd(x, ypos, size, font_key, content):
        return f"BT /{font_key} {size} Tf 1 0 0 1 {x} {ypos} Tm ({_pdf_escape(content)}) Tj ET"

    # Banner Header
    lines_ops.append("0.10 0.45 0.91 rg 42 782 511 40 re f 0 0 0 rg")
    lines_ops.append("1 1 1 rg " + text_cmd(54, 804, 14, "F2", "ATTAINMENTPRO - OBE ACCREDITATION SUMMARY REPORT") + " 0 0 0 rg")
    lines_ops.append("0.88 0.94 1 rg " + text_cmd(54, 789, 9, "F1", f"{cfg.college_name or 'Engineering Institution'}  |  {report.get_attainment_type_display()}") + " 0 0 0 rg")

    y = 762
    lines_ops.append(text_cmd(42, y, 11, "F2", f"Course: {cfg.course_name} ({cfg.course_code})"))
    y -= 15
    lines_ops.append(text_cmd(42, y, 9.5, "F1", f"Department: {cfg.department or 'N/A'}   |   Regulation: {cfg.regulation or 'N/A'}"))
    y -= 14
    lines_ops.append(text_cmd(42, y, 9.5, "F1", f"Academic Year: {cfg.academic_year or 'N/A'}   |   Faculty: {cfg.faculty_name or 'N/A'}   |   Students: {cfg.total_students}"))
    y -= 10
    lines_ops.append("0.80 0.85 0.92 RG 0.8 w 42 " + str(y) + " m 553 " + str(y) + " l S 0 0 0 RG")

    # Section 1: CO Attainment Summary
    y -= 20
    lines_ops.append("0.10 0.45 0.91 rg " + text_cmd(42, y, 11, "F2", f"1. Course Outcome (CO) Attainment (Target Benchmark: {target_threshold:.2f} / 3.00)") + " 0 0 0 rg")
    y -= 16
    lines_ops.append("0.94 0.96 0.98 rg 42 " + str(y - 4) + " 511 16 re f 0 0 0 rg")
    lines_ops.append(text_cmd(48, y, 9, "F2", "Outcome"))
    lines_ops.append(text_cmd(150, y, 9, "F2", "Calculated Level"))
    lines_ops.append(text_cmd(280, y, 9, "F2", "Target"))
    lines_ops.append(text_cmd(390, y, 9, "F2", "Status"))
    y -= 16

    for idx in range(1, 6):
        k = f"CO{idx}"
        raw = co_data.get(k, 0.0)
        val = float(raw.get('avg_attainment', raw.get('final', 0.0)) if isinstance(raw, dict) else (raw or 0.0))
        status = "Attained" if val >= target_threshold else "Target Not Met"
        lines_ops.append(text_cmd(48, y, 9, "F2", k))
        lines_ops.append(text_cmd(150, y, 9, "F1", f"{val:.2f} / 3.00"))
        lines_ops.append(text_cmd(280, y, 9, "F1", f"{target_threshold:.2f}"))
        lines_ops.append(text_cmd(390, y, 9, "F2", status))
        y -= 14

    # Section 2: PO / PSO Matrix
    y -= 12
    lines_ops.append("0.02 0.59 0.41 rg " + text_cmd(42, y, 11, "F2", "2. Program Outcome (PO1-PO12 & PSO1-PSO3) Attainments") + " 0 0 0 rg")
    y -= 16
    po_items = [f"{k}: {float(v):.2f}" for k, v in po_data.items() if v is not None]
    if not po_items:
        po_items = ["No mapped PO/PSO scores stored."]
    for i in range(0, len(po_items), 5):
        row_text = "    |    ".join(po_items[i:i+5])
        lines_ops.append(text_cmd(48, y, 9, "F1", row_text))
        y -= 14

    # Section 3: ML Risk & Clustering Summary
    y -= 12
    lines_ops.append("0.49 0.23 0.93 rg " + text_cmd(42, y, 11, "F2", "3. Machine Learning Student Intelligence Summary") + " 0 0 0 rg")
    y -= 16
    risk_sum = (ml.get('risk_analysis') or {}).get('summary') or {}
    if risk_sum:
        lines_ops.append(text_cmd(48, y, 9, "F1", f"High Risk: {risk_sum.get('high_risk', 0)} ({risk_sum.get('high_risk_pct', 0)}%)   |   Moderate Risk: {risk_sum.get('moderate_risk', 0)} ({risk_sum.get('moderate_risk_pct', 0)}%)   |   Low Risk: {risk_sum.get('low_risk', 0)} ({risk_sum.get('low_risk_pct', 0)}%)"))
        y -= 14
    cohorts = (ml.get('clustering') or {}).get('cohort_summary') or []
    for c in cohorts[:4]:
        lines_ops.append(text_cmd(48, y, 8.8, "F1", f"- {c.get('title')}: {c.get('count')} students ({c.get('percentage')}%), Avg Score: {c.get('average_score')}%"))
        y -= 13

    # Section 4: CQI Action Plan Excerpt
    y -= 12
    lines_ops.append("0.10 0.45 0.91 rg " + text_cmd(42, y, 11, "F2", "4. Continuous Quality Improvement (CQI) Notes") + " 0 0 0 rg")
    y -= 15
    cqi_md = (ai.get('cqi_markdown') or "Review CO gaps against target threshold and plan targeted remedial tutorials.").replace('#', '').replace('*', '').replace('`', '')
    wrapped = []
    for raw_line in cqi_md.splitlines():
        raw_line = raw_line.strip()
        if not raw_line:
            continue
        wrapped.extend(textwrap.wrap(raw_line, width=92))
    for line in wrapped[:14]:
        if y < 55:
            break
        lines_ops.append(text_cmd(48, y, 8.4, "F1", line))
        y -= 11.5

    # Footer
    lines_ops.append("0.45 0.50 0.58 rg " + text_cmd(42, 32, 8, "F1", f"Generated by AttainmentPro OBE Automation Platform | Report ID: {report.id}") + " 0 0 0 rg")
    return _build_pdf_document(["\n".join(lines_ops)])
