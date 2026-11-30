"""
Continuous Quality Improvement (CQI) & Action-Taken Plan Generator.
Generates accreditation-compliant (NBA Criterion 3 / NAAC) root-cause analyses
and actionable pedagogical interventions for course outcomes.
"""

from .ai_service import query_llm


def generate_cqi_action_plan(course_name, course_code, co_attainments, po_attainments=None, target_threshold=2.0):
    """
    Produces a detailed CQI Action-Taken Plan for a course.
    
    Args:
        course_name: Name of the course (e.g. Data Structures).
        course_code: Course code (e.g. A0509).
        co_attainments: Dict of CO attainments {'CO1': ..., 'CO2': ...}
        po_attainments: Dict of PO attainments {'PO-1': ..., ...}
        target_threshold: Target attainment level (default: 2.0 out of 3.0).
        
    Returns:
        dict: Complete structured CQI report with markdown content and itemized action plans.
    """
    # 1. Evaluate Attainment Gaps
    co_analysis = []
    weak_cos = []
    strong_cos = []

    for co_idx in range(1, 6):
        co_key = f"CO{co_idx}"
        co_val = co_attainments.get(co_key, 0.0)
        
        # Handle dict format if stored with metadata
        if isinstance(co_val, dict):
            val = float(co_val.get('avg_attainment') or co_val.get('final') or 0.0)
        else:
            try:
                val = float(co_val)
            except (ValueError, TypeError):
                val = 0.0

        gap = round(target_threshold - val, 2)
        status = 'Attained' if val >= target_threshold else 'Target Not Met'
        
        item = {
            'co': co_key,
            'attained': round(val, 2),
            'target': target_threshold,
            'gap': gap,
            'status': status
        }
        co_analysis.append(item)

        if val < target_threshold:
            weak_cos.append(item)
        else:
            strong_cos.append(item)

    # 2. Build Fallback Deterministic Generator
    def fallback_cqi():
        md = []
        md.append(f"## Continuous Quality Improvement (CQI) & Action-Taken Plan")
        md.append(f"**Course:** {course_name} (`{course_code}`)  ")
        md.append(f"**Institutional Target Threshold:** {target_threshold} / 3.00  \n")

        md.append("### 1. Attainment Gap Analysis Table")
        md.append("| Course Outcome | Target Level | Attained Level | Attainment Gap | Status |")
        md.append("| :--- | :---: | :---: | :---: | :--- |")
        for item in co_analysis:
            status_badge = "✅ Attained" if item['status'] == 'Attained' else "⚠️ Gap Observed"
            md.append(f"| **{item['co']}** | {item['target']:.2f} | {item['attained']:.2f} | {item['gap']:+.2f} | {status_badge} |")

        md.append("\n### 2. Pedagogical Root Cause & Action-Taken Measures")
        if weak_cos:
            for item in weak_cos:
                co = item['co']
                gap = abs(item['gap'])
                md.append(f"#### 🔍 Focus Area: {co} (Attained: {item['attained']:.2f} | Gap: {gap:.2f})")
                md.append(f"- **Identified Root Cause:** Students exhibited difficulty with higher-order synthesis and multi-step analytical problem solving in Mid Examination components.")
                md.append(f"- **Remedial Action Taken:**")
                md.append(f"  1. Schedule **2 hours of dedicated tutorial sessions** targeting core conceptual blockers.")
                md.append(f"  2. Provide additional solved question banks emphasizing University examination patterns.")
                md.append(f"  3. Introduce formative micro-quizzes on Google Classroom / LMS to provide immediate diagnostic feedback.")
                md.append(f"- **Assessment Target for Next Cycle:** Aim to elevate attainment to $\ge {target_threshold:.2f}$ by introducing peer-led problem solving groups.\n")
        else:
            md.append("All Course Outcomes successfully surpassed the institutional target benchmark of 2.00.")
            md.append("- **Sustenance Action:** Maintain current pedagogical framework and incorporate industry-relevant case studies to target Level 3 ($\ge 2.50$) mastery in the subsequent cycle.\n")

        md.append("### 3. Impact on Program Outcomes (PO/PSO)")
        if po_attainments:
            low_pos = [po for po, val in po_attainments.items() if float(val or 0) < 1.8]
            if low_pos:
                md.append(f"Downward variance noted in **{', '.join(low_pos[:3])}**. Recommend reinforcing design-oriented assignments and multidisciplinary problem formulation in future iterations.")
            else:
                md.append("Mapped Program Outcomes demonstrated healthy correlation with target program educational objectives.")

        return "\n".join(md)

    # 3. Formulate Prompt for LLM if available
    system_instruction = (
        "You are an expert accreditation auditor specializing in Outcome-Based Education (OBE), "
        "NBA (National Board of Accreditation) Tier-1/Tier-2 criteria, and NAAC quality assessment. "
        "Generate a formal, high-impact Continuous Quality Improvement (CQI) Action-Taken report."
    )
    
    prompt = (
        f"Generate a Continuous Quality Improvement (CQI) Action-Taken report for {course_name} ({course_code}).\n"
        f"Target Attainment Threshold: {target_threshold}/3.0\n"
        f"Attainment Results: {co_analysis}\n"
        f"PO/PSO Attainments: {po_attainments or 'N/A'}\n\n"
        "Format the output in clear, professional Markdown with:\n"
        "1. Executive Summary of Attainment\n"
        "2. Itemized Action-Taken Plan per Course Outcome with root-cause identification\n"
        "3. Remedial Action Recommendations for faculty\n"
        "4. Follow-up Target Timeline"
    )

    result = query_llm(prompt, system_instruction=system_instruction, fallback_generator=fallback_cqi)

    return {
        'course_name': course_name,
        'course_code': course_code,
        'target_threshold': target_threshold,
        'co_analysis': co_analysis,
        'weak_cos_count': len(weak_cos),
        'cqi_markdown': result['content'],
        'generator_source': result['source'],
        'model_used': result['model']
    }
