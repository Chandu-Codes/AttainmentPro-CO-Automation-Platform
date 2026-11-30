"""
RAG (Retrieval-Augmented Generation) Course Copilot.
Enables conversational queries over course attainment datasets, student risk profiles,
and accreditation benchmarks with context-grounded citations.
"""

from .ai_service import query_llm


def build_course_knowledge_context(report_data):
    """
    Constructs structured contextual documents from a GeneratedReport dictionary.
    """
    config = report_data.get('config', {})
    co_data = report_data.get('co_attainments', {})
    po_data = report_data.get('po_attainments', {})
    ml_insights = report_data.get('ml_insights', {})

    lines = []
    lines.append(f"COURSE CONTEXT:")
    lines.append(f"- Course: {config.get('course_name', 'N/A')} ({config.get('course_code', 'N/A')})")
    lines.append(f"- Academic Year: {config.get('academic_year', 'N/A')}, Semester: {config.get('year_semester', 'N/A')}")
    lines.append(f"- Regulation: {config.get('regulation', 'N/A')}")
    lines.append(f"- Department: {config.get('department', 'N/A')}")
    lines.append(f"- Faculty In-Charge: {config.get('faculty_name', 'N/A')}")
    lines.append(f"- Total Students Evaluated: {config.get('total_students', 0)}")
    lines.append(f"- Attainment Evaluation Mode: {report_data.get('attainment_type', '70_30')}")

    lines.append(f"\nCOURSE OUTCOME (CO) ATTAINMENT SCORES (Scale 1.0 to 3.0):")
    for k, v in co_data.items():
        if isinstance(v, dict):
            avg = v.get('avg_attainment') or v.get('final') or 0.0
            lines.append(f"- {k}: {avg} (Level 3: {v.get('lvl3_pct', 0)}%, Level 2: {v.get('lvl2_pct', 0)}%, Level 1: {v.get('lvl1_pct', 0)}%)")
        else:
            lines.append(f"- {k}: {v}")

    lines.append(f"\nPROGRAM OUTCOME (PO/PSO) ATTAINMENT SCORES:")
    for k, v in po_data.items():
        val = round(float(v), 2) if v is not None else 0.0
        lines.append(f"- {k}: {val}")

    # Add ML cohort & risk context if available
    risk_summary = ml_insights.get('risk_analysis', {}).get('summary', {})
    if risk_summary:
        lines.append(f"\nSTUDENT RISK ANALYTICS (ML ENGINE):")
        lines.append(f"- High Risk Students: {risk_summary.get('high_risk', 0)} ({risk_summary.get('high_risk_pct', 0)}%)")
        lines.append(f"- Moderate Risk Students: {risk_summary.get('moderate_risk', 0)} ({risk_summary.get('moderate_risk_pct', 0)}%)")
        lines.append(f"- On Track / Low Risk: {risk_summary.get('low_risk', 0)} ({risk_summary.get('low_risk_pct', 0)}%)")

    top_at_risk = ml_insights.get('risk_analysis', {}).get('at_risk_students', [])[:5]
    if top_at_risk:
        lines.append(f"- Sample At-Risk Students requiring intervention:")
        for st in top_at_risk:
            lines.append(f"  * {st.get('hall_ticket')} ({st.get('name')}): Weakest in {st.get('weakest_co')}, Mean Score {st.get('mean_score')}% [{st.get('risk_category')}]")

    clustering = ml_insights.get('clustering', {}).get('cohort_summary', [])
    if clustering:
        lines.append(f"\nSTUDENT COHORTS (K-MEANS CLUSTERING):")
        for cl in clustering:
            lines.append(f"- {cl.get('title')}: {cl.get('count')} students ({cl.get('percentage')}%), Avg Score: {cl.get('average_score')}%")

    return "\n".join(lines)


def ask_course_copilot(query, report_data):
    """
    Answers a faculty question using Retrieval-Augmented Generation over course data.
    
    Args:
        query: User question string.
        report_data: Dictionary containing course configuration, CO/PO results, and ML insights.
        
    Returns:
        dict: {'answer': str, 'source': str, 'grounding_topics': list}
    """
    context = build_course_knowledge_context(report_data)
    query_lower = query.lower()

    # Deterministic fallback answer generator based on intent matching
    def fallback_answer():
        co_data = report_data.get('co_attainments', {})
        config = report_data.get('config', {})
        ml_insights = report_data.get('ml_insights', {})
        
        # Calculate lowest and highest COs
        co_scores = []
        for k, v in co_data.items():
            val = v.get('avg_attainment') or v.get('final') if isinstance(v, dict) else v
            try: co_scores.append((k, float(val)))
            except: pass
            
        co_scores.sort(key=lambda x: x[1])

        if 'lowest' in query_lower or 'weakest' in query_lower or 'poor' in query_lower:
            if co_scores:
                lowest_co, lowest_val = co_scores[0]
                return f"Based on the course evaluation data for **{config.get('course_name')}**, the outcome with the lowest attainment is **{lowest_co}** at **{lowest_val:.2f} / 3.00**. We recommend scheduling targeted remedial tutorials and reviewing Mid-Exam question difficulty for this specific outcome."
        elif any(w in query_lower for w in ['risk', 'struggling', 'fail', 'remedial', 'help', 'vulnerable', 'weak']):
            risk = ml_insights.get('risk_analysis', {})
            summary = risk.get('summary', {})
            high_count = summary.get('high_risk', 0)
            mod_count = summary.get('moderate_risk', 0)
            students = risk.get('at_risk_students', [])[:3]
            st_text = ", ".join([f"{s.get('hall_ticket')} ({s.get('weakest_co')})" for s in students]) if students else "None"
            return f"The ML Risk Predictor identified **{high_count} High Risk** and **{mod_count} Moderate Risk** students. The most vulnerable students needing immediate remedial intervention include: {st_text}."
        elif 'po' in query_lower or 'program outcome' in query_lower:
            po_data = report_data.get('po_attainments', {})
            po_items = [(k, float(v)) for k, v in po_data.items() if v]
            if po_items:
                po_items.sort(key=lambda x: x[1], reverse=True)
                top_po = po_items[0]
                low_po = po_items[-1]
                return f"Program Outcome attainments range from **{top_po[0]} ({top_po[1]:.2f})** (highest) to **{low_po[0]} ({low_po[1]:.2f})** (lowest). Ensure lab assignments and project work reinforce the lower-scoring competency."
        elif 'summary' in query_lower or 'overview' in query_lower:
            return f"**Course Performance Overview:** {config.get('course_name')} ({config.get('course_code')}) enrolled **{config.get('total_students')} students**. Average CO attainment stands across 5 defined course outcomes, mapped into program outcomes PO1–PO12 and PSOs. Check the Continuous Quality Improvement tab for the accreditation action plan."

        return f"Regarding your question about **{config.get('course_name')}**: Total student strength is {config.get('total_students', 'N/A')}. The course attainment analysis has been validated and recorded. You can inspect specific CO levels and PO mappings directly from the analytical dashboard."

    system_instruction = (
        "You are the 'AttainSync Course Copilot', an AI pair-programmer and academic OBE accreditation assistant. "
        "Answer faculty questions concisely and accurately using ONLY the provided course context. "
        "Cite specific numbers, percentages, and student IDs where relevant. Use professional academic terminology."
    )

    prompt = (
        f"KNOWLEDGE BASE CONTEXT:\n{context}\n\n"
        f"FACULTY QUESTION: {query}\n\n"
        "Please provide a clear, helpful, and concise answer grounded in the course data above."
    )

    res = query_llm(prompt, system_instruction=system_instruction, fallback_generator=fallback_answer, max_tokens=600)

    return {
        'query': query,
        'answer': res['content'],
        'source': res['source'],
        'model': res['model']
    }
