"""
Bloom's Taxonomy & Course Outcome Classifier.
Analyzes examination questions, maps cognitive verbs to Bloom's Revised Taxonomy levels (L1–L6),
and suggests appropriate Course Outcomes (CO).
"""

import re
from .ai_service import query_llm

BLOOMS_LEVELS = {
    'L1': {
        'name': 'Remembering',
        'verbs': {'define', 'describe', 'identify', 'label', 'list', 'match', 'name', 'recall', 'reproduce', 'state'},
        'color': '#64748b',
        'complexity': 'Foundational'
    },
    'L2': {
        'name': 'Understanding',
        'verbs': {'classify', 'compare', 'distinguish', 'explain', 'express', 'illustrate', 'indicate', 'interpret', 'paraphrase', 'summarize'},
        'color': '#0284c7',
        'complexity': 'Foundational'
    },
    'L3': {
        'name': 'Applying',
        'verbs': {'apply', 'calculate', 'choose', 'compute', 'demonstrate', 'develop', 'implement', 'operate', 'solve', 'utilize'},
        'color': '#16a34a',
        'complexity': 'Intermediate'
    },
    'L4': {
        'name': 'Analyzing',
        'verbs': {'analyze', 'categorize', 'contrast', 'deduce', 'differentiate', 'discriminate', 'examine', 'experiment', 'inspect', 'test'},
        'color': '#d97706',
        'complexity': 'Advanced'
    },
    'L5': {
        'name': 'Evaluating',
        'verbs': {'appraise', 'argue', 'assess', 'conclude', 'critique', 'defend', 'evaluate', 'judge', 'justify', 'validate'},
        'color': '#9333ea',
        'complexity': 'Advanced'
    },
    'L6': {
        'name': 'Creating',
        'verbs': {'compose', 'construct', 'create', 'design', 'formulate', 'generate', 'integrate', 'plan', 'synthesize'},
        'color': '#e11d48',
        'complexity': 'Expert'
    }
}


def classify_question_text(question_text, default_co='CO1'):
    """
    Classifies a question into Bloom's Taxonomy level and provides pedagogical tagging.
    
    Args:
        question_text: Raw question prompt string.
        default_co: Default CO fallback if unassigned.
        
    Returns:
        dict: Bloom's Level (L1-L6), Level Name, Cognitive Complexity, and Recommended CO.
    """
    if not question_text or not question_text.strip():
        return {
            'level': 'L1',
            'level_name': 'Remembering',
            'complexity': 'Foundational',
            'recommended_co': default_co,
            'color': '#64748b',
            'matched_verbs': []
        }

    q_clean = question_text.strip().lower()
    words = set(re.findall(r'\b[a-z]{3,}\b', q_clean))

    detected_level = None
    matched_verbs = []

    # Check highest levels first (L6 down to L1) to prioritize higher-order demands
    for lvl in ['L6', 'L5', 'L4', 'L3', 'L2', 'L1']:
        verbs_in_lvl = BLOOMS_LEVELS[lvl]['verbs']
        matches = words.intersection(verbs_in_lvl)
        if matches:
            detected_level = lvl
            matched_verbs = list(matches)
            break

    if not detected_level:
        # Check first 3 words of the question for question patterns (e.g., "What is", "How do you")
        if q_clean.startswith(('what is', 'define', 'state', 'list', 'name')):
            detected_level = 'L1'
        elif q_clean.startswith(('explain', 'describe', 'discuss')):
            detected_level = 'L2'
        elif q_clean.startswith(('solve', 'calculate', 'find', 'compute')):
            detected_level = 'L3'
        elif q_clean.startswith(('compare', 'contrast', 'analyze', 'differentiate')):
            detected_level = 'L4'
        elif q_clean.startswith(('design', 'develop', 'construct', 'implement')):
            detected_level = 'L6'
        else:
            detected_level = 'L2'

    lvl_meta = BLOOMS_LEVELS[detected_level]

    # Suggest CO based on Bloom's level heuristic if not explicitly targeted
    # L1/L2 -> typically CO1/CO2, L3/L4 -> CO3/CO4, L5/L6 -> CO4/CO5
    if detected_level in ['L1', 'L2']:
        suggested_co = 'CO1'
    elif detected_level == 'L3':
        suggested_co = 'CO2'
    elif detected_level == 'L4':
        suggested_co = 'CO3'
    elif detected_level == 'L5':
        suggested_co = 'CO4'
    else:
        suggested_co = 'CO5'

    return {
        'question': question_text,
        'level': detected_level,
        'level_name': lvl_meta['name'],
        'complexity': lvl_meta['complexity'],
        'recommended_co': suggested_co,
        'color': lvl_meta['color'],
        'matched_verbs': matched_verbs
    }
