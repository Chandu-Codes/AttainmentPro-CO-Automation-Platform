"""
AI Service Gateway.
Connects to OpenAI-compatible or Google Gemini endpoints when an API key is provided,
or seamlessly falls back to high-fidelity rule-based domain synthesis.
"""

import os
import json
import logging
import requests

logger = logging.getLogger(__name__)


def get_ai_client_config():
    """Retrieves available AI configurations from environment or settings."""
    openai_key = os.environ.get('OPENAI_API_KEY', '').strip()
    gemini_key = os.environ.get('GEMINI_API_KEY', '').strip()
    api_base = os.environ.get('AI_API_BASE', 'https://api.openai.com/v1').strip()
    model_name = os.environ.get('AI_MODEL_NAME', 'gpt-4o-mini').strip()

    return {
        'openai_key': openai_key,
        'gemini_key': gemini_key,
        'api_base': api_base,
        'model_name': model_name,
        'has_live_llm': bool(openai_key or gemini_key)
    }


def query_llm(prompt, system_instruction=None, fallback_generator=None, max_tokens=1000):
    """
    Submits a prompt to an AI model if configured, or executes the domain fallback generator.
    
    Args:
        prompt: The user/context prompt.
        system_instruction: Optional system instruction for the LLM.
        fallback_generator: Callable returning default high-quality response if LLM is unavailable.
        max_tokens: Maximum tokens for completion.
        
    Returns:
        dict: {'content': str, 'source': 'live_ai' | 'expert_system', 'model': str}
    """
    config = get_ai_client_config()

    # 1. Try OpenAI-compatible endpoint if OPENAI_API_KEY exists
    if config['openai_key']:
        try:
            headers = {
                'Authorization': f"Bearer {config['openai_key']}",
                'Content-Type': 'application/json'
            }
            messages = []
            if system_instruction:
                messages.append({'role': 'system', 'content': system_instruction})
            messages.append({'role': 'user', 'content': prompt})

            payload = {
                'model': config['model_name'],
                'messages': messages,
                'max_tokens': max_tokens,
                'temperature': 0.4
            }

            url = f"{config['api_base'].rstrip('/')}/chat/completions"
            resp = requests.post(url, headers=headers, json=payload, timeout=15)
            
            if resp.status_code == 200:
                data = resp.json()
                content = data['choices'][0]['message']['content'].strip()
                return {
                    'content': content,
                    'source': 'live_ai',
                    'model': config['model_name']
                }
            else:
                logger.warning("OpenAI API returned status %s: %s", resp.status_code, resp.text)
        except Exception as e:
            logger.warning("Error contacting live AI provider: %s", e)

    # 2. Try Google Gemini API if GEMINI_API_KEY exists
    if config['gemini_key']:
        try:
            url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key={config['gemini_key']}"
            payload = {
                "contents": [{"parts": [{"text": f"{system_instruction or ''}\n\n{prompt}"}]}],
                "generationConfig": {"temperature": 0.4, "maxOutputTokens": max_tokens}
            }
            resp = requests.post(url, json=payload, timeout=15)
            if resp.status_code == 200:
                data = resp.json()
                content = data['candidates'][0]['content']['parts'][0]['text'].strip()
                return {
                    'content': content,
                    'source': 'live_ai',
                    'model': 'gemini-1.5-flash'
                }
        except Exception as e:
            logger.warning("Error contacting Gemini API: %s", e)

    # 3. Fallback to expert domain generator
    if callable(fallback_generator):
        content = fallback_generator()
    else:
        content = "Analysis completed. Review the calculated course attainment metrics and targeted student interventions."

    return {
        'content': content,
        'source': 'expert_system',
        'model': 'AttainSync OBE Intelligence Engine'
    }
