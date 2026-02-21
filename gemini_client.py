import google.generativeai as genai
from gemini_key_manager import GeminiKeyManager

key_manager = GeminiKeyManager()

def get_gemini_model():
    api_key = key_manager.get_key()
    genai.configure(api_key=api_key)

    return genai.GenerativeModel("gemini-2.5-flash")
