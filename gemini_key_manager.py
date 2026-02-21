import itertools
import threading
from config import GEMINI_API_KEYS

class GeminiKeyManager:
    def __init__(self):
        if not GEMINI_API_KEYS:
            raise ValueError("No Gemini API keys provided")

        self._lock = threading.Lock()
        self._keys_cycle = itertools.cycle(GEMINI_API_KEYS)
        self._current_key = next(self._keys_cycle)

    def get_key(self) -> str:
        with self._lock:
            return self._current_key

    def rotate_key(self) -> str:
        with self._lock:
            self._current_key = next(self._keys_cycle)
            print("🔁 Rotated Gemini API Key")
            return self._current_key
