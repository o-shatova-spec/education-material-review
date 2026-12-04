
"""Контроль частоти запитів до Gemini API.

Обмежує кількість запитів у межах одного
процесу Streamlit.
"""

import time
import threading
from collections import deque


MAX_REQUESTS_PER_MINUTE = 10
WINDOW_SECONDS = 60

_request_times = deque()
_request_lock = threading.Lock()


def wait_for_request_slot():
    """Дочекатися дозволеного моменту для наступного запиту."""

    while True:
        with _request_lock:
            now = time.monotonic()

            # Прибираємо запити, старші за 60 секунд.
            while (
                _request_times
                and now - _request_times[0] >= WINDOW_SECONDS
            ):
                _request_times.popleft()

            if len(_request_times) < MAX_REQUESTS_PER_MINUTE:
                _request_times.append(now)
                return

            wait_seconds = max(
                0.1,
                WINDOW_SECONDS - (now - _request_times[0]) + 0.1
            )

        # Не блокуємо інші потоки під час очікування.
        time.sleep(min(wait_seconds, 5))
