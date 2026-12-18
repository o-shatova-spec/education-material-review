"""Спільне обмеження частоти запитів до Gemini в одному процесі.

Це локальна межа RPM, а не офіційна квота Google і не обмеження токенів.
Модулі мають повідомляти про HTTP 429 через pause_after_quota_error().
Повторних запитів або автоматичного поновлення цей модуль не виконує.
"""

from __future__ import annotations

import math
import threading
import time
from collections import deque
from collections.abc import Mapping
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from typing import Callable


MAX_REQUESTS_PER_MINUTE = 10
WINDOW_SECONDS = 60
_STOP_POLL_SECONDS = 0.5

_request_times: deque[float] = deque()
_request_lock = threading.Lock()
_quota_paused = False
_resume_not_before = 0.0
_usage = {
    "responses_with_usage": 0,
    "prompt_token_count": 0,
    "candidates_token_count": 0,
    "total_token_count": 0,
    "cached_content_token_count": 0,
}


class GeminiQuotaPaused(RuntimeError):
    """Локальний захист від нових запитів після отримання HTTP 429."""


class GeminiRequestCancelled(RuntimeError):
    """Запит скасовано під час очікування вільного слота."""


def _prune(now: float) -> None:
    while _request_times and now - _request_times[0] >= WINDOW_SECONDS:
        _request_times.popleft()


def _retry_after_seconds(value) -> float:
    """Підтримує Retry-After у секундах або у форматі HTTP-date."""
    if value is None or isinstance(value, bool):
        return 0.0
    try:
        seconds = float(value)
        if math.isfinite(seconds):
            return max(0.0, seconds)
        return 0.0
    except (ValueError, TypeError, OverflowError):
        pass
    try:
        date = parsedate_to_datetime(str(value))
        if date.tzinfo is None:
            date = date.replace(tzinfo=timezone.utc)
        return max(0.0, (date - datetime.now(timezone.utc)).total_seconds())
    except (ValueError, TypeError, OverflowError):
        return 0.0


def _quota_message(now: float) -> str:
    remaining = max(0, math.ceil(_resume_not_before - now))
    if remaining:
        return (
            "Gemini API: запити призупинено після HTTP 429. "
            f"Retry-After: ще {remaining} с. "
            "Потрібне явне поновлення після відновлення квоти."
        )
    return (
        "Gemini API: запити призупинено після HTTP 429. "
        "Поновіть перевірку явно, коли квота стане доступною."
    )


def wait_for_request_slot(
    *,
    stop_requested: Callable[[], bool] | None = None,
) -> None:
    """Зарезервувати один слот без надсилання запиту.

    Сумісна із попереднім викликом wait_for_request_slot().
    Не очікує автоматичного відновлення квоти після HTTP 429.
    stop_requested — необов'язкова перевірка сигналу зупинки.
    Уже розпочатий мережевий виклик цей механізм не перериває.
    """
    if MAX_REQUESTS_PER_MINUTE < 1 or WINDOW_SECONDS <= 0:
        raise ValueError("Некоректне налаштування локального ліміту Gemini.")

    while True:
        if stop_requested is not None and stop_requested():
            raise GeminiRequestCancelled("Перевірку зупинено до надсилання запиту.")

        with _request_lock:
            now = time.monotonic()
            if _quota_paused:
                raise GeminiQuotaPaused(_quota_message(now))

            _prune(now)
            if len(_request_times) < MAX_REQUESTS_PER_MINUTE:
                _request_times.append(now)
                return

            delay = WINDOW_SECONDS - (now - _request_times[0])

        # Перевірка зупинки та квоти під час очікування, без утримання lock.
        time.sleep(min(max(0.01, delay), _STOP_POLL_SECONDS))


def pause_after_quota_error(retry_after=None) -> None:
    """Заборонити нові слоти в цьому процесі після фактичного HTTP 429.

    Не надсилає пробного запиту. Якщо Google надав Retry-After,
    явне поновлення можливе не раніше цього моменту.
    Без Retry-After строк відновлення квоти невідомий.
    """
    global _quota_paused, _resume_not_before
    delay = _retry_after_seconds(retry_after)
    with _request_lock:
        _quota_paused = True
        _resume_not_before = max(
            _resume_not_before, time.monotonic() + delay
        )


def resume_requests() -> None:
    """Явно зняти локальну паузу після відновлення квоти.

    Викликати лише за дією користувача (поновити перевірку).
    Не очищує історію RPM, не перевіряє квоту платним запитом
    і не підтверджує, що ліміт Google фактично відновився.
    """
    global _quota_paused, _resume_not_before
    with _request_lock:
        now = time.monotonic()
        if _quota_paused and now < _resume_not_before:
            raise GeminiQuotaPaused(_quota_message(now))
        _quota_paused = False
        _resume_not_before = 0.0
        _prune(now)


def record_response_usage(response) -> None:
    """Облік лише фактично отриманих usageMetadata від API.

    Не містить документів, промптів, результатів експертизи чи ключів.
    За відсутності metadata витрачені токени не вважаємо нульовими.
    Статистика локальна, накопичується до перезапуску процесу.
    """
    if not isinstance(response, Mapping):
        return
    metadata = response.get("usageMetadata")
    if not isinstance(metadata, Mapping):
        return
    mapping = {
        "promptTokenCount": "prompt_token_count",
        "candidatesTokenCount": "candidates_token_count",
        "totalTokenCount": "total_token_count",
        "cachedContentTokenCount": "cached_content_token_count",
    }
    valid = {
        dest: metadata[source]
        for source, dest in mapping.items()
        if type(metadata.get(source)) is int and metadata[source] >= 0
    }
    if not valid:
        return
    with _request_lock:
        _usage["responses_with_usage"] += 1
        for name, count in valid.items():
            _usage[name] += count


def get_request_status() -> dict:
    """Локальні технічні показники, не офіційна інформація про квоту Google."""
    with _request_lock:
        now = time.monotonic()
        _prune(now)
        count = len(_request_times)
        wait = (
            max(0.0, WINDOW_SECONDS - (now - _request_times[0]))
            if count >= MAX_REQUESTS_PER_MINUTE and _request_times else 0.0
        )
        return {
            "max_requests_per_minute": MAX_REQUESTS_PER_MINUTE,
            "requests_in_window": count,
            "remaining_local_slots": max(0, MAX_REQUESTS_PER_MINUTE - count),
            "next_local_slot_seconds": math.ceil(wait),
            "quota_paused": _quota_paused,
            "retry_after_seconds": max(0, math.ceil(_resume_not_before - now)),
            "reported_usage": dict(_usage),
        }
