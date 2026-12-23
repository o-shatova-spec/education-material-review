"""Маршрутизація лише незавершених запитів між моделями ШІ.

Google: наявний GEMINI_API_KEY; три моделі з Free Tier.
Cloudflare: окремий, добровільно увімкнений резерв (Workers Free).
Квоти незалежні за моделлю Google та акаунтом Cloudflare, локальний стан —
на процес Streamlit. Не запускає паралельно однакові запити та не виконує
автоматичного повтору після тайм-ауту, некоректного JSON або успішної відповіді.
"""
from __future__ import annotations

from collections import deque
from contextlib import contextmanager
from contextvars import ContextVar
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from email.utils import parsedate_to_datetime
import hashlib
import json
import logging
import math
import os
import re
import threading
import time
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen
from zoneinfo import ZoneInfo

from gemini_limits import GeminiQuotaPaused, record_response_usage

GOOGLE_MODELS = (
    "gemini-3.1-flash-lite",
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
)
CLOUDFLARE_MODEL = "@cf/google/gemma-4-26b-a4b-it"
MAX_RPM = 10   # Консервативна локальна межа, а не офіційна квота.
WINDOW = 60.0
RETRY_DELAYS = (15, 30, 60)
_log = logging.getLogger(__name__)
_observer = ContextVar("review_ai_route_observer", default=None)
_lock = threading.Lock()
_windows: dict[tuple, deque] = {}
_blocked: dict[tuple, tuple[float, str]] = {}


class AIRouterError(RuntimeError):
    """Запит не завершено. Не повторювати на рівні документа автоматично."""


class AIRouterPaused(AIRouterError, GeminiQuotaPaused):
    """Доступних маршрутів зараз немає."""


class _HTTPFailure(Exception):
    def __init__(self, status, headers=None, body=""):
        self.status = int(status)
        self.headers = headers or {}
        self.body = body
        super().__init__(f"HTTP {self.status}")


@dataclass(frozen=True)
class _Route:
    provider: str
    model: str
    scope: str
    token: str
    account: str = ""

    @property
    def key(self):
        # У Google користувачі цього додатка використовують один ключ проєкту.
        # Cloudflare має спільну квоту акаунта.
        return (self.provider, self.scope,
                self.model if self.provider == "google" else "*")

    @property
    def label(self):
        return f"{self.provider}/{self.model}"


@contextmanager
def observe_routes(callback):
    """Технічний журнал окремого користувача, без промптів і ключів."""
    token = _observer.set(callback)
    try:
        yield
    finally:
        _observer.reset(token)


def _emit(message):
    _log.info("%s", message)
    cb = _observer.get()
    if cb is not None:
        cb(message)


def _setting(name, default=None):
    # Streamlit Secrets має пріоритет; локальний запуск — змінні середовища.
    try:
        import streamlit as st
        value = st.secrets.get(name, None)
        if value is not None:
            return value
    except Exception:
        pass
    return os.environ.get(name, default)


def _enabled(value):
    return value is True or str(value).strip().lower() in ("true", "1", "yes", "on")


def _routes(api_key, preferred_model):
    raw = _setting("AI_GEMINI_MODELS", None)
    if raw is None:
        selected = [preferred_model, *GOOGLE_MODELS]
    elif isinstance(raw, str):
        selected = [value.strip() for value in raw.split(",")]
    elif isinstance(raw, (list, tuple)):
        selected = list(raw)
    else:
        raise AIRouterError("AI_GEMINI_MODELS має бути списком або рядком моделей.")
    # Лише явно відомі безкоштовні кандидати. Не підбираємо платні моделі.
    if any(not isinstance(m, str) or m not in GOOGLE_MODELS for m in selected):
        raise AIRouterError("AI_GEMINI_MODELS: дозволено лише три налаштовані моделі Gemini.")
    selected = tuple(dict.fromkeys(selected))
    result = []
    if api_key:
        scope = hashlib.sha256(str(api_key).encode()).hexdigest()
        result.extend(_Route("google", m, scope, str(api_key)) for m in selected)
    if _enabled(_setting("AI_ENABLE_CLOUDFLARE", False)):
        account = str(_setting("CLOUDFLARE_ACCOUNT_ID", "") or "").strip()
        token = str(_setting("CLOUDFLARE_API_TOKEN", "") or "").strip()
        if not re.fullmatch(r"[0-9a-fA-F]{32}", account) or not token:
            _emit("ШІ: Cloudflare пропущено — Account ID або API Token не налаштовано.")
        else:
            result.append(_Route("cloudflare", CLOUDFLARE_MODEL, account.lower(), token, account))
    if not result:
        raise AIRouterError("Не налаштовано доступний ШІ-провайдер.")
    return result


def _post_json(url, headers, payload):
    req = Request(url, data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
                  headers={**headers, "Content-Type": "application/json"}, method="POST")
    try:
        with urlopen(req, timeout=120) as response:
            response_data = json.load(response)
    except HTTPError as exc:
        try:
            body = exc.read(65536).decode("utf-8", errors="replace")
        except Exception:
            body = ""
        raise _HTTPFailure(exc.code, exc.headers, body) from None
    except (URLError, TimeoutError, OSError):
        # Сервер міг уже виконати запит. Не дублюємо його навіть через іншого провайдера.
        raise AIRouterError("З'єднання з ШІ перервано або тайм-аут; результат невідомий. Автоматичний повтор вимкнено.") from None
    except (ValueError, UnicodeError):
        raise AIRouterError("Некоректна відповідь API; автоматичний повтор вимкнено.") from None
    if not isinstance(response_data, dict):
        raise AIRouterError("Некоректна структура відповіді API.")
    return response_data


def _parts_to_message(parts):
    content = []
    for part in parts:
        if isinstance(part.get("text"), str):
            content.append({"type": "text", "text": part["text"]})
            continue
        inline = part.get("inlineData") or part.get("inline_data")
        if isinstance(inline, dict):
            mime = inline.get("mimeType") or inline.get("mime_type")
            data = inline.get("data")
            if mime not in ("image/png", "image/jpeg", "image/webp", "image/gif") or not isinstance(data, str):
                raise AIRouterError("Резерв Cloudflare не підтримує переданий тип вмісту.")
            content.append({"type": "image_url",
                            "image_url": {"url": f"data:{mime};base64,{data}"}})
            continue
        raise AIRouterError("Резерв Cloudflare не підтримує цей тип вмісту.")
    if all(p["type"] == "text" for p in content):
        return "\n".join(p["text"] for p in content)
    return content


def _cloudflare_payload(payload, model):
    """Gemini generateContent → OpenAI Chat Completions."""
    messages = []
    system = payload.get("systemInstruction") or payload.get("system_instruction")
    if system:
        messages.append({"role": "system", "content": _parts_to_message(system["parts"])})
    for item in payload["contents"]:
        role = item.get("role", "user")
        if role not in ("user", "model"):
            raise AIRouterError("Недопустима роль у резервному API.")
        messages.append({"role": "assistant" if role == "model" else "user",
                         "content": _parts_to_message(item["parts"])})
    config = payload.get("generationConfig") or {}
    result = {"model": model, "messages": messages,
              "temperature": config.get("temperature", 0.1),
              "max_completion_tokens": config.get("maxOutputTokens", 4096),
              "stream": False, "store": False}
    if config.get("responseMimeType") == "application/json":
        result["response_format"] = {"type": "json_object"}
        schema = config.get("responseSchema")
        if schema:
            # Не підмінюємо схему: передаємо вимоги явно і залишаємо
            # наявну предметну валідацію у TOT/agent/visual_review.
            messages.append({"role": "user", "content":
                "Поверни лише JSON відповідно до такої схеми (назви полів і типи обов'язкові):\n"
                + json.dumps(schema, ensure_ascii=False)})
    return result


def _cloudflare_response(response):
    # За API-помилкою в HTTP 200 не можна позначати роботу завершеною.
    if response.get("success") is False or response.get("error"):
        encoded = json.dumps(response.get("errors") or response.get("error") or {})
        if re.search(r"\b(?:3036|3040)\b", encoded):
            raise _HTTPFailure(429, {}, encoded)
        raise AIRouterError("Cloudflare повернув помилку API; автоматичний повтор вимкнено.")
    body = response.get("result") if isinstance(response.get("result"), dict) else response
    usage = body.get("usage") or {}
    mapped = {
        "promptTokenCount": usage.get("prompt_tokens"),
        "candidatesTokenCount": usage.get("completion_tokens"),
        "totalTokenCount": usage.get("total_tokens"),
    }
    choices = body.get("choices")
    if not isinstance(choices, list) or not choices or not isinstance(choices[0], dict):
        raise AIRouterError("Cloudflare не повернув Chat Completions-відповідь.")
    first = choices[0]
    message = first.get("message") or {}
    content = message.get("content")
    if not isinstance(content, str) or not content.strip():
        raise AIRouterError("Cloudflare повернув порожню або не підтриману відповідь.")
    finish = first.get("finish_reason")
    # Невідомий finish reason не трактуємо як успішне завершення.
    if finish not in ("stop", "length", "content_filter"):
        raise AIRouterError("Cloudflare не підтвердив завершення відповіді.")
    return {"candidates": [{"finishReason": {"stop": "STOP", "length": "MAX_TOKENS",
                                             "content_filter": "SAFETY"}[finish],
                             "content": {"parts": [{"text": content}]}}],
            "usageMetadata": {k: v for k, v in mapped.items() if type(v) is int}}


def _send(route, payload):
    if route.provider == "google":
        result = _post_json(
            f"https://generativelanguage.googleapis.com/v1beta/models/{route.model}:generateContent",
            {"x-goog-api-key": route.token}, payload)
    else:
        raw = _post_json(
            f"https://api.cloudflare.com/client/v4/accounts/{route.account}/ai/v1/chat/completions",
            {"Authorization": f"Bearer {route.token}"},
            _cloudflare_payload(payload, route.model))
        result = _cloudflare_response(raw)
    record_response_usage(result)
    # Для звіту використовуємо фактичний маршрут, а не бажану модель.
    result["_review_model"] = route.label
    return result


def _header_delay(headers):
    value = headers.get("Retry-After") or headers.get("retry-after")
    if value is None:
        return 0.0
    try:
        sec = float(value)
        return sec if math.isfinite(sec) and sec > 0 else 0.0
    except (ValueError, TypeError):
        try:
            when = parsedate_to_datetime(str(value))
            if when.tzinfo is None:
                when = when.replace(tzinfo=timezone.utc)
            return max(0.0, (when - datetime.now(timezone.utc)).total_seconds())
        except (ValueError, TypeError, OverflowError):
            return 0.0


def _duration(value):
    # RetryInfo: "30.5s"; текст API: "18h46m46.456443306s".
    match = re.fullmatch(r"(?:(\d+(?:\.\d+)?)h)?(?:(\d+(?:\.\d+)?)m)?(?:(\d+(?:\.\d+)?)s)?", str(value).strip(), re.I)
    if not match or not any(match.groups()):
        return 0.0
    return sum(float(part or 0)*scale for part, scale in zip(match.groups(), (3600,60,1)))


def _midnight_delay(tz_name):
    try:
        zone = ZoneInfo(tz_name)
        now = datetime.now(zone)
        midnight = (now + timedelta(days=1)).replace(hour=0, minute=0, second=0, microsecond=0)
        return max(1.0, midnight.timestamp() - now.timestamp())
    except Exception:
        return 86400.0


def _quota_delay(route, failure):
    delay = _header_delay(failure.headers)
    body = failure.body or ""
    try:
        error = json.loads(body)
        details = error.get("error", {}).get("details", []) if isinstance(error, dict) else []
        for detail in details:
            if isinstance(detail, dict):
                delay = max(delay, _duration(detail.get("retryDelay", "")))
    except (AttributeError, TypeError, ValueError):
        pass
    for m in re.finditer(r"retry in\s+([0-9.hms]+)", body, re.I):
        delay = max(delay, _duration(m.group(1).rstrip(".")))
    daily = bool(re.search(r"per.day|daily|requests_per_day|\brpd\b|\b3036\b",
                           body, re.I))
    if daily:
        zone = "America/Los_Angeles" if route.provider == "google" else "UTC"
        # Respect both supplied retry time and the provider's daily period.
        delay = max(delay, _midnight_delay(zone))
    return max(1.0, delay or 60.0)


def _route_delay(route, *, reserve=False):
    with _lock:
        now = time.monotonic()
        until, reason = _blocked.get(route.key, (0.0, ""))
        if until > now:
            return until-now, reason
        if until:
            _blocked.pop(route.key, None)
        window = _windows.setdefault(route.key, deque())
        while window and now-window[0] >= WINDOW:
            window.popleft()
        if len(window) >= MAX_RPM:
            return max(0.01, WINDOW-(now-window[0])), "локальний ліміт"
        if reserve:
            window.append(now)
        return 0.0, ""


def _block(route, seconds, reason):
    with _lock:
        until = time.monotonic()+max(1.0, seconds)
        previous = _blocked.get(route.key, (0.0, ""))
        if until > previous[0]:
            _blocked[route.key] = (until, reason)


def _wait_slot(route, sleep):
    while True:
        delay, reason = _route_delay(route, reserve=True)
        if not delay:
            return True
        if reason != "локальний ліміт":
            return False
        sleep(min(delay, 0.5))


def _pause_message(routes):
    details = []
    for route in routes:
        delay, reason = _route_delay(route)
        if delay:
            remaining = math.ceil(delay)
            text = f"{remaining//3600} год {(remaining%3600)//60} хв" if remaining >= 3600 else f"{remaining} с"
            details.append(f"{route.label}: {reason}, приблизно {text}")
    return "Немає доступної моделі ШІ для завершення запиту. " + "; ".join(details)


def generate_content(payload, api_key, preferred_model=GOOGLE_MODELS[0], *, sleep=time.sleep):
    """Виконати один логічний запит, не повторюючи вже отриману відповідь.

    429/5xx/404 — інший маршрут; 401/403, тайм-аут, пошкоджена відповідь —
    зупинка без дублювання. Лише явні 5xx дозволяють обмежений повтор.
    """
    routes = _routes(api_key, preferred_model)
    for cycle in range(len(RETRY_DELAYS)+1):
        saw_transient_failure = False
        transient_routes = []
        for route in routes:
            if not _wait_slot(route, sleep):
                continue
            _emit(f"ШІ: запит → {route.label}")
            try:
                result = _send(route, payload)
            except _HTTPFailure as exc:
                if exc.status == 429:
                    delay = _quota_delay(route, exc)
                    _block(route, delay, "HTTP 429")
                    _emit(f"ШІ: {route.label} — квота/частота вичерпана; перехід до наступної моделі.")
                    continue
                if exc.status in (500,502,503,504):
                    delay = RETRY_DELAYS[min(cycle, len(RETRY_DELAYS)-1)]
                    _block(route, delay, f"HTTP {exc.status}")
                    saw_transient_failure = True
                    transient_routes.append(route)
                    _emit(f"ШІ: {route.label} — HTTP {exc.status}; перехід до наступної моделі.")
                    continue
                if exc.status == 404:
                    _block(route, 3600, "модель недоступна")
                    _emit(f"ШІ: {route.label} — модель недоступна; наступний маршрут.")
                    continue
                # Auth/permissions or invalid request: не намагаємося обійти заборони.
                raise AIRouterError(f"{route.label}: HTTP {exc.status}; перевірте налаштування API.") from None
            _emit(f"ШІ: отримано відповідь від {route.label}")
            return result
        if cycle < len(RETRY_DELAYS) and saw_transient_failure:
            delays = [_route_delay(r)[0] for r in transient_routes]
            wait = min(delays, default=0)
            # Повторюємо лише прозорий серверний збій і не чекаємо добову квоту.
            if wait <= RETRY_DELAYS[cycle]+1:
                _emit(f"ШІ: тимчасово недоступний; повтор через {math.ceil(wait)} с.")
                if wait > 0:
                    sleep(wait)
                continue
        break
    raise AIRouterPaused(_pause_message(routes))
