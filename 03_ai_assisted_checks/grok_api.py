"""Shared Grok API helpers. Keys are read from the environment only."""

from __future__ import annotations

import json
import os
import time
from typing import Any, Dict, List, Optional, Tuple

import requests

DEFAULT_API_BASE = "https://api.grok.com/v1"
DEFAULT_MODEL = "grok-4.7"
DEFAULT_TIMEOUT = 180
MAX_RETRIES = 3


def load_api_keys() -> List[str]:
    raw = os.environ.get("XAI_API_KEYS") or os.environ.get("XAI_API_KEY") or ""
    return [k.strip() for k in raw.split(",") if k.strip()]


def api_base() -> str:
    return os.environ.get("XAI_API_BASE", DEFAULT_API_BASE).rstrip("/")


def model_name() -> str:
    return os.environ.get("XAI_MODEL", DEFAULT_MODEL)


def timeout_seconds() -> int:
    return int(os.environ.get("XAI_TIMEOUT", str(DEFAULT_TIMEOUT)))


def chat_completions(
    messages: List[Dict[str, Any]],
    api_key: str,
    *,
    temperature: float = 0.0,
    max_tokens: int = 800,
) -> Tuple[str, str]:
    """Call Grok Chat Completions. Returns (content, error)."""
    if not api_key:
        return "", "API key is empty"

    url = f"{api_base()}/chat/completions"
    payload = {
        "model": model_name(),
        "temperature": temperature,
        "max_tokens": max_tokens,
        "messages": messages,
    }
    headers = {"Authorization": f"Bearer {api_key}", "Content-Type": "application/json"}

    last_err = ""
    for attempt in range(MAX_RETRIES + 1):
        try:
            resp = requests.post(
                url,
                headers=headers,
                data=json.dumps(payload),
                timeout=timeout_seconds(),
            )
            if resp.status_code in (429, 500, 502, 503, 504):
                last_err = f"HTTP {resp.status_code}: {resp.text[:300]}"
                time.sleep(1.2 * (2 ** attempt))
                continue
            if resp.status_code != 200:
                return "", f"HTTP {resp.status_code}: {resp.text[:500]}"

            body = resp.json()
            if isinstance(body, dict) and body.get("choices"):
                msg = body["choices"][0].get("message", {})
                content = (msg.get("content") or "").strip()
                return content, ""

            last_err = f"Unexpected response shape: {str(body)[:300]}"
            time.sleep(1.2 * (2 ** attempt))
        except Exception as exc:
            last_err = str(exc)
            time.sleep(1.2 * (2 ** attempt))

    return "", last_err


def require_keys() -> Optional[List[str]]:
    keys = load_api_keys()
    if keys:
        return keys
    print("No Grok API key found. Set XAI_API_KEY or XAI_API_KEYS.")
    print("Create a key at https://console.x.ai/")
    return None
