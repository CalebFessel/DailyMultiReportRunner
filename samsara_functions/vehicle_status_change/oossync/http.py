"""HTTP helper with retry/backoff, shared by both API clients."""

from __future__ import annotations

import time
from typing import Any, Mapping

import requests

RETRYABLE_STATUS = {429, 500, 502, 503, 504}


class ApiError(RuntimeError):
    """A non-retryable API failure, or a retryable one that exhausted its attempts."""

    def __init__(self, message: str, status: int = 0, body: str = ""):
        super().__init__(message)
        self.status = status
        self.body = body


def request(
    method: str,
    url: str,
    *,
    headers: Mapping[str, str] | None = None,
    params: Mapping[str, Any] | None = None,
    json_body: Any = None,
    timeout: int = 60,
    max_retries: int = 4,
    base_delay: float = 1.0,
    label: str = "request",
    log=None,
    session: requests.Session | None = None,
    sleep=time.sleep,
) -> Any:
    """Issue a request, retrying 429 and 5xx with exponential backoff.

    Honours Retry-After when the server sends it. Other 4xx fail immediately,
    since retrying a bad request or a bad credential never succeeds.
    """
    http = session or requests
    attempt = 0

    while True:
        attempt += 1
        try:
            resp = http.request(
                method,
                url,
                headers=dict(headers or {}),
                params=dict(params or {}),
                json=json_body,
                timeout=timeout,
            )
        except requests.RequestException as exc:
            if attempt > max_retries:
                raise ApiError(f"{label}: transport failure after {max_retries} retries: {exc}") from exc
            delay = base_delay * (2 ** (attempt - 1))
            if log:
                log(f"{label} transport error; retrying in {delay:.1f}s "
                    f"(attempt {attempt} of {max_retries})", level="WARN")
            sleep(delay)
            continue

        if resp.status_code < 300:
            if not resp.content:
                return None
            try:
                return resp.json()
            except ValueError:
                return resp.text

        body = (resp.text or "")[:500]

        if resp.status_code not in RETRYABLE_STATUS or attempt > max_retries:
            detail = f"{label}: HTTP {resp.status_code} on {method} {url}"
            if body:
                detail += f" :: {body}"
            if resp.status_code in (401, 403):
                detail += " :: check the credential and its scopes"
            raise ApiError(detail, status=resp.status_code, body=body)

        delay = base_delay * (2 ** (attempt - 1))
        retry_after = resp.headers.get("Retry-After")
        if retry_after:
            try:
                delay = float(retry_after)
            except ValueError:
                pass

        if log:
            log(f"{label} failed with HTTP {resp.status_code}; retrying in {delay:.1f}s "
                f"(attempt {attempt} of {max_retries})", level="WARN")
        sleep(delay)
