"""API key check. The key is read from the ``API_KEY`` environment variable.

Generate one with::

    python -c "import secrets; print(secrets.token_urlsafe(32))"

Put it in a ``.env`` file (see ``.env.example``) or export it before starting
the server. Requests must send it in the ``X-API-Key`` header.

Using ``APIKeyHeader`` makes the Swagger UI show an **Authorize** button so
callers can enter the key once and have it sent on every request.
"""
from __future__ import annotations

import os
import secrets
from fastapi import HTTPException, Security
from fastapi.security import APIKeyHeader

# Defines the X-API-Key header as a Swagger-visible security scheme.
# auto_error=False lets us give a clearer 500 when the server has no key set.
api_key_header = APIKeyHeader(name="X-API-Key", auto_error=False)


def _configured_key() -> str:
    return (os.environ.get("API_KEY") or "").strip()


def require_key(api_key: str = Security(api_key_header)) -> str:
    """Raise 401 when the request's X-API-Key does not match the configured key.

    Used as a dependency on protected endpoints. Returning the key lets the
    endpoint see who called (not used today, but harmless).
    """
    expected = _configured_key()
    if not expected:
        raise HTTPException(
            status_code=500,
            detail="Server has no API_KEY configured. Set the API_KEY env var.",
        )
    if not api_key or not secrets.compare_digest(api_key, expected):
        raise HTTPException(status_code=401, detail="Invalid or missing API key")
    return api_key
