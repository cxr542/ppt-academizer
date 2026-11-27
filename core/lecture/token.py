from __future__ import annotations

import hashlib
import hmac

MAX_TTL_MS = 2 * 60 * 60 * 1000
_CLOCK_SKEW_MS = 60_000
_DIGITS = frozenset("0123456789")


def verify_studio_token(token: str, secret: str, now_ms: int) -> bool:
    """Return True iff token is a valid, unexpired v1 studio token.

    Format: ``v1.<expiry epoch ms>.<hex HMAC-SHA256(secret, "v1.<expiry>")>``.
    Malformed input never raises; it returns False.
    """
    try:
        if not secret or not isinstance(token, str):
            return False
        parts = token.split(".")
        if len(parts) != 3:
            return False
        version, expiry_str, signature = parts
        if version != "v1":
            return False
        if not expiry_str or not all(c in _DIGITS for c in expiry_str):
            return False
        expiry = int(expiry_str)
        payload = "v1.{}".format(expiry_str)
        expected = hmac.new(
            secret.encode("utf-8"), payload.encode("utf-8"), hashlib.sha256
        ).hexdigest()
        if not hmac.compare_digest(expected, signature):
            return False
        if not now_ms < expiry:
            return False
        if expiry > now_ms + MAX_TTL_MS + _CLOCK_SKEW_MS:
            return False
        return True
    except Exception:
        return False
