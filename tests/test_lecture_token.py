from __future__ import annotations

from core.lecture.token import MAX_TTL_MS, verify_studio_token

VEC = "v1.1767225600000.2f940389caeb8198e5d5bf6960cdbc4215924f58a95021f65e45d0123feb57ba"


def test_valid_vector():
    assert verify_studio_token(VEC, "test-secret", 1767225600000 - 60_000)


def test_expired():
    assert not verify_studio_token(VEC, "test-secret", 1767225600000 + 1)


def test_too_far_in_future():
    assert not verify_studio_token(VEC, "test-secret", 1767225600000 - MAX_TTL_MS - 60_001)


def test_tampered_and_wrong_secret_and_garbage():
    assert not verify_studio_token(VEC[:-1] + "0", "test-secret", 1767225500000)
    assert not verify_studio_token(VEC, "other", 1767225500000)
    for bad in ("", "v1", "v2.1.abc", "v1.x.abc"):
        assert not verify_studio_token(bad, "test-secret", 0)
    assert not verify_studio_token(VEC, "", 1767225500000)
