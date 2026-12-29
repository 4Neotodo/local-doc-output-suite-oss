"""Exact ``utf8-json-stable-v1`` parsing, serialization, and identity."""

from __future__ import annotations

import hashlib
import json
import unicodedata
from collections.abc import Mapping, Sequence
from typing import Any

from .errors import StableJsonError


MAX_SAFE_INTEGER = 9_007_199_254_740_991
MIN_SAFE_INTEGER = -MAX_SAFE_INTEGER


def _duplicate_rejecting_object(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    result: dict[str, Any] = {}
    for key, value in pairs:
        if key in result:
            raise StableJsonError(
                "DUPLICATE_OBJECT_KEY",
                f"JSON object contains duplicate key {key!r}",
            )
        result[key] = value
    return result


def _reject_non_integer_number(value: str) -> None:
    raise StableJsonError(
        "NON_INTEGER_JSON_NUMBER",
        f"JSON number {value!r} is not an integer",
    )


def _reject_json_constant(value: str) -> None:
    raise StableJsonError(
        "NON_INTEGER_JSON_NUMBER",
        f"JSON constant {value!r} is not allowed",
    )


def _validate_scalar_string(value: str, path: str) -> None:
    if unicodedata.normalize("NFC", value) != value:
        raise StableJsonError(
            "NON_NFC_STRING",
            f"{path} is not NFC-normalized",
        )
    for character in value:
        codepoint = ord(character)
        if 0xD800 <= codepoint <= 0xDFFF:
            raise StableJsonError(
                "INVALID_UNICODE_SCALAR",
                f"{path} contains an isolated surrogate",
            )


def _validate_value(value: object, path: str, active: set[int]) -> None:
    if value is None or type(value) is bool:
        return
    if type(value) is int:
        if not MIN_SAFE_INTEGER <= value <= MAX_SAFE_INTEGER:
            raise StableJsonError(
                "INTEGER_OUT_OF_RANGE",
                f"{path} is outside the safe integer range",
            )
        return
    if type(value) is str:
        _validate_scalar_string(value, path)
        return
    if isinstance(value, Mapping):
        identity = id(value)
        if identity in active:
            raise StableJsonError("CYCLIC_JSON_VALUE", f"{path} is cyclic")
        active.add(identity)
        try:
            for key, item in value.items():
                if type(key) is not str:
                    raise StableJsonError(
                        "NON_STRING_OBJECT_KEY",
                        f"{path} contains a non-string object key",
                    )
                _validate_scalar_string(key, f"{path} key")
                _validate_value(item, f"{path}[{key!r}]", active)
        finally:
            active.remove(identity)
        return
    if isinstance(value, Sequence) and not isinstance(
        value,
        (str, bytes, bytearray),
    ):
        identity = id(value)
        if identity in active:
            raise StableJsonError("CYCLIC_JSON_VALUE", f"{path} is cyclic")
        active.add(identity)
        try:
            for index, item in enumerate(value):
                _validate_value(item, f"{path}[{index}]", active)
        finally:
            active.remove(identity)
        return
    raise StableJsonError(
        "UNSUPPORTED_JSON_VALUE",
        f"{path} contains unsupported type {type(value).__name__}",
    )


def parse_strict_json(data: bytes | str) -> object:
    """Parse UTF-8 JSON while rejecting duplicate keys and non-integer numbers."""

    if isinstance(data, bytes):
        if data.startswith(b"\xef\xbb\xbf"):
            raise StableJsonError("UTF8_BOM_FORBIDDEN", "UTF-8 BOM is forbidden")
        try:
            text = data.decode("utf-8", errors="strict")
        except UnicodeDecodeError as exc:
            raise StableJsonError(
                "INVALID_UTF8",
                "JSON bytes are not valid UTF-8",
            ) from exc
    elif isinstance(data, str):
        text = data
        if text.startswith("\ufeff"):
            raise StableJsonError("UTF8_BOM_FORBIDDEN", "UTF-8 BOM is forbidden")
    else:
        raise TypeError("data must be bytes or str")

    try:
        value = json.loads(
            text,
            object_pairs_hook=_duplicate_rejecting_object,
            parse_float=_reject_non_integer_number,
            parse_constant=_reject_json_constant,
        )
    except StableJsonError:
        raise
    except json.JSONDecodeError as exc:
        raise StableJsonError(
            "INVALID_JSON",
            f"invalid JSON at line {exc.lineno}, column {exc.colno}: {exc.msg}",
        ) from exc
    _validate_value(value, "$", set())
    return value


def stable_json_bytes(value: object) -> bytes:
    """Serialize a JSON object to exact ``utf8-json-stable-v1`` bytes."""

    if not isinstance(value, Mapping):
        raise StableJsonError(
            "STATE_ROOT_NOT_OBJECT",
            "utf8-json-stable-v1 requires an object at the root",
        )
    _validate_value(value, "$", set())
    text = json.dumps(
        value,
        ensure_ascii=False,
        allow_nan=False,
        sort_keys=True,
        separators=(",", ":"),
    )
    return text.encode("utf-8")


def parse_canonical_json_bytes(data: bytes) -> dict[str, object]:
    """Parse and prove that bytes already use the exact stable encoding."""

    if not isinstance(data, bytes):
        raise TypeError("data must be bytes")
    value = parse_strict_json(data)
    if not isinstance(value, dict):
        raise StableJsonError(
            "STATE_ROOT_NOT_OBJECT",
            "utf8-json-stable-v1 requires an object at the root",
        )
    if stable_json_bytes(value) != data:
        raise StableJsonError(
            "NON_CANONICAL_STATE_BYTES",
            "JSON bytes are semantically valid but not in canonical form",
        )
    return value


def stable_json_identity(value: object) -> tuple[bytes, str]:
    """Return exact stable bytes and their lowercase SHA-256 identity."""

    data = stable_json_bytes(value)
    return data, hashlib.sha256(data).hexdigest()
