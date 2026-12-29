"""候选数据（basis_rule_spec §7）的读写。结构见同目录 candidate.schema.json。

金额一律是十进制字符串，读取后由使用方转 Decimal；不使用浮点。
"""
from __future__ import annotations

import json
from pathlib import Path

SCHEMA_VERSION = "monthly-trucking-candidate:v2"
SCHEMA_PATH = Path(__file__).with_name("candidate.schema.json")
FILE_NAME = "候选数据.json"


def dumps(candidate: dict) -> bytes:
    if candidate.get("schema_version") != SCHEMA_VERSION:
        raise ValueError("这份结果是旧版本生成的，请重新执行一次")
    return (json.dumps(candidate, ensure_ascii=False, indent=1) + "\n").encode("utf-8")


def loads(data: bytes) -> dict:
    candidate = json.loads(data.decode("utf-8"))
    if candidate.get("schema_version") != SCHEMA_VERSION:
        raise ValueError("这份结果是旧版本生成的，请重新执行一次")
    return candidate


def load_schema() -> dict:
    return json.loads(SCHEMA_PATH.read_text(encoding="utf-8"))
