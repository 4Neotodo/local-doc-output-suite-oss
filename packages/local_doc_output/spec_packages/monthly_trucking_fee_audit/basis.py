"""基础档整理（basis_rule_spec §3）：指纹与复用、起稿＋审稿定稿、§3.5 三项校验与退回。

- 键 = 本规范版本 + “用户维护”全部文件字节的 sha256（排序后，与文件名和顺序无关）。键与已保存
  整理稿的键相同则复用，0 次调用；不同则整体重整（§3.1）。
- 起稿用应用默认方式（不指定模型角色，默认模型失败时由应用切到备用模型）；审稿定稿指定
  ``model_role="fallback"``，不回退（§3.2）。应用没有另一个备用模型时由默认模型审稿，给一般提示。
- 程序只做三项校验（§3.5）：出处位置存在且非空；每个非空事实块被某条规则引用或在 ignored 中；
  输出是完整 JSON。前两项把问题清单退回审稿调用，最多 2 次；仍不过的规则标“出处待复核”、
  未归属的事实块进“待留意”，各给一般提示。JSON 不完整按技术失败停止本次运行。
- 模型不抄原文，原文由整理稿渲染时按位置回填（basis_workbook.py）。

基础档的文件序号默认 B1、B2……（按文件名排序），与账单、出货记录的序号分开。
"""
from __future__ import annotations

import hashlib
import json
import re
import time
from dataclasses import dataclass, field, replace
from datetime import datetime
from pathlib import Path
from typing import Callable, Sequence

from local_doc_output.ai_structuring import AITextRequest

from .facts import FactBook, FactFile, build_fact_book, parse_ref
from .notices import make

BASIS_RULE_VERSION = "monthly-trucking-basis:1"
"""整理规范版本。改了 prompt 01/02、规则结构或校验口径时递增，已保存的整理稿随之失效重整。"""

DRAFT_TIMEOUT_SECONDS = 600
# basis_rule_spec §6 初值 900 秒；T7 实测审稿最长 750 秒，贴近上限，调到 1200 秒。
REVIEW_TIMEOUT_SECONDS = 1200
REASK_MAX = 2
GROUP_WHEN_INPUT_TOKENS_OVER = 60000
CHARS_PER_TOKEN = 1.5  # 中文为主的事实块文本，按字符数粗估 token

MACHINE_SHEET = "_机器数据"
"""整理稿里存键和规则的隐藏表；用户把整理稿放回“用户维护”时，本表不进入事实块。"""

ISSUE_TYPES = ("源冲突", "源信息不足")
RULE_FIELDS = ("id", "kind", "fee", "scope", "standard", "relations", "needs", "refs", "unresolved", "source_check")
SOURCE_OK, SOURCE_PENDING = "通过", "出处待复核"
DRAFT_MODEL_TEXT = "默认模型（失败时可能由备用模型应答）"
"""起稿不指定模型角色时应用不回报实际模型（共用缺口，见 T7 回报），整理稿按此写。"""

_PROMPT_DIR = Path(__file__).resolve().parent / "prompts"
_FENCE = re.compile(r"^\s*```(?:json)?\s*(.*?)\s*```\s*$", re.S)


class BasisError(RuntimeError):
    """整理在有界重试后仍失败：本次运行停止并说明是哪一步（§3.2），不拿初稿或旧稿当最终稿。"""

    def __init__(self, step: str, reason: str):
        super().__init__(f"基础档{step}失败：{reason}")
        self.step, self.reason = step, reason


@dataclass(frozen=True, slots=True)
class BasisCall:
    step: str  # 起稿 | 审稿定稿 | 审稿补正
    model: str | None
    model_role: str | None
    input_tokens: int | None
    output_tokens: int | None
    elapsed_ms: int


@dataclass(frozen=True, slots=True)
class StoredBasis:
    """从本地整理稿读回的键、规则文档和工作簿。"""

    key: str
    document: dict
    content: bytes | None = None


@dataclass
class BasisOutcome:
    status: str  # 复用 | 重新整理 | 无基础档
    key: str | None
    document: dict | None
    book: FactBook | None = None
    calls: list[BasisCall] = field(default_factory=list)
    notices: list[dict] = field(default_factory=list)

    # 候选数据（candidate.schema.json）用的三段
    def candidate_basis(self) -> dict:
        models = [] if self.document is None else [
            {"step": step, "model": item["model"] or DRAFT_MODEL_TEXT}
            for step, item in (("起稿", self.document["models"]["draft"]),
                               ("审稿定稿", self.document["models"]["review"]))]
        return {"status": self.status, "key": self.key, "models": models}

    def candidate_rules(self) -> list[dict]:
        return [] if self.document is None else [{name: rule[name] for name in RULE_FIELDS}
                                                 for rule in self.document["rules"]]

    def candidate_issues(self) -> list[dict]:
        return [] if self.document is None else [dict(issue) for issue in self.document["issues"]]


def prompt_text(name: str) -> str:
    return (_PROMPT_DIR / name).read_text(encoding="utf-8")


def basis_key(snapshots: Sequence) -> str:
    material = "\0".join([BASIS_RULE_VERSION, *sorted(item.sha256 for item in snapshots)])
    return hashlib.sha256(material.encode("utf-8")).hexdigest()


def ordered(snapshots: Sequence) -> list:
    return sorted(snapshots, key=lambda item: (item.source_name, item.sha256))


def basis_fact_book(snapshots: Sequence, file_ids: Sequence[str] | None = None) -> FactBook:
    items = ordered(snapshots)
    ids = tuple(file_ids) if file_ids is not None else tuple(f"B{i}" for i in range(1, len(items) + 1))
    book = build_fact_book(items, ids)
    return FactBook(_without_machine_sheet(item) for item in book.files)


def _without_machine_sheet(item: FactFile) -> FactFile:
    """放回“用户维护”的整理稿：隐藏表里的机器数据不是业务内容，不给模型、不参与完整性校验。"""
    prefix = f"{item.file_id}!{MACHINE_SHEET}!"
    if item.kind != "workbook" or not any(ref.startswith(prefix) for ref in item.facts):
        return item
    header = f"工作表 {json.dumps(MACHINE_SHEET, ensure_ascii=False)}"
    lines = [line for line in item.text.split("\n") if line != header and not line.startswith(prefix)]
    facts = {ref: fact for ref, fact in item.facts.items() if not ref.startswith(prefix)}
    return replace(item, text="\n".join(lines), facts=facts)


def organize_basis(snapshots: Sequence, ai_service, *, stored: StoredBasis | None = None,
                   file_ids: Sequence[str] | None = None, now: Callable[[], datetime] = datetime.now) -> BasisOutcome:
    """整理或复用基础档。``ai_service`` 为内核提供的 ``ai.text.generate`` 服务。"""
    if not snapshots:
        return BasisOutcome("无基础档", None, None, notices=[make(
            "重要", "没有放报价和收费标准", "没有放报价和收费标准，费用是否合理没法核对，都标成了 NO。",
            action="需要核价的，把报价和收费标准放进“基础档（用户维护）”，再重新执行。")])
    key = basis_key(snapshots)
    if stored is not None and stored.key == key:
        return BasisOutcome("复用", key, stored.document)
    book = basis_fact_book(snapshots, file_ids)
    unreadable = [item for item in book.files if item.error_code is not None]
    if unreadable:
        names = "、".join(item.source_name for item in unreadable)
        raise BasisError("读取", f"基础档无法读取：{names}")
    calls: list[BasisCall] = []
    notices: list[dict] = []

    draft = _draft(book, ai_service, calls)
    edits, review_model = _review(book, ai_service, calls, _dumps(draft), None, "审稿定稿")
    if review_model["model_role"] == "primary":
        notices.append(make("一般", "没有设置备用模型", "没有设置备用模型，报价和收费标准的整理和复核用的是同一个模型。"))
    final, errors = apply_edits(draft, edits)
    for _ in range(REASK_MAX):
        problems = check_document(book, final)
        if not problems.any() and not errors:
            break
        corrections = "\n".join([*(["零、上次的修改有以下无法应用的地方："] if errors else []), *errors,
                                 problems.message(book)]).strip()
        edits, _ = _review(book, ai_service, calls, _dumps(final), corrections, "审稿补正")
        final, errors = apply_edits(final, edits)
    problems = check_document(book, final)
    document = _finalize(book, final, problems, key, calls, review_model, now())
    notices.append(make("一般", "重新整理了报价和收费标准", f"这次重新整理了报价和收费标准（{len(book.files)} 个文件）。"))
    notices.extend(document_notices(document))
    return BasisOutcome("重新整理", key, document, book, calls, notices)


def document_notices(document: dict) -> list[dict]:
    """报价原文的冲突、缺项、没核到出处和没归类的，合成一条；逐条内容在整理稿“待留意”表。"""
    issues, uncovered = document["issues"], document["uncovered"]
    pending = [rule for rule in document["rules"] if rule["source_check"] == SOURCE_PENDING]
    if not (issues or pending or uncovered):
        return []
    parts = []
    for kind, description in (("源冲突", "前后不一致"), ("源信息不足", "写得不全")):
        count = sum(issue["type"] == kind for issue in issues)
        if count:
            parts.append(f"{count} 处{description}")
    if uncovered:
        parts.append(f"{len(uncovered)} 处内容没有归到任何一条收费标准")
    if pending:
        parts.append(f"{len(pending)} 条收费标准没有核对到原文出处（照常使用）")
    refs = [*(ref for issue in issues for ref in issue["refs"]), *uncovered, *(ref for rule in pending for ref in rule["bad_refs"])]
    return [make("一般", "报价单有写得不清楚的地方",
                 "报价和收费标准里有 " + "，".join(parts) + "。逐条列在《基础档AI整理稿》的“待留意”表，会影响核价。",
                 action="有空请在报价原文件里补清楚，下次会重新整理。", refs=dict.fromkeys(refs))]


# ---------------------------------------------------------------------------- 调用

def _draft(book: FactBook, ai_service, calls: list[BasisCall]) -> dict:
    groups = _groups(book)
    parts = []
    for index, files in enumerate(groups, start=1):
        prompt = prompt_text("01_基础档整理prompt.txt") + "\n\n【资料】\n" + "\n\n".join(item.text for item in files)
        part = _call(ai_service, calls, "起稿", prompt, None, DRAFT_TIMEOUT_SECONDS)[0]
        if len(groups) > 1:  # 分组起稿：编号加组前缀避免重号，审稿时统一重编
            for rule in part["rules"]:
                rule["id"] = f"G{index}-{rule['id']}"
            for issue in part["issues"]:
                issue["rules"] = [f"G{index}-{rule}" for rule in issue["rules"]]
        parts.append(part)
    return {name: [entry for part in parts for entry in part[name]] for name in ("rules", "ignored", "issues")}


def _groups(book: FactBook) -> list[list[FactFile]]:
    """估算输入超过约 6 万 token 时按文件分组起稿（§6）；单个文件不再拆。"""
    limit = GROUP_WHEN_INPUT_TOKENS_OVER * CHARS_PER_TOKEN
    groups: list[list[FactFile]] = [[]]
    size = 0
    for item in book.files:
        if groups[-1] and size + len(item.text) > limit:
            groups.append([])
            size = 0
        groups[-1].append(item)
        size += len(item.text)
    return groups


def _review(book: FactBook, ai_service, calls, draft_json: str, corrections: str | None, step: str):
    prompt = (prompt_text("02_基础档审稿定稿prompt.txt") + "\n\n【原始资料】\n"
              + "\n\n".join(item.text for item in book.files) + "\n\n【初稿】\n" + draft_json)
    if corrections:
        prompt += "\n\n【需要补充或更正】\n" + corrections
    edits, response = _call(ai_service, calls, step, prompt, "fallback", REVIEW_TIMEOUT_SECONDS, parse_review_edits)
    return edits, {"model": response.model, "model_role": response.model_role}


def _call(ai_service, calls, step, prompt, role, timeout, parse=None):
    started = time.monotonic()
    try:
        response = ai_service.generate_text(AITextRequest(prompt=prompt, model_role=role,
                                                          attempt_timeout_seconds=timeout))
    except Exception as exc:
        raise BasisError(step, f"模型调用未成功（{type(exc).__name__}）") from exc
    usage = response.usage
    calls.append(BasisCall(step, response.model, response.model_role,
                           None if usage is None else usage.input_tokens,
                           None if usage is None else usage.output_tokens,
                           round((time.monotonic() - started) * 1000)))
    try:
        return (parse or parse_rule_document)(response.content), response
    except ValueError as exc:
        raise BasisError(step, f"模型输出不是完整的 JSON（{exc}）") from exc


RULE_TEXT_FIELDS = ("kind", "fee", "scope", "standard", "relations", "needs", "unresolved")


def _json_object(content: str) -> dict:
    match = _FENCE.match(content)
    data = json.loads(match.group(1) if match else content)
    if not isinstance(data, dict):
        raise ValueError("顶层不是对象")
    return data


def _objects(data: dict, name: str, required: bool = False) -> list[dict] | None:
    if name not in data and not required:
        return None
    items = data.get(name, [])
    if not isinstance(items, list) or not all(isinstance(item, dict) for item in items):
        raise ValueError(f"{name} 不是对象列表")
    return items


def _rule(rule: dict, fallback_id: str) -> dict:
    return {"id": _text(rule.get("id")) or fallback_id, **{name: _text(rule.get(name)) for name in RULE_TEXT_FIELDS},
            "refs": _refs(rule.get("refs"))}


def parse_rule_document(content: str) -> dict:
    """起稿输出。§3.5 第三项：完整 JSON、三段都是对象列表。字段缺失按空处理，不校验措辞和类型取值。
    编号重复时后出现的改为未用的 R 编号，保证审稿的 fix、drop 能唯一指向。"""
    data = _json_object(content)
    rules, used = [], set()
    for index, rule in enumerate(_objects(data, "rules") or [], start=1):
        rule = _rule(rule, f"R{index}")
        if rule["id"] in used:
            rule["id"] = _free_id(used)
        used.add(rule["id"])
        rules.append(rule)
    return {"rules": rules,
            "ignored": [_ignored(item) for item in _objects(data, "ignored") or []],
            "issues": [_issue(item) for item in _objects(data, "issues") or []]}


def parse_review_edits(content: str) -> dict:
    """审稿输出：只含对初稿的修改（add、fix、drop），issues 为最终完整清单，ignored 只在要改时给出。"""
    data = _json_object(content)
    edits = {name: _objects(data, name) or [] for name in ("add", "fix", "drop")}
    issues, ignored = _objects(data, "issues"), _objects(data, "ignored")
    return {"add": [_rule(rule, "") for rule in edits["add"]],
            "fix": [{"id": _text(item.get("id")),
                     **{name: _text(item[name]) for name in RULE_TEXT_FIELDS if name in item},
                     **({"refs": _refs(item["refs"])} if "refs" in item else {})} for item in edits["fix"]],
            "drop": [{"id": _text(item.get("id")), "why": _text(item.get("why"))} for item in edits["drop"]],
            "issues": None if issues is None else [_issue(item) for item in issues],
            "ignored": None if ignored is None else [_ignored(item) for item in ignored]}


def apply_edits(base: dict, edits: dict) -> tuple[dict, list[str]]:
    """把审稿给出的修改机械地应用到初稿上，不做任何判断。指向不存在的规则的修改不应用，列出来退回审稿。"""
    rules = {rule["id"]: dict(rule) for rule in base["rules"]}
    order = [rule["id"] for rule in base["rules"]]
    errors = []
    for item in edits["drop"]:
        if item["id"] in rules:
            del rules[item["id"]]
            order.remove(item["id"])
        else:
            errors.append(f"- drop 的规则 {item['id'] or '（未写 id）'} 在初稿里不存在")
    for item in edits["fix"]:
        if item["id"] in rules:
            rules[item["id"]].update({name: value for name, value in item.items() if name != "id"})
        else:
            errors.append(f"- fix 的规则 {item['id'] or '（未写 id）'} 在初稿里不存在（新规则请放在 add）")
    for rule in edits["add"]:
        rule = dict(rule)
        if not rule["id"] or rule["id"] in rules:  # 编号重复或缺失时改用未用的编号
            rule["id"] = _free_id(set(rules) | {item["id"] for item in base["rules"]})  # 不复用被删的编号
        rules[rule["id"]] = rule
        order.append(rule["id"])
    return {"rules": [rules[rule_id] for rule_id in order],
            "ignored": base["ignored"] if edits["ignored"] is None else edits["ignored"],
            "issues": base["issues"] if edits["issues"] is None else edits["issues"]}, errors


def _free_id(used) -> str:
    index = 1
    while f"R{index}" in used:
        index += 1
    return f"R{index}"


def _ignored(item: dict) -> dict:
    return {"refs": _refs(item.get("refs")), "why": _text(item.get("why"))}


def _issue(item: dict) -> dict:
    kind, text = _text(item.get("type")), _text(item.get("text"))
    if kind not in ISSUE_TYPES:  # 规范只有两类；其他写法并入“源信息不足”并保留原写法
        text, kind = (f"[{kind}] {text}" if kind else text), "源信息不足"
    rules = item.get("rules")
    return {"type": kind, "text": text, "refs": _refs(item.get("refs")),
            "rules": [str(rule) for rule in rules] if isinstance(rules, list) else []}


def _text(value) -> str:
    return "" if value is None else value if isinstance(value, str) else json.dumps(value, ensure_ascii=False)


def _refs(value) -> list[str]:
    if isinstance(value, str):
        value = [value]
    return [item.strip() for item in value if isinstance(item, str) and item.strip()] if isinstance(value, list) else []


def _dumps(document: dict) -> str:
    return json.dumps({name: document[name] for name in ("rules", "ignored", "issues")}, ensure_ascii=False)


# ---------------------------------------------------------------------------- 校验

@dataclass
class Problems:
    bad_refs: dict[str, list[str]]  # 规则编号 → 不存在或为空的位置
    uncovered: list[str]  # 未被任何规则或 ignored 引用的非空事实块

    def any(self) -> bool:
        return bool(self.bad_refs or self.uncovered)

    def message(self, book: FactBook) -> str:
        lines = []
        if self.bad_refs:
            lines.append("一、下列规则引用的位置在原始资料里不存在或为空，请按原文改正出处（没有出处支持的内容删掉）：")
            lines += [f"- {rule}：{'、'.join(refs) if refs else '没有写出处'}" for rule, refs in self.bad_refs.items()]
        if self.uncovered:
            lines.append("二、下列有内容的位置既没有被任何规则引用，也不在 ignored 里。请逐一核对原文："
                         "有业务意义的并入相应规则（或新增规则）的 refs，确实无业务意义的放进 ignored 并写原因：")
            lines += _uncovered_lines(book, self.uncovered)
        return "\n".join(lines)


def check_document(book: FactBook, document: dict) -> Problems:
    """§3.5 前两项。位置写法以 facts.py 为准：单元格、区域、整行、批注、PDF 行、Word 段落和表格格。"""
    bad: dict[str, list[str]] = {}
    covered: set[str] = set()
    for rule in document["rules"]:
        missing = [ref for ref in rule["refs"] if not book.exists(ref)]
        if missing or not rule["refs"]:
            bad[rule["id"]] = missing
        for ref in rule["refs"]:
            covered.update(book.covered(ref))
    for item in document["ignored"]:
        for ref in item["refs"]:
            covered.update(book.covered(ref))
    uncovered = [ref for item in book.files for ref in item.facts if ref not in covered]
    return Problems(bad, uncovered)


def _uncovered_lines(book: FactBook, refs: list[str]) -> list[str]:
    """按行合并列出，带原值，便于模型核对。"""
    rows: dict[str, list[str]] = {}
    for ref in refs:
        parsed = parse_ref(ref)
        text = str(book.value(ref)).replace("\n", " ")
        if len(text) > 60:
            text = text[:60] + "…"
        rows.setdefault(f"{parsed.file_id}!{parsed.area}", []).append(f"{ref} {json.dumps(text, ensure_ascii=False)}")
    return [f"- {entry}" for entries in rows.values() for entry in entries]


def _finalize(book: FactBook, final: dict, problems: Problems, key: str, calls: list[BasisCall],
              review_model: dict, created: datetime) -> dict:
    draft_call = next(call for call in calls if call.step == "起稿")
    rules = []
    for rule in final["rules"]:
        bad = problems.bad_refs.get(rule["id"])
        rules.append({**rule, "source_check": SOURCE_PENDING if bad is not None else SOURCE_OK,
                      "bad_refs": list(bad or [])})
    ignored = [{"refs": [ref for ref in item["refs"] if book.exists(ref)], "why": item["why"]}
               for item in final["ignored"]]
    return {
        "version": BASIS_RULE_VERSION,
        "key": key,
        "created_at": created.isoformat(timespec="seconds"),
        "sources": [{"file_id": item.file_id, "source_name": item.source_name, "sha256": item.sha256}
                    for item in book.files],
        "models": {"draft": {"model": draft_call.model, "model_role": draft_call.model_role},
                   "review": review_model},
        "rules": rules,
        "ignored": [item for item in ignored if item["refs"]],
        "issues": final["issues"],
        "uncovered": list(problems.uncovered),
    }
