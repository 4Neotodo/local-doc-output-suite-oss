"""源实现：对应通用模块。

基础档整理（basis_rule_spec §3）：指纹与复用、起稿＋审稿定稿、§3.5 三项校验与退回。

- 键 = 本规范版本 + “用户维护”全部文件字节的 sha256（排序后，与文件名和顺序无关）。键与已保存
  整理稿的键相同则复用，0 次调用；不同则整体重整（§3.1）。
- 逐份文件并行起稿，再合并审定；都用默认模型，调用失败时由应用切到备用模型。
- 程序只做三项校验（§3.5）：出处位置存在且非空；每个非空事实块被某条规则引用或在 ignored 中；
  输出是约定形状的完整 JSON。不过的把错误退回模型，最多 2 次；仍不过的规则标“出处待复核”、
  未归属的事实块进“待留意”，各给一般提示。始终没有可用回答的资料不参与核价，给重要提示，不停止本批。
- 模型不抄原文，原文由整理稿渲染时按位置回填（basis_workbook.py）。

基础档的文件序号默认 B1、B2……（按文件名排序），与账单、出货记录的序号分开。
"""
from __future__ import annotations

import hashlib
import json
import re
import time
from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field, replace
from datetime import datetime
from pathlib import Path
from typing import Callable, Sequence

from local_doc_output.ai_structuring import AIImageMaterial, AITextRequest
from local_doc_output.source_materials import MAX_AI_IMAGES

from .facts import FactBook, FactFile, build_fact_book, parse_ref
from .notices import notice

BASIS_RULE_VERSION = "freight-forwarder-basis:6"
"""整理规范版本。改了 prompt 01/02、规则结构或校验口径时递增，已保存的整理稿随之失效重整。"""

DRAFT_TIMEOUT_SECONDS = 300  # 单份起稿实测 8–32 秒
REVIEW_TIMEOUT_SECONDS = 600
REASK_MAX = 2
GROUP_WHEN_INPUT_TOKENS_OVER = 60000
CHARS_PER_TOKEN = 1.5  # 中文为主的事实块文本，按字符数粗估 token

MACHINE_SHEET = "_机器数据"
"""整理稿里存键和规则的隐藏表；用户把整理稿放回“用户维护”时，本表不进入事实块。"""

ISSUE_TYPES = ("源冲突", "源信息不足")
RULE_FIELDS = ("id", "kind", "fee", "scope", "standard", "relations", "needs", "refs", "unresolved", "source_check")
SOURCE_OK, SOURCE_PENDING = "通过", "出处待复核"
DRAFT_MODEL_TEXT = "默认模型（失败时可能由备用模型应答）"
"""不指定模型角色时应用不回报实际模型（共用缺口，见 T7 回报），整理稿按此写。"""

_PROMPT_DIR = Path(__file__).resolve().parent / "prompts"
_FENCE = re.compile(r"^\s*```(?:json)?\s*(.*?)\s*```\s*$", re.S)


class BasisError(RuntimeError):
    """一份资料起稿或一组资料审定没有完成：这些资料不参与核价，不拿初稿或旧稿当最终稿。"""

    def __init__(self, step: str, reason: str):
        super().__init__(f"基础档{step}失败：{reason}")
        self.step, self.reason = step, reason


@dataclass(slots=True)
class BasisCall:
    step: str  # 起稿 | 审稿定稿 | 审稿补正
    input_tokens: int | None
    output_tokens: int | None
    elapsed_ms: int
    problem: str | None = None  # 回答不能使用的原因，供处理记录查因


@dataclass(frozen=True, slots=True)
class StoredBasis:
    """从本地整理稿读回的键、规则文档和工作簿。"""

    key: str
    document: dict
    content: bytes | None = None


@dataclass
class BasisOutcome:
    status: str  # 复用 | 重新整理 | 部分整理 | 未整理成 | 无基础档
    key: str | None
    document: dict | None
    book: FactBook | None = None
    calls: list[BasisCall] = field(default_factory=list)
    notices: list[dict] = field(default_factory=list)
    failed: list[str] = field(default_factory=list)  # 打不开或没整理成的原文件名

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
                   file_ids: Sequence[str] | None = None, now: Callable[[], datetime] = datetime.now,
                   concurrency: int = 1) -> BasisOutcome:
    """整理或复用基础档。``ai_service`` 为内核提供的 ``ai.text.generate`` 服务。
    打不开或没整理成的资料不参与核价，记入 ``failed`` 并给重要提示；其余资料照常使用。"""
    if not snapshots:
        return BasisOutcome("无基础档", None, None, notices=[notice(
            "重要", "没有放收费标准", "没有放报价和收费标准，费用是否合理没法核对，相关收费标成了“待核”。",
            action="需要核价的，把报价、收费标准或以前的账单放进“基础档（用户维护）”，再重新执行。")])
    key = basis_key(snapshots)
    if stored is not None and stored.key == key:
        return BasisOutcome("复用", key, stored.document)
    book = basis_fact_book(snapshots, file_ids)
    unreadable = [item for item in book.files if item.error_code is not None]
    readable = [item for item in book.files if item.error_code is None]
    calls: list[BasisCall] = []

    def each(func, items):
        """并行执行，调用记录按输入顺序归并。整理不成时该项为 None。"""
        def one(item):
            local: list[BasisCall] = []
            try:
                return func(item, ai_service, local), local
            except BasisError:
                return None, local
        if not items:
            return []
        with ThreadPoolExecutor(min(max(1, concurrency), len(items))) as pool:
            answers = list(pool.map(one, items))
        for _, local in answers:
            calls.extend(local)
        return [answer for answer, _ in answers]

    drafts = {item.file_id: draft for item, draft in zip(readable, each(_draft, readable)) if draft is not None}
    groups = _groups([item for item in readable if item.file_id in drafts])
    reviewed = each(lambda files, service, local: _review(
        files, _merge(drafts[item.file_id] for item in files), service, local), groups)
    done = {item.file_id for files, final in zip(groups, reviewed) if final is not None for item in files}
    failed = [item.source_name for item in readable if item.file_id not in done]
    notices = _failure_notices([item.source_name for item in unreadable], failed)
    unused = [item.source_name for item in unreadable] + failed
    if not done:
        return BasisOutcome("未整理成", key, None, book, calls, notices, unused)
    book = FactBook(item for item in readable if item.file_id in done)
    final = _renumber(_merge(final for final in reviewed if final is not None))
    document = _finalize(book, final, check_document(book, final), key, now())
    notices.append(notice("一般", "重新整理了收费标准", f"这次重新整理了报价和收费标准（{len(book.files)} 个文件）。"))
    notices.extend(document_notices(document, digest_saved=not unused))
    return BasisOutcome("部分整理" if unused else "重新整理", key, document, book, calls, notices, unused)


def _failure_notices(unreadable: list[str], failed: list[str]) -> list[dict]:
    effect = "本批没有用上，只能靠它比较的费用标成了“待核”，申请金额仍按原单。"
    entries = (
        (unreadable, "有收费标准打不开", "打不开", "请确认文件能打开后重新放入，再重新执行。"),
        (failed, "有收费标准没有整理成", "这次没有整理成",
         "请重新执行一次，应用会再整理；仍不成功的，把里面的收费标准另写成一份简单的 Excel 放入，换下原文件。"),
    )
    return [notice("重要", title, f"收费标准{'、'.join(f'《{name}》' for name in names)}{problem}。{effect}", action=action)
            for names, title, problem, action in entries if names]


def document_notices(document: dict, *, digest_saved: bool = True) -> list[dict]:
    """冲突、缺项、没核到出处和没归类的合成一条，逐条内容在整理稿“待留意”表。``digest_saved`` 为假时本次没有整理稿。"""
    counts = (
        (len(document["issues"]), "处写得不清楚或前后不一致"),
        (sum(rule["source_check"] == SOURCE_PENDING for rule in document["rules"]), "条没有核对到原文出处，没有用来核价"),
        (len(document["uncovered"]), "处内容没有归到任何一条"),
    )
    parts = [f"有 {count} {what}" for count, what in counts if count]
    if not parts:
        return []
    where = ("逐条列在《货代费用审核依据_AI整理稿》的“待留意”表。" if digest_saved else
             "因为有资料没有用上，这次没有保存整理稿，暂时看不到逐条内容。")
    return [notice("一般", "收费标准有写得不清楚的地方", f"报价和收费标准里{'，'.join(parts)}。{where}",
                   action="有空请在原文件里补清楚，下次会重新整理。")]


# ---------------------------------------------------------------------------- 调用

def _images(files: Sequence[FactFile]) -> tuple[AIImageMaterial, ...]:
    return tuple(
        AIImageMaterial(
            item.source_name,
            item.sha256,
            part.media_type,
            part.binary,
            part.worksheet_name,
            part.page_number or part.index + 1,
        )
        for item in files
        for part in item.images
        if part.binary is not None
    )


def _draft(item: FactFile, ai_service, calls: list[BasisCall]) -> dict:
    """逐份起稿。规则编号加文件序号前缀，合并后不重号，规则之间的互相引用也不会指错。"""
    prefix = f"{item.file_id}-"
    prompt = prompt_text("01_basis_draft.txt").replace("{file_id}", item.file_id) + "\n\n【资料】\n" + item.text
    book = FactBook([item])

    def parse(content):
        part = parse_rule_document(content)
        if not part["rules"] and check_document(book, part).uncovered:
            raise ValueError("没有写出任何规则，也没有在 ignored 里说明资料内容无关")
        return part

    corrections = None
    for attempt in range(REASK_MAX + 1):
        try:
            part = _call(ai_service, calls, "起稿", prompt, corrections, DRAFT_TIMEOUT_SECONDS, parse, (item,))
            break
        except ValueError as exc:
            if attempt == REASK_MAX:
                raise BasisError("起稿", str(exc)) from exc
            corrections = _format_correction(exc)

    def own(rule_id: str) -> str:
        return rule_id if rule_id.startswith(prefix) else prefix + rule_id

    for rule in part["rules"]:
        rule["id"] = own(rule["id"])
    for issue in part["issues"]:
        issue["rules"] = [own(rule) for rule in issue["rules"]]
    return part


def _merge(parts) -> dict:
    parts = list(parts)
    return {name: [entry for part in parts for entry in part[name]] for name in ("rules", "ignored", "issues")}


def _renumber(document: dict) -> dict:
    """定稿编号统一改为 R1、R2……，规则文字里引用到的编号一并替换。"""
    names = {rule["id"]: f"R{index}" for index, rule in enumerate(document["rules"], start=1)}
    if not names:
        return document
    known = re.compile(r"(?<![0-9A-Za-z])(?:" + "|".join(re.escape(name) for name in sorted(names, key=len, reverse=True))
                       + r")(?![0-9A-Za-z])")

    def text(value: str) -> str:
        return known.sub(lambda match: names[match.group(0)], value)

    return {**document,
            "rules": [{**rule, "id": f"R{index}", **{name: text(rule[name]) for name in RULE_TEXT_FIELDS}}
                      for index, rule in enumerate(document["rules"], start=1)],
            "issues": [{**issue, "text": text(issue["text"]), "rules": [text(rule) for rule in issue["rules"]]}
                       for issue in document["issues"]]}


def _groups(files: Sequence[FactFile]) -> list[list[FactFile]]:
    """一组资料一次审定。文字约超过 6 万 token 或页图超过单次上限时按完整文件分组。"""
    limit = GROUP_WHEN_INPUT_TOKENS_OVER * CHARS_PER_TOKEN
    groups: list[list[FactFile]] = []
    size = images = 0
    for item in files:
        count = len(_images((item,)))
        if not groups or size + len(item.text) > limit or images + count > MAX_AI_IMAGES:
            groups.append([])
            size = images = 0
        groups[-1].append(item)
        size, images = size + len(item.text), images + count
    return groups


def _review(files: Sequence[FactFile], draft: dict, ai_service, calls: list[BasisCall]) -> dict:
    """对照原文审定一组初稿。格式重问和补正合计最多 REASK_MAX 次；一次可用的审定都没有时算没整理成。"""
    book = FactBook(files)
    final, reviewed, corrections = draft, False, None
    for attempt in range(REASK_MAX + 1):
        prompt = (prompt_text("02_basis_review.txt") + "\n\n【原始资料】\n" + "\n\n".join(item.text for item in files)
                  + "\n\n【初稿】\n" + _dumps(final))
        try:
            edits = _call(ai_service, calls, "审稿补正" if reviewed else "审稿定稿", prompt, corrections,
                          REVIEW_TIMEOUT_SECONDS, parse_review_edits, files)
        except ValueError as exc:
            if not reviewed and attempt == REASK_MAX:
                raise BasisError("审稿定稿", str(exc)) from exc
            corrections = "\n".join(filter(None, [corrections if reviewed else None, _format_correction(exc)]))
            continue
        except BasisError:
            if not reviewed:
                raise
            break  # 已有审定稿，补正没成功的问题按“出处待复核、待留意”列出
        final, errors = apply_edits(final, edits, keep_issues=reviewed)
        reviewed = True
        problems = check_document(book, final)
        if not problems.any() and not errors:
            break
        corrections = "\n".join(["只写下列问题需要的改动，其余内容会原样保留；issues 只写新增的问题。",
                                 *(["零、上次的修改有以下无法应用的地方："] if errors else []), *errors,
                                 problems.message(book)]).strip()
    return final


def _format_correction(error: ValueError) -> str:
    return (f"上次的回答不能使用：{error}。"
            "请重新输出一个完整的 JSON 对象，段名、键名和每段的形状与上面的示例一致，不加外层包装。")


def _call(ai_service, calls, step, prompt, corrections, timeout, parse, files):
    """调用一次。调用不成功抛 BasisError；回答不合约定的形状抛 ValueError，由调用方重问。
    不开思考：同一输入对照，收费行内容和故意放入的错误都一样全对，用时是带推理的几分之一。"""
    if corrections:
        prompt += "\n\n【需要补充或更正】\n" + corrections
    started = time.monotonic()
    try:
        response = ai_service.generate_text(AITextRequest(prompt=prompt, attempt_timeout_seconds=timeout,
                                                          images=_images(files), thinking_policy="disabled"))
    except Exception as exc:
        raise BasisError(step, f"模型调用未成功（{type(exc).__name__}）") from exc
    usage = response.usage
    record = BasisCall(step, None if usage is None else usage.input_tokens, None if usage is None else usage.output_tokens,
                       round((time.monotonic() - started) * 1000))
    calls.append(record)
    try:
        return parse(response.content)
    except ValueError as exc:
        record.problem = str(exc)
        raise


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
    if not _text(rule.get("fee")) and not _text(rule.get("standard")):  # 见过模型另起键名，照收会成为没有内容的规则
        raise ValueError(f"规则 {_text(rule.get('id')) or fallback_id} 没有写 fee 和 standard")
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
    """审稿输出：只含对初稿的修改（add、fix、drop），issues 为最终完整清单，ignored 为新增条目。"""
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


def apply_edits(base: dict, edits: dict, *, keep_issues: bool = False) -> tuple[dict, list[str]]:
    """把审稿给出的修改机械地应用到初稿上，不做任何判断。指向不存在的规则的修改不应用，列出来退回审稿。
    ignored 只增不减；补正时（keep_issues）模型只回答被退回的部分，问题清单也只增不减。"""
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
            "ignored": _with_new(base["ignored"], edits["ignored"]),
            "issues": _with_new(base["issues"], edits["issues"]) if keep_issues or edits["issues"] is None
            else edits["issues"]}, errors


def _with_new(existing: list[dict], added: list[dict] | None) -> list[dict]:
    return existing + [item for item in added or [] if item not in existing]


def _free_id(used) -> str:
    index = 1
    while f"R{index}" in used:
        index += 1
    return f"R{index}"


def _ignored(item: dict) -> dict:
    return {"refs": _refs(item.get("refs")), "why": _text(item.get("why"))}


def _issue(item: dict) -> dict:
    kind, text = _text(item.get("type")), _text(item.get("text"))
    if kind == "冲突":  # 见过的简写
        kind = "源冲突"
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


def _finalize(book: FactBook, final: dict, problems: Problems, key: str, created: datetime) -> dict:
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
        "models": {"draft": {"model": None}, "review": {"model": None}},
        "rules": rules,
        "ignored": [item for item in ignored if item["refs"]],
        "issues": final["issues"],
        "uncovered": list(problems.uncovered),
    }
