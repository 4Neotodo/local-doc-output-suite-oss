"""按模型所指的同一行原格回读金额片段并计算。"""

from __future__ import annotations

import ast
import operator
import re
import unicodedata
from collections import Counter
from dataclasses import dataclass
from decimal import Decimal, DecimalException, ROUND_HALF_UP

from .facts import Fact

_NUMBER = r"(?:(?:[0-9]{1,3}(?:,[0-9]{3})+|[0-9]+)(?:\.[0-9]+)?|\.[0-9]+)"
_TERM = rf"[+\-]?\s*(?:\(\s*)*{_NUMBER}(?:\s*\))*"
_SOURCE_EXPRESSION = re.compile(rf"(?<![0-9.,]){_TERM}(?:\s*[+\-*/]\s*{_TERM})*(?![0-9.,])")
_THOUSANDS = re.compile(r"(?<![0-9,])[0-9]{1,3}(?:,[0-9]{3})+(?![0-9,])")
_SIGNED_NUMBER = re.compile(rf"[+\-]?{_NUMBER}")
_OPERATIONS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}
_ARITHMETIC_SYMBOLS = str.maketrans({"−": "-", "×": "*", "÷": "/"})


@dataclass(frozen=True)
class Amount:
    value: Decimal
    expression: str | None
    sources: tuple[Fact, ...]


def _normalize(text: str) -> str:
    return unicodedata.normalize("NFKC", text).translate(_ARITHMETIC_SYMBOLS)


def _trim_parentheses(text: str) -> str:
    # 原文中的括号也可能只包住说明，如“费用（300元）”。
    while text.startswith("(") and text.count("(") > text.count(")"):
        text = text[1:]
    while text.endswith(")") and text.count(")") > text.count("("):
        text = text[:-1]
    return text


def _compact(text: str) -> str:
    text = _trim_parentheses(re.sub(r"\s+", "", _normalize(text)).removeprefix("="))
    text = _THOUSANDS.sub(lambda match: match[0].replace(",", ""), text)
    scalar = text.strip("()")
    if _SIGNED_NUMBER.fullmatch(scalar):
        return format(Decimal(scalar).normalize(), "f")
    return text


def _calculate(expression: str) -> Decimal:
    if _SIGNED_NUMBER.fullmatch(expression):
        return Decimal(expression)

    def evaluate(node):
        if isinstance(node, ast.Constant) and type(node.value) in (int, float):
            return Decimal(ast.get_source_segment(expression, node))
        if isinstance(node, ast.UnaryOp) and type(node.op) in (ast.UAdd, ast.USub):
            value = evaluate(node.operand)
            return value if isinstance(node.op, ast.UAdd) else -value
        if isinstance(node, ast.BinOp) and type(node.op) in _OPERATIONS:
            return _OPERATIONS[type(node.op)](evaluate(node.left), evaluate(node.right))
        raise ValueError("费用片段不是数字算式")

    if not re.fullmatch(r"[0-9.+*/()\-]+", expression):
        raise ValueError("费用片段不是数字算式")
    return evaluate(ast.parse(expression, mode="eval").body)


def _as_text(value: object) -> str:
    if type(value) in (int, float):
        return format(Decimal(str(value)), "f")
    return value if isinstance(value, str) else ""


def _bind(fact: Fact, terms: object) -> tuple[str, ...]:
    if not isinstance(terms, list) or not terms:
        raise ValueError("未给出原格中的金额片段")
    expressions = tuple(_compact(_as_text(term)) for term in terms)
    for raw in (fact.formula, _as_text(fact.value)):
        available = Counter(_compact(m[0]) for m in _SOURCE_EXPRESSION.finditer(_normalize(raw or "")))
        if Counter(expressions) - available:
            continue
        # Excel 数字公式与缓存值一致时，沿用原算式展示同一金额。
        if fact.formula and len(expressions) == 1 and _SIGNED_NUMBER.fullmatch(expressions[0]):
            formula = _compact(fact.formula)
            try:
                if _calculate(formula) == _calculate(expressions[0]):
                    return (formula,)
            except (SyntaxError, ValueError, DecimalException):
                pass
        return expressions
    raise ValueError("金额片段与所引原格不一致")


def _join_expressions(expressions: list[str]) -> str:
    if len(expressions) == 1:
        return expressions[0]
    parts: list[str] = []
    for index, piece in enumerate(expressions):
        is_number = bool(_SIGNED_NUMBER.fullmatch(piece))
        if index == 0:
            parts.append(piece if is_number else f"({piece})")
        elif is_number and piece.startswith("-"):
            parts.append(piece)
        elif is_number:
            parts.append("+" + piece.removeprefix("+"))
        else:
            parts.append(f"+({piece})")
    return "".join(parts)


def read_amount(parts: object, cells: dict[str, Fact]) -> Amount:
    if not isinstance(parts, dict) or not parts:
        raise ValueError("未给出金额来源")
    expressions = []
    sources = []
    for column, terms in parts.items():
        fact = cells.get(column)
        if fact is None:
            raise ValueError(f"{column} 不在本行的拖车或报价原格内")
        expressions.extend(_bind(fact, terms))
        sources.append(fact)

    try:
        total = sum((_calculate(piece) for piece in expressions), Decimal(0)).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP
        )
    except (SyntaxError, DecimalException) as error:
        raise ValueError("原格金额算式无法计算") from error
    if total == 0:
        total = Decimal("0.00")
    expression = None
    if len(expressions) > 1 or not _SIGNED_NUMBER.fullmatch(expressions[0]):
        expression = _join_expressions(expressions)
    return Amount(total, expression, tuple(sources))
