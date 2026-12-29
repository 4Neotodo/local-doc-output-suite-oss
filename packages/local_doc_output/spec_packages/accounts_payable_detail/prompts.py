"""Build each payable mail request from shared rules, original material and review context."""
from __future__ import annotations

import json
import re
from pathlib import Path

from local_doc_output.ai_structuring import AITextRequest

MAIL_RULES_FILE = "mail_rules.txt"
PAYMENT_ROW_RULES_FILE = "payment_row_rules.txt"


def read_prompt(name):
    return Path(__file__).with_name(name).read_text(encoding="utf-8").strip()


def compact_workbook_rows(content):
    """仅改送模文本；原始行令牌、格值和来源仍由材料快照保存。"""
    def compact(match):
        cells = []
        for line in match[1].splitlines():
            parts = line.split('\t')
            if len(parts) < 3 or not re.fullmatch(r'[A-Z]{1,3}\d+', parts[0]):
                return match[0]
            value = parts[-1]
            if parts[1] == 'FORMULA':
                value += '(' + parts[2].strip('"') + ')'
            cells.append(f'{parts[0]}={value}')
        return ' | '.join(cells)

    return re.sub(r'^SOURCE_ROW_BEGIN\nSOURCE_ROW_TOKEN [^\n]+\n(.*?)^SOURCE_ROW_END$',
                  compact, content, flags=re.M | re.S)


def build_mail_request(
    materials, stage_prompt, *, metadata=None, context="", full_rows=False, reasoning_effort=None
):
    parts = [read_prompt(MAIL_RULES_FILE), read_prompt(stage_prompt)]
    if full_rows:
        parts.append(read_prompt(PAYMENT_ROW_RULES_FILE))
    if metadata is not None:
        parts.append("本次最外层内部请款邮件元数据（原始抄录）：" + json.dumps(metadata, ensure_ascii=False))
    images = []
    for material in materials:
        parts.append("原邮件与相关附件（按实际来源定位）：\n" + compact_workbook_rows(material.content))
        images.extend(material.images)
    if context:
        parts.append(context)
    if full_rows:
        parts.append("采购对账单先找本方汇总表，逐行抄录请款金额和公司，不逐行读或核对供应商产品明细。"
                     "未列入汇总的私账分表按合同单号另列。多项合一行但没写行合计时，amount 留空，"
                     "只抄各项到 amount_components。程序算合计和差额，推理中不累加。")
    return AITextRequest(
        "\n\n".join(parts),
        images=tuple(images),
        reasoning_effort=reasoning_effort,
        attempt_timeout_seconds=300,
    )
