"""Bind separately reported payment and PI uses to the actual request regions."""
from __future__ import annotations

import json
import re
import unicodedata

from .business import text
from .remark_sources import BODY_MARKER, NUMBER_CHAR, NUMBER_SEPARATOR, _contains_number


def _compact(value):
    return "".join(unicodedata.normalize("NFKC", text(value)).split()).casefold()


def _bound(quote, original):
    return bool(_compact(quote) and _compact(quote) in _compact(original))


def _spaced(value):
    return r"\s*".join(re.escape(char) for char in value if not char.isspace())


def _original_span(value, quote, original, role_quote=""):
    if not value or not _contains_number(value, quote):
        return None
    prefix, _, suffix = quote.partition(value)
    number = (rf"(?<!{NUMBER_CHAR})(?<!{NUMBER_CHAR}{NUMBER_SEPARATOR})"
              rf"(?P<number>{re.escape(value)})(?!{NUMBER_CHAR}|{NUMBER_SEPARATOR}{NUMBER_CHAR})")
    before = _spaced(prefix) + r"\s*" if prefix.strip() else ""
    after = r"\s*" + _spaced(suffix) if suffix.strip() else ""
    matches = list(re.finditer(before + number + after, original))
    if len(matches) != 1:
        return None
    match = matches[0]
    roles = list(re.finditer(_spaced(role_quote), match[0])) if role_quote and not _contains_number(value, role_quote) else []
    role = [match.start() + i for i in roles[0].span()] if len(roles) == 1 else None
    return {"quote": match[0], "span": list(match.span()), "role_span": role}


def _overlap(first, second):
    return first[0] < second[1] and second[0] < first[1]


def _payment_role_is_located(anchor):
    region = anchor.get("region_index")
    if type(region) is not int or region < 0:
        return False
    if region != 0:
        return True
    # A title may carry the payer and amount next to a number with another use.
    role = anchor.get("role_span")
    if not isinstance(role, list) or len(role) != 2:
        return False
    span = anchor.get("span")
    return (isinstance(span, list) and len(span) == 2
            and all(type(index) is int for index in span + role)
            and span[0] <= role[0] < role[1] <= span[1])


def _seen_literals(proof):
    if isinstance(proof, dict):
        yield from re.split(r"[；;]", text(proof.get("quote")))
        return
    # The previous full-row contract placed quotations inside a payment field's
    # evidence string. Recover only literal excerpts, never interpret its explanation.
    for match in re.finditer(r"""“([^”]+)”|‘([^’]+)’|"([^"]+)"|'([^']+)'""", text(proof)):
        yield next(part for part in match.groups() if part is not None)


def _original_regions(content, subject=None):
    source, *attachments = re.split(r"\n\n附件/内嵌材料：([^\n]+)\n\n", content)
    header, separator, body = source.partition(BODY_MARKER)
    if subject is None:
        match = re.search(r"(?m)^(?:Subject: |旧邮件标题：)([^\n]+)", header)
        subject = match[1] if match else ""
    yield "Subject", subject
    yield "正文", body if separator else source
    for label, excerpt in zip(attachments[::2], attachments[1::2]):
        # The neutral serialiser repeats the input filename inside row tokens.
        original = "\n".join(line for line in excerpt.splitlines() if not line.startswith(
            ("SOURCE_NAME ", "SOURCE_ROW_TOKEN ", "WORKSHEET_NAME ", "图像", "编号备注定位：")
        ))
        yield label.split("；CID=", 1)[0], original


class OrderUses:
    def __init__(self, materials=(), subject=""):
        self.regions = {}
        for material_index, material in enumerate(materials, 1):
            regions = _original_regions(material.content, subject if material_index == 1 else None)
            for region_index, (label, original) in enumerate(regions):
                self.regions[(material_index, region_index)] = (getattr(material, "source_name", ""), label, original)
        self._original_text = {key: _compact(data[2]) for key, data in self.regions.items()}

    def request_index(self):
        return json.dumps([
            {"material_index": m, "region_index": r, "source": source, "region": label}
            for (m, r), (source, label, original) in self.regions.items() if original.strip()
        ], ensure_ascii=False)

    def bind(self, fact, value):
        if not isinstance(fact, dict) or fact.get("value") != value or not value:
            return None
        material, region = fact.get("material_index"), fact.get("region_index")
        if type(material) is not int or type(region) is not int or (material, region) not in self.regions:
            return None
        source, label, original = self.regions[(material, region)]
        quote, location = text(fact.get("quote")), text(fact.get("location"))
        if location and _compact(quote) in self._original_text[(material, region)]:
            span = _original_span(value, quote, original, text(fact.get("role_quote")))
        else:
            span = None
        if span:
            return {"value": value, "material_index": material, "region_index": region,
                    "source": f"{source} · {label} · {location}", **span}
        return None

    def bind_payment(self, fact, value):
        anchor = self.bind(fact, value)
        if anchor and _payment_role_is_located(anchor):
            return anchor
        return None

    @staticmethod
    def cached_payment_anchors(row):
        return [anchor for anchor in row.get("_payment_order_anchors", []) if _payment_role_is_located(anchor)]

    def payment_anchors(self, item, row, value):
        anchors = [
            anchor for fact in item.get("payment_references", [])
            if (anchor := self.bind_payment(fact, value)) is not None
        ] if isinstance(item.get("payment_references"), list) else []
        anchors.extend(anchor for anchor in self.cached_payment_anchors(row) if anchor["value"] == value)
        for proof in (row.get("_evidence", {}).get("payment_header"),
                      item.get("evidence", {}).get("payment_header") if isinstance(item.get("evidence"), dict) else None):
            for quote in _seen_literals(proof):
                if not value or not _contains_number(value, quote):
                    continue
                # An old literal has no machine locator. Use it only if one
                # actual region can be identified, and it is not the title.
                origin = self._find(value, quote)
                if len(origin) == 1 and origin[0]["region_index"]:
                    anchors.append(origin[0])
        unique = {}
        for anchor in anchors:
            key = anchor["material_index"], anchor["region_index"], _compact(anchor["quote"])
            if key not in unique or anchor.get("role_span"):
                unique[key] = anchor
        return list(unique.values())

    def located_payment_evidence(self, row, candidates):
        """Project this row's classified payment evidence onto the current request."""
        facts = []
        for value in candidates:
            for anchor in self.payment_anchors({}, row, value):
                material, region = anchor.get("material_index"), anchor.get("region_index")
                if (material, region) not in self.regions:
                    continue
                source, label, original = self.regions[material, region]
                prefix = f"{source} · {label}"
                location = text(anchor.get("source"))
                quote = text(anchor.get("quote"))
                span = _original_span(value, quote, original)
                if (not (location == prefix or location.startswith(prefix + " · "))
                        or not span or span["span"] != anchor.get("span")):
                    continue
                facts.append({key: anchor[key] for key in
                              ("value", "material_index", "region_index", "source", "quote")})
        return facts

    def in_current_body(self, quote):
        return (1, 1) in self.regions and _bound(quote, self.regions[1, 1][2])

    @staticmethod
    def _separate(positive, payment_anchors):
        for payment in payment_anchors:
            same_region = (positive["material_index"], positive["region_index"]) == (
                payment["material_index"], payment["region_index"])
            overlaps = same_region and _overlap(positive["span"], payment["span"])
            reused = _bound(positive["quote"], payment["quote"]) or _bound(payment["quote"], positive["quote"])
            if overlaps or reused:
                # Even overlapping record excerpts can express two actual uses.
                # Only two separately located role phrases establish that distinction.
                pi_role, payment_role = positive.get("role_span"), payment.get("role_span")
                if not (same_region and pi_role and payment_role and not _overlap(pi_role, payment_role)):
                    return False
        return True

    def has_pi_use(self, item, value, proof, anchors):
        if not isinstance(proof, dict) or (proof.get("role") and proof["role"] != "own_main_order"):
            return False
        if item.get("sales_order_outcome") == "confirmed":
            fact = proof.get("pi_use")
            positive = self.bind(fact, value)
            if fact is not None:
                if not positive or not self._separate(positive, anchors):
                    return False
                if positive["region_index"] != 0:
                    return True
                return bool(positive["role_span"])
        # Older independent business proofs can still establish PI use when their
        # full quote binds outside the title and is distinct from payment support.
        if proof.get("role_basis") == "business_original" or proof.get("role") == "own_main_order":
            quote = text(proof.get("quote"))
            if _contains_number(value, quote):
                origin = self._find(value, quote)
                return len(origin) == 1 and bool(origin[0]["region_index"]) and self._separate(origin[0], anchors)
        return False

    def _find(self, value, quote):
        literal = _compact(quote)
        matches = []
        for (material, region), (source, label, original) in self.regions.items():
            if literal and literal in self._original_text[(material, region)]:
                span = _original_span(value, quote, original)
                if span:
                    matches.append({"value": value, "material_index": material, "region_index": region,
                                    "source": f"{source} · {label}", **span})
        return matches
