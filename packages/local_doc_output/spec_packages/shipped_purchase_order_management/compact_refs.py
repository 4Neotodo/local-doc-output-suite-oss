"""Reversible request-local row aliases; canonical evidence remains authoritative."""
from dataclasses import replace


def encode(materials):
    aliases, compact = {}, []
    for material in materials:
        lines = []
        for line in material.content.splitlines():
            if line.startswith("SOURCE_ROW_TOKEN source-row:v1:"):
                token = line[len("SOURCE_ROW_TOKEN "):]
                alias = f"ROWREF{len(aliases) + 1}"
                aliases[alias] = token
                line = "SOURCE_ROW_TOKEN " + alias
            lines.append(line)
        compact.append(replace(material, content="\n".join(lines)))
    return tuple(compact), aliases


def decode(value, aliases):
    if isinstance(value, list):
        return [decode(item, aliases) for item in value]
    if not isinstance(value, dict):
        return value
    result = {}
    for key, child in value.items():
        if key == "source_refs" and isinstance(child, list):
            result[key] = [aliases.get(item, item) if isinstance(item, str) else item for item in child]
        elif key == "source_ref" and isinstance(child, str):
            result[key] = aliases.get(child, child)
        else:
            result[key] = decode(child, aliases)
    return result
