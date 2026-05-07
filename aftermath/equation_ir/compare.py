from __future__ import annotations

from .canonicalize import canonical_hash
from .nodes import Node, walk


def structural_similarity(left: Node, right: Node) -> float:
    if canonical_hash(left) == canonical_hash(right):
        return 1.0
    left_tokens = feature_tokens(left)
    right_tokens = feature_tokens(right)
    if not left_tokens and not right_tokens:
        return 1.0
    if not left_tokens or not right_tokens:
        return 0.0
    overlap = len(left_tokens & right_tokens)
    total = len(left_tokens | right_tokens)
    return overlap / total if total else 0.0


def feature_tokens(ir: Node) -> set[str]:
    tokens: set[str] = set()
    for item in walk(ir):
        kind = item.get("kind", "")
        tokens.add(f"kind:{kind}")
        if "value" in item:
            tokens.add(f"value:{item['value']}")
        attrs = item.get("attrs", {})
        for key in ("op", "op_name", "accent", "open", "close"):
            if key in attrs:
                tokens.add(f"{key}:{attrs[key]}")
    return tokens
