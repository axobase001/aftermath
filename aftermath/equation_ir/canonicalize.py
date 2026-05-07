from __future__ import annotations

import hashlib
import json
from typing import Any

from .nodes import Node


def canonicalize(item: Any) -> Any:
    if isinstance(item, dict):
        return {key: canonicalize(item[key]) for key in sorted(item)}
    if isinstance(item, list):
        return [canonicalize(child) for child in item]
    return item


def canonical_json(ir: Node) -> str:
    return json.dumps(canonicalize(ir), ensure_ascii=False, separators=(",", ":"))


def canonical_hash(ir: Node) -> str:
    return hashlib.sha256(canonical_json(ir).encode("utf-8")).hexdigest()
