from __future__ import annotations

from copy import deepcopy
from typing import Any

Node = dict[str, Any]


def node(kind: str, children: list[Node] | None = None, value: str | None = None, **attrs: Any) -> Node:
    payload: Node = {"kind": kind}
    if value is not None:
        payload["value"] = value
    if children is not None:
        payload["children"] = children
    if attrs:
        payload["attrs"] = {key: value for key, value in attrs.items() if value is not None}
    return payload


def row(children: list[Node]) -> Node:
    flattened: list[Node] = []
    for child in children:
        if child.get("kind") == "row":
            flattened.extend(child.get("children", []))
        elif child.get("kind") == "empty":
            continue
        else:
            flattened.append(child)
    if not flattened:
        return node("empty")
    if len(flattened) == 1:
        return flattened[0]
    return node("row", flattened)


def clone(item: Node) -> Node:
    return deepcopy(item)


def walk(item: Node) -> list[Node]:
    items = [item]
    for child in item.get("children", []):
        items.extend(walk(child))
    for key in ("base", "sub", "sup", "body", "degree", "name"):
        child = item.get("attrs", {}).get(key)
        if isinstance(child, dict):
            items.extend(walk(child))
    return items
