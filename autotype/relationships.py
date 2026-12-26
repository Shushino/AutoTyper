"""Resolve internal package relationships without reading external resources."""
import posixpath
from urllib.parse import unquote, urlsplit


def related_parts(part, names, read):
    directory, filename = posixpath.split(part)
    path = posixpath.join(directory, "_rels", filename + ".rels")
    if path not in names:
        return {}
    result = {}
    for rel in read(path, editable=False).findall("{*}Relationship"):
        if rel.get("TargetMode") == "External":
            continue
        key = rel.get("Id")
        target = urlsplit(rel.get("Target", ""))
        if not key or target.scheme or target.netloc or not target.path:
            continue
        if key in result:
            raise ValueError(f"Duplicate relationship {key} in {path}")
        resolved = posixpath.normpath(posixpath.join(directory, unquote(target.path))).lstrip("/")
        if resolved.startswith("../") or "\\" in resolved:
            raise ValueError(f"Invalid relationship in {path}")
        result[key] = (rel.get("Type", "").rsplit("/", 1)[-1], resolved)
    return result


def ordered_parts(root, selector, links):
    for item in root.findall(selector):
        key = next((value for attr, value in item.items() if attr.endswith("}id")), None)
        if not key or key not in links:
            raise ValueError("Missing internal Office relationship")
        yield links[key]
