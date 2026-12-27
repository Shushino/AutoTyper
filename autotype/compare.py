"""Compare two Office PDF exports page by page, independently of Studio."""
from __future__ import annotations

import argparse
from pathlib import Path
import subprocess
import tempfile


def render(pdf, target, dpi):
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", str(pdf.resolve()), str(target)],
                   check=True, capture_output=True, timeout=180)
    pages = sorted(target.parent.glob(target.name + "-*.png"),
                   key=lambda p: int(p.stem.rsplit("-", 1)[1]))
    if not pages:
        raise ValueError(f"No pages rendered from {pdf}")
    return pages


def pixel_count(first, second):
    from PIL import ImageChops
    if first.size != second.size:
        return None
    diff = ImageChops.difference(first.convert("RGB"), second.convert("RGB"))
    if not diff.getbbox():
        return 0
    red, green, blue = diff.split()
    maximum = ImageChops.lighter(red, ImageChops.lighter(green, blue))
    return first.width * first.height - maximum.histogram()[0]


def compare(first, second, dpi=120):
    from PIL import Image
    if not 36 <= dpi <= 600:
        raise ValueError("Choose a resolution between 36 and 600 DPI")
    with tempfile.TemporaryDirectory() as folder:
        a = render(first, Path(folder) / "original", dpi)
        b = render(second, Path(folder) / "copy", dpi)
        if len(a) != len(b):
            raise ValueError(f"Different page counts ({len(a)} and {len(b)})")
        differences = []
        for left, right in zip(a, b, strict=True):
            with Image.open(left) as x, Image.open(right) as y:
                differences.append(pixel_count(x, y))
        return differences


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("original", type=Path)
    parser.add_argument("copy", type=Path)
    parser.add_argument("--dpi", default=120, type=int)
    args = parser.parse_args()
    try:
        counts = compare(args.original, args.copy, args.dpi)
    except (ImportError, OSError, ValueError, subprocess.CalledProcessError) as exc:
        parser.error(str(exc))
    for i, count in enumerate(counts, 1):
        label = "different dimensions" if count is None else f"{count:,} differing pixels"
        print(f"Page {i}: {label}")
    return int(any(count != 0 for count in counts))


if __name__ == "__main__":
    raise SystemExit(main())
