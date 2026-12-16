#!/usr/bin/env python3
"""Print the dominant colors of one or more images (requires Pillow)."""
import sys
from collections import Counter

from PIL import Image


def pixels_of(img):
    return getattr(img, "get_flattened_data", img.getdata)()


def dominant(path, top=6):
    img = Image.open(path).convert("RGBA")
    img.thumbnail((200, 200))
    pixels = [(r, g, b) for r, g, b, a in pixels_of(img) if a > 200]
    if not pixels:
        return []
    # Group nearby shades and return the most frequent color of each group.
    groups = {}
    for p in pixels:
        groups.setdefault(tuple(c // 24 for c in p), Counter())[p] += 1
    ranked = sorted(groups.values(), key=lambda c: -sum(c.values()))[:top]
    return [("#%02X%02X%02X" % c.most_common(1)[0][0], sum(c.values()) / len(pixels))
            for c in ranked]


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("Usage: extract_colors.py image [image ...]")
    for path in sys.argv[1:]:
        print(path)
        try:
            for color, share in dominant(path):
                if share >= 0.01:
                    print(f"  {color}  {share:.0%}")
        except OSError as error:
            print(f"  unreadable: {error}")
