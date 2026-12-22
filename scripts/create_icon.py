#!/usr/bin/env python3
"""
Build assets/app_icon.ico from PNG in project root (requires Pillow).
Looks for app_icon.png or free-icon-flames-8316834.png in the repo root.
"""

from __future__ import annotations

import sys
from pathlib import Path

try:
    from PIL import Image
except ImportError:
    print("Install Pillow: pip install pillow")
    sys.exit(1)

ROOT = Path(__file__).resolve().parent.parent
OUT = ROOT / "assets" / "app_icon.ico"

PNG_NAMES = ("app_icon.png", "free-icon-flames-8316834.png")


def _find_png() -> Path:
    for name in PNG_NAMES:
        p = ROOT / name
        if p.is_file():
            return p
    raise FileNotFoundError(
        f"No icon PNG in project root. Add one of: {', '.join(PNG_NAMES)}"
    )


def main() -> None:
    src = _find_png()
    OUT.parent.mkdir(parents=True, exist_ok=True)
    im = Image.open(src).convert("RGBA")
    # Standard ICO sizes for Windows
    sizes = [16, 24, 32, 48, 64, 128, 256]
    images = []
    for sz in sizes:
        images.append(im.resize((sz, sz), Image.Resampling.LANCZOS))
    images[0].save(
        OUT,
        format="ICO",
        sizes=[(im.width, im.height) for im in images],
        append_images=images[1:],
    )
    print(f"Wrote {OUT} from {src.name}")


if __name__ == "__main__":
    main()
