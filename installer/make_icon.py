"""Crea SysInf.ico con varios tamaños a partir del PNG de la aplicación."""

import sys
from pathlib import Path

from PIL import Image


SIZES = (16, 24, 32, 48, 64, 128, 256)


def main():
    source = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("systeminfo.png")
    target = Path(sys.argv[2]) if len(sys.argv) > 2 else Path("SysInf.ico")
    image = Image.open(source).convert("RGBA")
    side = min(image.size)
    left = (image.width - side) // 2
    top = (image.height - side) // 2
    image = image.crop((left, top, left + side, top + side))
    target.parent.mkdir(parents=True, exist_ok=True)
    image.save(target, format="ICO", sizes=[(size, size) for size in SIZES])


if __name__ == "__main__":
    main()
