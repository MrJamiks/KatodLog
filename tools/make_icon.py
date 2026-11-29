"""Рисует иконку КатодЛог: assets/icon.png и assets/icon.ico (оригинальный рисунок).
Жёлтая плитка, тёмная пачка листов, галочка «записано»."""
from pathlib import Path

from PIL import Image, ImageDraw

S = 1024
Y1, Y2 = (255, 214, 64), (255, 176, 0)
DARK, DARK2 = (28, 24, 12), (58, 50, 22)


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(3))


def build() -> Image.Image:
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    grad = Image.new("RGBA", (S, S))
    gd = ImageDraw.Draw(grad)
    for y in range(S):
        gd.line([(0, y), (S, y)], fill=lerp(Y1, Y2, y / S) + (255,))
    mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(mask).rounded_rectangle([0, 0, S - 1, S - 1], radius=230, fill=255)
    img.paste(grad, (0, 0), mask)
    d = ImageDraw.Draw(img)

    # пачка листов: четыре плиты друг на друге
    x0, x1 = 170, S - 170
    y = 520
    for i in range(4):
        d.rounded_rectangle([x0, y, x1, y + 110], radius=34, fill=DARK if i % 2 == 0 else DARK2)
        y += 128
    # крупная галочка над пачкой
    cx, cy, r = S // 2, 290, 190
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=DARK)
    d.line([(cx - 90, cy + 6), (cx - 25, cy + 72), (cx + 95, cy - 62)], fill=Y1, width=60, joint="curve")
    for px, py in ((cx - 90, cy + 6), (cx + 95, cy - 62)):
        d.ellipse([px - 30, py - 30, px + 30, py + 30], fill=Y1)
    return img


def main():
    out = Path(__file__).resolve().parents[1] / "assets"
    out.mkdir(exist_ok=True)
    big = build()
    big.resize((256, 256), Image.LANCZOS).save(out / "icon.png")
    sizes = [(16, 16), (24, 24), (32, 32), (48, 48), (64, 64), (128, 128), (256, 256)]
    big.resize((256, 256), Image.LANCZOS).save(out / "icon.ico", sizes=sizes)
    print("saved", out)


if __name__ == "__main__":
    main()
