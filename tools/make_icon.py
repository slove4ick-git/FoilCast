"""Генерує іконку програми assets/app.ico (16…256 px) і assets/app.png (256 px). Запуск: python tools/make_icon.py

Сюжет: рулон фольги (сріблястий) + стовпчики графіка на синьому тлі — «аналіз закупівель фольги».
"""
import os

from PIL import Image, ImageDraw, ImageFilter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
S = 1024


def lerp(a, b, t):
    return tuple(int(a[i] + (b[i] - a[i]) * t) for i in range(len(a)))


def draw():
    img = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    # тло: заокруглений квадрат із вертикальним градієнтом
    bg = Image.new("RGBA", (S, S))
    gd = ImageDraw.Draw(bg)
    for y in range(S):
        gd.line([(0, y), (S, y)], fill=lerp((37, 99, 235, 255), (17, 45, 120, 255), y / S))
    mask = Image.new("L", (S, S), 0)
    ImageDraw.Draw(mask).rounded_rectangle([40, 40, S - 40, S - 40], radius=210, fill=255)
    img.paste(bg, (0, 0), mask)
    d = ImageDraw.Draw(img)
    # стовпчики графіка (праворуч)
    bars = [(600, 600, 680), (700, 500, 780), (800, 360, 880)]
    for x0, top, x1 in bars:
        d.rounded_rectangle([x0, top, x1, 820], radius=22, fill=(255, 196, 61, 255))
    # рулон фольги: циліндр (ліворуч), смуга фольги, що розмотується
    cx, cy, rx, ry, h = 330, 380, 150, 70, 380
    body = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    bd = ImageDraw.Draw(body)
    for i in range(2 * rx):
        t = i / (2 * rx)
        shade = int(150 + 105 * (1 - abs(t - 0.35) * 1.6))
        shade = max(120, min(255, shade))
        bd.line([(cx - rx + i, cy), (cx - rx + i, cy + h)], fill=(shade, shade, min(255, shade + 8), 255))
    bd.ellipse([cx - rx, cy + h - ry, cx + rx, cy + h + ry], fill=(170, 175, 185, 255))
    img.alpha_composite(body)
    d = ImageDraw.Draw(img)
    # смуга фольги внизу
    d.polygon([(cx - rx, cy + h), (cx + rx, cy + h), (cx + rx + 160, cy + h + 150), (cx - rx + 120, cy + h + 150)],
              fill=(214, 220, 230, 255))
    d.line([(cx - rx + 120, cy + h + 150), (cx + rx + 160, cy + h + 150)], fill=(150, 158, 172, 255), width=8)
    # верхній торець + втулка
    d.ellipse([cx - rx, cy - ry, cx + rx, cy + ry], fill=(236, 240, 246, 255), outline=(160, 168, 180, 255), width=8)
    d.ellipse([cx - 52, cy - 24, cx + 52, cy + 24], fill=(120, 90, 60, 255))
    d.ellipse([cx - 30, cy - 13, cx + 30, cy + 13], fill=(60, 45, 30, 255))
    # відблиск
    hl = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    ImageDraw.Draw(hl).rectangle([cx - 95, cy + 40, cx - 70, cy + h - 30], fill=(255, 255, 255, 110))
    img.alpha_composite(hl.filter(ImageFilter.GaussianBlur(8)))
    # стрілка тренду
    d.line([(560, 760), (690, 640), (760, 690), (900, 520)], fill=(255, 255, 255, 255), width=34, joint="curve")
    d.polygon([(900, 470), (950, 540), (860, 560)], fill=(255, 255, 255, 255))
    return img


def main():
    os.makedirs(os.path.join(ROOT, "assets"), exist_ok=True)
    img = draw()
    png = img.resize((256, 256), Image.LANCZOS)
    png.save(os.path.join(ROOT, "assets", "app.png"))
    img.save(os.path.join(ROOT, "assets", "app.ico"),
             sizes=[(16, 16), (20, 20), (24, 24), (32, 32), (40, 40), (48, 48), (64, 64), (128, 128), (256, 256)])
    print("assets/app.ico, assets/app.png")


if __name__ == "__main__":
    main()
