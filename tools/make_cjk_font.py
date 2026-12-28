"""Створює підмножину CJK-шрифта для GUI (assets/fonts/NotoSansSC-Subset-Regular.otf) із системного Noto Sans CJK (OFL 1.1).

    python tools/make_cjk_font.py [шлях до NotoSansCJK-VF.ttf.ttc]

Потрібен fontTools. Символи: GB 2312 (рівень 1 — 3755 ієрогліфів), ASCII, поширена CJK-пунктуація та всі кириличні/ієрогліфічні тексти каталогів
перекладу zh-CN. Шрифт перейменовується (змінена версія); ліцензія — assets/fonts/FONT-LICENSE.md."""
import glob
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    from fontTools import subset
    from fontTools.ttLib import TTCollection, TTFont
    from fontTools.varLib import instancer
    a = list(sys.argv[1:] if argv is None else argv)
    src = a[0] if a else "/usr/share/fonts/truetype/noto/NotoSansCJK-VF.ttf.ttc"
    if src.lower().endswith((".ttc", ".otc")):
        col = TTCollection(src)
        font = next(f for f in col.fonts if f["name"].getDebugName(1) == "Noto Sans CJK SC")
    else:
        font = TTFont(src)
    chars = set()
    for hi in range(0xB0, 0xD8):          # GB 2312 рівень 1 (3755 найуживаніших ієрогліфів) + усі, що є в каталогах
        for lo in range(0xA1, 0xFF):
            try:
                chars.add(bytes([hi, lo]).decode("gb2312"))
            except UnicodeDecodeError:
                pass
    for p in glob.glob(os.path.join(ROOT, "foilcast", "locales", "**", "*.json"), recursive=True) + glob.glob(os.path.join(ROOT, "docs", "*.md")) + glob.glob(os.path.join(ROOT, "README*.md")):
        with open(p, encoding="utf-8") as fh:
            chars.update(ch for ch in fh.read() if ord(ch) > 0x2E80)
    chars.update(chr(c) for c in range(0x20, 0x7F))
    chars.update("·—–…“”‘’「」『』《》〈〉（）【】、。，：；！？￥％×÷≤≥≈→←↑↓✔✖⚠▸▾●•©®")
    if "fvar" in font:
        font = instancer.instantiateVariableFont(font, {"wght": 400})
    opts = subset.Options()
    opts.layout_features = ["kern", "liga", "locl"]
    opts.notdef_outline = True
    opts.name_IDs = [0, 1, 2, 3, 4, 5, 6, 13, 14]
    opts.hinting = False
    opts.desubroutinize = True
    sub = subset.Subsetter(opts)
    sub.populate(text="".join(chars))
    sub.subset(font)
    for rec in font["name"].names:
        if rec.nameID in (1, 16):
            rec.string = "FoilCast Noto Sans SC"
        elif rec.nameID == 4:
            rec.string = "FoilCast Noto Sans SC Regular"
        elif rec.nameID == 6:
            rec.string = "FoilCastNotoSansSC-Regular"
    out = os.path.join(ROOT, "assets", "fonts", "NotoSansSC-Subset-Regular.otf")
    os.makedirs(os.path.dirname(out), exist_ok=True)
    font.flavor = None
    font.save(out)
    print(out, os.path.getsize(out) // 1024, "KB;", len(chars), "символів")
    return 0


if __name__ == "__main__":
    sys.exit(main())
