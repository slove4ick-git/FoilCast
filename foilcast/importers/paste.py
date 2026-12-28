"""Вставка з буфера обміну (Excel/Google Sheets/браузер -> TSV) як джерело таблиці."""
from .textfile import ImportError_, parse_text
from foilcast.i18n import _L


def paste_to_file(text, folder, name="pasted", delimiter="auto"):
    """Текст із буфера -> файл `<folder>/<name>.tsv|.csv` (UTF-8), готовий до run_processing як звичайне джерело.
    Існуючий файл не перезаписується (додається _2, _3 …). -> шлях до файла."""
    import os
    table = read_pasted_text(text, delimiter)           # перевіряє, що в буфері є таблиця
    ext = ".tsv" if table["meta"]["delimiter"] == "\t" else ".csv"
    os.makedirs(folder, exist_ok=True)
    safe = "".join(ch if (ch.isalnum() or ch in "-_") else "_" for ch in str(name)) or "pasted"
    path, n = os.path.join(folder, safe + ext), 1
    while os.path.exists(path):
        n += 1
        path = os.path.join(folder, f"{safe}_{n}{ext}")
    with open(path, "w", encoding="utf-8", newline="") as fh:
        fh.write(str(text).replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n"))
    return path


def read_pasted_text(text, delimiter="auto"):
    """Текст із буфера -> RawTable-словник. Excel копіює TSV (табуляція; клітинки з переносами — у лапках)."""
    if text is None or not str(text).strip():
        raise ImportError_(_L("буфер порожній"))
    text = str(text).replace("\r\n", "\n").replace("\r", "\n")
    if delimiter == "auto" and "\t" in text.split("\n", 1)[0]:
        delimiter = "\t"
    rows, info = parse_text(text, delimiter)
    meta = {"format": "paste", "encoding": "text", "delimiter": info["delimiter"],
            "delimiter_confidence": info["delimiter_confidence"], "notes": info["notes"],
            "flags": info.get("flags", [])}
    return {"rows": rows, "title": "paste", "merged": [], "meta": meta}
