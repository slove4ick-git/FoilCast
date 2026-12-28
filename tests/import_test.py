"""Фаза 3: канонічна модель, імпорт CSV/JSON/ODS/буфера, нормалізація значень, одиниці, перевірки імпорту.

Запуск: python tests/import_test.py   (усі дані СИНТЕТИЧНІ; Windows/Excel не потрібні)
Критерії фази 3:
  * один і той самий набір як XLSX, CSV, JSON дає ОДНАКОВИЙ результат;
  * UTF-8 і GBK/GB18030 — однаковий результат;
  * тонни/кілограми: явний коефіцієнт і повідомлення; початкові нулі кодів зберігаються;
  * двозначне / нерозпізнане значення не «виправляється» мовчки.
"""
import csv
import datetime as dt
import io
import json
import os
import shutil
import sys
import tempfile
import unittest
import warnings
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tests._isolate import isolate  # noqa: E402
isolate()
warnings.filterwarnings("ignore")

import openpyxl  # noqa: E402

from foilcast import importers  # noqa: E402
from foilcast.engine import importing, processor, profile, readers, run_processing, terms  # noqa: E402
from foilcast.engine.settings import load_effective  # noqa: E402
from foilcast.importers import coerce, jsonfile, odsfile, textfile  # noqa: E402
from foilcast.model import build, export, records, schema, validate, values as V  # noqa: E402
from tests import synth  # noqa: E402

D = dt.datetime
TODAY = {"zayavky": {"today": "2026-11-13"}}


# ================================================================================================ допоміжне
def read_source(role, path, settings=None, overrides=None):
    """Прочитати одне джерело як engine (з типізацією). -> (source, [Problem])."""
    st = settings or load_effective(None, overrides)[0]
    probs = []
    src = processor._read_source(role, path, st["sources"][role], st, probs, processor._Ctx(None, None))
    return src, probs


def kinds(problems):
    out = {}
    for p in problems:
        out[p.kind] = out.get(p.kind, 0) + 1
    return out


def all_problems(paths, overrides=None):
    """Проблеми повного прогону: читання + перевірки імпорту (без запису результату)."""
    st, _w, _p = load_effective(None, overrides)
    probs, src = [], {}
    for role in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
        if paths.get(role):
            src[role] = processor._read_source(role, paths[role], st["sources"][role], st, probs, processor._Ctx(None, None))
    importing.validate_sources(src, st, D(2026, 11, 13).date(), probs, processor.Problem)
    return probs, src


def summary_grid(path, sheet="Зведення", from_row=1):
    """Клітинки аркуша «Зведення» у нормалізованому вигляді: числа -> float, дати -> date, код цифрами -> рядок."""
    ws = openpyxl.load_workbook(path)[sheet]
    out = []
    for r in ws.iter_rows(min_row=from_row):
        row = []
        for c in r:
            v = c.value
            if isinstance(v, bool):
                pass
            elif isinstance(v, (int, float)):
                v = round(float(v), 6)
            elif isinstance(v, dt.datetime):
                v = v.date() if (v.hour, v.minute, v.second) == (0, 0, 0) else v
            row.append(v)
        out.append(row)
    return out


def code_cells_to_str(grid):
    """Коди в «Зведенні» (колонка B) -> рядок: у XLSX вони числа, з CSV/JSON — текст (початкові нулі!)."""
    out = []
    for row in grid:
        row = list(row)
        if len(row) > 1 and isinstance(row[1], float) and row[1].is_integer():
            row[1] = str(int(row[1]))
        out.append(row)
    return out


def make_legacy_xlsx(folder):
    p = synth.make_all(folder)
    # заявки без формул (формули без кешу має лише спеціальна перевірка NoFormulaCache; у CSV формул не буває)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Зведена таблиця по заявкам"
    ws.append(["Заявки"] + [None] * 16)
    ws.append(synth.ZHEAD)
    for r in (synth.zrow(D(2026, 10, 2), 90001, "Тест фольга А", 2000, 10000, h=D(2026, 10, 5), i=D(2026, 11, 24)),
              synth.zrow(D(2026, 10, 1), 90002, "Тест фольга Б", 1000, 5000),
              synth.zrow(D(2026, 8, 1), 90002, "Тест фольга Б", 3000, 15000, h=D(2026, 8, 5), j=D(2026, 9, 1),
                         l=D(2026, 10, 31), m=2900),
              synth.zrow(D(2026, 6, 1), 90003, "Тест фольга В", 500, 2500, h=D(2026, 6, 5), j=D(2026, 10, 1),
                         l=D(2026, 12, 30), n=D(2027, 2, 1), p=D(2026, 11, 2))):
        ws.append(r)
    p["zayavky"] = os.path.join(folder, "synthetic_zayavky_nf.xlsx")
    wb.save(p["zayavky"])
    return p


STYLES = {
    "uk": dict(decimal=",", date="%d.%m.%Y", group=" "),        # 1 234,5 · 13.11.2026
    "en": dict(decimal=".", date="%Y-%m-%d", group=","),        # 1,234.5 · 2026-11-13
    "cn": dict(decimal=".", date="%Y年%m月%d日", group=""),     # 1234.5 · 2026年11月13日
    "us": dict(decimal=".", date="%m/%d/%Y", group=""),         # 1234.5 · 11/13/2026
}


def grid_text(xlsx, style, text_cols=()):
    """Сітка XLSX -> рядки тексту в заданому «регіональному» стилі. text_cols — номери колонок (0-based), що лишаються як є."""
    st = STYLES[style]
    ws = openpyxl.load_workbook(xlsx, data_only=True).active
    rows = []
    for row in ws.iter_rows(values_only=True):
        out = []
        for ci, v in enumerate(row):
            if v is None:
                out.append("")
            elif isinstance(v, dt.datetime):
                out.append(v.strftime(st["date"]))
            elif isinstance(v, bool) or ci in text_cols:
                out.append(str(v))
            elif isinstance(v, float):
                s = f"{v:,.6f}".rstrip("0").rstrip(".") if st["group"] == "," else f"{v:.6f}".rstrip("0").rstrip(".")
                out.append(s.replace(",", "\0").replace(".", st["decimal"]).replace("\0", st["group"] or ""))
            elif isinstance(v, int):
                s = f"{v:,}" if abs(v) >= 1000 and st["group"] else str(v)
                out.append(s.replace(",", st["group"]))
            else:
                out.append(str(v))
        rows.append(out)
    return rows


def write_csv(rows, path, encoding="utf-8", delimiter=";", bom=False, quote_all=False):
    buf = io.StringIO(newline="")
    w = csv.writer(buf, delimiter=delimiter, lineterminator="\r\n", quoting=csv.QUOTE_ALL if quote_all else csv.QUOTE_MINIMAL)
    for r in rows:
        w.writerow(r)
    with open(path, "wb") as fh:
        if bom:
            fh.write(b"\xef\xbb\xbf")
        fh.write(buf.getvalue().encode(encoding))
    return path


# Колонки-коди (0-based) у «легасі»-файлах: залишки — 0, списання — 1, довідник — 0, заявки — 1
CODE_COLS = {"zalyshky": (0,), "spysano": (1,), "dovidnyk": (0,), "zayavky": (1,)}


def legacy_csv_set(xlsx_paths, folder, style="uk", encoding="utf-8", delimiter=";", bom=False, with_orders=True):
    os.makedirs(folder, exist_ok=True)
    out = {}
    for role in ("zalyshky", "spysano", "dovidnyk") + (("zayavky",) if with_orders else ()):
        rows = grid_text(xlsx_paths[role], style, CODE_COLS[role])
        out[role] = write_csv(rows, os.path.join(folder, f"{role}_{style}_{encoding}.csv"), encoding, delimiter, bom)
    return out


# ================================================================================================ значення
class NumberTests(unittest.TestCase):
    def check(self, text, value, decimal="auto", default=",", **flags):
        r = V.parse_number_text(text, decimal, default)
        self.assertTrue(r.ok, f"{text!r} має бути числом: {r}")
        self.assertAlmostEqual(r.value, value, places=9, msg=f"{text!r}: {r}")
        for k, v in flags.items():
            self.assertEqual(getattr(r, k), v, f"{text!r}.{k}: {r}")

    def test_european_and_english_formats(self):
        self.check("1 234,56", 1234.56)
        self.check("1\u00a0234,56", 1234.56)           # nbsp
        self.check("1\u202f234,56", 1234.56)           # вузький nbsp
        self.check("1.234,56", 1234.56)
        self.check("1,234.56", 1234.56)
        self.check("1'234.5", 1234.5)
        self.check("1 234 567", 1234567)
        self.check("1,234,567", 1234567)
        self.check("1.234.567", 1234567)
        self.check("0,001", 0.001)
        self.check(".5", 0.5)
        self.check("007", 7)

    def test_fullwidth_and_signs(self):
        self.check("１２３，４５６．７８", 123456.78)       # китайські/японські повноширинні цифри й знаки
        self.check("（1 234,50）", -1234.5)
        self.check("(1,234.50)", -1234.5, ".")
        self.check("1234-", -1234)
        self.check("−5", -5)                              # U+2212
        self.check("+5", 5)

    def test_symbols_only_where_allowed(self):
        self.assertTrue(V.parse_number_text("$1,234.50").ok)
        self.assertTrue(V.parse_number_text("12 %").ok)
        self.assertFalse(V.parse_number_text("12 %", allow=()).ok, "у кількості «12 %» не число")
        self.assertFalse(V.parse_number_text("$5", allow=()).ok)

    def test_garbage_is_not_a_number(self):
        for s in ("abc", "12abc", "nan", "inf", "-inf", "1.2.3", "12 34", "1,2,3", "--5", "٣", "1_000", "万", "5 кг", "-"):
            self.assertFalse(V.parse_number_text(s).ok, s)
        self.assertFalse(V.parse_number(True).ok)
        self.assertFalse(V.parse_number(float("nan")).ok)
        self.assertEqual(V.parse_number(None).value, None)
        self.assertTrue(V.parse_number(None).ok)               # порожнє — не помилка
        self.assertEqual(V.parse_number("  ").value, None)

    def test_ambiguity_is_reported_and_follows_the_default(self):
        r = V.parse_number_text("1,234", "auto", ",")
        self.assertTrue(r.ambiguous)
        self.assertAlmostEqual(r.value, 1.234)
        r = V.parse_number_text("1,234", "auto", ".")
        self.assertTrue(r.ambiguous)
        self.assertEqual(r.value, 1234)
        for s in ("1,5", "12,34", "0,123", "1234,567", "1,234.5", "1.234,5"):     # однозначні
            self.assertFalse(V.parse_number_text(s, "auto", ",").ambiguous, s)

    def test_explicit_decimal_overrides_and_flags_conflicts(self):
        self.assertEqual(V.parse_number_text("1,234", ".").value, 1234)
        self.assertEqual(V.parse_number_text("1.234", ",").value, 1234)
        r = V.parse_number_text("1.5", ",")
        self.assertEqual(r.value, 1.5)
        self.assertTrue(r.conflict)

    def test_int_vs_float(self):
        self.assertIsInstance(V.parse_number_text("1 234").value, int)
        self.assertIsInstance(V.parse_number_text("1 234,0").value, float)
        self.assertIsInstance(V.parse_number_text("5.").value, float)

    def test_column_style_inference(self):
        s = V.infer_number_style(["1,5", "2,25", "3"], ".")
        self.assertEqual((s.decimal, s.source), (",", "evidence"))
        s = V.infer_number_style(["1,234.5", "2"], ",")
        self.assertEqual((s.decimal, s.source), (".", "evidence"))
        s = V.infer_number_style(["1,234", "2,345"], ",")                # лише двозначні
        self.assertEqual((s.decimal, s.source, s.ambiguous), (",", "default", 2))
        s = V.infer_number_style(["1,234,567", "1,234"], ",")            # повторювана кома — розряди => десятковий «.»
        self.assertEqual(s.decimal, ".")
        s = V.infer_number_style(["1.234.567", "5"], ".")
        self.assertEqual(s.decimal, ",")
        s = V.infer_number_style(["1,5", "2.5", "3.5"], ",")             # суперечливі ознаки — більшість
        self.assertEqual((s.decimal, s.source, s.conflicts), (".", "majority", 1))


class DateTests(unittest.TestCase):
    def d(self, s, y, m, dd, order="DMY", **kw):
        r = V.parse_date_text(s, order, **kw)
        self.assertTrue(r.ok and r.value is not None, f"{s!r}: {r}")
        self.assertEqual((r.value.year, r.value.month, r.value.day), (y, m, dd), f"{s!r}: {r}")
        return r

    def test_formats(self):
        for s in ("2026-12-25", "2026/12/25", "2026.12.25", "25.12.2026", "25-12-2026", "25.12.26", "20261225",
                  "2026年12月25日", "2026年12月25", "２０２６年１２月２５日", "25 Dec 2026", "25 December 2026", "Dec 25, 2026",
                  "December 25th, 2026", "25 грудня 2026 р.", "25 декабря 2026 г.", "25.12.2026 14:30", "2026-12-25T14:30:00Z",
                  "2026-12-25 14:30:15"):
            self.d(s, 2026, 12, 25)

    def test_time_is_kept(self):
        r = V.parse_date_text("2026-12-25 14:30:15")
        self.assertEqual((r.value.hour, r.value.minute, r.value.second), (14, 30, 15))

    def test_order_and_ambiguity(self):
        r = self.d("05/06/2026", 2026, 6, 5, "DMY")
        self.assertTrue(r.ambiguous)
        r = self.d("05/06/2026", 2026, 5, 6, "MDY")
        self.assertTrue(r.ambiguous)
        self.assertFalse(V.parse_date_text("05.06.2026").ambiguous, "крапка = ДД.ММ.РРРР без двозначності")
        self.assertFalse(V.parse_date_text("13/06/2026").ambiguous)
        r = self.d("05/13/2026", 2026, 5, 13, "DMY")                       # за DMY неможливо -> інший порядок, позначено
        self.assertEqual(r.order, "MDY")

    def test_invalid(self):
        for s in ("31.02.2026", "32.12.2026", "2026-13-01", "abc", "05.06/2026", "2026", "12:30"):
            self.assertFalse(V.parse_date_text(s).ok, s)
        self.assertTrue(V.parse_date_text("").ok)

    def test_serial_and_yyyymmdd_numbers_only_on_request(self):
        self.assertFalse(V.parse_date(45000).ok)
        r = V.parse_date(45000, allow_serial=True)
        self.assertEqual(r.value.date(), dt.date(2023, 3, 15))
        self.assertEqual(V.parse_date(20261225, allow_serial=True).value.date(), dt.date(2026, 12, 25))
        self.assertFalse(V.parse_date(5, allow_serial=True).ok)
        self.assertEqual(V.parse_date("45000", allow_serial=True).value.date(), dt.date(2023, 3, 15))

    def test_column_order_inference(self):
        self.assertEqual(V.infer_date_order(["05/06/2026", "13/06/2026"]).order, "DMY")
        self.assertEqual(V.infer_date_order(["05/06/2026", "06/13/2026"]).order, "MDY")
        s = V.infer_date_order(["05/06/2026"], "MDY")
        self.assertEqual((s.order, s.source, s.ambiguous), ("MDY", "default", 1))
        self.assertEqual(V.infer_date_order(["13/06/2026", "06/13/2026"]).conflicts, 1)

    def test_legacy_reader_is_a_superset(self):
        for s in ("13.11.2026", "13.11.2026р.", "2026-11-13abc", "13/11/2026", "20261113", "13.11.26"):
            self.assertEqual(readers.parse_date(s), dt.date(2026, 11, 13), s)
        self.assertIsNone(readers.parse_date(5))
        self.assertIsNone(readers.parse_date("x"))


class CodeUnitTests(unittest.TestCase):
    def test_codes_stay_text(self):
        self.assertEqual(V.parse_code("00123").value, "00123")
        self.assertEqual(V.parse_code("  A-1 ").value, "A-1")
        self.assertEqual(V.parse_code("００１２").value, "0012")
        self.assertEqual(V.parse_code(90001).value, "90001")
        self.assertEqual(V.parse_code(90001.0).value, "90001")
        r = V.parse_code("12345.0")
        self.assertEqual((r.value, r.float_artifact), ("12345", True))
        r = V.parse_code("1.23457E+14")
        self.assertEqual((r.value, r.scientific), ("1.23457E+14", True))
        self.assertEqual(readers.norm_code("\u200b007 "), "007")

    def test_unit_table(self):
        ut = terms.unit_table()
        for text, f in (("кг", 1), ("KG", 1), ("公斤", 1), ("千克", 1), ("т", 1000), ("t", 1000), ("吨", 1000), ("Т", 1000),
                        ("g", 0.001), ("克", 0.001), ("lb", 0.45359237), ("磅", 0.45359237), ("", 1), ("кг.", 1)):
            self.assertAlmostEqual(ut.factor_to_base(text), f, msg=text)
        for text in ("ton", "tons", "шт", "m2", "斤", "pcs"):
            self.assertIsNone(ut.factor_to_base(text), f"«{text}» невідома: не перетворювати")
        self.assertEqual(ut.base_label, "кг")


# ================================================================================================ текстові файли
class TextFileTests(unittest.TestCase):
    UA = "Внутренний код ТМЦ;Наименование;Кол-во\n90001;Тест фольга А;1 234,5\n90002;Фольга Б;7\n"
    ZH = "item_code;name;qty\n90001;铝箔 9微米 1000毫米;1234.5\n90002;示例有限公司铝箔;7\n00123;原料 - 纸 - 铝箔;2026年12月25日\n"

    def dec(self, text, enc):
        t, info = textfile.decode_bytes(text.encode(enc))
        return t, info

    def test_encodings_roundtrip(self):
        for txt, encs in ((self.UA, ("utf-8", "utf-8-sig", "utf-16", "cp1251")),
                          (self.ZH, ("utf-8", "gbk", "gb18030", "gb2312", "utf-16-le"))):
            for enc in encs:
                if enc == "utf-16-le":
                    raw = txt.encode(enc)                          # без BOM
                else:
                    raw = txt.encode(enc)
                t, info = textfile.decode_bytes(raw)
                self.assertEqual(t, txt, f"{enc}: {info}")

    def test_heuristic_is_reported(self):
        _t, info = self.dec(self.ZH, "gbk")
        self.assertEqual(info["method"], "heuristic")
        self.assertTrue(info["note"])
        _t, info = self.dec(self.UA, "utf-8")
        self.assertEqual(info["method"], "utf8")
        self.assertIsNone(info["note"])

    def test_explicit_encoding_wins_and_errors_are_clear(self):
        raw = self.ZH.encode("gbk")
        t, info = textfile.decode_bytes(raw, "gbk")
        self.assertEqual((t, info["method"]), (self.ZH, "explicit"))
        with self.assertRaises(ValueError) as cm:
            textfile.decode_bytes(raw, "ascii")
        self.assertIn("не підходить", str(cm.exception))
        with self.assertRaises(ValueError):
            textfile.decode_bytes(b"abc", "no-such-codec")

    def test_delimiters(self):
        for sep in (";", ",", "\t", "|"):
            rows, info = textfile.parse_text(sep.join(["a", "b", "c"]) + "\n" + sep.join(["1", "2", "3"]) + "\n")
            self.assertEqual(info["delimiter"], sep)
            self.assertEqual(rows, [["a", "b", "c"], ["1", "2", "3"]])
        # преамбула з одним полем не заважає (як у файлі «Списано»)
        rows, info = textfile.parse_text("Звіт\nЗвіт\nA;B;C\n1;2;3\n4;5;6\n")
        self.assertEqual(info["delimiter"], ";")
        # кома як десятковий і роздільник «;» у лапках
        rows, info = textfile.parse_text('a;b\n"1,5";2\n3;4\n')
        self.assertEqual((info["delimiter"], rows[1]), (";", ["1,5", "2"]))

    def test_quotes_blank_lines_and_row_numbers(self):
        rows, _ = textfile.parse_text('x;y\n"a;b";"c""d"\n;\n\n5;6\n')
        self.assertEqual(rows[1], ["a;b", 'c"d'])
        self.assertEqual(rows[2], [None, None])
        self.assertEqual(rows[3], [])                       # порожній рядок лишається: номери рядків = фізичні
        self.assertEqual(rows[4], ["5", "6"])
        rows, _ = textfile.parse_text('a;b\n"line1\nline2";2\n')
        self.assertEqual(rows[1][0], "line1\nline2")

    def test_sep_hint_line(self):
        rows, info = textfile.parse_text("sep=;\nA;B\n1;2\n")
        self.assertEqual((info["delimiter"], rows[0]), (";", ["A", "B"]))
        self.assertIn("sep_line", info["flags"])

    def test_file_reading_limits_and_errors(self):
        tmp = tempfile.mkdtemp()
        try:
            empty = os.path.join(tmp, "e.csv")
            with open(empty, "w"):
                pass
            with self.assertRaises(ValueError):
                textfile.read_text_file(empty)
            p = os.path.join(tmp, "a.csv")
            with open(p, "w", encoding="utf-8") as fh:
                fh.write(self.UA)
            t = textfile.read_text_file(p, max_rows=1)
            self.assertEqual(len(t["rows"]), 1)
            self.assertEqual(t["meta"]["encoding"], "utf-8")
            tsv = os.path.join(tmp, "a.tsv")
            with open(tsv, "w", encoding="utf-8") as fh:
                fh.write("a\tb\n1\t2\n")
            self.assertEqual(textfile.read_text_file(tsv)["meta"]["delimiter"], "\t")
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class JsonTests(unittest.TestCase):
    def rd(self, obj, sheet="", enc=None):
        raw = obj.encode(enc or "utf-8") if isinstance(obj, str) else json.dumps(obj, ensure_ascii=False).encode("utf-8")
        return jsonfile.read_json_bytes(raw, sheet)

    def test_shapes(self):
        t = self.rd([{"a": 1, "b": "x"}, {"a": 2, "c": True}])
        self.assertEqual(t["rows"], [["a", "b", "c"], [1, "x", None], [2, None, True]])
        t = self.rd({"rows": [{"a": 1}]})
        self.assertEqual(t["rows"], [["a"], [1]])
        t = self.rd([["h1", "h2"], [1, 2]])
        self.assertEqual(t["rows"], [["h1", "h2"], [1, 2]])

    def test_bundle_selects_table_by_sheet_and_synonym(self):
        b = {"stock": [{"item_code": "1", "qty": 5}], "consumption": [{"item_code": "1", "date": "2026-01-01", "qty": 2}]}
        self.assertEqual(self.rd(b, "stock")["rows"][1], ["1", 5])
        self.assertEqual(self.rd(b, "zalyshky")["rows"][1], ["1", 5])          # синонім
        self.assertEqual(self.rd(b, "consumption")["meta"]["entity"], "consumption")
        with self.assertRaises(ValueError) as cm:
            self.rd(b)                                                       # кілька таблиць, аркуш не вказано
        self.assertIn("кілька таблиць", str(cm.exception))
        with self.assertRaises(ValueError):
            self.rd(b, "orders")
        with self.assertRaises(ValueError):
            jsonfile.read_json_bytes(b"[" * 100000 + b"]" * 100000)             # надто глибока вкладеність
        self.assertEqual(self.rd({"stock": [{"item_code": "1"}]})["rows"][1], ["1"])     # одна таблиця — без аркуша

    def test_as_of_is_copied_into_stock_rows(self):
        t = self.rd({"as_of": "2026-11-10", "stock": [{"item_code": "1", "qty": 5}]}, "stock")
        self.assertEqual(t["rows"][0][-1], "as_of")
        self.assertEqual(t["rows"][1][-1], "2026-11-10")
        t = self.rd({"as_of": "2026-11-10", "consumption": [{"item_code": "1"}]}, "consumption")
        self.assertNotIn("as_of", t["rows"][0])

    def test_nan_nested_and_errors(self):
        t = self.rd('[{"a": NaN, "b": {"x": 1}, "c": [1,2]}]')
        self.assertEqual(t["rows"][1][0], None)
        self.assertTrue(t["rows"][1][1].startswith("{"))
        self.assertEqual(len(t["meta"]["notes"]), 2)
        for bad in ("{ not json", "42", '{"x": 1}', '[1, 2]', '[{"a": 1}, 5]'):
            with self.assertRaises(ValueError, msg=bad):
                self.rd(bad)

    def test_encodings(self):
        txt = json.dumps([{"name": "铝箔"}], ensure_ascii=False)
        for enc in ("utf-8", "utf-8-sig", "utf-16", "gb18030"):
            t = jsonfile.read_json_bytes(txt.encode(enc))
            self.assertEqual(t["rows"][1][0], "铝箔", enc)


def build_ods(path, sheets, mimetype=True):
    """Мінімальний ODS (як його пише LibreOffice): sheets = {назва: content_xml_rows}."""
    body = ""
    for name, rows in sheets.items():
        body += f'<table:table table:name="{name}">{rows}</table:table>'
    content = ('<?xml version="1.0" encoding="UTF-8"?><office:document-content '
               'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
               'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
               'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0">'
               f'<office:body><office:spreadsheet>{body}</office:spreadsheet></office:body></office:document-content>')
    with zipfile.ZipFile(path, "w") as z:
        if mimetype:
            z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet", compress_type=zipfile.ZIP_STORED)
        z.writestr("content.xml", content)
    return path


def ods_cell(v):
    if v is None:
        return "<table:table-cell/>"
    if isinstance(v, bool):
        return f'<table:table-cell office:value-type="boolean" office:boolean-value="{str(v).lower()}"><text:p>{v}</text:p></table:table-cell>'
    if isinstance(v, (int, float)):
        return f'<table:table-cell office:value-type="float" office:value="{v}"><text:p>{v}</text:p></table:table-cell>'
    if isinstance(v, dt.datetime):
        return f'<table:table-cell office:value-type="date" office:date-value="{v:%Y-%m-%dT%H:%M:%S}"><text:p>{v:%d.%m.%Y}</text:p></table:table-cell>'
    return f'<table:table-cell office:value-type="string"><text:p>{v}</text:p></table:table-cell>'


class OdsTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_types_merges_repeats_and_sheets(self):
        rows1 = ("<table:table-row>" + "".join(ods_cell(x) for x in ("Код", "Дата", "К-сть", "Прапор")) + "</table:table-row>"
                 "<table:table-row>" + "".join(ods_cell(x) for x in ("007", D(2026, 11, 13), 1500, True)) + "</table:table-row>"
                 "<table:table-row>" + ods_cell("A") + '<table:table-cell table:number-columns-repeated="3"/>' + ods_cell(2.5)
                 + "</table:table-row>"
                 '<table:table-row table:number-rows-repeated="1048000"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>')
        rows2 = ('<table:table-row><table:table-cell office:value-type="string" table:number-columns-spanned="2" '
                 'table:number-rows-spanned="1"><text:p>Шапка</text:p></table:table-cell><table:covered-table-cell/></table:table-row>'
                 "<table:table-row>" + ods_cell("x") + ods_cell("y") + "</table:table-row>")
        p = build_ods(os.path.join(self.tmp, "a.ods"), {"Дані": rows1, "Другий": rows2})
        t = odsfile.read_ods_file(p)
        self.assertEqual(t["title"], "Дані")
        self.assertEqual(t["rows"][0], ["Код", "Дата", "К-сть", "Прапор"])
        self.assertEqual(t["rows"][1], ["007", D(2026, 11, 13), 1500, True])
        self.assertIsInstance(t["rows"][1][2], int)
        self.assertEqual(t["rows"][2], ["A", None, None, None, 2.5])
        self.assertEqual(len(t["rows"]), 3, "хвіст порожніх рядків відкинуто")
        t2 = odsfile.read_ods_file(p, "Другий")
        self.assertEqual(t2["merged"], [(0, 0, 0, 1)])
        self.assertEqual(t2["rows"][1], ["x", "y"])
        with self.assertRaises(ValueError):
            odsfile.read_ods_file(p, "Немає")
        self.assertEqual(odsfile.sheet_names(p), ["Дані", "Другий"])

    def test_entity_declarations_are_refused(self):
        p = build_ods(os.path.join(self.tmp, "e.ods"), {"S": "<table:table-row>" + ods_cell("a") + "</table:table-row>"})
        with zipfile.ZipFile(p) as z:
            content = z.read("content.xml").decode("utf-8")
        content = content.replace("?>", '?><!DOCTYPE x [<!ENTITY a "aaaa"><!ENTITY b "&a;&a;&a;&a;">]>', 1)
        evil = os.path.join(self.tmp, "evil.ods")
        with zipfile.ZipFile(evil, "w") as z:
            z.writestr("content.xml", content)
        with self.assertRaises(ValueError) as cm:
            odsfile.read_ods_file(evil)
        self.assertIn("ENTITY", str(cm.exception))

    def test_bad_files(self):
        bad = os.path.join(self.tmp, "b.ods")
        with open(bad, "wb") as fh:
            fh.write(b"not a zip")
        with self.assertRaises(ValueError):
            odsfile.read_ods_file(bad)
        nz = os.path.join(self.tmp, "c.ods")
        with zipfile.ZipFile(nz, "w") as z:
            z.writestr("other.xml", "<a/>")
        with self.assertRaises(ValueError):
            odsfile.read_ods_file(nz)

    def test_ods_through_readers_is_typed_and_not_coerced(self):
        rows = "<table:table-row>" + "".join(ods_cell(x) for x in ("a", "b")) + "</table:table-row>"
        p = build_ods(os.path.join(self.tmp, "d.ods"), {"S": rows})
        sh = readers.load_sheet(p)
        self.assertEqual((sh.fmt, sh.needs_coercion), ("ods", False))


class PasteTests(unittest.TestCase):
    def test_excel_clipboard_is_tsv(self):
        sh = readers.load_pasted("Код\tКол-во\n007\t1 234,5\n\"a\nb\"\t2\n")
        self.assertEqual((sh.fmt, sh.needs_coercion, sh.meta["delimiter"]), ("paste", True, "\t"))
        self.assertEqual(sh.rows[1], ["007", "1 234,5"])
        self.assertEqual(sh.rows[2][0], "a\nb")
        with self.assertRaises(ValueError):
            readers.load_pasted("  \n ")



# ================================================================================================ еквівалентність форматів
class _Tmp(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="foilcast_imp_")

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def sub(self, name):
        d = os.path.join(self.tmp, name)
        os.makedirs(d, exist_ok=True)
        return d


class RealOdsTests(_Tmp):
    """ODS, записаний справжнім LibreOffice (об'єднані шапки, типізовані дати/числа, повтори колонок), дає той самий результат,
    що й XLSX. Пропускається, якщо soffice недоступний."""

    def test_libreoffice_ods_equals_xlsx(self):
        import subprocess
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            self.skipTest("LibreOffice (soffice) недоступний")
        x = make_legacy_xlsx(self.sub("ods_x"))
        out = self.sub("ods_o")
        prof = "file://" + os.path.join(self.tmp, "lo_profile")
        try:
            subprocess.run([soffice, f"-env:UserInstallation={prof}", "--headless", "--norestore", "--convert-to", "ods",
                            "--outdir", out] + list(x.values()), check=True, timeout=240,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except (subprocess.SubprocessError, OSError) as exc:
            self.skipTest(f"LibreOffice не зміг конвертувати: {exc}")
        o = {k: os.path.join(out, os.path.splitext(os.path.basename(v))[0] + ".ods") for k, v in x.items()}
        self.assertTrue(all(os.path.isfile(p) for p in o.values()))
        sh = readers.load_sheet(o["zalyshky"])
        self.assertEqual((sh.fmt, sh.needs_coercion), ("ods", False))
        self.assertTrue(sh.merged)                                    # об'єднані комірки шапки прочитано
        r0 = run_processing(x, os.path.join(self.tmp, "ods_r0"), overrides=TODAY)
        r1 = run_processing(o, os.path.join(self.tmp, "ods_r1"), overrides=TODAY)
        self.assertEqual(summary_grid(r1["output_path"]), summary_grid(r0["output_path"]))
        self.assertEqual(r1["problems"], r0["problems"])


class LegacyEquivalenceTests(_Tmp):
    """Критерій: той самий набір як XLSX і як CSV у різних «регіональних» стилях і кодуваннях дає ТОЙ САМИЙ результат
    (аркуш «Зведення» цілком, разом із заявками й оплатами)."""

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.x = make_legacy_xlsx(os.path.join(cls.tmp, "x"))
        cls.r0 = run_processing(cls.x, os.path.join(cls.tmp, "o0"), overrides=TODAY)
        cls.g0 = code_cells_to_str(summary_grid(cls.r0["output_path"]))

    def run_csv(self, style, encoding, delimiter, ov=None, bom=False):
        c = legacy_csv_set(self.x, self.sub(f"c_{style}_{encoding}_{ord(delimiter)}"), style, encoding, delimiter, bom)
        r = run_processing(c, os.path.join(self.tmp, f"o_{style}_{encoding}_{ord(delimiter)}"),
                           overrides={**TODAY, **(ov or {})})
        return r, c

    def assertSame(self, r):
        g = code_cells_to_str(summary_grid(r["output_path"]))
        self.assertEqual(len(g), len(self.g0))
        for i, (a, b) in enumerate(zip(self.g0, g), 1):
            self.assertEqual(a, b, f"рядок {i} аркуша «Зведення» відрізняється")

    def test_uk_utf8_semicolon_decimal_comma(self):
        r, _ = self.run_csv("uk", "utf-8", ";")
        self.assertSame(r)
        self.assertEqual(r["problems"].get("ImportFormat"), 4)               # по одному на файл
        self.assertNotIn("ImportAmbiguous", r["problems"])                  # ознаки в даних є (1 234,5 ...)

    def test_uk_with_bom_and_utf16(self):
        r, _ = self.run_csv("uk", "utf-8", ";", bom=True)
        self.assertSame(r)
        r, _ = self.run_csv("uk", "utf-16", ";")
        self.assertSame(r)

    def test_uk_cp1251_and_gb18030_are_reported_as_heuristic(self):
        for enc in ("cp1251", "gb18030"):
            r, _ = self.run_csv("uk", enc, ";")
            self.assertSame(r)
            self.assertEqual(r["problems"].get("ImportEncoding"), 4, enc)

    def test_chinese_style_dates_and_tab_delimiter(self):
        r, _ = self.run_csv("cn", "utf-8", "\t")
        self.assertSame(r)

    def test_english_style_needs_decimal_dot_and_is_flagged_otherwise(self):
        r, _ = self.run_csv("en", "utf-8", ",", {"import": {"decimal": "."}})
        self.assertSame(r)
        # без явного формату «2,500» двозначне: за профілем legacy (десяткова кома) -> інший результат, але НЕ мовчки
        r2, _ = self.run_csv("en", "utf-8", ",")
        self.assertGreaterEqual(r2["problems"].get("ImportAmbiguous", 0), 1)
        self.assertNotEqual(code_cells_to_str(summary_grid(r2["output_path"])), self.g0)

    def test_us_dates_with_explicit_order(self):
        r, _ = self.run_csv("us", "utf-8", ";", {"import": {"date_order": "MDY", "decimal": "."}})
        self.assertSame(r)

    def test_quote_all_does_not_matter(self):
        d = self.sub("quote_all")
        c = {}
        for role in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
            rows = grid_text(self.x[role], "uk", CODE_COLS[role])
            c[role] = write_csv(rows, os.path.join(d, role + ".csv"), "utf-8", ";", quote_all=True)
        r = run_processing(c, os.path.join(self.tmp, "o_quote"), overrides=TODAY)
        self.assertSame(r)

    def test_mixed_formats_per_role(self):
        """Залишки — CSV, списання — XLSX, довідник — JSON, заявки — XLSX: усе разом."""
        d = self.sub("mixed")
        stock = write_csv(grid_text(self.x["zalyshky"], "uk", CODE_COLS["zalyshky"]), os.path.join(d, "s.csv"))
        _p, src = all_problems(self.x)
        items = [{"Внутренний код ТМЦ": r["code"], "Наименование": r["v"].get("name"), "Цена продажная": r["v"].get("price"),
                  "Валюта продажной цены": r["v"].get("currency"), "Дней с последнего прихода": r["v"].get("days_in"),
                  "Дней с последнего движения": r["v"].get("days_move")} for r in src["dovidnyk"]["records"]]
        jp = os.path.join(d, "items.json")
        with open(jp, "w", encoding="utf-8") as fh:
            json.dump(items, fh, ensure_ascii=False)
        # у JSON довідника заголовок — у першому рядку, header_row = 4 -> із оголошенням у settings: header_row 1
        r = run_processing({"zalyshky": stock, "spysano": self.x["spysano"], "dovidnyk": jp, "zayavky": self.x["zayavky"]},
                           os.path.join(self.tmp, "o_mixed"),
                           overrides={**TODAY, "sources": {"dovidnyk": {"header_row": 1}}})
        self.assertSame(r)


# ------------------------------------------------------------------------------------------------ канонічний (рідний) формат
def native_ov(extra=None):
    # 6.0: посередник у нейтральному профілі вимкнено типово; еквівалентність із legacy-результатом перевіряється з тими самими колонками
    return {**TODAY, "input_profile": "foilcast_native", "markup": {"enabled": True, "default_pct": 5.0}, **(extra or {})}


def dataset_of(xlsx_paths):
    src = all_problems(xlsx_paths)[1]
    from foilcast.engine import freshness
    return build.dataset_from_sources(src, freshness.stock_date(src["zalyshky"]))


class NativeEquivalenceTests(_Tmp):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.x = make_legacy_xlsx(os.path.join(cls.tmp, "x"))
        cls.ds = dataset_of(cls.x)
        cls.r0 = run_processing(cls.x, os.path.join(cls.tmp, "o0"), overrides=TODAY)
        cls.g0 = code_cells_to_str(summary_grid(cls.r0["output_path"], from_row=3))
        cls.ov = native_ov({"group_separator": " - ", "group_root": "Материалы - Папір - Фольга"})

    def run_native(self, paths, name, ov=None):
        r = run_processing(paths, os.path.join(self.tmp, "o_" + name), overrides=ov or self.ov)
        return r, code_cells_to_str(summary_grid(r["output_path"], from_row=3))

    def test_dataset_counts_and_as_of(self):
        self.assertEqual(self.ds.counts(), {"items": 3, "stock": 3, "consumption": 3, "orders": 4})
        self.assertEqual(self.ds.as_of.date(), dt.date(2026, 11, 10))
        self.assertEqual(self.ds.stock[0].item_code, "90001")
        self.assertEqual(self.ds.orders[3].parts[2].amount, 500.0)

    def test_native_csv_variants(self):
        for name, kw in (("plain", {}), ("semi_comma", dict(delimiter=";", decimal=",")),
                         ("gb18030_cn_dates", dict(encoding="gb18030", date_format="%Y年%m月%d日")),
                         ("bom", dict(bom=True)), ("tab", dict(delimiter="\t"))):
            paths = export.write_all_csv(self.ds, self.sub("n_" + name), **kw)
            r, g = self.run_native(paths, name)
            self.assertEqual(g, self.g0, name)
            self.assertEqual(r["today_src"].kind, "settings")

    def test_native_json_bundle_one_file_for_all_roles(self):
        jp = export.write_json_bundle(self.ds, os.path.join(self.sub("n_json"), "bundle.json"))
        r, g = self.run_native({k: jp for k in ("zalyshky", "spysano", "dovidnyk", "zayavky")}, "json")
        self.assertEqual(g, self.g0)

    def test_native_json_per_role_files(self):
        d = self.sub("n_json_roles")
        bundle = export.bundle_dict(self.ds)
        paths = {}
        for ent in schema.ENTITIES.values():
            p = os.path.join(d, ent.id + ".json")
            with open(p, "w", encoding="utf-8") as fh:
                json.dump({ent.id: bundle[ent.id]}, fh, ensure_ascii=False)
            paths[ent.role] = p
        r, g = self.run_native(paths, "json_roles")
        self.assertEqual(g, self.g0)

    def test_native_xlsx_workbook_sheets_named_by_entity(self):
        d = self.sub("n_xlsx")
        paths = {}
        for ent in schema.ENTITIES.values():
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = ent.id
            rows = export.entity_rows(self.ds, ent.id)
            names = [f.name for f in ent.fields if any(r.get(f.name) is not None for r in rows) or f.required]
            ws.append(names)
            for r in rows:
                ws.append([r.get(n) for n in names])
            p = os.path.join(d, ent.id + ".xlsx")
            wb.save(p)
            paths[ent.role] = p
        r, g = self.run_native(paths, "xlsx")
        self.assertEqual(g, self.g0)

    def test_as_of_missing_falls_back_with_a_problem(self):
        ds = dataset_of(self.x)
        ds.as_of = None
        for r in ds.stock:
            r.as_of = None
        paths = export.write_all_csv(ds, self.sub("n_noasof"))
        r, _g = self.run_native(paths, "noasof", native_ov({"group_separator": " - ", "zayavky": {"today": ""}}))
        self.assertEqual(r["today_src"].kind, "system")
        self.assertGreaterEqual(r["problems"].get("StaleFiles", 0), 1)

    def test_native_default_decimal_is_dot(self):
        eff = load_effective(None, native_ov())[0]
        self.assertEqual((eff["import"]["default_decimal"], eff["group_separator"], eff["group_root"]), (".", "/", ""))
        eff = load_effective(None, TODAY)[0]
        self.assertEqual((eff["import"]["default_decimal"], eff["group_separator"]), (",", " - "))


class ChineseDataTests(_Tmp):
    """Китайські назви, GBK/GB18030, дати 2026年11月13日, повноширинні числа, одиниці 公斤/吨, роздільник груп «/»."""

    @staticmethod
    def dataset(tonne=False):
        g = "原料/纸/铝箔/采购铝箔/测试"
        items = [records.Item("00123", "铝箔 9微米 1000毫米", g, 6.5, "USD", 40, 4),
                 records.Item("00124", "铝箔 12微米 1100毫米", g, 5.5, "USD", 30, 3),
                 records.Item("A-7", "印刷纸 70克", "原料/纸/印刷纸", 1.2, "USD", None, None)]
        stock = ([records.StockRow("00123", 100, "铝箔 9微米 1000毫米", g, D(2026, 11, 1), D(2026, 10, 1), "公斤", 5, 500,
                                   0, 0, 100, 500, D(2026, 11, 10)),
                  records.StockRow("00124", 2 if tonne else 2000, "铝箔 12微米 1100毫米", g, D(2026, 11, 2), D(2026, 10, 2),
                                   "吨" if tonne else "公斤", 5000 if tonne else 5, 10000, 0, 0,
                                   2 if tonne else 2000, 10000, D(2026, 11, 10)),
                  records.StockRow("A-7", 30, "印刷纸 70克", "原料/纸/印刷纸", D(2026, 11, 3), D(2026, 9, 3), "公斤", 1.2, 36,
                                   0, 0, 30, 36, D(2026, 11, 10))])
        cons = [records.ConsumptionRow("00123", D(2026, 9, 5), 10, "铝箔 9微米 1000毫米", g),
                records.ConsumptionRow("00123", D(2026, 10, 7), 5, "铝箔 9微米 1000毫米", g),
                records.ConsumptionRow("00124", D(2026, 10, 9), 3, "铝箔 12微米 1100毫米", g),
                records.ConsumptionRow("A-7", D(2026, 10, 12), 2, "印刷纸 70克", "原料/纸/印刷纸")]
        return records.Dataset(items=items, stock=stock, consumption=cons, as_of=D(2026, 11, 10))

    def run_cn(self, ds, name, **kw):
        paths = export.write_all_csv(ds, self.sub(name), **kw)
        r = run_processing(paths, os.path.join(self.tmp, "o_" + name), overrides=native_ov())
        return r, paths

    def test_utf8_gbk_gb18030_give_the_same_result_and_keep_chinese_text(self):
        res = {}
        for name, kw in (("u8", dict(encoding="utf-8", date_format="%Y年%m月%d日")),
                         ("u8bom", dict(encoding="utf-8", bom=True)),
                         ("gbk", dict(encoding="gbk", date_format="%Y年%m月%d日")),
                         ("gb18030", dict(encoding="gb18030"))):
            r, paths = self.run_cn(self.dataset(), "cn_" + name, **kw)
            res[name] = summary_grid(r["output_path"], from_row=3)
        base = res["u8"]
        for k, g in res.items():
            self.assertEqual(g, base, f"{k} ≠ utf-8")
        flat = " ".join(str(c) for row in base for c in row if c)
        for word in ("铝箔 9微米 1000毫米", "铝箔 12微米 1100毫米", "印刷纸 70克", "采购铝箔", "测试"):
            self.assertIn(word, flat, word)
        codes = [row[1] for row in base if row[1] not in (None, "", "РАЗОМ")]
        self.assertIn("00123", codes)                                   # початкові нулі збережено

    def test_gbk_is_detected_as_gb18030_and_reported(self):
        _r, paths = self.run_cn(self.dataset(), "cn_det", encoding="gbk")
        sh = readers.load_sheet(paths["zalyshky"])
        self.assertEqual(sh.meta["encoding"], "gb18030")
        self.assertEqual(sh.meta["encoding_method"], "heuristic")

    def test_fullwidth_digits_and_punctuation_are_normalised(self):
        ds = self.dataset()
        paths = export.write_all_csv(ds, self.sub("cn_fw"))
        # заміна цифр і розділювачів у текстових полях на повноширинні
        for role in ("zalyshky", "spysano"):
            with open(paths[role], encoding="utf-8") as fh:
                txt = fh.read()
            lines = txt.split("\r\n")
            head, body = lines[0], lines[1:]
            fw = str.maketrans("0123456789.-", "０１２３４５６７８９．－")
            body = [",".join((c.translate(fw) if c[:1].isdigit() and not c.startswith(("00123", "00124")) else c)
                             for c in ln.split(",")) for ln in body]
            with open(paths[role], "w", encoding="utf-8", newline="") as fh:
                fh.write("\r\n".join([head] + body))
        r = run_processing(paths, os.path.join(self.tmp, "o_cn_fw"), overrides=native_ov())
        r0, _ = self.run_cn(ds, "cn_fw0")
        self.assertEqual(summary_grid(r["output_path"], from_row=3), summary_grid(r0["output_path"], from_row=3))

    def test_group_separator_is_a_profile_setting(self):
        ds = self.dataset()
        for r in ds.items + ds.stock + ds.consumption:
            r.group_path = r.group_path.replace("/", " > ")
        paths = export.write_all_csv(ds, self.sub("cn_sep"))
        r_gt = run_processing(paths, os.path.join(self.tmp, "o_cn_sep"), overrides=native_ov({"group_separator": " > "}))
        r_sl, _ = self.run_cn(self.dataset(), "cn_sep0")

        def unify(grid):          # підпис групи в «Зведенні» містить сам роздільник — зводимо до «/» для порівняння
            return [[c.replace(" > ", "/") if isinstance(c, str) else c for c in row] for row in grid]
        self.assertEqual(unify(summary_grid(r_gt["output_path"], from_row=3)), summary_grid(r_sl["output_path"], from_row=3))
        # а з «неправильним» роздільником уся група — один рівень (без вкладених папок)
        r_bad = run_processing(paths, os.path.join(self.tmp, "o_cn_sep_bad"), overrides=native_ov())
        self.assertNotEqual(summary_grid(r_bad["output_path"], from_row=3), summary_grid(r_sl["output_path"], from_row=3))


# ------------------------------------------------------------------------------------------------ одиниці
class UnitTests(_Tmp):
    def test_tonnes_equal_kilograms_with_explicit_report(self):
        ds_kg, ds_t = ChineseDataTests.dataset(False), ChineseDataTests.dataset(True)
        pk = export.write_all_csv(ds_kg, self.sub("u_kg"))
        pt = export.write_all_csv(ds_t, self.sub("u_t"))
        rk = run_processing(pk, os.path.join(self.tmp, "o_u_kg"), overrides=native_ov())
        rt = run_processing(pt, os.path.join(self.tmp, "o_u_t"), overrides=native_ov())
        self.assertEqual(summary_grid(rk["output_path"], from_row=3), summary_grid(rt["output_path"], from_row=3))
        self.assertEqual(rt["problems"].get("UnitConverted"), 1)
        self.assertNotIn("UnitConverted", rk["problems"])               # 公斤 -> кг — лише синонім, не перетворення
        self.assertNotIn("UnitNotKg", rt["problems"])
        probs, _ = all_problems(pt, native_ov())
        up = [p for p in probs if p.kind == "UnitConverted"][0]
        self.assertIn("吨", up.text)
        self.assertIn("1000", up.text)

    def test_price_is_divided_and_sums_are_kept(self):
        ds = ChineseDataTests.dataset(True)
        paths = export.write_all_csv(ds, self.sub("u_price"))
        src, probs = read_source("zalyshky", paths["zalyshky"], overrides=native_ov())
        rec = [r for r in src["records"] if r["code"] == "00124"][0]["v"]
        self.assertEqual((rec["ost_qty"], rec["ost_price"], rec["ost_sum"], rec["unit"]), (2000, 5.0, 10000, "кг"))
        self.assertEqual((rec["res_qty"], rec["free_qty"]), (0, 2000))

    def test_declared_unit_for_a_file_without_unit_column(self):
        ds = ChineseDataTests.dataset(False)
        for r in ds.consumption:
            r.qty = r.qty / 1000                                       # списання записано в тоннах
        paths = export.write_all_csv(ds, self.sub("u_decl"))
        ov = native_ov({"sources": {"spysano": {"unit_default": "т"}}})
        src, probs = read_source("spysano", paths["spysano"], overrides=ov)
        self.assertEqual([r["v"]["qty"] for r in src["records"]], [10.0, 5.0, 3.0, 2.0])
        self.assertEqual(kinds(probs).get("UnitConverted"), 1)
        self.assertIn("unit_default", [p for p in probs if p.kind == "UnitConverted"][0].text)
        # без оголошення — числа лишаються як є
        src2, _ = read_source("spysano", paths["spysano"], overrides=native_ov())
        self.assertAlmostEqual(src2["records"][0]["v"]["qty"], 0.01)

    def test_unknown_unit_is_not_converted(self):
        ds = ChineseDataTests.dataset(False)
        ds.stock[1].unit = "ton"                                          # коротка/метрична тонна — навмисно невідома
        paths = export.write_all_csv(ds, self.sub("u_unk"))
        src, probs = read_source("zalyshky", paths["zalyshky"], overrides=native_ov())
        self.assertEqual([r["v"]["ost_qty"] for r in src["records"]][1], 2000)
        self.assertNotIn("UnitConverted", kinds(probs))
        unk = [p for p in probs if p.kind == "UnitUnknown"]
        self.assertEqual(len(unk), 1)                                       # невідома одиниця — окреме попередження
        self.assertIn("«ton»", unk[0].text)
        self.assertIn("без перерахунку", unk[0].text)

    def test_invalid_declared_unit_is_reported_even_for_excel(self):
        d = self.sub("u_baddecl")
        x = make_legacy_xlsx(d)
        _src, probs = read_source("spysano", x["spysano"], overrides={"sources": {"spysano": {"unit_default": "пуд"}}})
        unk = [p for p in probs if p.kind == "UnitUnknown"]
        self.assertEqual(len(unk), 1)
        self.assertIn("unit_default", unk[0].text)

    def test_conversion_can_be_switched_off(self):
        ds = ChineseDataTests.dataset(True)
        paths = export.write_all_csv(ds, self.sub("u_off"))
        src, probs = read_source("zalyshky", paths["zalyshky"], overrides=native_ov({"import": {"convert_units": False}}))
        rec = [r for r in src["records"] if r["code"] == "00124"][0]["v"]
        self.assertEqual((rec["ost_qty"], rec["unit"]), (2, "吨"))
        self.assertNotIn("UnitConverted", kinds(probs))

    def test_unit_synonyms_are_unified(self):
        ds = ChineseDataTests.dataset(False)
        ds.stock[0].unit = "KG"
        ds.stock[1].unit = "千克"
        paths = export.write_all_csv(ds, self.sub("u_syn"))
        src, probs = read_source("zalyshky", paths["zalyshky"], overrides=native_ov())
        self.assertEqual({r["v"]["unit"] for r in src["records"]}, {"кг"})
        self.assertNotIn("UnitConverted", kinds(probs))
        self.assertNotIn("UnitUnknown", kinds(probs))

    def test_mixed_units_for_one_code_are_summed_in_kg(self):
        ds = ChineseDataTests.dataset(False)
        extra = records.StockRow("00123", 1, "铝箔 9微米 1000毫米", ds.stock[0].group_path, D(2026, 11, 4), D(2026, 10, 4),
                                 "吨", 5000, 5000, 0, 0, 1, 5000, D(2026, 11, 10))
        ds.stock.append(extra)
        paths = export.write_all_csv(ds, self.sub("u_mixed"))
        r = run_processing(paths, os.path.join(self.tmp, "o_u_mixed"), overrides=native_ov())
        self.assertNotIn("UnitConflict", r["problems"])
        ws = openpyxl.load_workbook(r["output_path"])["Зведення"]
        vals = [[c.value for c in row] for row in ws.iter_rows(min_row=3)]
        row = [x for x in vals if x[1] == "00123"][0]
        self.assertIn(1100, row)                                           # 100 кг + 1 т = 1100 кг
        self.assertEqual(r["problems"].get("MultiRowSummed"), 1)

    def test_xlsx_with_tonnes_is_converted_too(self):
        d = self.sub("u_xlsx")
        x = make_legacy_xlsx(d)
        wb = openpyxl.load_workbook(x["zalyshky"])
        ws = wb.active
        ws["F3"] = "т"
        ws["G3"], ws["H3"], ws["I3"] = 0.1, 5000, 500
        wb.save(x["zalyshky"])
        src, probs = read_source("zalyshky", x["zalyshky"])
        rec = src["records"][0]["v"]
        self.assertEqual((rec["ost_qty"], rec["ost_price"], rec["unit"]), (100.0, 5.0, "кг"))
        self.assertEqual(kinds(probs).get("UnitConverted"), 1)

    def test_orders_in_tonnes(self):
        d = self.sub("u_orders")
        x = make_legacy_xlsx(d)
        wb = openpyxl.load_workbook(x["zayavky"])
        ws = wb.active
        ws.cell(2, 18, "Од. виміру")
        for r in range(3, 7):
            ws.cell(r, 18, "т")
            ws.cell(r, 4, ws.cell(r, 4).value / 1000)
            if ws.cell(r, 13).value:
                ws.cell(r, 13, ws.cell(r, 13).value / 1000)
        wb.save(x["zayavky"])
        r0 = run_processing(make_legacy_xlsx(self.sub("u_orders0")), os.path.join(self.tmp, "o_uo0"), overrides=TODAY)
        r1 = run_processing(x, os.path.join(self.tmp, "o_uo1"), overrides=TODAY)
        self.assertEqual(summary_grid(r1["output_path"]), summary_grid(r0["output_path"]))
        self.assertEqual(r1["problems"].get("UnitConverted"), 1)


# ------------------------------------------------------------------------------------------------ коди й початкові нулі
class CodeTests(_Tmp):
    def set_up_files(self, name, stock_codes, cons_codes, item_codes):
        d = self.sub(name)
        g = "Група/Тест"
        items = [records.Item(c, f"Позиція {c}", g, 1.0, "USD") for c in item_codes]
        stock = [records.StockRow(c, 10, f"Позиція {c}", g, D(2026, 11, 1), D(2026, 10, 1), "кг", 1, 10, 0, 0, 10, 10,
                                  D(2026, 11, 10)) for c in stock_codes]
        cons = [records.ConsumptionRow(c, D(2026, 10, 5), 3, f"Позиція {c}", g) for c in cons_codes]
        ds = records.Dataset(items=items, stock=stock, consumption=cons, as_of=D(2026, 11, 10))
        return export.write_all_csv(ds, d)

    def run_set(self, paths):
        r = run_processing(paths, os.path.join(self.tmp, "o_" + os.path.basename(os.path.dirname(paths["zalyshky"]))),
                           overrides=native_ov())
        rows = [[c.value for c in row] for row in openpyxl.load_workbook(r["output_path"])["Зведення"].iter_rows(min_row=3)]
        return r, rows

    def test_leading_zeros_are_kept_and_matched_across_files(self):
        codes = ["007", "0012", "A-5"]
        paths = self.set_up_files("z_keep", codes, codes, codes)
        r, rows = self.run_set(paths)
        shown = [x[1] for x in rows if x[1] and x[1] != "РАЗОМ"]
        self.assertEqual(sorted(map(str, shown)), sorted(codes))
        self.assertTrue(all(isinstance(v, str) for v in shown))
        for x in rows:
            if x[1] == "007":
                self.assertIn(10, x)                                      # залишок і списання зійшлися за кодом «007»
        self.assertNotIn("NotInDovidnyk", r["problems"])
        self.assertNotIn("ImportCodeVariants", r["problems"])

    def test_zero_padded_vs_plain_code_is_reported_not_merged(self):
        paths = self.set_up_files("z_var", ["7"], ["007"], ["7"])
        probs, _src = all_problems(paths, native_ov())
        k = kinds(probs)
        self.assertEqual(k.get("ImportCodeVariants"), 1)
        txt = [p.text for p in probs if p.kind == "ImportCodeVariants"][0]
        self.assertIn("«007»", txt)
        self.assertIn("РІЗНИМИ", txt)
        r, rows = self.run_set(paths)
        self.assertEqual(sorted(x[1] for x in rows if x[1] and x[1] != "РАЗОМ"), ["007", "7"])      # дві позиції

    def test_float_artifact_codes_are_repaired_and_reported(self):
        paths = self.set_up_files("z_art", ["90001"], ["90001"], ["90001"])
        with open(paths["spysano"], encoding="utf-8") as fh:
            txt = fh.read().replace("90001", "90001.0")
        with open(paths["spysano"], "w", encoding="utf-8", newline="") as fh:
            fh.write(txt)
        src, probs = read_source("spysano", paths["spysano"], overrides=native_ov())
        self.assertEqual(src["records"][0]["code"], "90001")
        self.assertEqual(kinds(probs).get("ImportCode"), 1)
        r, rows = self.run_set(paths)
        self.assertEqual(len([x for x in rows if x[1] == "90001"]), 1)    # залишок і списання — одна позиція

    def test_scientific_code_is_critical(self):
        paths = self.set_up_files("z_sci", ["90001"], ["90001"], ["90001"])
        with open(paths["zalyshky"], encoding="utf-8") as fh:
            txt = fh.read().replace("90001", "1.23457E+14")
        with open(paths["zalyshky"], "w", encoding="utf-8", newline="") as fh:
            fh.write(txt)
        _src, probs = read_source("zalyshky", paths["zalyshky"], overrides=native_ov())
        self.assertEqual(kinds(probs).get("ImportCodeScientific"), 1)
        from foilcast.engine import problem_info
        self.assertEqual(problem_info.level("ImportCodeScientific"), 1)

    def test_numeric_xlsx_code_matches_text_csv_code(self):
        d = self.sub("z_mix")
        x = make_legacy_xlsx(d)                                          # коди-числа в XLSX
        stock_csv = write_csv(grid_text(x["zalyshky"], "uk", CODE_COLS["zalyshky"]), os.path.join(d, "s.csv"))
        r0 = run_processing(x, os.path.join(self.tmp, "o_zm0"), overrides=TODAY)
        r1 = run_processing({**x, "zalyshky": stock_csv}, os.path.join(self.tmp, "o_zm1"), overrides=TODAY)
        self.assertEqual(code_cells_to_str(summary_grid(r1["output_path"])), code_cells_to_str(summary_grid(r0["output_path"])))
        self.assertNotIn("NotInDovidnyk", r1["problems"])

    def test_text_codes_in_xlsx_are_not_changed(self):
        d = self.sub("z_xlsx_text")
        x = make_legacy_xlsx(d)
        wb = openpyxl.load_workbook(x["dovidnyk"])
        ws = wb.active
        ws["A5"].value = "00090001"
        wb.save(x["dovidnyk"])
        src, _ = read_source("dovidnyk", x["dovidnyk"])
        self.assertEqual(src["records"][0]["code"], "00090001")


# ------------------------------------------------------------------------------------------------ двозначність і помилки значень
class AmbiguityTests(_Tmp):
    def stock_file(self, name, qty_cells, dates=("01.11.2026",), delimiter=";"):
        d = self.sub(name)
        rows = [["item_code", "qty", "unit_price", "amount", "last_move_date", "as_of"]]
        for i, q in enumerate(qty_cells):
            rows.append([f"9000{i}", q, "5", "", dates[i % len(dates)], "2026-11-10"])
        return write_csv(rows, os.path.join(d, "stock.csv"), "utf-8", delimiter)

    def qtys(self, src):
        return [r["v"]["ost_qty"] for r in src["records"]]

    def test_ambiguous_thousands_follow_profile_default_and_are_flagged(self):
        p = self.stock_file("a1", ["1,234", "2,345"])
        src, probs = read_source("zalyshky", p, overrides=native_ov())                # native: default «.»
        self.assertEqual(self.qtys(src), [1234, 2345])
        self.assertEqual(kinds(probs).get("ImportAmbiguous"), 1)
        src, probs = read_source("zalyshky", p, overrides={"input_profile": "foilcast_native",
                                                            "import": {"default_decimal": ","}})
        self.assertEqual(self.qtys(src), [1.234, 2.345])
        self.assertEqual(kinds(probs).get("ImportAmbiguous"), 1)

    def test_explicit_decimal_is_not_flagged(self):
        p = self.stock_file("a2", ["1,234", "2,345"])
        src, probs = read_source("zalyshky", p, overrides=native_ov({"import": {"decimal": ","}}))
        self.assertEqual(self.qtys(src), [1.234, 2.345])
        self.assertNotIn("ImportAmbiguous", kinds(probs))

    def test_evidence_in_the_column_decides(self):
        p = self.stock_file("a3", ["1,234", "2,5", "10,25"])                      # «2,5» і «10,25» — десяткова кома
        src, probs = read_source("zalyshky", p, overrides=native_ov())
        self.assertEqual(self.qtys(src), [1.234, 2.5, 10.25])
        self.assertNotIn("ImportAmbiguous", kinds(probs))
        p = self.stock_file("a3b", ["1,234", "2,500.5", "3"])                     # «2,500.5» — десяткова крапка
        src, _ = read_source("zalyshky", p, overrides={"input_profile": "foilcast_native", "import": {"default_decimal": ","}})
        self.assertEqual(self.qtys(src), [1234, 2500.5, 3])

    def test_conflicting_evidence_is_flagged(self):
        p = self.stock_file("a4", ["1,5", "2.5", "3.5"])
        src, probs = read_source("zalyshky", p, overrides=native_ov())
        self.assertEqual(self.qtys(src), [1.5, 2.5, 3.5])                         # більшість — крапка; «1,5» суперечить
        amb = [x for x in probs if x.kind == "ImportAmbiguous"]
        self.assertEqual(len(amb), 1)
        self.assertIn("суперечать", amb[0].text)

    def test_date_order(self):
        p = self.stock_file("a5", ["1", "2"], dates=("05/06/2026", "06/05/2026"))
        src, probs = read_source("zalyshky", p, overrides=native_ov())
        self.assertEqual([r["v"]["date_move"].date() for r in src["records"]], [dt.date(2026, 6, 5), dt.date(2026, 5, 6)])
        self.assertEqual(kinds(probs).get("ImportAmbiguous"), 1)
        src, probs = read_source("zalyshky", p, overrides=native_ov({"import": {"date_order": "MDY"}}))
        self.assertEqual([r["v"]["date_move"].date() for r in src["records"]], [dt.date(2026, 5, 6), dt.date(2026, 6, 5)])
        self.assertNotIn("ImportAmbiguous", kinds(probs))
        p = self.stock_file("a5b", ["1", "2"], dates=("13/06/2026", "05/06/2026"))      # 13 > 12 -> DMY за ознакою
        src, probs = read_source("zalyshky", p, overrides=native_ov())
        self.assertEqual([r["v"]["date_move"].date() for r in src["records"]], [dt.date(2026, 6, 13), dt.date(2026, 6, 5)])
        self.assertNotIn("ImportAmbiguous", kinds(probs))

    def test_unparsable_values_are_reported_and_not_silently_zero(self):
        p = self.stock_file("a6", ["12", "abc", "1.2.3", "7"], dates=("01.11.2026", "31.02.2026", "x", "01.11.2026"))
        src, probs = read_source("zalyshky", p, overrides=native_ov())
        self.assertEqual(self.qtys(src), [12, "abc", "1.2.3", 7])                      # лишилися текстом
        bad = [x for x in probs if x.kind == "ImportBadValues"]
        self.assertEqual(len(bad), 2)
        self.assertTrue(any("«qty»" in x.text and "2" in x.text for x in bad))
        for x in bad:
            self.assertIsNotNone(x.row)
        r = run_processing({"zalyshky": p, "spysano": self.consumption(), "dovidnyk": self.items()},
                           os.path.join(self.tmp, "o_bad"), overrides=native_ov())
        self.assertGreaterEqual(r["problems"].get("ImportBadValues", 0), 2)
        self.assertGreaterEqual(r["problems"].get("NotNumber", 0), 1)                  # engine теж не мовчить

    def consumption(self):
        d = self.sub("a_cons")
        rows = [["item_code", "date", "qty"], ["90000", "2026-10-05", "3"]]
        return write_csv(rows, os.path.join(d, "c.csv"), "utf-8", ",")

    def items(self):
        d = self.sub("a_items")
        rows = [["item_code", "name"], ["90000", "A"], ["90001", "B"], ["90002", "C"], ["90003", "D"]]
        return write_csv(rows, os.path.join(d, "i.csv"), "utf-8", ",")

    def test_flag_column(self):
        rows = [["item_code", "request_date", "qty_planned", "total_amount", "arrived"],
                ["90000", "2026-10-01", "100", "500", "false"], ["90001", "2026-10-01", "100", "500", "✔"],
                ["90002", "2026-10-01", "100", "500", "0"], ["90003", "2026-10-01", "100", "500", ""]]
        p = write_csv(rows, os.path.join(self.sub("a_flag"), "o.csv"), "utf-8", ",")
        src, _ = read_source("zayavky", p, overrides=native_ov())
        self.assertEqual([r["v"]["arrived"] for r in src["records"]], [None, "✔", None, None])


# ------------------------------------------------------------------------------------------------ перевірки імпорту (валідація)
class ValidationTests(unittest.TestCase):
    def ds(self):
        g = "Група/Тест"
        return records.Dataset(
            items=[records.Item("1", "Фольга 9 AL", g, 5.0, "USD", row=2), records.Item("2", "Фольга 12 AL", g, 5.5, "USD", row=3)],
            stock=[records.StockRow("1", 100, "Фольга 9 AL", g, None, None, "кг", 5, 500, row=2),
                   records.StockRow("2", 50, "Фольга 12 AL", g, None, None, "кг", 4, 200, row=3)],
            consumption=[records.ConsumptionRow("1", D(2026, 9, 5), 10, row=2), records.ConsumptionRow("1", D(2026, 10, 5), 5, row=3)],
            as_of=D(2026, 11, 10))

    def kinds(self, ds, **kw):
        out = {}
        for f in validate.check_dataset(ds, kw.pop("sep", "/"), kw.pop("report_date", dt.date(2026, 11, 13)), **kw):
            out.setdefault(f.kind, []).append(f)
        return out

    def test_clean_dataset_has_no_findings(self):
        self.assertEqual(self.kinds(self.ds()), {})

    def test_duplicate_consumption_and_stock_rows(self):
        ds = self.ds()
        ds.consumption.append(records.ConsumptionRow("1", D(2026, 9, 5), 10, row=4))
        ds.stock.append(records.StockRow("1", 100, "Фольга 9 AL", "Група/Тест", None, None, "кг", 5, 500, row=4))
        k = self.kinds(ds)
        self.assertEqual(len(k["ImportDuplicateRows"]), 2)
        txt = " ".join(f.text for f in k["ImportDuplicateRows"])
        self.assertIn("рядок 4 = рядок 2", txt)
        self.assertIn("завищено", txt)

    def test_group_spelling(self):
        ds = self.ds()
        ds.stock[1].group_path = "група / тест"
        k = self.kinds(ds)
        self.assertEqual(len(k["ImportGroupSpelling"]), 1)
        self.assertIn("окремі папки", k["ImportGroupSpelling"][0].text)

    def test_code_variants_and_similar_names(self):
        ds = self.ds()
        ds.consumption.append(records.ConsumptionRow("001", D(2026, 10, 6), 1, row=9))
        ds.items.append(records.Item("3", "фольга  9 al", "Група/Тест", row=4))
        k = self.kinds(ds)
        self.assertIn("ImportCodeVariants", k)
        self.assertIn("ImportSimilarNames", k)

    def test_amount_mismatch_has_tolerance(self):
        ds = self.ds()
        ds.stock[0].amount = 505                          # 1 % — у допуску
        self.assertNotIn("ImportAmountMismatch", self.kinds(ds))
        ds.stock[0].amount = 700
        k = self.kinds(ds)
        self.assertEqual(len(k["ImportAmountMismatch"]), 1)
        self.assertIn("100 × 5 = 500", k["ImportAmountMismatch"][0].text)

    def test_suspicious_values(self):
        ds = self.ds()
        ds.stock[0].qty = -5
        ds.stock[1].qty = 0
        ds.stock[1].amount = 200
        ds.consumption.append(records.ConsumptionRow("1", D(2026, 12, 25), 1, row=7))     # після дати звіту
        ds.consumption.append(records.ConsumptionRow("1", D(1899, 12, 30), 1, row=8))
        k = self.kinds(ds)
        txt = " ".join(f.text for f in k["ImportSuspicious"])
        for frag in ("від'ємна", "нульова кількість", "пізніше за дату звіту", "до 1990"):
            self.assertIn(frag, txt)

    def test_validation_runs_in_the_pipeline_and_can_be_disabled(self):
        tmp = tempfile.mkdtemp()
        try:
            ds = self.ds()
            ds.consumption.append(records.ConsumptionRow("1", D(2026, 9, 5), 10, row=4))
            paths = export.write_all_csv(ds, tmp)
            ov = native_ov()
            r = run_processing(paths, os.path.join(tmp, "o"), overrides=ov)
            self.assertEqual(r["problems"].get("ImportDuplicateRows"), 1)
            r = run_processing(paths, os.path.join(tmp, "o2"), overrides={**ov, "import": {"validate": False}})
            self.assertNotIn("ImportDuplicateRows", r["problems"])
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_clean_legacy_set_triggers_no_validation_findings(self):
        tmp = tempfile.mkdtemp()
        try:
            x = make_legacy_xlsx(tmp)
            r = run_processing(x, os.path.join(tmp, "o"), overrides=TODAY)
            self.assertEqual([k for k in r["problems"] if k.startswith("Import") or k == "UnitConverted"], [])
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


# ------------------------------------------------------------------------------------------------ профілі, схема, виявлення, CLI
class SchemaAndProfileTests(unittest.TestCase):
    def test_native_profile_file_matches_schema_and_validates(self):
        import importlib.util
        spec = importlib.util.spec_from_file_location("gen_native", os.path.join(ROOT, "tools", "gen_native_profile.py"))
        gen = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(gen)
        with open(gen.PATH, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), gen.render(),
                             "foilcast_native.json не збігається зі схемою: python tools/gen_native_profile.py")
        d = profile.load(schema.NATIVE_PROFILE_ID)
        self.assertEqual(profile.validate(d, schema.NATIVE_PROFILE_ID), [])

    def test_schema_doc_matches_schema(self):
        import importlib.util
        spec = importlib.util.spec_from_file_location("gen_doc", os.path.join(ROOT, "tools", "gen_schema_doc.py"))
        gen = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(gen)
        with open(gen.PATH, encoding="utf-8") as fh:
            self.assertEqual(fh.read(), gen.render(), "docs/SCHEMA.md застарів: python tools/gen_schema_doc.py")

    def test_schema_and_records_are_in_sync(self):
        self.assertEqual(records.check_schema_matches_records(), [])
        for ent in schema.ENTITIES.values():
            names = [f.name for f in ent.fields]
            self.assertEqual(len(names), len(set(names)), ent.id)
            self.assertTrue(any(f.required and f.type == "code" for f in ent.fields))

    def test_every_profile_field_has_a_type(self):
        for pid in profile.available():
            if pid.startswith("test_"):
                continue
            for role, cfg in profile.load(pid)["sources"].items():
                missing = [f for f in cfg["fields"] if f not in schema.field_types(role)]
                self.assertEqual(missing, [], f"{pid}.{role}: поля без типу в схемі")

    def test_find_entity_synonyms(self):
        for k, e in (("stock", "stock"), ("Залишки", None), ("ZALYSHKY", "stock"), ("write-offs", "consumption"),
                     (" Orders ", "orders"), ("catalog", "items")):
            self.assertEqual(schema.find_entity(k), e, k)

    def test_hierarchy_formats_and_units_validation(self):
        d = json.loads(json.dumps(profile.load()))
        d["hierarchy"] = {"separator": "  "}
        d["formats"] = {"decimal": "x"}
        d["aliases"]["units"]["units"]["t"]["factor"] = 0
        d["aliases"]["units"]["base"] = "nope"
        errs = " | ".join(profile.validate(d, d["id"]))
        for frag in ("separator", "formats.decimal", "factor", "base"):
            self.assertIn(frag, errs)

    def test_merged_units_and_currency_aliases(self):
        m = profile.merged_aliases()
        self.assertIn("吨", m["units"]["units"]["t"]["names"])
        self.assertIn("CNY", m["currency"])
        self.assertEqual(terms.parse_currency("人民币"), "CNY")
        self.assertEqual(terms.parse_currency("¥"), "¥")                   # неоднозначний (JPY/CNY): не вгадуємо


class DetectAndCliTests(_Tmp):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.x = make_legacy_xlsx(os.path.join(cls.tmp, "x"))

    def test_detect_role_for_csv_in_both_profiles(self):
        from foilcast.engine import detect
        c = legacy_csv_set(self.x, self.sub("d_legacy"))
        eff = load_effective()[0]
        for role in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
            self.assertEqual(detect.detect_role(c[role], eff)[0], role, role)
        ds = dataset_of(self.x)
        paths = export.write_all_csv(ds, self.sub("d_native"))
        eff = load_effective(None, native_ov())[0]
        for role in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
            self.assertEqual(detect.detect_role(paths[role], eff)[0], role, role)
        role, why = detect.detect_role(paths["zalyshky"], load_effective()[0])
        self.assertIsNone(role)
        self.assertIn("foilcast_native", why)

    def test_detect_json_bundle_is_not_guessed(self):
        from foilcast.engine import detect
        jp = export.write_json_bundle(dataset_of(self.x), os.path.join(self.sub("d_json"), "b.json"))
        role, why = detect.detect_role(jp, load_effective(None, native_ov())[0])
        self.assertIsNone(role)
        self.assertIn("не прочитано", why)

    def test_autofind_sees_csv_but_not_txt(self):
        from foilcast.engine import autofind
        d = self.sub("d_auto")
        c = legacy_csv_set(self.x, d)
        with open(os.path.join(d, "README.txt"), "w", encoding="utf-8") as fh:
            fh.write("not data")
        found = autofind.find_latest(d)
        self.assertEqual(sorted(found["roles"]), ["dovidnyk", "spysano", "zalyshky", "zayavky"])
        self.assertFalse([s for s in found["skipped"] if s[0].endswith("README.txt")])

    def test_cli_inspect(self):
        import contextlib
        from foilcast import cli
        d = self.sub("cli_inspect")
        p = write_bytes(os.path.join(d, "t.xls"), HTML_TABLE.format(cs="utf-8").encode())
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            rc = cli.main(["--inspect", p])
        out = buf.getvalue()
        self.assertEqual(rc, 0)
        self.assertIn("Формат за вмістом: html", out)
        self.assertEqual(out.count("очікує"), 1)                          # розбіжність показано один раз
        self.assertIn("Остаток на 10.11.2026", out)
        err = io.StringIO()
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(err):
            rc = cli.main(["--inspect", write_bytes(os.path.join(d, "b.csv"), bytes(range(256)) * 20)])
        self.assertEqual(rc, 1)
        self.assertIn("ПОМИЛКА", err.getvalue())

    def test_cli_options(self):
        from foilcast import cli
        paths = export.write_all_csv(dataset_of(self.x), self.sub("cli"), encoding="gb18030", delimiter=";", decimal=",")
        out = os.path.join(self.tmp, "o_cli")
        rc = cli.main(["--zalyshky", paths["zalyshky"], "--spysano", paths["spysano"], "--dovidnyk", paths["dovidnyk"],
                       "--zayavky", paths["zayavky"], "--out", out, "--today", "2026-11-13",
                       "--input-profile", "foilcast_native", "--encoding", "gb18030", "--delimiter", ";", "--decimal", ","])
        self.assertEqual(rc, 0)
        with self.assertRaises(SystemExit):
            cli.main(["--zalyshky", "a", "--spysano", "b", "--dovidnyk", "c", "--unit-default", "oops"])
        with self.assertRaises(SystemExit):
            cli.main(["--zalyshky", "a", "--spysano", "b", "--dovidnyk", "c", "--decimal", "x"])
        rc = cli.main(["--zalyshky", paths["zalyshky"], "--spysano", paths["spysano"], "--dovidnyk", paths["dovidnyk"],
                       "--out", out, "--input-profile", "foilcast_native", "--encoding", "ascii"])
        self.assertEqual(rc, 1)                                              # кодування не підходить -> зрозуміла помилка


class ErrorTests(_Tmp):
    def test_clear_errors(self):
        d = self.sub("err")
        garbage = os.path.join(d, "g.csv")
        with open(garbage, "wb") as fh:
            fh.write(bytes(range(256)) * 20)
        with self.assertRaises(processor.ProcessingError):
            read_source("zalyshky", garbage, overrides=native_ov())
        header_only = os.path.join(d, "h.csv")
        with open(header_only, "w", encoding="utf-8") as fh:
            fh.write("item_code,qty\n")
        src, _ = read_source("zalyshky", header_only, overrides=native_ov())
        self.assertEqual(src["records"], [])
        wrong = os.path.join(d, "w.csv")
        with open(wrong, "w", encoding="utf-8") as fh:
            fh.write("a,b\n1,2\n")
        with self.assertRaises(processor.ProcessingError) as cm:
            read_source("zalyshky", wrong, overrides=native_ov())
        self.assertIn("item_code", str(cm.exception))
        with self.assertRaises(processor.ProcessingError) as cm:
            read_source("zalyshky", os.path.join(d, "none.csv"), overrides=native_ov())
        self.assertIn("не знайдено", str(cm.exception))
        with self.assertRaises(ValueError):
            readers.load_sheet(os.path.join(d, "x.docx"))

    def test_json_bundle_without_sheet_for_legacy_role_explains(self):
        jp = export.write_json_bundle(dataset_of(make_legacy_xlsx(self.sub("err_x"))), os.path.join(self.sub("err_j"), "b.json"))
        with self.assertRaises(processor.ProcessingError) as cm:
            read_source("zalyshky", jp)                                    # legacy-профіль: аркуш не вказано
        self.assertIn("кілька таблиць", str(cm.exception))

    def test_size_limit(self):
        old = textfile.FILE_LIMIT_BYTES
        textfile.FILE_LIMIT_BYTES = 10
        try:
            with self.assertRaises(ValueError) as cm:
                textfile.decode_bytes(b"x" * 20)
            self.assertIn("завеликий", str(cm.exception))
        finally:
            textfile.FILE_LIMIT_BYTES = old

    def test_problem_kinds_are_registered(self):
        from foilcast.engine import problem_info
        for k in ("ImportFormat", "ImportEncoding", "ImportBadValues", "ImportAmbiguous", "ImportCode", "ImportCodeScientific",
                  "UnitConverted", "ImportCodeVariants", "ImportGroupSpelling", "ImportSimilarNames", "ImportDuplicateRows",
                  "ImportAmountMismatch", "ImportSuspicious", "ImportExampleData"):
            self.assertIn(k, processor.PROBLEM_TITLES, k)
            self.assertIn(k, problem_info.INFO, k)


class ModelTests(unittest.TestCase):
    def test_order_parts_and_dict_roundtrip(self):
        o = records.Order("1", adv1_amount=100, adv1_paid_date=D(2026, 1, 1), adv2_amount=300, rest_amount=100,
                          share1_pct=20, share2_pct=60, share3_pct=20)
        self.assertEqual([p.kind for p in o.parts], ["adv1", "adv2", "rest"])
        self.assertTrue(o.parts[0].paid and not o.parts[1].paid)
        rec, extra = records.record_from_dict("stock", {"item_code": "1", "qty": 5, "bogus": 1}, row=7)
        self.assertEqual((rec.item_code, rec.qty, rec.row, extra), ("1", 5, 7, ["bogus"]))

    def test_export_roundtrip_through_readers(self):
        ds = ChineseDataTests.dataset(True)
        txt = export.csv_text(ds, "stock", ";", ",")
        self.assertIn("item_code;name", txt.split("\r\n")[0])
        self.assertIn("2026-11-10", txt)
        b = export.bundle_dict(ds)
        self.assertEqual(b["as_of"], "2026-11-10")
        self.assertEqual(b["stock"][1]["unit"], "吨")
        self.assertNotIn("orders", b)



# ================================================================================================ формат за вмістом (sniff)
def write_bytes(path, data):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "wb") as fh:
        fh.write(data)
    return path


HTML_TABLE = ('<html><head><meta charset="{cs}"></head><body><table border=1><caption>Залишки</caption>'
              '<tr><th rowspan="2">Внутренний код ТМЦ</th><th colspan="2">Остаток на 10.11.2026</th></tr>'
              '<tr><th>Кол-во</th><th>Цена</th></tr>'
              '<tr><td>007</td><td>1 234,5</td><td>5,25</td></tr>'
              '<tr><td>A&amp;B</td><td>2<br>000</td><td></td></tr></table>'
              '<table><tr><td>x</td></tr></table></body></html>')

XML2003 = ('<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" '
           'xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="Дані"><Table>'
           '<Row><Cell ss:MergeAcross="1"><Data ss:Type="String">Шапка</Data></Cell><Cell ss:Index="4"><Data ss:Type="String">k</Data></Cell></Row>'
           '<Row ss:Index="3"><Cell><Data ss:Type="Number">1500</Data></Cell><Cell><Data ss:Type="Number">2.5</Data></Cell>'
           '<Cell><Data ss:Type="DateTime">2026-11-13T00:00:00.000</Data></Cell><Cell><Data ss:Type="Boolean">1</Data></Cell></Row>'
           '</Table></Worksheet><Worksheet ss:Name="Інший"><Table><Row><Cell><Data ss:Type="String">z</Data></Cell></Row></Table></Worksheet></Workbook>')


class SniffTests(_Tmp):
    def kind(self, name, data):
        from foilcast.importers import sniff
        return sniff.sniff(write_bytes(os.path.join(self.sub("sn"), name), data))

    def test_kinds(self):
        from foilcast.importers import sniff
        x = make_legacy_xlsx(self.sub("sn_x"))
        self.assertEqual(sniff.sniff(x["zalyshky"]), "xlsx")
        self.assertEqual(self.kind("a.csv", "a;b\n1;2\n".encode()), "text")
        self.assertEqual(self.kind("a.csv", "\ufeffa;b\n".encode("utf-8")), "text")
        self.assertEqual(self.kind("a.csv", "a;b\n".encode("utf-16")), "text")
        self.assertEqual(self.kind("a.csv", "a;b\n".encode("utf-16-le")), "text")         # без BOM
        for enc in ("utf-16", "utf-32"):                                                   # кирилиця/ієрогліфи + BOM
            self.assertEqual(self.kind("c.csv", "Внутренний код;原料;铝箔\n90001;1;2\n".encode(enc)), "text", enc)
        self.assertEqual(self.kind("c.csv", "Внутренний код;Кол-во\n".encode("utf-16")), "text")
        self.assertEqual(self.kind("a.xls", "<html><table><tr><td>1</td></tr></table></html>".encode()), "html")
        self.assertEqual(self.kind("a.xls", "<!DOCTYPE html><body><TABLE>".encode()), "html")
        self.assertEqual(self.kind("a.xls", XML2003.encode()), "xml2003")
        self.assertEqual(self.kind("a.xml", b'<?xml version="1.0"?><root/>'), "xml_other")
        self.assertEqual(self.kind("a.xls", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 600), "xls")
        self.assertEqual(self.kind("a.csv", bytes(range(256)) * 20), "binary")
        self.assertEqual(self.kind("a.csv", b""), "empty")
        self.assertEqual(self.kind("a.csv", "原料;铝箔\n".encode("gb18030")), "text")
        self.assertEqual(self.kind("a.csv", "Назва;Кількість\n".encode("cp1251")), "text")

    def test_zip_other_and_ods(self):
        d = self.sub("sn_zip")
        p = os.path.join(d, "o.zip")
        with zipfile.ZipFile(p, "w") as z:
            z.writestr("readme.txt", "x")
        from foilcast.importers import sniff
        self.assertEqual(sniff.sniff(p), "zip_other")
        ods = build_ods(os.path.join(d, "a.ods"), {"S": "<table:table-row>" + ods_cell("a") + "</table:table-row>"})
        self.assertEqual(sniff.sniff(ods), "ods")

    def test_extension_is_only_a_hint(self):
        x = make_legacy_xlsx(self.sub("sn_mis"))
        csv_uk = legacy_csv_set(x, self.sub("sn_mis_c"))
        cases = {"zalyshky_as_xls_csv.xls": csv_uk["zalyshky"], "zalyshky_as_csv.csv": x["zalyshky"],
                 "zalyshky_as_txt.txt": x["zalyshky"], "zalyshky_as_xlsm.xlsm": csv_uk["zalyshky"]}
        base = readers.load_sheet(x["zalyshky"]).rows
        for name, src in cases.items():
            dst = os.path.join(self.sub("sn_mis_o"), name)
            shutil.copy(src, dst)
            sh = readers.load_sheet(dst)
            self.assertIn("format_by_content", sh.meta["flags"], name)
            self.assertIn("очікує", sh.meta["format_note"])
            self.assertEqual(len(sh.rows), len(base), name)
        # збіг розширення й вмісту — без прапора
        self.assertNotIn("flags", readers.load_sheet(x["zalyshky"]).meta)
        self.assertNotIn("format_by_content", readers.load_sheet(csv_uk["zalyshky"]).meta.get("flags", []))

    def test_unusable_content_gives_clear_errors(self):
        d = self.sub("sn_bad")
        cases = {"b.csv": bytes(range(256)) * 20, "e.csv": b"", "z.xlsx": None, "x.xml": b'<?xml version="1.0"?><a/>'}
        zp = os.path.join(d, "z.xlsx")
        with zipfile.ZipFile(zp, "w") as z:
            z.writestr("readme.txt", "x")
        for name, data in cases.items():
            p = zp if data is None else write_bytes(os.path.join(d, name), data)
            with self.assertRaises(ValueError) as cm:
                readers.load_sheet(p)
            self.assertIn("не прочитано", str(cm.exception), name)
        with self.assertRaises(ValueError):
            readers.load_sheet(os.path.join(d, "x.docx"))

    def test_wrong_extension_does_not_hide_a_real_xlsx_with_bad_content(self):
        p = write_bytes(os.path.join(self.sub("sn_corrupt"), "c.xlsx"), b"PK\x03\x04" + b"garbage" * 50)
        with self.assertRaises(ValueError):
            readers.load_sheet(p)


class HtmlTests(_Tmp):
    def rd(self, text, sheet="", enc="utf-8"):
        from foilcast.importers import htmlfile
        return htmlfile.read_html_bytes(text.encode(enc), sheet)

    def test_spans_entities_breaks_and_empty_cells(self):
        t = self.rd(HTML_TABLE.format(cs="utf-8"))
        self.assertEqual(t["title"], "Залишки")
        self.assertEqual(t["rows"][0], ["Внутренний код ТМЦ", "Остаток на 10.11.2026", None])
        self.assertEqual(t["rows"][1], [None, "Кол-во", "Цена"])               # rowspan покриває A2
        self.assertEqual(t["rows"][2], ["007", "1 234,5", "5,25"])
        self.assertEqual(t["rows"][3], ["A&B", "2 000", None])
        self.assertIn((0, 0, 1, 0), t["merged"])
        self.assertIn((0, 1, 0, 2), t["merged"])
        self.assertEqual(len(t["meta"]["sheets"]), 2)
        self.assertTrue(any("2 таблиць" in n or "2 table" in n or "найбільшу" in n for n in t["meta"]["notes"]))

    def test_table_selection(self):
        h = HTML_TABLE.format(cs="utf-8")
        self.assertEqual(self.rd(h, "table 2")["rows"], [["x"]])
        self.assertEqual(self.rd(h, "2")["rows"], [["x"]])
        self.assertEqual(self.rd(h, "залишки")["title"], "Залишки")
        with self.assertRaises(ValueError) as cm:
            self.rd(h, "none")
        self.assertIn("Є:", str(cm.exception))
        with self.assertRaises(ValueError):
            self.rd("<html><body>no tables</body></html>")

    def test_declared_and_detected_charsets(self):
        for cs, enc in (("utf-8", "utf-8"), ("gb2312", "gb2312"), ("windows-1251", "cp1251")):
            h = HTML_TABLE.format(cs=cs).replace("Залишки", "Залишки" if enc != "gb2312" else "铝箔").replace(
                "Внутренний код ТМЦ", "Код" if enc == "gb2312" else "Внутренний код ТМЦ").replace("Остаток на", "余额 on" if enc == "gb2312" else "Остаток на")
            t = self.rd(h, enc=enc)
            self.assertIn(("铝箔" if enc == "gb2312" else "Залишки"), t["title"])
        # без <meta>: евристика, як для CSV
        raw = "<table><tr><td>原料</td><td>铝箔</td></tr></table>".encode("gbk")
        from foilcast.importers import htmlfile
        t = htmlfile.read_html_bytes(raw)
        self.assertEqual(t["rows"][0], ["原料", "铝箔"])
        self.assertEqual(t["meta"]["encoding_method"], "heuristic")

    def test_scripts_and_nested_content(self):
        t = self.rd("<table><tr><td>a<script>var x='<td>';</script>b</td><td><style>.x{}</style>c</td></tr></table>")
        self.assertEqual(t["rows"], [["ab", "c"]])

    def test_html_xls_goes_through_the_engine_like_csv(self):
        x = make_legacy_xlsx(self.sub("h_x"))
        d = self.sub("h_o")
        out = {}
        for role in ("zalyshky", "spysano", "dovidnyk", "zayavky"):
            rows = grid_text(x[role], "uk", CODE_COLS[role])
            cells = "".join("<tr>" + "".join(f"<td>{c}</td>" if c != "" else "<td></td>" for c in r) + "</tr>" for r in rows)
            out[role] = write_bytes(os.path.join(d, role + ".xls"), f"<html><meta charset=utf-8><table>{cells}</table></html>".encode())
        r0 = run_processing(x, os.path.join(self.tmp, "h_r0"), overrides=TODAY)
        r1 = run_processing(out, os.path.join(self.tmp, "h_r1"), overrides=TODAY)
        self.assertEqual(code_cells_to_str(summary_grid(r1["output_path"])), code_cells_to_str(summary_grid(r0["output_path"])))
        self.assertEqual(r1["problems"].get("ImportFormatMismatch"), 4)
        self.assertEqual(r1["problems"].get("ImportFormat"), 4)


class Xml2003Tests(_Tmp):
    def test_types_indexes_merges_and_sheets(self):
        from foilcast.importers import xml2003
        t = xml2003.read_xml2003_bytes(XML2003.encode())
        self.assertEqual(t["title"], "Дані")
        self.assertEqual(t["rows"][0], ["Шапка", None, None, "k"])
        self.assertEqual(t["rows"][1], [])                                  # ss:Index="3" -> порожній рядок між
        self.assertEqual(t["rows"][2], [1500, 2.5, D(2026, 11, 13), True])
        self.assertIsInstance(t["rows"][2][0], int)
        self.assertEqual(t["merged"], [(0, 0, 0, 1)])
        self.assertEqual(t["meta"]["sheets"], ["Дані", "Інший"])
        self.assertEqual(xml2003.read_xml2003_bytes(XML2003.encode(), "Інший")["rows"], [["z"]])
        with self.assertRaises(ValueError):
            xml2003.read_xml2003_bytes(XML2003.encode(), "немає")

    def test_security_and_errors(self):
        from foilcast.importers import xml2003
        evil = XML2003.replace("?>", '?><!DOCTYPE x [<!ENTITY a "aaaa">]>', 1)
        with self.assertRaises(ValueError) as cm:
            xml2003.read_xml2003_bytes(evil.encode())
        self.assertIn("ENTITY", str(cm.exception))
        with self.assertRaises(ValueError):
            xml2003.read_xml2003_bytes(b"<Workbook xmlns='urn:schemas-microsoft-com:office:spreadsheet'><a>")
        with self.assertRaises(ValueError):
            xml2003.read_xml2003_bytes(b"<Workbook xmlns='urn:schemas-microsoft-com:office:spreadsheet'/>")
        huge = XML2003.replace('ss:Index="3"', 'ss:Index="9999999"')
        with self.assertRaises(ValueError):
            xml2003.read_xml2003_bytes(huge.encode())

    def test_xml_file_through_readers_is_typed(self):
        p = write_bytes(os.path.join(self.sub("x2"), "a.xml"), XML2003.encode())
        sh = readers.load_sheet(p)
        self.assertEqual((sh.fmt, sh.coerce_mode, sh.needs_coercion), ("xml2003", "lenient", False))
        self.assertNotIn("flags", sh.meta)


class RealExcelFormatsTests(_Tmp):
    """Справжні XLS і XLSM, збережені LibreOffice, дають той самий результат, що XLSX (вимагає soffice)."""

    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.soffice = shutil.which("soffice") or shutil.which("libreoffice")
        cls.x = make_legacy_xlsx(os.path.join(cls.tmp, "x"))
        cls.r0 = run_processing(cls.x, os.path.join(cls.tmp, "r0"), overrides=TODAY)
        cls.conv = {}

    def convert(self, fmt):
        import subprocess
        if not self.soffice:
            self.skipTest("LibreOffice (soffice) недоступний")
        if fmt not in self.conv:
            out = os.path.join(self.tmp, "c_" + fmt)
            try:
                subprocess.run([self.soffice, f"-env:UserInstallation=file://{self.tmp}/lo_{fmt}", "--headless", "--norestore",
                                "--convert-to", fmt, "--outdir", out] + list(self.x.values()), check=True, timeout=240,
                               stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            except (subprocess.SubprocessError, OSError) as exc:
                self.skipTest(f"LibreOffice не зміг конвертувати: {exc}")
            self.conv[fmt] = {k: os.path.join(out, os.path.splitext(os.path.basename(v))[0] + "." + fmt) for k, v in self.x.items()}
        return self.conv[fmt]

    def check(self, fmt):
        o = self.convert(fmt)
        self.assertTrue(all(os.path.isfile(p) for p in o.values()))
        sh = readers.load_sheet(o["zalyshky"])
        self.assertEqual(sh.fmt, "xls" if fmt == "xls" else "xlsx")
        self.assertNotIn("flags", sh.meta)                                  # розширення відповідає вмісту
        r = run_processing(o, os.path.join(self.tmp, "r_" + fmt), overrides=TODAY)
        self.assertEqual(summary_grid(r["output_path"]), summary_grid(self.r0["output_path"]))
        self.assertEqual(r["problems"], self.r0["problems"])

    def test_xls(self):
        self.check("xls")

    def test_xlsm(self):
        self.check("xlsm")

    def test_html_exported_by_libreoffice(self):
        """Справжній HTML-експорт (об'єднані комірки шапки, дати як «2026-11-01 0:00:00») = XLSX."""
        import subprocess
        if not self.soffice:
            self.skipTest("LibreOffice (soffice) недоступний")
        out = os.path.join(self.tmp, "c_html")
        try:
            subprocess.run([self.soffice, f"-env:UserInstallation=file://{self.tmp}/lo_html", "--headless", "--norestore",
                            "--convert-to", "html:HTML (StarCalc):UTF8", "--outdir", out] + list(self.x.values()),
                           check=True, timeout=240, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        except (subprocess.SubprocessError, OSError) as exc:
            self.skipTest(f"LibreOffice не зміг конвертувати: {exc}")
        o = {k: os.path.join(out, os.path.splitext(os.path.basename(v))[0] + ".html") for k, v in self.x.items()}
        if not all(os.path.isfile(p) for p in o.values()):
            self.skipTest("LibreOffice не створив HTML")
        sh = readers.load_sheet(o["zalyshky"])
        self.assertEqual((sh.fmt, sh.coerce_mode), ("html", "strict"))
        r = run_processing(o, os.path.join(self.tmp, "r_html"), overrides=TODAY)
        self.assertEqual(code_cells_to_str(summary_grid(r["output_path"])), code_cells_to_str(summary_grid(self.r0["output_path"])))
        self.assertEqual(r["problems"].get("ImportFormat"), 4)

    def test_xls_sheet_list_and_missing_sheet(self):
        o = self.convert("xls")
        self.assertEqual(len(importers.list_sheets(o["zalyshky"])), 1)
        with self.assertRaises(ValueError) as cm:
            readers.load_sheet(o["zalyshky"], "Немає такого")
        self.assertIn("Є:", str(cm.exception))

    def test_xlsx_saved_with_xls_extension(self):
        d = self.sub("rx_ext")
        dst = os.path.join(d, "zalyshky.xls")
        shutil.copy(self.x["zalyshky"], dst)
        sh = readers.load_sheet(dst)
        self.assertEqual(sh.fmt, "xlsx")
        self.assertIn("format_by_content", sh.meta["flags"])


# ================================================================================================ текстові клітинки Excel / ODS
def xlsx_with_text_cells(path, role="zalyshky"):
    """Залишки, де числа й дати записані ТЕКСТОМ (типовий експорт із китайських/чужих систем у XLSX)."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "stock"                                     # нейтральний профіль шукає аркуш за id сутності
    ws.append(["item_code", "qty", "unit_price", "amount", "last_move_date", "as_of", "unit"])
    ws.append(["007", "1 234,5", "5,25", "6 481,13", "01.11.2026", "2026-11-10", "кг"])
    ws.append(["90002", "50", "4", "200", "2026年11月2日", "2026-11-10", "кг"])
    ws.append(["90003.0", "x1", "4", " ", "03/11/2026", "2026-11-10", "кг"])
    wb.save(path)
    return path


class ExcelTextCellsTests(_Tmp):
    def read(self, path, ov=None):
        return read_source("zalyshky", path, overrides=native_ov(ov))

    def test_text_cells_are_read_as_numbers_and_dates_and_reported_once(self):
        p = xlsx_with_text_cells(os.path.join(self.sub("et"), "stock.xlsx"))
        src, probs = self.read(p)
        v = [r["v"] for r in src["records"]]
        self.assertEqual((v[0]["ost_qty"], v[0]["ost_price"], v[0]["ost_sum"]), (1234.5, 5.25, 6481.13))
        self.assertEqual(v[0]["date_move"].date(), dt.date(2026, 11, 1))
        self.assertEqual(v[1]["date_move"].date(), dt.date(2026, 11, 2))
        self.assertEqual(v[2]["ost_qty"], "x1")                              # нерозпізнане лишається текстом
        self.assertEqual(v[2]["ost_sum"], " ")                               # порожній текст не чіпаємо
        self.assertEqual(src["records"][2]["code"], "90003")                 # «90003.0» -> «90003»
        k = kinds(probs)
        self.assertEqual(k.get("ImportFormat"), 1)
        self.assertNotIn("ImportBadValues", k)                               # про «x1» скаже engine (NotNumber)
        self.assertEqual(k.get("ImportCode"), 1)
        txt = [x for x in probs if x.kind == "ImportFormat"][0].text
        self.assertIn("«qty»", txt)
        self.assertIn("XLSX", txt)

    def test_engine_still_flags_the_unreadable_cell(self):
        d = self.sub("et2")
        p = xlsx_with_text_cells(os.path.join(d, "stock.xlsx"))
        paths = {"zalyshky": p, "spysano": ConsumptionHelper.file(d), "dovidnyk": ConsumptionHelper.items(d)}
        r = run_processing(paths, os.path.join(self.tmp, "o_et2"), overrides=native_ov({"zayavky": {"today": "2026-11-13"}}))
        self.assertGreaterEqual(r["problems"].get("NotNumber", 0), 1)

    def test_switch_off_restores_the_old_behaviour(self):
        p = xlsx_with_text_cells(os.path.join(self.sub("et3"), "stock.xlsx"))
        src, probs = self.read(p, {"import": {"excel_text": "off"}})
        self.assertEqual(src["records"][0]["v"]["ost_qty"], "1 234,5")
        self.assertNotIn("ImportFormat", kinds(probs))

    def test_typed_excel_cells_and_formula_blanks_are_not_touched(self):
        d = self.sub("et4")
        x = make_legacy_xlsx(d)
        src, probs = read_source("zalyshky", x["zalyshky"])
        self.assertNotIn("ImportFormat", kinds(probs))                       # типізований Excel: тиша
        self.assertEqual(src["records"][0]["v"]["ost_qty"], 100)
        wb = openpyxl.load_workbook(x["zalyshky"])
        ws = wb.active
        ws["G3"] = ""                                                         # порожній рядок = результат формули «»
        wb.save(x["zalyshky"])
        src, _ = read_source("zalyshky", x["zalyshky"])
        self.assertIn(src["records"][0]["v"]["ost_qty"], ("", None))          # не перетворюється на None/0

    def test_ambiguity_in_excel_text_is_reported(self):
        d = self.sub("et5")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "stock"
        ws.append(["item_code", "qty", "as_of"])
        ws.append(["1", "1,234", "2026-11-10"])
        ws.append(["2", "2,345", "2026-11-10"])
        p = os.path.join(d, "s.xlsx")
        wb.save(p)
        src, probs = self.read(p)
        self.assertEqual([r["v"]["ost_qty"] for r in src["records"]], [1234, 2345])      # native: default «.»
        self.assertEqual(kinds(probs).get("ImportAmbiguous"), 1)

    def test_ods_text_cells_use_the_same_rules(self):
        rows = ("<table:table-row>" + "".join(ods_cell(x) for x in ("item_code", "qty", "as_of")) + "</table:table-row>"
                "<table:table-row>" + "".join(ods_cell(x) for x in ("007", "1 234,5", "2026-11-10")) + "</table:table-row>")
        p = build_ods(os.path.join(self.sub("et6"), "s.ods"), {"stock": rows})
        src, probs = self.read(p)
        self.assertEqual(src["records"][0]["v"]["ost_qty"], 1234.5)
        self.assertEqual(kinds(probs).get("ImportFormat"), 1)


class ConsumptionHelper:
    @staticmethod
    def file(d):
        return write_csv([["item_code", "date", "qty"], ["007", "2026-10-05", "3"]], os.path.join(d, "c.csv"), "utf-8", ",")

    @staticmethod
    def items(d):
        return write_csv([["item_code", "name"], ["007", "A"], ["90002", "B"], ["90003", "C"]], os.path.join(d, "i.csv"), "utf-8", ",")


# ================================================================================================ огляд файла, список аркушів, буфер
class InspectTests(_Tmp):
    def test_header_guess_on_realistic_tables(self):
        from foilcast.importers import inspect as I
        x = make_legacy_xlsx(self.sub("in_x"))
        cases = {"zalyshky": (0, 2), "spysano": (4, 1), "dovidnyk": (3, 1), "zayavky": (1, 1)}
        for role, (row, cnt) in cases.items():
            rows = readers.load_sheet(x[role]).rows
            self.assertEqual(I.guess_header_row(rows), (row, cnt), role)
        csv_set = legacy_csv_set(x, self.sub("in_c"))                            # ті самі таблиці як текст
        for role, (row, cnt) in cases.items():
            rows = readers.load_sheet(csv_set[role]).rows
            self.assertEqual(I.guess_header_row(rows), (row, cnt), "csv " + role)
        self.assertEqual(I.guess_header_row([[1, 2], [3, 4]]), (None, 0))
        self.assertEqual(I.guess_header_row([]), (None, 0))
        self.assertEqual(I.guess_header_row([["Звіт"], ["x"], ["a", "b", "c"], [1, 2, 3]]), (2, 1))

    def test_describe_all_formats(self):
        d = self.sub("in_all")
        x = make_legacy_xlsx(os.path.join(d, "x"))
        files = {"xlsx": x["zalyshky"],
                 "csv": legacy_csv_set(x, os.path.join(d, "c"), "uk", "gb18030")["zalyshky"],
                 "html": write_bytes(os.path.join(d, "t.xls"), HTML_TABLE.format(cs="utf-8").encode()),
                 "xml2003": write_bytes(os.path.join(d, "t.xml"), XML2003.encode()),
                 "ods": build_ods(os.path.join(d, "a.ods"), {"A": "<table:table-row>" + ods_cell("h1") + ods_cell("h2")
                                                             + "</table:table-row>", "B": "<table:table-row>" + ods_cell("z") + "</table:table-row>"}),
                 "json": write_bytes(os.path.join(d, "b.json"), json.dumps({"stock": [{"item_code": "1"}], "items": []}).encode())}
        res = {k: importers.describe(p, preview_rows=5) for k, p in files.items()}
        for k, r in res.items():
            self.assertIsNone(r["error"], f"{k}: {r['error']}")
            self.assertEqual(r["family"], "text" if k == "csv" else k, k)
            self.assertTrue(r["preview"], k)
        self.assertEqual(res["csv"]["encoding"], "gb18030")
        self.assertEqual(res["csv"]["delimiter"], ";")
        self.assertEqual((res["csv"]["header_row"], res["csv"]["header_rows_count"]), (0, 2))
        self.assertIn("очікує", res["html"]["mismatch"])
        self.assertEqual(res["ods"]["sheets"], ["A", "B"])
        self.assertEqual(res["xml2003"]["sheets"], ["Дані", "Інший"])
        self.assertEqual(res["json"]["sheets"], ["items", "stock"])
        self.assertEqual(importers.describe(files["ods"], "B")["preview"], [["z"]])
        self.assertEqual(len(res["html"]["sheets"]), 2)
        self.assertLessEqual(len(res["xlsx"]["preview"]), 5)

    def test_describe_never_raises(self):
        d = self.sub("in_err")
        for name, data in (("e.csv", b""), ("b.csv", bytes(range(256)) * 20), ("m.xlsx", b"PK\x03\x04junk" * 20)):
            r = importers.describe(write_bytes(os.path.join(d, name), data))
            self.assertTrue(r["error"], name)
        r = importers.describe(os.path.join(d, "nofile.csv"))
        self.assertTrue(r["error"])
        r = importers.describe(write_bytes(os.path.join(d, "ok.csv"), "a;b\n1;2\n".encode()), "що-небудь")
        self.assertIsNone(r["error"])                                           # CSV має один «аркуш»: ім'я ігнорується

    def test_describe_limits_preview_for_big_text_files(self):
        d = self.sub("in_big")
        rows = [["a", "b"]] + [[str(i), "x"] for i in range(5000)]
        p = write_csv(rows, os.path.join(d, "big.csv"), "utf-8", ";")
        r = importers.describe(p, preview_rows=7)
        self.assertEqual(len(r["preview"]), 7)


class PasteFileTests(_Tmp):
    def test_paste_to_file_round_trip_through_the_engine(self):
        d = self.sub("pf")
        ds = dataset_of(make_legacy_xlsx(self.sub("pf_x")))
        r0 = run_processing(export.write_all_csv(ds, self.sub("pf_c")), os.path.join(self.tmp, "pf_r0"), overrides=native_ov(
            {"group_separator": " - ", "group_root": "Материалы - Папір - Фольга"}))
        paths = {}
        for ent in schema.ENTITIES.values():
            if not getattr(ds, ent.id):
                continue
            text = export.csv_text(ds, ent.id, "\t", ",").replace("\r\n", "\n")          # як копіює Excel: TSV
            paths[ent.role] = importers.paste_to_file(text, d, ent.id)
            self.assertTrue(paths[ent.role].endswith(".tsv"))
        r1 = run_processing(paths, os.path.join(self.tmp, "pf_r1"), overrides=native_ov(
            {"group_separator": " - ", "group_root": "Материалы - Папір - Фольга", "import": {"decimal": ","}}))
        self.assertEqual(code_cells_to_str(summary_grid(r1["output_path"], from_row=3)),
                         code_cells_to_str(summary_grid(r0["output_path"], from_row=3)))

    def test_no_overwrite_and_safe_names(self):
        d = self.sub("pf2")
        a = importers.paste_to_file("a\tb\n1\t2\n", d, "../../evil name")
        b = importers.paste_to_file("a\tb\n1\t2\n", d, "../../evil name")
        self.assertNotEqual(a, b)
        self.assertEqual(os.path.dirname(a), d)
        self.assertTrue(os.path.basename(b).endswith("_2.tsv"))
        c = importers.paste_to_file("a,b\n1,2\n", d, "csvlike")
        self.assertTrue(c.endswith(".csv"))
        with self.assertRaises(ValueError):
            importers.paste_to_file("   ", d)
        self.assertEqual(sorted(os.listdir(d)), sorted(os.path.basename(x) for x in (a, b, c)))



# ================================================================================================ типові «китайські» особливості експорту
class ExportQuirksTests(_Tmp):
    def stock(self, name, rows, delimiter=","):
        head = [["item_code", "qty", "unit_price", "last_move_date", "as_of"]]
        return write_csv(head + rows, os.path.join(self.sub(name), "stock.csv"), "utf-8", delimiter)

    def test_text_formula_wrapper_keeps_leading_zeros_and_matches_other_files(self):
        p = self.stock("q1", [['="00123"', "10", "5", "2026-11-01", "2026-11-10"], ['="A-7"', "2", "5", "2026-11-01", "2026-11-10"]])
        src, probs = read_source("zalyshky", p, overrides=native_ov())
        self.assertEqual([r["code"] for r in src["records"]], ["00123", "A-7"])
        txt = [x for x in probs if x.kind == "ImportCode"][0].text
        self.assertIn("текст із формули", txt)
        d = self.sub("q1b")
        cons = write_csv([["item_code", "date", "qty"], ["00123", "2026-10-05", "3"]], os.path.join(d, "c.csv"), "utf-8", ",")
        items = write_csv([["item_code", "name"], ["00123", "A"], ["A-7", "B"]], os.path.join(d, "i.csv"), "utf-8", ",")
        r = run_processing({"zalyshky": p, "spysano": cons, "dovidnyk": items}, os.path.join(self.tmp, "q1r"), overrides=native_ov())
        self.assertNotIn("NotInDovidnyk", r["problems"])
        self.assertNotIn("ImportCodeVariants", r["problems"])
        rows = [[c.value for c in row] for row in openpyxl.load_workbook(r["output_path"])["Зведення"].iter_rows(min_row=3)]
        self.assertEqual(len([x for x in rows if x[1] == "00123"]), 1)           # залишок і списання — одна позиція

    def test_text_formula_wrapper_in_numbers_and_dates(self):
        p = self.stock("q2", [["1", '="1 234,5"', "5", '="2026-11-01"', "2026-11-10"]])
        src, _ = read_source("zalyshky", p, overrides=native_ov({"import": {"decimal": ","}}))
        v = src["records"][0]["v"]
        self.assertEqual(v["ost_qty"], 1234.5)
        self.assertEqual(v["date_move"].date(), dt.date(2026, 11, 1))

    def test_missing_value_markers_are_empty_not_errors(self):
        rows = [["1", "-", "N/A", "—", "2026-11-10"], ["2", "无", "5", "n/a", "2026-11-10"], ["3", "7", "-", "2026-11-02", "2026-11-10"]]
        p = self.stock("q3", rows)
        src, probs = read_source("zalyshky", p, overrides=native_ov())
        v = [r["v"] for r in src["records"]]
        self.assertEqual([x["ost_qty"] for x in v], [None, None, 7])
        self.assertEqual([x["ost_price"] for x in v], [None, 5, None])
        self.assertEqual([x["date_move"] for x in v][:2], [None, None])
        self.assertEqual(v[2]["date_move"].date(), dt.date(2026, 11, 2))
        k = kinds(probs)
        self.assertNotIn("ImportBadValues", k)
        fm = [x for x in probs if x.kind == "ImportFormat" and "відсутнього" in x.text]
        self.assertEqual(len(fm), 1)
        self.assertIn("«-»", fm[0].text)
        self.assertIn("не дорівнює нулю", fm[0].text)

    def test_marker_words_that_are_not_markers_still_error(self):
        p = self.stock("q4", [["1", "abc", "5", "2026-11-01", "2026-11-10"], ["2", "-5", "5", "2026-11-01", "2026-11-10"]])
        src, probs = read_source("zalyshky", p, overrides=native_ov())
        self.assertEqual(src["records"][1]["v"]["ost_qty"], -5)                  # «-5» — число, не маркер
        self.assertEqual(kinds(probs).get("ImportBadValues"), 1)

    def test_markers_do_not_influence_column_style_inference(self):
        p = self.stock("q5", [["1", "1,234", "5", "2026-11-01", "2026-11-10"], ["2", "-", "5", "2026-11-01", "2026-11-10"]])
        _src, probs = read_source("zalyshky", p, overrides=native_ov())
        self.assertEqual(kinds(probs).get("ImportAmbiguous"), 1)                 # «1,234» лишається двозначним

    def test_null_markers_are_not_applied_to_text_columns_or_codes(self):
        p = write_csv([["item_code", "name", "qty", "as_of"], ["-", "N/A", "1", "2026-11-10"]], os.path.join(self.sub("q6"), "s.csv"),
                      "utf-8", ",")
        src, _ = read_source("zalyshky", p, overrides=native_ov())
        self.assertEqual((src["records"][0]["code"], src["records"][0]["v"]["name"]), ("-", "N/A"))

    def test_marker_list_comes_from_profiles(self):
        self.assertIn("无", terms.null_values())
        self.assertIn("н/д", terms.null_values())
        self.assertNotIn("0", terms.null_values())


if __name__ == "__main__":
    unittest.main(verbosity=1)
