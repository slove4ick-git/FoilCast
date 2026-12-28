"""Мінімальний записувач ODS (OpenDocument Spreadsheet) без сторонніх залежностей: zip + content.xml.

Призначення: шаблони й експорт даних у файл, який відкриють LibreOffice / WPS / Excel / Google Sheets. Підтримується: кілька
аркушів, типи клітинок (текст, число, дата, логічне), стилі заголовків (обов'язкове/необов'язкове поле), ширини колонок,
закріплений перший рядок (через settings.xml), формат дати. Клітинка = значення або (значення, стиль)."""
import datetime as dt
import xml.sax.saxutils as xs
import zipfile

NS = ('xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" '
      'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" '
      'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" '
      'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" '
      'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" '
      'xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0" '
      'xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" '
      'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"')

STYLES = """
<style:style style:name="co_w" style:family="table-column"><style:table-column-properties style:column-width="%(w)s"/></style:style>
<number:date-style style:name="N_date"><number:year number:style="long"/><number:text>-</number:text><number:month number:style="long"/><number:text>-</number:text><number:day number:style="long"/></number:date-style>
<style:style style:name="ce_date" style:family="table-cell" style:data-style-name="N_date"/>
<style:style style:name="ce_text" style:family="table-cell"><style:table-cell-properties/></style:style>
<style:style style:name="ce_head_req" style:family="table-cell"><style:table-cell-properties fo:background-color="#ffe699" fo:border="0.5pt solid #999999"/><style:text-properties fo:font-weight="bold"/></style:style>
<style:style style:name="ce_head_opt" style:family="table-cell"><style:table-cell-properties fo:background-color="#e7e6e6" fo:border="0.5pt solid #999999"/><style:text-properties fo:font-weight="bold"/></style:style>
<style:style style:name="ce_title" style:family="table-cell"><style:text-properties fo:font-weight="bold" fo:font-size="14pt"/></style:style>
<style:style style:name="ce_wrap" style:family="table-cell"><style:table-cell-properties fo:wrap-option="wrap" style:vertical-align="top"/></style:style>
"""
MANIFEST = """<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.2">
 <manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.spreadsheet"/>
 <manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/>
 <manifest:file-entry manifest:full-path="settings.xml" manifest:media-type="text/xml"/>
</manifest:manifest>"""


def _esc(s):
    return xs.escape(str(s), {'"': "&quot;"})


def _text_paras(s):
    return "".join(f"<text:p>{_esc(line)}</text:p>" for line in str(s).split("\n"))


def _cell(v):
    style = None
    if isinstance(v, tuple):
        v, style = v
    attrs = f' table:style-name="{style}"' if style else ""
    if v is None or v == "":
        return f"<table:table-cell{attrs}/>"
    if isinstance(v, bool):
        return (f'<table:table-cell{attrs} office:value-type="boolean" office:boolean-value="{str(v).lower()}">'
                f"<text:p>{str(v).upper()}</text:p></table:table-cell>")
    if isinstance(v, (int, float)):
        return (f'<table:table-cell{attrs} office:value-type="float" office:value="{repr(float(v)) if isinstance(v, float) else v}">'
                f"<text:p>{v}</text:p></table:table-cell>")
    if isinstance(v, dt.datetime):
        if not attrs:
            attrs = ' table:style-name="ce_date"'
        return (f'<table:table-cell{attrs} office:value-type="date" office:date-value="{v:%Y-%m-%dT%H:%M:%S}">'
                f"<text:p>{v:%Y-%m-%d}</text:p></table:table-cell>")
    if isinstance(v, dt.date):
        if not attrs:
            attrs = ' table:style-name="ce_date"'
        return (f'<table:table-cell{attrs} office:value-type="date" office:date-value="{v:%Y-%m-%d}">'
                f"<text:p>{v:%Y-%m-%d}</text:p></table:table-cell>")
    return f'<table:table-cell{attrs} office:value-type="string">{_text_paras(v)}</table:table-cell>'


def write_ods(path, sheets, col_widths=None, freeze_first_row=True):
    """sheets: список (назва аркуша, рядки). col_widths: {назва аркуша: [ширини в см]}. -> path."""
    body = []
    for name, rows in sheets:
        widths = (col_widths or {}).get(name) or []
        ncols = max((len(r) for r in rows), default=1)
        cols = ""
        for i in range(ncols):
            w = widths[i] if i < len(widths) else 3.2
            cols += f'<table:table-column table:style-name="co_w{int(w * 10)}"/>'
        trs = "".join("<table:table-row>" + "".join(_cell(c) for c in r) + "</table:table-row>" for r in rows)
        body.append(f'<table:table table:name="{_esc(name)}">{cols}{trs}</table:table>')
    used = sorted({int((w * 10)) for ws in (col_widths or {}).values() for w in ws} | {32})
    col_styles = "".join(
        f'<style:style style:name="co_w{w}" style:family="table-column"><style:table-column-properties '
        f'style:column-width="{w / 10:.1f}cm"/></style:style>' for w in used)
    styles = STYLES.replace('<style:style style:name="co_w" style:family="table-column"><style:table-column-properties '
                            'style:column-width="%(w)s"/></style:style>', "")
    content = (f'<?xml version="1.0" encoding="UTF-8"?><office:document-content {NS} office:version="1.2">'
               f"<office:automatic-styles>{col_styles}{styles}</office:automatic-styles>"
               f"<office:body><office:spreadsheet>{''.join(body)}</office:spreadsheet></office:body></office:document-content>")
    first = sheets[0][0] if sheets else ""
    settings = (f'<?xml version="1.0" encoding="UTF-8"?><office:document-settings {NS} office:version="1.2"><office:settings>'
                '<config:config-item-set config:name="ooo:view-settings"><config:config-item-map-indexed config:name="Views">'
                '<config:config-item-map-entry><config:config-item config:name="ActiveTable" config:type="string">'
                f"{_esc(first)}</config:config-item></config:config-item-map-entry></config:config-item-map-indexed>"
                "</config:config-item-set></office:settings></office:document-settings>")
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("mimetype", "application/vnd.oasis.opendocument.spreadsheet", compress_type=zipfile.ZIP_STORED)
        z.writestr("META-INF/manifest.xml", MANIFEST, compress_type=zipfile.ZIP_DEFLATED)
        z.writestr("content.xml", content, compress_type=zipfile.ZIP_DEFLATED)
        z.writestr("settings.xml", settings, compress_type=zipfile.ZIP_DEFLATED)
    return path
