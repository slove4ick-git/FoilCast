# Інвентаризація кириличних літералів (фаза 2)

Згенеровано `tools/inventory_literals.py` (AST). Класифікація **евристична** — це оцінка обсягу, не точний облік.
Фаза 2 переводить на ідентифікатори лише категорію `logic_key` (текст, за яким програма ухвалює рішення).
Тексти `ui`, `message`, `report` виносяться в каталоги мов у фазі 5; `input_header` — у профілі (фаза 2/3).

## Разом

| Категорія | Літералів |
|---|---:|
| logic_key | 0 |
| sheet_name | 0 |
| input_header | 517 |
| ui | 561 |
| message | 343 |
| report | 1723 |
| config | 99 |
| docstring | 579 |
| **усього** | **3822** |

## За файлами

| Файл | logic_key | sheet_name | input_header | ui | message | report | config | docstring |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| app.py |  |  |  |  | 2 |  |  | 2 |
| cli.py |  |  |  |  | 8 | 85 |  | 2 |
| engine/__init__.py |  |  |  |  |  | 1 |  | 1 |
| engine/analytics.py |  |  |  |  |  | 115 |  | 5 |
| engine/autofind.py |  |  |  |  |  | 6 |  | 2 |
| engine/compat.py |  |  |  |  |  | 9 |  | 7 |
| engine/demand.py |  |  |  |  |  | 84 |  | 22 |
| engine/detect.py |  |  | 9 |  |  |  |  | 8 |
| engine/exceptions.py |  |  |  |  |  | 100 |  | 12 |
| engine/exports.py |  |  |  |  |  | 4 |  | 17 |
| engine/forecast.py |  |  |  |  |  | 117 |  | 11 |
| engine/freshness.py |  |  |  |  | 3 | 17 |  | 9 |
| engine/history.py |  |  |  |  |  | 4 |  | 2 |
| engine/importing.py |  |  |  |  | 11 | 18 |  | 5 |
| engine/notes.py |  |  |  |  |  | 92 |  | 1 |
| engine/payplan.py |  |  |  |  |  | 85 |  | 7 |
| engine/payplan_summary.py |  |  |  |  | 3 | 48 |  | 7 |
| engine/precheck.py |  |  |  |  | 2 | 9 |  | 2 |
| engine/problem_info.py |  |  |  |  |  | 107 |  | 3 |
| engine/processor.py |  |  |  |  | 41 | 122 |  | 10 |
| engine/profile.py |  |  |  |  | 11 | 50 |  | 18 |
| engine/readers.py |  |  | 1 |  |  |  |  | 12 |
| engine/reference.py |  |  |  |  | 1 | 18 |  | 7 |
| engine/selfcheck.py |  |  |  |  |  | 79 |  | 1 |
| engine/settings.py |  |  |  |  | 27 |  | 89 | 18 |
| engine/summary.py |  |  |  |  |  | 5 |  | 2 |
| engine/terms.py |  |  |  |  | 2 |  | 10 | 41 |
| engine/updates.py |  |  |  |  | 11 |  |  |  |
| engine/writer.py |  |  |  |  | 4 | 230 |  | 34 |
| engine/zayavky.py |  |  |  |  | 49 | 89 |  | 27 |
| engine/zayavky_file.py |  |  | 507 |  | 5 |  |  | 41 |
| gui/__init__.py |  |  |  |  |  |  |  | 1 |
| gui/data_entry.py |  |  |  | 55 | 10 |  |  | 9 |
| gui/extras.py |  |  |  | 135 | 8 |  |  | 10 |
| gui/fonts.py |  |  |  |  | 2 |  |  | 3 |
| gui/langcheck.py |  |  |  | 11 |  |  |  | 5 |
| gui/main_window.py |  |  |  | 271 | 50 |  |  | 25 |
| gui/mapping_wizard.py |  |  |  | 60 | 8 |  |  | 3 |
| gui/precheck_dialog.py |  |  |  | 8 |  |  |  | 2 |
| gui/prefs.py |  |  |  |  | 2 |  |  | 1 |
| gui/template_dialog.py |  |  |  | 18 | 2 |  |  | 1 |
| gui/theme.py |  |  |  | 3 |  |  |  | 3 |
| htmlfont.py |  |  |  |  |  |  |  | 5 |
| i18n.py |  |  |  |  | 4 | 30 |  | 44 |
| importers/__init__.py |  |  |  |  |  |  |  | 3 |
| importers/coerce.py |  |  |  |  |  | 11 |  | 2 |
| importers/convert.py |  |  |  |  | 1 |  |  | 3 |
| importers/excel.py |  |  |  |  | 5 |  |  | 1 |
| importers/htmlfile.py |  |  |  |  | 4 | 2 |  | 1 |
| importers/inspect.py |  |  |  |  |  | 1 |  | 4 |
| importers/jsonfile.py |  |  |  |  | 11 | 2 |  | 2 |
| importers/loader.py |  |  |  |  | 1 | 7 |  | 2 |
| importers/mapping.py |  |  |  |  | 8 | 24 |  | 19 |
| importers/odsfile.py |  |  |  |  | 7 |  |  | 1 |
| importers/odswriter.py |  |  |  |  |  |  |  | 2 |
| importers/paste.py |  |  |  |  | 1 |  |  | 3 |
| importers/sniff.py |  |  |  |  |  | 7 |  | 5 |
| importers/textfile.py |  |  |  |  | 4 | 8 |  | 7 |
| importers/xml2003.py |  |  |  |  | 7 |  |  | 1 |
| logsetup.py |  |  |  |  |  |  |  | 1 |
| model/__init__.py |  |  |  |  |  |  |  | 1 |
| model/build.py |  |  |  |  |  |  |  | 3 |
| model/export.py |  |  |  |  |  |  |  | 2 |
| model/fieldlabels.py |  |  |  |  | 1 |  |  | 5 |
| model/records.py |  |  |  |  |  |  |  | 7 |
| model/schema.py |  |  |  |  |  | 9 |  | 4 |
| model/tablemodel.py |  |  |  |  | 1 | 23 |  | 23 |
| model/templates.py |  |  |  |  | 4 |  |  | 8 |
| model/validate.py |  |  |  |  |  | 23 |  | 2 |
| model/values.py |  |  |  |  |  | 73 |  | 14 |
| opener.py |  |  |  |  |  | 6 |  | 5 |
| updater.py |  |  |  |  | 22 | 3 |  |  |

## Усі `logic_key` (повний перелік)

| Файл:рядок | Текст |
|---|---|
