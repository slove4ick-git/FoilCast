"""Release history of FoilCast (SSOT). CHANGELOG.md and the «Історія версій» window are generated from this list.

Новий реліз додавати на початок: (версія, дата релізу РРРР-ММ-ДД, зміни у форматі Markdown).
Перший пункт зміни — короткий опис, який потрапляє у сповіщення про оновлення.
"""

HISTORY = [
    ('0.1.2', '2026-12-31', '- **0.1.2 maintenance release: sanitised exception-template data and workbook metadata.**\n'
     '- Replaced organisation-specific folder, lead-time and intermediary values in `templates/exceptions.xlsx` with synthetic neutral examples.\n'
     '- Updated the bundled exception template for the public release and release documentation.\n'),
    ('0.1.1', '2026-12-29', '- **0.1.1 maintenance release: updated dependencies used by the Windows portable build.**\n'
     '- Updated the supported dependency ranges for PySide6-Essentials, xlrd, cryptography and PyInstaller.\n'
     '- Added guarded Draft and Publish release automation that reuses the existing build, signing and verification tools.\n'),
    ('0.1.0', '2026-12-27', '- **0.1.0 release candidate: stock, consumption and supplier orders in one report with a payment plan and a purchase forecast.**\n'
     '- Documentation clarifies that 0.1.0 is not yet published, currency support depends on the active profile, and languages use localization catalogs.\n'
     '- README quick starts link to video tutorial playlists in Simplified Chinese, English and Ukrainian.\n'
     '- Inputs: stock, consumption (write-offs), item reference and optional supplier orders from XLSX/XLS/ODS/CSV/JSON/HTML or typed in the program; templates in Ukrainian, English and Simplified Chinese; column-mapping wizard and input profiles for other accounting systems.\n'
     '- Report: summary by item group, payment plan and payments list, purchase forecast (seasonality, trend, safety stock), prices, changes since the previous report, problems with a direct link to the cell; XLSX plus a self-contained HTML copy and CSV.\n'
     '- Business rules as configuration (profiles): payment parts and triggers, currencies (rates typed by the user, offline), optional intermediary and markup, routes and lead times, materials with their own unit.\n'
     '- Interface and report languages are independent: uk / en / zh-CN (the Chinese translation is a draft awaiting native-speaker review).\n'
     '- GitHub update checks run by default in the background; users can disable them, and installing an update always requires a valid Ed25519 signature, matching SHA-256 and confirmation.\n'
     '- Windows 10/11 portable build (PyInstaller onedir); engine and tests also run on Linux without the GUI. Synthetic demo data in `demo/`.\n'
     '- Portable release ZIPs contain one entry per path; the release check rejects duplicate members.\n'
     '- The public input profile of the original installation is generalised as `example_ua_two_row` (neutral names); the exact profile is kept privately as `<program>/profiles/<id>.json` with `extends`; the old id `legacy_ua_1c` falls back to it.\n'
     '- Support policy (`SUPPORT.md`) and project decisions (`docs/DECISIONS.md`).\n'
     '- Own update folder of an installation: extra trusted public keys in `update_keys.local.json` next to the program (the signature check stays mandatory); `tools/gen_keys.py --keys-file`; publishing refuses to overwrite `latest.json` of another program in the same folder.\n'
     '- Optional event per payment part (*Settings → Advanced*); update manifests carry `signed_at`, optional `expires_at` and `min_supported_version`; `09_make_release.bat` and `tools/setup_github.ps1`; GUI dependency reduced to PySide6-Essentials.'),
]


def as_markdown():
    lines = ["# CHANGELOG", ""]
    for v, d, text in HISTORY:
        lines += [f"## {v} — {d}", text, ""]
    return "\n".join(lines)


def as_text():
    """Для вікна GUI: версія, дата релізу, зміни (без Markdown-розмітки)."""
    import re
    out = []
    for v, d, text in HISTORY:
        dd = f"{d[8:10]}.{d[5:7]}.{d[0:4]}"
        out.append(f"Версія {v} — реліз {dd}")
        out.append(re.sub(r"\*\*|`", "", text))
        out.append("")
    return "\n".join(out)


def release_summary(version):
    """Return a short plain-text summary from the release's first history bullet."""
    import re
    import textwrap

    for release_version, _, changes in HISTORY:
        if release_version != version:
            continue
        summary_lines = []
        collecting = False
        for line in changes.splitlines():
            line = line.strip()
            if line.startswith("- "):
                if collecting:
                    break
                collecting = True
                line = line[2:]
            if collecting and line:
                summary_lines.append(line)
        summary = re.sub(r"\*\*|`", "", " ".join(summary_lines))
        return textwrap.shorten(summary, width=280, placeholder="…")
    return ""
