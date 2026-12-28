"""Public-tree scanner: secrets, personal/network paths, internal names, forbidden files.

Usage:
    python tools/scan_public.py [ROOT]                 default check (CI): blocking findings fail; deferred terms
                                                       must stay within tools/scan_allowlist.json caps
    python tools/scan_public.py --strict [ROOT]        release gate: deferred terms are findings too
    python tools/scan_public.py --update-allowlist     rewrite the allowlist from the current tree (review the diff!)
    python tools/scan_public.py --json OUT.json        also write the machine-readable report

Exit code: 0 - no findings, 1 - findings, 2 - usage/internal error.

Design notes
- BLOCKING rules can never be allowlisted: UNC / user-profile / drive paths, personal names, internal product and host
  names, e-mails, private IPs, token-like strings, forbidden files (real data, logs, local settings, caches).
- DEFERRED rules (company/counterparty/ERP names that are still part of the business logic) are counted per file.
  A file may contain them only up to the cap in tools/scan_allowlist.json; every cap has a planned phase for removal.
- To keep this file free of the very strings it searches for, the literal terms are stored reversed (see _r()).
- .xlsx/.zip members and docProps are scanned as text; PNG/ICO are skipped (not text).
"""
import argparse
import fnmatch
import json
import os
import re
import sys
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ALLOWLIST_PATH = os.path.join(ROOT, "tools", "scan_allowlist.json")


def _r(s):
    """Terms are stored reversed so that this file does not contain them literally."""
    return s[::-1]


# ---------------------------------------------------------------------------------------------------------------------
# Blocking rules: (id, regex, flags, description)
# ---------------------------------------------------------------------------------------------------------------------
BLOCKING = [
    ("unc_path", r"\\\\[A-Za-z][A-Za-z0-9_.-]{2,}\\{1,2}[A-Za-z$]", 0, "UNC network path"),
    ("user_profile_path", r"[A-Za-z]:\\{1,2}Users\\{1,2}", re.I, "Windows user-profile path"),
    ("drive_path", r"(?<![A-Za-z0-9%])[C-Zc-z]:\\{1,2}(?!Windows\b)[A-Za-z0-9_$.]", 0, "absolute drive path"),
    ("cloud_drive", _r("evirdeno"), re.I, "cloud-drive folder reference"),
    ("internal_product_name", _r("yrammuScmT"), re.I, "former internal product name"),
    ("internal_host", _r("ykavyhsop") + "|" + _r("putsod"), re.I, "internal host / share name"),
    ("personal_name", "|".join(_r(x) for x in ("валсорЯ", "кавишоП", "kavyhsoP", "valsoraY")), re.I, "personal name"),
    ("real_supplier_name", "|".join(_r(x) for x in ("naneh", "aijieb", "usgnaij", "iqnur", "43 hctab")), re.I, "real supplier name"),
    ("email", r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+\.[A-Za-z0-9.-]+[A-Za-z]", 0, "e-mail address"),
    ("private_ip", r"\b(?:10|192\.168|172\.(?:1[6-9]|2\d|3[01]))\.\d{1,3}\.\d{1,3}\.\d{1,3}\b", 0,
     "private IP address"),
    ("token_like", r"ghp_[A-Za-z0-9]{20,}|github_pat_[A-Za-z0-9_]{20,}|AKIA[0-9A-Z]{16}|xox[baprs]-[A-Za-z0-9-]{10,}"
     r"|-----BEGIN [A-Z ]*PRIVATE KEY-----", 0, "token / private key"),
    ("credential_assignment", r"(?i)\b(?:api[_-]?key|secret|token|passw(?:or)?d)\b\s*[:=]\s*['\"][^'\"\s]{8,}['\"]", 0,
     "credential-like assignment"),
]

# Deferred rules: still present in business logic; removal planned (phase in the plan). (id, regex, flags, phase, why)
DEFERRED = [
    ("intermediary_name", _r("kcaptceles") + "|" + _r("капткелес"), re.I, "9", "intermediary (markup) name"),
    ("company_name", _r("loprku") + "|" + _r("лопрку"), re.I, "9", "company name"),
    ("counterparty_names", "|".join(_r(x) for x in ("цинрад", "околомонбуд", "tivlem")), re.I, "9",
     "customer / counterparty names"),
    ("erp_name", _r("ЕТІ") + r"\b|\b" + _r("ETI") + r"\b|" + _r("esirpretnE-TI"), 0, "9", "ERP product name (in message and hint texts)"),
]

FORBIDDEN_DIRS = {"__pycache__", "logs", "output", "venv", ".venv", "build", "dist", ".pytest_cache", "99_Archive"}
FORBIDDEN_FILES = {"venv_path.txt", "ui_settings.json", ".env"}
FORBIDDEN_PATTERNS = ("*.pyc", "*.pyo", "*.log", "*.code-workspace", "reference_key_*.csv", "~$*", "*.tmp",
                      "*.xlsm", "*.xls")
FORBIDDEN_PATHS = ("tests/reference", "profiles", "data")      # profiles/ у корені — приватні профілі користувача (foilcast/profiles — вбудовані)
XLSX_ALLOWED = ("templates/exceptions.xlsx",)
INPUT_ALLOWED = ("input/README.txt",)
BINARY_SKIP = (".png", ".ico", ".pyc", ".jpg", ".jpeg", ".gif", ".pdf", ".ttf", ".otf", ".woff", ".woff2")
MAX_TEXT_BYTES = 8 * 1024 * 1024
SKIP_TOP_DIRS = {".git"}


def _compile(rules):
    return [(r[0], re.compile(r[1], r[2]), r) for r in rules]


def _walk(root):
    for d, dirs, files in os.walk(root):
        rel_d = os.path.relpath(d, root).replace(os.sep, "/")
        rel_d = "" if rel_d == "." else rel_d + "/"
        if rel_d == "":
            dirs[:] = [x for x in dirs if x not in SKIP_TOP_DIRS]
        dirs.sort()
        for f in sorted(files):
            yield rel_d + f


def _forbidden_reason(rel):
    parts = rel.split("/")
    name = parts[-1]
    for i, p in enumerate(parts[:-1]):
        if p in FORBIDDEN_DIRS:
            return f"forbidden directory {p}/"
        if "/".join(parts[:i + 1]) in FORBIDDEN_PATHS:
            return "forbidden directory " + "/".join(parts[:i + 1]) + "/"
    if name in FORBIDDEN_FILES:
        return f"forbidden file {name}"
    for pat in FORBIDDEN_PATTERNS:
        if fnmatch.fnmatch(name, pat):
            return f"forbidden file pattern {pat}"
    if parts[0] == "input" and len(parts) > 1 and rel not in INPUT_ALLOWED:
        return "content of input/ (user data)"
    if name.lower().endswith(".xlsx") and rel not in XLSX_ALLOWED:
        return "Excel workbook outside templates/exceptions.xlsx"
    return None


def _texts(path, rel):
    """Yield (label, text) for scanning. Text files are decoded permissively; zip-based files are unpacked."""
    low = rel.lower()
    if low.endswith(BINARY_SKIP):
        return
    if low.endswith((".xlsx", ".xlsm", ".zip", ".docx", ".pptx")):
        try:
            with zipfile.ZipFile(path) as z:
                for info in z.infolist():
                    if info.is_dir() or info.file_size > MAX_TEXT_BYTES:
                        continue
                    if not info.filename.lower().endswith((".xml", ".rels", ".txt", ".json", ".csv", ".py", ".md")):
                        continue
                    yield f"{rel}!{info.filename}", z.read(info).decode("utf-8", "replace")
        except zipfile.BadZipFile:
            yield rel, "<<corrupt zip>>"
        return
    if low.endswith(".gz"):                       # напр. tests/fixtures/golden/*.json.gz — скануємо вміст, а не архів
        import gzip
        try:
            with gzip.open(path, "rb") as fh:
                raw = fh.read(MAX_TEXT_BYTES * 4)
        except (OSError, EOFError):
            yield rel, "<<corrupt gzip>>"
            return
        yield rel + "!gz", raw.decode("utf-8", "replace")
        return
    if os.path.getsize(path) > MAX_TEXT_BYTES:
        return
    raw = open(path, "rb").read()
    if b"\x00" in raw[:4096]:
        return
    yield rel, raw.decode("utf-8", "replace")


def scan(root):
    blocking = _compile(BLOCKING)
    deferred = _compile(DEFERRED)
    findings = []                 # blocking: dicts
    deferred_counts = {}          # term id -> {file -> count}
    files_scanned = 0
    for rel in _walk(root):
        path = os.path.join(root, *rel.split("/"))
        files_scanned += 1
        why = _forbidden_reason(rel)
        if why:
            findings.append({"rule": "forbidden_file", "file": rel, "line": 0, "text": why})
            continue
        # file names are part of the public surface
        for rid, rx, _ in blocking:
            if rx.search(rel):
                findings.append({"rule": rid, "file": rel, "line": 0, "text": "in file name"})
        for rid, rx, _ in deferred:
            n = len(rx.findall(rel))
            if n:
                deferred_counts.setdefault(rid, {}).setdefault(rel, 0)
                deferred_counts[rid][rel] += n
        for label, text in _texts(path, rel):
            lines = text.splitlines() or [text]
            for ln, line in enumerate(lines, 1):
                for rid, rx, _ in blocking:
                    m = rx.search(line)
                    if m:
                        findings.append({"rule": rid, "file": label, "line": ln, "text": line.strip()[:120]})
            for rid, rx, _ in deferred:
                n = len(rx.findall(text))
                if n:
                    base = label.split("!")[0]
                    deferred_counts.setdefault(rid, {}).setdefault(base, 0)
                    deferred_counts[rid][base] += n
    return findings, deferred_counts, files_scanned


def load_allowlist():
    if not os.path.isfile(ALLOWLIST_PATH):
        return {}
    with open(ALLOWLIST_PATH, encoding="utf-8") as fh:
        return json.load(fh).get("deferred", {})


def write_allowlist(counts):
    phases = {r[0]: (r[3], r[4]) for r in DEFERRED}
    out = {"_comment": "Deferred terms: per-file caps. A cap may only be lowered, never raised, without review. "
                       "Every term has a planned phase of removal (see the project plan). "
                       "Regenerate with: python tools/scan_public.py --update-allowlist",
           "deferred": {}}
    for rid, files in sorted(counts.items()):
        out["deferred"][rid] = {"phase": phases[rid][0], "why": phases[rid][1],
                                "files": dict(sorted(files.items()))}
    with open(ALLOWLIST_PATH, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=2)
        fh.write("\n")


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    ap.add_argument("root", nargs="?", default=ROOT)
    ap.add_argument("--strict", action="store_true", help="release gate: deferred terms are findings")
    ap.add_argument("--update-allowlist", action="store_true")
    ap.add_argument("--json", help="write the report to this file")
    a = ap.parse_args(argv)
    root = os.path.abspath(a.root)
    if not os.path.isdir(root):
        print(f"[ERROR] not a directory: {root}", file=sys.stderr)
        return 2
    findings, counts, nfiles = scan(root)
    if a.update_allowlist:
        write_allowlist(counts)
        print(f"allowlist rewritten: {ALLOWLIST_PATH}")
    allow = load_allowlist()
    over = []   # deferred findings beyond the allowlist
    for rid, files in sorted(counts.items()):
        for f, n in sorted(files.items()):
            cap = allow.get(rid, {}).get("files", {}).get(f)
            if a.strict:
                over.append((rid, f, n, cap if cap is not None else 0))
            elif cap is None or n > cap:
                over.append((rid, f, n, cap if cap is not None else 0))
    print(f"Scanned files: {nfiles}")
    print(f"Blocking findings: {len(findings)}")
    for x in findings[:80]:
        loc = f"{x['file']}:{x['line']}" if x["line"] else x["file"]
        print(f"  [{x['rule']}] {loc}  {x['text']}")
    if len(findings) > 80:
        print(f"  ... and {len(findings) - 80} more")
    total_def = sum(n for files in counts.values() for n in files.values())
    print(f"Deferred terms (allowlisted, planned removal): {total_def} occurrences in "
          f"{len({f for files in counts.values() for f in files})} files")
    for rid, files in sorted(counts.items()):
        print(f"  {rid}: {sum(files.values())} in {len(files)} files (phase {allow.get(rid, {}).get('phase', '?')})")
    if over:
        print(("Deferred terms treated as findings (--strict):" if a.strict
               else "Deferred terms above the allowlist caps:"), len(over))
        for rid, f, n, cap in over[:60]:
            print(f"  [{rid}] {f}: {n} (cap {cap})")
    if a.json:
        with open(a.json, "w", encoding="utf-8") as fh:
            json.dump({"blocking": findings, "deferred": counts, "over": over, "files": nfiles}, fh,
                      ensure_ascii=False, indent=2)
    ok = not findings and not over
    print("RESULT: " + ("PASS" if ok else "FAIL"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
