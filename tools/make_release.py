"""Build a public FoilCast release: portable ZIP + source ZIP + signed update files + SHA256SUMS(.sig) + report.

    python tools/make_release.py --key <keys>\\foilcast-update-<id>.pem [--portable-dir dist\\FoilCast] [--out dist\\public]
                                [--passphrase-env NAME] [--source-only]

Steps (each is checked; any failure stops the release):
  1. source ZIP (tools/make_source_zip.py) — unpacked into a clean folder, structure + strict public scan;
  2. portable ZIP from the real PyInstaller build (dist\\FoilCast): FoilCast.exe, FoilCast_DEBUG.exe, FoilCastUpdater.exe,
     _internal\\, plus README / LICENSE / NOTICE / THIRD_PARTY_LICENSES / docs / demo — unpacked and checked again;
  3. update files for the program's own updater (latest.json, latest.json.sig, FoilCast-<v>.zip — tools/publish_release.py);
  4. SHA256SUMS of all files and SHA256SUMS.sig (Ed25519, the same key), verified with tools/verify_release.py;
  5. smoke tests on the unpacked copies: source — command line on the synthetic demo; portable — FoilCast_DEBUG.exe
     --version and --selftest **only on Windows** (elsewhere recorded as NOT RUN);
  6. RELEASE_REPORT.md with PASS / FAIL / NOT RUN for every check.
--source-only: no portable ZIP (a test of the pipeline; such a folder is not a complete release)."""
import argparse
import fnmatch
import glob
import json
import os
import platform
import shutil
import subprocess
import sys
import tempfile
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from foilcast.engine import VERSION  # noqa: E402
from foilcast.engine import updates as U  # noqa: E402
from tools import make_source_zip as MSZ, publish_release as PR, verify_release as VR  # noqa: E402
from tools.sign_release import load_private_key, sign_bytes  # noqa: E402

PORTABLE_EXTRA = ("README.md", "README.uk.md", "README.zh-CN.md", "LICENSE", "NOTICE", "THIRD_PARTY_LICENSES.md",
                  "CHANGELOG.md", "SECURITY.md")
PORTABLE_EXTRA_DIRS = ("demo", "docs")
FORBIDDEN = ("*.pem", "*.key", ".env", "venv_path.txt", "ui_settings.json", "*.log", "*.pyc", "~$*", "*.tmp")
FORBIDDEN_DIRS = ("venv", ".venv", "__pycache__", ".git")           # at any depth
FORBIDDEN_TOP = ("logs", "output", "build", "data", "profiles", "tests/reference")   # user data next to the program


def _forbidden(rel):
    parts = rel.split("/")
    if any(fnmatch.fnmatch(parts[-1], p) for p in FORBIDDEN):
        return parts[-1]
    for i in range(len(parts) - 1):
        if parts[i] in FORBIDDEN_DIRS:
            return "/".join(parts[: i + 1]) + "/"
    for top in FORBIDDEN_TOP:
        if rel.startswith(top + "/"):
            return top + "/"
    return None


def unpack_and_check(zpath, required, top=None):
    """-> (tmp_dir, base_dir, errors). Clean unpack; one top folder; required files; no forbidden files."""
    tmp = tempfile.mkdtemp(prefix="foilcast_rel_")
    errors = []
    with zipfile.ZipFile(zpath) as z:
        bad = z.testzip()
        if bad:
            errors.append(f"damaged member: {bad}")
        archive_names = z.namelist()
        seen = set()
        duplicates = set()
        for n in archive_names:
            if n in seen:
                duplicates.add(n)
            seen.add(n)
        if duplicates:
            errors.extend(f"duplicate member: {n}" for n in sorted(duplicates))
            return tmp, tmp, errors
        names = [n for n in archive_names if not n.endswith("/")]
        for n in names:
            if n.startswith("/") or ".." in n.split("/") or ":" in n:
                errors.append(f"unsafe path: {n}")
        z.extractall(tmp)
    tops = {n.split("/")[0] for n in names}
    if len(tops) != 1:
        errors.append(f"expected one top folder, got {sorted(tops)[:5]}")
        return tmp, tmp, errors
    t = next(iter(tops))
    if top and t != top:
        errors.append(f"top folder {t!r}, expected {top!r}")
    base = os.path.join(tmp, t)
    for rel in required:
        if not os.path.exists(os.path.join(base, *rel.split("/"))):
            errors.append(f"missing: {rel}")
    for n in names:
        why = _forbidden(n.split("/", 1)[1] if "/" in n else n)
        if why:
            errors.append(f"forbidden file: {n} ({why})")
    return tmp, base, errors


def build_portable(portable_dir, out_dir, version):
    PR.check_build(portable_dir)
    zpath = os.path.join(out_dir, f"FoilCast-{version}-windows-portable.zip")
    top = f"FoilCast-{version}"
    members = {}
    for d, dirs, files in os.walk(portable_dir):
        dirs[:] = sorted(x for x in dirs if x not in ("output", "logs", "data", "__pycache__"))
        for f in sorted(files):
            p = os.path.join(d, f)
            rel = os.path.relpath(p, portable_dir).replace(os.sep, "/")
            if not _forbidden(rel):
                members[f"{top}/{rel}"] = p
    for f in PORTABLE_EXTRA:
        p = os.path.join(ROOT, f)
        if os.path.isfile(p):
            members[f"{top}/{f}"] = p
    for dname in PORTABLE_EXTRA_DIRS:
        for d, dirs, files in os.walk(os.path.join(ROOT, dname)):
            dirs.sort()
            for f in sorted(files):
                p = os.path.join(d, f)
                members[f"{top}/" + os.path.relpath(p, ROOT).replace(os.sep, "/")] = p
    with zipfile.ZipFile(zpath, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for arcname, path in members.items():
            z.write(path, arcname)
    return zpath, top


def source_smoke(base):
    """Command line on the synthetic EU demo from the clean source copy (no GUI). -> (status, note)."""
    out = tempfile.mkdtemp(prefix="foilcast_rel_out_")
    d = os.path.join(base, "demo", "synthetic_eu_eur")
    cmd = [sys.executable, os.path.join(base, "run_foilcast.py"), "--cli", "--input-profile", "example_eu_eur",
           "--today", "2026-12-01", "--language", "en", "--zalyshky", os.path.join(d, "stock.csv"),
           "--spysano", os.path.join(d, "consumption.csv"), "--dovidnyk", os.path.join(d, "items.csv"),
           "--zayavky", os.path.join(d, "orders.csv"), "--out", out]
    env = dict(os.environ, PYTHONDONTWRITEBYTECODE="1")
    r = subprocess.run(cmd, cwd=base, capture_output=True, text=True, env=env, timeout=600)
    made = [f for f in os.listdir(out) if f.endswith((".xlsx", ".html"))]
    shutil.rmtree(out, ignore_errors=True)
    # the run writes logs/ next to the program — not part of the archive check (already done)
    if r.returncode == 0 and any(f.endswith(".xlsx") for f in made) and any(f.endswith(".html") for f in made):
        return "PASS", f"report built: {len(made)} files (xlsx + html)"
    return "FAIL", (r.stderr or r.stdout)[-400:]


def portable_smoke(base):
    if platform.system() != "Windows":
        return [("Portable EXE --version", "NOT RUN", "needs Windows"),
                ("Portable EXE --selftest", "NOT RUN", "needs Windows")]
    exe = os.path.join(base, "FoilCast_DEBUG.exe")
    out = []
    for args, name in ((["--version"], "Portable EXE --version"), (["--selftest"], "Portable EXE --selftest")):
        try:
            r = subprocess.run([exe] + args, cwd=base, capture_output=True, text=True, errors="replace", timeout=900)
            ok = r.returncode == 0 and (VERSION in r.stdout if args == ["--version"] else True)
            out.append((name, "PASS" if ok else "FAIL", (r.stdout or r.stderr).strip().splitlines()[-1:] or ""))
        except (OSError, subprocess.TimeoutExpired) as exc:
            out.append((name, "FAIL", str(exc)))
    return out


def write_sums(folder, key):
    files = sorted(f for f in os.listdir(folder) if os.path.isfile(os.path.join(folder, f))
                   and f not in (VR.SUMS, VR.SUMS_SIG, "RELEASE_REPORT.md"))
    data = "".join(f"{VR.sha256_file(os.path.join(folder, f))}  {f}\n" for f in files).encode("utf-8")
    with open(os.path.join(folder, VR.SUMS), "wb") as fh:
        fh.write(data)
    with open(os.path.join(folder, VR.SUMS_SIG), "wb") as fh:
        fh.write(sign_bytes(data, key))
    return files


def make(key_path, portable_dir, out_root, passphrase=None, source_only=False, keys=None, version=VERSION):
    checks = []
    out = os.path.join(out_root, version)
    if os.path.isdir(out):
        shutil.rmtree(out)
    os.makedirs(out)
    key = load_private_key(key_path, passphrase)
    keys = U.load_trusted_keys() if keys is None else keys

    def add(name, status, note=""):
        checks.append((name, status, str(note)))
        return status == "PASS"

    # 1. source
    src_zip, inc, _skip = MSZ.build(out, version)
    errs = MSZ.verify(src_zip)
    add("Source ZIP: unpack, structure, scan", "PASS" if not errs else "FAIL", "; ".join(errs[:5]) or f"{len(inc)} files")
    tmp, base, e2 = unpack_and_check(src_zip, ("run_foilcast.py", "foilcast/engine/__init__.py", "README.md", "LICENSE",
                                               "requirements.txt", "demo/synthetic_eu_eur/stock.csv"))
    add("Source ZIP: entry points, no secrets / extra files", "PASS" if not e2 else "FAIL", "; ".join(e2[:5]))
    sys.path.insert(0, os.path.join(base, "tools"))
    _dwb, sys.dont_write_bytecode = sys.dont_write_bytecode, True
    try:
        import scan_public as SP
        findings, deferred, _n = SP.scan(base)           # release gate = strict: deferred names are findings too
    finally:
        sys.path.pop(0)
        sys.modules.pop("scan_public", None)
        sys.dont_write_bytecode = _dwb
    left = [f"{t} {f}" for t, files in deferred.items() for f, n in files.items() if n]
    add("Source ZIP: strict public scan (secrets, paths, names)", "PASS" if not findings and not left else "FAIL",
        "; ".join([f"{f['rule']} {f['file']}" for f in findings[:5]] + left[:5]))
    add("Source: smoke (CLI, synthetic demo)", *source_smoke(base))
    shutil.rmtree(tmp, ignore_errors=True)

    # 2. portable
    if source_only:
        add("Portable ZIP", "NOT RUN", "--source-only (no PyInstaller build given)")
    else:
        pz, top = build_portable(portable_dir, out, version)
        tmp, base, e3 = unpack_and_check(pz, ("FoilCast.exe", "FoilCast_DEBUG.exe", "FoilCastUpdater.exe", "_internal",
                                              "README.md", "LICENSE", "demo/synthetic_eu_eur/stock.csv"), top)
        add("Portable ZIP: unpack, entry points, no extra files", "PASS" if not e3 else "FAIL", "; ".join(e3[:5]))
        for row in portable_smoke(base):
            add(*row)
        shutil.rmtree(tmp, ignore_errors=True)

        # 3. updater files (latest.json / .sig / package) from the same build
        rel = PR.publish(key_path, portable_dir, os.path.join(out, "_update"), None, version, passphrase, keys)
        for f in os.listdir(rel):
            shutil.move(os.path.join(rel, f), os.path.join(out, f))
        shutil.rmtree(os.path.join(out, "_update"), ignore_errors=True)
        add("Update files (latest.json + .sig)", "PASS", "signature verified against foilcast/update_keys.json")

    # 4. sums + signature
    files = write_sums(out, key)
    try:
        rows = VR.verify(out, keys)
        bad = [r for r in rows if r[0] != "PASS"]
        add("SHA256SUMS + signature (verify_release)", "PASS" if not bad else "FAIL", f"{len(files)} files")
    except U.UpdateError as exc:
        add("SHA256SUMS + signature (verify_release)", "FAIL", exc)

    # 5. report
    lines = [f"# FoilCast {version} — release check", "",
             f"Platform of this run: {platform.system()} {platform.release()}, Python {platform.python_version()}", "",
             "| Check | Status | Note |", "|---|---|---|"]
    lines += [f"| {n} | {s} | {t.replace('|', '/')} |" for n, s, t in checks]
    lines += ["", "Files: " + ", ".join(files)]
    if source_only:
        lines += ["", "**Not a complete release:** no portable build."]
    with open(os.path.join(out, "RELEASE_REPORT.md"), "w", encoding="utf-8", newline="\n") as fh:
        fh.write("\n".join(lines) + "\n")
    ok = all(s in ("PASS", "NOT RUN") for _n, s, _t in checks) and (source_only or
                                                                     all(s == "PASS" for n, s, _t in checks if "ZIP" in n))
    return out, checks, ok


def main(argv=None):
    ap = argparse.ArgumentParser(description="Build and check a signed public FoilCast release")
    ap.add_argument("--key", required=True)
    ap.add_argument("--passphrase-env")
    ap.add_argument("--portable-dir", default=os.path.join(ROOT, "dist", "FoilCast"))
    ap.add_argument("--out", default=os.path.join(ROOT, "dist", "public"))
    ap.add_argument("--source-only", action="store_true")
    a = ap.parse_args(argv)
    pw = os.environ.get(a.passphrase_env) if a.passphrase_env else None
    try:
        out, checks, ok = make(a.key, a.portable_dir, a.out, pw, a.source_only)
    except (OSError, ValueError, U.UpdateError) as exc:
        print(f"[ERROR] {exc}", file=sys.stderr)
        return 1
    for n, s, t in checks:
        print(f"{s:8} {n}  {t}")
    print(f"Release folder: {out}")
    print("RESULT: " + ("PASS" if ok else "FAIL"))
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
