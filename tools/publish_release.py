"""Одна команда публікації підписаного оновлення FoilCast (замінює publish_update.py / старий 06_publish_update.bat).

    python tools/publish_release.py --key <keys>-update-<id>.pem [--folder \\\\<server>\\<share>\\FoilCast]
                                    [--out dist\\release] [--package-dir dist\\FoilCast] [--passphrase-env NAME]

Кроки: перевірка збірки -> ZIP-пакет FoilCast-<версія>.zip -> SHA-256 і розмір -> latest.json -> latest.json.sig
(Ed25519, офлайн) -> самоперевірка підпису тими ключами, що вшиті в програму (foilcast/update_keys.json) ->
<out>/<версія>/ (три файли для GitHub Release) -> за --folder ті самі три файли в папку оновлень.
Адрес у коді немає: папку задає параметр, репозиторій GitHub — налаштування програми."""
import argparse
import hashlib
import json
import os
import time
import shutil
import sys
import tempfile
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from foilcast.engine import VERSION  # noqa: E402
from foilcast.engine.history import release_summary  # noqa: E402
from foilcast.engine import updates as U  # noqa: E402
from tools.sign_release import load_private_key, sign_bytes  # noqa: E402

DEFAULT_PACKAGE_DIR = os.path.join(ROOT, "dist", "FoilCast")
DEFAULT_OUT = os.path.join(ROOT, "dist", "release")
PACKAGE_FILES = ("FoilCast.exe", "FoilCast_DEBUG.exe", "FoilCastUpdater.exe", "_internal")
_FIXED_TIME = (2020, 1, 1, 0, 0, 0)


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def _write(archive, source, arcname):
    info = zipfile.ZipInfo(arcname, _FIXED_TIME)          # стабільні мітки часу -> однаковий SHA для однакової збірки
    info.compress_type = zipfile.ZIP_DEFLATED
    info.external_attr = 0o644 << 16
    with open(source, "rb") as fh:
        archive.writestr(info, fh.read(), compresslevel=6)


def check_build(package_dir):
    if not os.path.isdir(package_dir):
        raise FileNotFoundError(f"Не знайдено збірку: {package_dir} (спершу 03_build_portable_exe.bat)")
    for name in PACKAGE_FILES:
        p = os.path.join(package_dir, name)
        if name == "_internal":
            if not os.path.isdir(p) or not os.listdir(p):
                raise FileNotFoundError(f"Немає повної папки збірки: {p}")
        elif not os.path.isfile(p):
            raise FileNotFoundError(f"Немає файла збірки: {p}")


def build_package(package_dir, target):
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for name in PACKAGE_FILES:
            src = os.path.join(package_dir, name)
            if name != "_internal":
                _write(z, src, name)
                continue
            for d, subdirs, files in os.walk(src, followlinks=False):
                for s in subdirs:
                    if os.path.islink(os.path.join(d, s)):
                        raise ValueError(f"Збірка містить символічне посилання: {os.path.join(d, s)}")
                subdirs.sort()
                for f in sorted(files):
                    p = os.path.join(d, f)
                    if os.path.islink(p):
                        raise ValueError(f"Збірка містить символічне посилання: {p}")
                    _write(z, p, os.path.relpath(p, package_dir).replace(os.sep, "/"))


def make_manifest(version, summary, package, checksum, size, signed_at=None, expires_days=None, min_supported=None):
    """0.1.0: signed_at (UTC, завжди), expires_at = signed_at + expires_days (якщо задано), min_supported_version."""
    signed = int(time.time()) if signed_at is None else int(signed_at)
    m = {"format": 1, "app": U.APP, "version": version, "summary": summary, "package": package, "sha256": checksum,
         "size": size, "signed_at": U.fmt_utc(signed)}
    if expires_days:
        m["expires_at"] = U.fmt_utc(signed + int(expires_days) * 86400)
    if min_supported:
        U.version_key(min_supported)
        if U.version_key(min_supported) > U.version_key(version):
            raise ValueError(f"min_supported_version {min_supported} більша за версію релізу {version}")
        m["min_supported_version"] = min_supported
    return (json.dumps(m, ensure_ascii=False, indent=2) + "\n").encode("utf-8")


def _published_version(folder):
    p = os.path.join(folder, U.MANIFEST)
    if not os.path.isfile(p):
        return None
    try:
        with open(p, "rb") as fh:
            raw = fh.read()
    except OSError:
        return None
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except (ValueError, UnicodeDecodeError):
        data = None
    if isinstance(data, dict) and data.get("app") != U.APP:
        # 0.1.0: маніфест іншої програми (напр. попередника в тій самій мережевій папці) не перезаписується
        raise FileExistsError(f"У папці {folder} уже є {U.MANIFEST} іншої програми (app={data.get('app')!r}); "
                              f"оберіть окрему папку для {U.APP}")
    try:
        return U.parse_manifest(raw)["version"]
    except U.UpdateError:
        return None                                        # старий/пошкоджений маніфест буде замінено


def _atomic_copy(src, folder, name):
    fd, tmp = tempfile.mkstemp(prefix=f".{name}-", suffix=".tmp", dir=folder)
    os.close(fd)
    try:
        shutil.copyfile(src, tmp)
        os.replace(tmp, os.path.join(folder, name))
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)


def mirror_to_folder(release_dir, folder, version, package):
    """Копіює реліз у папку оновлень: спершу пакет, потім підпис і маніфест (атомарна заміна кожного файла)."""
    os.makedirs(folder, exist_ok=True)
    published = _published_version(folder)
    if published and U.version_key(version) < U.version_key(published):
        raise ValueError(f"У папці вже опубліковано новішу версію {published}; {version} не публікується")
    existing = os.path.join(folder, package)
    if os.path.isfile(existing) and sha256_file(existing) != sha256_file(os.path.join(release_dir, package)):
        raise FileExistsError(f"У папці вже є {package} з іншим вмістом; номер версії має бути унікальним")
    _atomic_copy(os.path.join(release_dir, package), folder, package)
    _atomic_copy(os.path.join(release_dir, U.SIGNATURE), folder, U.SIGNATURE)
    _atomic_copy(os.path.join(release_dir, U.MANIFEST), folder, U.MANIFEST)


def publish(key_path, package_dir=DEFAULT_PACKAGE_DIR, out_dir=DEFAULT_OUT, folder=None, version=VERSION,
            passphrase=None, keys=None, summary=None, repo_root=ROOT, expires_days=None, min_supported=None):
    """-> папка релізу з latest.json, latest.json.sig, FoilCast-<версія>.zip."""
    U.version_key(version)
    summary = summary if summary is not None else release_summary(version)
    if not summary:
        raise ValueError(f"Для версії {version} немає короткого опису в engine/history.py")
    check_build(package_dir)
    key = load_private_key(key_path, passphrase, repo_root)
    keys = U.load_trusted_keys() if keys is None else keys
    release_dir = os.path.join(out_dir, version)
    package = f"{U.APP}-{version}.zip"
    os.makedirs(out_dir, exist_ok=True)
    work = tempfile.mkdtemp(prefix=f".{version}-", dir=out_dir)
    try:
        pkg = os.path.join(work, package)
        build_package(package_dir, pkg)
        mb = make_manifest(version, summary, package, sha256_file(pkg), os.path.getsize(pkg),
                           expires_days=expires_days, min_supported=min_supported)
        sb = sign_bytes(mb, key)
        U.verify_signature(mb, sb, keys)                   # ключ має бути вшитий у програму, інакше клієнти відхилять
        U.parse_manifest(mb)
        with open(os.path.join(work, U.MANIFEST), "wb") as fh:
            fh.write(mb)
        with open(os.path.join(work, U.SIGNATURE), "wb") as fh:
            fh.write(sb)
        if os.path.isdir(release_dir):
            shutil.rmtree(release_dir)
        os.replace(work, release_dir)
    except Exception:
        shutil.rmtree(work, ignore_errors=True)
        raise
    if folder:
        mirror_to_folder(release_dir, folder, version, package)
    return release_dir


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    ap = argparse.ArgumentParser(description="Підписаний реліз FoilCast для GitHub Release і папки оновлень")
    ap.add_argument("--key", required=True, help="приватний ключ Ed25519 (PEM) поза репозиторієм")
    ap.add_argument("--passphrase-env", help="змінна середовища з паролем ключа")
    ap.add_argument("--package-dir", default=DEFAULT_PACKAGE_DIR)
    ap.add_argument("--out", default=DEFAULT_OUT, help="куди покласти файли релізу (стандартно dist\\release)")
    ap.add_argument("--folder", help="папка оновлень (локальна або мережева) — дзеркало релізу")
    ap.add_argument("--expires-days", type=int, help="строк дії маніфесту, днів (необов'язково; після нього клієнти відхиляють)")
    ap.add_argument("--min-supported", help="мінімальна версія, з якої дозволено автооновлення (старші — лише вручну)")
    a = ap.parse_args(argv)
    pw = os.environ.get(a.passphrase_env) if a.passphrase_env else None
    try:
        rel = publish(a.key, a.package_dir, a.out, a.folder, passphrase=pw,
                      expires_days=a.expires_days, min_supported=a.min_supported)
    except (OSError, ValueError, TypeError, U.UpdateError) as exc:
        print(f"[ПОМИЛКА] {exc}", file=sys.stderr)
        return 1
    print(f"Реліз {VERSION} підписано: {rel}")
    print("GitHub: створіть Release з тегом v" + VERSION + " і додайте ВСІ три файли з цієї папки "
          f"(latest.json, latest.json.sig, {U.APP}-{VERSION}.zip). Приклад для gh CLI:")
    print(f'  gh release create v{VERSION} "{rel}\\latest.json" "{rel}\\latest.json.sig" "{rel}\\{U.APP}-{VERSION}.zip"')
    if a.folder:
        print(f"Папку оновлень оновлено: {a.folder}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
