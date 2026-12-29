"""Створення пари ключів Ed25519 для підпису оновлень FoilCast (офлайн).

    python tools/gen_keys.py --private-dir <keys>            [--passphrase-env FOILCAST_KEY_PASS] [--no-register]

* Приватний ключ записується ЛИШЕ поза репозиторієм (папка всередині вихідного коду відхиляється) — PEM PKCS#8,
  за бажанням зашифрований паролем зі змінної середовища.
* Відкритий ключ додається до foilcast/update_keys.json (кілька ключів = ротація). Цей файл іде у збірку програми:
  оновлення, підписані ключем, якого немає у файлі, програма відхиляє.
Мережа не використовується."""
import argparse
import base64
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
KEYS_FILE = os.path.join(ROOT, "foilcast", "update_keys.json")


def inside(path, root):
    path, root = os.path.normcase(os.path.realpath(path)), os.path.normcase(os.path.realpath(root))
    try:
        return os.path.commonpath((path, root)) == root
    except ValueError:
        return False


def register_public_key(public_raw, keys_file=KEYS_FILE, comment=""):
    from foilcast.engine.updates import key_id
    data = {"keys": []}
    if os.path.isfile(keys_file):
        with open(keys_file, encoding="utf-8-sig") as fh:
            data = json.load(fh)
    b64 = base64.b64encode(public_raw).decode("ascii")
    if not any(k.get("public_key") == b64 for k in data.get("keys", [])):
        data.setdefault("keys", []).append({"id": key_id(public_raw), "public_key": b64, "comment": comment})
    with open(keys_file, "w", encoding="utf-8", newline="\n") as fh:
        json.dump(data, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    return key_id(public_raw)


def generate(private_dir, passphrase=None, register=True, keys_file=KEYS_FILE, repo_root=ROOT, comment=""):
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
    from foilcast.engine.updates import key_id
    if not private_dir:
        raise ValueError("Вкажіть --private-dir: папку для приватного ключа поза репозиторієм")
    if inside(private_dir, repo_root):
        raise ValueError("Приватний ключ не можна зберігати всередині вихідного коду: оберіть папку поза репозиторієм")
    os.makedirs(private_dir, exist_ok=True)
    key = Ed25519PrivateKey.generate()
    pub = key.public_key().public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw)
    kid = key_id(pub)
    enc = (serialization.BestAvailableEncryption(passphrase.encode("utf-8")) if passphrase else serialization.NoEncryption())
    pem = key.private_bytes(serialization.Encoding.PEM, serialization.PrivateFormat.PKCS8, enc)
    path = os.path.join(private_dir, f"foilcast-update-{kid}.pem")
    if os.path.exists(path):
        raise FileExistsError(path)
    fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    with os.fdopen(fd, "wb") as fh:
        fh.write(pem)
    with open(os.path.join(private_dir, f"foilcast-update-{kid}.pub"), "w", encoding="ascii") as fh:
        fh.write(base64.b64encode(pub).decode("ascii") + "\n")
    if register:
        register_public_key(pub, keys_file, comment)
    return kid, path


def register_existing(pem_path, passphrase=None, keys_file=KEYS_FILE, comment=""):
    """0.1.0: додати відкритий ключ наявного приватного ключа (PEM) у файл довірених ключів (ідемпотентно). -> key_id."""
    public_raw = _public_from_private(pem_path, passphrase)
    return register_public_key(public_raw, keys_file, comment)


def _public_from_private(pem_path, passphrase=None):
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
    with open(pem_path, "rb") as fh:
        key = serialization.load_pem_private_key(fh.read(), password=passphrase.encode("utf-8") if passphrase else None)
    if not isinstance(key, Ed25519PrivateKey):
        raise ValueError("Ключ не Ed25519")
    return key.public_key().public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw)


def verify_existing(pem_path, passphrase=None, keys_file=KEYS_FILE):
    """Перевірити наявний Ed25519-ключ проти committed keyring без запису у файл. -> key_id."""
    if inside(pem_path, ROOT):
        raise ValueError("Приватний ключ має бути поза папкою вихідного коду")
    from foilcast.engine.updates import key_id, load_trusted_keys
    public_raw = _public_from_private(pem_path, passphrase)
    kid = key_id(public_raw)
    if load_trusted_keys(keys_file).get(kid) != public_raw:
        raise ValueError(f"Відкритого ключа {kid} немає у {keys_file}")
    return kid


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    ap = argparse.ArgumentParser(description="Пара ключів Ed25519 для підпису оновлень FoilCast")
    ap.add_argument("--private-dir", help="папка для приватного ключа ПОЗА репозиторієм (новий ключ)")
    ap.add_argument("--register-existing", metavar="PEM", help="не створювати ключ, а додати відкритий ключ наявного PEM")
    ap.add_argument("--check-existing", metavar="PEM", help="перевірити, що публічний ключ PEM уже є у keyring (без запису)")
    ap.add_argument("--passphrase-env", help="назва змінної середовища з паролем для приватного ключа")
    ap.add_argument("--no-register", action="store_true", help="не додавати відкритий ключ у foilcast/update_keys.json")
    ap.add_argument("--keys-file", default=KEYS_FILE,
                    help="куди додати відкритий ключ (типово foilcast/update_keys.json; для власної установки — "
                         "<папка програми>/update_keys.local.json)")
    ap.add_argument("--comment", default="", help="примітка до ключа (напр. дата, власник)")
    a = ap.parse_args(argv)
    pw = os.environ.get(a.passphrase_env) if a.passphrase_env else None
    if a.passphrase_env and not pw:
        print(f"[ПОМИЛКА] змінна {a.passphrase_env} порожня", file=sys.stderr)
        return 1
    if a.register_existing:
        try:
            kid = register_existing(a.register_existing, pw, a.keys_file, a.comment)
        except (OSError, ValueError, TypeError) as exc:
            print(f"[ПОМИЛКА] {exc}", file=sys.stderr)
            return 1
        print(f"Відкритий ключ {kid} є у {a.keys_file}.")
        return 0
    if a.check_existing:
        try:
            kid = verify_existing(a.check_existing, pw, a.keys_file)
        except (OSError, ValueError, TypeError) as exc:
            print(f"[ПОМИЛКА] {exc}", file=sys.stderr)
            return 1
        print(f"Наявний ключ {kid} відповідає відкритому ключу у {a.keys_file}.")
        return 0
    if not a.private_dir:
        print("[ПОМИЛКА] вкажіть --private-dir або --register-existing", file=sys.stderr)
        return 1
    try:
        kid, path = generate(a.private_dir, pw, not a.no_register, keys_file=a.keys_file, comment=a.comment)
    except (OSError, ValueError) as exc:
        print(f"[ПОМИЛКА] {exc}", file=sys.stderr)
        return 1
    print(f"Ключ {kid}: приватний — {path} (зберігайте окремо, зробіть резервну копію)")
    if not a.no_register:
        print(f"Відкритий ключ додано у {a.keys_file}.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
