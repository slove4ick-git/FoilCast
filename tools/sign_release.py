"""Офлайн-підпис маніфесту оновлення: latest.json -> latest.json.sig (Ed25519).

    python tools/sign_release.py <папка>\\latest.json --key <keys>\\foilcast-update-<id>.pem [--passphrase-env NAME]

Підписуються точні байти файла. Приватний ключ із папки вихідного коду не приймається."""
import argparse
import base64
import json
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
from tools.gen_keys import inside  # noqa: E402


def load_private_key(path, passphrase=None, repo_root=ROOT):
    from cryptography.hazmat.primitives import serialization
    from cryptography.hazmat.primitives.asymmetric.ed25519 import Ed25519PrivateKey
    if inside(path, repo_root):
        raise ValueError("Приватний ключ лежить у папці вихідного коду — перенесіть його поза репозиторій")
    with open(path, "rb") as fh:
        key = serialization.load_pem_private_key(fh.read(), password=passphrase.encode("utf-8") if passphrase else None)
    if not isinstance(key, Ed25519PrivateKey):
        raise ValueError("Ключ не Ed25519")
    return key


def sign_bytes(data, key):
    from cryptography.hazmat.primitives import serialization
    from foilcast.engine.updates import key_id
    pub = key.public_key().public_bytes(serialization.Encoding.Raw, serialization.PublicFormat.Raw)
    sig = {"format": 1, "key_id": key_id(pub), "signature": base64.b64encode(key.sign(data)).decode("ascii")}
    return (json.dumps(sig, indent=1) + "\n").encode("ascii")


def sign_file(manifest_path, key_path, passphrase=None, repo_root=ROOT):
    key = load_private_key(key_path, passphrase, repo_root)
    with open(manifest_path, "rb") as fh:
        data = fh.read()
    out = manifest_path + ".sig"
    with open(out, "wb") as fh:
        fh.write(sign_bytes(data, key))
    return out


def main(argv=None):
    for stream in (sys.stdout, sys.stderr):
        try:
            stream.reconfigure(encoding="utf-8", errors="replace")
        except AttributeError:
            pass
    ap = argparse.ArgumentParser(description="Підписати latest.json (Ed25519)")
    ap.add_argument("manifest")
    ap.add_argument("--key", required=True)
    ap.add_argument("--passphrase-env")
    a = ap.parse_args(argv)
    try:
        out = sign_file(a.manifest, a.key, os.environ.get(a.passphrase_env) if a.passphrase_env else None)
    except (OSError, ValueError, TypeError) as exc:
        print(f"[ПОМИЛКА] {exc}", file=sys.stderr)
        return 1
    print(f"Підпис: {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
