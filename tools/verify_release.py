"""Verify a downloaded FoilCast release: Ed25519 signature of SHA256SUMS, then the SHA-256 of every listed file.

    python tools/verify_release.py --dir <download folder> [--pubkey KEY.pub]

Trusted keys: foilcast/update_keys.json of this source tree (or --pubkey: base64 of a 32-byte Ed25519 public key).
Exit code 0 = signature valid and all hashes match. No network access."""
import argparse
import base64
import hashlib
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

from foilcast.engine import updates as U  # noqa: E402

SUMS, SUMS_SIG = "SHA256SUMS", "SHA256SUMS.sig"


def sha256_file(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def parse_sums(data):
    out = {}
    for line in data.decode("utf-8").splitlines():
        if not line.strip():
            continue
        digest, name = line.split(None, 1)
        name = name.lstrip("*").strip()
        if "/" in name or "\\" in name or name in ("", ".", ".."):
            raise ValueError(f"bad file name in {SUMS}: {name!r}")
        out[name] = digest.lower()
    return out


def verify(folder, keys):
    """-> list of (status, file, note); raises U.UpdateError for a bad signature."""
    with open(os.path.join(folder, SUMS), "rb") as fh:
        sums = fh.read()
    with open(os.path.join(folder, SUMS_SIG), "rb") as fh:
        sig = fh.read()
    kid = U.verify_signature(sums, sig, keys)
    rows = [("PASS", SUMS_SIG, f"Ed25519, key {kid}")]
    for name, digest in parse_sums(sums).items():
        p = os.path.join(folder, name)
        if not os.path.isfile(p):
            rows.append(("FAIL", name, "missing"))
        elif sha256_file(p) != digest:
            rows.append(("FAIL", name, "SHA-256 mismatch"))
        else:
            rows.append(("PASS", name, digest[:16] + "…"))
    return rows


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("--dir", required=True)
    ap.add_argument("--pubkey", help="file with a base64 Ed25519 public key (instead of foilcast/update_keys.json)")
    a = ap.parse_args(argv)
    if a.pubkey:
        with open(a.pubkey, encoding="ascii") as fh:
            raw = base64.b64decode(fh.read().strip())
        keys = {U.key_id(raw): raw}
    else:
        keys = U.load_trusted_keys()
    try:
        rows = verify(a.dir, keys)
    except (OSError, ValueError, U.UpdateError) as exc:
        print(f"FAIL: {exc}")
        return 1
    for st, name, note in rows:
        print(f"{st:5} {name}  {note}")
    bad = [r for r in rows if r[0] != "PASS"]
    print("RESULT: " + ("PASS" if not bad else "FAIL"))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
