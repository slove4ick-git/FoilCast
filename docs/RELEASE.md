# Releasing FoilCast

A release = files on a GitHub Release (and, optionally, the same update files in a company folder):

| File | What |
|---|---|
| `FoilCast-<v>-windows-portable.zip` | the real PyInstaller build + README, LICENSE, docs, demo |
| `FoilCast_Source_v<v>.zip` | source without data, builds, caches or secrets |
| `FoilCast-<v>.zip`, `latest.json`, `latest.json.sig` | package and signed manifest for the program's own updater |
| `SHA256SUMS`, `SHA256SUMS.sig` | hashes of all files and their Ed25519 signature |
| `RELEASE_REPORT.md` | PASS / FAIL / NOT RUN of every check (attach to the release notes, not as an asset) |

## Steps (maintainer, Windows)

**Short way (0.1.0):** `09_make_release.bat` does steps 3–5 in one go: finds or creates the key in
`%USERPROFILE%\FoilCast_keys`, registers its public key in `foilcast/update_keys.json`, builds the portable folder
(`03_build_portable_exe.bat`, including the EXE self-test) and runs `tools/make_release.py`. Commit the changed
`foilcast/update_keys.json` (public key only) and back up the key folder offline.

1. Version: `foilcast/engine/__init__.py` (`VERSION`) and the first entry of `foilcast/engine/history.py`; `python tools/gen_changelog.py`.
2. Green CI on `main` (all jobs, including *Windows portable build*).
3. Once per maintainer: `python tools/gen_keys.py --private-dir <offline folder>`; commit the updated
   `foilcast/update_keys.json` **before** building (the build must contain the public key).
4. Build on Windows: `04_selftest.bat`, then `03_build_portable_exe.bat` → `dist\FoilCast`. Start `FoilCast.exe` once by hand.
5. `python tools/make_release.py --key <offline folder>\foilcast-update-<id>.pem` → `dist\public\<v>\`.
   The tool unpacks every ZIP into a clean folder and checks structure, entry points, strict public scan (no secrets,
   keys, personal paths, real names), runs the command line on the synthetic demo, starts `FoilCast_DEBUG.exe --version`
   and `--selftest` (Windows), writes `SHA256SUMS` + signature and verifies them. It fails on any FAIL.
6. Tag and publish (example with GitHub CLI):

       git tag -s v<v> -m "FoilCast <v>" && git push origin v<v>
       gh release create v<v> --title "FoilCast <v>" --notes-file CHANGE_SUMMARY.md dist\public\<v>\*.zip dist\public\<v>\latest.json* dist\public\<v>\SHA256SUMS*

7. Optional company mirror: copy `latest.json`, `latest.json.sig`, `FoilCast-<v>.zip` into the update folder
   (`06_publish_update.bat` does the same from the build).

The private key never goes to CI or to the repository; CI builds an **unsigned** portable artifact only.

## CI rehearsal (unsigned)

Run the manual `release-dry-run` workflow to build a Windows portable ZIP and a source ZIP. It extracts both into
clean folders, checks their structure and entry points, rejects logs, output folders and private-key/local files,
runs `python tools/scan_public.py --strict` against the extracted source tree, and attaches both ZIPs plus
`SHA256SUMS` as an artifact. This artifact is **unsigned**: CI has no private key and does not sign it. It is not a
release and must not be published as one.

The owner performs signing locally with the private key kept offline:
`python tools/make_release.py --key <offline folder>\foilcast-update-<id>.pem`. The private key must never be added
to CI or the repository.

## Users: verify a download

`python tools/verify_release.py --dir <folder with the downloaded files>` (or `--pubkey KEY.pub`), or compare
`certutil -hashfile FILE SHA256` with `SHA256SUMS` and check the signature on a PC with the source.
