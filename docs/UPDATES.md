# Program updates (0.9.0, phase 8)

The portable build checks the public GitHub release feed in the background by default, without an authentication token.
The default repository is configured in `foilcast/engine/settings.py`; the GUI and updater read it from settings.
Users can explicitly select `off` or use a folder source instead.

Automatic checks run at startup and every four hours on a portable build. They run asynchronously: an unavailable
network or a repository with no published release does not block report processing and is never treated as proof that
the installed version is current. Automatic errors are logged; a manual check reports the failure.

## Settings (`settings.json` or *Settings → Program updates*)

```json
"update": {"mode": "folder", "folder_path": "\\\\<server>\\<share>\\FoilCast", "github_repo": "", "auto_check": true}
```

| mode | source | network |
|---|---|---|
| `off` | none | — |
| `folder` | local or network folder with the release files | none (LAN only) |
| `github` | `releases/latest` of the public repository `owner/name`, HTTPS, no token | internet |

`auto_check`: check at start and every 4 hours; otherwise only with the *Check for updates* button.

## What a release is

Optional manifest fields (0.1.0): `signed_at` (UTC `YYYY-MM-DDTHH:MM:SSZ`, always written by `tools/publish_release.py`);
`expires_at` (`--expires-days N`) — after it the program refuses the manifest ("expired"); `min_supported_version`
(`--min-supported X.Y.Z`) — older installations are told to install the new version **manually** and nothing is
downloaded. A `signed_at` more than one day in the future is refused (wrong PC clock or forged date).

Three files, identical for a GitHub Release and a folder:

| file | content |
|---|---|
| `latest.json` | `{"format":1, "app":"FoilCast", "version", "summary", "package", "sha256", "size", "signed_at"}` + optional `"expires_at"`, `"min_supported_version"` |
| `latest.json.sig` | `{"format":1, "key_id", "signature"}` — Ed25519 over the exact bytes of `latest.json` |
| `FoilCast-<version>.zip` | the portable build (`FoilCast.exe`, `FoilCast_DEBUG.exe`, `FoilCastUpdater.exe`, `_internal/`) |

The program accepts an update only if: the signature is valid for a key listed in `foilcast/update_keys.json`
(built into the program), the manifest is well-formed, the version is newer than the installed one, the downloaded
package has exactly the signed size and SHA-256. Then it shows the version and the summary and asks the user;
`FoilCastUpdater.exe` replaces the files, keeps a backup of the previous version (`.foilcast-update-backup-*`, the last
one is kept) and rolls back on failure. Settings, input, output and logs are not touched.

GitHub specifics: draft and pre-release are not offered; every asset must be under
`https://github.com/<owner>/<name>/releases/download/`; downloads may be redirected only to GitHub hosts
(`*.githubusercontent.com`); anonymous rate limit → a clear message with the reset time.

**Old unsigned folders (≤ 0.8.0, `releases/<v>/FoilCast.zip` without `latest.json.sig`) are not accepted.**
Version 0.9.0 itself must be installed manually once.

## Publisher: keys and release

1. Once: `python tools/gen_keys.py --private-dir <keys> [--passphrase-env FOILCAST_KEY_PASS]`.
   The private key (`foilcast-update-<id>.pem`) is written only **outside** the source folder; keep a backup offline.
   The public key is added to `foilcast/update_keys.json` → rebuild the program (`03_build_portable_exe.bat`).
   With an empty `update_keys.json` the program accepts no update at all.
2. Each release: change `VERSION` + `engine/history.py`, build, then
   `06_publish_update.bat "<keys>\foilcast-update-<id>.pem" ["\\<server>\<share>\FoilCast"]`
   (= `python tools/publish_release.py --key … [--folder …]`). Result: `dist\release\<version>\` with the three files
   (upload all three to a GitHub Release with tag `v<version>`) and, with `--folder`, the same files in the update folder
   (package first, then signature and manifest; a newer version already in the folder is never overwritten).
3. Key rotation: generate a new key, ship a build containing **both** public keys, then sign with the new key; remove
   the old key from `update_keys.json` in a later build. A lost or leaked key: remove it from `update_keys.json` and
   ship the build manually.

## Folder mirror without internet for employees

The administrator downloads the three files of a GitHub Release and puts them into a shared folder
(e.g. `\\<server>\<share>\FoilCast`); employees use `mode = folder`. Users need read access only; the signature is checked
the same way as for GitHub, so a writable share does not let anyone inject a package without the private key.

## Own update folder of an installation (administrator key)

An administrator who publishes builds to an internal folder may trust an **additional** public key without rebuilding the
program: put `update_keys.local.json` (same format as `foilcast/update_keys.json`) next to `FoilCast.exe`.
Create it with `tools/gen_keys.py --private-dir <keys outside the repository> --keys-file <program folder>/update_keys.local.json`.
The signature check stays mandatory; the file only adds keys. It is not part of the update package, so updates do not
replace it, and it is excluded from the repository and the source ZIP.

## Write permission (Program Files)

The updater writes into the program folder. A portable folder in the user profile (e.g. `%LOCALAPPDATA%\FoilCast`,
`<disk>\Programs\FoilCast`) needs no elevation. If FoilCast is placed in `%ProgramFiles%\…`, a normal user cannot write
there: the program detects this **before** downloading and asks to run FoilCast as administrator for the update or to
move the folder. Not tested on a real Windows installation in this phase (manual check).
