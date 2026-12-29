# Releasing FoilCast

A release contains exactly these seven GitHub Release assets:

| File | What |
|---|---|
| `FoilCast-<v>-windows-portable.zip` | PyInstaller build plus README, license, docs and synthetic demo |
| `FoilCast_Source_v<v>.zip` | source without user data, builds, caches or secrets |
| `FoilCast-<v>.zip`, `latest.json`, `latest.json.sig` | app package and signed updater manifest |
| `SHA256SUMS`, `SHA256SUMS.sig` | hashes of the release files and their Ed25519 signature |

`RELEASE_REPORT.md` and the local SHA report are not uploaded. The private key is never added to Git, CI or a GitHub
Release. The public key must already be committed in `foilcast/update_keys.json`.

## Windows maintainer workflow (PowerShell 5.1)

Set `FOILCAST_KEY` to the existing offline Ed25519 private-key file and `FOILCAST_VENV` to the approved project venv
in the current PowerShell session. Do not put either value in the repository. Then use these two commands:

```powershell
.\tools\release.ps1 -Mode Draft -KeyPath $env:FOILCAST_KEY -VenvPath $env:FOILCAST_VENV
.\tools\release.ps1 -Mode Publish
```

### Draft

Draft mode:

1. Requires a clean worktree, `HEAD` equal to freshly fetched `origin/main`, and a successful `ci` run on `main` for
   that exact SHA.
2. Reads the version from `foilcast/engine/__init__.py`, checks it is not already published, and requires the explicit
   existing key to match a public key already in the committed keyring. It never generates or registers a key.
3. Reports installed package versions and runs `pip check`. If `requirements.txt` or `requirements-build.txt` changed
   since the latest stable release, it runs the standard `01_install_dependencies.bat` installer in the selected venv.
4. Runs `09_make_release.bat` with the explicit key, then verifies the resulting package with
   `tools/verify_release.py`. It records the source SHA and hashes of the seven assets in an ignored local report.
5. Creates or reuses an annotated tag on that SHA and creates or continues a GitHub draft. Matching existing assets are
   reused and missing assets are uploaded; an asset with an unexpected name or hash stops the process. Nothing is
   overwritten and the release remains a draft.
6. Extracts and opens the packaged `FoilCast.exe`. Complete one manual report using the synthetic data in
   `demo/synthetic_eu_eur`, then confirm the result. Qt offscreen tests are not a manual GUI check.

If a Draft run is interrupted, rerun it from the same clean `main` SHA. The local report, signed package, tag and draft
must agree; mismatches stop rather than rebuild or overwrite. A tag pointing at another commit also stops.

### Publish

Run Publish only after the owner has manually checked the opened EXE and confirmed the report. It does not rebuild or
sign. It verifies the local report, tag commit, all seven draft asset hashes and the draft status, changes the release
to stable Latest, then checks the unauthenticated public `https://api.github.com/repos/slove4ick-git/FoilCast/releases/latest`
endpoint. It never overwrites a published release.

After publication, separately test installing the new version from a copy of the previous portable release. This check
is not implied by release creation or CI.

## CI rehearsal (unsigned)

The manual `release-dry-run` workflow builds an unsigned Windows portable ZIP and source ZIP. It checks their structure,
entry points and public contents. This artifact has no publisher signature and is not a release.

## Users: verify a download

`python tools/verify_release.py --dir <folder with the downloaded files>` (or `--pubkey KEY.pub`), or compare
`certutil -hashfile FILE SHA256` with `SHA256SUMS` and verify its signature using the source.
