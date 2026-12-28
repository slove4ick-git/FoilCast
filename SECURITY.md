# Security policy

## Supported versions

FoilCast is in early releases (0.x). Only the latest release receives fixes.

## Reporting a vulnerability

Please do **not** open a public issue for security problems. Use GitHub's private vulnerability reporting
("Security" tab -> "Report a vulnerability") of this repository. If it is not available, open an issue that
only asks the maintainers for a private contact channel and contains no details.

## Data handling

- The application is offline-first: it reads the files you select and writes results to the output folder.
- Never attach real stock, consumption or supplier data to issues. Use the synthetic examples.
- No telemetry and no upload of user files or reports. The unauthenticated HTTPS update check for public release metadata
  is enabled by default and can be turned off in Settings; GitHub receives ordinary connection metadata.
- Updates: `off` / local folder / GitHub. A release is accepted only if `latest.json` is signed (Ed25519) by a key
  built into the program (`foilcast/update_keys.json`), the version is newer and the package matches the signed
  SHA-256 and size; installation needs the user's consent and keeps a backup (`docs/UPDATES.md`).
- Release files are listed in `SHA256SUMS`, signed as `SHA256SUMS.sig`; verify with `tools/verify_release.py`.
- Private signing keys are kept offline, outside the repository; the tools refuse a key inside the source folder.
- Every push runs a secret / personal-path / internal-name scan (`tools/scan_public.py --strict`).
