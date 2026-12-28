# Third-party components

FoilCast itself is licensed under the Apache License 2.0 (see `LICENSE`). It uses the components below.
Licenses of the **exact installed versions** must be re-checked before every release (status column).

| Component | Used for | License (as declared by the project) | Status |
|---|---|---|---|
| openpyxl 3.1.x | read / write `.xlsx` | MIT | metadata of 3.1.5 checked |
| et_xmlfile | dependency of openpyxl | MIT | metadata of 2.0.0 checked |
| xlrd 2.x | read legacy `.xls` | BSD | metadata of 2.0.2 checked |
| PySide6-Essentials (Qt for Python) 6.8+ | GUI (QtCore, QtGui, QtWidgets) | LGPL-3.0 / GPL-3.0 / commercial (Qt) | **to verify** against the installed version |
| PyInstaller 6.15+ | build of the portable folder (build-time only) | GPL-2.0-or-later with an exception for bundled applications | **to verify** |
| cryptography 42–50 | Ed25519 signature check of updates and releases | Apache-2.0 OR BSD-3-Clause | metadata of 50.0.0 checked |
| cffi | dependency of cryptography | MIT-0 (as declared in 2.1.1 metadata) | metadata of 2.1.1 checked |
| pycparser | dependency of cffi | BSD-3-Clause | metadata of 3.12 checked |
| Python | runtime (bundled in the portable build) | PSF License | **to verify** |

## LGPL note (PySide6 / Qt)

The portable build is a PyInstaller *onedir* folder: Qt and PySide6 are shipped as separate library files inside
`_internal/`, so they can be replaced by the user. When distributing the portable build, include the LGPL-3.0
text and a notice that the application uses Qt for Python under the LGPL. Whether this satisfies the LGPL
for a specific distribution channel has **not** been reviewed by a lawyer; do not treat this file as legal advice.

## Fonts

| Component | Used for | License | Status |
|---|---|---|---|
| FoilCast Noto Sans SC (subset of Noto Sans CJK SC) — `assets/fonts/NotoSansSC-Subset-Regular.otf` | Chinese text in the GUI and in the HTML report | SIL Open Font License 1.1 | details in `assets/fonts/FONT-LICENSE.md`; include the OFL text in the portable build |
