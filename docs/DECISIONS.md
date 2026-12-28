# Project decisions (0.1.0)

Decisions taken by the maintainer before the first public release. Each row says where it is implemented and what is still open.

| # | Question | Decision | Implemented in | Open |
|---|---|---|---|---|
| 1 | Storage of orders typed in the program | **CSV (UTF-8)** in `data/` is the system of record (with `.bak` copies); **JSON** is the exchange format; no SQLite in 0.1 | `foilcast/gui/data_entry.py`, `foilcast/importers/`, [`TEMPLATES.md`](TEMPLATES.md) | revisit only if concurrent editing by several users is required |
| 2 | Data model | Python **`dataclasses`**; no Pydantic (smaller build, no extra dependency) | `foilcast/model/records.py` | — |
| 3 | Signature of updates | **Ed25519 is mandatory for both `folder` and `github`**; there is no setting that disables it. An administrator manages trusted public keys (`update_keys.json`), not the check itself | `foilcast/engine/updates.py`, `tests/update_test.py` | official publisher key not generated yet (`foilcast/update_keys.json` is empty); an installation may trust its own key via `update_keys.local.json` ([`UPDATES.md`](UPDATES.md)) |
| 4 | Release artifacts | Every release publishes **both** the portable Windows build (ZIP with `FoilCast.exe`) **and** the source ZIP, plus `SHA256SUMS` and its signature | `tools/make_release.py`, `tools/verify_release.py`, [`RELEASE.md`](RELEASE.md) | the real portable ZIP must be built on Windows |
| 5 | Chinese (zh-CN) | Copilot draft, **marked “needs native-speaker review”** in the program and in README; reviewed by a native speaker with finance/logistics background using `tools/zh_review.py` | `foilcast/locales/review/zh_CN.json`, [`I18N.md`](I18N.md) | reviewer not assigned |
| 6 | Support | GitHub **Issues** for bugs and concrete proposals, **Discussions** for questions, private advisory for vulnerabilities; languages **uk / en** (Chinese accepted, answered in English); **no SLA** | [`SUPPORT.md`](../SUPPORT.md), `.github/ISSUE_TEMPLATE/` | enable Discussions in the repository settings |
| 7 | Input profile of the original installation | The public repository ships only a **generalised** profile `example_ua_two_row` (neutral names). The exact profile of a real installation is a **private** file `<program folder>/profiles/<id>.json` that `extends` the public one; it is never committed (`.gitignore`, source ZIP filter, scan). Old setting `input_profile = legacy_ua_1c` without a private file falls back to `example_ua_two_row` | `foilcast/engine/profile.py` (`RENAMED`, `canonical_id`, `uses_legacy_orders_workbook`), `tests/profile_test.py` (`PrivateProfileTests`) | — |

## Already implemented (checked again)

- Manifest fields of plan 2.4 — `signed_at`, `expires_at`, `min_supported_version` — are written by `tools/publish_release.py`
  (`--expires-days`, `--min-supported`) and checked by the program (`tests/update_test.py`).
- Optional payment triggers per part: *Settings → Advanced → «From which event to count payment parts»* or `settings.json → zayavky.payment_triggers.<adv1|adv2|rest>`
  (`event`: `default` | order | advance1_paid | production | shipment | hub_arrival | dispatch | delivery, `days` −365…365).
  `default` keeps the current rules ([`BUSINESS.md`](BUSINESS.md), `tests/phase6b_test.py`).

- One-command Windows release: `09_make_release.bat` (key → build → signed release); `tools/gen_keys.py --register-existing`.
- One-command GitHub setup: `tools/setup_github.ps1` (repository, Issues, Discussions, branch protection, CODEOWNERS check).
- Phase 0, Python part on Windows (27.12.2026): see [`PHASE0_BASELINE.md`](PHASE0_BASELINE.md).

## Still manual (outside the build container)

- Phase 0, rest: `FoilCast.exe` build and start, the reference on real data (`05_create_reference.bat`), opening the report in Excel.
- Windows build of the portable ZIP, start of `FoilCast.exe`, GUI in all three languages, WPS.
- Running `09_make_release.bat` (creates the publisher key on first run and signs the release).
- Availability of the name “FoilCast” (GitHub, PyPI, trademarks).
- GitHub: running `tools/setup_github.ps1 -Owner slove4ick-git` (the owner in `CODEOWNERS`; the same account owns your other private repositories).
- Review of zh-CN by a native speaker.
