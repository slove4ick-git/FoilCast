# Repository settings (maintainer)

These are GitHub settings, not files; set them once when the repository is created or made public.

## Protected `main`

*Settings → Branches → Add branch ruleset* (or classic *branch protection rule*) for `main`:

- Require a pull request before merging; at least **1 approval**; **require review from Code Owners** (`.github/CODEOWNERS`).
- Dismiss stale approvals when new commits are pushed.
- Require status checks to pass: `secret / personal-data scan (strict)`, `engine tests (Linux, headless, synthetic data)`,
  `GUI tests (Qt offscreen, Linux)`, `Windows portable build (PyInstaller onedir)`; require branches to be up to date.
- Require linear history; block force pushes and deletion; include administrators.
- Restrict who can push to `main` to the maintainers; everyone else works through pull requests from forks or branches.

With the GitHub CLI (equivalent, run by an administrator):

    gh api -X PUT repos/<owner>/<repo>/branches/main/protection --input docs/branch-protection.json

### One command (0.1.0)

    powershell -ExecutionPolicy Bypass -File tools\setup_github.ps1 -Owner <github-login> [-Public]

Creates the repository from the source folder if missing (private by default) and pushes `main`, enables Issues and
Discussions, applies `docs/branch-protection.json` and checks that `.github/CODEOWNERS` names the owner. Prints
PASS/FAIL per step. Branch protection for a **private** repository needs a paid plan; on GitHub Free it works after
the repository is made public.

## Other settings

- *Settings → Actions → General*: workflow permissions **read-only**; do not allow Actions to approve pull requests.
- *Settings → Code security*: enable private vulnerability reporting, Dependabot alerts and secret scanning (push protection).
- Tags `v*`: *Settings → Rules → Tag ruleset* — only maintainers may create them.
- Releases are created by a maintainer from the files of `tools/make_release.py` (see `docs/RELEASE.md`).
