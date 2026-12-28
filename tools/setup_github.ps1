# FoilCast 0.1.0: one-time GitHub setup with the GitHub CLI (gh). ASCII only (Windows PowerShell 5.1 safe).
# What it does (each step is idempotent and reports PASS / FAIL):
#   1. checks gh login and the owner account;
#   2. creates the repository (private by default) from this folder if it does not exist and pushes branch main;
#   3. enables Issues and Discussions;
#   4. applies branch protection for main from docs/branch-protection.json;
#   5. checks that .github/CODEOWNERS names the same owner.
# Usage (PowerShell, in the source folder):
#   powershell -ExecutionPolicy Bypass -File tools\setup_github.ps1 -Owner slove4ick-git [-Name FoilCast] [-Public]
# Notes: branch protection on a PRIVATE repository needs a paid GitHub plan; on GitHub Free it is available for
# public repositories only. The script reports this instead of failing silently.
param(
    [Parameter(Mandatory = $true)][string]$Owner,
    [string]$Name = "FoilCast",
    [switch]$Public
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root
$repo = "$Owner/$Name"
$results = @()
function Step($title, [scriptblock]$body) {
    try { $note = & $body; $script:results += [pscustomobject]@{Step = $title; Status = "PASS"; Note = "$note" } }
    catch { $script:results += [pscustomobject]@{Step = $title; Status = "FAIL"; Note = $_.Exception.Message } }
}

Step "gh installed and logged in" {
    if (-not (Get-Command gh -ErrorAction SilentlyContinue)) { throw "GitHub CLI not found: winget install GitHub.cli" }
    gh auth status 2>&1 | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "run: gh auth login" }
    $me = gh api user --jq .login
    if ($me -ne $Owner) { "logged in as $me (owner $Owner must be this user or an organisation you administer)" } else { "logged in as $me" }
}

Step "repository $repo exists (created if missing) and main pushed" {
    gh repo view $repo --json name 2>$null | Out-Null
    if ($LASTEXITCODE -eq 0) { return "already exists - nothing pushed" }
    if (-not (Test-Path .git)) {
        git init -b main | Out-Null
        git add -A
        git commit -m "FoilCast 0.1.0" | Out-Null
    }
    $vis = "--private"; if ($Public) { $vis = "--public" }
    gh repo create $repo $vis --source . --remote origin --push | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "gh repo create failed" }
    "created ($vis)"
}

Step "Issues and Discussions enabled" {
    gh repo edit $repo --enable-issues --enable-discussions | Out-Null
    if ($LASTEXITCODE -ne 0) { throw "gh repo edit failed" }
    "ok"
}

Step "branch protection for main (docs/branch-protection.json)" {
    $out = gh api -X PUT "repos/$repo/branches/main/protection" -H "Accept: application/vnd.github+json" --input docs/branch-protection.json 2>&1
    if ($LASTEXITCODE -ne 0) {
        if ("$out" -match "Upgrade to GitHub Pro|make this repository public|403") { throw "not available for this private repository on the current plan (make it public or upgrade)" }
        throw "$out"
    }
    "applied"
}

Step "CODEOWNERS names @$Owner" {
    $co = Get-Content .github\CODEOWNERS -Raw
    if ($co -notmatch "@$Owner(\s|$)") { throw ".github/CODEOWNERS does not name @$Owner - edit it and commit" }
    "ok"
}

$results | Format-Table -AutoSize
if ($results.Status -contains "FAIL") { exit 1 } else { exit 0 }
