[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet("Draft", "Publish")]
    [string]$Mode,
    [string]$KeyPath,
    [string]$VenvPath
)

$ErrorActionPreference = "Stop"
$Repo = "slove4ick-git/FoilCast"
$Root = Split-Path -Parent $PSScriptRoot
$TagPrefix = "v"

function Invoke-Checked {
    param([string]$Executable, [string[]]$Arguments)
    & $Executable @Arguments
    if ($LASTEXITCODE -ne 0) {
        throw "$Executable failed with exit code $LASTEXITCODE."
    }
}

function Invoke-Text {
    param([string]$Executable, [string[]]$Arguments)
    $result = & $Executable @Arguments
    $code = $LASTEXITCODE
    if ($code -ne 0) {
        throw "$Executable failed with exit code $code."
    }
    return (@($result) -join "`n").Trim()
}

function Get-Json {
    param([string]$Executable, [string[]]$Arguments)
    $text = Invoke-Text $Executable $Arguments
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $null
    }
    return ConvertFrom-Json -InputObject $text
}

function Get-PythonPath {
    if ([string]::IsNullOrWhiteSpace($VenvPath)) {
        if (-not [string]::IsNullOrWhiteSpace($env:FOILCAST_VENV)) {
            $VenvPath = $env:FOILCAST_VENV
        } elseif (Test-Path -LiteralPath (Join-Path $Root "venv_path.txt")) {
            $VenvPath = (Get-Content -LiteralPath (Join-Path $Root "venv_path.txt") -Raw).Trim()
        } else {
            $VenvPath = Join-Path $Root ".venv"
        }
    }
    if ([string]::IsNullOrWhiteSpace($VenvPath)) {
        throw "The approved project venv path is empty."
    }
    $python = Join-Path $VenvPath "Scripts\python.exe"
    if (-not (Test-Path -LiteralPath $python -PathType Leaf)) {
        throw "The selected venv does not contain Scripts\python.exe."
    }
    return (Resolve-Path -LiteralPath $python).Path
}

function Get-Version {
    param([string]$Python)
    $version = Invoke-Text $Python @("-c", "from foilcast.engine import VERSION; print(VERSION)")
    if ($version -notmatch '^\d+\.\d+\.\d+$') {
        throw "The project version is not a three-part stable version."
    }
    return $version
}

function Get-ExpectedNames {
    param([string]$Version)
    return @(
        "FoilCast-$Version-windows-portable.zip",
        "FoilCast_Source_v$Version.zip",
        "FoilCast-$Version.zip",
        "latest.json",
        "latest.json.sig",
        "SHA256SUMS",
        "SHA256SUMS.sig"
    )
}

function Get-FileHashes {
    param([string]$Directory, [string[]]$Names)
    $hashes = @{}
    foreach ($name in $Names) {
        $path = Join-Path $Directory $name
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
            throw "A required release file is missing: $name"
        }
        $hashes[$name] = (Get-FileHash -LiteralPath $path -Algorithm SHA256).Hash.ToLowerInvariant()
    }
    $actual = @(Get-ChildItem -LiteralPath $Directory -File | Where-Object { $_.Name -ne "RELEASE_REPORT.md" } |
        ForEach-Object { $_.Name } | Sort-Object)
    $expected = @($Names | Sort-Object)
    if (($actual -join "`n") -ne ($expected -join "`n")) {
        throw "The release directory does not contain exactly the seven expected assets."
    }
    return $hashes
}

function Invoke-PackageVerification {
    param([string]$Python, [string]$Directory, [string[]]$Names)
    $null = Get-FileHashes $Directory $Names
    Invoke-Checked $Python @("tools\verify_release.py", "--dir", $Directory)
}

function Get-ReleaseList {
    return @(Get-Json "gh" @("api", "repos/$Repo/releases?per_page=100"))
}

function Get-ReleaseForTag {
    param([object[]]$Releases, [string]$Tag)
    $matches = @($Releases | Where-Object { $_.tag_name -eq $Tag })
    if ($matches.Count -gt 1) {
        throw "GitHub returned duplicate release records for $Tag."
    }
    if ($matches.Count -eq 0) {
        return $null
    }
    return $matches[0]
}

function Get-LocalReleaseReport {
    param([string]$ReportPath, [string]$Sha, [string]$Version, [string[]]$Names, [string]$ReleaseDirectory)
    if (-not (Test-Path -LiteralPath $ReportPath -PathType Leaf)) {
        throw "The local verified-package report is missing."
    }
    $report = Get-Content -LiteralPath $ReportPath -Raw | ConvertFrom-Json
    if ($report.version -ne $Version -or $report.source_sha -ne $Sha) {
        throw "The local package report belongs to a different version or source SHA."
    }
    $recorded = @{}
    foreach ($asset in @($report.assets)) {
        $recorded[$asset.name] = $asset.sha256
    }
    if ($recorded.Count -ne $Names.Count) {
        throw "The local package report does not contain exactly seven asset hashes."
    }
    $actual = Get-FileHashes $ReleaseDirectory $Names
    foreach ($name in $Names) {
        if (-not $recorded.ContainsKey($name) -or $recorded[$name] -ne $actual[$name]) {
            throw "The local verified package hash differs for $name."
        }
    }
    return $report
}

function Write-LocalReleaseReport {
    param([string]$ReportPath, [string]$Sha, [string]$Version, [string[]]$Names, [hashtable]$Hashes)
    $assets = @()
    foreach ($name in $Names) {
        $assets += [pscustomobject]@{ name = $name; sha256 = $Hashes[$name] }
    }
    $report = [pscustomobject]@{
        version = $Version
        source_sha = $Sha
        created_utc = [DateTime]::UtcNow.ToString("o")
        assets = $assets
    }
    $reportDirectory = Split-Path -Parent $ReportPath
    New-Item -ItemType Directory -Path $reportDirectory -Force | Out-Null
    $temporary = "$ReportPath.tmp"
    $report | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath $temporary -Encoding UTF8
    Move-Item -LiteralPath $temporary -Destination $ReportPath
}

function Get-RemoteAssetHashes {
    param([object]$Release, [string]$Tag, [string[]]$Names, [hashtable]$ExpectedHashes, [switch]$AllowMissing)
    if (-not $Release.draft -or $Release.prerelease) {
        throw "The GitHub release is not a stable draft."
    }
    $assets = @($Release.assets)
    $remoteNames = @($assets | ForEach-Object { $_.name })
    foreach ($name in $remoteNames) {
        if ($Names -notcontains $name) {
            throw "The GitHub draft has an unexpected asset: $name"
        }
    }
    if (-not $AllowMissing -and $remoteNames.Count -ne $Names.Count) {
        throw "The GitHub draft is missing one or more release assets."
    }
    $temporaryDirectory = Join-Path ([IO.Path]::GetTempPath()) ("foilcast-release-" + [Guid]::NewGuid().ToString("N"))
    New-Item -ItemType Directory -Path $temporaryDirectory | Out-Null
    try {
        foreach ($name in $remoteNames) {
            Invoke-Checked "gh" @("release", "download", $Tag, "--repo", $Repo, "--dir", $temporaryDirectory, "--pattern", $name)
            $downloaded = Join-Path $temporaryDirectory $name
            if (-not (Test-Path -LiteralPath $downloaded -PathType Leaf)) {
                throw "Could not verify the downloaded GitHub draft asset $name."
            }
            $digest = (Get-FileHash -LiteralPath $downloaded -Algorithm SHA256).Hash.ToLowerInvariant()
            if ($digest -ne $ExpectedHashes[$name]) {
                throw "The GitHub draft asset hash differs for $name."
            }
        }
    } finally {
        if (Test-Path -LiteralPath $temporaryDirectory) {
            Remove-Item -LiteralPath $temporaryDirectory -Recurse -Force
        }
    }
    return @($Names | Where-Object { $remoteNames -notcontains $_ })
}

function Ensure-Tag {
    param([string]$Tag, [string]$Sha)
    $existing = @(& git tag --list $Tag)
    if ($LASTEXITCODE -ne 0) {
        throw "Could not inspect local tags."
    }
    if ($existing.Count -gt 0) {
        $tagSha = Invoke-Text "git" @("rev-parse", "$Tag^{commit}")
        if ($tagSha -ne $Sha) {
            throw "Tag $Tag points at another commit."
        }
    } else {
        Invoke-Checked "git" @("tag", "-a", $Tag, "-m", "FoilCast $($Tag.Substring($TagPrefix.Length))", $Sha)
    }
    Invoke-Checked "git" @("push", "origin", "refs/tags/$Tag")
}

function Invoke-Draft {
    if ([string]::IsNullOrWhiteSpace($KeyPath)) {
        throw "Draft requires an explicit path to an existing offline signing key."
    }
    if ([string]::IsNullOrWhiteSpace($VenvPath) -and [string]::IsNullOrWhiteSpace($env:FOILCAST_VENV)) {
        throw "Draft requires the approved venv path through -VenvPath or FOILCAST_VENV."
    }
    $dirty = Invoke-Text "git" @("status", "--porcelain", "--untracked-files=all")
    if (-not [string]::IsNullOrWhiteSpace($dirty)) {
        throw "Draft requires a clean working copy."
    }
    Invoke-Checked "git" @("fetch", "origin", "main", "--tags")
    $sha = Invoke-Text "git" @("rev-parse", "HEAD")
    $mainSha = Invoke-Text "git" @("rev-parse", "origin/main")
    if ($sha -ne $mainSha) {
        throw "Draft requires HEAD to match the freshly fetched origin/main."
    }
    $runs = Get-Json "gh" @("run", "list", "--repo", $Repo, "--branch", "main", "--workflow", "ci",
        "--limit", "100", "--json", "headSha,status,conclusion,event,headBranch")
    $successfulRuns = @($runs | Where-Object {
        $_.headSha -eq $sha -and $_.headBranch -eq "main" -and $_.status -eq "completed" -and
        $_.conclusion -eq "success" -and $_.event -eq "push"
    })
    if ($successfulRuns.Count -eq 0) {
        throw "No successful ci run on main was found for the exact HEAD SHA."
    }

    $python = Get-PythonPath
    $version = Get-Version $python
    $tag = "$TagPrefix$version"
    $releases = Get-ReleaseList
    $targetRelease = Get-ReleaseForTag $releases $tag
    if ($null -ne $targetRelease -and -not $targetRelease.draft) {
        throw "The release tag $tag is already published; it will not be overwritten."
    }
    $stableReleases = @($releases | Where-Object { -not $_.draft -and -not $_.prerelease } |
        Sort-Object -Property published_at -Descending)
    if ($stableReleases.Count -eq 0) {
        throw "No published stable release was found to compare against."
    }
    $latestTag = $stableReleases[0].tag_name
    $tagRefs = @(& git tag --list $tag)
    if ($LASTEXITCODE -ne 0) {
        throw "Could not inspect local tags."
    }
    if ($tagRefs.Count -gt 0) {
        $existingTagSha = Invoke-Text "git" @("rev-parse", "$tag^{commit}")
        if ($existingTagSha -ne $sha) {
            throw "Tag $tag points at another commit."
        }
    }

    $key = Resolve-Path -LiteralPath $KeyPath -ErrorAction Stop
    if (-not (Test-Path -LiteralPath $key.Path -PathType Leaf)) {
        throw "The specified signing key file does not exist."
    }
    $keyArguments = @("tools\gen_keys.py", "--check-existing", $key.Path)
    if (-not [string]::IsNullOrWhiteSpace($env:FOILCAST_KEY_PASS)) {
        $keyArguments += @("--passphrase-env", "FOILCAST_KEY_PASS")
    }
    Invoke-Checked $python $keyArguments

    Write-Host "Installed Python packages:"
    Invoke-Checked $python @("-m", "pip", "list", "--format=freeze")
    $diffCode = 0
    & git diff --quiet "$latestTag..$sha" -- requirements.txt requirements-build.txt
    $diffCode = $LASTEXITCODE
    if ($diffCode -gt 1) {
        throw "Could not compare release dependency requirements."
    }
    $previousVenv = $env:FOILCAST_VENV
    $env:FOILCAST_VENV = Split-Path -Parent (Split-Path -Parent $python)
    try {
        if ($diffCode -eq 1) {
            Write-Host "Dependency requirements changed since $latestTag; running the project installer."
            $previousNoPause = $env:FOILCAST_NOPAUSE
            $env:FOILCAST_NOPAUSE = "1"
            try {
                Invoke-Checked (Join-Path $Root "01_install_dependencies.bat") @()
            } finally {
                $env:FOILCAST_NOPAUSE = $previousNoPause
            }
        }
        Invoke-Checked $python @("-m", "pip", "check")
        Write-Host "Verified Python package versions:"
        Invoke-Checked $python @("-m", "pip", "list", "--format=freeze")

        $releaseDirectory = Join-Path $Root "dist\public\$version"
        $reportPath = Join-Path $Root "dist\release-local\$tag.json"
        $names = Get-ExpectedNames $version
        if (Test-Path -LiteralPath $reportPath -PathType Leaf) {
            $null = Get-LocalReleaseReport $reportPath $sha $version $names $releaseDirectory
            Invoke-PackageVerification $python $releaseDirectory $names
        } else {
            if (Test-Path -LiteralPath $releaseDirectory) {
                throw "Release output exists without a matching local report; refusing to rebuild or overwrite it."
            }
            $previousNoPause = $env:FOILCAST_NOPAUSE
            $env:FOILCAST_NOPAUSE = "1"
            try {
                Invoke-Checked (Join-Path $Root "09_make_release.bat") @($key.Path)
            } finally {
                $env:FOILCAST_NOPAUSE = $previousNoPause
            }
            Invoke-PackageVerification $python $releaseDirectory $names
            $hashes = Get-FileHashes $releaseDirectory $names
            Write-LocalReleaseReport $reportPath $sha $version $names $hashes
        }
    } finally {
        $env:FOILCAST_VENV = $previousVenv
    }

    Ensure-Tag $tag $sha
    $releases = Get-ReleaseList
    $targetRelease = Get-ReleaseForTag $releases $tag
    if ($null -eq $targetRelease) {
        Invoke-Checked "gh" @("release", "create", $tag, "--repo", $Repo, "--verify-tag", "--draft",
            "--title", "FoilCast $version", "--notes-file", (Join-Path $Root "CHANGE_SUMMARY.md"))
        $releases = Get-ReleaseList
        $targetRelease = Get-ReleaseForTag $releases $tag
    }
    if ($null -eq $targetRelease -or -not $targetRelease.draft) {
        throw "The expected GitHub draft release is not available."
    }
    $hashes = Get-FileHashes (Join-Path $Root "dist\public\$version") (Get-ExpectedNames $version)
    $missing = Get-RemoteAssetHashes $targetRelease $tag (Get-ExpectedNames $version) $hashes -AllowMissing
    if ($missing.Count -gt 0) {
        $uploadArgs = @("release", "upload", $tag) + @($missing | ForEach-Object {
            Join-Path (Join-Path $Root "dist\public\$version") $_
        }) + @("--repo", $Repo)
        Invoke-Checked "gh" $uploadArgs
    }
    $releases = Get-ReleaseList
    $targetRelease = Get-ReleaseForTag $releases $tag
    $missing = Get-RemoteAssetHashes $targetRelease $tag (Get-ExpectedNames $version) $hashes
    if ($missing.Count -ne 0) {
        throw "The GitHub draft is missing release assets after upload."
    }

    $portableName = "FoilCast-$version-windows-portable.zip"
    $portableZip = Join-Path (Join-Path $Root "dist\public\$version") $portableName
    $previewRoot = Join-Path $Root "dist\release-preview\$tag"
    $previewMarker = Join-Path $previewRoot ".portable-zip.sha256"
    $zipHash = (Get-FileHash -LiteralPath $portableZip -Algorithm SHA256).Hash.ToLowerInvariant()
    if (Test-Path -LiteralPath $previewRoot) {
        if (-not (Test-Path -LiteralPath $previewMarker -PathType Leaf) -or
            (Get-Content -LiteralPath $previewMarker -Raw).Trim() -ne $zipHash) {
            throw "The local EXE preview exists but does not match the verified portable ZIP."
        }
    } else {
        New-Item -ItemType Directory -Path $previewRoot -Force | Out-Null
        Expand-Archive -LiteralPath $portableZip -DestinationPath $previewRoot
        Set-Content -LiteralPath $previewMarker -Value $zipHash -Encoding ASCII
    }
    $exe = Join-Path (Join-Path $previewRoot "FoilCast-$version") "FoilCast.exe"
    if (-not (Test-Path -LiteralPath $exe -PathType Leaf)) {
        throw "The verified portable archive does not contain FoilCast.exe."
    }
    Start-Process -FilePath $exe -WorkingDirectory (Split-Path -Parent $exe)
    Write-Host "GitHub draft is ready; the release remains unpublished."
    Write-Host "FoilCast.exe opened from the verified portable archive."
    Write-Host "Use the synthetic demo folder: demo\synthetic_eu_eur"
    Write-Host "Please create one report with that demo and confirm the result before running Publish."
}

function Invoke-Publish {
    $python = Get-PythonPath
    $version = Get-Version $python
    $tag = "$TagPrefix$version"
    Invoke-Checked "git" @("fetch", "origin", "--tags")
    $releases = Get-ReleaseList
    $release = Get-ReleaseForTag $releases $tag
    if ($null -eq $release -or -not $release.draft) {
        throw "Publish requires an existing GitHub draft for $tag."
    }
    $sha = Invoke-Text "git" @("rev-parse", "$tag^{commit}")
    $reportPath = Join-Path $Root "dist\release-local\$tag.json"
    $releaseDirectory = Join-Path $Root "dist\public\$version"
    $names = Get-ExpectedNames $version
    $report = Get-LocalReleaseReport $reportPath $sha $version $names $releaseDirectory
    Invoke-PackageVerification $python $releaseDirectory $names
    $hashes = Get-FileHashes $releaseDirectory $names
    $missing = Get-RemoteAssetHashes $release $tag $names $hashes
    if ($missing.Count -ne 0) {
        throw "The GitHub draft is incomplete."
    }
    Invoke-Checked "gh" @("release", "edit", $tag, "--repo", $Repo, "--draft=false", "--prerelease=false", "--latest")
    $latest = Invoke-RestMethod -Method Get -Uri "https://api.github.com/repos/$Repo/releases/latest" `
        -Headers @{ Accept = "application/vnd.github+json"; "User-Agent" = "FoilCast-release-check" }
    if ($latest.tag_name -ne $tag -or $latest.draft -or $latest.prerelease) {
        throw "The unauthenticated public latest-release endpoint does not report the expected stable release."
    }
    Write-Host "Published and verified stable Latest release ${tag}: $($latest.html_url)"
    Write-Host "Still to verify separately: installing this version from a copy of the previous portable release."
}

$previousPythonUtf8 = $env:PYTHONUTF8
$previousPythonIoEncoding = $env:PYTHONIOENCODING
$env:PYTHONUTF8 = "1"
$env:PYTHONIOENCODING = "utf-8"
Push-Location $Root
try {
    if ($PSVersionTable.PSVersion -lt [version]"5.1") {
        throw "PowerShell 5.1 or later is required."
    }
    if ($Mode -eq "Draft") {
        Invoke-Draft
    } else {
        Invoke-Publish
    }
} finally {
    Pop-Location
    $env:PYTHONUTF8 = $previousPythonUtf8
    $env:PYTHONIOENCODING = $previousPythonIoEncoding
}
