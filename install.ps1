<#
.SYNOPSIS
    Installs or updates excel-skill-cli for the current user.

.DESCRIPTION
    Downloads the latest release from GitHub, verifies its SHA256, and installs it
    under %LOCALAPPDATA%\Programs\excel-skill-cli. Re-running upgrades in place, so
    this is both the install and the update command.

    Deliberately per-user: nothing here needs administrator rights, which is also
    what lets the tool update itself later without an elevation prompt.

.EXAMPLE
    irm https://github.com/sashasoft90/excel-skill/releases/latest/download/install.ps1 | iex

.EXAMPLE
    .\install.ps1 -InstallSkill
    Also copies the AI agent skill into the current repository's .claude\skills.
#>
[CmdletBinding()]
param(
    # Install somewhere other than the default per-user location.
    [string] $InstallDir = "$env:LOCALAPPDATA\Programs\excel-skill-cli",

    # Also drop skills\excel-workbook-git into .\.claude\skills of the current folder.
    [switch] $InstallSkill
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$repository = 'sashasoft90/excel-skill'
$archive = 'excel-skill-cli-x86_64-pc-windows-msvc.zip'

# Windows PowerShell 5.1 may still default to TLS 1.0, which GitHub refuses.
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

function Get-Sha256Hex([string] $Path) {
    # Deliberately not Get-FileHash: that lives in a module, and a restricted or
    # trimmed PowerShell can be missing it. .NET is always there.
    $sha = [Security.Cryptography.SHA256]::Create()
    $stream = [IO.File]::OpenRead($Path)
    try {
        return ([BitConverter]::ToString($sha.ComputeHash($stream)) -replace '-', '').ToLower()
    } finally {
        $stream.Dispose()
        $sha.Dispose()
    }
}

function Get-LatestVersion {
    try {
        $release = Invoke-RestMethod "https://api.github.com/repos/$repository/releases/latest"
        return $release.tag_name -replace '^v', ''
    } catch {
        # Only used for reporting; the download itself does not need the API.
        return $null
    }
}

$installed = $null
$exe = Join-Path $InstallDir 'excel-skill-cli.exe'
if (Test-Path $exe) {
    $installed = (& $exe --version) -replace '^\S+\s+', ''
}

$latest = Get-LatestVersion
if ($installed -and $latest -and $installed -eq $latest) {
    Write-Host "excel-skill-cli $installed is already up to date." -ForegroundColor Green
    exit 0
}

$staging = Join-Path ([IO.Path]::GetTempPath()) ("excel-skill-cli-" + [Guid]::NewGuid())
New-Item -ItemType Directory -Path $staging | Out-Null

try {
    # GitHub resolves /latest/download itself, so no API call is needed to fetch.
    $base = "https://github.com/$repository/releases/latest/download"
    $zip = Join-Path $staging $archive

    Write-Host "Downloading $archive..."
    Invoke-WebRequest "$base/$archive" -OutFile $zip -UseBasicParsing

    Write-Host 'Verifying checksum...'
    $sumsPath = Join-Path $staging 'SHA256SUMS'
    Invoke-WebRequest "$base/SHA256SUMS" -OutFile $sumsPath -UseBasicParsing

    $expected = (Get-Content $sumsPath |
        Where-Object { $_ -match [regex]::Escape($archive) + '\s*$' } |
        ForEach-Object { ($_ -split '\s+')[0] }) | Select-Object -First 1

    if (-not $expected) {
        throw "SHA256SUMS has no entry for $archive."
    }

    $actual = Get-Sha256Hex $zip
    if ($actual -ne $expected.ToLower()) {
        throw "Checksum mismatch for ${archive}: expected $expected, got $actual."
    }

    Expand-Archive -Path $zip -DestinationPath (Join-Path $staging 'unpacked') -Force

    if (-not (Test-Path $InstallDir)) {
        New-Item -ItemType Directory -Path $InstallDir | Out-Null
    }

    try {
        Copy-Item (Join-Path $staging 'unpacked\*') $InstallDir -Recurse -Force
    } catch [System.IO.IOException] {
        throw "Could not replace $exe. It looks like excel-skill-cli is still running; close it and try again."
    }

    # PATH is only touched on first install, and only for this user.
    $userPath = [Environment]::GetEnvironmentVariable('Path', 'User')
    if ($userPath -notlike "*$InstallDir*") {
        [Environment]::SetEnvironmentVariable('Path', "$userPath;$InstallDir", 'User')
        $env:Path = "$env:Path;$InstallDir"
        Write-Host "Added $InstallDir to your PATH. Open a new terminal for it to take effect." -ForegroundColor Yellow
    }

    if ($InstallSkill) {
        $skillSource = Join-Path $InstallDir 'skills\excel-workbook-git'
        $skillTarget = Join-Path (Get-Location) '.claude\skills'
        if (Test-Path $skillSource) {
            New-Item -ItemType Directory -Path $skillTarget -Force | Out-Null
            Copy-Item $skillSource $skillTarget -Recurse -Force
            Write-Host "Installed the agent skill into $skillTarget." -ForegroundColor Green
        } else {
            Write-Warning "The release did not contain skills\excel-workbook-git."
        }
    }

    $version = (& $exe --version) -replace '^\S+\s+', ''
    if ($installed) {
        Write-Host "Updated excel-skill-cli $installed -> $version." -ForegroundColor Green
    } else {
        Write-Host "Installed excel-skill-cli $version to $InstallDir." -ForegroundColor Green
    }

    Write-Host ''
    Write-Host 'Requires Microsoft Excel. For anything touching VBA, enable'
    Write-Host '"Trust access to the VBA project object model" in Excel''s Trust Center.'
} finally {
    Remove-Item $staging -Recurse -Force -ErrorAction SilentlyContinue
}
