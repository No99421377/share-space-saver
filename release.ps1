<#
Builds both exes and publishes them as a GitHub Release, so every copy of the app offers the update.

  1. Raise VERSION in share_space_saver\version.py (e.g. 3.1 -> 3.2)
  2. Commit your changes
  3. .\release.ps1 -Notes "What changed, in a line or two"

The release is tagged v<VERSION> and gets ShareSpaceSaver.exe, ShareSpaceSaverCLI.exe and README.md.
Copies of the app compare their version with the newest release tag when they start.
#>
param(
    [Parameter(Mandatory)] [string]$Notes,
    [string]$Python = "$env:USERPROFILE\.venvs\share-space-saver\Scripts\python.exe",
    [switch]$BuildOnly
)
$ErrorActionPreference = "Stop"
$root = $PSScriptRoot
$src = Join-Path $root "share_space_saver"
$dist = Join-Path $root "dist"
$work = Join-Path $env:TEMP "share-space-saver-build"

$version = (Select-String -Path "$src\version.py" -Pattern '^VERSION = "([^"]+)"').Matches[0].Groups[1].Value
$tag = "v$version"
if (-not (Test-Path $Python)) { throw "Python not found at $Python - see requirements.txt for how to set it up." }

if (-not $BuildOnly) {
    if (git -C $root status --porcelain) { throw "Commit (or discard) your changes first - the release is built from what is committed." }
    if (git -C $root tag --list $tag) { throw "$tag already exists. Raise VERSION in share_space_saver\version.py first." }
}

Write-Host "Building Share Space Saver $version" -ForegroundColor Cyan
$ico = Join-Path $src "icon.ico"
$common = @("--noconfirm", "--onefile", "--icon", $ico, "--distpath", $dist, "--workpath", $work, "--specpath", $work,
            "--exclude-module", "numpy", "--collect-all", "pypdfium2", "--collect-all", "pypdfium2_raw",
            "--collect-all", "pillow_heif", "--collect-all", "mozjpeg_lossless_optimization")
Push-Location $src
try {
    & $Python -m PyInstaller @common --windowed --name ShareSpaceSaver --add-data "$ico;." --collect-data sv_ttk app.py
    if ($LASTEXITCODE) { throw "GUI build failed" }
    & $Python -m PyInstaller @common --console --name ShareSpaceSaverCLI --exclude-module tkinter cli.py
    if ($LASTEXITCODE) { throw "CLI build failed" }
} finally {
    Pop-Location
    Remove-Item -Recurse -Force (Join-Path $src "__pycache__") -ErrorAction SilentlyContinue
}
$v = & "$dist\ShareSpaceSaverCLI.exe" --version
if ($v -notmatch [regex]::Escape($version)) { throw "The built CLI reports '$v', expected $version" }
Write-Host "Built: $v" -ForegroundColor Green
if ($BuildOnly) { return }

git -C $root tag -a $tag -m "Share Space Saver $version"
git -C $root push origin HEAD $tag
gh release create $tag "$dist\ShareSpaceSaver.exe" "$dist\ShareSpaceSaverCLI.exe" "$dist\README.md" `
    --repo (git -C $root remote get-url origin) --title "Share Space Saver $version" --notes $Notes
if ($LASTEXITCODE) { throw "gh release create failed" }
Write-Host "Released $tag - copies of the app will offer it the next time they start." -ForegroundColor Green
