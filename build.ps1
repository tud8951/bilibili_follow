$ErrorActionPreference = "Stop"

$projectRoot = $PSScriptRoot
Set-Location $projectRoot

$browserPath = Join-Path $projectRoot ".playwright-browsers"
$distributionPath = Join-Path $projectRoot "dist\BilibiliFollowExport"
$bundledBrowserPath = Join-Path $distributionPath "ms-playwright"
$env:PLAYWRIGHT_BROWSERS_PATH = $browserPath

$pythonLauncher = Get-Command py -ErrorAction SilentlyContinue
$pythonCommand = Get-Command python -ErrorAction SilentlyContinue
if ($pythonLauncher) {
    $pythonExecutable = $pythonLauncher.Source
    $pythonArguments = @("-3")
} elseif ($pythonCommand -and $pythonCommand.Source -notmatch "[\\/]Microsoft[\\/]WindowsApps[\\/]python\.exe$") {
    $pythonExecutable = $pythonCommand.Source
    $pythonArguments = @()
} else {
    throw "Python 3 was not found. Install Python 3, enable 'Add Python to PATH', then reopen PowerShell."
}

& $pythonExecutable @pythonArguments --version
if ($LASTEXITCODE -ne 0) {
    throw "Python 3 could not be started. Repair the Python installation and reopen PowerShell."
}

& $pythonExecutable @pythonArguments -m pip install -r requirements.txt pyinstaller
if ($LASTEXITCODE -ne 0) {
    throw "Failed to install Python build dependencies."
}

& $pythonExecutable @pythonArguments -m playwright install chromium
if ($LASTEXITCODE -ne 0) {
    throw "Failed to install Playwright Chromium."
}

& $pythonExecutable @pythonArguments -m PyInstaller --noconfirm --clean --onedir --windowed `
    --name BilibiliFollowExport `
    --icon icon.ico `
    --collect-all playwright `
    bilibili_follow_export.py
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller build failed."
}

if (-not (Test-Path $distributionPath)) {
    throw "PyInstaller output directory not found: $distributionPath"
}

if (Test-Path $bundledBrowserPath) {
    Remove-Item $bundledBrowserPath -Recurse -Force
}
New-Item -ItemType Directory -Path $bundledBrowserPath -Force | Out-Null
Copy-Item -Path (Join-Path $browserPath "*") -Destination $bundledBrowserPath -Recurse -Force

Write-Host "构建完成：$distributionPath"
Write-Host "Build complete: $distributionPath"
Write-Host "Distribute the entire BilibiliFollowExport folder, not just the EXE."