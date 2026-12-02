param([switch]$Check)

$ErrorActionPreference = 'Stop'
Set-Location -LiteralPath $PSScriptRoot
$candidates = @((Join-Path $PSScriptRoot '.venv\Scripts\python.exe'))

# WindowsApps may deny directory enumeration even when an installed executable
# can be launched. Ask the package registry before trying filesystem discovery.
if (Get-Command Get-AppxPackage -ErrorAction SilentlyContinue) {
    try {
        $packages = Get-AppxPackage -Name 'OpenAI.CodexPrimaryRuntime*' -ErrorAction Stop |
            Sort-Object Version -Descending
        foreach ($package in $packages) {
            $candidates += Join-Path $package.InstallLocation 'dependencies\python\python.exe'
        }
    } catch { }
}
$runtimeFolders = Get-ChildItem -LiteralPath 'C:\Program Files\WindowsApps' -Directory -Filter 'OpenAI.CodexPrimaryRuntime*' -ErrorAction SilentlyContinue
foreach ($folder in ($runtimeFolders | Sort-Object Name -Descending)) {
    $candidates += Join-Path $folder.FullName 'dependencies\python\python.exe'
}
# Verified runtime on this workstation; used if Windows hides the package list.
$candidates += 'C:\Program Files\WindowsApps\OpenAI.CodexPrimaryRuntime.v26-1201-1055-0_26.1201.1055.0_x64__3k8sg7r9htsxt\dependencies\python\python.exe'
$systemPython = Get-Command python.exe -ErrorAction SilentlyContinue
if ($systemPython) { $candidates += $systemPython.Source }

$selectedPython = $null
foreach ($candidate in ($candidates | Select-Object -Unique)) {
    if (-not (Test-Path -LiteralPath $candidate)) { continue }
    try {
        $probe = & $candidate -c "import importlib.util; print('PDF_READY' if all(importlib.util.find_spec(m) for m in ('pdfplumber', 'pypdfium2', 'PIL', 'openpyxl')) else 'PDF_MISSING')" 2>&1
        if ($LASTEXITCODE -eq 0 -and $probe -contains 'PDF_READY') {
            $selectedPython = $candidate
            break
        }
    } catch { }
}

if (-not $selectedPython) {
    Write-Host 'No Python environment with PDF dependencies was found.'
    Write-Host 'Run these commands once, then start again:'
    Write-Host '  python -m venv .venv'
    Write-Host '  .\.venv\Scripts\python.exe -m pip install -r requirements.txt'
    exit 1
}

Write-Host "Python: $selectedPython"
if ($Check) {
    & $selectedPython -c "import app, pdfplumber, pypdfium2; print('Startup check OK; pdfplumber ' + pdfplumber.__version__)"
} else {
    & $selectedPython (Join-Path $PSScriptRoot 'app.py')
}
exit $LASTEXITCODE
