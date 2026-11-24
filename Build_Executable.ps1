param([string]$Python = 'py')

$ErrorActionPreference = 'Stop'
Push-Location $PSScriptRoot
try {
    $Executable = Join-Path $PSScriptRoot 'dist\Customer_DCM_Inspector.exe'
    $RunningApp = Get-Process -Name Customer_DCM_Inspector -ErrorAction SilentlyContinue |
        Where-Object { $_.Path -eq $Executable }
    if ($RunningApp) { throw 'Close Customer DCM Inspector before rebuilding its executable.' }
    if (-not (Test-Path '.venv\Scripts\python.exe')) {
        if ($Python -eq 'py') {
            & $Python -3 -m venv .venv
        } else {
            & $Python -m venv .venv
        }
        if ($LASTEXITCODE -ne 0) { throw 'Unable to create build environment. Supply -Python with a full Python 3.10+ installation.' }
    }
    $BuildPython = Join-Path $PSScriptRoot '.venv\Scripts\python.exe'
    & $BuildPython -m pip install -r requirements-build.txt
    if ($LASTEXITCODE -ne 0) { throw 'Dependency installation failed.' }
    & $BuildPython -m unittest test_assessment_studio -v
    if ($LASTEXITCODE -ne 0) { throw 'Tests failed; executable was not rebuilt.' }
    & $BuildPython -m PyInstaller --noconfirm --clean --onefile --windowed --name Customer_DCM_Inspector --icon icon2.png --add-data 'icon2.png;.' Customer_DCM_Inspector.py
    if ($LASTEXITCODE -ne 0) { throw 'Executable build failed.' }
    Write-Host "Executable: $PSScriptRoot\dist\Customer_DCM_Inspector.exe"
} finally {
    Pop-Location
}