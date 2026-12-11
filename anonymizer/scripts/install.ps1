# Установка окружения для скилла legal-anonymizer (Windows).
#   powershell -ExecutionPolicy Bypass -File scripts\install.ps1
$ErrorActionPreference = 'Stop'

$Scripts = Split-Path -Parent $MyInvocation.MyCommand.Path
$SkillDir = Split-Path -Parent $Scripts

if (-not $env:HERMES_HOME) {
    if ($env:LOCALAPPDATA -and (Test-Path (Join-Path $env:LOCALAPPDATA 'hermes'))) {
        $HermesHome = Join-Path $env:LOCALAPPDATA 'hermes'
    } elseif (Test-Path (Join-Path $HOME '.hermes')) {
        $HermesHome = Join-Path $HOME '.hermes'
    } else {
        $HermesHome = Join-Path $env:APPDATA 'hermes'
    }
} else {
    $HermesHome = $env:HERMES_HOME
}

$Venv = Join-Path $HermesHome 'venvs\pii'
Write-Host "скилл: $SkillDir"
Write-Host "venv:  $Venv"

New-Item -ItemType Directory -Force -Path (Split-Path -Parent $Venv) | Out-Null

$Uv = Get-Command uv -ErrorAction SilentlyContinue
if (-not (Test-Path $Venv)) {
    if ($Uv) {
        uv venv $Venv --python 3.11
    } else {
        py -3.11 -m venv $Venv
    }
}

$Py = Join-Path $Venv 'Scripts\python.exe'
$Req = Join-Path $SkillDir 'requirements.txt'

if ($Uv) {
    uv pip install --python $Py -r $Req
} else {
    & $Py -m pip install --upgrade pip
    & $Py -m pip install -r $Req
}

Write-Host ""
& $Py (Join-Path $Scripts 'anon_headless.py') doctor
Write-Host ""
Write-Host "готово. запуск: powershell -File `"$Scripts\run.ps1`" --help"
Write-Host "модели natasha (37 МБ) уже в пакете — после установки всё офлайн."
