# Запуск legal-anonymizer без знания путей к venv (Windows).
#   powershell -File scripts\run.ps1 review договор.docx -o out\
$Scripts = Split-Path -Parent $MyInvocation.MyCommand.Path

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

$Py = Join-Path $HermesHome 'venvs\pii\Scripts\python.exe'
if (-not (Test-Path $Py)) {
    Write-Error "окружение не найдено: $Py`nзапустите: powershell -File `"$Scripts\install.ps1`""
    exit 1
}

& $Py (Join-Path $Scripts 'anon_headless.py') @args
exit $LASTEXITCODE
