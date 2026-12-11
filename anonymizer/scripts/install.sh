#!/usr/bin/env bash
# Установка локального окружения для скилла legal-anonymizer.
#
#   bash scripts/install.sh
#
# Создаёт venv в $HERMES_HOME/venvs/pii и ставит зависимости.
# Нужен uv (или python3.11 с venv). Повторный запуск безопасен.
set -euo pipefail

HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
SKILL_DIR="$(dirname "$HERE")"

# профиль Hermes
if [ -z "${HERMES_HOME:-}" ]; then
    if [ -n "${LOCALAPPDATA:-}" ] && [ -d "$LOCALAPPDATA/hermes" ]; then
        HERMES_HOME="$LOCALAPPDATA/hermes"
    elif [ -d "$HOME/.hermes" ]; then
        HERMES_HOME="$HOME/.hermes"
    else
        HERMES_HOME="${XDG_CONFIG_HOME:-$HOME/.config}/hermes"
    fi
fi

VENV="$HERMES_HOME/venvs/pii"
echo "скилл: $SKILL_DIR"
echo "venv:  $VENV"

mkdir -p "$(dirname "$VENV")"

if [ ! -d "$VENV" ]; then
    if command -v uv >/dev/null 2>&1; then
        uv venv "$VENV" --python 3.11
    else
        PY="$(command -v python3.11 || command -v python3)"
        [ -n "$PY" ] || { echo "нет ни uv, ни python3 — установите uv" >&2; exit 1; }
        "$PY" -m venv "$VENV"
    fi
fi

PYBIN="$VENV/bin/python"
[ -x "$PYBIN" ] || PYBIN="$VENV/Scripts/python.exe"

if command -v uv >/dev/null 2>&1; then
    uv pip install --python "$PYBIN" -r "$SKILL_DIR/requirements.txt"
else
    "$PYBIN" -m pip install --upgrade pip
    "$PYBIN" -m pip install -r "$SKILL_DIR/requirements.txt"
fi

echo
"$PYBIN" "$SKILL_DIR/scripts/anon_headless.py" doctor || true
echo
echo "готово. запуск: bash \"$SKILL_DIR/scripts/run.sh\" --help"
echo "модели natasha (37 МБ) уже в пакете — после установки всё офлайн."
