# Запуск legal-anonymizer без знания путей к venv.
#   bash scripts/run.sh review договор.docx -o out/
HERE="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"

if [ -z "${HERMES_HOME:-}" ]; then
    if [ -n "${LOCALAPPDATA:-}" ] && [ -d "$LOCALAPPDATA/hermes" ]; then
        HERMES_HOME="$LOCALAPPDATA/hermes"
    elif [ -d "$HOME/.hermes" ]; then
        HERMES_HOME="$HOME/.hermes"
    else
        HERMES_HOME="${XDG_CONFIG_HOME:-$HOME/.config}/hermes"
    fi
fi

PY="$HERMES_HOME/venvs/pii/bin/python"
[ -x "$PY" ] || PY="$HERMES_HOME/venvs/pii/Scripts/python.exe"
[ -x "$PY" ] || PY="$HERMES_HOME/venvs/pii/Scripts/python"
[ -x "$PY" ] || {
    echo "окружение не найдено: $HERMES_HOME/venvs/pii" >&2
    echo "запустите: bash \"$HERE/install.sh\"" >&2
    exit 1
}

exec "$PY" "$HERE/anon_headless.py" "$@"
