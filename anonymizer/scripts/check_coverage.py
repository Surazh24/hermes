"""check_coverage.py — проверка полноты обезличивания после Анонимизатора.

Ищет в ИСХОДНОМ документе реквизиты и сверяет их с таблицей соответствий.
Главная задача — поймать ИНН/ОГРН/СНИЛС, которые программа пропустила
из-за неверной контрольной суммы.

    python check_coverage.py договор.docx -m out/договор.mapping.json
    python check_coverage.py договор.docx            # без карты: покажет всё как MISS

Код возврата: 0 — всё закрыто, 2 — есть пропуски, 1 — ошибка.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path


# ── текст документа ──────────────────────────────────────────────────────
def extract_text(path: Path) -> str:
    ext = path.suffix.lower()
    if ext == ".docx":
        import zipfile
        import xml.etree.ElementTree as ET
        ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        root = ET.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
        lines = []
        for para in root.iter(ns + "p"):
            buf = []
            for node in para.iter():
                if node.tag == ns + "t":
                    buf.append(node.text or "")
                elif node.tag == ns + "tab":
                    buf.append("\t")
                elif node.tag == ns + "br":
                    buf.append("\n")
            lines.append("".join(buf))
        return "\n".join(lines)
    if ext in (".txt", ".md"):
        return path.read_text(encoding="utf-8", errors="replace")
    if ext == ".pdf":
        try:
            import fitz  # PyMuPDF
        except ImportError:
            print("для .pdf нужен PyMuPDF: pip install pymupdf", file=sys.stderr)
            raise SystemExit(1)
        with fitz.open(path) as doc:
            return "\n".join(page.get_text() for page in doc)
    raise SystemExit("поддерживаются .docx, .txt, .md, .pdf")


# ── кандидаты в ПДн ─────────────────────────────────────────────────────
CANDIDATES = [
    ("ИНН", r"(?<!\d)(?:\d{12}|\d{10})(?!\d)"),
    ("ОГРН", r"(?<!\d)(?:\d{15}|\d{13})(?!\d)"),
    ("СНИЛС", r"(?<!\d)\d{3}[- ]\d{3}[- ]\d{3}[- ]?\d{2}(?!\d)"),
    ("СЧЕТ", r"(?<!\d)[34]0\d{18}(?!\d)"),
    ("БИК", r"\bБИК\s*[:№]?\s*(04\d{7})"),
    ("КПП", r"\bКПП\s*[:№]?\s*(\d{4}[0-9A-Z]{2}\d{3})"),
    ("ТЕЛЕФОН", r"(?<![\d\w])(?:\+7|8)[\s\-()]{0,3}\d{3}[\s\-()]{0,3}\d{3}[\s\-]?\d{2}[\s\-]?\d{2}(?!\d)"),
    ("EMAIL", r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"),
]

# слова, которые не являются ПДн (номера статей, ГОСТы, суммы)
SKIP = re.compile(r"^(?:\d{1,4}\.\d{1,2}|10700-97|\d{8})$")


def find_candidates(text: str) -> list[tuple[str, str]]:
    found, seen = [], set()
    for kind, pattern in CANDIDATES:
        for m in re.finditer(pattern, text, re.I):
            value = m.group(1) if m.groups() else m.group()
            if not value or SKIP.match(value):
                continue
            key = (kind, value)
            if key in seen:
                continue
            seen.add(key)
            found.append(key)
    return found


# ── таблица соответствий ────────────────────────────────────────────────
def mapping_values(path: Path) -> list[str]:
    """Вытаскивает все строки из *.mapping.json, не завязываясь на схему."""
    data = json.loads(path.read_text(encoding="utf-8"))
    if "tags" not in data:
        raise SystemExit("файл не похож на таблицу соответствий: нет раздела 'tags'")
    out: list[str] = []

    def walk(node):
        if isinstance(node, str):
            out.append(node)
        elif isinstance(node, dict):
            for value in node.values():
                walk(value)
        elif isinstance(node, list):
            for value in node:
                walk(value)

    walk(data["tags"])
    return out


def main() -> int:
    ap = argparse.ArgumentParser(description="Проверка полноты обезличивания")
    ap.add_argument("document", type=Path)
    ap.add_argument("-m", "--mapping", type=Path, help="файл *.mapping.json")
    args = ap.parse_args()

    text = extract_text(args.document)
    candidates = find_candidates(text)

    if args.mapping:
        values = mapping_values(args.mapping)
        joined = "\n".join(values)
        missed = [(k, v) for k, v in candidates if v not in joined]
    else:
        missed = candidates

    print("документ: %s" % args.document.name)
    print("найдено реквизитов: %d | закрыто: %d | пропущено: %d"
          % (len(candidates), len(candidates) - len(missed), len(missed)))

    if missed:
        print("\nПРОПУЩЕНО (в облако не отправлять):")
        for kind, value in missed:
            print("   %-9s %s" % (kind, value))
        print("\nДобавьте вручную в Анонимизаторе (выделить → «Добавить»)"
              " или до-обезличьте скиллом pii-local-llm.")
        return 2

    print("\nвсё закрыто — можно отправлять в облако")
    return 0


if __name__ == "__main__":
    sys.exit(main())
