"""anon_headless.py — обезличивание документов без GUI и без сторонних exe.

Движок по мотивам программы «Анонимизатор»: natasha (ФИО, организации, адреса)
+ pymorphy2 (морфология) + регэкспы с контрольными суммами. Отличия:
  * работает из командной строки;
  * ИНН/ОГРН/СНИЛС маскируются даже при неверной контрольной сумме
    (программа такие молча пропускала);
  * значение маскируется во всех вхождениях, плюс словоформы фамилий
    и вариант «И. О. Фамилия».

    python anon_headless.py check     договор.docx
    python anon_headless.py anonymize договор.docx -o out/
    python anon_headless.py restore   answer.txt -m out/договор.mapping.json

Выход: договор.anon.docx (форматирование сохранено) + договор.mapping.json.
Для .pdf текст уходит в договор.anon.md — PDF не пересобирается.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from pathlib import Path

ALL_TYPES = ["ФИО", "ОРГ", "АДРЕС", "ИНН", "ОГРН", "СНИЛС", "ПАСПОРТ",
             "СЧЕТ", "БИК", "КПП", "ТЕЛЕФОН", "EMAIL", "ДАННЫЕ", "ТРАНСПОРТ"]
DEFAULT_TYPES = [t for t in ALL_TYPES if t != "ПАСПОРТ"]

TAG_RE = re.compile(r"\[([А-ЯЁA-Z]+)(\d+)\]")

PRIORITY = {"ПАСПОРТ": 90, "СЧЕТ": 85, "ОГРН": 80, "ИНН": 75, "СНИЛС": 70,
            "БИК": 65, "КПП": 60, "ТРАНСПОРТ": 58, "ТЕЛЕФОН": 55, "EMAIL": 50,
            "ОРГ": 45, "ФИО": 40, "АДРЕС": 35, "ДАННЫЕ": 30}

GOV = re.compile(r"(?i)(суд|судебн|прокуратур|росреестр|федеральн\w*\s+служб|"
                 r"казначейств|налогов\w*\s+инспекц|министерств|администраци[яию])")


class AnonError(Exception):
    pass


# ── чтение ───────────────────────────────────────────────────────────────
W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _para_parts(para):
    nodes, parts, ranges = [], [], []
    for node in para.iter():
        if node.tag == W_NS + "t":
            idx = len(nodes)
            nodes.append(node)
            text = node.text or ""
            start = len(parts)
            parts.extend(text)
            ranges.append((idx, start, len(parts)))
        elif node.tag == W_NS + "tab":
            parts.append("\t")
        elif node.tag == W_NS + "br":
            parts.append("\n")
    return "".join(parts), nodes, ranges


def extract(source):
    """(полный текст, структура документа или None)."""
    if isinstance(source, str):
        return source, None
    path: Path = source
    ext = path.suffix.lower()

    if ext == ".docx":
        import zipfile
        import xml.etree.ElementTree as ET
        root = ET.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
        paras, pieces, offset = [], [], 0
        for para in root.iter(W_NS + "p"):
            text, nodes, ranges = _para_parts(para)
            paras.append((text, nodes, ranges, offset))
            pieces.append(text)
            offset += len(text) + 1
        return "\n".join(pieces), (root, paras)

    if ext in (".txt", ".md"):
        return path.read_text(encoding="utf-8", errors="replace"), None

    if ext == ".pdf":
        try:
            import fitz
        except ImportError:
            raise AnonError("для PDF нужен pymupdf: uv pip install pymupdf")
        with fitz.open(path) as doc:
            text = "\n".join(page.get_text() for page in doc)
        if not text.strip():
            raise AnonError("в PDF нет текстового слоя: поддержаны только документы с текстом")
        return text, None

    raise AnonError("поддерживаются .docx, .txt, .md, .pdf")


# ── контрольные суммы ────────────────────────────────────────────────────
def valid_inn(value: str) -> bool:
    d = "".join(c for c in value if c.isdigit())
    if len(d) == 10:
        w = [2, 4, 10, 3, 5, 9, 4, 6, 8]
        return sum(int(a) * b for a, b in zip(d[:9], w)) % 11 % 10 == int(d[9])
    if len(d) == 12:
        w1 = [7, 2, 4, 10, 3, 5, 9, 4, 6, 8]
        w2 = [3, 7, 2, 4, 10, 3, 5, 9, 4, 6, 8]
        return (sum(int(a) * b for a, b in zip(d[:10], w1)) % 11 % 10 == int(d[10])
                and sum(int(a) * b for a, b in zip(d[:11], w2)) % 11 % 10 == int(d[11]))
    return False


def valid_ogrn(value: str) -> bool:
    d = "".join(c for c in value if c.isdigit())
    if len(d) == 13:
        return int(d[:12]) % 11 % 10 == int(d[12])
    if len(d) == 15:
        return int(d[:14]) % 13 % 10 == int(d[14])
    return False


def valid_snils(value: str) -> bool:
    d = "".join(c for c in value if c.isdigit())
    if len(d) != 11:
        return False
    total = sum(int(a) * b for a, b in zip(d[:9], range(9, 0, -1)))
    if total < 100:
        check = total
    elif total in (100, 101):
        check = 0
    else:
        check = total % 101
        if check == 100:
            check = 0
    return check == int(d[9:])


CHECKS = {"ИНН": valid_inn, "ОГРН": valid_ogrn, "СНИЛС": valid_snils}


# ── фильтры правдоподобия ────────────────────────────────────────────────
_CASE_END = re.compile(
    r"(?:ами|ями|ого|его|ому|ему|ыми|ими|ой|ою|ом|ем|ах|ях|ам|ям|"
    r"а|я|у|ю|е|ы|и|о)$", re.I)
_SURNAME_STEM = re.compile(
    r"(?:ов|ев|ёв|ин|ын|ск|цк|ко|ук|юк|ич|енко|ченко|швили|дзе|ян)$", re.I)

NAME_STOP = {
    "дублируем", "напоминаем", "менеджеру", "начальник", "начальником",
    "директору", "уважаемые", "просим", "протокол", "копия", "копии",
    "приложения", "ответ", "отдельно", "засорённость", "груз", "письмо",
    "справка", "сравнение", "риски", "предложение", "источники", "контакты",
    "фактическая", "средняя", "масса", "цена", "оплата", "отсрочка",
    "поставка", "партия", "пробы", "разница", "взвешивание", "доставку",
    "машина", "исп", "итого", "всего", "зачётную",
}

ORG_STOP = re.compile(r"(?i)^(упд|отк|ип|гост|ндс|ттн|индекс|протокол|акт|"
                      r"счёт|счет|партия|поставка)\b")
ORG_ROLE = re.compile(r"(?i)(отдел|департамент|управлени|служб|начальник|"
                      r"менеджер|дирекц|бухгалтери|канцеляр|секретариат)")
ORG_DIGITS = re.compile(r"(?i)\b\d+\b")


def _looks_like_surname(word: str) -> bool:
    if len(word) < 4 or not word[0].isupper():
        return False
    stem = _CASE_END.sub("", word.casefold().replace("ё", "е"))
    return bool(_SURNAME_STEM.search(stem))


def surname_stem(word: str):
    if not _looks_like_surname(word):
        return None
    stem = _CASE_END.sub("", word.casefold().replace("ё", "е"))
    return stem if len(stem) >= 4 else None


def plausible_person(value: str) -> bool:
    words = [w for w in re.sub(r"[.,]", " ", value).split() if w]
    if not words:
        return False
    if {w.casefold() for w in words} & NAME_STOP:
        return False
    return any(_looks_like_surname(w) for w in words)


def plausible_org(value: str) -> bool:
    words = [w for w in re.sub(r"[«»\"']", " ", value).split() if w]
    if len(words) < 2 or ORG_STOP.match(value.strip()) or ORG_ROLE.search(value):
        return False
    return not ORG_DIGITS.search(words[-1])


# ── расширение ФИО ───────────────────────────────────────────────────────
_INITIALS_LEFT = re.compile(r"([А-ЯЁ]\.\s?[А-ЯЁ]\.\s?)$")
_INITIALS_RIGHT = re.compile(r"^\s+[А-ЯЁ]\.\s?[А-ЯЁ]\.")
_CAP_RUN = re.compile(r"((?:\s+[А-ЯЁ][а-яё\-]{2,}){1,2})")
_PATRONYMIC = re.compile(r"^[А-ЯЁ][а-яё]+(?:ович|евич|ьевич|овна|евна|ична|инична)$")


def extend_person(text: str, start: int, stop: int):
    left = text[:start]
    m = _INITIALS_LEFT.search(left)
    if m and "[" not in left[m.start():start]:
        start = m.start(1)

    rest = text[stop:]
    mi = _INITIALS_RIGHT.match(rest)
    if mi:
        return start, stop + mi.end()

    m = _CAP_RUN.match(rest)
    if m and _PATRONYMIC.match(m.group(1).split()[-1]):
        return start, stop + m.end()
    return start, stop


# ── регэкспы ─────────────────────────────────────────────────────────────
ORG_LABEL = (r"(?:ООО|ОАО|ЗАО|ПАО|НАО|АО|НКО|АНО|МКК|МФК|КПК|ФГУП|ГУП|МУП|"
             r"ТСЖ|ТСН|СНТ|ЖСК|ИП)")

PATTERNS = [
    ("EMAIL", re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}"), 0),
    ("ТЕЛЕФОН", re.compile(r"(?<![\d\w])(?:\+\s*7|8)[\s\-().]{0,3}\(?\d{3,4}\)?"
                           r"[\s\-.]*\d{2,3}[\s\-.]*\d{2}[\s\-.]*\d{2}(?!\d)"), 0),
    ("СЧЕТ", re.compile(r"(?<!\d)[34]0\d{18}(?!\d)"), 0),
    ("ОГРН", re.compile(r"(?<!\d)(?:\d{15}|\d{13})(?!\d)"), 0),
    ("СНИЛС", re.compile(r"(?<!\d)\d{3}[- ]\d{3}[- ]\d{3}[- ]?\d{2}(?!\d)"), 0),
    ("ИНН", re.compile(r"(?<!\d)(?:\d{12}|\d{10})(?!\d)"), 0),
    ("КПП", re.compile(r"(?<!\d)\d{4}[0-9A-Z]{2}\d{3}(?!\d)"), 0),
    ("БИК", re.compile(r"(?<!\d)04\d{7}(?!\d)"), 0),
    ("ДАННЫЕ", re.compile(r"(?:№\s*)?[АA]\d{1,3}-\d{1,7}/\d{2,4}(?:[-\w/]*)?(?![\w/])"), 0),
    ("ДАННЫЕ", re.compile(r"пропуск\w*\s*№?\s*(\d{3,8})"), 1),
    ("ОРГ", re.compile(r"(?<!\w)" + ORG_LABEL + r"\s*[«\"']([^»\"'\n]{1,80})[»\"']"), 0),
    ("ТРАНСПОРТ", re.compile(r"(?<![\wА-ЯЁ])[АВЕКМНОРСТУХ]\d{3}[АВЕКМНОРСТУХ]{2}\s?\d{2,3}(?!\d)"), 0),
    ("ТРАНСПОРТ", re.compile(r"(?<![\wА-ЯЁ])[АВЕКМНОРСТУХ]{2}\d{4}\s?\d{2,3}(?!\d)"), 0),
]

PASSPORT_CTX = re.compile(r"(?i)(?:паспорт\w*|серия|серии|выдан\w*|удостоверение личности)")
PASSPORT_NUM = re.compile(r"(?<!\d)(\d{2}\s?\d{2})\s?(?:№|N)?\s?(\d{6})(?!\d)")


def detect_passport(text: str) -> list:
    found = []
    for ctx in PASSPORT_CTX.finditer(text):
        num = PASSPORT_NUM.search(text[ctx.end():ctx.end() + 80])
        if not num:
            continue
        start = ctx.end() + num.start()
        stop = ctx.end() + num.end()
        found.append({"type": "ПАСПОРТ", "start": start, "stop": stop,
                      "text": text[start:stop]})
    return found


# Латинские двойники в названиях организаций: «AO» вместо «АО», «OOO» вместо
# «ООО» — так бывает в кривых PDF и после копирования из веба. Сворачиваем
# только короткие заглавные слова, совпадающие с формой собственности.
LABELS = {"ООО", "ОАО", "ЗАО", "ПАО", "НАО", "АО", "НКО", "АНО", "МКК", "МФК",
          "КПК", "ФГУП", "ГУП", "МУП", "ТСЖ", "ТСН", "СНТ", "ЖСК", "ИП"}
HOMOGLYPHS = {"A": "А", "B": "В", "C": "С", "E": "Е", "H": "Н", "K": "К",
              "M": "М", "O": "О", "P": "Р", "T": "Т", "X": "Х", "Y": "У"}
LABEL_TOKEN = re.compile(r"\b[A-ZА-ЯЁ]{2,5}\b")


def fold_labels(text: str) -> str:
    if text.isascii():
        return text

    def repl(match):
        word = match.group()
        folded = "".join(HOMOGLYPHS.get(ch, ch) for ch in word)
        return folded if folded in LABELS else word

    return LABEL_TOKEN.sub(repl, text)


def detect_rules(text: str, enabled: set) -> list:
    found = []
    probe = fold_labels(text) if "ОРГ" in enabled else text
    for kind, pattern, group in PATTERNS:
        if kind not in enabled:
            continue
        haystack = probe if kind == "ОРГ" else text
        for match in pattern.finditer(haystack):
            start_at = match.start(group) if group else match.start()
            stop_at = match.end(group) if group else match.end()
            value = text[start_at:stop_at]
            if not value.strip():
                continue
            if kind == "ОРГ" and (re.search(r"\d", value) or not plausible_org(probe[start_at:stop_at])):
                continue
            found.append({"type": kind, "start": start_at, "stop": stop_at,
                          "text": value})
    if "ПАСПОРТ" in enabled:
        found.extend(detect_passport(text))
    return found
# ── natasha ──────────────────────────────────────────────────────────────
class Ner:
    def __init__(self):
        self._ready = False

    def _load(self):
        from natasha import Segmenter, MorphVocab, NewsEmbedding, NewsNERTagger
        self.segmenter = Segmenter()
        self.morph = MorphVocab()
        self.tagger = NewsNERTagger(NewsEmbedding())
        self._ready = True

    def spans(self, text: str) -> list:
        if not self._ready:
            self._load()
        from natasha import Doc
        doc = Doc(text)
        doc.segment(self.segmenter)
        doc.tag_ner(self.tagger)

        kind_map = {"PER": "ФИО", "ORG": "ОРГ", "LOC": "АДРЕС"}
        out = []
        for span in doc.spans:
            kind = kind_map.get(span.type)
            if not kind:
                continue
            value = span.text
            if "\n" in value:
                value = value.split("\n", 1)[0]
            if len(value.strip()) < 2:
                continue
            if kind == "ОРГ" and (GOV.search(value) or not plausible_org(value)):
                continue
            if kind == "ФИО" and not plausible_person(value):
                continue
            stop = span.start + len(value)
            if kind == "ФИО":
                start, stop = extend_person(text, span.start, stop)
            else:
                start = span.start
            out.append({"type": kind, "start": start, "stop": stop,
                        "text": text[start:stop]})
        return out


# ── расширение и разрешение ──────────────────────────────────────────────
def expand_occurrences(text: str, spans: list) -> list:
    extra = []
    for span in spans:
        value = span["text"]
        if len(value) < 2:
            continue
        pattern = re.compile(r"(?<![\wА-ЯЁа-яё])" + re.escape(value) +
                             r"(?![\wА-ЯЁа-яё])", re.I)
        for m in pattern.finditer(text):
            extra.append({"type": span["type"], "start": m.start(),
                          "stop": m.end(), "text": m.group()})

    stems = set()
    for span in spans:
        if span["type"] != "ФИО":
            continue
        for word in re.sub(r"[.,]", " ", span["text"]).split():
            stem = surname_stem(word)
            if stem:
                stems.add(stem)

    for stem in stems:
        form = re.compile(r"(?<![\wА-ЯЁа-яё])" + re.escape(stem) +
                          r"[а-яё]{0,3}(?![\wА-ЯЁа-яё])", re.I)
        for m in form.finditer(text):
            extra.append({"type": "ФИО", "start": m.start(),
                          "stop": m.end(), "text": m.group()})
        before = re.compile(r"(?:(?:[А-ЯЁ]\.\s?){1,2})" + re.escape(stem) +
                            r"[а-яё]{0,3}", re.I)
        for m in before.finditer(text):
            extra.append({"type": "ФИО", "start": m.start(),
                          "stop": m.end(), "text": m.group()})
    # города и улицы: «Сураж» и «Суража» — одна сущность
    addr_stems = set()
    for span in spans:
        if span["type"] != "АДРЕС":
            continue
        for word in re.sub(r"[.,]", " ", span["text"]).split():
            if len(word) >= 5 and word[0].isupper():
                stem = _CASE_END.sub("", word.casefold().replace("ё", "е"))
                if len(stem) >= 4:
                    addr_stems.add(stem)
    for stem in addr_stems:
        form = re.compile(r"(?<![\wА-ЯЁа-яё])" + re.escape(stem) +
                          r"[а-яё]{0,3}(?![\wА-ЯЁа-яё])", re.I)
        for m in form.finditer(text):
            extra.append({"type": "АДРЕС", "start": m.start(),
                          "stop": m.end(), "text": m.group()})

    return spans + extra


def resolve(spans: list) -> list:
    ordered = sorted(spans, key=lambda s: (-PRIORITY.get(s["type"], 10), -len(s["text"])))
    out = []
    for span in ordered:
        if all(span["stop"] <= o["start"] or span["start"] >= o["stop"] for o in out):
            out.append(span)
    return sorted(out, key=lambda s: s["start"])


# ── теги ─────────────────────────────────────────────────────────────────
def norm_key(value: str) -> str:
    v = value.casefold().replace("ё", "е")
    v = re.sub(r"[^\w\s.-]", " ", v)
    return " ".join(_CASE_END.sub("", w) if len(w) > 4 else w for w in v.split())


def person_key(value: str) -> str:
    words = [w for w in re.sub(r"[.,]", " ", value).split() if w]
    if not words:
        return norm_key(value)
    stem = None
    for word in words:
        stem = surname_stem(word)
        if stem:
            break
    if not stem:
        return norm_key(value)
    initial = ""
    for word in words:
        if len(word) == 1 and word.isalpha():
            initial = word.casefold()
            break
    return stem + "|" + initial


def assign_tags(spans: list):
    keys = [person_key(s["text"]) if s["type"] == "ФИО" else norm_key(s["text"])
            for s in spans]

    full = {}
    for span, key in zip(spans, keys):
        if span["type"] == "ФИО" and not key.endswith("|"):
            full.setdefault(key.split("|")[0], set()).add(key)
    for i, (span, key) in enumerate(zip(spans, keys)):
        if span["type"] == "ФИО" and key.endswith("|"):
            candidates = full.get(key.rstrip("|"), set())
            if len(candidates) == 1:
                keys[i] = next(iter(candidates))

    numbers = {}
    mapping = {}
    for span, key in zip(spans, keys):
        kind = span["type"]
        gkey = (kind, key)
        if gkey not in numbers:
            numbers[gkey] = sum(1 for k in numbers if k[0] == kind) + 1
            tag = "[%s%d]" % (kind, numbers[gkey])
            mapping[tag] = {"type": kind, "forms": [], "sequence": [],
                            "canonical": span["text"]}
        else:
            tag = "[%s%d]" % (kind, numbers[gkey])
        span["tag"] = tag
        mapping[tag]["sequence"].append(span["text"])
        if span["text"] not in mapping[tag]["forms"]:
            mapping[tag]["forms"].append(span["text"])
    return spans, mapping


# ── запись ───────────────────────────────────────────────────────────────
def tagged_text(text: str, spans: list) -> str:
    pieces, pos = [], 0
    for span in sorted(spans, key=lambda s: s["start"]):
        if span["start"] < pos:
            continue
        pieces.append(text[pos:span["start"]])
        pieces.append(span["tag"])
        pos = span["stop"]
    pieces.append(text[pos:])
    return "".join(pieces)


def write_docx(src: Path, dst: Path, spans: list, structure) -> Path:
    """Пишет копию. Если файл открыт в Word — берёт следующее имя. Возвращает путь."""
    import shutil
    import zipfile
    import xml.etree.ElementTree as ET

    for prefix, uri in (("w", "http://schemas.openxmlformats.org/wordprocessingml/2006/main"),
                        ("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")):
        ET.register_namespace(prefix, uri)

    root, paragraphs = structure
    for ptext, nodes, ranges, pstart in paragraphs:
        if not ptext:
            continue
        pend = pstart + len(ptext)
        local = [(s["start"] - pstart, s["stop"] - pstart, s["tag"]) for s in spans
                 if s["start"] >= pstart and s["stop"] <= pend]
        if not local:
            continue
        texts = [n.text or "" for n in nodes]
        for start, stop, tag in sorted(local, key=lambda t: -t[0]):
            inserted = False
            for idx, a, b in ranges:
                lo, hi = max(start, a), min(stop, b)
                if lo >= hi:
                    continue
                cut_lo, cut_hi = lo - a, hi - a
                if inserted:
                    texts[idx] = texts[idx][:cut_lo] + texts[idx][cut_hi:]
                else:
                    texts[idx] = texts[idx][:cut_lo] + tag + texts[idx][cut_hi:]
                    inserted = True
        for idx, node in enumerate(nodes):
            node.text = texts[idx]
            node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

    shutil.copyfile(src, dst)
    tmp = dst.with_suffix(".tmp")
    new_xml = ET.tostring(root, encoding="unicode")
    with zipfile.ZipFile(dst) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "word/document.xml":
                data = new_xml.encode("utf-8")
            zout.writestr(item, data)
    try:
        tmp.replace(dst)
    except PermissionError:
        # файл открыт в Word: пишем рядом, результат не теряем
        alt = dst.with_name("%s_%s%s" % (dst.stem, time.strftime("%H%M%S"), dst.suffix))
        tmp.replace(alt)
        return alt
    return dst


# ── команды ──────────────────────────────────────────────────────────────
def _occurrences(text: str, value: str) -> list:
    """Позиции значения: по границам слова для буквенных, иначе простым поиском."""
    if not value:
        return []
    if re.fullmatch(r"[^\W\d_]+(?:[ \t-][^\W\d_]+)*", value):
        pattern = r"(?<!\w)" + re.escape(value) + r"(?!\w)"
        return [m.start() for m in re.finditer(pattern, text)]
    found, i = [], text.find(value)
    while i != -1:
        found.append(i)
        i = text.find(value, i + 1)
    return found


def repair(text: str, spans: list, enabled: set, rounds: int = 2):
    """Второй проход: то, что детектор увидел только по уже помеченному тексту,
    добавляется в маскировку. Возвращает (spans, mapping)."""
    spans, mapping = assign_tags(spans)
    for _ in range(rounds):
        masked = tagged_text(text, spans)
        covered = {(s["start"], s["stop"]) for s in spans}
        extra = []
        for item in residuals(masked, mapping):
            value = (item.get("text") or "").strip()
            if not value or item["type"] not in enabled:
                continue
            for pos in _occurrences(text, value):
                key = (pos, pos + len(value))
                if key in covered:
                    continue
                covered.add(key)
                extra.append({"type": item["type"], "start": pos,
                              "stop": pos + len(value), "text": text[pos:pos + len(value)]})
        if not extra:
            break
        print("второй проход: докрыто %d" % len(extra))
        spans, mapping = assign_tags(resolve(spans + extra))
    return spans, mapping


def build(path: Path, enabled: set):
    text, structure = extract(path)
    spans = detect_rules(text, enabled)
    try:
        spans += [s for s in Ner().spans(text) if s["type"] in enabled]
    except Exception as exc:
        print("предупреждение: natasha недоступна (%s)" % exc, file=sys.stderr)
    spans = expand_occurrences(text, spans)
    spans = resolve(spans)
    spans, mapping = repair(text, spans, enabled)
    return text, spans, mapping, structure


def cmd_check(path: Path, enabled: set) -> int:
    started = time.time()
    text, spans, mapping, _ = build(path, enabled)
    print("документ: %s (%d символов)" % (path.name, len(text)))
    print("найдено: %d, тегов: %d, за %.1f с\n"
          % (len(spans), len(mapping), time.time() - started))
    for tag, rec in mapping.items():
        print("  %-10s %-12s %s" % (rec["type"], tag, "; ".join(rec["forms"])[:70]))
    return 0


def cmd_anonymize(path: Path, out_dir: Path, enabled: set) -> int:
    started = time.time()
    text, spans, mapping, structure = build(path, enabled)

    out_dir.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".docx":
        dst = out_dir / (path.stem + ".anon.docx")
        write_docx(path, dst, spans, structure)
    else:
        dst = out_dir / (path.stem + ".anon.md")
        dst.write_text(tagged_text(text, spans), encoding="utf-8")

    map_path = out_dir / (path.stem + ".mapping.json")
    map_path.write_text(json.dumps({
        "format": "anon.mapping/1",
        "document": path.name,
        "created": time.strftime("%Y-%m-%dT%H:%M:%S"),
        "tags": mapping,
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    invalid = [s["text"] for s in spans
               if s["type"] in CHECKS and not CHECKS[s["type"]](s["text"])]

    print("документ: %s (%d символов)" % (path.name, len(text)))
    print("найдено: %d, тегов: %d, за %.1f с"
          % (len(spans), len(mapping), time.time() - started))
    if invalid:
        print("\nконтрольная сумма не сходится (замаскированы всё равно): %d" % len(invalid))
        for value in invalid:
            print("   ", value)
    print("\nфайлы:")
    print("   ", dst)
    print("   ", map_path)
    return 0


def cmd_restore(answer: Path, map_path: Path) -> int:
    data = json.loads(map_path.read_text(encoding="utf-8"))
    tags = data.get("tags")
    if not isinstance(tags, dict):
        raise AnonError("в файле соответствий нет раздела 'tags'")

    text = answer.read_text(encoding="utf-8")
    missing = {m.group() for m in TAG_RE.finditer(text)} - set(tags)
    seen = {}

    def substitute(match):
        full = match.group()
        entry = tags.get(full)
        if not entry:
            return full
        forms = entry.get("forms") or ([entry["canonical"]] if entry.get("canonical") else [])
        if not forms:
            return full
        idx = seen.get(full, 0)
        seen[full] = idx + 1
        return forms[idx] if idx < len(forms) else entry.get("canonical", forms[0])

    restored = TAG_RE.sub(substitute, text)
    dst = answer.with_name(answer.stem + ".restored" + answer.suffix)
    dst.write_text(restored, encoding="utf-8")

    print("тегов в ответе: %d" % len(TAG_RE.findall(text)))
    if missing:
        print("\nНЕ НАЙДЕНЫ в таблице (%d) — модель испортила маркер:" % len(missing))
        for tag in sorted(missing)[:20]:
            print("   ", tag)
    else:
        print("все теги найдены")
    print("\nфайл:", dst)
    return 2 if missing else 0


# ── проверка перед облаком ───────────────────────────────────────────────
def residuals(masked: str, mapping: dict) -> list:
    """Что осталось открытым: реквизиты вне тегов и утечки известных значений."""
    tag_spans = [m.span() for m in TAG_RE.finditer(masked)]
    left = []
    for span in detect_rules(masked, set(DEFAULT_TYPES)):
        if any(span["start"] >= a and span["stop"] <= b for a, b in tag_spans):
            continue
        left.append(span)
    for rec in mapping.values():
        for form in rec["forms"]:
            if form and form in masked:
                left.append({"type": rec["type"], "text": form,
                             "start": masked.find(form), "stop": 0})
    return left


def roundtrip_ok(original: str, masked: str, mapping: dict) -> bool:
    """Каждое вхождение тега возвращает ровно тот текст, что был на этом месте."""
    seen = {}

    def sub(match):
        full = match.group()
        rec = mapping.get(full)
        if not rec:
            return full
        seq = rec.get("sequence") or rec["forms"]
        i = seen.get(full, 0)
        seen[full] = i + 1
        return seq[i] if i < len(seq) else rec.get("canonical", seq[0])

    return TAG_RE.sub(sub, masked) == original


def hermes_home() -> Path:
    """Профиль Hermes: HERMES_HOME, иначе платформенный путь по умолчанию."""
    env = os.environ.get("HERMES_HOME", "").strip()
    if env:
        return Path(env)
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
        return Path(base) / "hermes"
    return Path(os.environ.get("XDG_CONFIG_HOME") or (Path.home() / ".config")) / "hermes"


def cloud_key() -> str:
    key = os.environ.get("DEEPSEEK_API_KEY", "").strip()
    if key:
        return key
    for path in (hermes_home() / ".env", Path.home() / ".hermes" / ".env"):
        if path.exists():
            for line in path.read_text(encoding="utf-8", errors="replace").splitlines():
                if line.startswith("DEEPSEEK_API_KEY="):
                    return line.split("=", 1)[1].strip().strip('"').strip("'")
    return ""


def ask_cloud(masked: str, question: str, model: str) -> str:
    import urllib.request
    key = cloud_key()
    if not key:
        raise AnonError("нет DEEPSEEK_API_KEY в окружении или в .env")
    payload = {
        "model": model,
        "messages": [
            {"role": "system", "content":
                "Ты юрист и аудитор договоров. В тексте есть маркеры вида [ФИО1], "
                "[ОРГ2], [ИНН1] — так обозначены конкретные данные. Не меняй и не "
                "переформатируй их, сохраняй дословно. Не упоминай сами маркеры и не "
                "комментируй факт обезличивания — отвечай по существу документа."},
            {"role": "user", "content": question + "\n\n---\n" + masked},
        ],
        "temperature": 0.2,
    }
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    req = urllib.request.Request(
        "https://api.deepseek.com/v1/chat/completions",
        json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        {"Content-Type": "application/json", "Authorization": "Bearer " + key})
    try:
        with opener.open(req, timeout=180) as resp:
            data = json.loads(resp.read())
    except Exception as exc:
        raise AnonError("облако недоступно: %s" % type(exc).__name__) from None
    try:
        return data["choices"][0]["message"]["content"]
    except (KeyError, IndexError, TypeError):
        raise AnonError("облако вернуло неожиданный ответ") from None


def cmd_review(path: Path, out_dir: Path, question: str, model: str,
               send: bool = True) -> int:
    started = time.time()
    text, spans, mapping, structure = build(path, set(DEFAULT_TYPES))

    out_dir.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".docx":
        masked_path = write_docx(path, out_dir / (path.stem + ".anon.docx"), spans, structure)
    else:
        masked_path = out_dir / (path.stem + ".anon.md")
        masked_path.write_text(tagged_text(text, spans), encoding="utf-8")

    map_path = out_dir / (path.stem + ".mapping.json")
    map_path.write_text(json.dumps({
        "format": "anon.mapping/1", "document": path.name,
        "created": time.strftime("%Y-%m-%dT%H:%M:%S"), "tags": mapping,
    }, ensure_ascii=False, indent=2), encoding="utf-8")

    masked = (tagged_text(text, spans) if structure is None
              else extract(masked_path)[0])

    print("документ: %s (%d символов)" % (path.name, len(text)))
    print("замен: %d, тегов: %d" % (len(spans), len(mapping)))

    ok_round = roundtrip_ok(text, masked, mapping)
    left = residuals(masked, mapping)
    print("проверка 1/2 — восстановление: %s" % ("совпало" if ok_round else "НЕ СОВПАЛО"))
    print("проверка 2/2 — остатки: %d" % len(left))
    for span in left[:10]:
        print("   ! %-10s %s" % (span["type"], span["text"][:50]))

    if not ok_round or left:
        print("\nОСТАНОВКА: обезличивание не подтверждено, в облако не отправлено.")
        return 2
    print("\nобезличивание подтверждено")

    if not send:
        print("файлы:", masked_path, map_path, sep="\n   ")
        return 0

    print("\nотправляю в облако (%s)…" % model)
    answer = ask_cloud(masked, question, model)
    restored = TAG_RE.sub(lambda m: mapping[m.group()]["canonical"]
                          if m.group() in mapping else m.group(), answer)

    invented = {m.group() for m in TAG_RE.finditer(answer)} - set(mapping)

    answer_path = out_dir / (path.stem + ".answer.md")
    restored_path = out_dir / (path.stem + ".answer.restored.md")
    answer_path.write_text(answer, encoding="utf-8")
    restored_path.write_text(restored, encoding="utf-8")

    report = {
        "document": path.name, "model": model, "spans": len(spans),
        "tags": len(mapping), "roundtrip": ok_round, "residuals": len(left),
        "cloud_calls": 1, "invented_tags": sorted(invented),
        "seconds": round(time.time() - started, 1),
        "created": time.strftime("%Y-%m-%dT%H:%M:%S"),
    }
    (out_dir / (path.stem + ".review.json")).write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    if invented:
        print("\nвнимание: модель написала теги, которых нет в таблице: %s"
              % ", ".join(sorted(invented)))
        print("это её собственные обозначения, данных за ними нет")
    print("\n— ответ (восстановленный) —\n")
    print(restored)
    print("\nфайлы:")
    for item in (masked_path, map_path, answer_path, restored_path):
        print("   ", item)
    return 0



# ── окружение ────────────────────────────────────────────────────────────
# python-docx не нужен: .docx разбирается напрямую через zipfile + ElementTree
REQUIRED = (("natasha", "natasha"), ("pymorphy2", "pymorphy2"),
            ("fitz", "pymupdf"))


def cmd_doctor() -> int:
    import importlib
    print("python: %s" % sys.version.split()[0])
    print("интерпретатор: %s" % sys.executable)
    print("профиль Hermes: %s" % hermes_home())
    print()
    missing = []
    for module, package in REQUIRED:
        try:
            mod = importlib.import_module(module)
            version = getattr(mod, "__version__", "?")
            print("  %-12s ok    %s" % (package, version))
        except Exception as exc:
            print("  %-12s НЕТ   (%s)" % (package, type(exc).__name__))
            missing.append(package)

    try:
        import setuptools
        major = int(setuptools.__version__.split(".")[0])
        print("  %-12s ok    %s%s" % ("setuptools", setuptools.__version__,
                                      "  ← нужен <81 для pymorphy2" if major >= 81 else ""))
    except Exception:
        print("  %-12s НЕТ" % "setuptools")
        missing.append("setuptools<81")

    if sys.version_info < (3, 9):
        print("\nнужен Python 3.9+ (лучше 3.11)")
        return 1
    if missing:
        print("\nне хватает: %s" % ", ".join(missing))
        print("установить: uv pip install -r requirements.txt")
        return 1

    print("\nвсё на месте. ключ облака: %s"
          % ("найден" if cloud_key() else "НЕ найден (нужен для review)"))
    return 0



def main() -> int:
    ap = argparse.ArgumentParser(description="Обезличивание документов без GUI")
    sub = ap.add_subparsers(dest="cmd", required=True)

    for name, help_text in (("check", "показать найденное"),
                            ("anonymize", "обезличить документ")):
        p = sub.add_parser(name, help=help_text)
        p.add_argument("document", type=Path)
        p.add_argument("--types", help="через запятую; по умолчанию все кроме ПАСПОРТ")
        if name == "anonymize":
            p.add_argument("-o", "--out", type=Path, default=Path("anon_out"))

    sub.add_parser("doctor", help="проверить зависимости и окружение")
    rv = sub.add_parser("review", help="обезличить, проверить и отправить в облако")
    rv.add_argument("document", type=Path)
    rv.add_argument("-o", "--out", type=Path, default=Path("anon_out"))
    rv.add_argument("-q", "--question", default=
                    "Найди юридические и коммерческие риски в документе. "
                    "Перечисли их с номерами пунктов и объясни, чем каждый опасен.")
    rv.add_argument("--model", default="deepseek-chat")
    rv.add_argument("--no-cloud", action="store_true", help="только обезличить и проверить")

    r = sub.add_parser("restore", help="вернуть значения в ответе LLM")
    r.add_argument("answer", type=Path)
    r.add_argument("-m", "--map", type=Path, required=True)

    args = ap.parse_args()
    try:
        enabled = set(DEFAULT_TYPES)
        if getattr(args, "types", None):
            enabled = {t.strip().upper() for t in args.types.split(",")}
        if args.cmd == "doctor":
            return cmd_doctor()
        if args.cmd == "check":
            return cmd_check(args.document, enabled)
        if args.cmd == "review":
            return cmd_review(args.document, args.out, args.question,
                              args.model, send=not args.no_cloud)
        if args.cmd == "anonymize":
            return cmd_anonymize(args.document, args.out, enabled)
        return cmd_restore(args.answer, args.map)
    except (AnonError, OSError) as exc:
        print("ОШИБКА: %s" % exc, file=sys.stderr)
        return 1


if __name__ == "__main__":
    sys.exit(main())
