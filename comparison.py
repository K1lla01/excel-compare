# -*- coding: utf-8 -*-
"""
comparison.py

Основной модуль логики сравнения двух Excel-файлов с данными о выбросах
загрязняющих веществ (ЗВ):

    * Эталонный файл (правильные итоговые значения)
    * Проверяемый файл (данные, которые нужно сверить с эталоном)

Модуль НЕ содержит кода Streamlit — это чистая логика, которую можно
использовать и тестировать отдельно от интерфейса (app.py).

Разделы модуля (в порядке использования):

    1. Утилиты нормализации текста / чисел / номера источника
    2. Словарь синонимов загрязняющих веществ (расширяемый вручную)
    3. Чтение "сырой" сетки листа Excel
    4. Автоматическое определение строки заголовка и нужных столбцов
    5. Извлечение записей из сырой сетки (с forward-fill для источников)
    6. Агрегация записей по ключу "источник + ЗВ"
    7. Сопоставление эталона и проверяемого файла (точное + нечеткое)
    8. Сводные расчёты (по источникам, контроль сумм)
    9. Экспорт результата в Excel (все листы + оформление)

Все функции написаны так, чтобы работать не только с двумя примерами,
использованными при разработке (Эталон.xlsx и 2.3_новый с тестоператор.xlsx),
но и с другими файлами похожей структуры — определение столбцов и заголовков
не завязано на фиксированные номера строк/столбцов.
"""

from __future__ import annotations

import io
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import datetime
from typing import Any, Optional

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

try:
    from rapidfuzz import fuzz
except ImportError:  # pragma: no cover - rapidfuzz обязателен, см. requirements.txt
    fuzz = None


# =====================================================================
# 1. УТИЛИТЫ НОРМАЛИЗАЦИИ
# =====================================================================

# Соответствие типов "тире" единому символу дефиса
_DASH_CHARS = "\u2012\u2013\u2014\u2015\u2212\u2010\u2011"
_DASH_TRANSLATE = {ord(ch): "-" for ch in _DASH_CHARS}

# Неразрывный пробел и другие "экзотические" пробелы -> обычный пробел
_SPACE_CHARS = "\u00a0\u2007\u202f\u2009\u200a\u2000\u2001\u2002\u2003\u2004\u2005\u2006"
_SPACE_TRANSLATE = {ord(ch): " " for ch in _SPACE_CHARS}


def strip_accents_safe(text: str) -> str:
    """Убирает управляющие/невидимые символы, не трогая кириллицу."""
    return "".join(ch for ch in text if unicodedata.category(ch)[0] != "C" or ch in "\n\t")


def normalize_zv_text(raw: Any) -> str:
    """
    Техническая нормализация наименования загрязняющего вещества.

    Шаги (согласно ТЗ):
        1. привести к нижнему регистру;
        2. заменить "ё" на "е";
        3. заменить переносы строк пробелами;
        4. унифицировать точки/запятые как разделители;
        5. привести разные тире к одному символу;
        6. убрать повторяющиеся пробелы;
        7. убрать лишние пробелы у скобок и знаков препинания;
        8. убрать завершающую точку.

    Возвращает нормализованную строку для СРАВНЕНИЯ (ключ).
    Исходное наименование для отображения сохраняется отдельно —
    см. normalize_zv() ниже.
    """
    if raw is None:
        return ""
    s = str(raw)
    s = strip_accents_safe(s)
    s = s.replace("\r\n", " ").replace("\r", " ").replace("\n", " ")
    s = s.translate(_SPACE_TRANSLATE)
    s = s.translate(_DASH_TRANSLATE)
    s = s.lower()
    s = s.replace("ё", "е")

    # Точки, используемые как разделитель перечисления внутри скобок
    # (напр. "Ангидрид сернистый. Сернистый газ." вместо "..., ...,")
    # приводим к запятой, НО не трогаем точки внутри чисел (маловероятны в ЗВ).
    s = re.sub(r"\.(?=\s|$)", ",", s)  # точка перед пробелом/концом строки -> запятая
    s = s.replace(";", ",")

    # Убираем пробелы перед знаками препинания и скобками
    s = re.sub(r"\s+([,)])", r"\1", s)
    s = re.sub(r"([(])\s+", r"\1", s)

    # Схлопываем повторяющиеся пробелы/запятые
    s = re.sub(r",\s*,+", ",", s)
    s = re.sub(r"\s+", " ", s)
    s = s.strip()
    s = s.strip(",")
    s = s.rstrip(".")
    s = s.strip()
    return s


# ---------------------------------------------------------------------
# 2. СЛОВАРЬ СИНОНИМОВ ЗВ (можно расширять вручную)
# ---------------------------------------------------------------------
#
# Каждая группа — это множество "головных" нормализованных названий,
# которые обозначают ОДНО И ТО ЖЕ вещество, но пишутся по-разному.
# Сопоставление идёт по "головной фразе" (текст до первой открывающей
# скобки) нормализованного наименования, чтобы не путать разные вещества,
# которые просто содержат общее слово где-то в скобках.
#
# ВАЖНО: сюда добавляются только ДОСТОВЕРНО известные синонимы одного и
# того же вещества. Если два наименования лишь ПОХОЖИ, но нет уверенности,
# что это одно и то же вещество — используется нечеткое сравнение
# (см. раздел 7), которое даёт статус "Возможное совпадение", а не
# автоматическое объединение.

SYNONYM_GROUPS: list[set[str]] = [
    {"толуол", "метилбензол"},
    {"ксилол", "диметилбензол"},
    {"углерод оксид", "окись углерода", "угарный газ", "углерода оксид"},
    {"сера диоксид", "серы диоксид", "сернистый ангидрид", "сера (iv) оксид", "серы (iv) оксид"},
    {"азота диоксид", "азот (iv) оксид", "азота (iv) диоксид"},
    {"азота оксид", "азот (ii) оксид"},
]

# Строим обратный индекс: головная фраза -> canonical id группы
_HEAD_TO_CANON: dict[str, str] = {}
for _group in SYNONYM_GROUPS:
    _canon = "/".join(sorted(_group))
    for _head in _group:
        _HEAD_TO_CANON[_head] = _canon


def _head_phrase(normalized: str) -> str:
    """Часть строки до первой открывающей скобки (или вся строка)."""
    idx = normalized.find("(")
    head = normalized[:idx] if idx != -1 else normalized
    return head.strip().strip(",").strip()


def normalize_zv(raw: Any) -> tuple[str, str]:
    """
    Полная нормализация наименования ЗВ.

    Возвращает кортеж (normalized_display, canonical_key):
        normalized_display — нормализованная строка (для отображения/лога)
        canonical_key       — ключ для СРАВНЕНИЯ (учитывает словарь синонимов)
    """
    normalized = normalize_zv_text(raw)
    head = _head_phrase(normalized)
    canon = _HEAD_TO_CANON.get(head)
    if canon is not None:
        return normalized, canon
    return normalized, normalized


# ---------------------------------------------------------------------
# Номер источника
# ---------------------------------------------------------------------

_FOUR_DIGIT_RE = re.compile(r"\d{4}")


def normalize_source_num(raw: Any) -> Optional[str]:
    """
    Извлекает 4-значный номер источника из произвольного значения ячейки.

    Правила (см. ТЗ, раздел 5):
        1  -> "0001"
        0001.0 -> "0001"
        "Источник 0001" -> "0001"
        "'0049" -> "0049"
        "6087 (01)" -> "6087"

    Возвращает None, если корректный номер извлечь не удалось —
    такая строка должна попасть в журнал ошибок.
    """
    if raw is None:
        return None

    if isinstance(raw, float):
        if np.isnan(raw):
            return None
        raw = int(round(raw))

    if isinstance(raw, int):
        s = str(raw)
        if len(s) <= 4:
            return s.zfill(4)
        # число длиннее 4 цифр — берём первые 4 (маловероятный случай)
        m = _FOUR_DIGIT_RE.search(s)
        return m.group(0) if m else None

    s = str(raw).strip()
    s = s.replace("'", "").replace("`", "")
    if s == "":
        return None

    m = _FOUR_DIGIT_RE.search(s)
    if m:
        return m.group(0)

    digits_only = re.sub(r"\D", "", s)
    if digits_only and len(digits_only) <= 4:
        return digits_only.zfill(4)

    return None


# ---------------------------------------------------------------------
# Числа
# ---------------------------------------------------------------------

@dataclass
class NumberParseResult:
    value: Optional[float]   # None, если ячейка пустая; иначе float (в т.ч. 0.0)
    was_blank: bool          # True, если исходная ячейка была пустой
    error: bool              # True, если значение нечисловое и не пустое


def parse_number(raw: Any) -> NumberParseResult:
    """
    Преобразует значение ячейки в число.

    Отдельно учитывает разницу между "пустая ячейка" и "числовой ноль" —
    это требование ТЗ (раздел 7): агрегировать оба как 0, но в отчёте
    указывать, что исходная ячейка была пустой.
    """
    if raw is None:
        return NumberParseResult(None, True, False)

    if isinstance(raw, (int, float)):
        if isinstance(raw, float) and np.isnan(raw):
            return NumberParseResult(None, True, False)
        return NumberParseResult(float(raw), False, False)

    s = str(raw)
    s = s.translate(_SPACE_TRANSLATE)
    s = s.replace(" ", "").replace("\t", "")
    if s == "" or s == "-":
        return NumberParseResult(None, True, False)

    s = s.replace(",", ".")
    # иногда встречаются двойные минусы/плюсы из-за копипаста — не чиним магически
    try:
        val = float(s)
        return NumberParseResult(val, False, False)
    except ValueError:
        return NumberParseResult(None, False, True)


def numbers_match(a: Optional[float], b: Optional[float], abs_tol: float, rel_tol_pct: float) -> bool:
    """Совпадение с учётом абсолютной ИЛИ относительной погрешности."""
    av = 0.0 if a is None else a
    bv = 0.0 if b is None else b
    diff = abs(bv - av)
    if diff <= abs_tol:
        return True
    if av != 0:
        rel = abs(diff / av) * 100.0
        if rel <= rel_tol_pct:
            return True
        return False
    # эталон = 0, а проверяемое отлично от нуля -> не совпадает
    # (если и проверяемое 0, diff уже был 0 и мы вышли раньше)
    return False


def percent_deviation(etalon: Optional[float], checked: Optional[float]) -> Optional[str]:
    """
    Строковое представление относительного отклонения, % (см. ТЗ раздел 9).

    * "0%"              — оба значения равны нулю (или отсутствуют)
    * "не рассчитывается" — эталон = 0, проверяемое != 0
    * иначе — число, отформатированное с 4 знаками после запятой
    """
    ev = 0.0 if etalon is None else etalon
    cv = 0.0 if checked is None else checked
    if ev == 0 and cv == 0:
        return "0%"
    if ev == 0 and cv != 0:
        return "не рассчитывается"
    pct = (cv - ev) / ev * 100.0
    return f"{pct:.4f}%"


# =====================================================================
# 3. ЧТЕНИЕ СЫРОЙ СЕТКИ ЛИСТА
# =====================================================================

def list_sheet_names(file_bytes: bytes) -> list[str]:
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True, read_only=True)
    names = wb.sheetnames
    wb.close()
    return names


def read_sheet_grid(file_bytes: bytes, sheet_name: str, max_rows: Optional[int] = None) -> list[list[Any]]:
    """
    Читает лист как список списков (по значениям, без формул).
    Возвращает "прямоугольную" сетку — все строки одной длины.
    """
    wb = load_workbook(io.BytesIO(file_bytes), data_only=True)
    if sheet_name not in wb.sheetnames:
        raise ValueError(f"Лист '{sheet_name}' не найден в файле")
    ws: Worksheet = wb[sheet_name]

    grid: list[list[Any]] = []
    max_col = ws.max_column
    max_row = ws.max_row if max_rows is None else min(ws.max_row, max_rows)
    for row in ws.iter_rows(min_row=1, max_row=max_row, max_col=max_col, values_only=True):
        grid.append(list(row))

    # выравниваем длину строк на всякий случай
    width = max((len(r) for r in grid), default=0)
    for r in grid:
        if len(r) < width:
            r.extend([None] * (width - len(r)))
    return grid


# =====================================================================
# 4. АВТООПРЕДЕЛЕНИЕ ЗАГОЛОВКА И СТОЛБЦОВ
# =====================================================================

TARGET_FIELDS = [
    "source_num",
    "source_name",
    "zv_name",
    "norm_gs",
    "norm_ty",
    "fact_gs",
    "fact_ty",
]

FIELD_LABELS = {
    "source_num": "№ источника",
    "source_name": "Наименование источника",
    "zv_name": "Наименование ЗВ",
    "norm_gs": "Норматив, г/с",
    "norm_ty": "Норматив, тонн/год",
    "fact_gs": "Факт, г/с",
    "fact_ty": "Факт, тонн/год",
}


def _cell_text(v: Any) -> str:
    if v is None:
        return ""
    return str(v).strip().lower()


def _ffill_row(values: list[Any]) -> list[Any]:
    """Заполняет пропуски в списке предыдущим непустым значением (слева направо)."""
    out = []
    last = None
    for v in values:
        if v is not None and str(v).strip() != "":
            last = v
        out.append(last)
    return out


def _match_field(combined: str) -> Optional[str]:
    """
    Определяет, к какому целевому полю относится столбец, по объединённому
    тексту заголовка (родительская "категория" + непосредственный заголовок).
    Порядок проверок важен — более специфичные условия идут раньше.
    """
    has_source = "источник" in combined
    has_name = "наименование" in combined

    if has_source and has_name:
        return "source_name"

    if has_source and (
        "номер" in combined or re.search(r"№", combined) or "4 знак" in combined or "4знак" in combined
    ) and not has_name:
        return "source_num"

    if has_name and ("загрязняющ" in combined or re.search(r"\bзв\b", combined)):
        return "zv_name"
    if not has_source and not has_name and re.fullmatch(r"\s*зв\s*", combined):
        return "zv_name"

    has_norm = "норматив" in combined
    has_fact = "фактич" in combined or ("факт" in combined and "фактор" not in combined)

    has_gs = "г/с" in combined.replace(" ", "")
    has_tonn = "тонн" in combined or "т/год" in combined.replace(" ", "")
    has_year = "год" in combined
    has_quarter = "кварт" in combined or re.search(r"тонн\s*/?\s*кв", combined)

    if has_norm and has_gs:
        return "norm_gs"
    if has_norm and has_tonn and has_year and not has_quarter:
        return "norm_ty"
    if has_fact and has_gs:
        return "fact_gs"
    if has_fact and has_tonn and has_year and not has_quarter:
        return "fact_ty"

    return None


def detect_header_and_columns(grid: list[list[Any]], scan_rows: int = 20) -> dict:
    """
    Пытается автоматически найти строку заголовка и сопоставить столбцы
    целевым полям (TARGET_FIELDS), не полагаясь на фиксированные номера
    столбцов — только на текст заголовков (и, при многоуровневых
    заголовках, на текст строки НАД заголовком, объединённый forward-fill).

    Возвращает словарь:
        {
            "header_row": int (0-based индекс строки заголовка) или None,
            "data_start_row": int (0-based, первая вероятная строка данных),
            "columns": {field: col_index или None, ...},
            "confidence": "high" | "low",
            "all_headers_preview": [(col_idx, combined_text), ...]  # для ручного выбора
        }
    """
    n_rows = min(scan_rows, len(grid))
    best_row = None
    best_cols: dict[str, Optional[int]] = {f: None for f in TARGET_FIELDS}
    best_score = -1
    best_preview: list[tuple[int, str]] = []

    for r in range(n_rows):
        row = grid[r]
        parent = _ffill_row(grid[r - 1]) if r > 0 else [None] * len(row)

        cols: dict[str, Optional[int]] = {f: None for f in TARGET_FIELDS}
        preview: list[tuple[int, str]] = []
        for c, val in enumerate(row):
            parent_text = _cell_text(parent[c]) if c < len(parent) else ""
            cell_text = _cell_text(val)
            combined = f"{parent_text} {cell_text}".strip()
            preview.append((c, combined))
            if not combined:
                continue
            field_guess = _match_field(combined)
            if field_guess and cols[field_guess] is None:
                cols[field_guess] = c

        score = sum(1 for v in cols.values() if v is not None)
        # обязательные поля для того, чтобы строка вообще считалась заголовком
        required_ok = cols["source_num"] is not None and cols["zv_name"] is not None
        if required_ok and score > best_score:
            best_score = score
            best_row = r
            best_cols = cols
            best_preview = preview

    if best_row is None:
        return {
            "header_row": None,
            "data_start_row": None,
            "columns": {f: None for f in TARGET_FIELDS},
            "confidence": "low",
            "all_headers_preview": [],
        }

    confidence = "high" if best_score >= 6 else "low"
    return {
        "header_row": best_row,
        "data_start_row": best_row + 1,
        "columns": best_cols,
        "confidence": confidence,
        "all_headers_preview": best_preview,
    }


# =====================================================================
# 5. ИЗВЛЕЧЕНИЕ ЗАПИСЕЙ ИЗ СЫРОЙ СЕТКИ
# =====================================================================

@dataclass
class RawRecord:
    row_number: int          # 1-based номер строки в исходном файле (для отчёта об ошибках)
    source_num_raw: Any
    source_num: Optional[str]
    source_name: str
    zv_name_raw: str
    zv_normalized: str
    zv_canonical: str
    norm_gs: NumberParseResult
    norm_ty: NumberParseResult
    fact_gs: NumberParseResult
    fact_ty: NumberParseResult


@dataclass
class ProcessingError:
    file_label: str
    sheet: str
    row_number: int
    source_num_raw: Any
    zv_name_raw: Any
    bad_value: Any
    description: str


_TOTAL_ROW_MARKERS = ("всего", "итого", "итог:", "всего:")


def _is_total_row(row: list[Any]) -> bool:
    for v in row:
        if isinstance(v, str) and v.strip().lower().rstrip(":") in ("всего", "итого", "итог"):
            return True
    return False


def _is_stray_numeric_zv(zv_raw: Any) -> bool:
    """
    Название загрязняющего вещества, состоящее ТОЛЬКО из цифр (например "5"),
    почти наверняка не является реальным веществом — таких веществ не бывает.
    Это обрывок служебной строки (нумерация граф таблицы), который иногда
    просачивается в данные и не ловится _is_numbering_row, если рядом стоящий
    столбец не входит в сопоставленные поля (из-за чего последовательность
    чисел получается с "дыркой", например 4, 5, 6, 7, 8, 10 — пропущена 9 —
    и проверка на "подряд идущие числа" не срабатывает).
    """
    if zv_raw is None:
        return False
    s = str(zv_raw).strip()
    if not s:
        return False
    return s.isdigit() and len(s) <= 6


def _is_numbering_row(row: list[Any], cols: dict[str, Optional[int]]) -> bool:
    """Строка вида (1, 2, 3, 4, 5, ...) — служебная нумерация граф, не данные."""
    present = [row[c] for c in cols.values() if c is not None and c < len(row)]
    if not present:
        return False
    try:
        nums = [int(v) for v in present if v is not None]
    except (TypeError, ValueError):
        return False
    if len(nums) < 2:
        return False
    return nums == list(range(nums[0], nums[0] + len(nums)))


def extract_records(
    grid: list[list[Any]],
    header_info: dict,
    file_label: str,
    sheet_name: str,
) -> tuple[list[RawRecord], list[ProcessingError]]:
    """
    Извлекает записи из сырой сетки, начиная со строки данных, с учётом:
        * forward-fill номера и наименования источника (объединённые ячейки);
        * пропуска служебных строк нумерации граф и строк "Всего/Итого";
        * нормализации номера источника и наименования ЗВ;
        * разбора числовых значений с журналированием ошибок.
    """
    cols = header_info["columns"]
    data_start = header_info["data_start_row"]
    records: list[RawRecord] = []
    errors: list[ProcessingError] = []

    if data_start is None:
        return records, errors

    last_src_num_raw: Any = None
    last_src_name: str = ""

    for r in range(data_start, len(grid)):
        row = grid[r]
        row_number = r + 1  # 1-based для человека

        if all(v is None or str(v).strip() == "" for v in row):
            continue
        if _is_total_row(row):
            continue
        if _is_numbering_row(row, cols):
            continue

        src_num_col = cols.get("source_num")
        src_name_col = cols.get("source_name")
        zv_col = cols.get("zv_name")

        raw_src_num = row[src_num_col] if src_num_col is not None and src_num_col < len(row) else None
        raw_src_name = row[src_name_col] if src_name_col is not None and src_name_col < len(row) else None

        if raw_src_num is not None and str(raw_src_num).strip() != "":
            last_src_num_raw = raw_src_num
            if raw_src_name is not None and str(raw_src_name).strip() != "":
                last_src_name = str(raw_src_name).strip()
        elif raw_src_name is not None and str(raw_src_name).strip() != "":
            last_src_name = str(raw_src_name).strip()

        zv_raw = row[zv_col] if zv_col is not None and zv_col < len(row) else None
        if zv_raw is None or str(zv_raw).strip() == "":
            # строка без вещества — скорее всего пустая строка-разделитель
            continue
        if _is_stray_numeric_zv(zv_raw):
            errors.append(ProcessingError(
                file_label=file_label, sheet=sheet_name, row_number=row_number,
                source_num_raw=last_src_num_raw, zv_name_raw=zv_raw, bad_value=zv_raw,
                description=(
                    "Название вещества — просто число, похоже на обрывок служебной "
                    "строки (нумерация граф таблицы); строка пропущена и не считается веществом"
                ),
            ))
            continue

        source_num = normalize_source_num(last_src_num_raw)
        if source_num is None:
            errors.append(ProcessingError(
                file_label=file_label, sheet=sheet_name, row_number=row_number,
                source_num_raw=last_src_num_raw, zv_name_raw=zv_raw, bad_value=last_src_num_raw,
                description="Не удалось определить номер источника (4 цифры)",
            ))
            continue

        zv_normalized, zv_canonical = normalize_zv(zv_raw)

        def _get(col_key: str) -> NumberParseResult:
            c = cols.get(col_key)
            if c is None or c >= len(row):
                return NumberParseResult(None, True, False)
            res = parse_number(row[c])
            if res.error:
                errors.append(ProcessingError(
                    file_label=file_label, sheet=sheet_name, row_number=row_number,
                    source_num_raw=last_src_num_raw, zv_name_raw=zv_raw, bad_value=row[c],
                    description=f"Некорректное числовое значение в столбце '{FIELD_LABELS[col_key]}'",
                ))
            return res

        norm_gs = _get("norm_gs")
        norm_ty = _get("norm_ty")
        fact_gs = _get("fact_gs")
        fact_ty = _get("fact_ty")

        records.append(RawRecord(
            row_number=row_number,
            source_num_raw=last_src_num_raw,
            source_num=source_num,
            source_name=last_src_name,
            zv_name_raw=str(zv_raw).strip(),
            zv_normalized=zv_normalized,
            zv_canonical=zv_canonical,
            norm_gs=norm_gs, norm_ty=norm_ty, fact_gs=fact_gs, fact_ty=fact_ty,
        ))

    return records, errors


# =====================================================================
# 6. АГРЕГАЦИЯ
# =====================================================================

@dataclass
class AggregatedRecord:
    source_num: str
    source_names: str          # уникальные наименования через "; "
    zv_names: str               # уникальные исходные наименования через "; "
    zv_canonical: str
    norm_gs: float
    norm_ty: float
    fact_gs: float
    fact_ty: float
    row_count: int
    any_blank: bool             # была ли хотя бы одна пустая ячейка среди слагаемых


def aggregate_records(records: list[RawRecord]) -> dict[tuple[str, str], AggregatedRecord]:
    """
    Группирует записи по (номер источника, канонический ключ ЗВ) и суммирует
    четыре числовых показателя. НЕ усредняет. Сохраняет количество строк и
    все уникальные наименования источника/ЗВ, встретившиеся в группе.
    """
    groups: dict[tuple[str, str], list[RawRecord]] = {}
    for rec in records:
        key = (rec.source_num, rec.zv_canonical)
        groups.setdefault(key, []).append(rec)

    result: dict[tuple[str, str], AggregatedRecord] = {}
    for key, recs in groups.items():
        norm_gs = sum(r.norm_gs.value or 0.0 for r in recs)
        norm_ty = sum(r.norm_ty.value or 0.0 for r in recs)
        fact_gs = sum(r.fact_gs.value or 0.0 for r in recs)
        fact_ty = sum(r.fact_ty.value or 0.0 for r in recs)
        any_blank = any(
            r.norm_gs.was_blank or r.norm_ty.was_blank or r.fact_gs.was_blank or r.fact_ty.was_blank
            for r in recs
        )
        source_names = "; ".join(dict.fromkeys(r.source_name for r in recs if r.source_name))
        zv_names = "; ".join(dict.fromkeys(r.zv_name_raw for r in recs))
        result[key] = AggregatedRecord(
            source_num=key[0], source_names=source_names or "", zv_names=zv_names,
            zv_canonical=key[1], norm_gs=norm_gs, norm_ty=norm_ty, fact_gs=fact_gs, fact_ty=fact_ty,
            row_count=len(recs), any_blank=any_blank,
        )
    return result


def sum_all(agg: dict[tuple[str, str], AggregatedRecord], field: str) -> float:
    return sum(getattr(v, field) for v in agg.values())


def sum_raw(records: list[RawRecord], field: str) -> float:
    total = 0.0
    for r in records:
        npr: NumberParseResult = getattr(r, field)
        total += npr.value or 0.0
    return total


# =====================================================================
# 7. СОПОСТАВЛЕНИЕ
# =====================================================================

STATUS_MATCH = "Совпадает"
STATUS_DIFF = "Расхождение"
STATUS_MISSING_IN_CHECKED = "Отсутствует в проверяемом файле"
STATUS_EXTRA_IN_CHECKED = "Лишняя строка в проверяемом файле"
STATUS_FUZZY = "Возможное совпадение"
STATUS_ERROR = "Ошибка исходных данных"

FUZZY_THRESHOLD = 85  # % схожести rapidfuzz, ниже которого совпадение не предлагается


@dataclass
class ComparisonRow:
    source_num: str
    source_name_etalon: str
    source_name_checked: str
    zv_name_etalon: str
    zv_name_checked: str
    zv_canonical: str

    norm_gs_e: Optional[float]
    norm_gs_c: Optional[float]
    norm_ty_e: Optional[float]
    norm_ty_c: Optional[float]
    fact_gs_e: Optional[float]
    fact_gs_c: Optional[float]
    fact_ty_e: Optional[float]
    fact_ty_c: Optional[float]

    rows_e: int
    rows_c: int
    similarity: Optional[float]  # коэффициент схожести названий ЗВ (0-100), только для fuzzy
    status: str
    comment: str


def _diff_block(e: Optional[float], c: Optional[float], abs_tol: float, rel_tol: float):
    ev = 0.0 if e is None else e
    cv = 0.0 if c is None else c
    diff = cv - ev
    abs_diff = abs(diff)
    pct = percent_deviation(e, c)
    ok = numbers_match(e, c, abs_tol, rel_tol)
    return diff, abs_diff, pct, ok


def compare_aggregated(
    etalon_agg: dict[tuple[str, str], AggregatedRecord],
    checked_agg: dict[tuple[str, str], AggregatedRecord],
    abs_tol: float,
    rel_tol_pct: float,
    enable_fuzzy: bool = True,
) -> list[ComparisonRow]:
    """
    Сопоставляет агрегированные записи эталона и проверяемого файла.

    Порядок:
        1. точное совпадение по (источник, канонический ключ ЗВ);
        2. для непарных остатков — нечёткое сравнение наименований ЗВ
           СТРОГО в пределах одного номера источника (rapidfuzz), статус
           "Возможное совпадение", совпадением не считается автоматически;
        3. всё, что осталось без пары — "Отсутствует в проверяемом файле"
           или "Лишняя строка в проверяемом файле".
    """
    e_keys = set(etalon_agg)
    c_keys = set(checked_agg)
    common = e_keys & c_keys
    only_e = e_keys - c_keys
    only_c = c_keys - e_keys

    rows: list[ComparisonRow] = []
    matched_e: set[tuple[str, str]] = set()
    matched_c: set[tuple[str, str]] = set()

    def make_row(er: Optional[AggregatedRecord], cr: Optional[AggregatedRecord],
                 status: str, comment: str, similarity: Optional[float] = None) -> ComparisonRow:
        src_num = (er or cr).source_num
        return ComparisonRow(
            source_num=src_num,
            source_name_etalon=er.source_names if er else "",
            source_name_checked=cr.source_names if cr else "",
            zv_name_etalon=er.zv_names if er else "",
            zv_name_checked=cr.zv_names if cr else "",
            zv_canonical=(er or cr).zv_canonical,
            norm_gs_e=er.norm_gs if er else None, norm_gs_c=cr.norm_gs if cr else None,
            norm_ty_e=er.norm_ty if er else None, norm_ty_c=cr.norm_ty if cr else None,
            fact_gs_e=er.fact_gs if er else None, fact_gs_c=cr.fact_gs if cr else None,
            fact_ty_e=er.fact_ty if er else None, fact_ty_c=cr.fact_ty if cr else None,
            rows_e=er.row_count if er else 0, rows_c=cr.row_count if cr else 0,
            similarity=similarity, status=status, comment=comment,
        )

    # --- 1. точные совпадения ---
    for key in sorted(common):
        er = etalon_agg[key]
        cr = checked_agg[key]

        blocks = {
            "норматив, г/с": _diff_block(er.norm_gs, cr.norm_gs, abs_tol, rel_tol_pct),
            "норматив, тонн/год": _diff_block(er.norm_ty, cr.norm_ty, abs_tol, rel_tol_pct),
            "факту, г/с": _diff_block(er.fact_gs, cr.fact_gs, abs_tol, rel_tol_pct),
            "факту, тонн/год": _diff_block(er.fact_ty, cr.fact_ty, abs_tol, rel_tol_pct),
        }
        mismatches = [name for name, b in blocks.items() if not b[3]]

        comments = []
        name_note = None
        if er.source_names and cr.source_names and er.source_names.strip().lower() != cr.source_names.strip().lower():
            name_note = "Различается только наименование источника"

        if not mismatches:
            status = STATUS_MATCH
            comment = "" if not name_note else name_note
        else:
            status = STATUS_DIFF
            if len(mismatches) == 4:
                comment = "Расхождение по всем 4 показателям"
            elif len(mismatches) == 1:
                comment = f"Расхождение по {mismatches[0]}"
            else:
                comment = f"Расхождение по {len(mismatches)} из 4 показателей: " + ", ".join(mismatches)
            if name_note:
                comment += f"; {name_note}"

        rows.append(make_row(er, cr, status, comment))
        matched_e.add(key)
        matched_c.add(key)

    remaining_e = {k: etalon_agg[k] for k in only_e}
    remaining_c = {k: checked_agg[k] for k in only_c}

    # --- 2. нечёткое сравнение в пределах одного источника ---
    if enable_fuzzy and fuzz is not None and remaining_e and remaining_c:
        e_by_src: dict[str, list[tuple[str, str]]] = {}
        for k in remaining_e:
            e_by_src.setdefault(k[0], []).append(k)
        c_by_src: dict[str, list[tuple[str, str]]] = {}
        for k in remaining_c:
            c_by_src.setdefault(k[0], []).append(k)

        paired_e: set[tuple[str, str]] = set()
        paired_c: set[tuple[str, str]] = set()

        for src in sorted(set(e_by_src) & set(c_by_src)):
            e_candidates = [k for k in e_by_src[src] if k not in paired_e]
            c_candidates = [k for k in c_by_src[src] if k not in paired_c]
            # жадное сопоставление по убыванию схожести
            scored = []
            for ek in e_candidates:
                for ck in c_candidates:
                    score = fuzz.token_sort_ratio(etalon_agg[ek].zv_canonical, checked_agg[ck].zv_canonical)
                    if score >= FUZZY_THRESHOLD:
                        scored.append((score, ek, ck))
            scored.sort(key=lambda x: -x[0])
            for score, ek, ck in scored:
                if ek in paired_e or ck in paired_c:
                    continue
                er = etalon_agg[ek]
                cr = checked_agg[ck]
                comment = f"Предполагаемое совпадение по наименованию ЗВ — {score:.0f}%"
                rows.append(make_row(er, cr, STATUS_FUZZY, comment, similarity=float(score)))
                paired_e.add(ek)
                paired_c.add(ck)

        for k in paired_e:
            remaining_e.pop(k, None)
        for k in paired_c:
            remaining_c.pop(k, None)

    # --- 3. непарные остатки ---
    for key in sorted(remaining_e):
        er = remaining_e[key]
        rows.append(make_row(er, None, STATUS_MISSING_IN_CHECKED,
                              "В проверяемом файле отсутствует источник/вещество"))

    for key in sorted(remaining_c):
        cr = remaining_c[key]
        rows.append(make_row(None, cr, STATUS_EXTRA_IN_CHECKED,
                              "В эталоне отсутствует загрязняющее вещество"))

    rows.sort(key=lambda r: (r.source_num, r.zv_name_etalon or r.zv_name_checked))
    return rows


# =====================================================================
# 8. СВОДНЫЕ РАСЧЁТЫ
# =====================================================================

@dataclass
class SourceSummary:
    source_num: str
    zv_count_etalon: int
    zv_count_checked: int
    match_count: int
    diff_count: int
    missing_count: int
    extra_count: int
    fuzzy_count: int
    error_count: int
    sums_etalon: dict[str, float]
    sums_checked: dict[str, float]
    status: str


def build_source_summary(rows: list[ComparisonRow]) -> list[SourceSummary]:
    by_src: dict[str, list[ComparisonRow]] = {}
    for r in rows:
        by_src.setdefault(r.source_num, []).append(r)

    out: list[SourceSummary] = []
    for src in sorted(by_src):
        rs = by_src[src]
        zv_e = sum(1 for r in rs if r.norm_gs_e is not None or r.fact_gs_e is not None or r.status in (STATUS_MATCH, STATUS_DIFF, STATUS_FUZZY, STATUS_MISSING_IN_CHECKED))
        zv_c = sum(1 for r in rs if r.status in (STATUS_MATCH, STATUS_DIFF, STATUS_FUZZY, STATUS_EXTRA_IN_CHECKED))
        match_count = sum(1 for r in rs if r.status == STATUS_MATCH)
        diff_count = sum(1 for r in rs if r.status == STATUS_DIFF)
        missing_count = sum(1 for r in rs if r.status == STATUS_MISSING_IN_CHECKED)
        extra_count = sum(1 for r in rs if r.status == STATUS_EXTRA_IN_CHECKED)
        fuzzy_count = sum(1 for r in rs if r.status == STATUS_FUZZY)
        error_count = sum(1 for r in rs if r.status == STATUS_ERROR)

        sums_e = {f: sum((getattr(r, f"{f}_e") or 0.0) for r in rs) for f in ("norm_gs", "norm_ty", "fact_gs", "fact_ty")}
        sums_c = {f: sum((getattr(r, f"{f}_c") or 0.0) for r in rs) for f in ("norm_gs", "norm_ty", "fact_gs", "fact_ty")}

        if diff_count or missing_count or extra_count or error_count:
            status = "Есть расхождения"
        elif fuzzy_count:
            status = "Требует проверки"
        else:
            status = "Совпадает"

        out.append(SourceSummary(
            source_num=src, zv_count_etalon=zv_e, zv_count_checked=zv_c,
            match_count=match_count, diff_count=diff_count, missing_count=missing_count,
            extra_count=extra_count, fuzzy_count=fuzzy_count, error_count=error_count,
            sums_etalon=sums_e, sums_checked=sums_c, status=status,
        ))
    return out


@dataclass
class ControlSumRow:
    metric: str
    etalon_sum: float
    checked_sum: float
    diff: float
    ok: bool


def build_control_sums(rows: list[ComparisonRow], abs_tol: float, rel_tol_pct: float) -> list[ControlSumRow]:
    metrics = [
        ("норматив, г/с", "norm_gs"),
        ("норматив, тонн/год", "norm_ty"),
        ("факт, г/с", "fact_gs"),
        ("факт, тонн/год", "fact_ty"),
    ]
    out = []
    for label, f in metrics:
        e_sum = sum((getattr(r, f"{f}_e") or 0.0) for r in rows)
        c_sum = sum((getattr(r, f"{f}_c") or 0.0) for r in rows)
        diff = c_sum - e_sum
        ok = numbers_match(e_sum, c_sum, abs_tol, rel_tol_pct)
        out.append(ControlSumRow(label, e_sum, c_sum, diff, ok))
    return out


# =====================================================================
# 9. ЭКСПОРТ В EXCEL
# =====================================================================

FONT_NAME = "Arial"

FILL_MATCH = PatternFill("solid", fgColor="C6E0B4")      # зелёный
FILL_DIFF = PatternFill("solid", fgColor="F8CBAD")       # красный
FILL_MISSING = PatternFill("solid", fgColor="FCE4D6")    # оранжевый (отсутствует в проверяемом)
FILL_EXTRA = PatternFill("solid", fgColor="FFF2CC")      # жёлтый (лишняя строка)
FILL_FUZZY = PatternFill("solid", fgColor="DDEBF7")      # голубой (возможное совпадение)
FILL_ERROR = PatternFill("solid", fgColor="D9D9D9")      # серый (ошибка исходных данных)

STATUS_FILL = {
    STATUS_MATCH: FILL_MATCH,
    STATUS_DIFF: FILL_DIFF,
    STATUS_MISSING_IN_CHECKED: FILL_MISSING,
    STATUS_EXTRA_IN_CHECKED: FILL_EXTRA,
    STATUS_FUZZY: FILL_FUZZY,
    STATUS_ERROR: FILL_ERROR,
}

MAIN_HEADERS = [
    "№ источника",
    "Наименование источника (эталон)",
    "Наименование источника (проверяемый)",
    "Загрязняющее вещество (эталон)",
    "Загрязняющее вещество (проверяемый)",
    "Нормализованное наименование ЗВ",
    "Норматив г/с — эталон", "Норматив г/с — проверяемый", "Разница, норматив г/с",
    "Отклонение, норматив г/с, %", "Результат, норматив г/с",
    "Норматив т/год — эталон", "Норматив т/год — проверяемый", "Разница, норматив т/год",
    "Отклонение, норматив т/год, %", "Результат, норматив т/год",
    "Факт г/с — эталон", "Факт г/с — проверяемый", "Разница, факт г/с",
    "Отклонение, факт г/с, %", "Результат, факт г/с",
    "Факт т/год — эталон", "Факт т/год — проверяемый", "Разница, факт т/год",
    "Отклонение, факт т/год, %", "Результат, факт т/год",
    "Строк в эталоне", "Строк в проверяемом",
    "Коэффициент сходства ЗВ, %",
    "Общий статус", "Комментарий",
]


def _num_result_label(ok: bool) -> str:
    return "ОК" if ok else "Отличается"


def _row_to_main_values(r: ComparisonRow, abs_tol: float, rel_tol_pct: float) -> list[Any]:
    d_ngs, ad_ngs, p_ngs, ok_ngs = _diff_block(r.norm_gs_e, r.norm_gs_c, abs_tol, rel_tol_pct)
    d_nty, ad_nty, p_nty, ok_nty = _diff_block(r.norm_ty_e, r.norm_ty_c, abs_tol, rel_tol_pct)
    d_fgs, ad_fgs, p_fgs, ok_fgs = _diff_block(r.fact_gs_e, r.fact_gs_c, abs_tol, rel_tol_pct)
    d_fty, ad_fty, p_fty, ok_fty = _diff_block(r.fact_ty_e, r.fact_ty_c, abs_tol, rel_tol_pct)

    return [
        r.source_num, r.source_name_etalon, r.source_name_checked,
        r.zv_name_etalon, r.zv_name_checked, r.zv_canonical,
        r.norm_gs_e, r.norm_gs_c, d_ngs, p_ngs, _num_result_label(ok_ngs),
        r.norm_ty_e, r.norm_ty_c, d_nty, p_nty, _num_result_label(ok_nty),
        r.fact_gs_e, r.fact_gs_c, d_fgs, p_fgs, _num_result_label(ok_fgs),
        r.fact_ty_e, r.fact_ty_c, d_fty, p_fty, _num_result_label(ok_fty),
        r.rows_e, r.rows_c,
        r.similarity if r.similarity is not None else None,
        r.status, r.comment,
    ]


def _style_header(ws: Worksheet, headers: list[str], row: int = 1):
    header_font = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill("solid", fgColor="2F5597")
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=c, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _autofit(ws: Worksheet, n_cols: int, n_rows: int, header_row: int = 1, max_width: int = 55):
    for c in range(1, n_cols + 1):
        col_letter = get_column_letter(c)
        max_len = len(str(ws.cell(row=header_row, column=c).value or ""))
        for r in range(header_row + 1, n_rows + 1):
            v = ws.cell(row=r, column=c).value
            if v is not None:
                l = len(str(v))
                if l > max_len:
                    max_len = l
        ws.column_dimensions[col_letter].width = min(max_len + 2, max_width)


def _write_main_sheet(wb: Workbook, name: str, rows: list[ComparisonRow], abs_tol: float, rel_tol_pct: float,
                       numeric_cols: Optional[list[int]] = None):
    ws = wb.create_sheet(name)
    _style_header(ws, MAIN_HEADERS)
    normal_font = Font(name=FONT_NAME, size=10)
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    if numeric_cols is None:
        numeric_cols = [7, 8, 9, 12, 13, 14, 17, 18, 19, 22, 23, 24]

    r_idx = 1
    for r in rows:
        r_idx += 1
        values = _row_to_main_values(r, abs_tol, rel_tol_pct)
        for c, v in enumerate(values, start=1):
            cell = ws.cell(row=r_idx, column=c, value=v)
            cell.font = normal_font
            cell.border = border
            if c in numeric_cols and isinstance(v, (int, float)):
                cell.number_format = "0.000000"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        fill = STATUS_FILL.get(r.status)
        if fill:
            for c in range(1, len(MAIN_HEADERS) + 1):
                ws.cell(row=r_idx, column=c).fill = fill

    ws.freeze_panes = "A2"
    if r_idx >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(len(MAIN_HEADERS))}{r_idx}"
    _autofit(ws, len(MAIN_HEADERS), r_idx)
    return ws


def export_to_excel(
    rows: list[ComparisonRow],
    source_summary: list[SourceSummary],
    control_sums: list[ControlSumRow],
    errors: list[ProcessingError],
    settings: dict,
    abs_tol: float,
    rel_tol_pct: float,
) -> bytes:
    """Формирует итоговый Excel-файл со всеми листами и возвращает его как bytes."""
    wb = Workbook()
    wb.remove(wb.active)  # уберём дефолтный пустой лист, создадим сами по порядку

    normal_font = Font(name=FONT_NAME, size=10)
    thin = Side(style="thin", color="B7B7B7")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # 1. Все результаты
    _write_main_sheet(wb, "Все результаты", rows, abs_tol, rel_tol_pct)

    # 2. Расхождения
    diff_statuses = {STATUS_DIFF, STATUS_MISSING_IN_CHECKED, STATUS_EXTRA_IN_CHECKED, STATUS_FUZZY, STATUS_ERROR}
    diff_rows = [r for r in rows if r.status in diff_statuses]
    _write_main_sheet(wb, "Расхождения", diff_rows, abs_tol, rel_tol_pct)

    # 3. Только нормативы
    ws_norm = wb.create_sheet("Только нормативы")
    norm_headers = ["№ источника", "ЗВ (эталон)", "Норматив г/с — эталон", "Норматив г/с — проверяемый",
                    "Разница г/с", "Норматив т/год — эталон", "Норматив т/год — проверяемый", "Разница т/год",
                    "Статус"]
    _style_header(ws_norm, norm_headers)
    ridx = 1
    for r in rows:
        ridx += 1
        d_gs = (r.norm_gs_c or 0.0) - (r.norm_gs_e or 0.0)
        d_ty = (r.norm_ty_c or 0.0) - (r.norm_ty_e or 0.0)
        vals = [r.source_num, r.zv_name_etalon or r.zv_name_checked, r.norm_gs_e, r.norm_gs_c, d_gs,
                r.norm_ty_e, r.norm_ty_c, d_ty, r.status]
        for c, v in enumerate(vals, start=1):
            cell = ws_norm.cell(row=ridx, column=c, value=v)
            cell.font = normal_font
            cell.border = border
            if c in (3, 4, 5, 6, 7, 8) and isinstance(v, (int, float)):
                cell.number_format = "0.000000"
        fill = STATUS_FILL.get(r.status)
        if fill:
            for c in range(1, len(norm_headers) + 1):
                ws_norm.cell(row=ridx, column=c).fill = fill
    ws_norm.freeze_panes = "A2"
    ws_norm.auto_filter.ref = f"A1:{get_column_letter(len(norm_headers))}{ridx}"
    _autofit(ws_norm, len(norm_headers), ridx)

    # 4. Только фактические
    ws_fact = wb.create_sheet("Только фактические")
    fact_headers = ["№ источника", "ЗВ (эталон)", "Факт г/с — эталон", "Факт г/с — проверяемый",
                    "Разница г/с", "Факт т/год — эталон", "Факт т/год — проверяемый", "Разница т/год",
                    "Статус"]
    _style_header(ws_fact, fact_headers)
    ridx = 1
    for r in rows:
        ridx += 1
        d_gs = (r.fact_gs_c or 0.0) - (r.fact_gs_e or 0.0)
        d_ty = (r.fact_ty_c or 0.0) - (r.fact_ty_e or 0.0)
        vals = [r.source_num, r.zv_name_etalon or r.zv_name_checked, r.fact_gs_e, r.fact_gs_c, d_gs,
                r.fact_ty_e, r.fact_ty_c, d_ty, r.status]
        for c, v in enumerate(vals, start=1):
            cell = ws_fact.cell(row=ridx, column=c, value=v)
            cell.font = normal_font
            cell.border = border
            if c in (3, 4, 5, 6, 7, 8) and isinstance(v, (int, float)):
                cell.number_format = "0.000000"
        fill = STATUS_FILL.get(r.status)
        if fill:
            for c in range(1, len(fact_headers) + 1):
                ws_fact.cell(row=ridx, column=c).fill = fill
    ws_fact.freeze_panes = "A2"
    ws_fact.auto_filter.ref = f"A1:{get_column_letter(len(fact_headers))}{ridx}"
    _autofit(ws_fact, len(fact_headers), ridx)

    # 5. Сводка по источникам
    ws_src = wb.create_sheet("Сводка по источникам")
    src_headers = ["№ источника", "Веществ в эталоне", "Веществ в проверяемом", "Совпадений", "Расхождений",
                   "Отсутствует ЗВ", "Лишних ЗВ",
                   "Сумма норматив г/с (эталон)", "Сумма норматив г/с (пров.)",
                   "Сумма норматив т/год (эталон)", "Сумма норматив т/год (пров.)",
                   "Сумма факт г/с (эталон)", "Сумма факт г/с (пров.)",
                   "Сумма факт т/год (эталон)", "Сумма факт т/год (пров.)",
                   "Статус источника"]
    _style_header(ws_src, src_headers)
    ridx = 1
    for s in source_summary:
        ridx += 1
        vals = [s.source_num, s.zv_count_etalon, s.zv_count_checked, s.match_count, s.diff_count,
                s.missing_count, s.extra_count,
                s.sums_etalon["norm_gs"], s.sums_checked["norm_gs"],
                s.sums_etalon["norm_ty"], s.sums_checked["norm_ty"],
                s.sums_etalon["fact_gs"], s.sums_checked["fact_gs"],
                s.sums_etalon["fact_ty"], s.sums_checked["fact_ty"],
                s.status]
        for c, v in enumerate(vals, start=1):
            cell = ws_src.cell(row=ridx, column=c, value=v)
            cell.font = normal_font
            cell.border = border
            if c in (8, 9, 10, 11, 12, 13, 14, 15) and isinstance(v, (int, float)):
                cell.number_format = "0.000000"
        if s.status == "Есть расхождения":
            fill = FILL_DIFF
        elif s.status == "Требует проверки":
            fill = FILL_FUZZY
        else:
            fill = FILL_MATCH
        for c in range(1, len(src_headers) + 1):
            ws_src.cell(row=ridx, column=c).fill = fill
    ws_src.freeze_panes = "A2"
    ws_src.auto_filter.ref = f"A1:{get_column_letter(len(src_headers))}{ridx}"
    _autofit(ws_src, len(src_headers), ridx)

    # 6. Контроль сумм
    ws_ctrl = wb.create_sheet("Контроль сумм")
    ctrl_headers = ["Показатель", "Сумма — эталон", "Сумма — проверяемый", "Разница", "Результат"]
    _style_header(ws_ctrl, ctrl_headers)
    ridx = 1
    for cs in control_sums:
        ridx += 1
        vals = [cs.metric, cs.etalon_sum, cs.checked_sum, cs.diff, "ОК" if cs.ok else "Расхождение"]
        for c, v in enumerate(vals, start=1):
            cell = ws_ctrl.cell(row=ridx, column=c, value=v)
            cell.font = normal_font
            cell.border = border
            if c in (2, 3, 4) and isinstance(v, (int, float)):
                cell.number_format = "0.000000"
        fill = FILL_MATCH if cs.ok else FILL_DIFF
        for c in range(1, len(ctrl_headers) + 1):
            ws_ctrl.cell(row=ridx, column=c).fill = fill
    ws_ctrl.freeze_panes = "A2"
    _autofit(ws_ctrl, len(ctrl_headers), ridx)

    # 7. Ошибки обработки
    ws_err = wb.create_sheet("Ошибки обработки")
    err_headers = ["Файл", "Лист", "Строка", "Номер источника (исходный)", "Наименование ЗВ (исходное)",
                   "Проблемное значение", "Описание ошибки"]
    _style_header(ws_err, err_headers)
    ridx = 1
    for e in errors:
        ridx += 1
        vals = [e.file_label, e.sheet, e.row_number, e.source_num_raw, e.zv_name_raw, e.bad_value, e.description]
        for c, v in enumerate(vals, start=1):
            cell = ws_err.cell(row=ridx, column=c, value=v)
            cell.font = normal_font
            cell.border = border
        for c in range(1, len(err_headers) + 1):
            ws_err.cell(row=ridx, column=c).fill = FILL_ERROR
    ws_err.freeze_panes = "A2"
    if ridx >= 1:
        ws_err.auto_filter.ref = f"A1:{get_column_letter(len(err_headers))}{ridx}"
    _autofit(ws_err, len(err_headers), ridx)

    # 8. Настройки
    ws_set = wb.create_sheet("Настройки")
    ws_set["A1"] = "Параметр"
    ws_set["B1"] = "Значение"
    for c in (1, 2):
        cell = ws_set.cell(row=1, column=c)
        cell.font = Font(name=FONT_NAME, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5597")
    ridx = 1
    for label, value in settings.items():
        ridx += 1
        ws_set.cell(row=ridx, column=1, value=label).font = normal_font
        ws_set.cell(row=ridx, column=2, value=str(value)).font = normal_font
    ridx += 1
    ws_set.cell(row=ridx, column=1, value="Абсолютная погрешность").font = normal_font
    ws_set.cell(row=ridx, column=2, value=abs_tol).font = normal_font
    ridx += 1
    ws_set.cell(row=ridx, column=1, value="Относительная погрешность, %").font = normal_font
    ws_set.cell(row=ridx, column=2, value=rel_tol_pct).font = normal_font
    ridx += 1
    ws_set.cell(row=ridx, column=1, value="Дата и время формирования отчёта").font = normal_font
    ws_set.cell(row=ridx, column=2, value=datetime.now().strftime("%Y-%m-%d %H:%M:%S")).font = normal_font
    ridx += 1
    ws_set.cell(row=ridx, column=1, value="Словарь синонимов ЗВ (использованный)").font = normal_font
    ws_set.cell(row=ridx, column=2, value="; ".join("/".join(sorted(g)) for g in SYNONYM_GROUPS)).font = normal_font
    ws_set.column_dimensions["A"].width = 45
    ws_set.column_dimensions["B"].width = 70

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
