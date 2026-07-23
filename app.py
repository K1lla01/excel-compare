# -*- coding: utf-8 -*-
"""
app.py — Streamlit-приложение для сравнения двух Excel-файлов с данными
о выбросах загрязняющих веществ (эталонный файл vs проверяемый файл).

Запуск:
    pip install -r requirements.txt
    streamlit run app.py

Подробности — см. README.md.
"""

from __future__ import annotations

import traceback
from datetime import datetime

import pandas as pd
import streamlit as st
from openpyxl.utils.exceptions import InvalidFileException

import comparison as cmp

st.set_page_config(page_title="Сравнение выбросов ЗВ", layout="wide")

st.title("Сравнение выбросов загрязняющих веществ")
st.caption(
    "Загрузите эталонный файл и проверяемый файл. Программа сама попытается "
    "определить структуру таблиц; при необходимости можно скорректировать "
    "выбор столбцов вручную."
)

TARGET_FIELDS = cmp.TARGET_FIELDS
FIELD_LABELS = cmp.FIELD_LABELS


# ---------------------------------------------------------------------
# Вспомогательные функции интерфейса
# ---------------------------------------------------------------------

def _read_file_bytes(uploaded_file) -> bytes:
    return uploaded_file.getvalue()


def _safe_list_sheets(file_bytes: bytes, label: str) -> list[str] | None:
    try:
        return cmp.list_sheet_names(file_bytes)
    except InvalidFileException:
        st.error(f"«{label}» не является корректным Excel-файлом (.xlsx).")
    except Exception as e:
        st.error(f"Не удалось открыть «{label}»: {e}")
    return None


def _column_picker(label_prefix: str, header_info: dict, grid: list, key_prefix: str) -> dict:
    """
    Показывает пользователю блок выпадающих списков для ручного назначения
    столбцов, если автоопределение дало низкую уверенность (или по желанию
    пользователя). Возвращает итоговый словарь {field: col_index or None}.
    """
    header_row = header_info["header_row"]
    if header_row is None:
        st.warning(
            f"{label_prefix}: не удалось автоматически найти строку заголовка. "
            "Выберите её и столбцы вручную."
        )
        header_row = st.number_input(
            f"{label_prefix}: номер строки заголовка (с 1)", min_value=1,
            max_value=max(len(grid), 1), value=1, key=f"{key_prefix}_header_row",
        ) - 1
        parent = [None] * len(grid[0]) if grid else []
    else:
        parent = None

    row = grid[header_row] if header_row < len(grid) else []
    options = ["(не использовать)"] + [
        f"Столбец {i + 1}: {str(v)[:40] if v is not None else '(пусто)'}" for i, v in enumerate(row)
    ]

    cols = dict(header_info["columns"])
    result = {}
    st.markdown(f"**{label_prefix} — сопоставление столбцов (строка заголовка №{header_row + 1})**")
    ui_cols = st.columns(len(TARGET_FIELDS))
    for i, field in enumerate(TARGET_FIELDS):
        current = cols.get(field)
        default_idx = (current + 1) if current is not None else 0
        with ui_cols[i]:
            choice = st.selectbox(
                FIELD_LABELS[field], options, index=default_idx,
                key=f"{key_prefix}_{field}",
            )
        if choice == "(не использовать)":
            result[field] = None
        else:
            result[field] = int(choice.split(":")[0].replace("Столбец", "").strip()) - 1

    return {"header_row": header_row, "data_start_row": header_row + 1, "columns": result,
            "confidence": header_info.get("confidence", "low")}


def _preview_table(grid: list, header_info: dict, n: int = 10) -> pd.DataFrame:
    cols = header_info["columns"]
    data_start = header_info["data_start_row"] or 0
    rows = []
    last_num, last_name = None, ""
    shown = 0
    for r in range(data_start, len(grid)):
        if shown >= n:
            break
        row = grid[r]
        raw_num = row[cols["source_num"]] if cols.get("source_num") is not None and cols["source_num"] < len(row) else None
        raw_name = row[cols["source_name"]] if cols.get("source_name") is not None and cols["source_name"] < len(row) else None
        if raw_num not in (None, ""):
            last_num = raw_num
        if raw_name not in (None, ""):
            last_name = raw_name
        zv = row[cols["zv_name"]] if cols.get("zv_name") is not None and cols["zv_name"] < len(row) else None
        if zv in (None, ""):
            continue
        def _val(field):
            c = cols.get(field)
            return row[c] if c is not None and c < len(row) else None
        rows.append({
            "№ источника (норм.)": cmp.normalize_source_num(last_num),
            "Наименование источника": last_name,
            "ЗВ (исходное)": zv,
            "Норматив г/с": _val("norm_gs"),
            "Норматив т/год": _val("norm_ty"),
            "Факт г/с": _val("fact_gs"),
            "Факт т/год": _val("fact_ty"),
        })
        shown += 1
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------
# 1. Загрузка файлов
# ---------------------------------------------------------------------

col1, col2 = st.columns(2)
with col1:
    st.subheader("1. Эталонный файл")
    etalon_file = st.file_uploader("Загрузите эталонный Excel-файл", type=["xlsx"], key="etalon_upload")
with col2:
    st.subheader("2. Проверяемый файл")
    checked_file = st.file_uploader("Загрузите проверяемый Excel-файл", type=["xlsx"], key="checked_upload")

if not etalon_file or not checked_file:
    st.info("Загрузите оба файла, чтобы продолжить.")
    st.stop()

etalon_bytes = _read_file_bytes(etalon_file)
checked_bytes = _read_file_bytes(checked_file)

etalon_sheets = _safe_list_sheets(etalon_bytes, "эталонный файл")
checked_sheets = _safe_list_sheets(checked_bytes, "проверяемый файл")

if not etalon_sheets or not checked_sheets:
    st.stop()

col1, col2 = st.columns(2)
with col1:
    etalon_sheet = st.selectbox("Лист эталонного файла", etalon_sheets, key="etalon_sheet")
with col2:
    checked_sheet = st.selectbox("Лист проверяемого файла", checked_sheets, key="checked_sheet")

try:
    etalon_grid = cmp.read_sheet_grid(etalon_bytes, etalon_sheet)
    checked_grid = cmp.read_sheet_grid(checked_bytes, checked_sheet)
except Exception as e:
    st.error(f"Не удалось прочитать лист: {e}")
    st.stop()

if not etalon_grid or not checked_grid:
    st.error("Один из выбранных листов пуст.")
    st.stop()

# ---------------------------------------------------------------------
# 2. Определение структуры (авто + ручная коррекция)
# ---------------------------------------------------------------------

st.subheader("3. Определение структуры таблиц")

etalon_header_info = cmp.detect_header_and_columns(etalon_grid)
checked_header_info = cmp.detect_header_and_columns(checked_grid)

manual_override = st.checkbox(
    "Настроить сопоставление столбцов вручную",
    value=(etalon_header_info["confidence"] == "low" or checked_header_info["confidence"] == "low"),
)

with st.expander("Эталонный файл — предварительный просмотр и структура", expanded=manual_override):
    if manual_override:
        etalon_header_info = _column_picker("Эталон", etalon_header_info, etalon_grid, "etalon")
    else:
        st.write(
            f"Строка заголовка: {etalon_header_info['header_row'] + 1 if etalon_header_info['header_row'] is not None else '—'} "
            f"(уверенность: {etalon_header_info['confidence']})"
        )
        mapping_df = pd.DataFrame([
            {"Поле": FIELD_LABELS[f], "Столбец №": (etalon_header_info["columns"][f] + 1) if etalon_header_info["columns"][f] is not None else "не найден"}
            for f in TARGET_FIELDS
        ])
        st.dataframe(mapping_df, use_container_width=True, hide_index=True)
    st.write("Предпросмотр первых 10 строк после преобразования:")
    st.dataframe(_preview_table(etalon_grid, etalon_header_info), use_container_width=True)

with st.expander("Проверяемый файл — предварительный просмотр и структура", expanded=manual_override):
    if manual_override:
        checked_header_info = _column_picker("Проверяемый", checked_header_info, checked_grid, "checked")
    else:
        st.write(
            f"Строка заголовка: {checked_header_info['header_row'] + 1 if checked_header_info['header_row'] is not None else '—'} "
            f"(уверенность: {checked_header_info['confidence']})"
        )
        mapping_df = pd.DataFrame([
            {"Поле": FIELD_LABELS[f], "Столбец №": (checked_header_info["columns"][f] + 1) if checked_header_info["columns"][f] is not None else "не найден"}
            for f in TARGET_FIELDS
        ])
        st.dataframe(mapping_df, use_container_width=True, hide_index=True)
    st.write("Предпросмотр первых 10 строк после преобразования:")
    st.dataframe(_preview_table(checked_grid, checked_header_info), use_container_width=True)

required_ok = all(
    hi["columns"].get("source_num") is not None and hi["columns"].get("zv_name") is not None
    for hi in (etalon_header_info, checked_header_info)
)
if not required_ok:
    st.error(
        "Не удалось определить обязательные столбцы (№ источника и наименование ЗВ) "
        "хотя бы в одном из файлов. Включите ручную настройку столбцов выше."
    )
    st.stop()

# ---------------------------------------------------------------------
# 3. Погрешность и запуск сравнения
# ---------------------------------------------------------------------

st.subheader("4. Параметры сравнения")
col1, col2, col3 = st.columns(3)
with col1:
    abs_tol = st.number_input("Абсолютная погрешность", min_value=0.0, value=0.000001, format="%.6f")
with col2:
    rel_tol_pct = st.number_input("Относительная погрешность, %", min_value=0.0, value=0.01, format="%.4f")
with col3:
    enable_fuzzy = st.checkbox("Нечёткое сравнение наименований ЗВ", value=True)

run = st.button("Сравнить", type="primary")

if not run:
    st.stop()

# ---------------------------------------------------------------------
# 4. Обработка
# ---------------------------------------------------------------------

try:
    with st.spinner("Извлечение и агрегация данных…"):
        etalon_records, etalon_errors = cmp.extract_records(etalon_grid, etalon_header_info, "Эталон", etalon_sheet)
        checked_records, checked_errors = cmp.extract_records(checked_grid, checked_header_info, "Проверяемый", checked_sheet)

        if not etalon_records:
            st.error("В эталонном файле не найдено ни одной строки с данными. Проверьте выбор листа и столбцов.")
            st.stop()
        if not checked_records:
            st.error("В проверяемом файле не найдено ни одной строки с данными. Проверьте выбор листа и столбцов.")
            st.stop()

        etalon_agg = cmp.aggregate_records(etalon_records)
        checked_agg = cmp.aggregate_records(checked_records)

        # контроль качества до/после агрегации
        sum_before_e = {f: cmp.sum_raw(etalon_records, f) for f in ("norm_gs", "norm_ty", "fact_gs", "fact_ty")}
        sum_after_e = {f: cmp.sum_all(etalon_agg, f) for f in ("norm_gs", "norm_ty", "fact_gs", "fact_ty")}
        sum_before_c = {f: cmp.sum_raw(checked_records, f) for f in ("norm_gs", "norm_ty", "fact_gs", "fact_ty")}
        sum_after_c = {f: cmp.sum_all(checked_agg, f) for f in ("norm_gs", "norm_ty", "fact_gs", "fact_ty")}

        balance_ok = True
        for f in sum_before_e:
            if not cmp.numbers_match(sum_before_e[f], sum_after_e[f], abs_tol, rel_tol_pct):
                balance_ok = False
            if not cmp.numbers_match(sum_before_c[f], sum_after_c[f], abs_tol, rel_tol_pct):
                balance_ok = False

    with st.spinner("Сопоставление…"):
        comparison_rows = cmp.compare_aggregated(etalon_agg, checked_agg, abs_tol, rel_tol_pct, enable_fuzzy)
        source_summary = cmp.build_source_summary(comparison_rows)
        control_sums = cmp.build_control_sums(comparison_rows, abs_tol, rel_tol_pct)

    all_errors = etalon_errors + checked_errors

except Exception as e:
    st.error("Во время обработки произошла ошибка.")
    st.exception(e)
    st.stop()

# ---------------------------------------------------------------------
# 5. Контроль качества обработки
# ---------------------------------------------------------------------

st.subheader("5. Контроль качества обработки")

qc_col1, qc_col2 = st.columns(2)
with qc_col1:
    st.markdown("**Эталонный файл**")
    st.write(f"Считано строк с данными: {len(etalon_records)}")
    st.write(f"Уникальных источников: {len({r.source_num for r in etalon_records})}")
    st.write(f"Уникальных сочетаний «источник + ЗВ»: {len(etalon_agg)}")
    st.write(f"Строк с ошибками: {len(etalon_errors)}")
with qc_col2:
    st.markdown("**Проверяемый файл**")
    st.write(f"Считано строк с данными: {len(checked_records)}")
    st.write(f"Уникальных источников: {len({r.source_num for r in checked_records})}")
    st.write(f"Уникальных сочетаний «источник + ЗВ»: {len(checked_agg)}")
    st.write(f"Строк с ошибками: {len(checked_errors)}")

if balance_ok:
    st.success("Баланс сумм до и после группировки сходится (в пределах погрешности).")
else:
    st.warning(
        "Внимание: баланс сумм до и после группировки не сходится в пределах заданной "
        "погрешности. Подробности — в листе «Ошибки обработки» итогового файла."
    )

# ---------------------------------------------------------------------
# 6. Краткая статистика результатов
# ---------------------------------------------------------------------

st.subheader("6. Результаты сравнения")

n_match = sum(1 for r in comparison_rows if r.status == cmp.STATUS_MATCH)
n_diff = sum(1 for r in comparison_rows if r.status == cmp.STATUS_DIFF)
n_missing = sum(1 for r in comparison_rows if r.status == cmp.STATUS_MISSING_IN_CHECKED)
n_extra = sum(1 for r in comparison_rows if r.status == cmp.STATUS_EXTRA_IN_CHECKED)
n_fuzzy = sum(1 for r in comparison_rows if r.status == cmp.STATUS_FUZZY)
n_errors_total = len(all_errors)

metric_cols = st.columns(7)
metric_cols[0].metric("Совпадений в эталоне", len(etalon_agg))
metric_cols[1].metric("Совпадений в проверяемом", len(checked_agg))
metric_cols[2].metric("Полных совпадений", n_match)
metric_cols[3].metric("Расхождений", n_diff)
metric_cols[4].metric("Нет в проверяемом", n_missing)
metric_cols[5].metric("Лишних строк", n_extra)
metric_cols[6].metric("Возможных совпадений", n_fuzzy)

if n_errors_total:
    st.warning(f"Обнаружено ошибок обработки: {n_errors_total} (см. лист «Ошибки обработки»).")

# ---------------------------------------------------------------------
# 7. Фильтры и таблица расхождений на экране
# ---------------------------------------------------------------------

st.subheader("7. Таблица результатов")

df = pd.DataFrame([
    {
        "№ источника": r.source_num,
        "Источник (эталон)": r.source_name_etalon,
        "Источник (проверяемый)": r.source_name_checked,
        "ЗВ (эталон)": r.zv_name_etalon,
        "ЗВ (проверяемый)": r.zv_name_checked,
        "Норматив г/с — эталон": r.norm_gs_e,
        "Норматив г/с — проверяемый": r.norm_gs_c,
        "Норматив т/год — эталон": r.norm_ty_e,
        "Норматив т/год — проверяемый": r.norm_ty_c,
        "Факт г/с — эталон": r.fact_gs_e,
        "Факт г/с — проверяемый": r.fact_gs_c,
        "Факт т/год — эталон": r.fact_ty_e,
        "Факт т/год — проверяемый": r.fact_ty_c,
        "Схожесть, %": r.similarity,
        "Статус": r.status,
        "Комментарий": r.comment,
    }
    for r in comparison_rows
])

filt_col1, filt_col2, filt_col3, filt_col4 = st.columns(4)
with filt_col1:
    src_filter = st.text_input("Фильтр: № источника содержит")
with filt_col2:
    zv_filter = st.text_input("Фильтр: вещество содержит")
with filt_col3:
    status_options = ["Все"] + sorted(df["Статус"].unique().tolist())
    status_filter = st.selectbox("Фильтр: общий статус", status_options)
with filt_col4:
    only_diffs = st.checkbox("Показать только расхождения", value=False)

filtered = df.copy()
if src_filter:
    filtered = filtered[filtered["№ источника"].str.contains(src_filter, case=False, na=False)]
if zv_filter:
    mask = (
        filtered["ЗВ (эталон)"].str.contains(zv_filter, case=False, na=False)
        | filtered["ЗВ (проверяемый)"].str.contains(zv_filter, case=False, na=False)
    )
    filtered = filtered[mask]
if status_filter != "Все":
    filtered = filtered[filtered["Статус"] == status_filter]
if only_diffs:
    filtered = filtered[filtered["Статус"] != cmp.STATUS_MATCH]

st.dataframe(filtered, use_container_width=True, height=420)

# ---------------------------------------------------------------------
# 8. Топ-20 расхождений по каждому показателю
# ---------------------------------------------------------------------

st.subheader("8. Наибольшие расхождения по показателям")

top_tabs = st.tabs(["Норматив, г/с", "Норматив, т/год", "Факт, г/с", "Факт, т/год"])
top_fields = [
    ("norm_gs_e", "norm_gs_c", "Норматив г/с"),
    ("norm_ty_e", "norm_ty_c", "Норматив т/год"),
    ("fact_gs_e", "fact_gs_c", "Факт г/с"),
    ("fact_ty_e", "fact_ty_c", "Факт т/год"),
]
for tab, (fe, fc, label) in zip(top_tabs, top_fields):
    with tab:
        tmp = []
        for r in comparison_rows:
            ev = getattr(r, fe) or 0.0
            cv = getattr(r, fc) or 0.0
            tmp.append({
                "№ источника": r.source_num,
                "Вещество": r.zv_name_etalon or r.zv_name_checked,
                f"{label} — эталон": ev,
                f"{label} — проверяемый": cv,
                "Абс. разница": abs(cv - ev),
                "Статус": r.status,
            })
        top_df = pd.DataFrame(tmp).sort_values("Абс. разница", ascending=False).head(20)
        st.dataframe(top_df, use_container_width=True)

# ---------------------------------------------------------------------
# 9. Экспорт в Excel
# ---------------------------------------------------------------------

st.subheader("9. Скачать полный результат")

settings = {
    "Эталонный файл": etalon_file.name,
    "Лист эталонного файла": etalon_sheet,
    "Проверяемый файл": checked_file.name,
    "Лист проверяемого файла": checked_sheet,
}

with st.spinner("Формирование Excel-файла…"):
    excel_bytes = cmp.export_to_excel(
        comparison_rows, source_summary, control_sums, all_errors, settings, abs_tol, rel_tol_pct,
    )

st.download_button(
    label="Скачать результат в Excel",
    data=excel_bytes,
    file_name=f"Сравнение_выбросов_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
)
