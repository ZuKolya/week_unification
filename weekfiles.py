import os
from datetime import date
from copy import copy

from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation

try:
    from tqdm import tqdm
except ImportError:
    tqdm = None


SRC_DIR = r"C:\Users\zubovnikolay\Desktop\diffday"
OUT_DIR = r"C:\Users\zubovnikolay\Desktop"
OUT_NAME = f"diffday_{date.today().isoformat()}.xlsx"
OUT_PATH = os.path.join(OUT_DIR, OUT_NAME)

HIDE_COLUMNS = [
    "address_changed", "country_changed", "country_new", "country_old",
    "has_adv_changed", "has_adv_old", "is_online_new",
    "has_adv_new", "is_online_old",
    "main_rubric_name_old", "is_new_org", "is_online_changed",
    "main_rubric_name_new", "main_rubric_name_changed",
    "priority_new", "company_name_short_ru_changed",
    "rubric_names_changed", "priority_old", "change_status",
]


def is_filled(value) -> bool:
    """Ячейка заполнена, если не None и не пустая строка после strip."""
    if value is None:
        return False
    if isinstance(value, str):
        return value.strip() != ""
    return True


def copy_cell(src_cell, dst_cell):
    """
    Копирует значение + оформление ячейки
    """
    dst_cell.value = src_cell.value

    dst_cell.font = copy(src_cell.font)
    dst_cell.border = copy(src_cell.border)
    dst_cell.fill = copy(src_cell.fill)
    dst_cell.number_format = src_cell.number_format
    dst_cell.protection = copy(src_cell.protection)
    dst_cell.alignment = copy(src_cell.alignment)

    if src_cell.hyperlink:
        dst_cell.hyperlink = copy(src_cell.hyperlink)
    if src_cell.comment:
        dst_cell.comment = copy(src_cell.comment)


def copy_row_dimension(src_ws, src_row_idx: int, dst_ws, dst_row_idx: int):
    src_dim = src_ws.row_dimensions.get(src_row_idx)
    dst_dim = dst_ws.row_dimensions[dst_row_idx]
    if src_dim is not None:
        dst_dim.height = src_dim.height
        dst_dim.hidden = src_dim.hidden
        dst_dim.outlineLevel = src_dim.outlineLevel
        dst_dim.collapsed = src_dim.collapsed


def _max_col_from_dimensions(ws) -> int:
    """Последний затронутый столбец по column_dimensions (учитывает 'A:C')."""
    last = 1
    for k in ws.column_dimensions.keys():
        if not isinstance(k, str):
            continue
        if ":" in k:
            a, b = k.split(":", 1)
            if a.isalpha():
                last = max(last, column_index_from_string(a))
            if b.isalpha():
                last = max(last, column_index_from_string(b))
        else:
            if k.isalpha():
                last = max(last, column_index_from_string(k))
    return last


def copy_column_widths(src_ws, dst_ws, max_col: int):
    """Переносим ширины столбцов 1..max_col."""
    for col in range(1, max_col + 1):
        letter = get_column_letter(col)
        src_dim = src_ws.column_dimensions[letter]
        if src_dim.width is not None:
            dst_ws.column_dimensions[letter].width = src_dim.width


def hide_columns_by_header(dst_ws, header_row: int, columns_to_hide: list[str], max_col: int):
    """
    Скрывает столбцы в итоговом листе по именам заголовков.
    """
    # карта: header_value -> index
    header_map = {}
    for c in range(1, max_col + 1):
        v = dst_ws.cell(header_row, c).value
        if isinstance(v, str) and v != "":
            header_map[v] = c

    for name in columns_to_hide:
        idx = header_map.get(name)
        if idx is None:
            continue
        letter = get_column_letter(idx)
        dst_ws.column_dimensions[letter].hidden = True


def copy_data_validations_from_sheet(src_ws, dst_ws):
    """Best-effort перенос Data Validation"""
    if not hasattr(src_ws, "data_validations") or src_ws.data_validations is None:
        return
    dvs = list(src_ws.data_validations.dataValidation)
    if not dvs:
        return

    for dv in dvs:
        dv_new = DataValidation(
            type=dv.type,
            formula1=dv.formula1,
            formula2=dv.formula2,
            operator=dv.operator,
            allow_blank=dv.allow_blank,
            showDropDown=dv.showDropDown,
            showInputMessage=dv.showInputMessage,
            showErrorMessage=dv.showErrorMessage,
            errorTitle=dv.errorTitle,
            error=dv.error,
            promptTitle=dv.promptTitle,
            prompt=dv.prompt,
            imeMode=dv.imeMode,
            errorStyle=dv.errorStyle,
        )
        for rng in dv.ranges:
            dv_new.add(str(rng))
        dst_ws.add_data_validation(dv_new)


def main():
    files = [
        os.path.join(SRC_DIR, f)
        for f in os.listdir(SRC_DIR)
        if f.lower().endswith(".xlsx") and not f.startswith("~$")
    ]
    files.sort()

    if not files:
        raise RuntimeError(f"В папке нет .xlsx файлов: {SRC_DIR}")

    out_wb = Workbook()
    out_ws = out_wb.active
    out_ws.title = "diffday"

    out_row = 1
    verified_col = None
    max_col = None
    initialized_from_first = False

    file_iter = tqdm(files, desc="Файлы", leave=True) if tqdm is not None else files

    for path in file_iter:
        fname = os.path.basename(path)

        wb = load_workbook(path)  # не read_only, чтобы переносились стили
        ws = wb.worksheets[0]

        if not initialized_from_first:
            # max_col: максимум из (последний непустой заголовок) и (настроенные column_dimensions)
            header_values = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
            while header_values and (header_values[-1] is None or str(header_values[-1]).strip() == ""):
                header_values.pop()
            last_header_col = max(1, len(header_values))
            last_dim_col = _max_col_from_dimensions(ws)
            max_col = max(last_header_col, last_dim_col)

            # ищем verified в строке 1
            for c in range(1, max_col + 1):
                if ws.cell(1, c).value == "verified":
                    verified_col = c
                    break
            if verified_col is None:
                raise RuntimeError(f'В файле "{fname}" не найден заголовок колонки "verified" в 1 строке.')

            # копируем шапку
            for c in range(1, max_col + 1):
                copy_cell(ws.cell(1, c), out_ws.cell(out_row, c))
            copy_row_dimension(ws, 1, out_ws, out_row)

            # ширины столбцов
            copy_column_widths(ws, out_ws, max_col)

            # переносим выпадашки (best-effort)
            copy_data_validations_from_sheet(ws, out_ws)

            # ЯВНО скрываем нужные столбцы по списку
            hide_columns_by_header(out_ws, header_row=out_row, columns_to_hide=HIDE_COLUMNS, max_col=max_col)

            out_row += 1
            initialized_from_first = True

        # сканируем строки и копируем только те, где verified заполнена
        row_range = range(2, ws.max_row + 1)
        if tqdm is not None:
            row_range = tqdm(row_range, total=max(0, ws.max_row - 1), desc=f"Строки: {fname}", leave=False)

        for r in row_range:
            if not is_filled(ws.cell(r, verified_col).value):
                continue

            for c in range(1, max_col + 1):
                copy_cell(ws.cell(r, c), out_ws.cell(out_row, c))
            copy_row_dimension(ws, r, out_ws, out_row)
            out_row += 1

        wb.close()

    out_wb.save(OUT_PATH)
    msg = f"Готово. Сохранено: {OUT_PATH}"
    if tqdm is not None:
        tqdm.write(msg)
    else:
        print(msg)


if __name__ == "__main__":
    main()
