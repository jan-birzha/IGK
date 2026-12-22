from __future__ import annotations

import os
import shutil
import time
import tkinter as tk
from contextlib import nullcontext
from tkinter import filedialog, messagebox, ttk
from typing import Any

from config import (
    DATA_START_ROW,
    DEFAULT_FILENAME_COL,
    DEFAULT_TOTAL_COL,
    EXCEL_EXTENSIONS,
    L6_L7_FIELDS,
    L_COLUMN,
    MANUAL_ROW15_COLS,
    MANUAL_ROW15_FIELDS,
    R_COLUMN,
    RDO_HEADER_FIELDS,
    UI,
    XL_CALCULATION_MANUAL,
    XL_SHIFT_DOWN,
    XL_TEXT_FORMAT,
)
from utils import (
    bind_entry_paste_shortcuts,
    bind_text_paste_shortcuts,
    collect_files_with_extensions_recursive,
    dialog_parent,
    prepare_modal_dialog,
    show_modal_dialog,
)

try:
    import openpyxl

    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    import pythoncom
    import win32com.client as win32
    import win32timezone  # noqa: F401 - required for PyInstaller to bundle pywin32's timezone module

    HAS_WIN32 = True
except ImportError:
    HAS_WIN32 = False


# ── Защита от формульной инъекции в Excel (CWE-1236) ───────────────────────
# Строки, начинающиеся с одного из этих символов, Excel может интерпретировать
# как формулу при присвоении через .Value по COM, независимо от NumberFormat.
_FORMULA_LEAD_CHARS = ("=", "+", "-", "@", "\t", "\r")


def _sanitize_excel_text(value: object) -> object:
    """
    Нейтрализует потенциальную формульную инъекцию: если строка начинается
    с символа, который Excel трактует как признак формулы, добавляет ведущий
    апостроф, форсирующий текстовый тип ячейки.
    Значения, не являющиеся строками (числа, даты), возвращаются как есть.
    """
    if isinstance(value, str) and value.startswith(_FORMULA_LEAD_CHARS):
        return "'" + value
    return value


def _read_range_row_values(block) -> tuple:
    if block is None:
        return ()
    if (
        isinstance(block, (tuple, list))
        and block
        and isinstance(block[0], (tuple, list))
    ):
        return tuple(block[0])
    if isinstance(block, (tuple, list)):
        return tuple(block)
    return (block,)


def _write_column_values(ws, start_row: int, col: int, values: list) -> None:
    if not values:
        return

    top = ws.Cells(start_row, col)
    bottom = ws.Cells(start_row + len(values) - 1, col)
    target_range = ws.Range(top, bottom) if len(values) > 1 else top

    # Эта функция используется и для текстовых данных (имена файлов), и для
    # чисто числовых (порядковая нумерация в столбце A). Форсируем текстовый
    # формат и нейтрализуем ведущие формульные символы только когда среди
    # значений реально есть строки — иначе не ломаем числовое форматирование.
    has_strings = any(isinstance(v, str) for v in values)
    if has_strings:
        try:
            target_range.NumberFormat = XL_TEXT_FORMAT
            target_range.NumberFormatLocal = XL_TEXT_FORMAT
        except Exception:
            pass
        values = [_sanitize_excel_text(v) for v in values]

    if len(values) == 1:
        top.Value = values[0]
        return
    ws.Range(top, bottom).Value = tuple((v,) for v in values)


# msoAutomationSecurityForceDisable — принудительно отключает выполнение ЛЮБЫХ
# макросов (включая legacy Sub Auto_Open, который срабатывает при открытии
# файла независимо от Application.EnableEvents) без уведомления пользователя.
MSO_AUTOMATION_SECURITY_FORCE_DISABLE = 3


def _configure_excel_fast(excel) -> None:
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    excel.EnableEvents = False

    # КРИТИЧНО: файлы .xlsx/.xlsm/.xls открываются из произвольной папки,
    # выбранной пользователем, и могут содержать вредоносные макросы
    # (CWE-95, Code Injection). DisplayAlerts=False скрывает от пользователя
    # штатное предупреждение Excel про макросы, поэтому отключение макросов
    # ниже не опционально — при сбое обработка должна прерываться, а не
    # продолжаться в "тихом" режиме с ослабленной защитой.
    try:
        excel.AutomationSecurity = MSO_AUTOMATION_SECURITY_FORCE_DISABLE
    except Exception as exc:
        raise RuntimeError(
            "Не удалось принудительно отключить макросы Excel (AutomationSecurity). "
            "Обработка файлов остановлена в целях безопасности."
        ) from exc

    try:
        excel.Calculation = XL_CALCULATION_MANUAL
    except Exception:
        pass
    try:
        excel.Interactive = False
    except Exception:
        pass


def _restore_excel_defaults(excel) -> None:
    try:
        excel.ScreenUpdating = True
        excel.DisplayAlerts = True
        excel.EnableEvents = True
        excel.CutCopyMode = False
        excel.Interactive = True
    except Exception:
        pass


def name_select_folder(parent: tk.Misc | None = None) -> str | None:
    folder_path = filedialog.askdirectory(
        parent=dialog_parent(parent), title="Выберите папку"
    )
    return folder_path or None


def name_list_filenames_recursive(folder_path: str) -> list[str]:
    file_names: list[str] = []
    for _current_dir, _sub_dirs, files in os.walk(folder_path):
        for file_name in files:
            file_names.append(file_name)
    return file_names


def name_select_target_file(parent: tk.Misc | None = None) -> str | None:
    file_path = filedialog.askopenfilename(
        parent=dialog_parent(parent),
        title="Выберите файл Excel для вставки данных",
        filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls")],
    )
    return file_path or None


def _cell_text(value: object) -> str:
    if value is None:
        return ""
    return str(value).strip()


def _find_filename_column(ws) -> int:
    block = ws.Range(ws.Cells(12, 1), ws.Cells(14, 39)).Value
    if block is None:
        return DEFAULT_FILENAME_COL
    rows = block if isinstance(block[0], (tuple, list)) else (block,)
    for header_row in rows:
        for col_idx, val in enumerate(header_row, start=1):
            if val and "название файла" in _cell_text(val).lower():
                return col_idx
    return DEFAULT_FILENAME_COL


def _find_total_column(ws, search_row: int) -> int:
    block = ws.Range(ws.Cells(search_row, 1), ws.Cells(search_row, 39)).Value
    row_values = _read_range_row_values(block)
    for col_idx, val in enumerate(row_values, start=1):
        if _cell_text(val).lower() == "итого":
            cell = ws.Cells(search_row, col_idx)
            if cell.MergeCells:
                return cell.MergeArea.Column
            return col_idx
    return DEFAULT_TOTAL_COL


def _unmerge_row_cells(ws, row: int, columns: tuple[str, ...]) -> None:
    for col_letter in columns:
        cell = ws.Range(f"{col_letter}{row}")
        if cell.MergeCells:
            cell.MergeArea.UnMerge()


def _open_workbook(excel, file_path: str):
    abs_path = os.path.normpath(os.path.abspath(file_path))
    if not os.path.isfile(abs_path):
        raise FileNotFoundError(f"Файл не найден: {abs_path}")

    normalized = abs_path.lower()
    for workbook in excel.Workbooks:
        try:
            if os.path.normpath(workbook.FullName).lower() == normalized:
                return workbook
        except Exception:
            continue

    try:
        return excel.Workbooks.Open(abs_path)
    except Exception:
        return excel.Workbooks.Open(
            Filename=abs_path,
            UpdateLinks=0,
            ReadOnly=False,
            IgnoreReadOnlyRecommended=True,
            AddToMru=False,
        )


def _is_numeric_value(value: object) -> tuple[bool, float]:
    if value is None:
        return False, 0.0
    if isinstance(value, (int, float)):
        return True, float(value)
    text = _cell_text(value).replace(",", ".")
    if not text:
        return False, 0.0
    try:
        return True, float(text)
    except ValueError:
        return False, 0.0


def _cell_target_range(cell):
    if cell.MergeCells:
        return cell.MergeArea
    return cell


def _set_text_format(ws, row: int, col: int) -> None:
    target = _cell_target_range(ws.Cells(row, col))
    target.NumberFormat = XL_TEXT_FORMAT
    try:
        target.NumberFormatLocal = XL_TEXT_FORMAT
    except Exception:
        pass


def _ensure_manual_row_text_format(ws, row: int = DATA_START_ROW) -> None:
    for col in MANUAL_ROW15_COLS:
        _set_text_format(ws, row, col)


def _set_cell_display_value(ws, row: int, col: int, value: str) -> None:
    if not value:
        return
    cell = ws.Cells(row, col)
    target = _cell_target_range(cell)
    target.NumberFormat = XL_TEXT_FORMAT
    try:
        target.NumberFormatLocal = XL_TEXT_FORMAT
    except Exception:
        pass
    # Доп. слой защиты (defense in depth) поверх NumberFormat="@": COM может
    # трактовать строку, начинающуюся с "=", "+" и т.п., как формулу даже
    # при текстовом формате ячейки (CWE-1236, Formula Injection).
    target.Cells(1, 1).Value = _sanitize_excel_text(value)


def _read_manual_row_values(ws, row: int = DATA_START_ROW) -> dict[int, str]:
    block = ws.Range(ws.Cells(row, 2), ws.Cells(row, 6)).Value
    cells = _read_range_row_values(block)
    return {
        2: _cell_text(cells[0]) if len(cells) > 0 else "",
        3: _cell_text(cells[1]) if len(cells) > 1 else "",
        5: _cell_text(cells[3]) if len(cells) > 3 else "",
    }


def _read_manual_row15_openpyxl(path: str) -> dict[int, str] | None:
    if not HAS_OPENPYXL:
        return None
    ext = os.path.splitext(path)[1].lower()
    if ext not in (".xlsx", ".xlsm"):
        return None
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active

        def val(coord: str) -> str:
            return _cell_text(ws[coord].value)

        data = {2: val("B15"), 3: val("C15"), 5: val("E15")}
        wb.close()
        return data
    except Exception:
        return None


def _apply_manual_row_entries(ws, row: int, entries: dict[int, str]) -> None:
    for col, value in entries.items():
        if value:
            _set_cell_display_value(ws, row, col, value)


def _apply_l6_l7(ws, l6_value: str, l7_value: str) -> None:
    if l6_value:
        _set_cell_display_value(ws, 6, L_COLUMN, l6_value)
    if l7_value:
        _set_cell_display_value(ws, 7, L_COLUMN, l7_value)


_RU_MONTHS_GENITIVE = (
    "января",
    "февраля",
    "марта",
    "апреля",
    "мая",
    "июня",
    "июля",
    "августа",
    "сентября",
    "октября",
    "ноября",
    "декабря",
)
XL_H_ALIGN_CENTER = -4108


def _normalize_date_text(text: str) -> str:
    """Дата при переносе в Excel: знаки «/» и «,» заменяются на точку."""
    return text.replace("/", ".").replace(",", ".")


def _parse_ru_date(text: str) -> dt.date | None:
    try:
        return dt.datetime.strptime(text.strip(), "%d.%m.%Y").date()
    except ValueError:
        return None


def _format_rdo_date_words(date_value: dt.date) -> str:
    """30.12.2025 -> 'от "30" декабря 2025 г.', 05.10.2026 -> 'от "5" октября 2026 г.'"""
    return f'от "{date_value.day}" {_RU_MONTHS_GENITIVE[date_value.month - 1]} {date_value.year} г.'


def _apply_rdo_header_fields(
    ws, rdo_num: str, rdo_date: str, participant: str, parent: tk.Misc | None = None
) -> None:
    """Номер РДО -> F2:H2, Дата РДО -> L4 и A4:J4 (по центру), участник -> E6:I7."""
    if rdo_num:
        _set_cell_display_value(ws, 2, 6, rdo_num)
    date_value = _parse_ru_date(rdo_date) if rdo_date else None
    if rdo_date and date_value is None:
        # Страховка: неверная дата не должна пропускаться молча
        messagebox.showwarning(
            "Внимание",
            f"Дата РДО «{rdo_date}» указана в неверном формате, поэтому ячейки L4 и A4 не заполнены.\n\n"
            "Исправьте дату на формат ДД.ММ.ГГГГ (например, 05.10.2026) и повторите операцию.",
            parent=dialog_parent(parent),
        )
    if date_value is not None:
        _set_cell_display_value(ws, 4, L_COLUMN, date_value.strftime("%d.%m.%Y"))
        _set_cell_display_value(ws, 4, 1, _format_rdo_date_words(date_value))
        for col in (1, L_COLUMN):
            try:
                _cell_target_range(
                    ws.Cells(4, col)
                ).HorizontalAlignment = XL_H_ALIGN_CENTER
            except Exception:
                pass
    if participant:
        _set_cell_display_value(ws, 6, 5, participant)


def _pack_rdo_date_entry(
    frame: tk.Frame, entry: tk.Entry, use_today: tk.BooleanVar
) -> None:
    """Поле «Дата РДО» и справа от него галочка «Текущая дата» (при ней поле неактивно)."""
    row = tk.Frame(frame, bg=UI["bg_main"])
    row.pack(fill=tk.X, pady=(4, 0))

    def sync_state() -> None:
        entry.configure(state=tk.DISABLED if use_today.get() else tk.NORMAL)

    tk.Checkbutton(
        row,
        text="Текущая дата",
        variable=use_today,
        command=sync_state,
        bg=UI["bg_main"],
        fg=UI["text"],
        activebackground=UI["bg_main"],
        activeforeground=UI["text"],
        selectcolor=UI["card"],
        font=("Segoe UI", 9),
    ).pack(side=tk.RIGHT, padx=(8, 0))
    entry.configure(disabledbackground=UI["head"], disabledforeground=UI["muted"])
    entry.pack(in_=row, side=tk.LEFT, fill=tk.X, expand=True)
    entry.lift()  # поле создано раньше строки-контейнера — поднимаем его поверх неё
    sync_state()


def name_ask_manual_combined(
    parent: tk.Misc | None,
    title: str,
    fields: tuple[tuple[int, str, str], ...],
    include_l6l7: bool,
    extra_fields: tuple[tuple[str, str, str], ...] = (),
) -> dict:
    result: dict[Any, str] = {col: "" for col, _, _ in fields}
    if include_l6l7:
        result["L6"] = ""
        result["L7"] = ""
    for key, _label, _prompt in extra_fields:
        result[key] = ""

    if not fields and not include_l6l7 and not extra_fields:
        return result

    dialog = prepare_modal_dialog(parent, title)

    ttk.Label(
        dialog,
        text="Заполните нужные поля (пустое поле — оставить без изменений):",
        background=UI["bg_main"],
        foreground=UI["text"],
        font=UI["font_card_desc"],
    ).pack(padx=20, pady=(16, 12))

    entries: dict[Any, tk.Entry] = {}
    use_today = tk.BooleanVar(
        master=dialog, value=True
    )  # галочка «Текущая дата» у поля «Дата РДО»

    for col, cell_label, prompt in fields:
        frame = tk.Frame(dialog, bg=UI["bg_main"])
        frame.pack(fill=tk.X, padx=20, pady=4)
        tk.Label(
            frame,
            text=f"{cell_label}:",
            background=UI["bg_main"],
            foreground=UI["text"],
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w")
        tk.Label(
            frame,
            text=prompt,
            background=UI["bg_main"],
            foreground=UI["muted"],
            font=UI["font_footer"],
            wraplength=400,
            justify=tk.LEFT,
        ).pack(anchor="w")
        entry = tk.Entry(
            frame,
            width=50,
            exportselection=False,
            font=("Segoe UI", 10),
            bg=UI["card"],
            fg=UI["text"],
            insertbackground=UI["text"],
            highlightthickness=1,
            highlightcolor=UI["accent_primary"],
            highlightbackground=UI["border"],
            relief=tk.FLAT,
        )
        entry.pack(fill=tk.X, pady=(4, 0))
        bind_entry_paste_shortcuts(dialog, entry)
        entries[col] = entry

    if include_l6l7:
        if fields:
            sep = tk.Frame(dialog, height=1, bg=UI["border"])
            sep.pack(fill=tk.X, padx=20, pady=(8, 4))
        for key, cell_label, prompt in L6_L7_FIELDS:
            frame = tk.Frame(dialog, bg=UI["bg_main"])
            frame.pack(fill=tk.X, padx=20, pady=4)
            tk.Label(
                frame,
                text=f"{cell_label}:",
                background=UI["bg_main"],
                foreground=UI["text"],
                font=("Segoe UI", 9, "bold"),
            ).pack(anchor="w")
            tk.Label(
                frame,
                text=prompt,
                background=UI["bg_main"],
                foreground=UI["muted"],
                font=UI["font_footer"],
                wraplength=400,
                justify=tk.LEFT,
            ).pack(anchor="w")
            entry = tk.Entry(
                frame,
                width=50,
                exportselection=False,
                font=("Segoe UI", 10),
                bg=UI["card"],
                fg=UI["text"],
                insertbackground=UI["text"],
                highlightthickness=1,
                highlightcolor=UI["accent_primary"],
                highlightbackground=UI["border"],
                relief=tk.FLAT,
            )
            entry.pack(fill=tk.X, pady=(4, 0))
            bind_entry_paste_shortcuts(dialog, entry)
            entries[key] = entry

    if extra_fields:
        if fields or include_l6l7:
            sep = tk.Frame(dialog, height=1, bg=UI["border"])
            sep.pack(fill=tk.X, padx=20, pady=(8, 4))
        for key, cell_label, prompt in extra_fields:
            frame = tk.Frame(dialog, bg=UI["bg_main"])
            frame.pack(fill=tk.X, padx=20, pady=4)
            tk.Label(
                frame,
                text=f"{cell_label}:",
                background=UI["bg_main"],
                foreground=UI["text"],
                font=("Segoe UI", 9, "bold"),
            ).pack(anchor="w")
            tk.Label(
                frame,
                text=prompt,
                background=UI["bg_main"],
                foreground=UI["muted"],
                font=UI["font_footer"],
                wraplength=400,
                justify=tk.LEFT,
            ).pack(anchor="w")
            entry = tk.Entry(
                frame,
                width=50,
                exportselection=False,
                font=("Segoe UI", 10),
                bg=UI["card"],
                fg=UI["text"],
                insertbackground=UI["text"],
                highlightthickness=1,
                highlightcolor=UI["accent_primary"],
                highlightbackground=UI["border"],
                relief=tk.FLAT,
            )
            if key == "RDO_DATE":
                _pack_rdo_date_entry(frame, entry, use_today)
            else:
                entry.pack(fill=tk.X, pady=(4, 0))
            bind_entry_paste_shortcuts(dialog, entry)
            entries[key] = entry

    if entries:
        next(iter(entries.values())).focus_set()

    btn_frame = tk.Frame(dialog, bg=UI["bg_main"])
    btn_frame.pack(pady=(16, 16))

    def on_ok() -> None:
        rdo_date_entry = entries.get("RDO_DATE")
        if rdo_date_entry is not None and not use_today.get():
            rdo_date_text = _normalize_date_text(rdo_date_entry.get().strip())
            if rdo_date_text and _parse_ru_date(rdo_date_text) is None:
                messagebox.showwarning(
                    "Внимание",
                    f"Дата РДО «{rdo_date_text}» указана в неверном формате.\n\n"
                    "Введите дату в формате ДД.ММ.ГГГГ (например, 05.10.2026) и исправьте поле.",
                    parent=dialog,
                )
                rdo_date_entry.focus_set()
                return
        for key, entry in entries.items():
            result[key] = entry.get().strip()
            if key in (2, "RDO_DATE"):  # «Дата ДД» и «Дата РДО»
                result[key] = _normalize_date_text(result[key])
        if rdo_date_entry is not None and use_today.get():
            result["RDO_DATE"] = dt.date.today().strftime("%d.%m.%Y")
        dialog.destroy()

    ok_btn = tk.Label(
        btn_frame,
        text="OK",
        bg=UI["accent_primary"],
        fg="#ffffff",
        font=("Segoe UI", 9, "bold"),
        padx=22,
        pady=6,
        cursor="hand2",
    )
    ok_btn.pack(side=tk.LEFT, padx=6)
    ok_btn.bind("<Button-1>", lambda _e: on_ok())
    ok_btn.bind("<Enter>", lambda _e: ok_btn.configure(bg=UI["accent_hover"]))
    ok_btn.bind("<Leave>", lambda _e: ok_btn.configure(bg=UI["accent_primary"]))

    dialog.bind("<Return>", lambda _e: on_ok())
    dialog.bind("<Escape>", lambda _e: on_cancel())

    show_modal_dialog(dialog)
    dialog.wait_window()
    return result


def name_ask_output_copy_path(
    source_path: str, parent: tk.Misc | None = None
) -> str | None:
    """
    Предлагает место и имя для НОВОГО Excel-файла (исходный файл не изменяется).
    Расширение результата всегда совпадает с расширением исходного файла, а
    сохранить поверх исходного файла нельзя. Файл здесь не создаётся — только путь.
    """
    source_abs = os.path.normcase(os.path.abspath(source_path))
    src_dir, src_name = os.path.split(os.path.abspath(source_path))
    stem, ext = os.path.splitext(src_name)
    initial_file = f"{stem} (копия){ext}"

    while True:
        dest = filedialog.asksaveasfilename(
            parent=dialog_parent(parent),
            title="Сохранить РДО как…",
            initialdir=src_dir,
            initialfile=initial_file,
            defaultextension=ext,
            filetypes=[("Excel Files", f"*{ext}")],
        )
        if not dest:
            return None

        root, dest_ext = os.path.splitext(dest)
        if dest_ext.lower() != ext.lower():
            normalized = (root if dest_ext.lower() in EXCEL_EXTENSIONS else dest) + ext
            if os.path.exists(normalized) and not messagebox.askyesno(
                "Подтверждение",
                f"Файл уже существует:\n{normalized}\n\nЗаменить его?",
                parent=dialog_parent(parent),
            ):
                continue
            dest = normalized

        if os.path.normcase(os.path.abspath(dest)) == source_abs:
            messagebox.showwarning(
                "Внимание",
                "Нельзя сохранить поверх исходного файла.\nУкажите другое имя или папку.",
                parent=dialog_parent(parent),
            )
            initial_file = f"{stem} (копия){ext}"
            continue
        return dest


def _remove_file_quietly(path: str) -> None:
    try:
        os.remove(path)
    except OSError:
        pass


def name_process_workbook(
    target_path: str,
    file_names: list[str],
    parent: tk.Misc | None = None,
    create_copy: bool = False,
) -> None:
    """create_copy=True: исходный файл не меняется, результат сохраняется в новый файл."""
    if not HAS_WIN32:
        messagebox.showerror(
            "Ошибка",
            "Для работы с Excel требуется Windows, Microsoft Excel и pywin32.\nУстановите: pip install pywin32",
            parent=dialog_parent(parent),
        )
        return

    data_count = len(file_names)
    proceed = messagebox.askyesno(
        "Подтверждение",
        f"Будет вставлено {data_count} имён файлов в выбранный файл.\nПродолжить?",
        parent=dialog_parent(parent),
    )
    if not proceed:
        return

    output_path: str | None = None
    if create_copy:
        output_path = name_ask_output_copy_path(target_path, parent)
        if not output_path:
            return
    work_path = output_path or target_path
    copy_created = False
    succeeded = False

    start_total = time.perf_counter()
    timings: list[str] = []

    t0 = time.perf_counter()
    pre_read = _read_manual_row15_openpyxl(target_path)
    manual_entries: dict[int, str] = {}
    l6_value = ""
    l7_value = ""
    if pre_read is not None:
        empty_fields = tuple(
            (col, label, prompt)
            for col, label, prompt in MANUAL_ROW15_FIELDS
            if not pre_read.get(col)
        )
        entered = name_ask_manual_combined(parent, "Ручной ввод", empty_fields, True)
        manual_entries = {c: v for c, v in entered.items() if c in (2, 3, 5)}
        l6_value = entered.get("L6", "")
        l7_value = entered.get("L7", "")
        timings.append(f"Ручной ввод: {time.perf_counter() - t0:.2f}s")

    excel = None
    workbook = None
    pythoncom.CoInitialize()

    try:
        t0 = time.perf_counter()
        excel = win32.DispatchEx("Excel.Application")
        _configure_excel_fast(excel)
        timings.append(f"Запуск Excel: {time.perf_counter() - t0:.2f}s")

        if output_path:
            shutil.copy2(target_path, output_path)
            copy_created = True

        t0 = time.perf_counter()
        workbook = _open_workbook(excel, work_path)
        ws = workbook.Worksheets(1)
        timings.append(f"Открытие файла: {time.perf_counter() - t0:.2f}s")

        if pre_read is not None:
            _apply_manual_row_entries(ws, DATA_START_ROW, manual_entries)
            _apply_l6_l7(ws, l6_value, l7_value)
        else:
            t0 = time.perf_counter()
            current = _read_manual_row_values(ws, DATA_START_ROW)
            empty_fields = tuple(
                (col, label, prompt)
                for col, label, prompt in MANUAL_ROW15_FIELDS
                if not current.get(col)
            )
            entered = name_ask_manual_combined(
                parent, "Ручной ввод", empty_fields, True
            )
            manual_entries = {c: v for c, v in entered.items() if c in (2, 3, 5)}
            _apply_manual_row_entries(ws, DATA_START_ROW, manual_entries)
            _apply_l6_l7(ws, entered.get("L6", ""), entered.get("L7", ""))
            timings.append(f"Ручной ввод: {time.perf_counter() - t0:.2f}s")

        _ensure_manual_row_text_format(ws, DATA_START_ROW)

        t0 = time.perf_counter()
        filename_col = _find_filename_column(ws)
        total_search_row = DATA_START_ROW + 1
        total_col = _find_total_column(ws, total_search_row)
        total_row = DATA_START_ROW + data_count

        cell_a15_value = ws.Cells(DATA_START_ROW, 1).Value
        is_numeric, base_value = _is_numeric_value(cell_a15_value)

        _unmerge_row_cells(ws, 18, ("A",))
        _unmerge_row_cells(ws, 19, ("A",))

        if data_count >= 2:
            insert_count = data_count - 1
            source_row = ws.Rows(DATA_START_ROW)
            target_rows = ws.Rows(
                f"{DATA_START_ROW + 1}:{DATA_START_ROW + insert_count}"
            )
            source_row.Copy()
            target_rows.Insert(Shift=XL_SHIFT_DOWN)
            excel.CutCopyMode = False

        _write_column_values(ws, DATA_START_ROW, filename_col, file_names)

        if 1 <= data_count <= 5:
            total_cell = ws.Cells(total_row, total_col)
            if total_cell.MergeCells:
                total_cell.MergeArea.Cells(1, 1).Value = "Итого"
            else:
                total_cell.Value = "Итого"

        if data_count >= 2 and is_numeric:
            col_a_values = [base_value + i for i in range(1, data_count)]
            _write_column_values(ws, DATA_START_ROW + 1, 1, col_a_values)

        timings.append(f"Обработка данных: {time.perf_counter() - t0:.2f}s")

        t0 = time.perf_counter()
        workbook.Save()
        succeeded = True
        timings.append(f"Сохранение: {time.perf_counter() - t0:.2f}s")

        elapsed_total = time.perf_counter() - start_total
        timing_report = "\n".join(f"  • {line}" for line in timings)
        messagebox.showinfo(
            "Готово",
            f"Данные успешно перенесены!\n"
            f"Файл: {work_path}\n"
            f"Строк перенесено: {data_count}\n\n"
            f"Время выполнения: {elapsed_total:.2f}s\n"
            f"{timing_report}",
            parent=dialog_parent(parent),
        )
    except Exception as exc:
        messagebox.showerror(
            "Ошибка", f"Произошла ошибка:\n{exc}", parent=dialog_parent(parent)
        )
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                _restore_excel_defaults(excel)
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
        # Ошибка при создании нового файла — недоделанную копию не оставляем
        if copy_created and not succeeded and output_path:
            _remove_file_quietly(output_path)


def _apply_manual_entries_to_workbook_array(
    ws,
    manual_entries: dict[int, str],
    l6_value: str,
    l7_value: str,
) -> None:
    row = DATA_START_ROW
    while True:
        r_value = ws.Cells(row, R_COLUMN).Value
        if _cell_text(r_value) == "":
            break

        current = _read_manual_row_values(ws, row)
        to_apply = {
            col: value
            for col, value in manual_entries.items()
            if value and not current.get(col)
        }
        if to_apply:
            _apply_manual_row_entries(ws, row, to_apply)
            _ensure_manual_row_text_format(ws, row)

        row += 1
    _apply_l6_l7(ws, l6_value, l7_value)


def run_name_array(parent: tk.Misc | None = None) -> None:
    if not HAS_WIN32:
        messagebox.showerror(
            "Ошибка",
            "Для работы с Excel требуется Windows, Microsoft Excel и pywin32.\nУстановите: pip install pywin32",
            parent=dialog_parent(parent),
        )
        return

    folder_path = name_select_folder(parent)
    if not folder_path:
        return

    excel_files = collect_files_with_extensions_recursive(folder_path, EXCEL_EXTENSIONS)
    if not excel_files:
        messagebox.showwarning(
            "Внимание",
            "В выбранной папке нет файлов Excel.",
            parent=dialog_parent(parent),
        )
        return

    proceed = messagebox.askyesno(
        "Подтверждение",
        f"Найдено файлов Excel: {len(excel_files)}.\nПродолжить обработку?",
        parent=dialog_parent(parent),
    )
    if not proceed:
        return

    entered = name_ask_manual_combined(
        parent, "Ручной ввод — массив РДО", MANUAL_ROW15_FIELDS, True
    )
    manual_entries = {c: v for c, v in entered.items() if c in (2, 3, 5) and v}
    l6_value = entered.get("L6", "")
    l7_value = entered.get("L7", "")

    start_total = time.perf_counter()
    pythoncom.CoInitialize()
    excel = None
    processed = 0
    errors: list[str] = []

    try:
        excel = win32.DispatchEx("Excel.Application")
        _configure_excel_fast(excel)

        for path in excel_files:
            workbook = None
            try:
                workbook = _open_workbook(excel, path)
                ws = workbook.Worksheets(1)
                _apply_manual_entries_to_workbook_array(
                    ws, manual_entries, l6_value, l7_value
                )
                workbook.Save()
                processed += 1
            except Exception as exc:
                errors.append(f"{os.path.basename(path)}: {exc}")
            finally:
                if workbook is not None:
                    try:
                        workbook.Close(SaveChanges=False)
                    except Exception:
                        pass
    finally:
        if excel is not None:
            try:
                _restore_excel_defaults(excel)
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

    elapsed_total = time.perf_counter() - start_total
    summary = f"\n\nОбщее время обработки: {elapsed_total:.2f}s"

    if errors:
        messagebox.showwarning(
            "Готово с предупреждениями",
            f"Обработано успешно: {processed} из {len(excel_files)}.\n\nОшибки:\n"
            + "\n".join(errors)
            + summary,
            parent=dialog_parent(parent),
        )
    else:
        messagebox.showinfo(
            "Готово",
            f"Обработано файлов Excel: {processed} из {len(excel_files)}." + summary,
            parent=dialog_parent(parent),
        )


def run_name_pick_folder_and_list(parent: tk.Misc | None, tree: ttk.Treeview) -> None:
    """Кнопка «Выбор папки для РДО» во вкладке «Работа с одним пакетом»: файлы папки -> таблица «РДО»."""
    run_podryad_select_folder_and_list(parent, tree)


def run_insert_to_rdo(parent: tk.Misc | None, tree: ttk.Treeview) -> None:
    """
    Кнопка «Перенести список в РДО (Excel)» во вкладке «Работа с одним пакетом».
    Переносит все столбцы таблицы «РДО» (Вид, Номер, Дата, Сумма, Сумма к оплате,
    Наименование файла) так же, как во вкладке ДЗО «Подряд/Соб. расходы/Прибыль».
    Выбранный Excel-файл не изменяется: результат сохраняется в новый файл.
    """
    run_dzo_insert_to_rdo(parent, tree, with_view=True, create_copy=True)


# ── Новая логика для работы с ДЗО и XML ───────────────────────────────────────


def dzo_select_folder_and_excel(
    parent: tk.Misc | None = None,
) -> tuple[str | None, str | None]:
    """Открывает последовательно диалоги выбора папки с файлами и файла Excel."""
    folder_path = name_select_folder(parent)
    if not folder_path:
        return None, None
    excel_path = name_select_target_file(parent)
    if not excel_path:
        return None, None
    return folder_path, excel_path


import datetime as dt


def _format_excel_date(val: object) -> str:
    """Вспомогательная функция для форматирования даты в ДД.ММ.ГГГГ."""
    if val is None:
        return ""
    if isinstance(val, (dt.datetime, dt.date)):
        return val.strftime("%d.%m.%Y")
    if isinstance(val, float) and val > 1000:
        # Дата в виде float (серийный номер Excel)
        try:
            dt_obj = dt.datetime.fromordinal(
                dt.datetime(1900, 1, 1).toordinal() + int(val) - 2
            )
            return dt_obj.strftime("%d.%m.%Y")
        except Exception:
            pass
    text = str(val).strip()
    # Если дата записана строкой формата ГГГГ-ММ-ДД
    if len(text) >= 10 and text[4] == "-" and text[7] == "-":
        parts = text[:10].split("-")
        return f"{parts[2]}.{parts[1]}.{parts[0]}"
    return text


def _format_dzo_sum(is_num: bool, float_val: float, raw: object) -> str:
    return (
        f"{float_val:,.2f}".replace(",", " ").replace(".", ",")
        if is_num
        else _cell_text(raw)
    )


def read_dzo_excel_data(excel_path: str) -> list[tuple[str, str, str, str]]:
    """
    Читает Excel файл (.xlsx, .xlsm, .xls) начиная со 2-й строки.
    Останавливается, если в столбцах A, B, C встречаются пустые ячейки.
    ИГНОРИРУЕТ строки, если значение в столбце I не начинается строго с '40817'.
    Возвращает список кортежей с форматированными данными:
    (Col_A_Date, Col_B_Text, Col_D_Num, Col_M_Num — «Сумма к оплате»).
    """
    ext = os.path.splitext(excel_path)[1].lower()
    result = []

    # Чтение старого формата .xls через xlrd
    if ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise RuntimeError(
                "Для работы с файлами .xls требуется библиотека xlrd.\n"
                "Установите её командой: pip install xlrd"
            )

        wb = xlrd.open_workbook(excel_path)
        ws = wb.sheet_by_index(0)

        row = 1  # 0-based индекс (строка 2 в Excel)
        while row < ws.nrows:
            val_a = ws.cell_value(row, 0)
            val_b = ws.cell_value(row, 1)
            val_c = ws.cell_value(row, 2)

            str_a = _cell_text(val_a)
            str_b = _cell_text(val_b)
            str_c = _cell_text(val_c)

            if not str_a or not str_b or not str_c:
                break

            val_i = ws.cell_value(row, 8)  # Столбец I (индекс 8)
            # Очищаем значение столбца I от случайных пробелов и кавычек
            str_i = _cell_text(val_i).strip().lstrip("'\"").strip()

            # СТРОГОЕ УСЛОВИЕ: Добавляем строку ТОЛЬКО если номер счета начинается на '40817'
            if str_i.startswith("40817"):
                # Форматирование Столбца A (Дата)
                if ws.cell_type(row, 0) == xlrd.XL_CELL_DATE:
                    dt_tuple = xlrd.xldate_as_tuple(val_a, wb.datemode)
                    formatted_a = f"{dt_tuple[2]:02d}.{dt_tuple[1]:02d}.{dt_tuple[0]}"
                else:
                    formatted_a = _format_excel_date(val_a)

                # Форматирование Столбца B (Текст)
                formatted_b = str_b

                # Форматирование Столбца D (Число)
                val_d = ws.cell_value(row, 3)
                is_num, float_d = _is_numeric_value(val_d)
                formatted_d = (
                    f"{float_d:,.2f}".replace(",", " ").replace(".", ",")
                    if is_num
                    else _cell_text(val_d)
                )

                # Форматирование Столбца M («Сумма к оплате»)
                val_m = ws.cell_value(row, 12) if ws.ncols > 12 else ""
                is_num_m, float_m = _is_numeric_value(val_m)
                formatted_m = _format_dzo_sum(is_num_m, float_m, val_m)

                result.append((formatted_a, formatted_b, formatted_d, formatted_m))

            row += 1

        return result

    # Чтение форматов .xlsx / .xlsm через openpyxl
    if not HAS_OPENPYXL:
        raise RuntimeError("Для работы с Excel файлом требуется библиотека openpyxl.")

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb.active

    row = 2
    while True:
        val_a = ws.cell(row=row, column=1).value
        val_b = ws.cell(row=row, column=2).value
        val_c = ws.cell(row=row, column=3).value

        if val_a is None or val_b is None or val_c is None:
            break

        str_a = _cell_text(val_a)
        str_b = _cell_text(val_b)
        str_c = _cell_text(val_c)

        if not str_a or not str_b or not str_c:
            break

        val_i = ws.cell(row=row, column=9).value
        # Очищаем значение столбца I от случайных пробелов и кавычек
        str_i = _cell_text(val_i).strip().lstrip("'\"").strip()

        # СТРОГОЕ УСЛОВИЕ: Добавляем строку ТОЛЬКО если номер счета начинается на '40817'
        if str_i.startswith("40817"):
            # Форматирование A, B, D
            formatted_a = _format_excel_date(val_a)
            formatted_b = str_b

            val_d = ws.cell(row=row, column=4).value
            is_num, float_d = _is_numeric_value(val_d)
            formatted_d = (
                f"{float_d:,.2f}".replace(",", " ").replace(".", ",")
                if is_num
                else _cell_text(val_d)
            )

            # Форматирование Столбца M («Сумма к оплате»)
            val_m = ws.cell(row=row, column=13).value
            is_num_m, float_m = _is_numeric_value(val_m)
            formatted_m = _format_dzo_sum(is_num_m, float_m, val_m)

            result.append((formatted_a, formatted_b, formatted_d, formatted_m))

        row += 1

    wb.close()
    return result


def extract_match_tokens(filename: str) -> list[str]:
    """Разбивает имя файла по символу пробела ' ' для сопоставления со столбцом B."""
    name_without_ext = os.path.splitext(filename)[0]
    return [token.strip() for token in name_without_ext.split(" ") if token.strip()]


def match_dzo_data(
    excel_rows: list[tuple[str, str, str, str]], filenames: list[str]
) -> list[tuple[str, str, str, str, str]]:
    """
    Сопоставляет данные из Excel с именами файлов по совпадению столбца B
    и любой из частей имени файла (разделённых пробелом).
    Возвращает список строк таблицы вида: (A, B, D, M, Filename)
    """
    matched = []
    for filename in filenames:
        tokens = extract_match_tokens(filename)
        found_row = None
        for row in excel_rows:
            col_b = row[1]
            if col_b in tokens:
                found_row = row
                break
        if found_row:
            matched.append(
                (found_row[0], found_row[1], found_row[2], found_row[3], filename)
            )
    return matched


def _insert_tree_row(tree: ttk.Treeview, values_by_column: dict[str, str]) -> None:
    """Вставляет строку в Treeview, раскладывая значения по идентификаторам столбцов."""
    values = [values_by_column.get(col_id, "") for col_id in tree["columns"]]
    tree.insert("", tk.END, values=values)


def _tree_undo_group(tree: ttk.Treeview):
    group = getattr(tree, "undo_group", None)
    return group() if group is not None else nullcontext()


def _tree_cell(tree: ttk.Treeview, item: str, column: str) -> str:
    if column not in tree["columns"]:
        return ""
    return str(tree.set(item, column))


def run_podryad_select_folder_and_list(
    parent: tk.Misc | None, tree: ttk.Treeview
) -> None:
    """
    Обработчик кнопки 'Выбор папки для РДО' во вкладке «Подряд/Соб. расходы/Прибыль».
    Работает как одноимённая кнопка во вкладке «Работа с одним пакетом»:
    переносит наименования файлов из папки в раздел «РДО».
    """
    folder_path = name_select_folder(parent)
    if not folder_path:
        return

    file_names = name_list_filenames_recursive(folder_path)
    if not file_names:
        messagebox.showwarning(
            "Внимание", "В выбранной папке нет файлов.", parent=dialog_parent(parent)
        )
        return

    with _tree_undo_group(tree):
        for item in tree.get_children():
            tree.delete(item)
        for name in file_names:
            _insert_tree_row(tree, {"filename": name})
    tree.after(100, tree.focus_set)


def run_dzo_select_folder_and_process(
    parent: tk.Misc | None, tree: ttk.Treeview
) -> None:
    """Обработчик кнопки 'Выбор папки для РДО' на вкладке ДЗО."""
    folder_path, excel_path = dzo_select_folder_and_excel(parent)
    if not folder_path or not excel_path:
        return

    try:
        filenames = name_list_filenames_recursive(folder_path)
        if not filenames:
            messagebox.showwarning(
                "Внимание",
                "В выбранной папке нет файлов.",
                parent=dialog_parent(parent),
            )
            return

        excel_rows = read_dzo_excel_data(excel_path)
        matched_data = match_dzo_data(excel_rows, filenames)

        # Очистка и заполнение таблицы РДО
        with _tree_undo_group(tree):
            for item in tree.get_children():
                tree.delete(item)

            for row in matched_data:
                _insert_tree_row(
                    tree,
                    dict(zip(("col_a", "col_b", "col_d", "col_m", "filename"), row)),
                )
        tree.after(100, tree.focus_set)

    except Exception as exc:
        messagebox.showerror(
            "Ошибка",
            f"Не удалось обработать файлы:\n{exc}",
            parent=dialog_parent(parent),
        )


def _write_numeric_cell(
    ws,
    row: int,
    col: int,
    value: object,
    skip_empty: bool = False,
    sanitize: bool = False,
) -> None:
    """Записывает сумму в ячейку в числовом формате (пробелы и \xa0 удаляются)."""
    target = _cell_target_range(ws.Cells(row, col))

    # Очищаем строку от пробелов и неразрывных пробелов (\xa0)
    value_clean = str(value).replace(" ", "").replace("\xa0", "")
    if skip_empty and not value_clean:
        return
    is_num, float_val = _is_numeric_value(value_clean)

    if is_num:
        # Сначала записываем числовое значение в левую верхнюю ячейку диапазона
        target.Cells(1, 1).Value = float_val
        # Безопасно применяем числовой формат для русской/английской локали Excel
        try:
            target.NumberFormatLocal = "# ##0,00"
        except Exception:
            try:
                target.NumberFormat = "#,##0.00"
            except Exception:
                pass  # Если Excel блокирует смену формата, значение всё равно останется числом
    else:
        target.Cells(1, 1).Value = _sanitize_excel_text(value) if sanitize else value


def _find_total_row_in_column_k(ws, first_row: int, default_row: int) -> int:
    """Ищет строку, в которой в столбце K указано «Итого» (начиная с first_row)."""
    for r in range(first_row, first_row + 30):
        cell_value = _cell_target_range(ws.Cells(r, 11)).Cells(1, 1).Value
        if _cell_text(cell_value).lower() == "итого":
            return r
    return default_row


def _write_l_total_formula(ws, total_row: int) -> None:
    """В L-ячейку строки «Итого» записывает сумму L15 … L(total_row - 1)."""
    if total_row <= DATA_START_ROW:
        return
    target = _cell_target_range(ws.Cells(total_row, L_COLUMN))
    try:
        target.NumberFormatLocal = "# ##0,00"
    except Exception:
        try:
            target.NumberFormat = "#,##0.00"
        except Exception:
            pass
    target.Cells(1, 1).Formula = f"=SUM(L{DATA_START_ROW}:L{total_row - 1})"
    try:
        target.Calculate()
    except Exception:
        pass


def _find_append_position(ws, filename_col: int) -> tuple[int | None, int | None]:
    """
    Возвращает (последняя заполненная строка данных, строка «Итого»).
    Первое значение None — данных с 15-й строки нет (пустой шаблон).
    Заполненной считается строка с номером, датой, названием файла или ненулевой суммой.
    """
    used = ws.UsedRange
    last_used = used.Row + used.Rows.Count - 1

    def value_at(row: int, col: int) -> object:
        return _cell_target_range(ws.Cells(row, col)).Cells(1, 1).Value

    def is_filled(row: int) -> bool:
        if any(_cell_text(value_at(row, col)) for col in (9, 10, filename_col)):
            return True
        return any(
            _cell_text(value_at(row, col)) not in ("", "0", "0.0")
            for col in (11, L_COLUMN)
        )

    total_row = next(
        (
            r
            for r in range(DATA_START_ROW, last_used + 1)
            if _cell_text(value_at(r, 11)).lower() == "итого"
        ),
        None,
    )
    if total_row is not None:
        last_data = next(
            (r for r in range(total_row - 1, DATA_START_ROW - 1, -1) if is_filled(r)),
            None,
        )
    else:
        row = DATA_START_ROW
        while row <= last_used and is_filled(row):
            row += 1
        last_data = row - 1 if row > DATA_START_ROW else None
    return last_data, total_row


def run_dzo_insert_to_rdo(
    parent: tk.Misc | None,
    tree: ttk.Treeview,
    with_view: bool = False,
    create_copy: bool = False,
) -> None:
    """
    Обработчик кнопки 'Перенести список в РДО (Excel)' во вкладках ДЗО
    («ФОТ» и «Подряд/Соб. расходы/Прибыль»).
    Поддерживает:
    - Запросом ручного ввода для B15, C15:D15, E15:F15, L6 и L7,
      а также Номер РДО (F2:H2), Дата РДО (L4, A4:J4), участник (E6:I7).
    - Нумерацию строк в столбце A (1, 2, 3...).
    - Перенос Дата -> J (10), Номер -> I (9), Сумма -> K (11), Сумма к оплате -> L (12),
      Название файла -> filename_col; при with_view=True также Вид -> G:H (7).
    - Сумму L15 … L(n) в ячейке L рядом с «Итого» в столбце K.
    - Если в файле уже есть строки данных, новые добавляются после последней из них,
      а «Итого» и всё, что ниже, сдвигаются вниз.
    create_copy=True: выбранный файл не изменяется, результат сохраняется в новый файл.
    """
    if not HAS_WIN32:
        messagebox.showerror(
            "Ошибка",
            "Для работы с Excel требуется Windows, Microsoft Excel и pywin32.",
            parent=dialog_parent(parent),
        )
        return

    items = tree.get_children()
    if not items:
        messagebox.showwarning(
            "Внимание",
            "Раздел РДО пуст. Сначала выберите папку и файл Excel.",
            parent=dialog_parent(parent),
        )
        return

    target_path = name_select_target_file(parent)
    if not target_path:
        return

    # Значения читаются по идентификаторам столбцов как строки (tree.set),
    # поэтому порядок столбцов в таблице не влияет на перенос.
    rows_data = [
        {
            col: _tree_cell(tree, item, col)
            for col in ("view", "col_a", "col_b", "col_d", "col_m", "filename")
        }
        for item in items
    ]
    data_count = len(rows_data)

    proceed = messagebox.askyesno(
        "Подтверждение",
        f"Будет перенесено {data_count} строк в целевой Excel файл.\nПродолжить?",
        parent=dialog_parent(parent),
    )
    if not proceed:
        return

    output_path: str | None = None
    if create_copy:
        output_path = name_ask_output_copy_path(target_path, parent)
        if not output_path:
            return
    work_path = output_path or target_path
    copy_created = False
    succeeded = False

    # Предварительное считывание значений строки 15 для ручного ввода
    pre_read = _read_manual_row15_openpyxl(target_path)
    manual_entries: dict[int, str] = {}
    l6_value = ""
    l7_value = ""
    rdo_header: dict[str, str] = {}

    if pre_read is not None:
        empty_fields = tuple(
            (col, label, prompt)
            for col, label, prompt in MANUAL_ROW15_FIELDS
            if not pre_read.get(col)
        )
        entered = name_ask_manual_combined(
            parent, "Ручной ввод ДЗО", empty_fields, True, RDO_HEADER_FIELDS
        )
        manual_entries = {c: v for c, v in entered.items() if c in (2, 3, 5)}
        l6_value = entered.get("L6", "")
        l7_value = entered.get("L7", "")
        rdo_header = {k: entered.get(k, "") for k, _l, _p in RDO_HEADER_FIELDS}

    pythoncom.CoInitialize()
    excel = None
    workbook = None

    try:
        excel = win32.DispatchEx("Excel.Application")
        _configure_excel_fast(excel)
        if output_path:
            shutil.copy2(target_path, output_path)
            copy_created = True
        workbook = _open_workbook(excel, work_path)
        ws = workbook.Worksheets(1)

        # Если данные в строке 15 не считывались openpyxl
        if pre_read is None:
            current = _read_manual_row_values(ws, DATA_START_ROW)
            empty_fields = tuple(
                (col, label, prompt)
                for col, label, prompt in MANUAL_ROW15_FIELDS
                if not current.get(col)
            )
            entered = name_ask_manual_combined(
                parent, "Ручной ввод ДЗО", empty_fields, True, RDO_HEADER_FIELDS
            )
            manual_entries = {c: v for c, v in entered.items() if c in (2, 3, 5)}
            l6_value = entered.get("L6", "")
            l7_value = entered.get("L7", "")
            rdo_header = {k: entered.get(k, "") for k, _l, _p in RDO_HEADER_FIELDS}

        # Применяем ручной ввод для B15, C15, E15 и ячеек L6/L7
        _apply_manual_row_entries(ws, DATA_START_ROW, manual_entries)
        _apply_l6_l7(ws, l6_value, l7_value)
        _ensure_manual_row_text_format(ws, DATA_START_ROW)

        # Номер РДО (F2:H2), Дата РДО (L4 и A4:J4), участник казначейского сопровождения (E6:I7)
        _apply_rdo_header_fields(
            ws,
            rdo_header.get("RDO_NUM", ""),
            rdo_header.get("RDO_DATE", ""),
            rdo_header.get("RDO_PARTICIPANT", ""),
            parent=parent,
        )

        filename_col = _find_filename_column(ws)
        total_search_row = DATA_START_ROW + 1
        total_col = _find_total_column(ws, total_search_row)
        last_data_row, existing_total_row = _find_append_position(ws, filename_col)
        append = last_data_row is not None
        first_row = last_data_row + 1 if append else DATA_START_ROW
        total_row = first_row + data_count

        # Проверка и установка базового номера в A15 (при добавлении — продолжение нумерации)
        number_row = last_data_row if append else DATA_START_ROW
        is_numeric, base_value = _is_numeric_value(ws.Cells(number_row, 1).Value)
        if append:
            if not is_numeric:
                base_value = float(last_data_row - DATA_START_ROW + 1)
            base_value += 1
        elif not is_numeric or base_value == 0:
            base_value = 1.0
            ws.Cells(DATA_START_ROW, 1).Value = 1

        if not append:
            _unmerge_row_cells(ws, 18, ("A",))
            _unmerge_row_cells(ws, 19, ("A",))

        # Вставка дополнительного количества строк
        insert_count = data_count if append else data_count - 1
        if insert_count >= 1:
            template_row = last_data_row if append else DATA_START_ROW
            source_row = ws.Rows(template_row)
            target_rows = ws.Rows(f"{template_row + 1}:{template_row + insert_count}")
            source_row.Copy()
            target_rows.Insert(Shift=XL_SHIFT_DOWN)
            excel.CutCopyMode = False

        if append:
            # Новые строки — копии последней: убираем из них перенесённые ранее значения
            for r in range(first_row, total_row):
                for col in (7, 9, 10, 11, L_COLUMN, filename_col):
                    _cell_target_range(ws.Cells(r, col)).ClearContents()
                _apply_manual_row_entries(ws, r, manual_entries)

        # Заполнение основных данных ДЗО по столбцам
        for idx, row in enumerate(rows_data):
            r = first_row + idx
            val_a, val_b, val_d, fname = (
                row["col_a"],
                row["col_b"],
                row["col_d"],
                row["filename"],
            )

            if with_view:
                _set_cell_display_value(ws, r, 7, row["view"])  # Столбцы G:H (Вид)

            _set_cell_display_value(ws, r, 9, str(val_b))  # Столбец I (Номер)
            _set_cell_display_value(
                ws, r, 10, _normalize_date_text(str(val_a))
            )  # Столбец J (Дата)

            # --- ЗАПИСЬ СУММЫ В ЧИСЛОВОМ ФОРМАТЕ (Столбец K / 11) ---
            _write_numeric_cell(ws, r, 11, val_d)

            # --- «Сумма к оплате» В ЧИСЛОВОМ ФОРМАТЕ (Столбец L / 12) ---
            _write_numeric_cell(
                ws, r, L_COLUMN, row["col_m"], skip_empty=True, sanitize=True
            )

            _set_cell_display_value(
                ws, r, filename_col, str(fname)
            )  # Наименование файла

        # Заполнение итоговой строки при малом кол-ве элементов (имеющуюся «Итого» не дублируем)
        if 1 <= data_count <= 5 and not (append and existing_total_row):
            total_cell = ws.Cells(total_row, total_col)
            if total_cell.MergeCells:
                total_cell.MergeArea.Cells(1, 1).Value = "Итого"
            else:
                total_cell.Value = "Итого"

        # Нумерация по порядку (1, 2, 3...) в столбце A для всех созданных строк
        number_from = 0 if append else 1
        if data_count > number_from:
            col_a_values = [int(base_value + i) for i in range(number_from, data_count)]
            _write_column_values(ws, first_row + number_from, 1, col_a_values)

        # Сумма столбца L (L15 … предпоследняя строка) в ячейке L рядом с «Итого» в столбце K
        if append and existing_total_row:
            l_total_row = existing_total_row + data_count
        else:
            l_total_row = _find_total_row_in_column_k(ws, total_row, total_row)
        _write_l_total_formula(ws, l_total_row)

        workbook.Save()
        succeeded = True
        saved_to = f"\nФайл: {work_path}" if output_path else ""
        messagebox.showinfo(
            "Готово",
            f"Данные успешно перенесены в РДО!\nПеренесено строк: {data_count}{saved_to}",
            parent=dialog_parent(parent),
        )

    except Exception as exc:
        messagebox.showerror(
            "Ошибка",
            f"Произошла ошибка при перенесении данных:\n{exc}",
            parent=dialog_parent(parent),
        )
    finally:
        if workbook is not None:
            try:
                workbook.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                _restore_excel_defaults(excel)
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()
        # Ошибка при создании нового файла — недоделанную копию не оставляем
        if copy_created and not succeeded and output_path:
            _remove_file_quietly(output_path)


# ==============================================================================
# КОНВЕРТАЦИЯ EXCEL В XML (ОБНОВЛЕННАЯ ВЕРСИЯ 2.0)
# ==============================================================================


def _format_xml_date(val: object) -> str:
    """Преобразует дату из Excel в формат XML: YYYY-MM-DD."""
    if val is None:
        return ""
    if isinstance(val, (dt.datetime, dt.date)):
        return val.strftime("%Y-%m-%d")
    text = str(val).strip()
    # Если дата формата ДД.ММ.ГГГГ
    if len(text) >= 10 and text[2] == "." and text[5] == ".":
        parts = text[:10].split(".")
        return f"{parts[2]}-{parts[1]}-{parts[0]}"
    # Если дата формата ГГГГ-ММ-ДД
    if len(text) >= 10 and text[4] == "-" and text[7] == "-":
        return text[:10]
    return text


def _format_xml_sum(val: object) -> str:
    """Преобразует сумму в числовой формат XML: 0.00."""
    if val is None or str(val).strip() == "":
        return "0.00"
    is_num, float_val = _is_numeric_value(str(val).replace(" ", "").replace("\xa0", ""))
    if is_num:
        return f"{float_val:.2f}"
    return str(val).strip()


# Коды вида документа-основания для <ViewC> (вкладка «Подряд/Соб. расходы/Прибыль»)
VIEW_C_CODES = {
    "Акт": "0",
    "Счет": "1",
    "Выписка": "2",
    "Договор": "3",
    "Дополнительное соглашение": "4",
    "Накладная": "5",
    "Нормативно-правовой акт": "6",
    "Платежное поручение": "7",
    "Соглашение": "8",
    "Счет-фактура": "10",
    "УПД": "11",
    "Акт КС-2": "12",
    "Справка КС-3": "12",
    "Акт КС-3": "12",
    "Письмо о смене реквизитов": "12",
    "Уведомление": "12",
    "Уведомление о смене реквизитов": "12",
    "Уведомление об открытии л/с": "12",
    "Уведомление о смене КПП": "12",
    "Служебная записка": "12",
    "Приказ": "12",
    "Письмо": "12",
    "Государственный контракт": "12",
}
VIEW_C_DEFAULT_CODE = "12"


def _normalize_view_name(value: str) -> str:
    return " ".join(value.replace("ё", "е").replace("Ё", "Е").split()).casefold()


_VIEW_C_CODES_NORMALIZED = {
    _normalize_view_name(name): code for name, code in VIEW_C_CODES.items()
}


def _view_c_code(value: str) -> str:
    return _VIEW_C_CODES_NORMALIZED.get(
        _normalize_view_name(value), VIEW_C_DEFAULT_CODE
    )


def _header_cell_text(value: object) -> str:
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return _cell_text(value)


def _read_rdo_header_values(excel_path: str) -> dict[str, object]:
    """
    Читает из Excel значения для заголовка XML:
    L4 (дата РДО), B15 (дата ДД), C15:D15 (номер ДД), E15:F15 (ИГК) и сумму
    L15 … до строки, в которой в столбце K указано «Итого» (не включительно).
    pay_sum = None, если строка «Итого» не найдена.
    """
    ext = os.path.splitext(excel_path)[1].lower()
    cells: dict[str, object] = {}
    pay_sum: float | None = None

    if ext == ".xls":
        import xlrd

        wb = xlrd.open_workbook(excel_path)
        ws = wb.sheet_by_index(0)

        def xls_value(row0: int, col0: int) -> object:
            if row0 >= ws.nrows or col0 >= ws.ncols:
                return None
            if ws.cell_type(row0, col0) == xlrd.XL_CELL_DATE:
                return xlrd.xldate_as_datetime(ws.cell_value(row0, col0), wb.datemode)
            return ws.cell_value(row0, col0)

        cells = {
            "L4": xls_value(3, 11),
            "B15": xls_value(14, 1),
            "C15": xls_value(14, 2),
            "E15": xls_value(14, 4),
        }
        running = 0.0
        for r in range(DATA_START_ROW - 1, ws.nrows):
            if _cell_text(xls_value(r, 10)).lower() == "итого":
                pay_sum = running
                break
            is_num, float_val = _is_numeric_value(
                _cell_text(xls_value(r, 11)).replace(" ", "").replace("\xa0", "")
            )
            if is_num:
                running += float_val
    else:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        try:
            ws = wb.active
            cells = {coord: ws[coord].value for coord in ("L4", "B15", "C15", "E15")}
            running = 0.0
            for r in range(DATA_START_ROW, (ws.max_row or 0) + 1):
                if _cell_text(ws.cell(row=r, column=11).value).lower() == "итого":
                    pay_sum = running
                    break
                raw_l = ws.cell(row=r, column=12).value
                is_num, float_val = _is_numeric_value(
                    raw_l
                    if isinstance(raw_l, (int, float))
                    else _cell_text(raw_l).replace(" ", "").replace("\xa0", "")
                )
                if is_num:
                    running += float_val
        finally:
            wb.close()

    return {
        "doc_date_rdo": _format_xml_date(cells.get("L4")),
        "doc_date": _format_xml_date(cells.get("B15")),
        "doc_num": _header_cell_text(cells.get("C15")),
        "contract_id": _header_cell_text(cells.get("E15")),
        "pay_sum": pay_sum,
    }


def _xml_replace_tag_text(
    content: str, tag: str, escaped_text: str, count: int = 1
) -> str:
    """
    Заменяет текст элемента <tag>…</tag> (или пустого <tag/>), сохраняя атрибуты.
    count=0 — заменить все вхождения.
    """
    import re

    pattern = re.compile(rf"<{tag}(\s[^>]*?)?(?:/>|>(.*?)</{tag}>)", re.DOTALL)

    def _sub(match: re.Match[str]) -> str:
        attrs = (match.group(1) or "").rstrip("/").rstrip()
        return f"<{tag}{attrs}>{escaped_text}</{tag}>"

    return pattern.sub(_sub, content, count=count)


def _xml_get_tag_text(content: str, tag: str) -> str | None:
    import re

    match = re.search(rf"<{tag}(?:\s[^>]*?)?(?:/>|>(.*?)</{tag}>)", content, re.DOTALL)
    if not match:
        return None
    return match.group(1) or ""


def _xml_replace_sum_after_det_code(content: str, escaped_text: str) -> str:
    """Заменяет <Sum>, идущий строго сразу после <DetCodeObjectPayer> (только первое вхождение)."""
    import re

    pattern = re.compile(
        r"(<DetCodeObjectPayer(?:\s[^>]*?)?(?:/>|>.*?</DetCodeObjectPayer>)\s*)"
        r"<Sum(\s[^>]*?)?(?:/>|>.*?</Sum>)",
        re.DOTALL,
    )

    def _sub(match: re.Match[str]) -> str:
        attrs = (match.group(2) or "").rstrip("/").rstrip()
        return f"{match.group(1)}<Sum{attrs}>{escaped_text}</Sum>"

    return pattern.sub(_sub, content, count=1)


def ask_xml_payment_fields(
    parent: tk.Misc | None,
    current_code: str | None,
    current_det_code: str | None,
    pay_purpose: str,
    current_analytic_code: str | None = None,
) -> dict[str, str] | None:
    """
    Окно ввода «Укрупнённый код расходования», «Детализированный код расходования»,
    «Назначение платежа» (предзаполнено из <TranscriptPP_PayPurpose>) и
    «Раздел лицевого счета» (значение попадает в <AnalyticCodePay>).
    Возвращает None при отмене.
    """
    result: dict[str, Any] = {"value": None}
    dialog = prepare_modal_dialog(parent, "Данные для XML")

    ttk.Label(
        dialog,
        text="Заполните нужные поля (пустое поле кода — оставить без изменений):",
        background=UI["bg_main"],
        foreground=UI["text"],
        font=UI["font_card_desc"],
    ).pack(padx=20, pady=(16, 12))

    def add_label(frame: tk.Frame, title: str, prompt: str) -> None:
        tk.Label(
            frame,
            text=f"{title}:",
            background=UI["bg_main"],
            foreground=UI["text"],
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w")
        tk.Label(
            frame,
            text=prompt,
            background=UI["bg_main"],
            foreground=UI["muted"],
            font=UI["font_footer"],
            wraplength=460,
            justify=tk.LEFT,
        ).pack(anchor="w")

    entries: dict[str, tk.Entry] = {}
    for key, title, current in (
        ("code", "Укрупнённый код расходования", current_code),
        ("det_code", "Детализированный код расходования", current_det_code),
    ):
        frame = tk.Frame(dialog, bg=UI["bg_main"])
        frame.pack(fill=tk.X, padx=20, pady=4)
        current_hint = (
            f"Текущее значение в XML: {current}"
            if current
            else "В XML значение не указано"
        )
        add_label(frame, title, f"{current_hint}. Оставьте пустым, чтобы не менять.")
        entry = tk.Entry(
            frame,
            width=60,
            exportselection=False,
            font=("Segoe UI", 10),
            bg=UI["card"],
            fg=UI["text"],
            insertbackground=UI["text"],
            highlightthickness=1,
            highlightcolor=UI["accent_primary"],
            highlightbackground=UI["border"],
            relief=tk.FLAT,
        )
        entry.pack(fill=tk.X, pady=(4, 0))
        bind_entry_paste_shortcuts(dialog, entry)
        entries[key] = entry

    frame = tk.Frame(dialog, bg=UI["bg_main"])
    frame.pack(fill=tk.X, padx=20, pady=4)
    add_label(
        frame,
        "Назначение платежа",
        "Данные из <TranscriptPP_PayPurpose>. Отредактируйте при необходимости.",
    )
    purpose_text = tk.Text(
        frame,
        width=60,
        height=5,
        wrap=tk.WORD,
        font=("Segoe UI", 10),
        bg=UI["card"],
        fg=UI["text"],
        insertbackground=UI["text"],
        highlightthickness=1,
        highlightcolor=UI["accent_primary"],
        highlightbackground=UI["border"],
        relief=tk.FLAT,
    )
    purpose_text.pack(fill=tk.X, pady=(4, 0))
    purpose_text.insert("1.0", pay_purpose)
    bind_text_paste_shortcuts(dialog, purpose_text)
    # Tab в многострочном поле переводит фокус дальше, а не вставляет табуляцию
    purpose_text.bind(
        "<Tab>", lambda e: (e.widget.tk_focusNext().focus_set(), "break")[1]
    )

    frame = tk.Frame(dialog, bg=UI["bg_main"])
    frame.pack(fill=tk.X, padx=20, pady=4)
    analytic_hint = (
        f"Текущее значение в XML: {current_analytic_code}"
        if current_analytic_code
        else "В XML значение не указано"
    )
    add_label(
        frame,
        "Раздел лицевого счета",
        f"Данные переносятся в XML-файл. {analytic_hint}. Можете оставить пустым, чтобы не менять.",
    )
    analytic_entry = tk.Entry(
        frame,
        width=60,
        exportselection=False,
        font=("Segoe UI", 10),
        bg=UI["card"],
        fg=UI["text"],
        insertbackground=UI["text"],
        highlightthickness=1,
        highlightcolor=UI["accent_primary"],
        highlightbackground=UI["border"],
        relief=tk.FLAT,
    )
    analytic_entry.pack(fill=tk.X, pady=(4, 0))
    bind_entry_paste_shortcuts(dialog, analytic_entry)
    entries["analytic_code"] = analytic_entry

    entries["code"].focus_set()

    def on_ok() -> None:
        result["value"] = {
            "code": entries["code"].get().strip(),
            "det_code": entries["det_code"].get().strip(),
            "pay_purpose": purpose_text.get("1.0", "end-1c"),
            "analytic_code": entries["analytic_code"].get().strip(),
        }
        dialog.destroy()

    def on_cancel() -> None:
        result["value"] = None
        dialog.destroy()

    btn_frame = tk.Frame(dialog, bg=UI["bg_main"])
    btn_frame.pack(pady=(16, 16))

    ok_btn = tk.Label(
        btn_frame,
        text="OK",
        bg=UI["accent_primary"],
        fg="#ffffff",
        font=("Segoe UI", 9, "bold"),
        padx=22,
        pady=6,
        cursor="hand2",
    )
    ok_btn.pack(side=tk.LEFT, padx=6)
    ok_btn.bind("<Button-1>", lambda _e: on_ok())
    ok_btn.bind("<Enter>", lambda _e: ok_btn.configure(bg=UI["accent_hover"]))
    ok_btn.bind("<Leave>", lambda _e: ok_btn.configure(bg=UI["accent_primary"]))

    cancel_btn = tk.Label(
        btn_frame,
        text="Отмена",
        bg=UI["card"],
        fg=UI["muted"],
        font=("Segoe UI", 9),
        padx=18,
        pady=6,
        cursor="hand2",
        highlightthickness=1,
        highlightbackground=UI["border"],
    )
    cancel_btn.pack(side=tk.LEFT, padx=6)
    cancel_btn.bind("<Button-1>", lambda _e: on_cancel())
    cancel_btn.bind("<Enter>", lambda _e: cancel_btn.configure(bg=UI["card_hover"]))
    cancel_btn.bind("<Leave>", lambda _e: cancel_btn.configure(bg=UI["card"]))

    for entry in entries.values():
        entry.bind("<Return>", lambda _e: on_ok())
    purpose_text.bind("<Return>", lambda _e: (on_ok(), "break")[1])
    dialog.bind("<Escape>", lambda _e: on_cancel())
    dialog.protocol("WM_DELETE_WINDOW", on_cancel)

    show_modal_dialog(dialog)
    dialog.wait_window()
    return result["value"]


def run_convert_excel_to_xml(
    parent: tk.Misc | None = None, with_view_codes: bool = False
) -> None:
    """
    Выполняет конвертацию Excel-файла в XML по выбранному шаблону.
    with_view_codes=True (вкладка «Подряд/Соб. расходы/Прибыль») — код <ViewC>
    в разделе <Tab_ReqODB_D07> определяется по виду документа из G:H.
    """
    # 1. Шаг 1: Выбор XML-шаблона
    xml_template_path = filedialog.askopenfilename(
        parent=dialog_parent(parent),
        title="Шаг 1 из 3: Выберите файл шаблона XML",
        filetypes=[("XML Files", "*.xml")],
    )
    if not xml_template_path:
        return

    # 2. Шаг 2: Выбор исходного Excel-файла
    excel_path = filedialog.askopenfilename(
        parent=dialog_parent(parent),
        title="Шаг 2 из 3: Выберите Excel файл с данными",
        filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls")],
    )
    if not excel_path:
        return

    # --- Чтение шаблона ---
    try:
        with open(xml_template_path, "r", encoding="utf-8") as f:
            template_content = f.read()
    except UnicodeDecodeError:
        with open(xml_template_path, "r", encoding="windows-1251") as f:
            template_content = f.read()
    except Exception as exc:
        messagebox.showerror(
            "Ошибка",
            f"Не удалось прочитать шаблон XML:\n{exc}",
            parent=dialog_parent(parent),
        )
        return

    # --- Окно ввода кодов расходования и назначения платежа ---
    from xml.sax.saxutils import unescape as _xml_unescape

    _xml_entities = {"&quot;": '"', "&apos;": "'"}
    template_pay_purpose = _xml_get_tag_text(
        template_content, "TranscriptPP_PayPurpose"
    )
    pay_purpose_initial = (
        _xml_unescape(template_pay_purpose, _xml_entities)
        if template_pay_purpose is not None
        else "Заявка на кассовый расход"
    )
    current_code = _xml_get_tag_text(template_content, "CodeObjectPayer")
    current_det_code = _xml_get_tag_text(template_content, "DetCodeObjectPayer")
    current_analytic_code = _xml_get_tag_text(template_content, "AnalyticCodePay")
    payment_fields = ask_xml_payment_fields(
        parent,
        _xml_unescape(current_code, _xml_entities) if current_code else current_code,
        _xml_unescape(current_det_code, _xml_entities)
        if current_det_code
        else current_det_code,
        pay_purpose_initial,
        _xml_unescape(current_analytic_code, _xml_entities)
        if current_analytic_code
        else current_analytic_code,
    )
    if payment_fields is None:
        return

    # 3. Шаг 3: Выбор пути для сохранения результата
    save_xml_path = filedialog.asksaveasfilename(
        parent=dialog_parent(parent),
        title="Шаг 3 из 3: Укажите место для сохранения готового XML файла",
        defaultextension=".xml",
        filetypes=[("XML Files", "*.xml")],
        initialfile="РДО.xml",
    )
    if not save_xml_path:
        return

    ext = os.path.splitext(excel_path)[1].lower()
    excel_rows = []

    # --- Чтение данных из Excel начиная со строки 15 ---
    try:
        if ext == ".xls":
            try:
                import xlrd
            except ImportError:
                messagebox.showerror(
                    "Ошибка",
                    "Для чтения файлов .xls требуется библиотека xlrd.\nУстановите её: pip install xlrd",
                    parent=dialog_parent(parent),
                )
                return

            wb = xlrd.open_workbook(excel_path)
            ws = wb.sheet_by_index(0)

            for r in range(DATA_START_ROW - 1, ws.nrows):
                val_b = ws.cell_value(r, 1)  # B15 (DocDateDB)
                val_c = ws.cell_value(r, 2)  # C15:D15 (DocNumDB)
                val_e = ws.cell_value(r, 4)  # E15:F15 (ContractID)

                # Проверка конца таблицы (если ключевые поля пустые)
                if (
                    not _cell_text(val_b)
                    and not _cell_text(val_c)
                    and not _cell_text(val_e)
                ):
                    break

                val_sum_ret_raw = ws.cell_value(r, 11)  # L15 (Столбец L, индекс 11)
                is_num, float_sum_ret = _is_numeric_value(val_sum_ret_raw)

                row_item = {
                    "ContractID": _cell_text(val_e),  # E15:F15
                    "DocDateDB": _format_xml_date(val_b),  # B15
                    "DocNumDB": _cell_text(val_c),  # C15:D15
                    "ViewC": _cell_text(ws.cell_value(r, 6)),  # G15:H15
                    "DocNum": _cell_text(ws.cell_value(r, 8)),  # I15
                    "DocDate": _format_xml_date(ws.cell_value(r, 9)),  # J15
                    "Sum": _format_xml_sum(ws.cell_value(r, 10)),  # K15
                    "SumRet": _format_xml_sum(val_sum_ret_raw),  # L15
                    "SumRetFloat": float_sum_ret if is_num else 0.0,
                    "ScanCopy": _cell_text(
                        ws.cell_value(r, 17)
                    ),  # R15 (Столбец R, индекс 17)
                }
                excel_rows.append(row_item)

        else:  # .xlsx, .xlsm
            if not HAS_OPENPYXL:
                messagebox.showerror(
                    "Ошибка",
                    "Для работы с Excel файлом требуется библиотека openpyxl.",
                    parent=dialog_parent(parent),
                )
                return

            wb = openpyxl.load_workbook(excel_path, data_only=True)
            ws = wb.active

            r = DATA_START_ROW
            while True:
                val_b = ws.cell(row=r, column=2).value  # B15
                val_c = ws.cell(row=r, column=3).value  # C15:D15
                val_e = ws.cell(row=r, column=5).value  # E15:F15

                if val_b is None and val_c is None and val_e is None:
                    break
                if (
                    not _cell_text(val_b)
                    and not _cell_text(val_c)
                    and not _cell_text(val_e)
                ):
                    break

                val_sum_ret_raw = ws.cell(
                    row=r, column=12
                ).value  # L15 (Столбец L = 12)
                is_num, float_sum_ret = _is_numeric_value(val_sum_ret_raw)

                row_item = {
                    "ContractID": _cell_text(val_e),  # E15:F15
                    "DocDateDB": _format_xml_date(val_b),  # B15
                    "DocNumDB": _cell_text(val_c),  # C15:D15
                    "ViewC": _cell_text(ws.cell(row=r, column=7).value),  # G15:H15
                    "DocNum": _cell_text(ws.cell(row=r, column=9).value),  # I15
                    "DocDate": _format_xml_date(ws.cell(row=r, column=10).value),  # J15
                    "Sum": _format_xml_sum(ws.cell(row=r, column=11).value),  # K15
                    "SumRet": _format_xml_sum(val_sum_ret_raw),  # L15
                    "SumRetFloat": float_sum_ret if is_num else 0.0,
                    "ScanCopy": _cell_text(
                        ws.cell(row=r, column=18).value
                    ),  # R15 (Столбец R = 18)
                }
                excel_rows.append(row_item)
                r += 1

            wb.close()

    except Exception as exc:
        messagebox.showerror(
            "Ошибка",
            f"Не удалось прочитать данные из Excel:\n{exc}",
            parent=dialog_parent(parent),
        )
        return

    if not excel_rows:
        messagebox.showwarning(
            "Внимание",
            "В выбранном Excel-файле нет данных начиная со строки 15.",
            parent=dialog_parent(parent),
        )
        return

    try:
        header_values = _read_rdo_header_values(excel_path)
    except Exception as exc:
        messagebox.showerror(
            "Ошибка",
            f"Не удалось прочитать данные из Excel:\n{exc}",
            parent=dialog_parent(parent),
        )
        return

    import re
    from xml.sax.saxutils import escape as _xml_escape
    from xml.sax.saxutils import quoteattr as _xml_quoteattr

    def _xml_text(value: object) -> str:
        """Экранирует спецсимволы XML (<, >, &) для текстовых узлов (CWE-91)."""
        return _xml_escape(str(value) if value is not None else "")

    def _xml_attr(value: object) -> str:
        """Экранирует и оборачивает в кавычки значение атрибута XML (CWE-91)."""
        return _xml_quoteattr(str(value) if value is not None else "")

    pay_purpose_match = re.search(
        r"<TranscriptPP_PayPurpose>(.*?)</TranscriptPP_PayPurpose>",
        template_content,
        re.DOTALL,
    )
    if pay_purpose_match:
        pay_purpose_str = pay_purpose_match.group(0)
    else:
        pay_purpose_str = "<TranscriptPP_PayPurpose>Заявка на кассовый расход</TranscriptPP_PayPurpose>"

    # Назначение платежа заменяется только если его изменили в окне ввода
    if payment_fields["pay_purpose"] != pay_purpose_initial:
        pay_purpose_str = f"<TranscriptPP_PayPurpose>{_xml_text(payment_fields['pay_purpose'])}</TranscriptPP_PayPurpose>"

    # Поиск конца заголовка (до раздела <AnalyticCodePay>)
    tag_target = "</AnalyticCodePay>"
    pos = template_content.find(tag_target)
    if pos != -1:
        header_part = template_content[: pos + len(tag_target)]
    else:
        tag_target = "<AnalyticCodePay"
        pos = template_content.find(tag_target)
        if pos != -1:
            end_pos = template_content.find(">", pos)
            header_part = template_content[: end_pos + 1]
        else:
            messagebox.showerror(
                "Ошибка",
                "В XML-шаблоне не найден тег <AnalyticCodePay>.",
                parent=dialog_parent(parent),
            )
            return

    # --- Сумма платежа: L15 … до строки «Итого» в столбце K (не включительно) ---
    pay_sum = header_values["pay_sum"]
    if pay_sum is None:
        pay_sum = sum(row["SumRetFloat"] for row in excel_rows)
    pay_sum_str = f"{pay_sum:.2f}"

    # --- Заполнение заголовка XML (всё, что вне раздела <Tab_ReqODB_D07>) ---
    if header_values["doc_date_rdo"]:
        header_part = _xml_replace_tag_text(
            header_part,
            "BasicRequisites_DocDate",
            _xml_text(header_values["doc_date_rdo"]),
        )
    header_part = _xml_replace_tag_text(
        header_part, "BasicRequisites_PaySum", pay_sum_str
    )
    contract_id_e15 = header_values["contract_id"]
    if contract_id_e15:
        header_part = _xml_replace_tag_text(
            header_part, "TAX_UIN", _xml_text(contract_id_e15)
        )
        header_part = _xml_replace_tag_text(
            header_part, "ContractID", _xml_text(contract_id_e15), count=0
        )
    if header_values["doc_date"]:
        header_part = _xml_replace_tag_text(
            header_part, "DocDate", _xml_text(header_values["doc_date"])
        )
    if header_values["doc_num"]:
        header_part = _xml_replace_tag_text(
            header_part, "DocNum", _xml_text(header_values["doc_num"])
        )
    if payment_fields["code"]:
        header_part = _xml_replace_tag_text(
            header_part, "CodeObjectPayer", _xml_text(payment_fields["code"])
        )
    if payment_fields["det_code"]:
        header_part = _xml_replace_tag_text(
            header_part, "DetCodeObjectPayer", _xml_text(payment_fields["det_code"])
        )
    if payment_fields["analytic_code"]:
        header_part = _xml_replace_tag_text(
            header_part, "AnalyticCodePay", _xml_text(payment_fields["analytic_code"])
        )
    header_part = _xml_replace_sum_after_det_code(header_part, pay_sum_str)

    # --- Генерация элементов <Tab_ReqODB_D07_ITEM> ---
    xml_items = []
    for idx, row in enumerate(excel_rows, start=1):
        view_c_val = row["ViewC"]
        if with_view_codes and view_c_val:
            view_c_str = f'<ViewC code="{_view_c_code(view_c_val)}">{_xml_text(view_c_val)}</ViewC>'
        else:
            view_c_str = (
                f'<ViewC code="7">{_xml_text(view_c_val)}</ViewC>'
                if view_c_val
                else '<ViewC code="7">Платежное поручение</ViewC>'
            )

        # 2. Доработка: ScanCopy включается в конец раздела <Tab_ReqODB_D07_ITEM>
        scan_copy_val = row["ScanCopy"]
        scan_copy_tag = (
            f"\n            <ScanCopy attachFileName={_xml_attr(scan_copy_val)}/>"
            if scan_copy_val
            else ""
        )

        # Все значения из Excel экранируются через _xml_text/_xml_attr перед
        # вставкой в XML — данные пришли из внешнего файла и не должны
        # ломать структуру документа или внедрять посторонние узлы/атрибуты
        # (CWE-91, XML Injection).
        item_xml = f"""        <Tab_ReqODB_D07_ITEM>
            <ContractID>{_xml_text(contract_id_e15 or row["ContractID"])}</ContractID>
            <NumPP>{idx}</NumPP>
            <DocDateDB>{_xml_text(row["DocDateDB"])}</DocDateDB>
            <DocNumDB>{_xml_text(row["DocNumDB"])}</DocNumDB>
            {view_c_str}
            <DocNum>{_xml_text(row["DocNum"])}</DocNum>
            <DocDate>{_xml_text(row["DocDate"])}</DocDate>
            <Sum>{_xml_text(row["Sum"])}</Sum>
            <SumRet>{_xml_text(row["SumRet"])}</SumRet>
            <SumNDS>0.00</SumNDS>{scan_copy_tag}
        </Tab_ReqODB_D07_ITEM>"""
        xml_items.append(item_xml)

    tab_req_odb_content = "\n" + "\n".join(xml_items) + "\n    "

    # 3. Доработка: <SumKBKTotal> = <BasicRequisites_PaySum> (сумма столбца L без строки «Итого»)
    sum_kbk_total_str = pay_sum_str

    # Сборка итогового XML
    final_xml = f"""{header_part}
</TSE_Tab0401060_ITEM></TSE_Tab0401060><BPR>false</BPR>
<RegistryDocsBaseAttechmentSix_RDOuseSign>true</RegistryDocsBaseAttechmentSix_RDOuseSign>
    <RegistryDocsBaseAttechmentSix_RDONum>1</RegistryDocsBaseAttechmentSix_RDONum>
    <RegistryDocsBaseAttechmentSix_RDODate>{dt.date.today().strftime("%Y-%m-%d")}</RegistryDocsBaseAttechmentSix_RDODate>
    <Tab_ReqODB_D07>{tab_req_odb_content}</Tab_ReqODB_D07>
{pay_purpose_str}
<SumKBKTotal>{sum_kbk_total_str}</SumKBKTotal>
<SumNDSTotal>0.00</SumNDSTotal>
</self:TSE_0401060_D07>"""

    # --- Сохранение в файл ---
    try:
        with open(save_xml_path, "w", encoding="utf-8") as f:
            f.write(final_xml)
        messagebox.showinfo(
            "Успешно",
            f"Конвертация завершена!\n\nФайл сохранен:\n{save_xml_path}\nОбработано строк: {len(excel_rows)}",
            parent=dialog_parent(parent),
        )
    except Exception as exc:
        messagebox.showerror(
            "Ошибка",
            f"Не удалось сохранить XML файл:\n{exc}",
            parent=dialog_parent(parent),
        )


# ==============================================================================
# УДАЛЕНИЕ PDF-ФАЙЛОВ, ОТСУТСТВУЮЩИХ В СПИСКЕ EXCEL (столбец R, начиная с R15)
# ==============================================================================


def _normalize_file_name(name: str) -> str:
    """Приводит имя файла к сопоставимому виду (без учёта регистра и лишних пробелов)."""
    import unicodedata

    return unicodedata.normalize("NFC", str(name)).strip().lower()


def read_excel_filenames_column_r(excel_path: str) -> set[str]:
    """
    Читает наименования файлов из столбца R, начиная с R15 (до конца листа).
    Возвращает множество нормализованных имён. Для каждого имени добавляется
    также вариант без расширения .pdf — на случай, если в Excel имя указано без него.
    """
    ext = os.path.splitext(excel_path)[1].lower()
    raw_values: list[str] = []

    if ext == ".xls":
        try:
            import xlrd
        except ImportError:
            raise RuntimeError(
                "Для работы с файлами .xls требуется библиотека xlrd.\n"
                "Установите её командой: pip install xlrd"
            )
        wb = xlrd.open_workbook(excel_path)
        ws = wb.sheet_by_index(0)
        for r in range(DATA_START_ROW - 1, ws.nrows):
            if ws.ncols <= R_COLUMN - 1:
                break
            text = _cell_text(ws.cell_value(r, R_COLUMN - 1))
            if text:
                raw_values.append(text)
    else:
        if not HAS_OPENPYXL:
            raise RuntimeError(
                "Для работы с Excel файлом требуется библиотека openpyxl."
            )
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        try:
            ws = wb.active
            for r in range(DATA_START_ROW, (ws.max_row or 0) + 1):
                text = _cell_text(ws.cell(row=r, column=R_COLUMN).value)
                if text:
                    raw_values.append(text)
        finally:
            wb.close()

    names: set[str] = set()
    for value in raw_values:
        norm = _normalize_file_name(value)
        names.add(norm)
        if norm.endswith(".pdf"):
            names.add(norm[:-4])
    return names


def run_delete_unlisted_pdfs(parent: tk.Misc | None = None) -> None:
    """
    Кнопка «Удаление файлов PDF» (вкладка ДЗО).
    1) Выбор Excel-файла; 2) выбор папки с PDF.
    PDF, чьё имя есть в столбце R (с R15) — остаются, остальные — удаляются.
    """
    excel_path = filedialog.askopenfilename(
        parent=dialog_parent(parent),
        title="Шаг 1 из 2: Выберите Excel файл с наименованиями файлов",
        filetypes=[("Excel Files", "*.xlsx *.xlsm *.xls")],
    )
    if not excel_path:
        return

    folder_path = filedialog.askdirectory(
        parent=dialog_parent(parent),
        title="Шаг 2 из 2: Выберите папку с файлами PDF",
    )
    if not folder_path:
        return

    try:
        listed_names = read_excel_filenames_column_r(excel_path)
    except Exception as exc:
        messagebox.showerror(
            "Ошибка",
            f"Не удалось прочитать данные из Excel:\n{exc}",
            parent=dialog_parent(parent),
        )
        return

    if not listed_names:
        messagebox.showwarning(
            "Внимание",
            "В выбранном Excel-файле нет наименований файлов в столбце R (начиная с R15).\n"
            "Удаление отменено.",
            parent=dialog_parent(parent),
        )
        return

    pdf_files = collect_files_with_extensions_recursive(folder_path, {".pdf"})
    if not pdf_files:
        messagebox.showwarning(
            "Внимание",
            "В выбранной папке нет файлов PDF.",
            parent=dialog_parent(parent),
        )
        return

    to_keep: list[str] = []
    to_delete: list[str] = []
    for path in pdf_files:
        base = _normalize_file_name(os.path.basename(path))
        stem = _normalize_file_name(os.path.splitext(os.path.basename(path))[0])
        if base in listed_names or stem in listed_names:
            to_keep.append(path)
        else:
            to_delete.append(path)

    if not to_delete:
        messagebox.showinfo(
            "Готово",
            f"Удалять нечего: все файлы PDF ({len(to_keep)}) есть в списке Excel.",
            parent=dialog_parent(parent),
        )
        return

    warning_zero = ""
    if not to_keep:
        warning_zero = (
            "\n\nВНИМАНИЕ: ни один PDF не совпал со списком — будут удалены ВСЕ PDF!"
        )

    proceed = messagebox.askyesno(
        "Подтверждение удаления",
        f"Найдено файлов PDF: {len(pdf_files)}\n"
        f"Останется (есть в Excel): {len(to_keep)}\n"
        f"Будет удалено (нет в Excel): {len(to_delete)}\n\n"
        f"Удаление необратимо. Продолжить?{warning_zero}",
        icon="warning",
        parent=dialog_parent(parent),
    )
    if not proceed:
        return

    deleted = 0
    errors: list[str] = []
    for path in to_delete:
        try:
            os.remove(path)
            deleted += 1
        except Exception as exc:
            errors.append(f"{os.path.basename(path)}: {exc}")

    summary = f"Удалено файлов PDF: {deleted}\nОсталось файлов PDF: {len(to_keep)}"
    if errors:
        messagebox.showwarning(
            "Готово с предупреждениями",
            summary + "\n\nНе удалось удалить:\n" + "\n".join(errors),
            parent=dialog_parent(parent),
        )
    else:
        messagebox.showinfo("Готово", summary, parent=dialog_parent(parent))
