# -*- coding: utf-8 -*-
from __future__ import annotations

import datetime as dt
import platform
import tkinter as tk
from tkinter import ttk
from typing import Callable

from config import UI
from utils import bind_entry_paste_shortcuts


def _bind_listbox_drag_reorder(listbox: tk.Listbox) -> None:
    state = {"drag_index": None}

    def on_press(event: tk.Event) -> None:
        index = listbox.nearest(event.y)
        if index >= 0:
            state["drag_index"] = index

    def on_motion(event: tk.Event) -> None:
        if state["drag_index"] is None:
            return
        new_index = listbox.nearest(event.y)
        old_index = state["drag_index"]
        if new_index != old_index and 0 <= new_index < listbox.size():
            value = listbox.get(old_index)
            was_selected = old_index in listbox.curselection()
            listbox.delete(old_index)
            listbox.insert(new_index, value)
            if was_selected:
                listbox.selection_set(new_index)
            state["drag_index"] = new_index

    def on_release(_event: tk.Event) -> None:
        state["drag_index"] = None

    listbox.bind("<Button-1>", on_press, add="+")
    listbox.bind("<B1-Motion>", on_motion, add="+")
    listbox.bind("<ButtonRelease-1>", on_release, add="+")


def _delete_selected_listbox_items(listbox: tk.Listbox) -> None:
    selected = list(listbox.curselection())
    if not selected:
        return
    for index in reversed(selected):
        listbox.delete(index)


def build_filename_section(parent_frame: tk.Widget) -> tk.Listbox:
    section = tk.Frame(parent_frame, bg=UI["bg_main"])
    section.pack(fill=tk.BOTH, expand=True, pady=(8, 4))

    header_row = tk.Frame(section, bg=UI["bg_main"])
    header_row.pack(fill=tk.X)
    tk.Label(
        header_row,
        text="РДО",
        font=UI["font_section"],
        bg=UI["bg_main"],
        fg=UI["text"],
    ).pack(side=tk.LEFT)

    tk.Label(
        header_row,
        text="Перетаскивайте строки мышью, чтобы изменить порядок. Delete — удалить выбранные.",
        font=UI["font_footer"],
        bg=UI["bg_main"],
        fg=UI["muted"],
        wraplength=350,
        justify=tk.LEFT
    ).pack(side=tk.LEFT, padx=(10, 0))

    list_frame = tk.Frame(section, bg=UI["card"], highlightbackground=UI["border"], highlightthickness=1)
    list_frame.pack(fill=tk.BOTH, expand=True, pady=(6, 6))

    style = ttk.Style()
    style.configure("Dark.Vertical.TScrollbar", troughcolor=UI["card"], background=UI["border"], bordercolor=UI["card"],
                    arrowcolor=UI["text"])

    scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, style="Dark.Vertical.TScrollbar")
    listbox = tk.Listbox(
        list_frame,
        selectmode=tk.EXTENDED,
        activestyle="none",
        font=("Segoe UI", 9),
        bg=UI["card"],
        fg=UI["text"],
        selectbackground=UI["accent_primary"],
        selectforeground="#ffffff",
        relief=tk.FLAT,
        highlightthickness=0,
        yscrollcommand=scrollbar.set,
    )
    scrollbar.config(command=listbox.yview)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    listbox.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2, pady=2)

    _bind_listbox_drag_reorder(listbox)
    listbox.bind("<Delete>", lambda _e: _delete_selected_listbox_items(listbox))

    action_row = tk.Frame(section, bg=UI["bg_main"])
    action_row.pack(fill=tk.X, pady=(0, 2))

    del_btn = tk.Button(
        action_row,
        text="Удалить выбранное",
        command=lambda: _delete_selected_listbox_items(listbox),
        bg="#d1435b",
        fg="#ffffff",
        relief=tk.FLAT,
        font=("Segoe UI", 8, "bold"),
        activebackground="#b8344b",
        activeforeground="#ffffff",
        padx=10,
        pady=2
    )
    del_btn.pack(side=tk.LEFT)

    return listbox


class ModernNeonCardButton(tk.Canvas):
    def __init__(
            self,
            master,
            text: str,
            subtitle: str,
            icon: str,
            command: Callable[[], None],
            width: int = 300,
            title_font: tuple | None = None,
            **kwargs,
    ):
        super().__init__(
            master,
            width=width,
            height=76,
            highlightthickness=0,
            bg=UI["bg_main"],
            cursor="hand2",
            **kwargs,
        )
        self._command = command
        self._text = text
        self._subtitle = subtitle
        self._icon = icon
        self._title_font = title_font
        self._drawn_width = 0

        self._draw(width)

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)
        # Карточка растягивается вместе с окном
        self.bind("<Configure>", self._on_resize)

    def _draw(self, width: int) -> None:
        self._drawn_width = width
        self.delete("all")
        self._border = self._create_rounded_rect(2, 2, width - 2, 74, radius=8, fill=UI["card"],
                                                 outline=UI["border"], width=1)
        self._icon_box = self._create_rounded_rect(16, 13, 62, 59, radius=6, fill=UI["bg_main"], outline="", width=0)

        self.create_text(39, 36, text=self._icon, anchor="center", font=("Segoe UI", 18), fill=UI["accent_primary"])
        self._title_text = self.create_text(80, 24, text=self._text, anchor="w",
                                            font=self._title_font or UI["font_card_title"], fill=UI["text"])
        self.create_text(80, 48, text=self._subtitle, anchor="w", font=UI["font_card_desc"], fill=UI["muted"])

    def _on_resize(self, event: tk.Event) -> None:
        if event.width > 20 and event.width != self._drawn_width:
            self._draw(event.width)

    def _create_rounded_rect(self, x1, y1, x2, y2, radius=6, **kwargs):
        coords = [
            x1 + radius, y1, x2 - radius, y1, x2, y1, x2, y1 + radius,
            x2, y2 - radius, x2, y2, x2 - radius, y2, x1 + radius, y2,
            x1, y2, x1, y2 - radius, x1, y1 + radius, x1, y1,
        ]
        return self.create_polygon(coords, smooth=True, **kwargs)

    def _on_enter(self, _event=None) -> None:
        self.itemconfig(self._border, fill=UI["card_hover"], outline=UI["accent_primary"], width=1)

    def _on_leave(self, _event=None) -> None:
        self.itemconfig(self._border, fill=UI["card"], outline=UI["border"], width=1)

    def _on_click(self, _event=None) -> None:
        self._command()


# ── Вспомогательные функции для Treeview в ДЗО ─────────────────────────────

def _bind_treeview_drag_reorder(tree: ttk.Treeview) -> None:
    """Обеспечивает перетаскивание строк в Treeview с помощью мыши."""
    state = {"drag_item": None}

    def on_press(event: tk.Event) -> None:
        item = tree.identify_row(event.y)
        if item:
            state["drag_item"] = item

    def on_motion(event: tk.Event) -> None:
        if not state["drag_item"]:
            return
        target_item = tree.identify_row(event.y)
        if target_item and target_item != state["drag_item"]:
            # Определяем, перемещаем выше или ниже
            target_index = tree.index(target_item)
            tree.move(state["drag_item"], "", target_index)

    def on_release(_event: tk.Event) -> None:
        state["drag_item"] = None

    tree.bind("<Button-1>", on_press, add="+")
    tree.bind("<B1-Motion>", on_motion, add="+")
    tree.bind("<ButtonRelease-1>", on_release, add="+")


def _delete_selected_treeview_items(tree: ttk.Treeview) -> None:
    """Удаляет выделенные строки из Treeview."""
    selected = tree.selection()
    if not selected:
        return
    for item in selected:
        tree.delete(item)


# ── Редактирование и сортировка ячеек Treeview ───────────────────────────

def _parse_sort_number(text: str) -> float | None:
    cleaned = text.replace(" ", "").replace("\xa0", "").replace(",", ".")
    if not cleaned:
        return None
    try:
        return float(cleaned)
    except ValueError:
        return None


def _parse_sort_date(text: str) -> dt.date | None:
    try:
        return dt.datetime.strptime(text.strip(), "%d.%m.%Y").date()
    except ValueError:
        return None


def _treeview_sort_key(value: str) -> tuple:
    text = str(value).strip()
    if not text:
        return (3, "")
    number = _parse_sort_number(text)
    if number is not None:
        return (0, number)
    date_value = _parse_sort_date(text)
    if date_value is not None:
        return (1, date_value)
    return (2, text.casefold())


def _bind_treeview_sorting(tree: ttk.Treeview, headings: dict[str, str]) -> None:
    """Клик по заголовку — сортировка по возрастанию, повторный клик — по убыванию."""
    state: dict[str, object] = {"column": None, "descending": False}

    def sort_by(column: str) -> None:
        descending = state["column"] == column and not state["descending"]
        items = list(tree.get_children(""))
        items.sort(key=lambda item: _treeview_sort_key(tree.set(item, column)), reverse=descending)
        for index, item in enumerate(items):
            tree.move(item, "", index)
        state["column"] = column
        state["descending"] = descending
        for col_id, title in headings.items():
            arrow = (" ▼" if descending else " ▲") if col_id == column else ""
            tree.heading(col_id, text=title + arrow)

    for col_id in headings:
        tree.heading(col_id, command=lambda c=col_id: sort_by(c))


_CTRL_MASK = 0x0004
_SHIFT_MASK = 0x0001


def _is_ctrl_shortcut(event: tk.Event, latin: tuple[str, ...], cyrillic: tuple[str, ...], win_keycode: int) -> bool:
    """Ctrl + буква независимо от раскладки (латинская или русская)."""
    if not (event.state & _CTRL_MASK):
        return False
    if event.keysym in latin or event.keysym in cyrillic:
        return True
    return platform.system() == "Windows" and getattr(event, "keycode", 0) == win_keycode


def _is_copy_shortcut(event: tk.Event) -> bool:
    return _is_ctrl_shortcut(event, ("c", "C"), ("Cyrillic_es", "Cyrillic_ES"), 67)


def _is_paste_shortcut(event: tk.Event) -> bool:
    return _is_ctrl_shortcut(event, ("v", "V"), ("Cyrillic_em", "Cyrillic_EM"), 86)


def _bind_treeview_cell_editing(tree: ttk.Treeview, combo_values: dict[str, tuple[str, ...]] | None = None) -> None:
    """
    Работа с ячейками таблицы «РДО» по аналогии с Excel:
      * активная ячейка выделяется рамкой; выбор — мышью или стрелками клавиатуры;
      * редактирование: двойной клик, F2 или просто начать вводить текст;
        Enter — завершить ввод, Esc — отменить;
      * Ctrl+C / Ctrl+V (и Ctrl+С / Ctrl+М в русской раскладке) — копирование и вставка
        значения активной ячейки;
      * для столбцов из combo_values поле ввода — выпадающий список с возможностью
        ввести собственный текст.
    Дополнительно на tree вешаются функции activate_cell(item, column_index) и commit_edit().
    """
    combo_values = combo_values or {}
    columns = tuple(tree["columns"])
    state: dict = {"item": None, "col": 0, "editor": None}

    # ── Рамка активной ячейки (4 тонких фрейма поверх таблицы) ──────────
    border_frames: list[tk.Frame] = []

    def make_border() -> tk.Frame:
        frame = tk.Frame(tree, bg="#ffffff", bd=0, highlightthickness=0)

        def forward(sequence: str):
            def handler(event: tk.Event):
                try:
                    tree.event_generate(sequence, x=frame.winfo_x() + event.x, y=frame.winfo_y() + event.y)
                except tk.TclError:
                    pass
                return "break"
            return handler

        for seq in ("<Button-1>", "<Double-Button-1>", "<ButtonRelease-1>"):
            frame.bind(seq, forward(seq))
        return frame

    border_frames.extend(make_border() for _ in range(4))

    def hide_border() -> None:
        for frame in border_frames:
            frame.place_forget()

    def cell_bbox(item: str, col: int):
        try:
            box = tree.bbox(item, f"#{col + 1}")
        except tk.TclError:
            return None
        return box or None

    def refresh() -> None:
        item = state["item"]
        if item is None or not tree.exists(item):
            state["item"] = None
            hide_border()
            return
        box = cell_bbox(item, state["col"])
        if not box:
            hide_border()
            return
        x, y, w, h = box
        t = 2
        top, bottom, left, right = border_frames
        top.place(x=x, y=y, width=w, height=t)
        bottom.place(x=x, y=y + h - t, width=w, height=t)
        left.place(x=x, y=y, width=t, height=h)
        right.place(x=x + w - t, y=y, width=t, height=h)
        for frame in border_frames:
            frame.lift()

    def poll() -> None:
        try:
            refresh()
            tree.after(100, poll)
        except tk.TclError:
            return  # таблица уничтожена

    tree.after(80, poll)

    # ── Активная ячейка ───────────────────────────────────────────────
    def ensure_column_visible(col: int) -> None:
        widths = [int(tree.column(c, "width")) for c in columns]
        total = sum(widths)
        view_width = tree.winfo_width()
        if total <= view_width or total <= 0:
            return
        left = sum(widths[:col])
        right = left + widths[col]
        offset = round(tree.xview()[0] * total)
        if left < offset:
            tree.xview_moveto(left / total)
        elif right > offset + view_width:
            tree.xview_moveto(min(1.0, (right - view_width) / total))

    def activate(item: str, col: int | None = None) -> None:
        close_editor(True)
        if not tree.exists(item):
            return
        state["item"] = item
        if col is not None:
            state["col"] = max(0, min(col, len(columns) - 1))
        tree.selection_set(item)
        tree.focus(item)
        tree.see(item)
        ensure_column_visible(state["col"])
        tree.focus_set()
        tree.update_idletasks()
        refresh()

    def has_active() -> bool:
        return state["item"] is not None and tree.exists(state["item"])

    def activate_default() -> bool:
        """Если активной ячейки нет — выбирает ячейку текущей/первой строки. False — таблица пуста."""
        if has_active():
            return True
        item = tree.focus() or (tree.selection() or (None,))[0]
        if not item:
            children = tree.get_children("")
            item = children[0] if children else None
        if not item:
            return False
        activate(item, state["col"])
        return True

    # ── Редактор ячейки ───────────────────────────────────────────────
    def close_editor(save: bool, refocus: bool = True) -> None:
        editor = state["editor"]
        if editor is None:
            return
        state["editor"] = None
        try:
            if save and tree.exists(editor.item_id):
                tree.set(editor.item_id, editor.column_id, editor.get())
        finally:
            editor.destroy()
        if refocus:
            tree.focus_set()
        refresh()

    def on_editor_focus_out(editor: tk.Widget) -> None:
        def check() -> None:
            if state["editor"] is not editor:
                return
            try:
                focused = editor.focus_get()
            except KeyError:
                return  # фокус во всплывающем списке Combobox
            except tk.TclError:
                focused = None
            if focused is editor:
                return
            close_editor(True, refocus=False)

        editor.after(30, check)

    def begin_edit(item: str, col: int, initial: str | None = None, open_list: bool = False) -> None:
        close_editor(True)
        box = cell_bbox(item, col)
        if not box:
            return
        x, y, width, height = box
        column_id = columns[col]
        values = combo_values.get(column_id)

        if values:
            editor: tk.Widget = ttk.Combobox(tree, values=list(values), style="RDO.TCombobox",
                                             font=("Segoe UI", 9), justify=tk.CENTER)
        else:
            editor = tk.Entry(tree, font=("Segoe UI", 9), bg=UI["bg_main"], fg=UI["text"],
                              insertbackground=UI["text"], relief=tk.FLAT, justify=tk.CENTER,
                              highlightthickness=1, highlightcolor=UI["accent_primary"],
                              highlightbackground=UI["accent_primary"])
        editor.item_id = item
        editor.column_id = column_id
        if initial is None:
            editor.insert(0, tree.set(item, column_id))
            editor.select_range(0, tk.END)
        else:
            editor.insert(0, initial)
            editor.icursor(tk.END)
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()

        bind_entry_paste_shortcuts(tree, editor)

        def on_editor_ctrl(event: tk.Event):
            # Ctrl+С в русской раскладке (латинское Ctrl+C Tk обрабатывает сам)
            if _is_copy_shortcut(event) and event.keysym not in ("c", "C"):
                editor.event_generate("<<Copy>>")
                return "break"
            return None

        editor.bind("<Control-KeyPress>", on_editor_ctrl, add="+")
        editor.bind("<Return>", lambda _e: (close_editor(True), "break")[1])
        editor.bind("<KP_Enter>", lambda _e: (close_editor(True), "break")[1])
        editor.bind("<Escape>", lambda _e: (close_editor(False), "break")[1])
        editor.bind("<FocusOut>", lambda _e: on_editor_focus_out(editor))
        if values:
            editor.bind("<<ComboboxSelected>>", lambda _e: editor.after_idle(lambda: close_editor(True)))
        state["editor"] = editor

        if values and open_list:
            def post_list() -> None:
                if state["editor"] is editor:
                    try:
                        editor.tk.call("ttk::combobox::Post", str(editor))
                    except tk.TclError:
                        pass

            editor.after(50, post_list)

    # ── Обработчики событий таблицы ───────────────────────────────────
    def column_index_at(x: int) -> int:
        ref = tree.identify_column(x)
        try:
            return int(ref.lstrip("#")) - 1
        except ValueError:
            return -1

    def on_click(event: tk.Event) -> None:
        close_editor(True)
        if tree.identify_region(event.x, event.y) != "cell":
            return
        item = tree.identify_row(event.y)
        col = column_index_at(event.x)
        if item and 0 <= col < len(columns):
            state["item"] = item
            state["col"] = col
            tree.focus_set()
            tree.after_idle(refresh)

    def on_double_click(event: tk.Event):
        if tree.identify_region(event.x, event.y) != "cell":
            return None
        item = tree.identify_row(event.y)
        col = column_index_at(event.x)
        if not item or not (0 <= col < len(columns)):
            return None
        state["item"] = item
        state["col"] = col
        begin_edit(item, col, open_list=True)
        return "break"

    def sync_active_from_focus() -> None:
        focused = tree.focus()
        if focused:
            state["item"] = focused
            refresh()

    def on_arrow(d_row: int, d_col: int):
        def handler(event: tk.Event):
            if (event.state & _SHIFT_MASK) and d_col == 0:
                # Shift+Вверх/Вниз — стандартное расширение выделения строк
                tree.after_idle(sync_active_from_focus)
                return None
            if not has_active():
                activate_default()
                return "break"
            items = tree.get_children("")
            if not items:
                return "break"
            index = items.index(state["item"]) if state["item"] in items else 0
            index = max(0, min(len(items) - 1, index + d_row))
            col = max(0, min(len(columns) - 1, state["col"] + d_col))
            activate(items[index], col)
            return "break"

        return handler

    def on_f2(_event: tk.Event):
        if activate_default():
            begin_edit(state["item"], state["col"], open_list=True)
        return "break"

    def on_key_press(event: tk.Event):
        char = event.char
        if not char or not char.isprintable():
            return None
        if not activate_default():
            return None
        begin_edit(state["item"], state["col"], initial=char)
        return "break"

    def copy_cell() -> None:
        if not activate_default():
            return
        text = tree.set(state["item"], columns[state["col"]])
        tree.clipboard_clear()
        tree.clipboard_append(text)

    def paste_cell() -> None:
        if not activate_default():
            return
        try:
            clip = tree.clipboard_get()
        except tk.TclError:
            return
        first_line = clip.replace("\r\n", "\n").replace("\r", "\n").split("\n")[0].replace("\t", " ")
        tree.set(state["item"], columns[state["col"]], first_line)

    def on_ctrl_key(event: tk.Event):
        if _is_copy_shortcut(event):
            copy_cell()
            return "break"
        if _is_paste_shortcut(event):
            paste_cell()
            return "break"
        # Ctrl+Alt (AltGr) может давать печатные символы — обрабатываем как обычный ввод
        return on_key_press(event)

    def close_on_layout_change(_event: tk.Event | None = None) -> None:
        close_editor(True)

    tree.bind("<Button-1>", on_click, add="+")
    tree.bind("<Double-1>", on_double_click, add="+")
    tree.bind("<Up>", on_arrow(-1, 0))
    tree.bind("<Down>", on_arrow(1, 0))
    tree.bind("<Left>", on_arrow(0, -1))
    tree.bind("<Right>", on_arrow(0, 1))
    tree.bind("<F2>", on_f2)
    tree.bind("<KeyPress>", on_key_press, add="+")
    tree.bind("<Control-KeyPress>", on_ctrl_key, add="+")
    tree.bind("<MouseWheel>", close_on_layout_change, add="+")
    tree.bind("<Button-4>", close_on_layout_change, add="+")
    tree.bind("<Button-5>", close_on_layout_change, add="+")
    tree.bind("<Configure>", close_on_layout_change, add="+")

    tree.activate_cell = activate  # type: ignore[attr-defined]
    tree.commit_edit = lambda: close_editor(True, refocus=False)  # type: ignore[attr-defined]


def _add_empty_treeview_row(tree: ttk.Treeview) -> None:
    item = tree.insert("", tk.END, values=[""] * len(tree["columns"]))
    tree.selection_set(item)
    tree.see(item)
    activate = getattr(tree, "activate_cell", None)
    if activate is not None:
        activate(item)


# ── Видимые границы строк и столбцов таблицы РДО ─────────────────────────

def _centered_row_height(font_spec: tuple) -> int:
    """Высота строки: высота шрифта + равные отступы сверху и снизу (чётное число)."""
    import tkinter.font as tkfont
    linespace = tkfont.Font(font=font_spec).metrics("linespace")
    height = max(24, linespace + 10)
    return height + (height % 2)


def _install_treeview_grid(tree: ttk.Treeview, color: str) -> None:
    """
    ttk.Treeview не умеет рисовать границы ячеек, поэтому поверх таблицы
    выводятся тонкие линии (1 px): вертикальные — по правым краям столбцов,
    горизонтальные — по нижним краям строк и под заголовком. Линии
    пересчитываются при изменении размера окна, ширины столбцов, прокрутке,
    добавлении/удалении/сортировке строк. Клики по линиям пересылаются таблице.
    """
    v_lines: list[tk.Frame] = []
    h_lines: list[tk.Frame] = []
    state: dict[str, object] = {"signature": None}

    def make_line() -> tk.Frame:
        line = tk.Frame(tree, bg=color, bd=0, highlightthickness=0)

        def forward(sequence: str):
            def handler(event: tk.Event):
                try:
                    tree.event_generate(sequence, x=line.winfo_x() + event.x, y=line.winfo_y() + event.y)
                except tk.TclError:
                    pass
                return "break"
            return handler

        for seq in ("<Button-1>", "<Double-Button-1>", "<ButtonRelease-1>"):
            line.bind(seq, forward(seq))
        return line

    def heading_height() -> int:
        for y in range(0, 120):
            if tree.identify_region(6, y) not in ("heading", "separator"):
                return y
        return 24

    def place_lines(pool: list[tk.Frame], coords: list[tuple[int, int, int, int]]) -> None:
        while len(pool) < len(coords):
            pool.append(make_line())
        for index, line in enumerate(pool):
            if index < len(coords):
                x, y, width, height = coords[index]
                line.place(x=x, y=y, width=width, height=height)
            else:
                line.place_forget()

    def redraw() -> None:
        width, height = tree.winfo_width(), tree.winfo_height()
        if width <= 1 or height <= 1:
            return
        top = heading_height()
        _items = tree.get_children("")
        if _items:
            _box = tree.bbox(_items[min(len(_items) - 1, round(tree.yview()[0] * len(_items)))])
            if _box:
                top = _box[1]
        columns = tree["columns"]
        widths = [int(tree.column(col, "width")) for col in columns]
        total = sum(widths)
        offset = round(tree.xview()[0] * total)
        line_width = max(1, min(total - offset, width))

        vertical: list[tuple[int, int, int, int]] = []
        cumulative = 0
        for col_width in widths:
            cumulative += col_width
            x = cumulative - offset - 1
            if 0 <= x < width:
                vertical.append((x, top, 1, max(1, height - top)))

        items = tree.get_children("")
        horizontal: list[tuple[int, int, int, int]] = []
        first_box = tree.bbox(items[min(len(items) - 1, round(tree.yview()[0] * len(items)))]) if items else None
        if first_box:
            # Линии строго по фактическим границам строк (bbox), поэтому текст
            # всегда оказывается посередине между линиями.
            top = first_box[1]
            horizontal.append((0, max(0, top - 1), line_width, 1))
            first = min(len(items) - 1, round(tree.yview()[0] * len(items)))
            for item in items[first:]:
                box = tree.bbox(item)
                if not box:
                    break
                horizontal.append((0, box[1] + box[3] - 1, line_width, 1))
        else:
            horizontal.append((0, max(0, top - 1), line_width, 1))

        place_lines(v_lines, vertical)
        place_lines(h_lines, horizontal)

    def poll() -> None:
        try:
            signature = (
                tree.winfo_width(), tree.winfo_height(), len(tree.get_children("")),
                tree.yview(), tree.xview(),
                tuple(int(tree.column(col, "width")) for col in tree["columns"]),
            )
        except tk.TclError:
            return  # таблица уничтожена — опрос прекращается
        if signature != state["signature"]:
            state["signature"] = signature
            try:
                redraw()
            except tk.TclError:
                return
        tree.after(100, poll)

    tree.after(50, poll)


# ── Обновленный раздел РДО с тёмной темой и управлением ──────────────────────

def build_dzo_rdo_table_section(
        parent_frame: tk.Widget,
        columns: tuple[tuple[str, str, int, str], ...],
        view_choices: tuple[str, ...] | None = None,
) -> ttk.Treeview:
    """
    Создает раздел 'РДО' с тёмной стилизацией таблицы, перетаскиванием строк,
    кнопкой и клавишей Delete для удаления элементов.
    columns — кортеж (идентификатор, заголовок, ширина, выравнивание).
    view_choices — готовые значения выпадающего списка для столбца «view» («Вид»);
    при этом в ячейку можно ввести и собственный текст.
    Активная ячейка выделяется рамкой и перемещается мышью или стрелками; ячейки
    редактируются двойным кликом, F2 или вводом текста (Enter — завершить);
    Ctrl+C / Ctrl+V копируют и вставляют значение ячейки. Клик по заголовку сортирует
    столбец, ширина столбцов меняется перетаскиванием границы заголовка.
    """
    section = tk.Frame(parent_frame, bg=UI["bg_main"])
    section.pack(fill=tk.BOTH, expand=True, pady=(6, 4))

    # Заголовок раздела
    header_row = tk.Frame(section, bg=UI["bg_main"])
    header_row.pack(fill=tk.X, pady=(0, 4))

    tk.Label(
        header_row,
        text="РДО",
        font=UI["font_section"],
        bg=UI["bg_main"],
        fg=UI["text"],
    ).pack(side=tk.LEFT)

    tk.Label(
        header_row,
        text="Перетаскивайте строки мышью, чтобы изменить порядок. Delete — удалить выбранные строки. "
             "Стрелки — перемещение по ячейкам. Двойной клик, F2 или ввод текста — редактировать, "
             "Enter — завершить. Ctrl+C / Ctrl+V — копировать / вставить. Клик по заголовку — сортировка.",
        font=UI["font_footer"],
        bg=UI["bg_main"],
        fg=UI["muted"],
        wraplength=520,
        justify=tk.LEFT
    ).pack(side=tk.LEFT, padx=(10, 0))

    # Стилизация Treeview под тёмную тему (исправление белого фона!)
    style = ttk.Style()
    style.theme_use("default")

    style.configure(
        "DZO.Treeview",
        background=UI["card"],
        foreground=UI["text"],
        fieldbackground=UI["card"],
        borderwidth=0,
        font=("Segoe UI", 9),
        rowheight=_centered_row_height(("Segoe UI", 9))
    )
    style.map(
        "DZO.Treeview",
        background=[("selected", UI["accent_primary"])],
        foreground=[("selected", "#ffffff")]
    )
    style.configure(
        "DZO.Treeview.Heading",
        background=UI["bg_main"],
        foreground=UI["text"],
        relief="solid",
        bordercolor=UI["border"],
        borderwidth=1,
        font=("Segoe UI", 9, "bold")
    )
    style.map("DZO.Treeview.Heading", background=[("active", UI["card_hover"])])
    style.configure(
        "RDO.TCombobox",
        fieldbackground=UI["bg_main"],
        background=UI["card_hover"],
        foreground=UI["text"],
        arrowcolor=UI["text"],
        insertcolor=UI["text"],
        bordercolor=UI["accent_primary"],
        selectbackground=UI["accent_primary"],
        selectforeground="#ffffff",
    )
    style.map("RDO.TCombobox", fieldbackground=[("readonly", UI["bg_main"])],
              foreground=[("readonly", UI["text"])])
    # Цвета выпадающего списка Combobox (он создаётся самим Tk)
    parent_frame.option_add("*TCombobox*Listbox.background", UI["card"])
    parent_frame.option_add("*TCombobox*Listbox.foreground", UI["text"])
    parent_frame.option_add("*TCombobox*Listbox.selectBackground", UI["accent_primary"])
    parent_frame.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")
    parent_frame.option_add("*TCombobox*Listbox.font", ("Segoe UI", 9))
    style.configure("Dark.Horizontal.TScrollbar", troughcolor=UI["card"], background=UI["border"],
                    bordercolor=UI["card"], arrowcolor=UI["text"])

    table_frame = tk.Frame(section, bg=UI["card"], highlightbackground=UI["border"], highlightthickness=1)
    table_frame.pack(fill=tk.BOTH, expand=True)

    column_ids = tuple(col_id for col_id, _title, _width, _anchor in columns)

    # Включаем selectmode="extended" для выделения нескольких строк
    tree = ttk.Treeview(
        table_frame,
        columns=column_ids,
        show="headings",
        selectmode="extended",
        style="DZO.Treeview",
        height=5
    )

    headings: dict[str, str] = {}
    for col_id, title, width, anchor in columns:
        tree.heading(col_id, text=title)
        # «Наименование файла» растягивается вместе с окном (и сжимается до
        # minwidth), остальные столбцы сохраняют заданную ширину.
        is_filename = col_id == "filename"
        # Текст во всех ячейках выровнен по центру (по горизонтали); по вертикали
        # Treeview центрирует текст в строке сам (rowheight задан в стиле).
        tree.column(col_id, width=width, minwidth=160 if is_filename else 40, anchor="center",
                    stretch=is_filename)
        headings[col_id] = title

    scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, style="Dark.Vertical.TScrollbar", command=tree.yview)
    x_scrollbar = ttk.Scrollbar(table_frame, orient=tk.HORIZONTAL, style="Dark.Horizontal.TScrollbar",
                                command=tree.xview)
    tree.configure(yscrollcommand=scrollbar.set, xscrollcommand=x_scrollbar.set)

    x_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2, pady=2)

    # Привязка перетаскивания и клавиши Delete
    _bind_treeview_drag_reorder(tree)
    tree.bind("<Delete>", lambda _e: _delete_selected_treeview_items(tree))
    _bind_treeview_sorting(tree, headings)
    combo_values = {"view": tuple(view_choices)} if view_choices and "view" in column_ids else {}
    _bind_treeview_cell_editing(tree, combo_values)
    _install_treeview_grid(tree, UI["border"])

    # Нижняя панель с кнопкой удаления
    action_row = tk.Frame(section, bg=UI["bg_main"])
    action_row.pack(fill=tk.X, pady=(4, 0))

    del_btn = tk.Button(
        action_row,
        text="Удалить выбранное",
        command=lambda: _delete_selected_treeview_items(tree),
        bg="#d1435b",
        fg="#ffffff",
        relief=tk.FLAT,
        font=("Segoe UI", 8, "bold"),
        activebackground="#b8344b",
        activeforeground="#ffffff",
        padx=10,
        pady=2
    )
    del_btn.pack(side=tk.LEFT)

    add_btn = tk.Button(
        action_row,
        text="Добавить строку",
        command=lambda: _add_empty_treeview_row(tree),
        bg=UI["accent_primary"],
        fg="#ffffff",
        relief=tk.FLAT,
        font=("Segoe UI", 8, "bold"),
        activebackground=UI["accent_hover"],
        activeforeground="#ffffff",
        padx=10,
        pady=2
    )
    add_btn.pack(side=tk.LEFT, padx=(8, 0))

    return tree
