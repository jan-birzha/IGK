# -*- coding: utf-8 -*-
from __future__ import annotations

import datetime as dt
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
        text="Название файла",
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
        bg="#ef4444",
        fg="#ffffff",
        relief=tk.FLAT,
        font=("Segoe UI", 8, "bold"),
        activebackground="#dc2626",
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
            width: int = 550,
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

        self._border = self._create_rounded_rect(2, 2, width - 2, 74, radius=8, fill=UI["card"], outline=UI["border"],
                                                 width=1)
        self._icon_box = self._create_rounded_rect(16, 13, 62, 59, radius=6, fill=UI["bg_main"], outline="", width=0)

        self.create_text(39, 36, text=icon, anchor="center", font=("Segoe UI", 18), fill=UI["accent_primary"])
        self._title_text = self.create_text(80, 24, text=text, anchor="w", font=title_font or UI["font_card_title"],
                                            fill=UI["text"])
        self.create_text(80, 48, text=subtitle, anchor="w", font=UI["font_card_desc"], fill=UI["muted"])

        self.bind("<Enter>", self._on_enter)
        self.bind("<Leave>", self._on_leave)
        self.bind("<Button-1>", self._on_click)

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


def _bind_treeview_cell_editing(tree: ttk.Treeview) -> None:
    """Двойной клик по ячейке открывает поле ввода для редактирования значения."""
    state: dict[str, tk.Entry | None] = {"editor": None}

    def close_editor(save: bool) -> None:
        editor = state["editor"]
        if editor is None:
            return
        state["editor"] = None
        if save:
            tree.set(editor.item_id, editor.column_id, editor.get())
        editor.destroy()
        tree.focus_set()

    def start_edit(event: tk.Event) -> str | None:
        if tree.identify_region(event.x, event.y) != "cell":
            return None
        item_id = tree.identify_row(event.y)
        column_ref = tree.identify_column(event.x)
        if not item_id or not column_ref:
            return None
        column_id = tree["columns"][int(column_ref.lstrip("#")) - 1]
        bbox = tree.bbox(item_id, column_ref)
        if not bbox:
            return None
        close_editor(True)

        x, y, width, height = bbox
        editor = tk.Entry(tree, font=("Segoe UI", 9), bg=UI["bg_main"], fg=UI["text"],
                          insertbackground=UI["text"], relief=tk.FLAT, highlightthickness=1,
                          highlightcolor=UI["accent_primary"], highlightbackground=UI["accent_primary"])
        editor.item_id = item_id
        editor.column_id = column_id
        editor.insert(0, tree.set(item_id, column_id))
        editor.select_range(0, tk.END)
        editor.place(x=x, y=y, width=width, height=height)
        editor.focus_set()
        bind_entry_paste_shortcuts(tree, editor)
        editor.bind("<Return>", lambda _e: (close_editor(True), "break")[1])
        editor.bind("<KP_Enter>", lambda _e: (close_editor(True), "break")[1])
        editor.bind("<Escape>", lambda _e: (close_editor(False), "break")[1])
        editor.bind("<FocusOut>", lambda _e: close_editor(True))
        state["editor"] = editor
        return "break"

    def save_before_layout_change(_event: tk.Event | None = None) -> None:
        close_editor(True)

    tree.bind("<Double-1>", start_edit, add="+")
    tree.bind("<Button-1>", save_before_layout_change, add="+")
    tree.bind("<MouseWheel>", save_before_layout_change, add="+")
    tree.bind("<Button-4>", save_before_layout_change, add="+")
    tree.bind("<Button-5>", save_before_layout_change, add="+")
    tree.bind("<Configure>", save_before_layout_change, add="+")


def _add_empty_treeview_row(tree: ttk.Treeview) -> None:
    item = tree.insert("", tk.END, values=[""] * len(tree["columns"]))
    tree.selection_set(item)
    tree.see(item)


# ── Обновленный раздел РДО с тёмной темой и управлением ──────────────────────

def build_dzo_rdo_table_section(
        parent_frame: tk.Widget,
        columns: tuple[tuple[str, str, int, str], ...],
) -> ttk.Treeview:
    """
    Создает раздел 'РДО' с тёмной стилизацией таблицы, перетаскиванием строк,
    кнопкой и клавишей Delete для удаления элементов.
    columns — кортеж (идентификатор, заголовок, ширина, выравнивание).
    Все ячейки редактируются двойным кликом, клик по заголовку сортирует столбец,
    ширина столбцов меняется перетаскиванием границы заголовка.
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
        text="Перетаскивайте строки мышью, чтобы изменить порядок. Delete — удалить выбранные. "
             "Двойной клик — редактировать ячейку. Клик по заголовку — сортировка.",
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
        rowheight=24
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
        relief="flat",
        font=("Segoe UI", 9, "bold")
    )
    style.map("DZO.Treeview.Heading", background=[("active", UI["card_hover"])])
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
        # stretch=False — столбцы не сжимаются под окно, поэтому при нехватке
        # ширины появляется горизонтальная прокрутка.
        tree.column(col_id, width=width, minwidth=40, anchor=anchor, stretch=False)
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
    _bind_treeview_cell_editing(tree)

    # Нижняя панель с кнопкой удаления
    action_row = tk.Frame(section, bg=UI["bg_main"])
    action_row.pack(fill=tk.X, pady=(4, 0))

    del_btn = tk.Button(
        action_row,
        text="Удалить выбранное",
        command=lambda: _delete_selected_treeview_items(tree),
        bg="#ef4444",
        fg="#ffffff",
        relief=tk.FLAT,
        font=("Segoe UI", 8, "bold"),
        activebackground="#dc2626",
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
