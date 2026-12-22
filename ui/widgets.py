from __future__ import annotations

import datetime as dt
import platform
import tkinter as tk
from collections.abc import Callable
from contextlib import contextmanager, nullcontext
from tkinter import font as tkfont
from tkinter import ttk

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
        justify=tk.LEFT,
    ).pack(side=tk.LEFT, padx=(10, 0))

    list_frame = tk.Frame(
        section, bg=UI["card"], highlightbackground=UI["border"], highlightthickness=1
    )
    list_frame.pack(fill=tk.BOTH, expand=True, pady=(6, 6))

    style = ttk.Style()
    style.configure(
        "Dark.Vertical.TScrollbar",
        troughcolor=UI["card"],
        background=UI["border"],
        bordercolor=UI["card"],
        arrowcolor=UI["text"],
    )

    scrollbar = ttk.Scrollbar(
        list_frame, orient=tk.VERTICAL, style="Dark.Vertical.TScrollbar"
    )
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
        bg=UI["danger"],
        fg=UI["on_accent"],
        relief=tk.FLAT,
        font=("Segoe UI", 8, "bold"),
        activebackground=UI["danger_hover"],
        activeforeground=UI["on_accent"],
        padx=10,
        pady=2,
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
        self._border = self._create_rounded_rect(
            2,
            2,
            width - 2,
            74,
            radius=18,
            fill=UI["card"],
            outline=UI["border"],
            width=1,
        )
        self._icon_box = self._create_rounded_rect(
            16, 13, 62, 59, radius=14, fill=UI["accent_soft"], outline="", width=0
        )

        self.create_text(
            39,
            36,
            text=self._icon,
            anchor="center",
            font=("Segoe UI", 18),
            fill=UI["accent_primary"],
        )
        self._title_text = self.create_text(
            80,
            24,
            text=self._text,
            anchor="w",
            font=self._title_font or UI["font_card_title"],
            fill=UI["text"],
        )
        self.create_text(
            80,
            48,
            text=self._subtitle,
            anchor="w",
            font=UI["font_card_desc"],
            fill=UI["muted"],
        )

    def _on_resize(self, event: tk.Event) -> None:
        if event.width > 20 and event.width != self._drawn_width:
            self._draw(event.width)

    def _create_rounded_rect(self, x1, y1, x2, y2, radius=6, **kwargs):
        coords = [
            x1 + radius,
            y1,
            x2 - radius,
            y1,
            x2,
            y1,
            x2,
            y1 + radius,
            x2,
            y2 - radius,
            x2,
            y2,
            x2 - radius,
            y2,
            x1 + radius,
            y2,
            x1,
            y2,
            x1,
            y2 - radius,
            x1,
            y1 + radius,
            x1,
            y1,
        ]
        return self.create_polygon(coords, smooth=True, **kwargs)

    def _on_enter(self, _event=None) -> None:
        self.itemconfig(
            self._border, fill=UI["card_hover"], outline=UI["accent_primary"], width=1
        )

    def _on_leave(self, _event=None) -> None:
        self.itemconfig(self._border, fill=UI["card"], outline=UI["border"], width=1)

    def _on_click(self, _event=None) -> None:
        self._command()


# ── Скруглённые элементы (в Tk у стандартных кнопок и рамок скруглений нет — рисуем на Canvas) ──────────


def _rounded_polygon(
    x1: float, y1: float, x2: float, y2: float, radius: float
) -> list[float]:
    """Точки многоугольника для tk.Canvas.create_polygon(..., smooth=True) — прямоугольник со скруглёнными углами."""
    r = max(0.0, min(radius, (x2 - x1) / 2, (y2 - y1) / 2))
    return [
        x1 + r,
        y1,
        x2 - r,
        y1,
        x2,
        y1,
        x2,
        y1 + r,
        x2,
        y2 - r,
        x2,
        y2,
        x2 - r,
        y2,
        x1 + r,
        y2,
        x1,
        y2,
        x1,
        y2 - r,
        x1,
        y1 + r,
        x1,
        y1,
    ]


class RoundedButton(tk.Canvas):
    """
    Кнопка со скруглёнными углами (замена tk.Button).
    Поддерживает config(bg=..., fg=..., text=...) и invoke(), как обычная кнопка, поэтому код,
    который переключает цвета активного пункта меню/вкладки, работает без изменений.
      bg / fg             — цвет заливки и текста; hover_bg / hover_fg — при наведении мыши;
      surround            — цвет фона вокруг кнопки (по умолчанию фон родителя; нужен для «прозрачных» углов);
      margin_x            — отступ скруглённой плашки от левого/правого края холста;
      text_anchor="w"     — текст слева (иначе по центру), text_x — отступ текста от левого края холста.
    """

    def __init__(
        self,
        master,
        text: str,
        command: Callable[[], None],
        bg: str,
        fg: str,
        hover_bg: str | None = None,
        hover_fg: str | None = None,
        font: tuple = ("Segoe UI", 9, "bold"),
        radius: int = 8,
        padx: int = 14,
        pady: int = 6,
        surround: str | None = None,
        margin_x: int = 0,
        text_anchor: str = "center",
        text_x: int = 20,
        cursor: str = "hand2",
        **kwargs,
    ):
        self._tkfont = tkfont.Font(master=master, font=font)
        width = self._tkfont.measure(text) + 2 * padx + 2 * margin_x
        height = self._tkfont.metrics("linespace") + 2 * pady
        super().__init__(
            master,
            width=width,
            height=height,
            bg=surround or master.cget("bg"),
            highlightthickness=0,
            bd=0,
            cursor=cursor,
            **kwargs,
        )
        self._text, self._command = text, command
        self._bg, self._fg = bg, fg
        self._hover_bg, self._hover_fg = hover_bg, hover_fg
        self._radius, self._margin_x = radius, margin_x
        self._text_anchor, self._text_x = text_anchor, text_x
        self._hover = False
        self.bind("<Configure>", lambda _e: self._redraw())
        self.bind("<Enter>", lambda _e: self._set_hover(True))
        self.bind("<Leave>", lambda _e: self._set_hover(False))
        self.bind("<ButtonRelease-1>", self._on_release)
        self._redraw()

    def _set_hover(self, value: bool) -> None:
        self._hover = value
        self._redraw()

    def _on_release(self, event: tk.Event) -> None:
        if 0 <= event.x <= self.winfo_width() and 0 <= event.y <= self.winfo_height():
            self.invoke()

    def invoke(self) -> None:
        self._command()

    def _redraw(self) -> None:
        self.delete("all")
        w = self.winfo_width() if self.winfo_width() > 1 else self.winfo_reqwidth()
        h = self.winfo_height() if self.winfo_height() > 1 else self.winfo_reqheight()
        fill = self._hover_bg if (self._hover and self._hover_bg) else self._bg
        color = self._hover_fg if (self._hover and self._hover_fg) else self._fg
        self.create_polygon(
            _rounded_polygon(
                self._margin_x + 1, 1, w - self._margin_x - 1, h - 1, self._radius
            ),
            smooth=True,
            fill=fill,
            outline=fill,
        )
        if self._text_anchor == "w":
            self.create_text(
                self._text_x,
                h / 2,
                text=self._text,
                anchor="w",
                font=self._tkfont,
                fill=color,
            )
        else:
            self.create_text(
                w / 2,
                h / 2,
                text=self._text,
                anchor="center",
                font=self._tkfont,
                fill=color,
            )

    def configure(self, cnf=None, **kw):  # type: ignore[override]
        redraw = False
        for key, attr in (
            ("bg", "_bg"),
            ("background", "_bg"),
            ("fg", "_fg"),
            ("foreground", "_fg"),
            ("text", "_text"),
        ):
            if key in kw:
                setattr(self, attr, kw.pop(key))
                redraw = True
        result = super().configure(cnf, **kw) if (cnf or kw) else None
        if redraw:
            self._redraw()
        return result

    config = configure  # type: ignore[assignment]


class RoundedFrame(tk.Canvas):
    """
    Контейнер со скруглённой рамкой. Содержимое помещается в self.body (обычный tk.Frame),
    который отступает от краёв на inset пикселей, чтобы его прямые углы не выступали за скругление.
    """

    def __init__(
        self,
        master,
        fill: str,
        border: str,
        surround: str,
        radius: int = 18,
        inset: int = 6,
        width: int = 200,
        height: int = 170,
        **kwargs,
    ):
        super().__init__(
            master,
            bg=surround,
            highlightthickness=0,
            bd=0,
            width=width,
            height=height,
            **kwargs,
        )
        self._fill, self._border, self._radius, self._inset = (
            fill,
            border,
            radius,
            inset,
        )
        self.body = tk.Frame(self, bg=fill)
        self._window = self.create_window(inset, inset, window=self.body, anchor="nw")
        self.bind("<Configure>", self._on_resize)

    def _on_resize(self, event: tk.Event) -> None:
        self.delete("frame_bg")
        self.create_polygon(
            _rounded_polygon(1, 1, event.width - 1, event.height - 1, self._radius),
            smooth=True,
            fill=self._fill,
            outline=self._border,
            tags="frame_bg",
        )
        self.tag_lower("frame_bg")
        self.itemconfigure(
            self._window,
            width=max(1, event.width - 2 * self._inset),
            height=max(1, event.height - 2 * self._inset),
        )


# ── Вспомогательные функции для Treeview в ДЗО ─────────────────────────────


def _delete_selected_treeview_items(tree: ttk.Treeview) -> None:
    """Удаляет выделенные строки из Treeview."""
    selected = tree.selection()
    if not selected:
        return
    with _undo_group(tree):
        for item in selected:
            tree.delete(item)
    tree.focus_set()  # чтобы Ctrl+Z сразу после удаления сработал в таблице


# ── Отмена действий (Ctrl+Z) ─────────────────────────────────────────────

_UNDO_LIMIT = 100  # как в Excel


def _undo_group(tree: ttk.Treeview):
    """Всё, что изменено в таблице внутри блока, отменяется одним нажатием Ctrl+Z."""
    group = getattr(tree, "undo_group", None)
    return group() if group is not None else nullcontext()


def _install_undo_history(tree: ttk.Treeview) -> None:
    """Вешает на таблицу undo_group() и undo(): история состояний (строки, их порядок и тексты ячеек)."""
    columns = tuple(tree["columns"])
    history: list[tuple] = []
    state = {"depth": 0}

    def snapshot() -> tuple:
        return tuple(
            (item, tuple(str(tree.set(item, col)) for col in columns))
            for item in tree.get_children("")
        )

    @contextmanager
    def group():
        before = snapshot() if state["depth"] == 0 else None
        state["depth"] += 1
        try:
            yield
        finally:
            state["depth"] -= 1
            if before is not None and snapshot() != before:
                history.append(before)
                del history[:-_UNDO_LIMIT]

    def undo() -> bool:
        if not history:
            return False
        previous = history.pop()
        keep = {item for item, _values in previous}
        for item in tree.get_children(""):
            if item not in keep:
                tree.delete(item)
        for index, (item, values) in enumerate(previous):
            if tree.exists(item):
                tree.item(item, values=values)
                tree.move(item, "", index)
            else:
                tree.insert("", index, iid=item, values=values)
        for name in ("renumber_rows", "reset_sort"):
            func = getattr(tree, name, None)
            if func is not None:
                func()
        return True

    tree.undo_group = group  # type: ignore[attr-defined]
    tree.undo = undo  # type: ignore[attr-defined]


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
        items.sort(
            key=lambda item: _treeview_sort_key(tree.set(item, column)),
            reverse=descending,
        )
        with _undo_group(tree):
            for index, item in enumerate(items):
                tree.move(item, "", index)
        state["column"] = column
        state["descending"] = descending
        for col_id, title in headings.items():
            arrow = (" ▼" if descending else " ▲") if col_id == column else ""
            tree.heading(col_id, text=title + arrow)

    def reset_sort() -> None:
        state["column"] = None
        state["descending"] = False
        for col_id, title in headings.items():
            tree.heading(col_id, text=title)

    tree.reset_sort = reset_sort  # type: ignore[attr-defined]

    for col_id in headings:
        tree.heading(col_id, command=lambda c=col_id: sort_by(c))


_CTRL_MASK = 0x0004
_SHIFT_MASK = 0x0001


def _is_ctrl_shortcut(
    event: tk.Event, latin: tuple[str, ...], cyrillic: tuple[str, ...], win_keycode: int
) -> bool:
    """Ctrl + буква независимо от раскладки (латинская или русская)."""
    if not (event.state & _CTRL_MASK):
        return False
    if event.keysym in latin or event.keysym in cyrillic:
        return True
    return (
        platform.system() == "Windows" and getattr(event, "keycode", 0) == win_keycode
    )


def _is_copy_shortcut(event: tk.Event) -> bool:
    return _is_ctrl_shortcut(event, ("c", "C"), ("Cyrillic_es", "Cyrillic_ES"), 67)


def _is_paste_shortcut(event: tk.Event) -> bool:
    return _is_ctrl_shortcut(event, ("v", "V"), ("Cyrillic_em", "Cyrillic_EM"), 86)


def _is_undo_shortcut(event: tk.Event) -> bool:
    # Ctrl+Z / Ctrl+Я
    return _is_ctrl_shortcut(event, ("z", "Z"), ("Cyrillic_ya", "Cyrillic_YA"), 90)


# ── Буфер обмена в формате Excel (текст с табуляцией между столбцами и переводом строки между строками) ──


def _parse_clipboard_table(text: str) -> list[list[str]]:
    """
    Разбирает текст из буфера обмена (Excel и др.) в таблицу строк/столбцов.
    Столбцы разделяются табуляцией, строки — переводом строки; поля в кавычках
    (так Excel выгружает ячейки с кавычками/переносами) разбираются корректно.
    Завершающий перевод строки (его добавляет Excel) пустой строкой не считается.
    """
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    rows: list[list[str]] = []
    row: list[str] = []
    field: list[str] = []
    in_quotes = False
    at_field_start = True
    i, n = 0, len(text)
    while i < n:
        ch = text[i]
        if in_quotes:
            if ch == '"':
                if i + 1 < n and text[i + 1] == '"':
                    field.append('"')
                    i += 2
                    continue
                in_quotes = False
                i += 1
                continue
            field.append(ch)
            i += 1
            continue
        if ch == '"' and at_field_start:
            in_quotes = True
            at_field_start = False
        elif ch == "\t":
            row.append("".join(field))
            field = []
            at_field_start = True
        elif ch == "\n":
            row.append("".join(field))
            rows.append(row)
            row, field = [], []
            at_field_start = True
        else:
            field.append(ch)
            at_field_start = False
        i += 1
    if field or row or in_quotes:
        row.append("".join(field))
        rows.append(row)
    width = max((len(r) for r in rows), default=0)
    # Ячейки таблицы однострочные — переносы и табуляции внутри ячеек заменяются пробелом
    return [
        [cell.replace("\n", " ").replace("\t", " ") for cell in r]
        + [""] * (width - len(r))
        for r in rows
    ]


def _format_clipboard_cell(value: str) -> str:
    value = value.replace("\t", " ").replace("\r", " ").replace("\n", " ")
    if '"' in value:
        value = '"' + value.replace('"', '""') + '"'
    return value


def _treeview_lead_width(tree: ttk.Treeview) -> int:
    """Ширина столбца-заголовка строк («№», #0), если он показан."""
    if "tree" in str(tree.cget("show")):
        return int(tree.column("#0", "width"))
    return 0


def _treeview_heading_height(tree: ttk.Treeview) -> int:
    for y in range(120):
        if tree.identify_region(6, y) not in ("heading", "separator"):
            return y
    return 24


def _install_row_numbers(tree: ttk.Treeview) -> None:
    """Автонумерация строк в столбце-заголовке («№»); обновляется при любых изменениях порядка/состава строк."""
    state: dict = {"signature": None}

    def renumber() -> None:
        items = tree.get_children("")
        for number, item in enumerate(items, 1):
            if str(tree.item(item, "text")) != str(number):
                tree.item(item, text=str(number))
        state["signature"] = items

    def poll() -> None:
        try:
            if tree.get_children("") != state["signature"]:
                renumber()
            tree.after(100, poll)
        except tk.TclError:
            return  # таблица уничтожена

    tree.after(30, poll)
    tree.renumber_rows = renumber  # type: ignore[attr-defined]


def _bind_treeview_cell_editing(
    tree: ttk.Treeview, combo_values: dict[str, tuple[str, ...]] | None = None
) -> None:
    """
    Работа с таблицей «РДО» по аналогии с Excel:
      * выделение ячеек: клик, протягивание мышью, Shift+клик, Shift+стрелки (диапазон);
      * клик по номеру строки («№») выделяет строку целиком, Shift+клик — диапазон строк,
        Ctrl+клик — добавить/убрать строку;
      * строки перетаскиваются мышью за столбец «№» (любое число выделенных строк сразу);
      * Ctrl+C / Ctrl+V (Ctrl+С / Ctrl+М в русской раскладке) — копирование и вставка диапазона
        ячеек; вставка поддерживает данные из Excel (несколько ячеек, строк, столбцов);
        одну скопированную ячейку можно вставить сразу во всю выделенную область;
      * Delete — очищает текст в выделенных ячейках (строки остаются);
        строки удаляются только кнопкой «Удалить выбранное»;
      * редактирование: двойной клик, F2 или просто начать вводить текст;
        Enter — завершить ввод, Esc — отменить;
      * для столбцов из combo_values поле ввода — выпадающий список с возможностью
        ввести собственный текст.
    Дополнительно на tree вешаются функции activate_cell(item, column_index) и commit_edit().
    """
    combo_values = combo_values or {}
    columns = tuple(tree["columns"])
    last_col = len(columns) - 1
    state: dict = {
        "item": None,
        "col": 0,  # активная ячейка (она же «якорь» диапазона)
        "end": None,  # подвижный угол диапазона: (item, col)
        "rows": set(),  # выделенные строки
        "c1": 0,
        "c2": 0,  # выделенные столбцы (от c1 до c2)
        "editor": None,
        "drag": None,  # текущее перетаскивание мышью
        "pointer": (0, 0),
    }

    # ── Рамки выделения (тонкие фреймы поверх таблицы) ──────────────────
    frames: list[tk.Frame] = []

    def make_frame(color: str = UI["accent_primary"]) -> tk.Frame:
        frame = tk.Frame(tree, bg=color, bd=0, highlightthickness=0)

        def forward(sequence: str):
            def handler(event: tk.Event):
                try:
                    tree.event_generate(
                        sequence,
                        x=frame.winfo_x() + event.x,
                        y=frame.winfo_y() + event.y,
                        state=event.state,
                    )
                except tk.TclError:
                    pass
                return "break"

            return handler

        for seq in ("<Button-1>", "<Double-Button-1>", "<ButtonRelease-1>"):
            frame.bind(seq, forward(seq))
        return frame

    drop_line = make_frame(UI["accent_hover"])

    def place_rects(rects: list[tuple[int, int, int, int]]) -> None:
        while len(frames) < len(rects):
            frames.append(make_frame())
        for index, frame in enumerate(frames):
            if index < len(rects):
                x, y, w, h = rects[index]
                frame.place(x=x, y=y, width=max(1, w), height=max(1, h))
                frame.lift()
            else:
                frame.place_forget()

    def cell_bbox(item: str, col: int):
        try:
            box = tree.bbox(item, f"#{col + 1}")
        except tk.TclError:
            return None
        return box or None

    def visible_rows() -> tuple[tuple[str, ...], list[tuple[int, str, tuple]]]:
        """Все строки и список видимых: (индекс, строка, bbox)."""
        items = tree.get_children("")
        n = len(items)
        visible: list[tuple[int, str, tuple]] = []
        if not n:
            return items, visible
        first = min(n - 1, round(tree.yview()[0] * n))
        start = None
        for idx in range(max(0, first - 1), min(n, first + 4)):
            if tree.bbox(items[idx]):
                start = idx
                break
        if start is None:
            return items, visible
        for idx in range(start, n):
            box = tree.bbox(items[idx])
            if not box:
                break
            visible.append((idx, items[idx], box))
        return items, visible

    def col_span(probe: str, c1: int, c2: int) -> tuple[int, int]:
        b1, b2 = cell_bbox(probe, c1), cell_bbox(probe, c2)
        if b1 and b2:
            return b1[0], b2[0] + b2[2]
        lead = _treeview_lead_width(tree)
        widths = [int(tree.column(c, "width")) for c in columns]
        total = lead + sum(widths)
        offset = round(tree.xview()[0] * total)
        return lead + sum(widths[:c1]) - offset, lead + sum(widths[: c2 + 1]) - offset

    def refresh() -> None:
        rows = state["rows"]
        rects: list[tuple[int, int, int, int]] = []
        items, visible = visible_rows()
        multi = len(rows) > 1 or state["c1"] != state["c2"]
        if visible and rows and multi:
            n = len(items)
            left, right = col_span(visible[0][1], state["c1"], state["c2"])
            runs: list[list[int]] = []
            run: list[int] | None = None
            for pos, (_idx, item, _box) in enumerate(visible):
                if item in rows:
                    if run is None:
                        run = [pos, pos]
                        runs.append(run)
                    else:
                        run[1] = pos
                else:
                    run = None
            for a, b in runs:
                y0 = visible[a][2][1]
                last_box = visible[b][2]
                y1 = last_box[1] + last_box[3]
                first_idx, last_idx = visible[a][0], visible[b][0]
                rects.append((left, y0, 1, y1 - y0))
                rects.append((right - 1, y0, 1, y1 - y0))
                if first_idx == 0 or items[first_idx - 1] not in rows:
                    rects.append((left, y0, right - left, 1))
                if last_idx == n - 1 or items[last_idx + 1] not in rows:
                    rects.append((left, y1 - 1, right - left, 1))
        anchor = state["item"]
        if anchor is not None and tree.exists(anchor):
            box = cell_bbox(anchor, state["col"])
            if box:
                x, y, w, h = box
                t = 2
                rects += [
                    (x, y, w, t),
                    (x, y + h - t, w, t),
                    (x, y, t, h),
                    (x + w - t, y, t, h),
                ]
        place_rects(rects)

    def poll() -> None:
        try:
            refresh()
            tree.after(100, poll)
        except tk.TclError:
            return  # таблица уничтожена

    tree.after(80, poll)

    # ── Выделение ─────────────────────────────────────────────────────
    def renumber() -> None:
        func = getattr(tree, "renumber_rows", None)
        if func is not None:
            func()

    def selected_rows() -> list[str]:
        rows = state["rows"]
        return [item for item in tree.get_children("") if item in rows]

    def apply_selection(
        rows: list[str], anchor: tuple[str, int], end: tuple[str, int], c1: int, c2: int
    ) -> None:
        state["rows"] = set(rows)
        state["item"], state["col"] = anchor
        state["end"] = end
        state["c1"], state["c2"] = min(c1, c2), max(c1, c2)
        tree.selection_set(rows)
        if tree.exists(end[0]):
            tree.focus(end[0])
        refresh()

    def rows_between(a_item: str, b_item: str) -> list[str]:
        items = tree.get_children("")
        ia, ib = tree.index(a_item), tree.index(b_item)
        return list(items[min(ia, ib) : max(ia, ib) + 1])

    def select_cell(item: str, col: int) -> None:
        apply_selection([item], (item, col), (item, col), col, col)

    def select_range(
        anchor_item: str, anchor_col: int, end_item: str, end_col: int
    ) -> None:
        apply_selection(
            rows_between(anchor_item, end_item),
            (anchor_item, anchor_col),
            (end_item, end_col),
            anchor_col,
            end_col,
        )

    def select_full_rows(rows: list[str], anchor_item: str, end_item: str) -> None:
        apply_selection(
            rows, (anchor_item, state["col"]), (end_item, state["col"]), 0, last_col
        )

    def ensure_column_visible(col: int) -> None:
        lead = _treeview_lead_width(tree)
        widths = [int(tree.column(c, "width")) for c in columns]
        total = lead + sum(widths)
        view_width = tree.winfo_width()
        if total <= view_width or total <= 0:
            return
        left = lead + sum(widths[:col])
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
        target_col = state["col"] if col is None else max(0, min(col, last_col))
        select_cell(item, target_col)
        tree.see(item)
        ensure_column_visible(target_col)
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
                with _undo_group(tree):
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
                focused_path = str(editor.tk.call("focus"))
            except tk.TclError:
                focused_path = ""
            editor_path = str(editor)
            if focused_path == editor_path or focused_path.startswith(
                editor_path + ".popdown"
            ):
                return  # фокус в редакторе или в его выпадающем списке
            close_editor(True, refocus=False)

        editor.after(30, check)

    def begin_edit(
        item: str, col: int, initial: str | None = None, open_list: bool = False
    ) -> None:
        close_editor(True)
        box = cell_bbox(item, col)
        if not box:
            return
        x, y, width, height = box
        column_id = columns[col]
        values = combo_values.get(column_id)

        if values:
            editor: tk.Widget = ttk.Combobox(
                tree,
                values=list(values),
                style="RDO.TCombobox",
                font=("Segoe UI", 9),
                justify=tk.CENTER,
            )
        else:
            editor = tk.Entry(
                tree,
                font=("Segoe UI", 9),
                bg=UI["card"],
                fg=UI["text"],
                insertbackground=UI["text"],
                relief=tk.FLAT,
                justify=tk.CENTER,
                highlightthickness=1,
                highlightcolor=UI["accent_primary"],
                highlightbackground=UI["accent_primary"],
            )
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
            # Ctrl+Z во время ввода — вернуть текст ячейки, который был до редактирования
            if _is_undo_shortcut(event):
                editor.delete(0, tk.END)
                editor.insert(0, tree.set(editor.item_id, editor.column_id))
                return "break"
            return None

        editor.bind("<Control-KeyPress>", on_editor_ctrl, add="+")
        editor.bind("<Return>", lambda _e: (close_editor(True), "break")[1])
        editor.bind("<KP_Enter>", lambda _e: (close_editor(True), "break")[1])
        editor.bind("<Escape>", lambda _e: (close_editor(False), "break")[1])
        editor.bind("<FocusOut>", lambda _e: on_editor_focus_out(editor))
        if values:
            editor.bind(
                "<<ComboboxSelected>>",
                lambda _e: editor.after_idle(lambda: close_editor(True)),
            )
        state["editor"] = editor

        if values and open_list:

            def post_list() -> None:
                if state["editor"] is editor:
                    try:
                        editor.tk.call("ttk::combobox::Post", str(editor))
                    except tk.TclError:
                        pass

            editor.after(50, post_list)

    # ── Мышь: выделение диапазона и перетаскивание строк ──────────────
    def column_index_at(x: int) -> int:
        ref = tree.identify_column(x)
        try:
            return int(ref.lstrip("#")) - 1
        except ValueError:
            return last_col if x > 0 else 0

    def clamped_column_at(x: int) -> int:
        return max(0, min(column_index_at(x), last_col))

    def row_at(y: int) -> str | None:
        """Строка под y; за пределами видимых строк — ближайшая крайняя видимая."""
        item = tree.identify_row(y)
        if item:
            return item
        items, visible = visible_rows()
        if not items:
            return None
        if not visible:
            return items[-1]
        if y < visible[0][2][1]:
            return visible[0][1]
        return visible[-1][1]

    def gap_index_at(y: int) -> int:
        """Позиция вставки (0..N) между строками для перетаскивания строк."""
        item = tree.identify_row(y)
        if item:
            box = tree.bbox(item)
            index = tree.index(item)
            return index + (1 if box and y > box[1] + box[3] / 2 else 0)
        nearest = row_at(y)
        if nearest is None:
            return 0
        index = tree.index(nearest)
        box = tree.bbox(nearest)
        return index if box and y < box[1] else index + 1

    def hide_drop_line() -> None:
        drop_line.place_forget()

    def show_drop_line(gap: int) -> None:
        items = tree.get_children("")
        n = len(items)
        y = None
        if n:
            if gap < n:
                box = tree.bbox(items[gap])
                y = box[1] if box else None
            else:
                box = tree.bbox(items[n - 1])
                y = box[1] + box[3] if box else None
        if y is None:
            hide_drop_line()
            return
        drop_line.place(
            x=0, y=max(0, y - 1), width=max(1, tree.winfo_width()), height=3
        )
        drop_line.lift()

    def move_rows(moving: list[str], gap: int) -> None:
        """Переносит блок строк moving (в порядке отображения) в позицию gap, сохраняя их взаимный порядок."""
        items = list(tree.get_children(""))
        moving_set = set(moving)
        position = sum(1 for item in items[:gap] if item not in moving_set)
        remaining = [item for item in items if item not in moving_set]
        new_order = remaining[:position] + moving + remaining[position:]
        if new_order == items:
            return
        # Строки по очереди ставятся на свои конечные позиции (уже стоящие на месте не трогаются)
        current = list(items)
        with _undo_group(tree):
            for index, item in enumerate(new_order):
                if current[index] != item:
                    tree.move(item, "", index)
                    current.remove(item)
                    current.insert(index, item)
        renumber()
        refresh()

    def update_cell_drag(x: int, y: int) -> None:
        item = row_at(y)
        if item is None or state["item"] is None or not tree.exists(state["item"]):
            return
        col = clamped_column_at(x)
        if state["end"] == (item, col):
            return
        select_range(state["item"], state["col"], item, col)

    def update_row_drag(drag: dict, y: int) -> None:
        drag["gap"] = gap_index_at(y)
        show_drop_line(drag["gap"])

    def drag_is_live(drag: dict) -> bool:
        return drag["mode"] == "cells" or drag.get("active", False)

    def autoscroll_tick(drag: dict) -> None:
        if state["drag"] is not drag:
            return
        try:
            if drag_is_live(drag):
                x, y = state["pointer"]
                scrolled = False
                if y < _treeview_heading_height(tree):
                    tree.yview_scroll(-1, "units")
                    scrolled = True
                elif y > tree.winfo_height():
                    tree.yview_scroll(1, "units")
                    scrolled = True
                if scrolled:
                    tree.update_idletasks()
                    if drag["mode"] == "cells":
                        update_cell_drag(x, y)
                    else:
                        update_row_drag(drag, y)
            tree.after(60, lambda: autoscroll_tick(drag))
        except tk.TclError:
            return

    def start_drag(drag: dict) -> None:
        state["drag"] = drag
        tree.after(60, lambda: autoscroll_tick(drag))

    def on_press(event: tk.Event):
        close_editor(True)
        region = tree.identify_region(event.x, event.y)
        if region in ("heading", "separator", "nothing"):
            return None  # сортировка по заголовку и изменение ширины столбцов — стандартным образом
        tree.focus_set()
        item = tree.identify_row(event.y)
        if not item:
            return "break"
        ctrl = bool(event.state & _CTRL_MASK)
        shift = bool(event.state & _SHIFT_MASK)
        state["pointer"] = (event.x, event.y)
        anchor_ok = state["item"] is not None and tree.exists(state["item"])

        if region == "tree":  # номер строки
            if shift and anchor_ok:
                select_full_rows(rows_between(state["item"], item), state["item"], item)
            elif ctrl:
                current = set(selected_rows())
                if item in current:
                    current.discard(item)
                else:
                    current.add(item)
                ordered = [i for i in tree.get_children("") if i in current]
                if item in current:
                    select_full_rows(ordered, item, item)
                else:
                    anchor = ordered[-1] if ordered else item
                    select_full_rows(ordered, anchor, anchor)
            else:
                selected = selected_rows()
                if item in selected:
                    moving, collapse = selected, item
                else:
                    select_full_rows([item], item, item)
                    moving, collapse = [item], None
                start_drag(
                    {
                        "mode": "rows",
                        "moving": moving,
                        "collapse": collapse,
                        "x0": event.x,
                        "y0": event.y,
                        "active": False,
                    }
                )
            tree.after_idle(refresh)
            return "break"

        col = column_index_at(event.x)
        if not (0 <= col <= last_col):
            return "break"
        if shift and anchor_ok:
            select_range(state["item"], state["col"], item, col)
        else:
            select_cell(item, col)
        start_drag({"mode": "cells"})
        tree.after_idle(refresh)
        return "break"

    def on_motion(event: tk.Event):
        drag = state["drag"]
        if drag is None:
            return None
        state["pointer"] = (event.x, event.y)
        if drag["mode"] == "cells":
            update_cell_drag(event.x, event.y)
            return "break"
        if not drag["active"]:
            if abs(event.x - drag["x0"]) < 4 and abs(event.y - drag["y0"]) < 4:
                return "break"
            drag["active"] = True
            tree.configure(cursor="fleur")
        update_row_drag(drag, event.y)
        return "break"

    def on_release(event: tk.Event):
        drag = state["drag"]
        if drag is None:
            return None
        state["drag"] = None
        if drag["mode"] == "rows":
            hide_drop_line()
            tree.configure(cursor="")
            if drag["active"]:
                gap = drag.get("gap")
                if gap is not None:
                    move_rows(drag["moving"], gap)
            elif drag["collapse"] is not None and tree.exists(drag["collapse"]):
                select_full_rows([drag["collapse"]], drag["collapse"], drag["collapse"])
        return "break"

    def on_double_click(event: tk.Event):
        state["drag"] = None
        region = tree.identify_region(event.x, event.y)
        if region == "tree":
            return "break"
        if region != "cell":
            return None
        item = tree.identify_row(event.y)
        col = column_index_at(event.x)
        if not item or not (0 <= col <= last_col):
            return None
        if state["item"] != item or state["col"] != col:
            select_cell(item, col)
        begin_edit(item, col, open_list=True)
        return "break"

    # ── Клавиатура ────────────────────────────────────────────────────
    def on_arrow(d_row: int, d_col: int):
        def handler(event: tk.Event):
            if not has_active():
                activate_default()
                return "break"
            items = tree.get_children("")
            if not items:
                return "break"
            if event.state & _SHIFT_MASK:
                # Shift+стрелки — расширение диапазона от активной ячейки
                end_item, end_col = (
                    state["end"]
                    if state["end"] and tree.exists(state["end"][0])
                    else (state["item"], state["col"])
                )
                index = max(0, min(len(items) - 1, tree.index(end_item) + d_row))
                col = max(0, min(last_col, end_col + d_col))
                select_range(state["item"], state["col"], items[index], col)
                tree.see(items[index])
                ensure_column_visible(col)
                return "break"
            index = items.index(state["item"]) if state["item"] in items else 0
            index = max(0, min(len(items) - 1, index + d_row))
            col = max(0, min(last_col, state["col"] + d_col))
            activate(items[index], col)
            return "break"

        return handler

    def on_nav_key(_event: tk.Event):
        # Home/End/PgUp/PgDn двигает фокус стандартным образом — выделение подстраивается под него
        before = tree.focus()

        def later() -> None:
            now = tree.focus()
            if now and now != before and tree.exists(now):
                select_cell(now, state["col"])

        tree.after_idle(later)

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

    def target_rows() -> list[str]:
        rows = selected_rows()
        if not rows and has_active():
            rows = [state["item"]]
        return rows

    def copy_selection() -> None:
        if not activate_default():
            return
        rows = target_rows()
        if not rows:
            return
        c1, c2 = state["c1"], state["c2"]
        lines = [
            "\t".join(
                _format_clipboard_cell(str(tree.set(item, columns[c])))
                for c in range(c1, c2 + 1)
            )
            for item in rows
        ]
        tree.clipboard_clear()
        tree.clipboard_append("\n".join(lines))

    def paste_selection() -> None:
        try:
            clip = tree.clipboard_get()
        except tk.TclError:
            return
        data = _parse_clipboard_table(clip)
        if not data or not data[0]:
            return
        if not tree.get_children(""):
            tree.insert("", tk.END, values=[""] * len(columns))
        if not activate_default():
            return
        h, w = len(data), len(data[0])
        rows = target_rows()
        c1, c2 = state["c1"], state["c2"]
        sel_h, sel_w = len(rows), c2 - c1 + 1

        cells: list[tuple[str, int, str]] = []  # (строка, столбец, значение)
        if h == 1 and w == 1:
            # одна ячейка (или одно значение) — заполняет всю выделенную область
            cells = [(item, c, data[0][0]) for item in rows for c in range(c1, c2 + 1)]
            area_rows, area_c2 = rows, c2
        elif sel_h % h == 0 and sel_w % w == 0 and (sel_h > h or sel_w > w):
            # область кратна размеру скопированного — размножаем
            for ri, item in enumerate(rows):
                for ci, c in enumerate(range(c1, c2 + 1)):
                    cells.append((item, c, data[ri % h][ci % w]))
            area_rows, area_c2 = rows, c2
        else:
            # вставка от левой верхней ячейки выделенной области; недостающие строки добавляются
            items = list(tree.get_children(""))
            start = items.index(rows[0]) if rows and rows[0] in items else 0
            while len(items) < start + h:
                items.append(tree.insert("", tk.END, values=[""] * len(columns)))
            area_rows = items[start : start + h]
            area_c2 = min(
                last_col, c1 + w - 1
            )  # лишние столбцы за пределами таблицы отбрасываются
            for ri, item in enumerate(area_rows):
                for ci in range(area_c2 - c1 + 1):
                    cells.append((item, c1 + ci, data[ri][ci]))

        for item, c, value in cells:
            tree.set(item, columns[c], value)
        renumber()
        if area_rows:
            apply_selection(
                list(area_rows),
                (area_rows[0], c1),
                (area_rows[-1], area_c2),
                c1,
                area_c2,
            )
            tree.see(area_rows[-1])
            tree.see(area_rows[0])

    def paste_with_undo() -> None:
        with _undo_group(tree):
            paste_selection()

    def undo_last() -> None:
        if not tree.undo():
            return
        rows = [item for item in tree.get_children("") if item in state["rows"]]
        state["rows"] = set(rows)
        if state["item"] is not None and not tree.exists(state["item"]):
            state["item"] = None
        tree.selection_set(rows)
        refresh()

    def clear_selection() -> None:
        if not activate_default():
            return
        c1, c2 = state["c1"], state["c2"]
        with _undo_group(tree):
            for item in target_rows():
                for c in range(c1, c2 + 1):
                    tree.set(item, columns[c], "")

    def on_ctrl_key(event: tk.Event):
        if _is_copy_shortcut(event):
            copy_selection()
            return "break"
        if _is_paste_shortcut(event):
            paste_with_undo()
            return "break"
        if _is_undo_shortcut(event):
            undo_last()
            return "break"
        # Ctrl+Alt (AltGr) может давать печатные символы — обрабатываем как обычный ввод
        return on_key_press(event)

    def close_on_layout_change(_event: tk.Event | None = None) -> None:
        close_editor(True)

    tree.bind("<Button-1>", on_press, add="+")
    tree.bind("<B1-Motion>", on_motion, add="+")
    tree.bind("<ButtonRelease-1>", on_release, add="+")
    tree.bind("<Double-1>", on_double_click, add="+")
    tree.bind("<Up>", on_arrow(-1, 0))
    tree.bind("<Down>", on_arrow(1, 0))
    tree.bind("<Left>", on_arrow(0, -1))
    tree.bind("<Right>", on_arrow(0, 1))
    for key in ("<Home>", "<End>", "<Prior>", "<Next>"):
        tree.bind(key, on_nav_key, add="+")
    tree.bind("<F2>", on_f2)
    tree.bind("<KeyPress>", on_key_press, add="+")
    tree.bind("<Control-KeyPress>", on_ctrl_key, add="+")
    # Delete очищает текст в выделенных ячейках; строки удаляются только кнопкой «Удалить выбранное»
    tree.bind("<Delete>", lambda _e: (clear_selection(), "break")[1])
    tree.bind("<KP_Delete>", lambda _e: (clear_selection(), "break")[1])
    tree.bind("<MouseWheel>", close_on_layout_change, add="+")
    tree.bind("<Button-4>", close_on_layout_change, add="+")
    tree.bind("<Button-5>", close_on_layout_change, add="+")
    tree.bind("<Configure>", close_on_layout_change, add="+")

    tree.activate_cell = activate  # type: ignore[attr-defined]
    tree.commit_edit = lambda: close_editor(True, refocus=False)  # type: ignore[attr-defined]


def _add_empty_treeview_row(tree: ttk.Treeview) -> None:
    with _undo_group(tree):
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
                    tree.event_generate(
                        sequence,
                        x=line.winfo_x() + event.x,
                        y=line.winfo_y() + event.y,
                        state=event.state,
                    )
                except tk.TclError:
                    pass
                return "break"

            return handler

        for seq in ("<Button-1>", "<Double-Button-1>", "<ButtonRelease-1>"):
            line.bind(seq, forward(seq))
        return line

    def heading_height() -> int:
        for y in range(120):
            if tree.identify_region(6, y) not in ("heading", "separator"):
                return y
        return 24

    def place_lines(
        pool: list[tk.Frame], coords: list[tuple[int, int, int, int]]
    ) -> None:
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
            _box = tree.bbox(
                _items[min(len(_items) - 1, round(tree.yview()[0] * len(_items)))]
            )
            if _box:
                top = _box[1]
        columns = tree["columns"]
        lead = _treeview_lead_width(tree)
        widths = ([lead] if lead else []) + [
            int(tree.column(col, "width")) for col in columns
        ]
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
        first_box = (
            tree.bbox(items[min(len(items) - 1, round(tree.yview()[0] * len(items)))])
            if items
            else None
        )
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
                tree.winfo_width(),
                tree.winfo_height(),
                len(tree.get_children("")),
                tree.yview(),
                tree.xview(),
                tuple(int(tree.column(col, "width")) for col in tree["columns"]),
                _treeview_lead_width(tree),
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
    Создает раздел 'РДО' с тёмной стилизацией таблицы, перетаскиванием строк
    и кнопкой «Удалить выбранное» для удаления строк.
    columns — кортеж (идентификатор, заголовок, ширина, выравнивание).
    view_choices — готовые значения выпадающего списка для столбца «view» («Вид»);
    при этом в ячейку можно ввести и собственный текст.
    Таблица работает как Excel: выделение диапазона ячеек, Ctrl+C / Ctrl+V (в т.ч. из/в Excel),
    Delete очищает текст в ячейках; ячейки редактируются двойным кликом, F2 или вводом текста
    (Enter — завершить). Строки выделяются и перетаскиваются за столбец «№». Клик по заголовку
    сортирует столбец, ширина столбцов меняется перетаскиванием границы заголовка.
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
        text="Ячейки выделяются мышью или Shift+стрелками (диапазон). Номер строки («№») выделяет строку "
        "(Shift/Ctrl — несколько); выделенные строки перетаскиваются мышью за «№». "
        "Ctrl+C / Ctrl+V (в т.ч. из Excel) — копировать / вставить область. "
        "Delete — очистить текст в выделенных ячейках; строки удаляет кнопка «Удалить выбранное». "
        "Двойной клик, F2 или ввод текста — редактировать, Enter — завершить. Клик по заголовку — сортировка. "
        "Ctrl+Z (Ctrl+Я) — отменить действие.",
        font=UI["font_footer"],
        bg=UI["bg_main"],
        fg=UI["muted"],
        wraplength=760,
        justify=tk.LEFT,
    ).pack(side=tk.LEFT, padx=(10, 0))

    # Стилизация Treeview под светлую тему
    style = ttk.Style()
    style.theme_use("default")

    style.configure(
        "DZO.Treeview",
        background=UI["card"],
        foreground=UI["text"],
        fieldbackground=UI["card"],
        borderwidth=0,
        font=("Segoe UI", 9),
        rowheight=_centered_row_height(("Segoe UI", 9)),
        indent=0,  # строки плоские (без вложенности) — номера в столбце «№» без отступа
    )
    # Без индикатора раскрытия (вложенных строк в таблице нет) — номер в столбце «№» стоит по центру
    style.layout(
        "DZO.Treeview.Item",
        [
            (
                "Treeitem.padding",
                {
                    "sticky": "nswe",
                    "children": [
                        ("Treeitem.text", {"sticky": ""}),
                    ],
                },
            ),
        ],
    )
    style.map(
        "DZO.Treeview",
        background=[("selected", UI["sel"])],
        foreground=[("selected", UI["text"])],
    )
    style.configure(
        "DZO.Treeview.Heading",
        background=UI["head"],
        foreground=UI["text"],
        relief="flat",  # у темы default рамка заголовка не красится — плоский вид без чёрных линий
        borderwidth=0,
        font=("Segoe UI", 9, "bold"),
    )
    style.map("DZO.Treeview.Heading", background=[("active", UI["card_hover"])])
    style.configure(
        "RDO.TCombobox",
        fieldbackground=UI["card"],
        background=UI["card_hover"],
        foreground=UI["text"],
        arrowcolor=UI["text"],
        insertcolor=UI["text"],
        bordercolor=UI["accent_primary"],
        selectbackground=UI["accent_primary"],
        selectforeground="#ffffff",
    )
    style.map(
        "RDO.TCombobox",
        fieldbackground=[("readonly", UI["card"])],
        foreground=[("readonly", UI["text"])],
    )
    # Цвета выпадающего списка Combobox (он создаётся самим Tk)
    parent_frame.option_add("*TCombobox*Listbox.background", UI["card"])
    parent_frame.option_add("*TCombobox*Listbox.foreground", UI["text"])
    parent_frame.option_add("*TCombobox*Listbox.selectBackground", UI["accent_primary"])
    parent_frame.option_add("*TCombobox*Listbox.selectForeground", "#ffffff")
    parent_frame.option_add("*TCombobox*Listbox.font", ("Segoe UI", 9))
    style.configure(
        "Dark.Horizontal.TScrollbar",
        troughcolor=UI["card"],
        background=UI["border"],
        bordercolor=UI["card"],
        arrowcolor=UI["text"],
        lightcolor=UI["border"],
        darkcolor=UI["border"],
    )
    style.configure(
        "Dark.Vertical.TScrollbar",
        troughcolor=UI["card"],
        background=UI["border"],
        bordercolor=UI["card"],
        arrowcolor=UI["text"],
        lightcolor=UI["border"],
        darkcolor=UI["border"],
    )

    # Скруглённая рамка таблицы: сама таблица и полосы прокрутки лежат внутри table_frame (= rounded.body)
    rounded = RoundedFrame(
        section,
        fill=UI["card"],
        border=UI["border"],
        surround=UI["bg_main"],
        radius=18,
        inset=6,
    )
    rounded.pack(fill=tk.BOTH, expand=True)
    table_frame = rounded.body

    column_ids = tuple(col_id for col_id, _title, _width, _anchor in columns)

    # Включаем selectmode="extended" для выделения нескольких строк
    tree = ttk.Treeview(
        table_frame,
        columns=column_ids,
        show="tree headings",
        selectmode="extended",
        style="DZO.Treeview",
        height=5,
    )

    # Столбец «№» (#0) — номера строк: за него строки выделяются целиком и перетаскиваются
    tree.heading("#0", text="№")
    tree.column("#0", width=48, minwidth=48, stretch=False, anchor="center")

    headings: dict[str, str] = {}
    for col_id, title, width, anchor in columns:
        tree.heading(col_id, text=title)
        # «Наименование файла» растягивается вместе с окном (и сжимается до
        # minwidth), остальные столбцы сохраняют заданную ширину.
        is_filename = col_id == "filename"
        # Текст во всех ячейках выровнен по центру (по горизонтали); по вертикали
        # Treeview центрирует текст в строке сам (rowheight задан в стиле).
        tree.column(
            col_id,
            width=width,
            minwidth=160 if is_filename else 40,
            anchor="center",
            stretch=is_filename,
        )
        headings[col_id] = title

    scrollbar = ttk.Scrollbar(
        table_frame,
        orient=tk.VERTICAL,
        style="Dark.Vertical.TScrollbar",
        command=tree.yview,
    )
    x_scrollbar = ttk.Scrollbar(
        table_frame,
        orient=tk.HORIZONTAL,
        style="Dark.Horizontal.TScrollbar",
        command=tree.xview,
    )
    tree.configure(yscrollcommand=scrollbar.set, xscrollcommand=x_scrollbar.set)

    x_scrollbar.pack(side=tk.BOTTOM, fill=tk.X)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=2, pady=2)

    # Сортировка, нумерация строк, выделение/копирование/вставка ячеек и перетаскивание строк
    # (клавиша Delete очищает текст в ячейках, строки удаляются только кнопкой «Удалить выбранное»)
    _install_undo_history(tree)
    _bind_treeview_sorting(tree, headings)
    _install_row_numbers(tree)
    combo_values = (
        {"view": tuple(view_choices)} if view_choices and "view" in column_ids else {}
    )
    _bind_treeview_cell_editing(tree, combo_values)
    _install_treeview_grid(tree, UI["border"])

    # Нижняя панель с кнопкой удаления
    action_row = tk.Frame(section, bg=UI["bg_main"])
    action_row.pack(fill=tk.X, pady=(4, 0))

    del_btn = RoundedButton(
        action_row,
        text="Удалить выбранное",
        command=lambda: _delete_selected_treeview_items(tree),
        bg=UI["danger"],
        fg=UI["on_accent"],
        hover_bg=UI["danger_hover"],
        font=("Segoe UI", 8, "bold"),
        radius=14,
        padx=14,
        pady=6,
    )
    del_btn.pack(side=tk.LEFT)

    add_btn = RoundedButton(
        action_row,
        text="Добавить строку",
        command=lambda: _add_empty_treeview_row(tree),
        bg=UI["accent_primary"],
        fg=UI["on_accent"],
        hover_bg=UI["accent_hover"],
        font=("Segoe UI", 8, "bold"),
        radius=14,
        padx=14,
        pady=6,
    )
    add_btn.pack(side=tk.LEFT, padx=(8, 0))

    return tree
