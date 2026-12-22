from __future__ import annotations

import platform
import tkinter as tk
from collections.abc import Callable
from tkinter import ttk

from config import UI, VIEW_CHOICES
from excel_module import (
    run_convert_excel_to_xml,
    run_delete_unlisted_pdfs,
    run_dzo_insert_to_rdo,
    run_dzo_select_folder_and_process,
    run_insert_to_rdo,
    run_name_array,
    run_name_pick_folder_and_list,
    run_podryad_select_folder_and_list,
)
from igk_module import run_igk, run_igk_array, run_rename_files_cleanup
from ui.logo_data import LOGO_PNG_BASE64
from ui.widgets import ModernNeonCardButton, RoundedButton, build_dzo_rdo_table_section
from utils import install_global_paste_support

# Столбцы раздела «РДО» с видом документа (общие для «Работа с одним пакетом» и ДЗО «Подряд/Соб. расходы/Прибыль»)
RDO_COLUMNS_WITH_VIEW = (
    ("view", "Вид", 120, "w"),
    ("col_b", "Номер", 90, "center"),
    ("col_a", "Дата", 90, "center"),
    ("col_d", "Сумма", 100, "e"),
    ("col_m", "Сумма к оплате", 110, "e"),
    ("filename", "Наименование файла", 320, "w"),
)


class IGKNameApp:
    def __init__(self) -> None:
        self.root = tk.Tk()
        self.root.title("ДОСПГФ")
        self.root.resizable(True, True)
        self.root.minsize(1000, 780)
        self.root.configure(bg=UI["bg_main"])

        if platform.system() == "Windows":
            try:
                import ctypes

                hwnd = ctypes.windll.user32.GetParent(self.root.winfo_id())
                ctypes.windll.dwmapi.DwmSetWindowAttribute(
                    hwnd, 20, ctypes.byref(ctypes.c_int(0)), 4
                )
            except Exception:
                pass

        # Ctrl+V / Ctrl+М во всех полях ввода, включая всплывающие окна
        install_global_paste_support(self.root)

        self._setup_styles()
        self._build_ui()
        self._center_window()
        self._maximize_window()

    def _setup_styles(self) -> None:
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(".", background=UI["bg_main"], foreground=UI["text"])
        style.configure("TFrame", background=UI["bg_main"])
        style.configure(
            "Vertical.TScrollbar",
            background=UI["bg_main"],
            troughcolor=UI["card"],
            arrowcolor=UI["muted"],
        )

    def _center_window(self) -> None:
        self.root.update_idletasks()
        sw = self.root.winfo_screenwidth()
        sh = self.root.winfo_screenheight()
        # Начальный размер; окно можно менять и разворачивать на весь экран
        w, h = min(1200, sw - 40), min(850, sh - 80)
        x = max(0, (sw - w) // 2)
        y = max(0, (sh - h) // 2)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def _maximize_window(self) -> None:
        """Окно разворачивается на весь экран (Windows — 'zoomed', Linux — '-zoomed')."""
        try:
            self.root.state("zoomed")
        except tk.TclError:
            try:
                self.root.attributes("-zoomed", True)
            except tk.TclError:
                pass

    def _is_maximized(self) -> bool:
        try:
            if self.root.state() == "zoomed":
                return True
        except tk.TclError:
            pass
        try:
            return bool(self.root.attributes("-zoomed"))
        except tk.TclError:
            return False

    def _build_ui(self) -> None:
        # Sidebar
        self._sidebar_width = 240
        self._sidebar_collapsed_width = 52
        self._sidebar_collapsed = False

        self.sidebar = tk.Frame(
            self.root, bg=UI["bg_sidebar"], width=self._sidebar_width
        )
        self.sidebar.pack(side=tk.LEFT, fill=tk.Y)
        self.sidebar.pack_propagate(False)

        # Всё содержимое меню (кроме кнопки сворачивания) — в отдельном контейнере,
        # чтобы сворачивать/разворачивать панель одним pack_forget()/pack().
        self._sidebar_body = tk.Frame(self.sidebar, bg=UI["bg_sidebar"])
        self._sidebar_body.pack(fill=tk.BOTH, expand=True)

        logo_frame = tk.Frame(self._sidebar_body, bg=UI["bg_sidebar"])
        logo_frame.pack(pady=(32, 24))

        # Логотип вместо значка ⚡ (в нём уже есть надпись «Ростелеком», поэтому отдельный текст убран).
        # Ссылка на PhotoImage хранится в self — иначе Tk удалит картинку сборщиком мусора.
        self._logo_image = tk.PhotoImage(data=LOGO_PNG_BASE64)
        logo_icon = tk.Label(
            logo_frame, image=self._logo_image, bg=UI["bg_sidebar"], bd=0
        )
        logo_icon.pack()

        self.menu_buttons = []
        self._create_sidebar_btn(
            self._sidebar_body, "Работа с одним пакетом", 0, pady=(10, 4)
        )
        self._create_sidebar_btn(
            self._sidebar_body, "Работа с массивом пакетов", 1, pady=4
        )
        self._create_sidebar_btn(
            self._sidebar_body, "Работа с одним пакетом ДЗО", 2, pady=4
        )

        footer_lbl = tk.Label(
            self._sidebar_body,
            text="Версия 5.1 (Light UI)",
            font=UI["font_footer"],
            bg=UI["bg_sidebar"],
            fg=UI["muted"],
        )
        footer_lbl.pack(side=tk.BOTTOM, pady=20)

        # Кнопка сворачивания/разворачивания панели — в правом верхнем углу рядом с логотипом
        self._sidebar_toggle_btn = RoundedButton(
            self.sidebar,
            text="◀",
            command=self._toggle_sidebar,
            bg=UI["accent_primary"],
            fg=UI["on_accent"],
            hover_bg=UI["accent_hover"],
            hover_fg=UI["on_accent"],
            font=("Segoe UI", 10, "bold"),
            radius=10,
            padx=9,
            pady=5,
        )
        self._sidebar_toggle_btn.place(relx=1.0, x=-10, y=12, anchor="ne")

        # Main Content
        self.main_content = tk.Frame(self.root, bg=UI["bg_main"])
        self.main_content.pack(
            side=tk.LEFT, fill=tk.BOTH, expand=True, padx=24, pady=24
        )

        self.pages = []
        self.page_single = tk.Frame(self.main_content, bg=UI["bg_main"])
        self.page_array = tk.Frame(self.main_content, bg=UI["bg_main"])
        self.page_dzo = tk.Frame(self.main_content, bg=UI["bg_main"])

        self.pages.append(self.page_single)
        self.pages.append(self.page_array)
        self.pages.append(self.page_dzo)

        self._build_single_page(self.page_single)
        self._build_array_page(self.page_array)
        self._build_dzo_page(self.page_dzo)

        self._show_page(0)

    def _create_sidebar_btn(self, parent, text: str, index: int, **kwargs) -> None:
        btn = RoundedButton(
            parent,
            text=text,
            command=lambda: self._show_page(index),
            bg=UI["bg_sidebar"],
            fg=UI["muted"],
            hover_bg=UI["accent_soft"],
            hover_fg=UI["accent_primary"],
            font=("Segoe UI", 9, "bold"),
            radius=16,
            pady=12,
            margin_x=12,  # плашка активного пункта не доходит до краёв меню
            text_anchor="w",
            text_x=24,
        )
        btn.pack(fill=tk.X, **kwargs)
        self.menu_buttons.append(btn)

    def _toggle_sidebar(self) -> None:
        """Сворачивает/разворачивает левую панель с логотипом и меню разделов."""
        self._sidebar_collapsed = not self._sidebar_collapsed
        if self._sidebar_collapsed:
            self._sidebar_body.pack_forget()
            self.sidebar.configure(width=self._sidebar_collapsed_width)
            self._sidebar_toggle_btn.config(text="▶")
        else:
            self._sidebar_body.pack(fill=tk.BOTH, expand=True)
            self.sidebar.configure(width=self._sidebar_width)
            self._sidebar_toggle_btn.config(text="◀")

    def _show_page(self, index: int) -> None:
        for i, page in enumerate(self.pages):
            if i == index:
                page.pack(fill=tk.BOTH, expand=True)
                self.menu_buttons[i].config(
                    bg=UI["accent_soft"], fg=UI["accent_primary"]
                )
            else:
                page.pack_forget()
                self.menu_buttons[i].config(bg=UI["bg_sidebar"], fg=UI["muted"])

    def _build_header_section(
        self, parent: tk.Widget, title: str, subtitle: str
    ) -> None:
        header = tk.Frame(parent, bg=UI["bg_main"])
        header.pack(fill=tk.X, pady=(0, 10))
        tk.Label(
            header, text=title, font=UI["font_title"], bg=UI["bg_main"], fg=UI["text"]
        ).pack(anchor="w")
        tk.Label(
            header,
            text=subtitle,
            font=UI["font_subtitle"],
            bg=UI["bg_main"],
            fg=UI["muted"],
        ).pack(anchor="w", pady=(2, 0))

    def _build_single_page(self, parent: tk.Widget) -> None:
        self._build_header_section(
            parent, "Формирование ПУД (ДОСПГФ)", "Выберите инструмент для запуска"
        )

        cards_frame = tk.Frame(parent, bg=UI["bg_main"])
        cards_frame.pack(fill=tk.X, pady=(8, 2))

        ModernNeonCardButton(
            cards_frame,
            text="Вставка ИГК в файлы",
            subtitle="Добавить номер ИГК в PDF, JPEG, PNG, GIF, TIFF",
            icon="📄",
            command=lambda: self._launch(lambda p: run_igk(p, rename_files=False)),
        ).pack(fill=tk.X, pady=(0, 6))

        ModernNeonCardButton(
            cards_frame,
            text="Выбор папки для РДО",
            subtitle="Загрузить список всех файлов из директории в таблицу ниже",
            icon="📁",
            command=lambda: self._launch(
                lambda p: run_name_pick_folder_and_list(p, self.filename_tree)
            ),
        ).pack(fill=tk.X, pady=(0, 6))

        # Нижняя кнопка закрепляется у нижнего края ДО таблицы, чтобы не выходить за пределы окна
        insert_frame = tk.Frame(parent, bg=UI["bg_main"])
        insert_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(4, 0))

        # Раздел «РДО» — такой же, как во вкладке «Подряд/Соб. расходы/Прибыль»
        self.filename_tree = build_dzo_rdo_table_section(
            parent, RDO_COLUMNS_WITH_VIEW, view_choices=VIEW_CHOICES
        )

        ModernNeonCardButton(
            insert_frame,
            text="Перенести список в РДО (Excel)",
            subtitle="Экспортировать отсортированный список файлов в целевой шаблон",
            icon="📊",
            command=lambda: self._launch(
                lambda p: run_insert_to_rdo(p, self.filename_tree)
            ),
        ).pack(fill=tk.X)

    def _build_array_page(self, parent: tk.Widget) -> None:
        self._build_header_section(
            parent, "Пакетная обработка", "Автоматическая работа с массивами директорий"
        )

        cards_frame = tk.Frame(parent, bg=UI["bg_main"])
        cards_frame.pack(fill=tk.X, pady=(8, 4))

        ModernNeonCardButton(
            cards_frame,
            text="Пакетная вставка ИГК",
            subtitle="Массовая маркировка ПУД во всех папках и подпапках выбранного каталога",
            icon="🗂",
            command=lambda: self._launch(
                lambda p: run_igk_array(p, rename_files=False)
            ),
        ).pack(fill=tk.X, pady=(0, 8))

        ModernNeonCardButton(
            cards_frame,
            text="Автозаполнение массива РДО",
            subtitle="Обновление данных во всех Excel-шаблонах каталога",
            icon="🗃",
            command=lambda: self._launch(run_name_array),
        ).pack(fill=tk.X, pady=(0, 8))

    def _build_dzo_page(self, parent: tk.Widget) -> None:
        self._build_header_section(
            parent,
            "Работа с одним пакетом ДЗО",
            "Инструменты для обработки пакетов ДЗО",
        )

        # Вкладки раздела ДЗО: «Подряд/Соб. расходы/Прибыль» и «ФОТ»
        tabs_bar = tk.Frame(parent, bg=UI["bg_main"])
        tabs_bar.pack(fill=tk.X, pady=(0, 2))
        tk.Frame(parent, height=1, bg=UI["border"]).pack(fill=tk.X, pady=(0, 4))

        tabs_content = tk.Frame(parent, bg=UI["bg_main"])
        tabs_content.pack(fill=tk.BOTH, expand=True)

        self.dzo_tab_buttons: list[RoundedButton] = []
        self.dzo_tab_frames: list[tk.Frame] = []

        tab_podryad = tk.Frame(tabs_content, bg=UI["bg_main"])
        tab_fot = tk.Frame(tabs_content, bg=UI["bg_main"])
        for index, (title, frame) in enumerate(
            (("Подряд/Соб. расходы/Прибыль", tab_podryad), ("ФОТ", tab_fot))
        ):
            btn = RoundedButton(
                tabs_bar,
                text=title,
                command=lambda i=index: self._show_dzo_tab(i),
                bg=UI["bg_main"],
                fg=UI["muted"],
                hover_bg=UI["card_hover"],
                hover_fg=UI["text"],
                font=("Segoe UI", 9, "bold"),
                radius=14,
                padx=16,
                pady=6,
            )
            btn.pack(side=tk.LEFT, padx=(0, 4))
            self.dzo_tab_buttons.append(btn)
            self.dzo_tab_frames.append(frame)

        self._build_dzo_podryad_tab(tab_podryad)
        self._build_dzo_fot_tab(tab_fot)
        self._show_dzo_tab(0)

    def _show_dzo_tab(self, index: int) -> None:
        for i, frame in enumerate(self.dzo_tab_frames):
            if i == index:
                frame.pack(fill=tk.BOTH, expand=True)
                self.dzo_tab_buttons[i].config(
                    bg=UI["accent_soft"], fg=UI["accent_primary"]
                )
            else:
                frame.pack_forget()
                self.dzo_tab_buttons[i].config(bg=UI["bg_main"], fg=UI["muted"])

    def _build_dzo_bottom_cards(
        self,
        parent: tk.Widget,
        tree_getter: Callable[[], ttk.Treeview],
        with_view: bool,
    ) -> None:
        # Нижний блок кнопок закрепляем у нижнего края ДО таблицы, чтобы он
        # никогда не выходил за пределы окна (таблица занимает оставшееся место).
        bottom_cards = tk.Frame(parent, bg=UI["bg_main"])
        bottom_cards.pack(side=tk.BOTTOM, fill=tk.X, pady=(4, 0))

        # Кнопка 3: Перенести список в РДО (Excel)
        ModernNeonCardButton(
            bottom_cards,
            text="Перенести список в РДО (Excel)",
            subtitle="Экспортировать сопоставленные данные в Excel",
            icon="📊",
            command=lambda: self._launch(
                lambda p: run_dzo_insert_to_rdo(
                    p, tree_getter(), with_view=with_view, create_copy=True
                )
            ),
        ).pack(fill=tk.X, pady=(0, 4))

        # Кнопка 4: Конвертация excel в xml
        ModernNeonCardButton(
            bottom_cards,
            text="Конвертация excel в xml",
            subtitle="Преобразовать выбранный Excel файл в формат XML",
            icon="⚙",
            command=lambda: self._launch(
                lambda p: run_convert_excel_to_xml(p, with_view_codes=with_view)
            ),
        ).pack(fill=tk.X, pady=(0, 4))

        # Кнопка 5: Удаление файлов PDF
        ModernNeonCardButton(
            bottom_cards,
            text="Удаление файлов PDF",
            subtitle="Удалить PDF из папки, которых нет в списке Excel",
            icon="🗑",
            command=lambda: self._launch(run_delete_unlisted_pdfs),
        ).pack(fill=tk.X)

    def _build_dzo_fot_tab(self, parent: tk.Widget) -> None:
        top_cards = tk.Frame(parent, bg=UI["bg_main"])
        top_cards.pack(fill=tk.X, pady=(4, 2))

        # Кнопка 1: Вставка ИГК в файлы
        ModernNeonCardButton(
            top_cards,
            text="Вставка ИГК в файлы",
            subtitle="Добавить номер ИГК в выбранные файлы (PDF, JPEG, PNG и др.)",
            icon="📄",
            command=lambda: self._launch(run_igk),
        ).pack(fill=tk.X, pady=(0, 4))

        # Кнопка 2: Выбор папки для РДО
        ModernNeonCardButton(
            top_cards,
            text="Выбор папки для РДО",
            subtitle="Выбрать папку с файлами и Excel-файл",
            icon="📁",
            command=lambda: self._launch(
                lambda p: run_dzo_select_folder_and_process(p, self.dzo_tree)
            ),
        ).pack(fill=tk.X, pady=(0, 4))

        self._build_dzo_bottom_cards(parent, lambda: self.dzo_tree, with_view=False)

        # Раздел с названием "РДО" (Таблица)
        self.dzo_tree = build_dzo_rdo_table_section(
            parent,
            (
                ("col_b", "Номер", 90, "center"),
                ("col_a", "Дата", 90, "center"),
                ("col_d", "Сумма", 100, "e"),
                ("col_m", "Сумма к оплате", 110, "e"),
                ("filename", "Наименование файла", 320, "w"),
            ),
        )

    def _build_dzo_podryad_tab(self, parent: tk.Widget) -> None:
        top_cards = tk.Frame(parent, bg=UI["bg_main"])
        top_cards.pack(fill=tk.X, pady=(4, 2))

        first_row = tk.Frame(top_cards, bg=UI["bg_main"])
        first_row.pack(fill=tk.X, pady=(0, 4))
        first_row.columnconfigure((0, 1), weight=1, uniform="podryad_cards")

        # Кнопка 1: Вставка ИГК в файлы
        ModernNeonCardButton(
            first_row,
            text="Вставка ИГК в файлы",
            subtitle="Добавить ИГК в PDF, JPEG, PNG",
            icon="📄",
            command=lambda: self._launch(run_igk),
            width=300,
        ).grid(row=0, column=0, sticky="ew", padx=(0, 4))

        # Кнопка справа: Корректировка наименования файлов
        ModernNeonCardButton(
            first_row,
            text="Корректировка наименования файлов",
            subtitle="Заменить спецсимволы в именах файлов",
            icon="✏",
            command=lambda: self._launch(run_rename_files_cleanup),
            width=300,
            title_font=("Segoe UI", 9, "bold"),
        ).grid(row=0, column=1, sticky="ew")

        # Кнопка 2: Выбор папки для РДО (как во вкладке «Работа с одним пакетом»)
        ModernNeonCardButton(
            top_cards,
            text="Выбор папки для РДО",
            subtitle="Загрузить список всех файлов из директории в таблицу ниже",
            icon="📁",
            command=lambda: self._launch(
                lambda p: run_podryad_select_folder_and_list(p, self.podryad_tree)
            ),
        ).pack(fill=tk.X, pady=(0, 4))

        self._build_dzo_bottom_cards(parent, lambda: self.podryad_tree, with_view=True)

        # Раздел с названием "РДО" (Таблица)
        self.podryad_tree = build_dzo_rdo_table_section(
            parent, RDO_COLUMNS_WITH_VIEW, view_choices=VIEW_CHOICES
        )

    def _commit_table_edits(self) -> None:
        """Применяет незавершённый ввод в ячейке таблицы «РДО» (если ячейка ещё в режиме редактирования)."""
        for name in ("filename_tree", "podryad_tree", "dzo_tree"):
            tree = getattr(self, name, None)
            commit = getattr(tree, "commit_edit", None)
            if commit is not None:
                commit()

    def _launch(self, handler: Callable[[tk.Misc | None], None]) -> None:
        self._commit_table_edits()
        was_maximized = self._is_maximized()
        self.root.withdraw()
        try:
            handler(self.root)
        finally:
            self.root.deiconify()
            if was_maximized:
                self._maximize_window()
            self.root.lift()
            self.root.focus_force()

    def run(self) -> None:
        self.root.mainloop()
