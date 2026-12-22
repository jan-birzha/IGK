# Изменения от 22.12.2026

Задача: добавить возможность сворачивать левую панель окна (логотип «Ростелеком» и кнопки перехода в разделы «Работа с одним пакетом», «Работа с массивом пакетов», «Работа с одним пакетом ДЗО»), чтобы правая часть (кнопки «Вставка ИГК в файлы», «Выбор папки для РДО», таблица раздела «РДО», «Перенести список в РДО (Excel)» и остальные элементы текущего раздела) растягивалась на освободившееся место.

Кнопка-переключатель со стрелкой располагается в правом верхнем углу левой панели рядом с логотипом: в развёрнутом состоянии стрелка «◀», в свёрнутом — «▶». Работает как в полноэкранном, так и в обычном режиме окна.

Все изменения — только в файле `ui/app.py`. Файлы `ui/widgets.py` и `config.py` менять не нужно: `RoundedButton` уже поддерживает `config(text=...)` и `place()`.

---

## Изменение 1. Сворачиваемая левая панель в `_build_ui`

**Путь к файлу:** `ui/app.py`

**Конкретное место:** метод `IGKNameApp._build_ui`, строки 106–134 — блок от `# Sidebar` до `footer_lbl.pack(side=tk.BOTTOM, pady=20)` (включительно). Строку `# Main Content` (строка 136) и всё ниже не трогать.

**Что сделать:** заменить указанный блок на новый. Содержимое меню (логотип, кнопки разделов, футер) переносится в отдельный контейнер `self._sidebar_body`, который будет скрываться при сворачивании; в правом верхнем углу панели добавляется кнопка-переключатель `self._sidebar_toggle_btn`.

### Что удалить (было)

```python
        # Sidebar
        sidebar = tk.Frame(self.root, bg=UI["bg_sidebar"], width=240)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)
        sidebar.pack_propagate(False)

        logo_frame = tk.Frame(sidebar, bg=UI["bg_sidebar"])
        logo_frame.pack(pady=(32, 24))

        # Логотип вместо значка ⚡ (в нём уже есть надпись «Ростелеком», поэтому отдельный текст убран).
        # Ссылка на PhotoImage хранится в self — иначе Tk удалит картинку сборщиком мусора.
        self._logo_image = tk.PhotoImage(data=LOGO_PNG_BASE64)
        logo_icon = tk.Label(
            logo_frame, image=self._logo_image, bg=UI["bg_sidebar"], bd=0
        )
        logo_icon.pack()

        self.menu_buttons = []
        self._create_sidebar_btn(sidebar, "Работа с одним пакетом", 0, pady=(10, 4))
        self._create_sidebar_btn(sidebar, "Работа с массивом пакетов", 1, pady=4)
        self._create_sidebar_btn(sidebar, "Работа с одним пакетом ДЗО", 2, pady=4)

        footer_lbl = tk.Label(
            sidebar,
            text="Версия 5.1 (Light UI)",
            font=UI["font_footer"],
            bg=UI["bg_sidebar"],
            fg=UI["muted"],
        )
        footer_lbl.pack(side=tk.BOTTOM, pady=20)
```

### Что добавить (стало)

```python
        # Sidebar
        self._sidebar_width = 240
        self._sidebar_collapsed_width = 52
        self._sidebar_collapsed = False

        self.sidebar = tk.Frame(self.root, bg=UI["bg_sidebar"], width=self._sidebar_width)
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
        self._create_sidebar_btn(self._sidebar_body, "Работа с одним пакетом", 0, pady=(10, 4))
        self._create_sidebar_btn(self._sidebar_body, "Работа с массивом пакетов", 1, pady=4)
        self._create_sidebar_btn(self._sidebar_body, "Работа с одним пакетом ДЗО", 2, pady=4)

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
```

**Назначение:** логотип, кнопки разделов и футер выносятся в контейнер `self._sidebar_body`, который при сворачивании скрывается (`pack_forget`) — панель при этом остаётся узкой полосой (52 px), в которой видна только кнопка-переключатель. Кнопка `self._sidebar_toggle_btn` размещается в правом верхнем углу панели (`relx=1.0`, `anchor="ne"`, отступы `x=-10`, `y=12`) рядом с логотипом (140×125 px, отступ сверху 32 px, справа от логотипа остаётся 50 px — кнопка шириной ~30 px не перекрывает его).

---

## Изменение 2. Метод `_toggle_sidebar`

**Путь к файлу:** `ui/app.py`

**Конкретное место:** добавить новый метод после метода `_create_sidebar_btn` (после строки 174) и перед методом `_show_page` (строка 176).

**Что сделать:** добавить метод целиком (существующий код не удалять и не менять).

### Что добавить

```python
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
```

**Назначение:** переключает состояние панели по нажатию кнопки. При сворачивании содержимое панели скрывается, ширина панели уменьшается до `self._sidebar_collapsed_width` (52 px), стрелка меняется на «▶». При разворачивании содержимое возвращается, ширина — `self._sidebar_width` (240 px), стрелка — «◀». Правая часть (`self.main_content`, упакована с `fill=tk.BOTH, expand=True`) автоматически растягивается/сжимается под оставшееся место, поэтому изменение работает и в полноэкранном режиме, и в обычном окне, и при изменении его размера.

---

## Примечание

- Если символы «◀» / «▶» не отображаются в шрифте Segoe UI на конкретной машине, заменить их в обоих местах (в `_build_ui` и в `_toggle_sidebar`) на «‹» / «›» или «❮» / «❯».
- Внешний вид кнопки (цвет, размер, скругление) настраивается параметрами `bg`, `fg`, `hover_bg`, `hover_fg`, `padx`, `pady`, `radius` в одном месте — при создании `self._sidebar_toggle_btn`.
- Ширина свёрнутой панели при необходимости меняется в `self._sidebar_collapsed_width` (52 px достаточно для кнопки ~30 px с отступами).

---

## Проверка после внесения изменений

1. Запустить приложение: `python main.py` (если в `utils.py:1` ещё стоит опечатка `qfrom` — предварительно исправить её на `from`).
2. Убедиться, что в правом верхнем углу левой панели, рядом с логотипом «Ростелеком», находится кнопка «◀».
3. Нажать «◀»: панель сужается до узкой полосы, логотип, кнопки разделов и футер скрываются, стрелка меняется на «▶», правая часть (карточки «Вставка ИГК в файлы», «Выбор папки для РДО», таблица «РДО», кнопка «Перенести список в РДО (Excel)» и др.) занимает освободившееся место.
4. Нажать «▶»: панель возвращается к ширине 240 px, меню и логотип на месте.
5. Повторить проверку во всех трёх разделах («Работа с одним пакетом», «Работа с массивом пакетов», «Работа с одним пакетом ДЗО»), в развёрнутом на весь экран окне и в обычном размере окна, а также при изменении размера окна.
