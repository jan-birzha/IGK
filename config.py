# -*- coding: utf-8 -*-
from multiprocessing import cpu_count

# ── Настройки интерфейса (Деловой синий) ───────────────────
UI = {
    "bg_sidebar": "#0a1628",
    "bg_main": "#0f1f36",
    "card": "#152a47",
    "card_hover": "#1b3558",
    "accent_primary": "#2f81f7",
    "accent_hover": "#58a6ff",
    "text": "#eef4fb",
    "muted": "#8fa7c2",
    "border": "#24405f",
    "font_title": ("Segoe UI", 18, "bold"),
    "font_subtitle": ("Segoe UI", 9),
    "font_card_title": ("Segoe UI", 12, "bold"),
    "font_card_desc": ("Segoe UI", 9),
    "font_btn": ("Segoe UI", 10, "bold"),
    "font_footer": ("Segoe UI", 8),
    "font_section": ("Segoe UI", 11, "bold"),
}

# ── Константы ИГК ──────────────────────────────────────────────
SUPPORTED_EXTENSIONS = {".pdf", ".jpg", ".jpeg", ".png", ".tif", ".tiff", ".gif"}
PREFIX_IGK = "ИГК "
FONT_NAME = "Arial"
FONT_SIZE = 10
MARGIN_MM = 4.0
ENABLE_PROFILING = False
PARALLEL_WORKERS = max(1, cpu_count() - 1)
PARALLEL_MIN_FILES = 3

# ── Константы Excel ────────────────────────────────────────────
DATA_START_ROW = 15
HEADER_SEARCH_ROWS = (12, 13, 14)
DEFAULT_FILENAME_COL = 19
DEFAULT_TOTAL_COL = 11
XL_SHIFT_DOWN = -4121
XL_CALCULATION_MANUAL = -4135
XL_TEXT_FORMAT = "@"
R_COLUMN = 18
L_COLUMN = 12
MANUAL_ROW15_COLS = (2, 3, 5)
MANUAL_ROW15_FIELDS = (
    (2, "Дата ДД", "Введите дату формата ДД.ММ.ГГГГ"),
    (3, "Номер ДД", "Введите номер ГК"),
    (5, "ИГК", "Введите ИГК"),
)
L6_L7_FIELDS = (
    ("L6", "Номер лицевого счета", "Введите номер лицевого счета. Оставьте пустым, чтобы не менять."),
    ("L7", "Аналитический код раздела на лицевом счете",
     "Введите аналитический код раздела на лицевом счете. Оставьте пустым, чтобы не менять."),
)
EXCEL_EXTENSIONS = {".xlsx", ".xlsm", ".xls"}
RDO_HEADER_FIELDS = (
    ("RDO_NUM", "Номер РДО", "Введите номер РДО. Оставьте пустым, чтобы не менять."),
    ("RDO_DATE", "Дата РДО", "Введите дату формата ДД.ММ.ГГГГ. Оставьте пустым, чтобы не менять."),
    ("RDO_PARTICIPANT", "Наименование участника казначейского сопровождения",
     "Введите наименование участника. Оставьте пустым, чтобы не менять."),
)
RENAME_TO_SPACE_CHARS = "_)(!,«»№;$%:?*+"
RENAME_TO_DOT_CHARS = "-"

# ── Список видов документов для столбца «Вид» в разделе «РДО» ──
VIEW_CHOICES = (
    "Государственный контракт",
    "Выписка",
    "Соглашение",
    "Договор",
    "Заказ",
    "Дополнительное соглашение",
    "УПД",
    "Документ о приёмке",
    "Товарная накладная",
    "Акт",
    "Акт КС-2",
    "Акт КС-3",
    "Справка",
    "Справка КС-3",
    "Платежное поручение",
    "Письмо",
    "Информационное письмо",
)
