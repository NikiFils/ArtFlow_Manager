#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
ArtFlow Manager
===============

Массовая обработка папок и файлов по списку артикулов.

Возможности
-----------
• Сканирование папок по маскам и фильтрам
• Сравнение шаблонов (есть _pr, нет _01)
• Копирование, перемещение, удаление в корзину
• Переименование с заменой подстрок (все вхождения)
• Работа с папками и файлами внутри — отдельно или вместе
• Фильтр по списку артикулов (txt / csv / xlsx / docx)
• Многопоточная обработка файлов
• Откат последней операции по журналу
• Обновление даты файлов без переименования

Требования
----------
Python 3.8+ и tkinter (входит в стандартную сборку Python для Windows).

Обязательные библиотеки (все три обязательны — без них программа
не запускается):
    pip install send2trash openpyxl python-docx
    • send2trash  — удаление в Корзину (действия «Удалить»);
    • openpyxl    — чтение списков артикулов из .xlsx;
    • python-docx — чтение списков артикулов из .docx.

Список зависимостей — REQUIRED_PACKAGES (ниже). Его читает ArtFlow_launcher.pyw
и ставит недостающее сам. При запуске программа сверяет список с системой и,
если чего-то нет, показывает КРАСНОЕ окно со списком пакетов и кнопкой «ОК»,
после которой завершается с кодом 1 (вместо голого ImportError).

Запуск
------
    python ArtFlow_Manager.py

Репозиторий
-----------
https://github.com/NikiFils/ArtFlow_Manager

Лицензия
--------
MIT License. См. файл LICENSE.
"""

__version__ = "1.0.0"
__author__ = "NikiFils"
__license__ = "MIT"

import os
import sys
import json
import shutil
import threading
import queue
import datetime
import fnmatch
import re
import csv
import time
import importlib.util
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from concurrent.futures import ThreadPoolExecutor, as_completed

# ============================================================
#  БИБЛИОТЕКИ (graceful degradation)
#  В REQUIRED_PACKAGES все три помечены обязательными: если хоть
#  одной нет, ensure_dependencies() покажет красное окно и программа
#  завершится (код 1). Флаги HAS_* ниже — страховка (импорт модуля
#  без проверки) и описание того, что именно отключится:
#    • без send2trash  — действия «Удалить» ЗАБЛОКИРОВАНЫ;
#    • без openpyxl / python-docx — нет чтения списков .xlsx / .docx.
# ============================================================
HAS_SEND2TRASH = False
HAS_OPENPYXL = False
HAS_DOCX = False

try:
    from send2trash import send2trash
    HAS_SEND2TRASH = True
except ImportError:
    HAS_SEND2TRASH = False

try:
    from openpyxl import load_workbook
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    from docx import Document
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

# Pillow — ТОЛЬКО для «изменять размер изображений (PNG/JPG)» в редакторе.
# Библиотека НЕ обязательна: в REQUIRED_PACKAGES она есть, но с флагом
# обязательности False — без неё программа запускается (оранжевое окно
# «неполный набор библиотек», без выхода), ресайз просто пропускается
# (файлы копируются как есть) с предупреждением. Лончер её поставит сам.
HAS_PIL = False
try:
    from PIL import Image as PILImage
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

# Старые имена флагов — оставлены для совместимости
HAS_TRASH = HAS_SEND2TRASH
HAS_XLSX = HAS_OPENPYXL

# Текст предупреждения о невозможности безопасного удаления
DELETE_UNAVAILABLE_MSG = (
    "Безопасное удаление в Корзину недоступно (нет send2trash).\n"
    "Установите библиотеку или отключите удаление.\n\n"
    "Установка:  pip install send2trash"
)

XLSX_UNAVAILABLE_MSG = (
    "Для чтения .xlsx требуется библиотека openpyxl.\n\n"
    "Установка:  pip install openpyxl"
)

DOCX_UNAVAILABLE_MSG = (
    "Для чтения .docx требуется библиотека python-docx.\n\n"
    "Установка:  pip install python-docx"
)

# (имя библиотеки, доступна ли) — для диагностики при старте
OPTIONAL_LIBS = (
    ("send2trash", HAS_SEND2TRASH),
    ("openpyxl", HAS_OPENPYXL),
    ("python-docx", HAS_DOCX),
)


def libraries_report():
    """Список строк вида «send2trash: OK» / «openpyxl: НЕТ»."""
    return [f"{name}: {'OK' if ok else 'НЕТ'}" for name, ok in OPTIONAL_LIBS]


def libraries_status_text():
    """Одна строка со статусом всех библиотек."""
    return " · ".join(libraries_report())


def log_libraries_report():
    """Печатает состояние библиотек в консоль.

    В собранном .exe (console=False) stdout отсутствует —
    print тогда просто ничего не делает, программа не падает.
    """
    lines = []
    lines.append("=" * 55)
    lines.append("ArtFlow Manager v" + __version__)
    lines.append("Библиотеки (все обязательны):")
    for name, ok in OPTIONAL_LIBS:
        lines.append(f"  {name}: {'OK' if ok else 'НЕТ'}")
    if not HAS_SEND2TRASH:
        lines.append("  ! send2trash не найден: действия «Удалить» заблокированы.")
    if not HAS_OPENPYXL:
        lines.append("  ! openpyxl не найден: чтение .xlsx недоступно.")
    if not HAS_DOCX:
        lines.append("  ! python-docx не найден: чтение .docx недоступно.")
    lines.append("=" * 55)
    try:
        print("\n".join(lines))
    except Exception:
        pass


# ============================================================
#  СПИСОК ЗАВИСИМОСТЕЙ (его читает ArtFlow_launcher.pyw)
#  Формат: (имя для import, имя пакета для pip, описание, обязательность)
#
#  Лончер разбирает этот список через ast.literal_eval, поэтому новую
#  библиотеку достаточно добавить сюда — лончер подхватит её сам.
#  Обязательность = True: без библиотеки программа НЕ запускается —
#  красное окно «не хватает библиотек» и выход с кодом 1 после «ОК».
#  Обязательность = False (Pillow): оранжевое окно «неполный набор
#  библиотек», программа запускается, часть функций отключена.
# ============================================================
REQUIRED_PACKAGES = [
    ("send2trash", "send2trash", "Удаление в Корзину", True),
    ("openpyxl", "openpyxl", "Excel (.xlsx)", True),
    ("docx", "python-docx", "Word (.docx)", True),
    # Pillow — НЕобязательная (False): без неё программа запускается и работает
    # как раньше, недоступно только «Изменять размер изображений (PNG/JPG)».
    ("PIL", "Pillow", "Изменение размера изображений (PNG/JPG)", False),
]

# Имена лончера — показываются в окне, если библиотек не хватает.
LAUNCHER_NAME = "ArtFlow_launcher.pyw"
LAUNCHER_EXE_NAME = "ArtFlow_launcher.exe"
# Файл «эти пакеты поставить не удалось»: его пишет лончер, программа читает.
SKIP_INSTALL_NAME = ".artflow_skip_install.json"


def skip_install_file():
    """Полный путь к .artflow_skip_install.json (рядом с программой)."""
    return os.path.join(APPLICATION_PATH, SKIP_INSTALL_NAME)


def is_module_installed(import_name):
    """True, если модуль доступен текущему интерпретатору (без его импорта)."""
    try:
        return importlib.util.find_spec(import_name) is not None
    except Exception:
        return False


def install_skipped():
    """Пакеты, которые лончер уже пытался поставить и не смог.

    Файл .artflow_skip_install.json пишет ArtFlow_launcher.pyw, программа
    только читает его — чтобы не показывать окно про один и тот же пакет
    при каждом запуске.
    """
    try:
        with open(skip_install_file(), "r", encoding="utf-8") as f:
            data = json.load(f)
        return set(str(x) for x in data) if isinstance(data, list) else set()
    except Exception:
        return set()


def missing_packages():
    """Чего не хватает: [{'import_name','pip_name','description','critical'}]."""
    skipped = install_skipped()
    out = []
    for import_name, pip_name, description, critical in REQUIRED_PACKAGES:
        if pip_name in skipped:
            continue
        if is_module_installed(import_name):
            continue
        out.append({"import_name": import_name, "pip_name": pip_name,
                    "description": description, "critical": bool(critical)})
    return out


def missing_packages_text(miss):
    """Текстовый вид списка — для консоли и фолбэк-окна Windows."""
    critical = [p for p in miss if p["critical"]]
    optional = [p for p in miss if not p["critical"]]
    lines = []
    if critical:
        lines.append("Не хватает библиотек: "
                     + ", ".join(p["pip_name"] for p in critical))
    if optional:
        lines.append("Не установлены: "
                     + ", ".join(f'{p["pip_name"]} ({p["description"]})'
                                 for p in optional))
    lines.append("")
    lines.append(f"Запустите {LAUNCHER_NAME} — он установит недостающее,")
    lines.append("или поставьте вручную:  pip install "
                 + " ".join(p["pip_name"] for p in miss))
    return "\n".join(lines)


# ============================================================
#  КАСТОМНОЕ ОКНО «НЕ ХВАТАЕТ БИБЛИОТЕК»
#  Показывается ДО создания главного окна: вместо голого ImportError
#  (в .exe консоли нет вовсе) пользователь видит список пакетов и «ОК».
#  Рисуется на tk, а не через messagebox — чтобы список и подсказка
#  выглядели одинаково и в исходниках, и в собранном .exe.
# ============================================================
def build_missing_window(miss):
    """Собрать кастомное окно со списком недостающих пакетов (без mainloop).

    Возвращает словарь {"root", "ok_button", "title", "pip_names"}.
    Сборка отделена от показа: автотест проверяет состав окна,
    не запуская mainloop.
    """
    critical = [p for p in miss if p["critical"]]
    header_color = "#b91c1c" if critical else "#b45309"
    title = (f"{APP_NAME} — не хватает библиотек" if critical
             else f"{APP_NAME} — неполный набор библиотек")

    root = tk.Tk()
    root.title(title)
    root.resizable(False, False)
    root.configure(bg="#ffffff")
    try:
        root.attributes("-topmost", True)
        root.after(250, lambda: root.attributes("-topmost", False))
    except Exception:
        pass

    header = tk.Frame(root, bg=header_color)
    header.pack(fill="x")
    tk.Label(header, text="⚠", bg=header_color, fg="#ffffff",
             font=("Segoe UI", 20, "bold")).pack(side="left",
                                                 padx=(18, 10), pady=14)
    head_text = tk.Frame(header, bg=header_color)
    head_text.pack(side="left", fill="x", expand=True, pady=(12, 12))
    tk.Label(head_text,
             text=("Не хватает обязательных библиотек" if critical
                   else "Неполный набор библиотек"),
             bg=header_color, fg="#ffffff",
             font=("Segoe UI", 13, "bold"), anchor="w").pack(anchor="w")
    tk.Label(head_text,
             text=(f"Без них {APP_NAME} не запустится." if critical
                   else f"{APP_NAME} запустится, но часть функций "
                        f"будет недоступна."),
             bg=header_color, fg="#f3f4f6",
             font=("Segoe UI", 9), anchor="w").pack(anchor="w")

    body = tk.Frame(root, bg="#ffffff")
    body.pack(fill="both", expand=True, padx=18, pady=(14, 0))
    tk.Label(body, text="Нет в системе:", bg="#ffffff", fg="#111827",
             font=("Segoe UI", 10, "bold"), anchor="w").pack(fill="x")

    for item in miss:
        row = tk.Frame(body, bg="#f9fafb", highlightthickness=1,
                       highlightbackground="#e5e7eb")
        row.pack(fill="x", pady=(6, 0))
        tk.Label(row, text="•", bg="#f9fafb", fg=header_color,
                 font=("Segoe UI", 11, "bold")).pack(side="left", padx=(10, 4))
        tk.Label(row, text=item["pip_name"], bg="#f9fafb", fg="#111827",
                 font=("Segoe UI", 10, "bold")).pack(side="left", pady=8)
        tk.Label(row, text=item["description"], bg="#f9fafb", fg="#4b5563",
                 font=("Segoe UI", 9)).pack(side="left", padx=(8, 0), pady=8)
        tk.Label(row, text=("обязательный" if item["critical"]
                            else "необязательный"),
                 bg="#f9fafb",
                 fg=("#b91c1c" if item["critical"] else "#6b7280"),
                 font=("Segoe UI", 9, "bold")).pack(side="right",
                                                    padx=(8, 12), pady=8)

    tk.Frame(body, bg="#e5e7eb", height=1).pack(fill="x", pady=(14, 10))
    tk.Label(body, text="Установить одной командой:", bg="#ffffff",
             fg="#111827", font=("Segoe UI", 10, "bold"),
             anchor="w").pack(fill="x")
    tk.Label(body, text="pip install " + " ".join(p["pip_name"] for p in miss),
             bg="#111827", fg="#f9fafb", font=("Consolas", 9),
             anchor="w", padx=10, pady=6).pack(fill="x", pady=(4, 0))
    tk.Label(body,
             text=(f"или запустите {LAUNCHER_NAME} — он поставит всё сам "
                   f"(рядом с ней ищите {LAUNCHER_EXE_NAME})."),
             bg="#ffffff", fg="#4b5563", font=("Segoe UI", 9), anchor="w",
             justify="left", wraplength=520).pack(fill="x", pady=(6, 0))

    footer = tk.Frame(root, bg="#ffffff")
    footer.pack(fill="x", padx=18, pady=14)
    ok_button = tk.Button(footer, text="ОК", width=12,
                          font=("Segoe UI", 10, "bold"),
                          bg=header_color, fg="#ffffff",
                          activebackground=header_color,
                          activeforeground="#ffffff",
                          relief="flat", bd=0, cursor="hand2",
                          command=root.destroy)
    ok_button.pack(side="right")

    root.bind("<Return>", lambda e: root.destroy())
    root.bind("<Escape>", lambda e: root.destroy())
    root.protocol("WM_DELETE_WINDOW", root.destroy)

    root.update_idletasks()
    w = root.winfo_reqwidth()
    h = root.winfo_reqheight()
    x = max((root.winfo_screenwidth() - w) // 2, 0)
    y = max((root.winfo_screenheight() - h) // 3, 0)
    root.geometry(f"+{x}+{y}")
    try:
        root.grab_set()
        root.focus_force()
        ok_button.focus_set()
    except Exception:
        pass
    return {"root": root, "ok_button": ok_button, "title": title,
            "pip_names": [p["pip_name"] for p in miss]}


def show_missing_packages_window(miss):
    """Показать кастомное окно и дождаться «ОК».

    True — окно показано (пользователь его закрыл), False — tkinter
    не поднялся, нужен фолбэк на окно Windows API.
    """
    try:
        ui = build_missing_window(miss)
    except Exception:
        return False
    try:
        ui["root"].mainloop()
    except Exception:
        pass
    return True


def fallback_msgbox(text, title=None, error=False):
    """Окно сообщения средствами Windows API (если tkinter недоступен)."""
    try:
        import ctypes
        flags = (0x10 if error else 0x40) | 0x00010000
        ctypes.windll.user32.MessageBoxW(None, text, title or APP_NAME, flags)
        return True
    except Exception:
        return False


def ensure_dependencies():
    """Проверка библиотек при запуске программы.

    Чего-то не хватает — показываем кастомное КРАСНОЕ окно со списком и «ОК».
    Все библиотеки из REQUIRED_PACKAGES обязательны, поэтому после «ОК»
    программа завершается с кодом 1 (главное окно не открывается).
    """
    miss = missing_packages()
    if not miss:
        return
    critical = [p for p in miss if p["critical"]]
    text = missing_packages_text(miss)
    title = (f"{APP_NAME} — не хватает библиотек" if critical
             else f"{APP_NAME} — неполный набор библиотек")
    try:
        print(text)
    except Exception:
        pass
    if not show_missing_packages_window(miss):
        fallback_msgbox(text, title, error=bool(critical))
    if critical:
        sys.exit(1)


# ============================================================
#  КОНСТАНТЫ ПРОГРАММЫ
# ============================================================
APP_NAME = "ArtFlow Manager"
APP_VERSION = __version__
APP_COPYRIGHT = "© 2026 NikiFils"
APP_DESCRIPTION = ("Массовая обработка папок и файлов\n"
                   "по списку артикулов.")
APP_FEATURES = [
    "• Сканирование папок по маскам и фильтрам",
    "• Сравнение шаблонов (есть _pr, нет _01)",
    "• Копирование, перемещение, удаление в корзину",
    "• Переименование с заменой подстрок, префикс/суффикс",
    "• Работа с папками и файлами внутри — отдельно или вместе",
    "• Фильтр по списку артикулов (txt/csv/xlsx/docx)",
    "• Обнуление имён до артикула (карта конфликтов)",
    "• Дубликаты файлов с суффиксами/префиксами",
    "• Конвертация форматов: jpg / png / webp / bmp / tiff",
    "• Подготовка изображений: папки артикулов, ресайз, _pr",
    "• Дубликаты артикулов в _duplicates/, папки по артикулам",
    "• Отчёт по группам, CSV, окно «Результаты операции»",
    "• Длинные пути Windows (WinError -2147024809) и адаптивность",
    "• Многопоточная обработка файлов",
    "• Откат последней операции",
]


# ============================================================
#  ПУТИ И КОНСТАНТЫ
# ============================================================
if getattr(sys, 'frozen', False):
    APPLICATION_PATH = os.path.dirname(sys.executable)
else:
    APPLICATION_PATH = os.path.dirname(os.path.abspath(__file__))

SETTINGS_FILE = os.path.join(APPLICATION_PATH, "settings.json")
JOURNAL_FILE = os.path.join(APPLICATION_PATH, "last_operation.json")
# Карта восстановления: временное имя файла, удалённого через %TEMP%\artflow_trash
# (ступень 3 safe_send2trash), → его исходный путь. Нужна, чтобы после
# «Восстановить» из Корзины Windows знать, куда файл должен вернуться.
RESTORE_MAP_FILE = os.path.join(APPLICATION_PATH, "restore_map.json")

VK_V, VK_C, VK_X, VK_A = 86, 67, 88, 65
VK_INSERT, VK_DELETE = 45, 46

EXT_ALL = "Все файлы"
EXT_IMAGES = "Только изображения"
EXT_JPG = "Только .jpg / .jpeg"
EXT_PNG = "Только .png"
EXT_CUSTOM = "Свои расширения..."

IMAGE_EXTS = {'.jpg', '.jpeg', '.png', '.webp', '.bmp', '.gif', '.tiff', '.tif'}

XLSX_ALL_SHEETS = 'ALL'

# Выбор листов/колонок Excel при загрузке списка артикулов (settings.json ->
# scan_settings.article_list_settings)
DEFAULT_ARTICLE_LIST_SETTINGS = {
    'file': '',             # последний загруженный .xlsx ('' — список не из Excel)
    'all_sheets': True,     # читать все листы книги
    'sheets': [],           # выбранные листы (когда all_sheets=False)
    'same_columns': True,   # одна колонка на все листы
    'column': 'A',          # общая колонка (буква Excel)
    'columns': {},          # {имя листа: буква} — своя колонка на лист
    'file_mtime': 0,        # время изменения файла на момент загрузки
}


def normalize_article_list_settings(als):
    """Привести article_list_settings к полному виду (все ключи и типы)."""
    out = dict(DEFAULT_ARTICLE_LIST_SETTINGS)
    if isinstance(als, dict):
        out.update(als)
    out['file'] = str(out.get('file') or '')
    out['all_sheets'] = bool(out.get('all_sheets', True))
    sheets = out.get('sheets') or []
    if isinstance(sheets, str):
        sheets = [sheets]
    out['sheets'] = [str(s) for s in sheets if s]
    out['same_columns'] = bool(out.get('same_columns', True))
    out['column'] = str(out.get('column') or 'A').strip().upper() or 'A'
    cols = out.get('columns') or {}
    if isinstance(cols, dict):
        out['columns'] = {str(k): (str(v or 'A').strip().upper() or 'A')
                          for k, v in cols.items()}
    else:
        out['columns'] = {}
    try:
        out['file_mtime'] = float(out.get('file_mtime') or 0)
    except (TypeError, ValueError):
        out['file_mtime'] = 0.0
    return out


def xlsx_selection_from_settings(als):
    """article_list_settings -> аргументы (sheet_name, column) для load_list_from_xlsx."""
    s = normalize_article_list_settings(als)
    if s['all_sheets']:
        sheet_arg = XLSX_ALL_SHEETS
        if s['same_columns']:
            column_arg = s['column']
        else:
            column_arg = dict(s['columns']) if s['columns'] else s['column']
    else:
        names = list(s['sheets'])
        if not names:
            sheet_arg = XLSX_ALL_SHEETS
        elif len(names) == 1:
            sheet_arg = names[0]
        else:
            sheet_arg = names
        if s['same_columns']:
            column_arg = s['column']
        else:
            column_arg = {n: s['columns'].get(n, s['column']) for n in names}
            if not column_arg:
                column_arg = s['column']
    return sheet_arg, column_arg


DEFAULT_SCAN = {
    'mask': '*_01', 'compare_mask': '*_01', 'compare': False,
    'compare_mode': 'missing_pair', 'find_mode': 'not_exists',
    'ext_choice': EXT_ALL, 'custom_ext': '.jpg, .png', 'exts': None,
    'use_list': False, 'list_articles': [], 'list_match': 'exact',
    'mask_normalize': True,
    # Что искать: 'folders' (как раньше) | 'files' (по списку артикулов) | 'both'
    'scan_target': 'folders',
    'article_list_settings': dict(DEFAULT_ARTICLE_LIST_SETTINGS),
}

DEFAULT_GENERAL = {
    'use_thread_pool': False, 'thread_count': 4,
    'auto_open_last_path': False, 'save_editor_session': True,
    'save_scan_settings': True, 'show_tooltips': True,
}

LIST_CONTAINS_WARN_LIMIT = 500
# Сколько путей найденных файлов печатать в логе скана (режим «Искать файлы»)
SCAN_FILE_LIST_LIMIT = 200

# Границы разумного диапазона дат
DATE_MIN_YEAR = 1900
DATE_FUTURE_GRACE_DAYS = 365  # запас «в будущее» на год


# ============================================================
#  ВСПОМОГАТЕЛЬНЫЕ ФУНКЦИИ
# ============================================================
def norm(p):
    if not p: return p
    return os.path.normpath(p)


def make_matcher(mask):
    m = mask.strip()
    if not m: return lambda name, ext: False
    if m.startswith('*') and '*' not in m[1:]:
        suffix = m[1:].lower()
        if '.' not in suffix:
            return lambda name, ext: name.lower().endswith(suffix)
        return lambda name, ext: (name + ext).lower().endswith(suffix)
    return lambda name, ext: fnmatch.fnmatch((name + ext).lower(), m.lower())


def make_suffix(mask):
    return mask.replace('*', '').rsplit('.', 1)[0].lower()


def extract_article(name, suffix):
    if suffix and name.lower().endswith(suffix):
        return name[:len(name) - len(suffix)]
    return name


# ---------- Числовой режим масок (*_01 / *_1 / *_001 / *_02_2) ----------
# Строковое сравнение считает '_1' и '_01' разными суффиксами, а '_02_2'
# под маску '*_02' вообще не подходит. Для масок строго вида '*_NN'
# (NN — 1-3 цифры) включается числовое сравнение: номер приводится к int,
# хвост-вариант после номера отбрасывается, якорем служит имя папки.
# На прочие маски (*_pr, *.psd, abc*, *test*) это НЕ влияет.
NUMBER_MASK_RE = re.compile(r'\*_(\d{1,3})')
NUMBER_TAIL_RE = re.compile(r'_(\d+)((?:_\d+)*)')


def parse_number_mask(mask):
    """'*_01' -> 1, '*_1' -> 1. None — маска не числовая (работаем как раньше)."""
    if not mask: return None
    m = NUMBER_MASK_RE.fullmatch(mask.strip())
    return int(m.group(1)) if m else None


def split_numbered(stem, article):
    """Имя файла без расширения + имя папки (артикул) -> (номер, вариант) | None.
       '19159_1',    '19159' -> (1, '')        (_1   = номер 01)
       '32477_02_2', '32477' -> (2, '_2')      (_02_2 = номер 02, вариант _2)
       '19159_pr',   '19159' -> None           (не число)
       '280',        '271'   -> None           (чужой артикул)
    """
    if article and not stem.lower().startswith(article.lower()):
        return None
    tail = stem[len(article):] if article else stem
    m = NUMBER_TAIL_RE.fullmatch(tail)
    if not m: return None
    return int(m.group(1)), m.group(2)


def normalize_filename(filename, folder_name, want_number=None):
    """Имя файла -> правильный формат номера: '_1' -> '_01', '_001' -> '_01',
       '_02_2' -> '_02_2' (номер тот же, вариант _2 сохраняется).

       filename    — '19159_1.jpg'
       folder_name — '19159' (якорь-артикул = имя папки)
       want_number — нормализовать только этот номер (1, 2, ...);
                     None — нормализовать любой номер.

       Возвращает новое имя файла или None, если файл трогать нельзя:
         * имя не разбирается как '<папка>_<номер>[_<вариант>]'
           ('19159_pr.jpg', '280.jpg' в папке '271');
         * задан want_number, а номер файла другой.
       Если номер уже правильный, возвращается ТО ЖЕ имя
       ('32477_02_2.jpg' -> '32477_02_2.jpg'): решение «переименовывать или нет»
       принимает вызывающий код, сравнивая новое имя со старым.
    """
    stem, ext = os.path.splitext(filename)
    parts = split_numbered(stem, folder_name)
    if not parts:
        return None
    num, variant = parts
    if want_number is not None:
        try:
            want = int(want_number)
        except (TypeError, ValueError):
            want = None
        if want is not None and num != want:
            return None
    return f"{folder_name}_{str(num).zfill(2)}{variant}{ext}"


def matches_number_mask(stem, article, want):
    """True, если файл `stem` в папке `article` имеет номер `want` (как число)."""
    if want is None: return False
    parts = split_numbered(stem, article)
    return bool(parts) and parts[0] == want


# ---------- ПОДГОТОВКА ИЗОБРАЖЕНИЙ (раскладка по артикулам + ресайз) ----------
# Всё новое, включается галочками в редакторе (по умолчанию ВЫКЛ).
# На существующую логику масок/копирования/нормализации не влияет.
ARTICLE_SPLIT_RE = re.compile(r'[_\s]')
RESIZE_EXTS = {'.png', '.jpg', '.jpeg'}   # эти форматы изменяем (PNG/JPG)
PSD_EXTS = {'.psd'}                       # PSD не трогаем — копируем как есть

# ---------- КОНВЕРТАЦИЯ ФОРМАТОВ (опция «Конвертировать формат») ----------
# Изображение пересохраняется в выбранный формат (Pillow). PSD не
# конвертируется — пропускается с пометкой. Если файл уже в целевом
# формате, он не конвертируется (копируется как обычно).
CONVERT_FORMATS = ('jpg', 'png', 'webp', 'bmp', 'tiff')
CONVERT_TARGET_EXTS = {'jpg': '.jpg', 'png': '.png', 'webp': '.webp',
                       'bmp': '.bmp', 'tiff': '.tiff'}
# расширения-синонимы: файл с таким расширением уже считается целевым форматом
CONVERT_SAME_EXTS = {'jpg': ('.jpg', '.jpeg', '.jpe', '.jfif'),
                     'png': ('.png',),
                     'webp': ('.webp',),
                     'bmp': ('.bmp',),
                     'tiff': ('.tiff', '.tif')}
# что вообще умеем открывать через Pillow (прочие файлы копируются как есть)
CONVERT_SOURCE_EXTS = {'.jpg', '.jpeg', '.jpe', '.jfif', '.png', '.webp',
                       '.bmp', '.gif', '.tif', '.tiff'}


def article_folder_name(src_folder, fname, rel_folder=""):
    """Имя папки-артикула для «Раскладывать файлы по папкам артикулов».

    * Файл лежит в папке-артикуле (rel_folder не корень и имя файла не
      противоречит имени папки)  →  имя папки-источника:  67256\\67256 1.PNG → «67256»;
    * файлы лежат «в общей куче» (корень скана / имя не связано с папкой)
      →  префикс имени файла до первого разделителя «_» или пробела:
      67256.PNG → «67256», 67256 1.PNG → «67256», 67256_pr.jpg → «67256»;
    * ничего не вышло → имя папки, иначе «_».
    """
    folder = os.path.basename(os.path.normpath(src_folder)) if src_folder else ""
    stem = os.path.splitext(fname)[0]
    prefix = ARTICLE_SPLIT_RE.split(stem, 1)[0].strip()
    if rel_folder not in ("", ".") and folder:
        # Файл лежит в папке: артикул — имя папки, если имя файла ему не
        # противоречит (начинается с него), префикса нет или папка — число.
        if (not prefix or stem.lower().startswith(folder.lower())
                or folder.isdigit()):
            return folder
    if prefix:
        return prefix
    return folder or "_"


# ---------- РЕЖИМ СКАНА «ИСКАТЬ ФАЙЛЫ» ----------
# Что искать при сканировании: папки (как раньше), файлы по списку артикулов
# или и то, и другое. Ключ settings.json: scan_settings.scan_target.
SCAN_TARGET_FOLDERS = 'folders'
SCAN_TARGET_FILES = 'files'
SCAN_TARGET_BOTH = 'both'
SCAN_TARGET_LABELS = {'folders': 'папки', 'files': 'файлы', 'both': 'папки и файлы'}


def normalize_scan_target(value):
    """'folders' | 'files' | 'both'; всё прочее (старые settings.json) → 'folders'."""
    v = str(value or '').strip().lower()
    return v if v in SCAN_TARGET_LABELS else SCAN_TARGET_FOLDERS


def file_article(fname, folder_abs=""):
    """Артикул файла для режима «Искать файлы».

    Префикс имени до первого «_» или пробела:
        67256.PNG → «67256», 67256 1.PNG → «67256», 67256_pr.jpg → «67256».
    Если префикса нет (имя начинается с «_» или пробела) — имя папки-источника,
    иначе «_».
    """
    stem = os.path.splitext(fname)[0]
    prefix = ARTICLE_SPLIT_RE.split(stem, 1)[0].strip()
    if prefix:
        return prefix
    folder = os.path.basename(os.path.normpath(folder_abs)) if folder_abs else ""
    return folder or "_"


def article_matches_list(name, list_articles, list_match='exact'):
    """Сверить артикул со списком артикулов (как папки в _scan_worker).

    exact    — точное совпадение без учёта регистра;
    contains — артикул из списка входит в имя.
    Пустой список — совпадение (фильтр не действует).
    """
    if not list_articles:
        return True
    n = str(name).lower()
    if list_match == 'exact':
        return n in {str(a).lower() for a in list_articles}
    return any(str(a).lower() in n for a in list_articles)


# ---------- ДУБЛИКАТЫ АРТИКУЛОВ ----------
# Артикул — дубликат, если у него больше одного файла (после фильтра файлов,
# если он задан: в т.ч. фильтра по расширению). Галочка «Копировать только
# дубликаты в _duplicates/» копирует файлы только таких артикулов в
# <целевая папка>\_duplicates\ (или ...\_duplicates\<артикул>\ с раскладкой).
DUPLICATES_DIRNAME = "_duplicates"


def files_word(n):
    """Склонение слова «файл»: 1 файл, 2 файла, 5 файлов."""
    n = abs(int(n))
    if n % 10 == 1 and n % 100 != 11:
        return "файл"
    if n % 10 in (2, 3, 4) and n % 100 not in (12, 13, 14):
        return "файла"
    return "файлов"


def ext_filter_label(exts):
    """Подпись фильтра расширений для лога: {'.png'} -> 'PNG', пусто -> 'без фильтра'."""
    if not exts:
        return "без фильтра"
    names = sorted({str(e).strip().lstrip('.').upper() for e in exts if str(e).strip()})
    return ", ".join(names) if names else "без фильтра"


def collect_article_files(source_items, accept=None):
    """Разложить файлы записей редактора по артикулам.

    source_items — записи редактора ({'folder_abs', 'folder_rel', 'files'}).
    accept(path) -> bool — необязательный отбор файлов (None — берём все).
    Артикул определяется функцией article_folder_name() — той же, что и
    раскладка по папкам артикулов, поэтому файлы «в общей куче» и файлы
    в папке-артикуле попадают в одну группу.

    Возвращает {артикул: [{'fname', 'path', 'rec'}, ...]} (порядок сохранён).
    """
    groups = {}
    for rec in source_items or []:
        folder_abs = rec.get('folder_abs', '')
        rel = rec.get('folder_rel', '')
        for fname in rec.get('files', []) or []:
            path = os.path.join(folder_abs, fname)
            if not safe_isfile(path):
                continue
            if accept is not None and not accept(path):
                continue
            art = article_folder_name(folder_abs, fname, rel)
            groups.setdefault(art, []).append({'fname': fname, 'path': path, 'rec': rec})
    return groups


def find_duplicate_articles(groups):
    """Оставить только артикулы с > 1 файлом (порядок артикулов сохраняется)."""
    return {art: items for art, items in (groups or {}).items() if len(items) > 1}


def duplicates_log_line(dups, label="без фильтра", limit=25):
    """Строка лога: «Дубликаты артикулов (PNG): 2 арт. (список: 67256 (2 файла), ...)»."""
    dups = dups or {}
    head = f"Дубликаты артикулов ({label}): {len(dups)} арт."
    if not dups:
        return head
    parts = []
    for i, (art, items) in enumerate(dups.items()):
        if i >= limit:
            parts.append(f"… ещё {len(dups) - limit}")
            break
        parts.append(f"{art} ({len(items)} {files_word(len(items))})")
    return head + " (список: " + ", ".join(parts) + ")"


# ---------- ОБНУЛЕНИЕ ИМЁН (до артикула) ----------
# Опция «Обнулить имя до артикула»: из имени файла убираются все хвосты,
# остаётся материнский артикул:  67256_1.PNG → 67256.PNG,  67256_pr.PNG → 67256.PNG.
# Если новое имя уже занято (или файл уже материнский) — файл пропускается:
# НИКОГДА не перезаписываем и не добавляем «_2».
def zero_name_target(fname, article):
    """Имя «до артикула»: <артикул><расширение> (67256_1.PNG → 67256.PNG)."""
    _stem, ext = os.path.splitext(str(fname or ""))
    return f"{article}{ext}"


def is_maternal_name(fname, article):
    """True, если имя файла уже равно <артикул><расширение>."""
    return os.path.splitext(str(fname or ""))[0].lower() == str(article or "").lower()


def build_zero_conflict_map(groups):
    """Карта конфликтов «Обнулить имя до артикула».

    groups — {артикул: [{'fname': …, 'path': …, 'rec': …}, …]} (collect_article_files).
    Возвращает {артикул: [имена файлов]} — только артикулы, где на одно имя
    (<артикул><расширение>) претендует больше одного файла. Порядок артикулов
    сохраняется, имена внутри артикула отсортированы.
    """
    conflicts = {}
    for art, items in (groups or {}).items():
        names = sorted(str(it.get('fname', '')) for it in (items or []))
        if len(names) > 1:
            conflicts[art] = names
    return conflicts


def zero_conflict_lines(conflicts, limit=20):
    """Строки окна «Обнуление имён — карта конфликтов».

        Найдено 2 артикулов с конфликтами (5 файлов).
          67256 — 3 файла (67256.PNG, 67256_1.PNG, 67256_pr.PNG) → будет пропущено 2
          67257 — 2 файла (67257.PNG, 67257_1.PNG) → будет пропущено 1
    Конфликтов нет → «Конфликтов нет. Все файлы будут обнулены».
    """
    conflicts = conflicts or {}
    if not conflicts:
        return ["Конфликтов нет. Все файлы будут обнулены."]
    total = sum(len(v) for v in conflicts.values())
    lines = [f"Найдено {len(conflicts)} артикулов с конфликтами "
             f"({total} {files_word(total)})."]
    for i, (art, names) in enumerate(conflicts.items()):
        if i >= limit:
            lines.append(f"  … ещё {len(conflicts) - limit} артикулов")
            break
        lines.append(f"  {art} — {len(names)} {files_word(len(names))} "
                     f"({', '.join(names)}) → будет пропущено {len(names) - 1}")
    return lines


# ---------- ДУБЛИРОВАНИЕ ФАЙЛА С СУФФИКСАМИ / ПРЕФИКСОМ ----------
# Опция «Дублировать файл с суффиксами/префиксами»: для каждого файла создаются
# копии с указанными суффиксами (содержимое одинаковое):
#   суффиксы «_01, _pr», префикс «new_»  →  new_67246_01.png, new_67246_pr.png
def parse_variant_suffixes(raw):
    """' _01, _pr , ,' → ['_01', '_pr'] — список суффиксов из поля ввода."""
    out = []
    for part in str(raw or '').replace(';', ',').split(','):
        s = part.strip()
        if s:
            out.append(s)
    return out


def variant_name(prefix, stem, suffix, ext):
    """Имя копии-варианта: <префикс><имя><суффикс><расширение>."""
    return f"{prefix or ''}{stem}{suffix or ''}{ext}"


# ---------- ДЛИННЫЕ ПУТИ (Windows, больше 260 символов) ----------
# Windows по умолчанию не открывает пути длиннее 260 символов: os.path.exists,
# os.path.isfile, send2trash, shutil падают с «WinError -2147024809: Параметр
# задан неверно». Обход — префикс \\?\ (Windows long path support): путь
# становится «сырым» путём Win32, и ограничение в 260 символов снимается.
# Короткие пути возвращаются как есть — остальные режимы не меняются.
LONG_PATH_LIMIT = 260
# Префикс \\?\ ставим уже с 248 символов: MAX_PATH = 260, но Windows
# резервирует 12 символов под 8.3-имя, поэтому пути в «серой зоне» 248…260
# ломаются (создание папки, Корзина) с WinError -2147024809 даже тогда,
# когда путь формально «не длиннее 260». Раньше граница была ровно 260 —
# из-за этого длинные пути и падали в реальной среде.
LONG_PATH_PREFIX_FROM = LONG_PATH_LIMIT - 12          # 248
LONG_PATH_ERROR_TEXT = ("Путь слишком длинный (WinError -2147024809). "
                        "Сократите путь или включите поддержку длинных путей в Windows")


def long_path(path):
    """Вернуть путь с префиксом \\\\?\\, если он длиннее 248 символов.

    C:\\...                → \\\\?\\C:\\...
    \\\\server\\share\\...    → \\\\?\\UNC\\server\\share\\...
    Короткий путь и путь, уже начинающийся с \\\\?\\, возвращаются как есть.
    Порог 248 (а не 260): MAX_PATH=260 включает завершающий ноль и 12
    символов резерва под 8.3-имя, поэтому пути 248…260 без префикса тоже
    не работают.
    """
    if not path:
        return path
    p = str(path)
    if p.startswith("\\\\?\\"):
        return p
    try:
        abs_p = os.path.abspath(p)
    except (OSError, ValueError):
        return p
    if len(abs_p) < LONG_PATH_PREFIX_FROM:
        return p
    if abs_p.startswith("\\\\"):
        return "\\\\?\\UNC\\" + abs_p[2:]
    return "\\\\?\\" + abs_p


def strip_long_path(path):
    """Снять префикс \\\\?\\ (обратное к long_path) — для путей из os.walk/scandir."""
    p = str(path or "")
    if p.startswith("\\\\?\\UNC\\"):
        return "\\\\" + p[8:]
    if p.startswith("\\\\?\\"):
        return p[4:]
    return p


def long_path_flag(path):
    """True, если путь уже «длинный» — Windows может его не открыть.

    Граница та же, что у long_path(): LONG_PATH_PREFIX_FROM (248 = MAX_PATH
    минус 12 символов резерва под 8.3-имя). Раньше здесь стояло 260, и для
    путей 248…260 флаг был False — safe_send2trash() из-за этого сразу
    поднимал ошибку -2147024809, не пробуя запасные пути, и исходный файл
    не удалялся.
    """
    try:
        return len(os.path.abspath(str(path or ""))) >= LONG_PATH_PREFIX_FROM
    except (OSError, ValueError):
        return False


def is_long_path_error(exc):
    """True, если исключение — ошибка длинного пути (WinError -2147024809)."""
    if exc is None:
        return False
    code = getattr(exc, "winerror", None)
    if code in (-2147024809, 87):            # 0x80070057 / ERROR_INVALID_PARAMETER
        return True
    text = str(exc)
    return "2147024809" in text


def safe_exists(path):
    """os.path.exists с поддержкой длинных путей (никогда не падает)."""
    try:
        return os.path.exists(long_path(path))
    except (OSError, ValueError):
        return False


def safe_isfile(path):
    """os.path.isfile с поддержкой длинных путей (никогда не падает)."""
    try:
        return os.path.isfile(long_path(path))
    except (OSError, ValueError):
        return False


def safe_isdir(path):
    """os.path.isdir с поддержкой длинных путей (никогда не падает)."""
    try:
        return os.path.isdir(long_path(path))
    except (OSError, ValueError):
        return False


def short_path_83(path):
    """Короткое (8.3) имя пути через GetShortPathNameW. None, если не вышло.

    Пробуем два вида пути: с префиксом \\\\?\\ (long_path) и «сырой». На
    машинах без LongPathsEnabled «сырой» длинный путь GetShortPathNameW не
    отдаёт, а префиксный — отдаёт; раньше пробовался только сырой, поэтому
    запасной путь с 8.3-именем не срабатывал.
    Возвращается только реально короткое имя: короче исходного пути и
    не длиннее 259 символов (иначе оболочка его всё равно не примет).
    """
    try:
        import ctypes
        k32 = ctypes.WinDLL('kernel32', use_last_error=True)
        raw = str(path)
        for cand in (long_path(raw), raw):
            try:
                buf = ctypes.create_unicode_buffer(LONG_PATH_LIMIT * 4)
                n = k32.GetShortPathNameW(cand, buf, len(buf))
            except Exception:
                continue
            if not n or n >= len(buf):
                continue
            val = buf.value or ''
            if val and len(val) < len(raw) and len(val) <= LONG_PATH_LIMIT - 1:
                return val
        return None
    except Exception:
        return None


def load_restore_map():
    """Прочитать restore_map.json (словарь: временное имя → исходный путь).

    Битый или отсутствующий файл — пустой словарь (карта не обязательна
    для работы программы, она только помогает вернуть файл на место).
    """
    try:
        with open(RESTORE_MAP_FILE, 'r', encoding='utf-8') as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def save_restore_map(data):
    """Записать restore_map.json. Возвращает True при успехе."""
    try:
        with open(RESTORE_MAP_FILE, 'w', encoding='utf-8') as f:
            json.dump(data, f, ensure_ascii=False, indent=4)
        return True
    except Exception:
        return False


def remember_restore_point(tmp_name, original_path):
    """Записать в restore_map.json: «af_<ts>_<pid>.<ext>» → исходный путь."""
    try:
        data = load_restore_map()
        data[str(tmp_name)] = str(original_path)
        return save_restore_map(data)
    except Exception:
        return False


def forget_restore_point(tmp_name):
    """Убрать запись из restore_map.json (файл вернули на место)."""
    try:
        data = load_restore_map()
        if str(tmp_name) in data:
            del data[str(tmp_name)]
            save_restore_map(data)
    except Exception:
        pass


def safe_send2trash(path):
    """Удалить файл/папку в Корзину Windows с поддержкой длинных путей.

    send2trash идёт через оболочку Windows (IFileOperation), а она префикс \\?\\
    снимает (pywin32-бэкенд: path[4:]) — поэтому одного long_path() мало.
    Порядок попыток:
      1) обычный send2trash(long_path(path)) — работает, если в системе
         включены длинные пути (LongPathsEnabled=1) или путь короткий;
      2) короткое 8.3-имя (GetShortPathNameW), если на томе есть короткие имена;
      3) объект переносится во временную папку с коротким путём и удаляется
         в Корзину уже оттуда (данные не теряются, «Восстановить» работает).
         Временное имя (af_<ts>_<pid>.<ext>) и исходный путь пишутся в
         restore_map.json — иначе «Восстановить» из Корзины вернуло бы
         файл в %TEMP%\\artflow_trash, а не на прежнее место.
    После каждой попытки проверяем, что объекта больше нет: бывает, что вызов
    «прошёл», а файл остался (оболочка молча отказала) — тогда идём к
    следующей попытке. Раньше при пути, который по старой границе 260 считался
    коротким, функция сразу поднимала ошибку и файл не удалялся.
    Возвращает словарь (истинный): {'ok': True, 'via': 'send2trash' | 'short83'
    | 'temp'} — для 'temp' ещё ключ 'tmp' (путь в %TEMP%\\artflow_trash).
    Если не сработало ничего — поднимает первую ошибку.
    """
    raw = str(path)
    first_err = None
    # 1) обычный send2trash (путь — с префиксом длинного пути)
    try:
        send2trash(long_path(raw))
        if not safe_exists(raw):
            return {'ok': True, 'via': 'send2trash'}
        first_err = OSError(LONG_PATH_ERROR_TEXT)
    except Exception as e:
        first_err = e
    # 2) короткое 8.3-имя (если том отдаёт короткие имена)
    short = short_path_83(raw)
    if short:
        try:
            send2trash(short)
            if not safe_exists(raw):
                return {'ok': True, 'via': 'short83'}
        except Exception:
            pass
    # 3) перенос во временную папку с коротким путём и удаление оттуда
    tmp_root = os.path.join(
        os.environ.get('TEMP') or os.environ.get('TMP') or os.getcwd(),
        'artflow_trash')
    if len(tmp_root) >= LONG_PATH_PREFIX_FROM:       # сам TEMP может быть длинным
        tmp_root = short_path_83(tmp_root) or tmp_root
    try:
        os.makedirs(long_path(tmp_root), exist_ok=True)
    except OSError:
        raise first_err
    clean = raw.rstrip('\\/')
    base, ext = os.path.splitext(os.path.basename(clean))
    tmp_name = f"af_{int(time.time() * 1000)}_{os.getpid()}{ext}"
    tmp_dst = os.path.join(tmp_root, tmp_name)
    try:
        shutil.move(long_path(raw), long_path(tmp_dst))
    except Exception:
        raise first_err
    # Карта восстановления: временное имя → исходный путь (до удаления в Корзину,
    # чтобы при «Восстановить» из Корзины знать, куда файл должен вернуться).
    remember_restore_point(tmp_name, raw)
    try:
        send2trash(tmp_dst)
    except Exception:
        forget_restore_point(tmp_name)
        try:                                    # вернуть на место — не теряем файл
            shutil.move(long_path(tmp_dst), long_path(raw))
        except Exception:
            pass
        raise first_err
    return {'ok': True, 'via': 'temp', 'tmp': tmp_dst}


# ---------- СТРУКТУРА ОТЧЁТА РЕДАКТОРА (группы, CSV, «Дальнейшее действие») ----------
# Отчёт редактора собирается в СТРУКТУРУ (список групп по факту операции):
# из неё генерируется текст отчёта, из неё же строится окно «Результаты
# операции. Дальнейшее действие» и файл CSV. Группы определяются по факту —
# чего в операции не было, той группы в структуре нет.
REPORT_LINE_WIDTH = 110                 # ширина строки отчёта (перенос длинных путей)
REPORT_CSV_HEADER = ("группа", "артикул", "файл", "действие", "размер/ошибка")
REPORT_GROUP_TITLES = {
    'duplicates': 'Дубликаты',
    'pr': 'Файлы _pr',
    'single': 'Одиночные',
    'zero': 'Обнуление имён',
    'longpaths': 'Длинные пути',
    'broken': 'Битые файлы',
    'errors': 'Ошибки',
}
REPORT_GROUP_TAGS = {                   # тег подсветки в ScrolledText
    'duplicates': 'duplicate',
    'pr': 'duplicate',
    'single': 'success',
    'zero': 'success',
    'longpaths': 'duplicate',           # жёлтый — предупреждение, не ошибка
    'broken': 'duplicate',              # жёлтый — проблема с файлом, не сбой программы
    'errors': 'error',
}
# Группы «не для действий»: в них нет файлов в целевой папке — кнопки действий
# в окне «Результаты операции» для них скрыты (только текст).
REPORT_NO_ACTION_GROUPS = ('errors', 'longpaths', 'broken')
LOG_TAG_STYLES = {                      # цвета подсветки журналов
    'error': {'foreground': '#b91c1c'},                       # красный
    'success': {'foreground': '#15803d'},                     # зелёный
    'duplicate': {'foreground': '#7a5a00', 'background': '#fff3c4'},  # жёлтый
}
PR_NAME_RE = re.compile(r'_pr$', re.IGNORECASE)


def is_pr_file(fname):
    """True для файлов с суффиксом _pr (имя без расширения кончается на _pr)."""
    return bool(PR_NAME_RE.search(os.path.splitext(str(fname or ""))[0]))


def file_size_or_none(path):
    """Размер файла в байтах или None, если файл недоступен."""
    try:
        return os.path.getsize(long_path(path))
    except (OSError, ValueError):
        return None


def action_label(action, where='other'):
    """Подпись действия для отчёта/CSV: копировать | переместить | переименовать | удалить."""
    if action == 'delete':
        return 'удалить'
    if where == 'same':
        return 'переименовать'
    return 'копировать' if action == 'copy' else 'переместить'


def make_report_entry(article, fname, action, target="", size=None, error="",
                      broken=False):
    """Одна строка факта операции для структуры отчёта.

    broken=True — битый файл (Pillow его не прочитал): в отчёте это отдельная
    группа «Битые файлы», не «Ошибки» (проблема в файле, а не в программе).
    """
    ent = {'article': str(article or "_"), 'file': str(fname or ""),
           'action': str(action or ""), 'target': target or "",
           'size': size, 'error': str(error or "")}
    if broken:
        ent['broken'] = True
    return ent


def is_long_path_entry(entry):
    """True, если строка отчёта — ошибка длинного пути (WinError -2147024809)."""
    return LONG_PATH_ERROR_TEXT in str((entry or {}).get('error', ''))


def is_broken_entry(entry):
    """True, если строка отчёта — битый файл (не читается Pillow)."""
    return bool((entry or {}).get('broken'))


def build_editor_report(entries, zero_stats=None):
    """Собрать структуру отчёта из фактов операции (entries — make_report_entry()).

    Группы (по факту):
      duplicates — артикул, у которого больше одного файла;
      pr         — файлы с суффиксом _pr;
      single     — артикул ровно с одним файлом;
      zero       — итог «Обнулить имя до артикула» (только если опция была включена):
                   {'renamed': X, 'conflict': Y, 'same': Z} — группа-текст без файлов;
      longpaths  — файлы, до которых не достучаться из-за длинного пути
                   (WinError -2147024809): отдельная группа, НЕ «Ошибки»;
      broken     — битые файлы (Pillow их не прочитал): отдельная группа,
                   НЕ «Ошибки» — проблема в самом файле, а не в программе;
      errors     — файлы с прочей ошибкой.
    Пустых групп в структуре нет: чего не было — того нет.
    """
    entries = list(entries or [])
    # Битые файлы (Pillow не прочитал) — отдельная группа, не «Ошибки».
    broken = [e for e in entries if is_broken_entry(e)]
    rest = [e for e in entries if not is_broken_entry(e)]
    ok = [e for e in rest if not e.get('error')]
    errors = [e for e in rest if e.get('error')]
    # Длинные пути — отдельная группа (предупреждение), не «Ошибки».
    long_errors = [e for e in errors if is_long_path_entry(e)]
    errors = [e for e in errors if not is_long_path_entry(e)]
    by_article = {}
    for e in ok:
        by_article.setdefault(e.get('article', '_'), []).append(e)

    def _group(key, items):
        return {'key': key, 'title': REPORT_GROUP_TITLES[key],
                'tag': REPORT_GROUP_TAGS[key], 'items': list(items)}

    groups = []
    dup = [e for e in ok if len(by_article.get(e.get('article', '_'), [])) > 1]
    if dup:
        groups.append(_group('duplicates', dup))
    pr = [e for e in ok if is_pr_file(e.get('file', ''))]
    if pr:
        groups.append(_group('pr', pr))
    single = [e for e in ok if len(by_article.get(e.get('article', '_'), [])) == 1]
    if single:
        groups.append(_group('single', single))
    if zero_stats:
        z_ren = int(zero_stats.get('renamed', 0) or 0)
        z_con = int(zero_stats.get('conflict', 0) or 0)
        z_same = int(zero_stats.get('same', 0) or 0)
        if z_ren or z_con or z_same:
            # Группа-итог: файлов-«items» у неё нет, только текстовый блок.
            groups.append({'key': 'zero', 'title': REPORT_GROUP_TITLES['zero'],
                           'tag': REPORT_GROUP_TAGS['zero'], 'items': [],
                           'lines': ['ОБНУЛЕНИЕ ИМЁН',
                                     f'Переименовано: {z_ren}',
                                     f'Пропущено (конфликт): {z_con}',
                                     f'Уже материнские: {z_same}']})
    if broken:
        groups.append(_group('broken', broken))
    if long_errors:
        groups.append(_group('longpaths', long_errors))
    if errors:
        groups.append(_group('errors', errors))
    return {'groups': groups, 'entries': entries, 'articles': len(by_article),
            'files': len(ok), 'errors': len(errors),
            'long_paths': len(long_errors), 'broken': len(broken),
            'interrupted': False}


def wrap_report_line(text, width=REPORT_LINE_WIDTH, indent="    "):
    """Перенести длинную строку (пути) на несколько строк не шире width.

    Режется по границам «\\», «/», запятой, точки с запятой или пробела;
    продолжение получает отступ indent. Короткая строка не меняется.
    """
    text = str(text)
    if width <= 0 or len(text) <= width:
        return [text]
    out, rest, first = [], text, True
    while len(rest) > width:
        limit = max(10, width - (0 if first else len(indent)))
        cut = -1
        for sep in ('\\', '/', ',', ';', ' '):
            pos = rest.rfind(sep, 0, limit)
            if pos > 0:
                cut = pos + 1
                break
        if cut <= 0:
            cut = limit
        out.append(("" if first else indent) + rest[:cut].rstrip())
        rest = rest[cut:].lstrip()
        first = False
    if rest:
        out.append(("" if first else indent) + rest)
    return out


def report_group_lines(items, limit=200):
    """Строки группы: одна строка на артикул, файлы в скобках.

        67256 (67256.PNG, 67256 1.PNG, 67256_pr.PNG)
    """
    order, files = [], {}
    for e in items or []:
        art = e.get('article', '')
        if art not in files:
            files[art] = []
            order.append(art)
        files[art].append(e.get('file', ''))
    for art in files:
        files[art].sort()                      # порядок файлов в строке — стабильный
    out = [f"  {art} ({', '.join(files[art])})" for art in order[:limit]]
    if len(order) > limit:
        out.append(f"  … ещё {len(order) - limit} артикулов")
    return out


def report_structure_lines(structure, width=REPORT_LINE_WIDTH):
    """Текст отчёта из структуры: список пар (строка, тег подсветки).

    Строки длиннее width переносятся (wrap_report_line) — «простыни вширь» нет.
    Пустая структура / нет групп → пустой список.
    """
    groups = (structure or {}).get('groups') or []
    if not groups:
        return []
    lines = [(f"РЕЗУЛЬТАТЫ ОПЕРАЦИИ — групп: {len(groups)}, "
              f"артикулов: {structure.get('articles', 0)}, "
              f"файлов: {structure.get('files', 0)}", None)]
    for g in groups:
        tag = g.get('tag') or REPORT_GROUP_TAGS.get(g.get('key'))
        items = g.get('items') or []
        if g.get('lines'):
            # Группа-итог (например, «Обнуление имён») — готовый текст, без файлов.
            for ln in g['lines']:
                lines.extend((w, tag) for w in wrap_report_line(ln, width))
            continue
        if g.get('key') in REPORT_NO_ACTION_GROUPS:
            # «Ошибки», «Длинные пути», «Битые файлы» — строки-проблемы, файлов
            # в целевой папке нет: отдельный блок «<Заголовок>: N» + список.
            lines.append((f"{g.get('title')}: {len(items)}", tag))
            mark = '[~]' if g.get('key') == 'broken' else '[!]'
            for e in items[:200]:
                text = f"  {mark} {e.get('file', '')} — {e.get('error', '')}"
                lines.extend((ln, tag) for ln in wrap_report_line(text, width))
        else:
            n_art = len({e.get('article', '') for e in items})
            lines.append((f"{g.get('title')} ({n_art} арт., "
                          f"{len(items)} {files_word(len(items))}):", tag))
            for ln in report_group_lines(items):
                lines.extend((w, tag) for w in wrap_report_line(ln, width))
    return lines


def write_report_csv(structure, path):
    """Сохранить структуру отчёта в CSV. Возвращает число строк данных.

    Колонки: группа, артикул, файл, действие, размер/ошибка.
    Кодировка utf-8-sig (Excel видит русский текст), разделитель — запятая.
    """
    rows = 0
    with open(path, 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.writer(f)
        w.writerow(list(REPORT_CSV_HEADER))
        for g in (structure or {}).get('groups') or []:
            title = g.get('title') or g.get('key') or ''
            for e in g.get('items') or []:
                if e.get('error'):
                    detail = f"ошибка: {e['error']}"
                elif e.get('size') is not None:
                    detail = f"{e['size']} байт"
                else:
                    detail = ""
                w.writerow([title, e.get('article', ''), e.get('file', ''),
                            e.get('action', ''), detail])
                rows += 1
    return rows


def unique_path(path):
    """Свободное имя: «f.png» → «f (2).png», если файл уже существует."""
    if not safe_exists(path):
        return path
    base, ext = os.path.splitext(path)
    i = 2
    while safe_exists(f"{base} ({i}){ext}"):
        i += 1
    return f"{base} ({i}){ext}"


def apply_group_action(items, action, dst_dir=None):
    """«Дальнейшее действие» над файлами группы (целевые пути операции).

    action: 'copy'   — скопировать файлы в dst_dir;
            'move'   — переместить файлы в dst_dir;
            'delete' — удалить в Корзину (send2trash);
            'leave'  — ничего не делать.
    Возвращает (done, errors) — сколько сделано и список текстов ошибок.
    """
    done, errors = 0, []
    if action == 'leave':
        return done, errors
    targets, seen = [], set()
    for it in items or []:
        p = it.get('target') or ''
        if p and p not in seen:
            seen.add(p)
            targets.append(p)
    if action in ('copy', 'move'):
        if not dst_dir:
            return 0, ["не указана папка назначения"]
        try:
            os.makedirs(long_path(dst_dir), exist_ok=True)
        except Exception as e:
            return 0, [f"не удалось создать папку {dst_dir}: {e}"]
    for p in targets:
        try:
            if not safe_exists(p):
                errors.append(f"нет файла: {p}")
                continue
            if action == 'copy':
                shutil.copy2(long_path(p),
                             long_path(unique_path(os.path.join(dst_dir, os.path.basename(p)))))
                done += 1
            elif action == 'move':
                shutil.move(long_path(p),
                            long_path(unique_path(os.path.join(dst_dir, os.path.basename(p)))))
                done += 1
            elif action == 'delete':
                if not HAS_SEND2TRASH:
                    errors.append(f"удаление в Корзину недоступно (нет send2trash): {p}")
                    continue
                safe_send2trash(p)
                done += 1
            else:
                errors.append(f"неизвестное действие: {action}")
                break
        except Exception as e:
            errors.append(f"{os.path.basename(p)}: {e}")
    return done, errors


def log_line_tag(text):
    """Тег подсветки строки журнала: 'error' | 'success' | 'duplicate' | None."""
    t = str(text or '').strip()
    if not t:
        return None
    low = t.lower()
    if t.startswith('[!]'):
        return 'error'
    m = re.match(r'^ошибок:\s*(\d+)', low)
    if m:
        return 'error' if int(m.group(1)) > 0 else None
    if 'дубликат' in low:
        return 'duplicate'
    if t.startswith(('[+]', '[✓]', '[↶]')) or low.startswith('готово. успешно'):
        return 'success'
    if 'ошибка' in low or 'не удалось' in low:
        return 'error'
    return None


def parse_px(value):
    """'1024' -> 1024. Пусто / мусор / <= 0 -> 0 (значит «не задано»)."""
    try:
        v = int(str(value).strip())
    except (TypeError, ValueError):
        return 0
    return v if v > 0 else 0


def resize_image_file(src_path, dst_path, width=0, height=0, dpi=72):
    """Сохранить PNG/JPG из src_path в dst_path с новым размером (Pillow).

    Пропорции сохраняются, обрезки НЕТ:
      * заданы и ширина, и высота — картинка вписывается в рамку (W, H)
        (аналог Image.thumbnail, фильтр LANCZOS). Если пропорции не совпали,
        вписанная картинка кладётся по центру холста ровно W×H, а свободное
        место остаётся прозрачным (PNG) или белым (JPG) — это «вписано с полями»;
      * задана только ширина  — высота = int(W * h / w), холст точно по картинке;
      * задана только высота  — ширина = int(H * w / h), холст точно по картинке.
    DPI пишется в метаданные файла.

    Возвращает {'ok': True, 'kind': 'png'|'jpg', 'orig': (w, h),
                'size': (w, h), 'padded': bool}
    либо {'ok': False, 'error': 'текст'} — тогда файл не изменён, а
    частично записанный dst_path удаляется.
    """
    if not HAS_PIL:
        return {'ok': False, 'error': 'не установлена библиотека Pillow'}
    # Длинные пути (>260 символов) — с префиксом \\?\ (Windows long path support).
    src_path = long_path(src_path)
    dst_path = long_path(dst_path)
    kind = 'png' if os.path.splitext(dst_path)[1].lower() == '.png' else 'jpg'
    W, H = parse_px(width), parse_px(height)
    if W <= 0 and H <= 0:
        return {'ok': False, 'error': 'не заданы ни ширина, ни высота'}
    dpi_val = float(parse_px(dpi) or 72)
    try:
        with PILImage.open(src_path) as im:
            im.load()
            orig_w, orig_h = im.size
            if orig_w <= 0 or orig_h <= 0:
                return {'ok': False, 'error': 'нулевой размер изображения'}
            if W > 0 and H > 0:
                scale = min(W / float(orig_w), H / float(orig_h))
                new_w = max(1, min(W, int(round(orig_w * scale))))
                new_h = max(1, min(H, int(round(orig_h * scale))))
                canvas = (W, H)
            elif W > 0:
                new_w = W
                new_h = max(1, int(round(orig_h * (W / float(orig_w)))))
                canvas = (new_w, new_h)
            else:
                new_h = H
                new_w = max(1, int(round(orig_w * (H / float(orig_h)))))
                canvas = (new_w, new_h)
            padded = (canvas[0] != new_w or canvas[1] != new_h)
            resample = getattr(getattr(PILImage, 'Resampling', PILImage), 'LANCZOS')
            if kind == 'png':
                work = im if im.mode in ('RGB', 'RGBA', 'L', 'LA', 'P') else im.convert('RGBA')
                resized = work.resize((new_w, new_h), resample)
                if padded:
                    if resized.mode != 'RGBA':
                        resized = resized.convert('RGBA')
                    out = PILImage.new('RGBA', canvas, (0, 0, 0, 0))
                    out.paste(resized, ((canvas[0] - new_w) // 2, (canvas[1] - new_h) // 2))
                else:
                    out = resized
            else:
                resized = im.convert('RGB').resize((new_w, new_h), resample)
                if padded:
                    out = PILImage.new('RGB', canvas, (255, 255, 255))
                    out.paste(resized, ((canvas[0] - new_w) // 2, (canvas[1] - new_h) // 2))
                else:
                    out = resized
            save_kw = {'dpi': (dpi_val, dpi_val)}
            if kind == 'png':
                save_kw['format'] = 'PNG'
            else:
                save_kw.update({'format': 'JPEG', 'quality': 95, 'optimize': True})
            out.save(dst_path, **save_kw)
            return {'ok': True, 'kind': kind, 'orig': (orig_w, orig_h),
                    'size': (canvas if padded else out.size), 'padded': padded}
    except Exception as e:
        try:
            if safe_exists(dst_path):
                os.remove(dst_path)
        except OSError:
            pass
        return {'ok': False, 'error': f"{type(e).__name__}: {e}"}


def normalize_convert_format(value):
    """'JPG' / '.jpeg' / 'tiff' → 'jpg' | 'png' | 'webp' | 'bmp' | 'tiff'."""
    v = str(value or '').strip().lower().lstrip('.')
    if v in ('jpeg', 'jpe', 'jfif'):
        v = 'jpg'
    if v in ('tif',):
        v = 'tiff'
    return v if v in CONVERT_FORMATS else 'jpg'


def convert_target_ext(fmt):
    """Расширение файла для формата: 'png' → '.png', 'tiff' → '.tiff'."""
    return CONVERT_TARGET_EXTS[normalize_convert_format(fmt)]


def convert_quality_value(value, default=100):
    """Качество JPG/WebP: целое 1…100 (пусто / мусор → default)."""
    try:
        q = int(str(value).strip())
    except (TypeError, ValueError):
        return default
    return max(1, min(100, q))


def flatten_alpha_on_white(im):
    """Свести картинку к RGB, залив прозрачные места белым (255,255,255).

    Нужно для форматов без альфы (JPG, BMP): иначе прозрачные области
    становились бы чёрными (Pillow при convert('RGB') альфу отбрасывает).
    """
    if im.mode in ('RGBA', 'LA', 'PA') or (im.mode == 'P' and 'transparency' in im.info):
        rgba = im.convert('RGBA')
        bg = PILImage.new('RGB', rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[-1])
        return bg
    return im.convert('RGB')


def convert_image_file(src_path, dst_path, fmt='jpg', quality=100,
                       width=0, height=0, dpi=72):
    """Сохранить изображение из src_path в dst_path в другом формате (Pillow).

    fmt: 'jpg' | 'png' | 'webp' | 'bmp' | 'tiff'.
    Если заданы width/height — СНАЧАЛА изменение размера «в памяти» (те же
    правила, что у resize_image_file: пропорции, вписывание в рамку с полями),
    ЗАТЕМ сохранение в нужном формате — один проход, без временных файлов.

    Прозрачность:
      * JPG / BMP — фон заливается белым (255, 255, 255);
      * PNG / WebP / TIFF — альфа сохраняется, если она была в исходнике.

    Возвращает {'ok': True, 'kind': fmt, 'orig': (w, h), 'size': (w, h),
                'padded': bool, 'alpha': bool, 'resized': bool}
    либо {'ok': False, 'error': 'текст'} — тогда частично записанный
    dst_path удаляется, а исходный файл не тронут.
    """
    if not HAS_PIL:
        return {'ok': False, 'error': 'не установлена библиотека Pillow'}
    fmt = normalize_convert_format(fmt)
    qual = convert_quality_value(quality)
    src_path = long_path(src_path)
    dst_path = long_path(dst_path)
    W, H = parse_px(width), parse_px(height)
    dpi_val = float(parse_px(dpi) or 72)
    keep_alpha_fmt = fmt in ('png', 'webp', 'tiff')
    try:
        with PILImage.open(src_path) as im:
            im.load()
            orig_w, orig_h = im.size
            if orig_w <= 0 or orig_h <= 0:
                return {'ok': False, 'error': 'нулевой размер изображения'}
            has_alpha = (im.mode in ('RGBA', 'LA', 'PA')
                         or 'transparency' in im.info)
            # --- геометрия (как в resize_image_file) ---
            padded = False
            if W > 0 and H > 0:
                scale = min(W / float(orig_w), H / float(orig_h))
                new_w = max(1, min(W, int(round(orig_w * scale))))
                new_h = max(1, min(H, int(round(orig_h * scale))))
                canvas = (W, H)
                padded = (canvas[0] != new_w or canvas[1] != new_h)
            elif W > 0:
                new_w = W
                new_h = max(1, int(round(orig_h * (W / float(orig_w)))))
                canvas = (new_w, new_h)
            elif H > 0:
                new_h = H
                new_w = max(1, int(round(orig_w * (H / float(orig_h)))))
                canvas = (new_w, new_h)
            else:
                new_w, new_h, canvas = orig_w, orig_h, (orig_w, orig_h)
            resized = (new_w, new_h) != (orig_w, orig_h) or padded
            if resized:
                resample = getattr(getattr(PILImage, 'Resampling', PILImage), 'LANCZOS')
                keep_alpha = bool(keep_alpha_fmt and has_alpha)
                base = im.convert('RGBA') if keep_alpha else flatten_alpha_on_white(im)
                fixed = base.resize((new_w, new_h), resample)
                if padded:
                    if keep_alpha:
                        out = PILImage.new('RGBA', canvas, (0, 0, 0, 0))
                    else:
                        out = PILImage.new('RGB', canvas, (255, 255, 255))
                    out.paste(fixed, ((canvas[0] - new_w) // 2,
                                      (canvas[1] - new_h) // 2))
                else:
                    out = fixed
                alpha_out = keep_alpha
            else:
                # размер не меняется — только формат
                if keep_alpha_fmt:
                    if has_alpha:
                        out = im.convert('RGBA')
                        alpha_out = True
                    else:
                        out = im if im.mode in ('RGB', 'L') else im.convert('RGB')
                        alpha_out = False
                else:
                    out = flatten_alpha_on_white(im)      # JPG/BMP — на белом фоне
                    alpha_out = False
            # --- сохранение в целевом формате ---
            if fmt == 'jpg':
                save_kw = {'format': 'JPEG', 'quality': qual,
                           'optimize': True, 'dpi': (dpi_val, dpi_val)}
            elif fmt == 'webp':
                save_kw = {'format': 'WEBP', 'quality': qual, 'method': 4,
                           'dpi': (dpi_val, dpi_val)}
            elif fmt == 'bmp':
                save_kw = {'format': 'BMP'}               # BMP без dpi/quality
            elif fmt == 'tiff':
                save_kw = {'format': 'TIFF', 'dpi': (dpi_val, dpi_val)}
            else:
                save_kw = {'format': 'PNG', 'dpi': (dpi_val, dpi_val)}
            out.save(dst_path, **save_kw)
            return {'ok': True, 'kind': fmt, 'orig': (orig_w, orig_h),
                    'size': tuple(out.size), 'padded': padded,
                    'alpha': alpha_out, 'resized': resized}
    except Exception as e:
        try:
            if safe_exists(dst_path):
                os.remove(dst_path)
        except OSError:
            pass
        return {'ok': False, 'error': f"{type(e).__name__}: {e}"}


# Все поддерживаемые форматы даты.
# Месяц ВСЕГДА в середине — это важно для однозначности.
# Время НЕ поддерживается — только дата.
DATE_FORMATS = [
    # Год-Месяц-День (ISO)
    "%Y-%m-%d",
    "%Y.%m.%d",
    "%Y/%m/%d",
    # День-Месяц-Год (европейский/русский)
    "%d.%m.%Y",
    "%d-%m-%Y",
    "%d/%m/%Y",
]


def parse_date(s):
    """Парсит строку даты в нескольких форматах.
    Возвращает (timestamp, status):
      status = 'empty'   — пустая строка
               'ok'      — успешно
               'too_old' — год < 1900
               'future'  — дата позже «сегодня + 1 год»
               'invalid' — не удалось распознать
    """
    s = s.strip()
    if not s:
        return (None, 'empty')

    parsed = None
    for fmt in DATE_FORMATS:
        try:
            parsed = datetime.datetime.strptime(s, fmt)
            break
        except ValueError:
            continue

    if parsed is None:
        return (None, 'invalid')

    # Проверка диапазона
    year = parsed.year
    if year < DATE_MIN_YEAR:
        return (parsed.timestamp(), 'too_old')

    now = datetime.datetime.now()
    limit = now + datetime.timedelta(days=DATE_FUTURE_GRACE_DAYS)
    if parsed > limit:
        return (parsed.timestamp(), 'future')

    return (parsed.timestamp(), 'ok')


def validate_dates_ui(parent, date_fields):
    """Проверяет список (label, tk.Entry) на корректность дат.
    Возвращает словарь {'label_key': timestamp} или None при ошибке.
    При ошибке показывает диалог и возвращает None.
    """
    result = {}
    for key, entry in date_fields:
        raw = entry.get().strip()
        if not raw:
            continue
        ts, status = parse_date(raw)
        if status == 'empty':
            continue
        if status == 'invalid':
            messagebox.showerror("Ошибка даты",
                f"Не удалось понять дату: «{raw}»\n\n"
                f"Поддерживаются форматы:\n"
                f"  01.01.2025, 01-01-2025, 01/01/2025\n"
                f"  2025.01.01, 2025-01-01, 2025/01/01\n\n"
                f"Месяц всегда в середине.\n"
                f"Исправьте поле или очистите его, чтобы отключить фильтр.",
                parent=parent)
            return None
        if status == 'too_old':
            if not messagebox.askyesno("Очень ранняя дата",
                f"Дата «{raw}» слишком ранняя (до 1900 года).\n\n"
                f"Продолжить с этой датой?",
                parent=parent):
                return None
        if status == 'future':
            if not messagebox.askyesno("Дата из будущего",
                f"Дата «{raw}» позже, чем «сегодня + 1 год».\n\n"
                f"Продолжить с этой датой?",
                parent=parent):
                return None
        result[key] = ts
    return result


# ============================================================
#  ВСПЛЫВАЮЩИЕ ПОДСКАЗКИ
# ============================================================
class ToolTip:
    _current = None

    def __init__(self, widget, text, app_ref):
        self.widget = widget
        self.text = text
        self.app = app_ref
        self.tip_window = None
        self._after_id = None
        widget.bind("<Enter>", self._on_enter, add="+")
        widget.bind("<Leave>", self._on_leave, add="+")
        widget.bind("<ButtonPress>", self._on_leave, add="+")

    def _on_enter(self, event=None):
        if not getattr(self.app, 'tooltips_enabled', True): return
        if self._after_id:
            self.widget.after_cancel(self._after_id)
        self._after_id = self.widget.after(700, self._show)

    def _on_leave(self, event=None):
        if self._after_id:
            try: self.widget.after_cancel(self._after_id)
            except Exception: pass
            self._after_id = None
        self._hide()

    def _show(self):
        if self.tip_window or not self.text: return
        if not getattr(self.app, 'tooltips_enabled', True): return
        try:
            x = self.widget.winfo_rootx() + 20
            y = self.widget.winfo_rooty() + self.widget.winfo_height() + 4
        except Exception: return
        self.tip_window = tw = tk.Toplevel(self.widget)
        tw.wm_overrideredirect(True)
        tw.wm_geometry(f"+{x}+{y}")
        try: tw.attributes("-topmost", True)
        except Exception: pass
        frame = tk.Frame(tw, background="#ffffe0",
                         relief=tk.SOLID, borderwidth=1)
        frame.pack()
        tk.Label(frame, text=self.text, justify=tk.LEFT,
                 background="#ffffe0", foreground="#333",
                 font=("Segoe UI", 9), padx=8, pady=4).pack()

    def _hide(self):
        if self.tip_window:
            try: self.tip_window.destroy()
            except Exception: pass
            self.tip_window = None


# ============================================================
#  ЖУРНАЛ ОПЕРАЦИЙ
# ============================================================
def _journal_file_items(items):
    """Записи journal['files'] в каноническом виде: from/to (+content_changed).

    content_changed = True ставится, когда содержимое файла изменилось
    (ресайз / конвертация формата) — откат предупреждает, что вернёт файл
    уже с изменённым содержимым. Ключ пишется только когда True, поэтому
    старые журналы без него читаются как раньше.
    """
    out = []
    for it in items or []:
        e = {'from': norm(it['from']), 'to': norm(it['to'])}
        if it.get('content_changed'):
            e['content_changed'] = True
        out.append(e)
    return out


def save_journal(data):
    data2 = dict(data)
    data2['files'] = _journal_file_items(data.get('files', []))
    data2['folders'] = [{'from': norm(it['from']), 'to': norm(it['to'])}
                        for it in data.get('folders', [])]
    data2['deleted'] = [{'path': norm(it['path'])}
                        for it in data.get('deleted', [])]
    try:
        with open(JOURNAL_FILE, 'w', encoding='utf-8') as f:
            json.dump(data2, f, ensure_ascii=False, indent=4)
    except Exception as e:
        print(f"Ошибка записи журнала: {e}")


def load_journal():
    if not os.path.exists(JOURNAL_FILE): return None
    try:
        with open(JOURNAL_FILE, 'r', encoding='utf-8') as f:
            j = json.load(f)
        j['files'] = _journal_file_items(j.get('files', []))
        j['folders'] = [{'from': norm(it['from']), 'to': norm(it['to'])}
                        for it in j.get('folders', [])]
        j['deleted'] = [{'path': norm(it['path'])}
                        for it in j.get('deleted', [])]
        return j
    except Exception as e:
        print(f"Ошибка чтения журнала: {e}")
        return None


# ============================================================
#  ДАТЫ ФАЙЛОВ («Создан» / «Изменён»)
# ============================================================
# os.utime() на Windows меняет только «Доступ» и «Изменён», а дата создания
# («Создан») остаётся прежней. А shutil.copy2() наоборот — переносит старый
# «Изменён» на копию (дата создания при этом новая). Из-за этой пары
# «Создан» и «Изменён» у обработанных файлов расходились: одна дата сегодняшняя,
# вторая — от исходного файла. Здесь даты ставятся одинаково и явно, через
# Win32 SetFileTime (ctypes, без внешних пакетов); os.utime — запасной путь.
_KERNEL32 = None
_WINTYPES = None
try:
    if os.name == 'nt':
        import ctypes
        from ctypes import wintypes as _wt
        _KERNEL32 = ctypes.WinDLL('kernel32', use_last_error=True)
        _KERNEL32.CreateFileW.restype = _wt.HANDLE
        _KERNEL32.CreateFileW.argtypes = [
            _wt.LPCWSTR, _wt.DWORD, _wt.DWORD, _wt.LPVOID,
            _wt.DWORD, _wt.DWORD, _wt.HANDLE]
        _KERNEL32.SetFileTime.argtypes = [_wt.HANDLE] + \
            [ctypes.POINTER(_wt.FILETIME)] * 3
        _KERNEL32.CloseHandle.argtypes = [_wt.HANDLE]
        _WINTYPES = _wt
except Exception:                              # не Windows / нет kernel32
    _KERNEL32 = None
    _WINTYPES = None

_FILE_WRITE_ATTRIBUTES = 0x0100               # FILE_WRITE_ATTRIBUTES
_FILE_SHARE_ALL = 0x00000007                  # READ | WRITE | DELETE
_OPEN_EXISTING = 3                            # OPEN_EXISTING
_INVALID_HANDLE = (1 << 64) - 1


def _filetime_from_timestamp(ts):
    """Unix-время (сек) → FILETIME (100-нс интервалы с 1601-01-01)."""
    v = int(round((ts + 11644473600) * 10 ** 7))
    return _WINTYPES.FILETIME(v & 0xFFFFFFFF, v >> 32)


def _win_set_file_times(path, ts):
    """«Создан», «Изменён» и «Доступ» = ts через Win32. True при успехе."""
    if _KERNEL32 is None:
        return False
    try:
        import ctypes
        ft = _filetime_from_timestamp(ts)
        h = _KERNEL32.CreateFileW(str(path), _FILE_WRITE_ATTRIBUTES,
                                  _FILE_SHARE_ALL, None, _OPEN_EXISTING, 0, None)
        if h in (None, 0, -1, _INVALID_HANDLE):
            return False
        try:
            return bool(_KERNEL32.SetFileTime(h, ctypes.byref(ft),
                                              ctypes.byref(ft), ctypes.byref(ft)))
        finally:
            _KERNEL32.CloseHandle(h)
    except Exception:
        return False


def set_file_times_now(path):
    """Проставить файлу «Создан», «Изменён» и «Доступ» = сейчас.

    Основной путь — Win32 SetFileTime: он меняет все три времени, включая дату
    создания. Если Win32 недоступен, остаётся os.utime — тогда обновятся
    «Изменён» и «Доступ», а «Создан» Windows не даёт изменить.
    """
    ts = time.time()
    lp = long_path(path)                 # длинный путь — с префиксом \\?\
    if _win_set_file_times(lp, ts):
        return
    os.utime(lp, (ts, ts))


# ============================================================
#  ЗАГРУЗКА СПИСКОВ
# ============================================================
def load_list_from_txt(path):
    with open(path, 'r', encoding='utf-8', errors='ignore') as f:
        return [line.strip() for line in f if line.strip()]


def load_list_from_csv(path, column=0):
    result = []
    with open(path, 'r', encoding='utf-8', errors='ignore', newline='') as f:
        reader = csv.reader(f)
        for row in reader:
            if len(row) > column:
                v = row[column].strip()
                if v: result.append(v)
    return result


def _xlsx_col_letter(index):
    """Номер колонки (0-based) -> буква Excel: 0 -> 'A', 25 -> 'Z', 26 -> 'AA'."""
    n = int(index) + 1
    letters = ''
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters = chr(ord('A') + rem) + letters
    return letters or 'A'


def _xlsx_col_index(column):
    """Колонка -> индекс (0-based).

    Принимает букву ('A', 'B', ... 'AA'), номер (0 — первая колонка)
    или строку с числом (1 = A — как в Excel). Пустая строка -> 0 ('A').
    """
    if isinstance(column, bool):
        column = int(column)
    if isinstance(column, int):
        return max(0, column)
    s = str(column or '').strip().upper()
    if not s:
        return 0
    if s.isdigit():
        # 1 = A (как в Excel); '0' тоже первая колонка
        return max(0, int(s) - 1)
    idx = 0
    for ch in s:
        if 'A' <= ch <= 'Z':
            idx = idx * 26 + (ord(ch) - ord('A') + 1)
        else:
            raise ValueError(f'Некорректная колонка: {column!r}')
    return idx - 1 if idx > 0 else 0


def get_xlsx_sheets(path):
    """Список имён листов книги .xlsx (в порядке их следования в файле)."""
    if not HAS_OPENPYXL:
        raise ImportError('openpyxl не установлен. Установите: pip install openpyxl')
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def load_list_from_xlsx(path, sheet_name=None, column='A', return_info=False):
    """Чтение списка артикулов из .xlsx с выбором листов и колонок.

    sheet_name:
        None или 'ALL'   — читать все листы книги;
        строка           — имя одного листа;
        список / кортеж  — несколько листов.
    column:
        буква ('A', 'B', ...), номер (0 — первая колонка) — для всех листов;
        dict {имя листа: колонка} — своя колонка для каждого листа
        (листы, которых нет в dict, читаются из колонки 'A').
    return_info:
        True -> (items, info); info = {'file', 'sheets': [{'name','column','count'}], 'total'}.

    Возвращает объединённый список артикулов без дублей.
    """
    if not HAS_OPENPYXL:
        raise ImportError('openpyxl не установлен. Установите: pip install openpyxl')
    wb = load_workbook(path, read_only=True, data_only=True)
    result = []
    seen = set()
    info = {'file': path, 'sheets': [], 'total': 0}
    try:
        all_names = list(wb.sheetnames)
        # --- какие листы читать ---
        if sheet_name is None:
            targets = all_names
        elif isinstance(sheet_name, str):
            if sheet_name.strip().upper() == 'ALL':
                targets = all_names
            elif sheet_name in all_names:
                targets = [sheet_name]
            else:
                raise ValueError(f'Лист «{sheet_name}» не найден. '
                                 f'Есть: {", ".join(all_names)}')
        else:
            wanted = [str(n) for n in sheet_name]
            targets = [n for n in all_names if n in wanted]
            if not targets:
                raise ValueError('Ни один из выбранных листов не найден. '
                                 f'Есть: {", ".join(all_names)}')
        # --- какую колонку брать на каждом листе ---
        cols_map = column if isinstance(column, dict) else None
        for name in targets:
            col_value = cols_map.get(name, 'A') if cols_map is not None else column
            cidx = _xlsx_col_index(col_value)
            ws = wb[name]
            before = len(result)
            for row in ws.iter_rows(values_only=True):
                if row is not None and len(row) > cidx:
                    v = row[cidx]
                    if v is not None:
                        s = str(v).strip()
                        if s and s not in seen:
                            seen.add(s); result.append(s)
            info['sheets'].append({'name': name,
                                   'column': _xlsx_col_letter(cidx),
                                   'count': len(result) - before})
    finally:
        wb.close()
    info['total'] = len(result)
    if return_info:
        return result, info
    return result


def load_list_from_docx(path):
    if not HAS_DOCX:
        raise ImportError('python-docx не установлен. Установите: pip install python-docx')
    doc = Document(path)
    result = []
    if doc.tables:
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    v = cell.text.strip()
                    if v: result.append(v)
    if not result:
        for p in doc.paragraphs:
            v = p.text.strip()
            if v: result.append(v)
    return result


# ============================================================
#  ТЕКСТ СПРАВКИ
# ============================================================
HELP_TEXT = """\
ArtFlow Manager — краткое руководство
═══════════════════════════════════════════════════════════

ОБЩЕЕ
─────
Программа предназначена для массовой обработки папок и
файлов по списку артикулов: сканирование, копирование,
перемещение, переименование и удаление в корзину.

Работает в два этапа:
  1. Сканирование — находит нужные папки и файлы.
  2. Редактор — выполняет действия с результатами.

═══════════════════════════════════════════════════════════

ВЕРХНЯЯ ПАНЕЛЬ
──────────────
  Папка      — корневая папка для сканирования.
  Обзор...   — выбор папки в диалоге.
  ⚙ Настройки — общие настройки программы.
  📖 Справка  — это окно.
  ? О программе — сведения о программе.

═══════════════════════════════════════════════════════════

БЛОК «АУДИТ (СКАНИРОВАНИЕ)»
──────────────────────────
  🔍 Сканировать      — запустить обход папки.
  ⏹ Остановить        — прервать сканирование.
  ⚙ Настройки скана   — открыть параметры поиска.

Под строкой кнопок — информация о текущих настройках скана.

───────────────────────────────────────────────────────────
НАСТРОЙКИ СКАНИРОВАНИЯ
───────────────────────────────────────────────────────────
Шаблон поиска
  Маска имени файла. Примеры:
    *_01         — имена, оканчивающиеся на _01
    *_pr         — имена, оканчивающиеся на _pr
    *.psd        — расширение .psd
    abc*         — начинается с abc
    *test*       — содержит test

  ЧИСЛОВОЙ РЕЖИМ для масок вида *_NN (NN — 1-3 цифры):
    *_01 находит _01, _1 и _001 — номер сравнивается как число,
    а не как текст. Хвост-вариант после номера не учитывается:
    файл _02_2 считается файлом _02, _05_1 — файлом _05.
    Имя папки служит якорем: 280.jpg в папке 271 к номеру 01
    не относится и не найдётся.
    Включается и выключается в настройках скана галочкой
    «Считать 1 = 01, _02_2 = _02» (по умолчанию ВКЛ).
    Прочие маски (*_pr, *.psd, abc*, *test*) работают как раньше.

Расширения
  Все файлы          — без фильтра.
  Только изображения — jpg, png, webp, bmp, gif, tiff.
  Только .jpg/.jpeg  — только эти два.
  Только .png        — только png.
  Свои расширения... — список через запятую.

Сравнение с другим шаблоном
  Позволяет найти папки, где есть файлы одного шаблона,
  но нет файлов другого. Примеры:
    Есть *_pr, НЕТ *_01
    Есть *_01, НЕТ *_pr

Без сравнения — что показывать
  Где они ЕСТЬ    — показывать папки, где найден шаблон.
  Где их НЕТ      — показывать папки БЕЗ шаблона.

Что искать (настройки скана, блок «Искать:»)
  Папки (по шаблону, как раньше) — обычный скан по шаблону.
  Файлы (по списку артикулов) — в папке и подпапках обходятся ВСЕ
    файлы; артикул файла — префикс имени до первого «_» или пробела:
    67256.PNG → 67256, 67256 1.PNG → 67256, 67256_pr.jpg → 67256.
    Файл попадает в результат, если его артикул есть в списке
    (галочка «Использовать фильтр по списку артикулов»); шаблон
    поиска в этом режиме не применяется, расширения — применяются.
  Папки и файлы — папки по шаблону ПЛЮС файлы по списку артикулов
    (файлы добавляются для папок, не попавших в результат как папки).
  В отчёте скана выводится «Найдено файлов: N» и список файлов.
  Выбор хранится в settings.json: scan_settings.scan_target
  ('folders' | 'files' | 'both', по умолчанию 'folders').

Фильтр по списку артикулов
  Ограничивает поиск только теми артикулами, которые есть
  в списке. Список можно:
    • вставить руками;
    • загрузить из .txt (одна строка — один артикул);
    • загрузить из .csv (укажите номер столбца);
    • загрузить из .xlsx — в панели «Excel: листы и колонки»
      выбираются листы книги («Все листы» или отдельные листы
      в списке) и колонка (буква Excel: A, B, C …). Если снять
      галочку «Одинаковые колонки на всех листах», для каждого
      листа можно указать свою колонку. Выбор сохраняется
      в settings.json (article_list_settings);
    • загрузить из .docx (из таблиц или абзацев).

  Режим совпадения:
    Точное   — имя папки полностью совпадает с артикулом.
    Содержит — артикул является частью имени папки.

═══════════════════════════════════════════════════════════

БЛОК «РЕДАКТОР»
───────────────
Источник
  Отмеченное из таблицы скана — работаем с выбранными
    папками из результатов скана.
  Папка вручную — указать папку для обработки без скана.

  📋 Открыть таблицу — отметить папки для обработки.

───────────────────────────────────────────────────────────
РАБОТА С ПАПКАМИ
───────────────────────────────────────────────────────────
  Галочка «Обрабатывать папки» — включить обработку самих
  папок (переименование / копирование / перемещение /
  удаление).

  Действие:
    Копировать       — создаётся копия папки.
    Переместить      — папка переезжает в новое место.
    Удалить (в корзину) — папка целиком удаляется в Корзину.

  Изменить имя:
    Заменить [X] на [Y] — все вхождения X заменяются на Y.
    Если оставить поле «на» пустым — подстрока удаляется.
    Если поле «Заменить» пустое, а «на» заполнено —
      подстрока добавляется в начало или в конец имени.

───────────────────────────────────────────────────────────
РАБОТА С ФАЙЛАМИ ВНУТРИ
───────────────────────────────────────────────────────────
  Галочка «Обрабатывать файлы» — включить обработку файлов
  внутри папок.

  Что:
    Все файлы         — обрабатывать все.
    Файлы по фильтру  — только соответствующие фильтру
                        (расширения, маска, размер, даты).

  Действие — как для папок (копировать / переместить /
  удалить).

  Изменить имя — как для папок.

  НОРМАЛИЗОВАТЬ НОМЕР (галочка под «Изменить имя»):
    Приводит номер в имени файла к двузначному виду:
      _1   → _01        _001 → _01        _5_1 → _05_1
    Вариант после номера сохраняется: _02_2 → _02_2
    (номер уже правильный — имя не меняется).
    Имя должно разбираться как <имя папки>_<номер>[_<вариант>];
    прочие файлы (19159_pr.jpg, 280.jpg в папке 271) не трогаются.
    Поле «только №» — нормализовать один номер (пусто — все).
    Кнопка «👁 Предпросмотр» пишет в журнал «было → станет»,
    ничего не меняя на диске.
    Если новое имя уже занято — файл пропускается (без перезаписи),
    даже если галочка «Пропускать существующие» снята.
    Работает ВМЕСТО «Заменить … на …»: при включённой нормализации
    те поля блокируются. Откат работает как обычно (через журнал).

  ОБНУЛИТЬ ИМЯ ДО АРТИКУЛА (галочка под «Нормализовать номер»):
    Убирает из имени файла все хвосты — остаётся только артикул:
      67256_1.PNG → 67256.PNG      67256_pr.PNG → 67256.PNG
      67256 1.PNG → 67256.PNG      артикул = имя папки или префикс имени
    Файл 67256.PNG (уже материнский) не трогается — он считается
    в отчёте как «Уже материнские».
    Если новое имя уже занято — файл ПРОПУСКАЕТСЯ (конфликт имён):
    не перезаписывается и «_2» не добавляется, даже если галочка
    «Пропускать существующие» снята.
    Перед запуском показывается окно «Обнуление имён — карта
    конфликтов»: сколько артикулов с конфликтами, какие файлы
    претендуют на одно имя и сколько будет пропущено.
    Кнопки «Продолжить» / «Отмена» («Отмена» — операция не идёт).
    В отчёте редактора появляется блок «ОБНУЛЕНИЕ ИМЁН»:
    Переименовано: X · Пропущено (конфликт): Y · Уже материнские: Z.
    В CSV такие строки имеют действие «обнулить».

  ДУБЛИРОВАТЬ ФАЙЛ С СУФФИКСАМИ/ПРЕФИКСАМИ (галочка ниже):
    Для каждого файла создаются копии с указанными суффиксами:
      суффиксы «_01, _pr»  →  67246_01.png, 67246_pr.png
      префикс «new_»       →  new_67246_01.png, new_67246_pr.png
    Содержимое копий одинаковое (как у исходного файла).
    Суффиксы перечисляются через запятую; поле «Префикс» —
    необязательное (добавляется в начало имени копии).
    Галочка «Удалить исходный файл» — после создания копий
    исходный файл уходит в Корзину Windows (send2trash).
    Копии учитывают «Раскладывать по папкам артикулов» и ресайз
    (если он включён — копии тоже изменяются в размере).
    Если суффиксы не заданы — предупреждение, операция не идёт.
    Опции «Обнулить имя» и «Дублировать с суффиксами» —
    взаимоисключающие (активна одна).

  КОНВЕРТИРОВАТЬ ФОРМАТ (галочка в блоке «Работа с файлами внутри»):
    Изображения пересохраняются в выбранный формат:
      jpg, png, webp, bmp, tiff   (список «В формат:», по умолчанию jpg)
    Поле «Качество JPG (1–100)» — сжатие для JPG и WebP (по умолчанию 100).
    Галочка «Удалить исходный после конвертации» — после успешной
    конвертации исходный файл уходит в Корзину Windows (send2trash).
    Файл, который УЖЕ в целевом формате, не конвертируется — он
    копируется/перемещается как обычно (имя не меняется).
    PSD НЕ конвертируется — пропускается с пометкой в журнале.
    Прозрачность: PNG → JPG/BMP — фон заливается белым (255,255,255);
    для PNG/WebP/TIFF альфа сохраняется, если она была в исходнике.
    Ресайз + конвертация: сначала изменение размера «в памяти», затем
    сохранение в нужный формат (один проход, без временных файлов).
    БИТЫЙ ФАЙЛ (ошибка Pillow — файл им не читается): файл НЕ копируется,
    НЕ переименовывается и НЕ удаляется — остаётся как есть, целевой файл
    не создаётся. В журнале:
      [~] Пропущен: битый файл (не читается Pillow): <имя> — <ошибка>
    В отчёте — отдельная группа «Битые файлы» (не «Ошибки»: видно, что
    проблема в самом файле, а не в программе), в итоге — строка
    «Битые файлы: N». То же правило действует и для «Изменять размер
    изображений» (PNG/JPG): битый файл не копируется.
    Файл не копируется сам в себя: если цель совпала с исходником
    (например, «В другую папку», а целевая папка = папка-источник и имя
    не менялось) — копирования нет, в журнале
    «[~] Файл уже на месте: <имя>», ошибкой это не считается.
    При действии «Переместить» + ресайз/конвертация исходный файл
    уходит в Корзину Windows (send2trash), а не удаляется молча.
    Работает вместе с раскладкой по папкам артикулов, суффиксами/
    префиксами имени и структурой подпапок.
    Взаимоисключающе с «Обнулить имя до артикула» и «Дублировать файл
    с суффиксами/префиксами» (активна одна из трёх опций); при действии
    «Удалить» конвертация заблокирована.
    В отчёте: строка «Конвертировано в <ФОРМАТ>: N, удалено исходных: M».
    В CSV такие строки имеют действие «конвертировать».
    Требуется библиотека Pillow (в .exe уже входит).

  ВАЖНО: если папка выбрана на удаление, файлы внутри не
  обрабатываются — они удалятся вместе с папкой.

───────────────────────────────────────────────────────────
ФИЛЬТР ФАЙЛОВ (для режима «Файлы по фильтру»)
───────────────────────────────────────────────────────────
  Расширения    — список через запятую (.jpg, .png).
  Маска         — шаблон имени (*_01, IMG_*).
  Размер КБ     — минимальный и максимальный (в килобайтах).
  Дата создания — от и до.
  Дата изменения — от и до.

  ФОРМАТЫ ДАТ (только дата, без времени):
    01.01.2025, 01-01-2025, 01/01/2025
    2025.01.01, 2025-01-01, 2025/01/01

  Месяц ВСЕГДА в середине. Разделитель — точка, дефис
  или слэш (единый для всей даты).

  Можно смешивать форматы в разных полях: например,
  «от» = 01.01.2025, «до» = 2025-12-31 — оба распознаются.

  Проверки:
    • Если дату не удалось понять — программа сообщит
      об ошибке и не запустит операцию.
    • Если год раньше 1900 — предупреждение.
    • Если дата позже «сегодня + 1 год» — предупреждение.

───────────────────────────────────────────────────────────
КУДА (общее для папок и файлов)
───────────────────────────────────────────────────────────
  В другую папку — указать путь назначения.
  В ту же папку  — работать на месте (только для
                   переименования).

  Если «В ту же папку» + Копировать/Переместить без
  изменения имени — действие запрещено (копия себя же),
  КРОМЕ случая, когда включено «Обновлять дату файлов».

───────────────────────────────────────────────────────────
ОПЦИИ
───────────────────────────────────────────────────────────
  Пропускать существующие — не перезаписывать файлы и
    папки, которые уже есть в целевой папке.
  Обновлять дату файлов — после операции проставить файлам
    текущие «Создан» и «Изменён» (и при копировании папок —
    файлам внутри подпапок). Если имя не меняется и выбрано
    «В ту же папку» — просто обновит дату файлов на месте.
  Сохранять структуру подпапок — при копировании файлов
    в другую папку сохранять вложенность.

  ВЗАИМОИСКЛЮЧАЮЩИЕ ОПЦИИ: «Сохранять структуру подпапок»
  и «Раскладывать файлы по папкам артикулов» вместе не
  работают — когда включена одна, вторая серая и снята.

───────────────────────────────────────────────────────────
ПОДГОТОВКА ИЗОБРАЖЕНИЙ (только для «В другую папку»)
───────────────────────────────────────────────────────────
  Раскладывать файлы по папкам артикулов:
    <целевая папка>\\<артикул>\\<файл>
    Артикул — имя папки-источника или префикс имени файла.
    Взаимоисключающе с «Сохранять структуру подпапок».

  Копировать только дубликаты в _duplicates/:
    Дубликат — артикул, у которого больше одного файла
    (с учётом фильтра файлов, в т.ч. фильтра по расширению).
      67256.PNG + 67256 1.PNG  →  артикул 67256 (2 файла)
    Копируются только файлы таких артикулов:
      <целевая папка>\\_duplicates\\<файлы>
    вместе с раскладкой по артикулам:
      <целевая папка>\\_duplicates\\<артикул>\\<файлы>
    Не работает при «Удалить». В журнал пишется строка
    «Дубликаты артикулов (PNG): N арт. (список: …)» и итог
    «Дубликаты: N артикулов, M файлов скопировано».

  Изменять размер изображений (PNG/JPG) — пропорции
    сохраняются; PSD не изменяется (копируется как есть).
    Битый файл (Pillow его не прочитал) не копируется — пропускается
    с пометкой в журнале и попадает в группу отчёта «Битые файлы».
    Требуется библиотека Pillow (необязательная).

═══════════════════════════════════════════════════════════

ОКНО «РЕЗУЛЬТАТЫ ОПЕРАЦИИ. ДАЛЬНЕЙШЕЕ ДЕЙСТВИЕ»
────────────────────────────────────────────────
  Открывается автоматически после операции и по кнопке
  «📋 Результаты» на вкладке «Редактор — отчёт».

  Окно строится по ГРУППАМ отчёта (чего в операции не было —
  той группы нет):
    Дубликаты       — артикул, у которого больше одного файла;
    Файлы _pr       — файлы с суффиксом _pr;
    Одиночные       — артикул ровно с одним файлом;
    Обнуление имён  — итог опции «Обнулить имя до артикула»
                      (текст без файлов);
    Длинные пути    — файлы на длинных путях (WinError -2147024809);
    Битые файлы     — файлы, которые не прочитала библиотека Pillow
                      (в целевую папку они не копировались);
    Ошибки          — прочие ошибки.

  Кнопки на каждую группу:
    «Скопировать в папку…»   — копирует файлы группы в выбранную папку;
    «Переместить в папку…»   — переносит файлы группы в выбранную папку;
    «Удалить (в корзину)»    — удаляет файлы группы в Корзину Windows;
    «Оставить без изменений» — ничего не делать.
  Действия применяются к ЦЕЛЕВЫМ файлам операции (тем, что лежат
  в целевой папке). Если имя в выбранной папке уже занято — копия
  получит имя «файл (2).ext» (без перезаписи).
  Для групп «Ошибки», «Длинные пути» и «Битые файлы» кнопок действий НЕТ —
  в них нет файлов в целевой папке, показывается только текст.
  Группа без файлов (итог «Обнуление имён») — тоже без кнопок.
  Нет групп для действий — окно сообщает «Нет групп для действий».

═══════════════════════════════════════════════════════════

ДЛИННЫЕ ПУТИ (WinError -2147024809)
───────────────────────────────────
  Windows по умолчанию не открывает пути длиннее 260 символов:
  «WinError -2147024809: Параметр задан неверно». В программе
  это обрабатывается автоматически:
    • для файловых операций путь получает префикс \\\\?\\ (с 248
      символов) — ограничение снимается;
    • удаление в Корзину: send2trash → короткое 8.3-имя →
      перенос в %TEMP%\artflow_trash и удаление оттуда;
      при переносе через %TEMP% в restore_map.json (рядом с
      программой) пишется, куда вернуть файл: временное имя
      «af_<время>_<pid>.<расширение>» → исходный путь;
    • скан обходит деревья глубже 260 символов;
    • такие файлы попадают в отдельную группу отчёта
      «Длинные пути» (жёлтая), а НЕ в «Ошибки».
    • если файл удалён через %TEMP%, «Восстановить» из Корзины
      вернёт его в %TEMP%\artflow_trash — оттуда файл переносят
      на прежнее место по карте restore_map.json.

  Что делать, если файл всё же не обработан:
    1) сократите путь — перенесите корень обработки ближе к корню
       диска (например, C:\\Work вместо глубокой вложенности);
    2) включите в Windows поддержку длинных путей
       (LongPathsEnabled = 1, Policy Editor / реестр);
    3) проверьте, что путь к целевой папке тоже короткий.

═══════════════════════════════════════════════════════════

АДАПТИВНАЯ ВЁРСТКА
──────────────────
  Левая панель редактора лежит в прокручиваемой области, поэтому
  новые строки настроек не «уезжают» за пределы окна.
  Блок «Дублировать файл с суффиксами/префиксами» перестраивается
  под ширину окна: «широкий» → «средний» → «узкий» (поля переносятся
  на отдельные строки, а не обрезаются справа). Длинные подсказки
  переносятся по ФАКТИЧЕСКОЙ ширине строки; при перетаскивании
  разделителя панелей и сужении окна текст остаётся читаемым.
  Если места в строке совсем мало (< 200 px), перенос снимается —
  подсказка идёт одной строкой.

═══════════════════════════════════════════════════════════

КНОПКИ ЗАПУСКА
──────────────
  ▶ Применить — выполнить операцию.
  ⏹ Остановить — прервать операцию.
  ↶ Отменить последнюю операцию — откатить последнюю
    операцию (по журналу last_operation.json).

═══════════════════════════════════════════════════════════

ПАНЕЛЬ ЛОГОВ СПРАВА
───────────────────
  Две вкладки: «Сканирование — отчёт» и «Редактор — отчёт».
  Разделитель между редактором и логами можно тянуть мышью.

  Кнопки «Очистить» и «💾 Сохранить отчёт» — управление
  каждым логом отдельно.

  Длинные строки (пути) переносятся по ширине окна —
  горизонтальной «простыни» нет.

  Цвета строк журнала:
    красный  — ошибки ([!], «Ошибка», «Ошибок: N» при N > 0);
    зелёный  — успешные операции ([+], [✓], [↶], «Готово»);
    жёлтый   — дубликаты артикулов (строки со словом
               «Дубликат…» и группы «Дубликаты» / «Файлы _pr»).

  Структура отчёта (вкладка «Редактор — отчёт»):
    В конце операции печатается блок «РЕЗУЛЬТАТЫ ОПЕРАЦИИ»
    по группам — одна строка на артикул, файлы в скобках:
      67256 (67256.PNG, 67256 1.PNG, 67256_pr.PNG)
    Группы определяются по факту: «Дубликаты» (артикул —
    несколько файлов), «Файлы _pr», «Одиночные» (артикул
    с одним файлом), «Ошибки». Чего не было — той группы нет.

  Кнопка «📊 Сохранить в CSV» — сохраняет структуру отчёта
  в CSV: группа, артикул, файл, действие, размер/ошибка.

  Кнопка «📋 Результаты» (и автоматически после операции) —
  окно «Результаты операции. Дальнейшее действие»: для
  каждой группы — кнопки «Скопировать в папку…»,
  «Переместить в папку…», «Удалить (в корзину)»,
  «Оставить без изменений». Действия применяются к файлам
  в целевой папке (целевые пути операции). Если групп нет —
  окно не показывается («Нет групп для действий»).

═══════════════════════════════════════════════════════════

ЛОГИКА РАБОТЫ
─────────────
  1. Папка → Обзор → выбрать корень.
  2. Настроить скан (маска, расширения, опции).
  3. 🔍 Сканировать.
  4. Открыть таблицу → отметить нужные папки.
  5. Настроить редактор (источник, действие, куда).
  6. ▶ Применить.
  7. При необходимости — ↶ Отменить.

При обработке СНАЧАЛА применяются действия к файлам внутри,
ЗАТЕМ — к самим папкам.

  Если включены И «Папки», И «Файлы» (файлы не удаляются),
  файлы раскладывает шаг «Файлы», а шаг «Папки» только
  создаёт папку (и подпапки, если включено «Сохранять
  структуру подпапок»). Файлы верхнего уровня повторно
  НЕ копируются — иначе содержимое попадало бы в целевую
  папку дважды.

═══════════════════════════════════════════════════════════

ОТКАТ ОПЕРАЦИИ
──────────────
  Программа ведёт журнал всех операций (last_operation.json).
    • Копирование   → удаляет созданные копии.
    • Перемещение   → возвращает объекты на место.
    • Удаление      → НЕ ОТКАТЫВАЕТСЯ, восстановите
                       вручную из Корзины Windows.
  Файлы с ИЗМЕНЁННЫМ содержимым (ресайз / конвертация формата,
  «Переместить» + ресайз/конвертация) возвращаются с уже
  изменённым содержимым — исходное содержимое не восстановить.
  В журнале такие файлы помечаются флагом content_changed,
  и откат предупреждает об этом в диалоге.
  После успешного отката журнал очищается.

═══════════════════════════════════════════════════════════

ГОРЯЧИЕ КЛАВИШИ
───────────────
  Ctrl+C / Ctrl+Insert — копировать выделенное.
  Ctrl+V / Shift+Insert — вставить.
  Ctrl+X / Shift+Delete — вырезать.
  Ctrl+A — выделить всё.
  ПКМ — контекстное меню в полях ввода.

═══════════════════════════════════════════════════════════

ВСПЛЫВАЮЩИЕ ПОДСКАЗКИ
─────────────────────
  При наведении мыши на элементы управления появляются
  краткие пояснения. Отключить/включить можно в ⚙ Настройках.

═══════════════════════════════════════════════════════════

© 2026 NikiFils
"""


# ============================================================
#  ОКНО СПРАВКИ
# ============================================================
class HelpDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title(f"Справка — {APP_NAME}")
        self.geometry("720x640")
        self.minsize(500, 400)
        self.transient(parent)

        head = tk.Frame(self)
        head.pack(fill=tk.X, padx=10, pady=(10, 4))
        tk.Label(head, text="📖 Справка", font=("Segoe UI", 14, "bold"),
                 fg="#2e7d32").pack(side=tk.LEFT)
        tk.Label(head, text=f"   {APP_NAME} v{APP_VERSION}",
                 font=("Segoe UI", 10), fg="#666").pack(side=tk.LEFT, pady=(4, 0))

        ttk.Separator(self, orient='horizontal').pack(fill=tk.X, padx=10, pady=(0, 6))

        text_frame = tk.Frame(self)
        text_frame.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)

        self.text = scrolledtext.ScrolledText(
            text_frame, wrap=tk.WORD, font=("Consolas", 10),
            bg="#fafafa", fg="#222", padx=12, pady=8)
        self.text.pack(fill=tk.BOTH, expand=True)
        self.text.insert(1.0, HELP_TEXT)
        self.text.config(state=tk.DISABLED)

        btn = tk.Frame(self)
        btn.pack(fill=tk.X, side=tk.BOTTOM, pady=10, padx=10)
        tk.Button(btn, text="Закрыть", command=self.destroy,
                  font=("Segoe UI", 10), padx=15, pady=4,
                  bg="#e1f5fe").pack(side=tk.RIGHT)

        self.bind('<Escape>', lambda e: self.destroy())

        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")


# ============================================================
#  О ПРОГРАММЕ
# ============================================================
class AboutDialog(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("О программе")
        self.geometry("520x560")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()

        head = tk.Frame(self)
        head.pack(fill=tk.X, padx=20, pady=(20, 5))
        tk.Label(head, text=APP_NAME, font=("Segoe UI", 16, "bold"),
                 fg="#2e7d32").pack(anchor=tk.W)
        tk.Label(head, text=f"Версия {APP_VERSION}", font=("Segoe UI", 11),
                 fg="#555").pack(anchor=tk.W, pady=(2, 0))

        ttk.Separator(self, orient='horizontal').pack(fill=tk.X, padx=20, pady=10)

        desc_frame = tk.Frame(self)
        desc_frame.pack(fill=tk.X, padx=20)
        tk.Label(desc_frame, text=APP_DESCRIPTION,
                 font=("Segoe UI", 10), justify=tk.LEFT, anchor=tk.W
                 ).pack(anchor=tk.W)

        tk.Label(self, text="Возможности:",
                 font=("Segoe UI", 10, "bold")).pack(anchor=tk.W, padx=20, pady=(12, 4))
        feat_frame = tk.Frame(self)
        feat_frame.pack(fill=tk.X, padx=30)
        for line in APP_FEATURES:
            tk.Label(feat_frame, text=line, font=("Segoe UI", 9),
                     fg="#333", anchor=tk.W, justify=tk.LEFT).pack(anchor=tk.W)

        ttk.Separator(self, orient='horizontal').pack(fill=tk.X, padx=20, pady=12)
        tk.Label(self, text=APP_COPYRIGHT, font=("Segoe UI", 9),
                 fg="#777").pack(anchor=tk.W, padx=20)

        btn = tk.Frame(self)
        btn.pack(fill=tk.X, side=tk.BOTTOM, pady=15, padx=20)
        tk.Button(btn, text="OK", command=self.destroy,
                  font=("Segoe UI", 10), padx=20, pady=5,
                  bg="#e1f5fe").pack(side=tk.RIGHT)

        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

        self.bind('<Return>', lambda e: self.destroy())
        self.bind('<Escape>', lambda e: self.destroy())


# ============================================================
#  ДИАЛОГ СПИСКА АРТИКУЛОВ
# ============================================================
class ArticleListDialog(tk.Toplevel):
    def __init__(self, parent, current_list, current_match, current_settings=None):
        super().__init__(parent)
        self.title('Список артикулов')
        self.geometry('780x820')
        self.minsize(720, 700)
        self.transient(parent); self.grab_set()
        self.result = None
        self.match_mode = tk.StringVar(value=current_match)
        # Выбор листов/колонок Excel (settings.json -> article_list_settings)
        self.list_settings = normalize_article_list_settings(current_settings)
        self.xlsx_file = self.list_settings.get('file', '')
        self.xlsx_sheets = []            # имена листов открытого файла
        self.col_vars = {}               # имя листа -> StringVar (своя колонка)
        self.all_sheets_var = tk.BooleanVar(value=self.list_settings.get('all_sheets', True))
        self.same_cols_var = tk.BooleanVar(value=self.list_settings.get('same_columns', True))
        self.column_var = tk.StringVar(value=self.list_settings.get('column', 'A') or 'A')
        self._build(); self._load(current_list)
        # Если в настройках сохранён Excel-файл — показать его листы и выбор
        if self.xlsx_file and safe_exists(self.xlsx_file) and HAS_OPENPYXL:
            try:
                self._show_xlsx_sheets(self.xlsx_file)
                for i, name in enumerate(self.xlsx_sheets):
                    if name in (self.list_settings.get('sheets', []) or []):
                        self.lb_sheets.selection_set(i)
                for name, col in (self.list_settings.get('columns', {}) or {}).items():
                    self._col_var(name).set(col)
                self._on_xlsx_options_changed()
            except Exception:
                self._reset_xlsx_panel()
        else:
            self._reset_xlsx_panel()
        self.protocol('WM_DELETE_WINDOW', self._cancel)
        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f'+{x}+{y}')

    def _build(self):
        # Кнопки пакуем первыми с side=BOTTOM, чтобы их не сжимало
        btn = tk.Frame(self); btn.pack(fill=tk.X, side=tk.BOTTOM, pady=10, padx=10)
        tk.Button(btn, text='Отмена', command=self._cancel, width=12).pack(side=tk.RIGHT, padx=5)
        tk.Button(btn, text='OK', command=self._ok, width=12, bg='#e1f5fe').pack(side=tk.RIGHT)
        self.lbl_count = tk.Label(self, text='', anchor=tk.W, fg='#333', font=('Segoe UI', 9))
        self.lbl_count.pack(fill=tk.X, side=tk.BOTTOM, padx=10, pady=(4, 2))
        top = tk.Frame(self); top.pack(fill=tk.X, padx=10, pady=(10, 0))
        tk.Label(top, text='Вставьте список — один артикул на строку:',
                 font=('Segoe UI', 9, 'bold')).pack(anchor=tk.W)
        self.text = scrolledtext.ScrolledText(self, wrap=tk.NONE, font=('Consolas', 10), height=8)
        self.text.pack(fill=tk.BOTH, expand=True, padx=10, pady=4)
        bar = tk.Frame(self); bar.pack(fill=tk.X, padx=10, pady=2)
        tk.Button(bar, text='📁 .txt', command=lambda: self._load_file('txt'), width=12).pack(side=tk.LEFT, padx=2)
        tk.Button(bar, text='📊 .csv', command=lambda: self._load_file('csv'), width=12).pack(side=tk.LEFT, padx=2)
        tk.Button(bar, text='📗 .xlsx', command=lambda: self._load_file('xlsx'), width=12).pack(side=tk.LEFT, padx=2)
        tk.Button(bar, text='📘 .docx', command=lambda: self._load_file('docx'), width=12).pack(side=tk.LEFT, padx=2)
        tk.Button(bar, text='🗑 Очистить', command=self._clear, width=12).pack(side=tk.LEFT, padx=2)
        opt = tk.Frame(self); opt.pack(fill=tk.X, padx=10, pady=4)
        tk.Label(opt, text='Совпадение:', font=('Segoe UI', 9, 'bold')).pack(side=tk.LEFT)
        tk.Radiobutton(opt, text='Точное', variable=self.match_mode, value='exact').pack(side=tk.LEFT, padx=6)
        tk.Radiobutton(opt, text='Содержит', variable=self.match_mode, value='contains').pack(side=tk.LEFT, padx=6)
        tk.Label(opt, text='(если артикул является частью названия папки)',
                 fg='#888', font=('Segoe UI', 7)).pack(side=tk.LEFT, padx=8)
        self._build_xlsx_panel()
        self.text.bind('<KeyRelease>', lambda e: self._update_count())
        self.text.bind('<<Paste>>', lambda e: self.after(50, self._update_count))

    # ---------- Панель «Excel: листы и колонки» ----------
    def _build_xlsx_panel(self):
        panel = tk.LabelFrame(self, text='Excel: листы и колонки источника',
                              font=('Segoe UI', 9, 'bold'), padx=8, pady=4)
        panel.pack(fill=tk.X, padx=10, pady=(2, 4))
        self.lbl_xlsx_file = tk.Label(panel, text='Файл не выбран',
                                      anchor=tk.W, justify=tk.LEFT, wraplength=720,
                                      fg='#555', font=('Segoe UI', 8))
        self.lbl_xlsx_file.pack(fill=tk.X)
        row_top = tk.Frame(panel); row_top.pack(fill=tk.X, pady=(4, 2))
        self.chk_all_sheets = tk.Checkbutton(
            row_top, text='Все листы', variable=self.all_sheets_var,
            command=self._on_xlsx_options_changed, font=('Segoe UI', 9, 'bold'))
        self.chk_all_sheets.pack(side=tk.LEFT)
        tk.Label(row_top, text='   Колонка:', font=('Segoe UI', 9)).pack(side=tk.LEFT)
        self.entry_column = tk.Entry(row_top, textvariable=self.column_var, width=6,
                                     font=('Consolas', 10))
        self.entry_column.pack(side=tk.LEFT, padx=4)
        tk.Label(row_top, text='(буква Excel: A, B, C …)',
                 fg='#888', font=('Segoe UI', 7)).pack(side=tk.LEFT, padx=4)
        tk.Label(panel, text='Листы книги (Ctrl — несколько):',
                 fg='#444', font=('Segoe UI', 8)).pack(anchor=tk.W, pady=(2, 0))
        lb_wrap = tk.Frame(panel); lb_wrap.pack(fill=tk.X)
        self.lb_sheets = tk.Listbox(lb_wrap, height=4, selectmode=tk.EXTENDED,
                                    font=('Segoe UI', 9), exportselection=False)
        self.lb_sheets.pack(side=tk.LEFT, fill=tk.X, expand=True)
        sb = tk.Scrollbar(lb_wrap, orient=tk.VERTICAL, command=self.lb_sheets.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.lb_sheets.config(yscrollcommand=sb.set)
        self.lb_sheets.bind('<<ListboxSelect>>', lambda e: self._on_xlsx_options_changed())
        self.chk_same_cols = tk.Checkbutton(
            panel, text='Одинаковые колонки на всех листах',
            variable=self.same_cols_var, command=self._on_xlsx_options_changed,
            font=('Segoe UI', 9))
        self.chk_same_cols.pack(anchor=tk.W, pady=(2, 0))
        self.frame_cols = tk.Frame(panel)
        self.frame_cols.pack(fill=tk.X, pady=(2, 0))
        row_btn = tk.Frame(panel); row_btn.pack(fill=tk.X, pady=(4, 0))
        tk.Button(row_btn, text='🔄 Загрузить из Excel',
                  command=self._reload_xlsx).pack(side=tk.LEFT)
        tk.Button(row_btn, text='✖ Сбросить выбор Excel',
                  command=self._reset_xlsx_panel).pack(side=tk.LEFT, padx=6)
        # Текстовый индикатор чтения Excel: «⏳ Чтение Excel…» → «✅ Загружено: N артикулов»
        self.xlsx_status_var = tk.StringVar(value='')
        self.lbl_xlsx_status = tk.Label(panel, textvariable=self.xlsx_status_var,
                                        anchor=tk.W, fg='#555',
                                        font=('Segoe UI', 8))
        self.lbl_xlsx_status.pack(fill=tk.X, pady=(3, 0))
        self._on_xlsx_options_changed()

    def _set_xlsx_status(self, text, color='#555'):
        """Показать статус чтения Excel и сразу перерисовать диалог."""
        if hasattr(self, 'xlsx_status_var'):
            self.xlsx_status_var.set(text)
            if hasattr(self, 'lbl_xlsx_status'):
                self.lbl_xlsx_status.config(fg=color)
        try:
            self.update_idletasks()
        except Exception:
            pass

    def _reset_xlsx_panel(self):
        self.xlsx_file = ''
        self.xlsx_sheets = []
        self.col_vars = {}
        if hasattr(self, 'lb_sheets'):
            self.lb_sheets.config(state=tk.NORMAL)
            self.lb_sheets.delete(0, tk.END)
        if hasattr(self, 'lbl_xlsx_file'):
            self.lbl_xlsx_file.config(text='Файл не выбран (список не из Excel)')
        self._set_xlsx_status('')
        self._on_xlsx_options_changed()

    def _show_xlsx_sheets(self, fp):
        """Заполнить список листов для выбранного файла .xlsx."""
        self._set_xlsx_status('⏳ Чтение Excel…', '#0b6')
        names = get_xlsx_sheets(fp)
        if not names:
            raise ValueError('В книге нет листов')
        self.xlsx_file = fp
        self.xlsx_sheets = names
        # у Listbox в состоянии DISABLED вставка не работает — включаем
        self.lb_sheets.config(state=tk.NORMAL)
        self.lb_sheets.delete(0, tk.END)
        for name in names:
            self.lb_sheets.insert(tk.END, name)
        self.lbl_xlsx_file.config(
            text=f'Файл: {os.path.basename(fp)}  ({len(names)} лист(ов))')

    def _selected_sheet_names(self):
        return [self.xlsx_sheets[i] for i in self.lb_sheets.curselection()
                if 0 <= i < len(self.xlsx_sheets)]

    def _target_sheets(self):
        if not self.xlsx_sheets:
            return []
        if self.all_sheets_var.get():
            return list(self.xlsx_sheets)
        return self._selected_sheet_names()

    def _col_var(self, sheet):
        var = self.col_vars.get(sheet)
        if var is None:
            default_col = ((self.list_settings.get('columns', {}) or {}).get(sheet)
                           or self.column_var.get().strip().upper()
                           or self.list_settings.get('column', 'A') or 'A')
            var = tk.StringVar(value=default_col)
            self.col_vars[sheet] = var
        return var

    def _on_xlsx_options_changed(self):
        if not hasattr(self, 'lb_sheets'):
            return
        has_file = bool(self.xlsx_file and self.xlsx_sheets)
        all_sheets = bool(self.all_sheets_var.get())
        # список листов активен только когда «Все листы» снят и файл загружен
        self.lb_sheets.config(state=(tk.NORMAL if (has_file and not all_sheets)
                                     else tk.DISABLED))
        self.chk_all_sheets.config(state=tk.NORMAL if has_file else tk.DISABLED)
        self.chk_same_cols.config(state=tk.NORMAL if has_file else tk.DISABLED)
        same_cols = bool(self.same_cols_var.get())
        self.entry_column.config(state=(tk.NORMAL if (has_file and same_cols)
                                        else tk.DISABLED))
        for child in self.frame_cols.winfo_children():
            child.destroy()
        if has_file and not same_cols:
            targets = self._target_sheets()
            if not targets:
                tk.Label(self.frame_cols, text='Выберите лист(ы) в списке выше',
                         fg='#a00', font=('Segoe UI', 8)).pack(anchor=tk.W)
                return
            tk.Label(self.frame_cols, text='Колонка для каждого листа:',
                     fg='#444', font=('Segoe UI', 8)).pack(anchor=tk.W)
            grid = tk.Frame(self.frame_cols); grid.pack(fill=tk.X)
            for r, name in enumerate(targets):
                tk.Label(grid, text=name, anchor=tk.W, width=28,
                         font=('Segoe UI', 9)).grid(row=r, column=0, sticky=tk.W)
                tk.Entry(grid, textvariable=self._col_var(name), width=6,
                         font=('Consolas', 10)).grid(row=r, column=1, sticky=tk.W, padx=4)

    def _update_count(self):
        self.lbl_count.config(text=f'Артикулов: {len(self._get_items())}')

    def _get_items(self):
        raw = self.text.get(1.0, tk.END)
        result, seen = [], set()
        for line in raw.splitlines():
            v = line.strip()
            if v and v not in seen:
                seen.add(v); result.append(v)
        return result

    def _load(self, items):
        self.text.delete(1.0, tk.END)
        if items: self.text.insert(1.0, '\n'.join(items))
        self._update_count()

    def _clear(self):
        self.text.delete(1.0, tk.END); self._update_count()

    def _collect_xlsx_settings(self):
        """Текущий выбор листов/колонок в виде словаря article_list_settings."""
        s = dict(DEFAULT_ARTICLE_LIST_SETTINGS)
        s['file'] = self.xlsx_file or ''
        s['all_sheets'] = bool(self.all_sheets_var.get())
        s['sheets'] = [] if s['all_sheets'] else self._selected_sheet_names()
        s['same_columns'] = bool(self.same_cols_var.get())
        s['column'] = (self.column_var.get().strip().upper() or 'A')
        s['columns'] = {name: (var.get().strip().upper() or 'A')
                        for name, var in self.col_vars.items()}
        if self.xlsx_file and self.list_settings.get('file') == self.xlsx_file:
            s['file_mtime'] = self.list_settings.get('file_mtime', 0)
        else:
            s['file_mtime'] = 0
        return normalize_article_list_settings(s)

    def _update_xlsx_info(self, info=None):
        if not self.xlsx_file:
            self.lbl_xlsx_file.config(text='Файл не выбран (список не из Excel)')
            return
        info = info or {}
        parts = [f"{sh['name']}:{sh['column']} ({sh['count']})"
                 for sh in info.get('sheets', [])]
        total = info.get('total', len(self._get_items()))
        txt = (f"Файл: {os.path.basename(self.xlsx_file)} | "
               f"листов: {len(self.xlsx_sheets)} | артикулов: {total}")
        if parts:
            txt += ' | ' + '; '.join(parts)
        self.lbl_xlsx_file.config(text=txt)

    def _load_xlsx_file(self, fp):
        """Пользователь выбрал .xlsx: показать листы и прочитать по настройкам."""
        try:
            self._show_xlsx_sheets(fp)
        except Exception as e:
            self._set_xlsx_status(f'❌ Ошибка: {type(e).__name__}: {e}', '#b91c1c')
            messagebox.showerror('Ошибка загрузки', f'{type(e).__name__}:\n{e}')
            return
        if (self.list_settings.get('file', '') or '') == fp:
            # тот же файл — вернуть сохранённый выбор листов/колонок
            self.all_sheets_var.set(bool(self.list_settings.get('all_sheets', True)))
            self.same_cols_var.set(bool(self.list_settings.get('same_columns', True)))
            self.column_var.set(self.list_settings.get('column', 'A') or 'A')
            self.lb_sheets.selection_clear(0, tk.END)
            saved_sheets = self.list_settings.get('sheets', []) or []
            for i, name in enumerate(self.xlsx_sheets):
                if name in saved_sheets:
                    self.lb_sheets.selection_set(i)
            self.col_vars = {}
            for name, col in (self.list_settings.get('columns', {}) or {}).items():
                self._col_var(name).set(col)
        else:
            # новый файл — по умолчанию все листы, колонка A
            self.all_sheets_var.set(True)
            self.same_cols_var.set(True)
            self.column_var.set('A')
            self.col_vars = {}
            self.lb_sheets.selection_clear(0, tk.END)
        self._on_xlsx_options_changed()
        self._reload_xlsx()

    def _reload_xlsx(self):
        """Прочитать артикулы из Excel по текущему выбору листов и колонок."""
        if not self.xlsx_file or not safe_exists(self.xlsx_file):
            messagebox.showinfo('Excel', 'Сначала выберите файл .xlsx кнопкой «📗 .xlsx».')
            return
        settings = self._collect_xlsx_settings()
        if not settings['all_sheets'] and not settings['sheets']:
            self._set_xlsx_status('❌ Ошибка: не выбран ни один лист', '#b91c1c')
            messagebox.showwarning('Excel', 'Выберите хотя бы один лист в списке '
                                            '(или включите «Все листы»).')
            return
        sheet_arg, column_arg = xlsx_selection_from_settings(settings)
        # Индикатор загрузки: update_idletasks() перерисует окно до чтения книги
        self._set_xlsx_status('⏳ Чтение Excel…', '#0b6')
        try:
            items, info = load_list_from_xlsx(self.xlsx_file, sheet_name=sheet_arg,
                                              column=column_arg, return_info=True)
        except Exception as e:
            self._set_xlsx_status(f'❌ Ошибка: {type(e).__name__}: {e}', '#b91c1c')
            messagebox.showerror('Ошибка загрузки', f'{type(e).__name__}:\n{e}')
            return
        if not items:
            self._set_xlsx_status('❌ Ошибка: в выбранных листах/колонках '
                                  'не найдено ни одного артикула', '#b91c1c')
            messagebox.showinfo('Пусто', 'В выбранных листах/колонках не найдено '
                                         'ни одного артикула.')
            return
        settings['file_mtime'] = os.path.getmtime(self.xlsx_file)
        self.list_settings = settings
        self._load(items)
        self._update_xlsx_info(info)
        self._set_xlsx_status(f'✅ Загружено: {len(items)} артикулов', '#0b6')

    def _load_file(self, kind):
        items = []
        try:
            if kind == 'txt':
                fp = filedialog.askopenfilename(title='Выберите текстовый файл',
                    filetypes=[('Текстовые файлы', '*.txt'), ('Все файлы', '*.*')])
                if not fp: return
                items = load_list_from_txt(fp)
            elif kind == 'csv':
                fp = filedialog.askopenfilename(title='Выберите CSV файл',
                    filetypes=[('CSV файлы', '*.csv'), ('Все файлы', '*.*')])
                if not fp: return
                col = self._ask_column('CSV', 'номер столбца (0 — первый)')
                if col is None: return
                items = load_list_from_csv(fp, col)
            elif kind == 'xlsx':
                if not HAS_OPENPYXL:
                    messagebox.showerror('Нет библиотеки', XLSX_UNAVAILABLE_MSG)
                    return
                fp = filedialog.askopenfilename(title='Выберите Excel файл',
                    filetypes=[('Excel', '*.xlsx'), ('Все файлы', '*.*')])
                if not fp: return
                # листы и колонки выбираются в панели «Excel» этого диалога
                self._load_xlsx_file(fp)
                return
            elif kind == 'docx':
                if not HAS_DOCX:
                    messagebox.showerror('Нет библиотеки', DOCX_UNAVAILABLE_MSG)
                    return
                fp = filedialog.askopenfilename(title='Выберите Word файл',
                    filetypes=[('Word', '*.docx'), ('Все файлы', '*.*')])
                if not fp: return
                items = load_list_from_docx(fp)
        except Exception as e:
            messagebox.showerror('Ошибка загрузки', f'{type(e).__name__}:\n{e}'); return
        if not items:
            messagebox.showinfo('Пусто', 'Не найдено ни одного артикула.'); return
        seen, uniq = set(), []
        for v in items:
            if v not in seen:
                seen.add(v); uniq.append(v)
        # список загружен не из Excel — настройки листов/колонок сбрасываем,
        # чтобы скан не перечитывал старый Excel-файл
        self._reset_xlsx_panel()
        self._load(uniq)

    def _ask_column(self, kind, hint):
        dlg = tk.Toplevel(self)
        dlg.title(f'Столбец {kind}')
        dlg.geometry('340x180'); dlg.transient(self); dlg.grab_set()
        tk.Label(dlg, text=f'Из какого столбца брать данные?\n{hint}',
                 justify=tk.LEFT, font=('Segoe UI', 9)).pack(padx=10, pady=10)
        e = tk.Entry(dlg, width=10); e.pack(pady=4); e.insert(0, '0'); e.focus()
        result = {'v': None}
        def ok():
            try: result['v'] = int(e.get().strip())
            except ValueError:
                messagebox.showerror('Ошибка', 'Введите число'); return
            dlg.destroy()
        def cancel(): dlg.destroy()
        row = tk.Frame(dlg); row.pack(pady=8)
        tk.Button(row, text='OK', command=ok, width=10).pack(side=tk.LEFT, padx=4)
        tk.Button(row, text='Отмена', command=cancel, width=10).pack(side=tk.LEFT, padx=4)
        dlg.bind('<Return>', lambda e: ok())
        self.wait_window(dlg)
        return result['v']

    def _ok(self):
        items = self._get_items()
        mode = self.match_mode.get()
        if mode == 'contains' and len(items) > LIST_CONTAINS_WARN_LIMIT:
            if not messagebox.askyesno('Внимание',
                f'В списке {len(items)} артикулов.\nРежим «Содержит» может работать медленно.\n\nПродолжить?'):
                return
        # выбор листов/колонок сохраняем только когда список реально из Excel
        if self.xlsx_file and safe_exists(self.xlsx_file):
            self.list_settings = self._collect_xlsx_settings()
        else:
            self.list_settings = normalize_article_list_settings({})
        self.result = (items, mode, self.list_settings); self.destroy()

    def _cancel(self):
        self.result = None; self.destroy()


# ============================================================
#  ДИАЛОГ НАСТРОЕК СКАНИРОВАНИЯ
# ============================================================
class ScanSettingsDialog(tk.Toplevel):
    def __init__(self, parent, current, app_ref):
        super().__init__(parent)
        self.app = app_ref
        self.title("Настройки сканирования")
        self.geometry("600x820"); self.resizable(False, False)
        self.transient(parent); self.grab_set()
        self.result = None
        self.current = dict(current)
        self._build(); self._load()
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def _tt(self, widget, text):
        ToolTip(widget, text, self.app)

    def _build(self):
        main = tk.Frame(self); main.pack(fill=tk.BOTH, expand=True)
        content = tk.Frame(main); content.pack(fill=tk.BOTH, expand=True, padx=10, pady=(10, 0))
        tk.Label(content, text="Шаблон поиска:", font=("Segoe UI", 9, "bold")).pack(anchor=tk.W)
        tk.Label(content, text="Пример: *_01 или *_pr или *.psd", fg="#666", font=("Segoe UI", 8)).pack(anchor=tk.W)
        self.entry_mask = tk.Entry(content, font=("Consolas", 10)); self.entry_mask.pack(fill=tk.X, pady=(2, 6))
        self._tt(self.entry_mask, "Маска имени файла.\n*_01 — оканчивается на _01\n*_pr — оканчивается на _pr\n*.psd — расширение psd\n*test* — содержит test\n\n*_01 также находит _1 и _001;\n_02_2 считается как _02\n(числовой режим, галочка ниже)")
        tk.Label(content, text="Расширения:", font=("Segoe UI", 9, "bold")).pack(anchor=tk.W)
        self.ext_choice = tk.StringVar(value=EXT_ALL)
        for ext in [EXT_ALL, EXT_IMAGES, EXT_JPG, EXT_PNG, EXT_CUSTOM]:
            rb = tk.Radiobutton(content, text=ext, variable=self.ext_choice, value=ext,
                                command=self._on_ext)
            rb.pack(anchor=tk.W, padx=10)
            self._tt(rb, "Ограничение по расширениям файлов")
        self.entry_custom_ext = tk.Entry(content, font=("Consolas", 10))
        self.entry_custom_ext.pack(fill=tk.X, pady=(2, 2))
        self.entry_custom_ext.config(state=tk.DISABLED)
        tk.Label(content, text="Через запятую: .jpg, .png, .psd", fg="#666", font=("Segoe UI", 8)).pack(anchor=tk.W, pady=(0, 6))
        ttk.Separator(content, orient='horizontal').pack(fill=tk.X, pady=4)
        self.compare_var = tk.BooleanVar(value=False)
        chk_cmp = tk.Checkbutton(content, text="Сравнить с другим шаблоном",
                                 variable=self.compare_var, command=self._on_compare,
                                 font=("Segoe UI", 9, "bold"))
        chk_cmp.pack(anchor=tk.W)
        self._tt(chk_cmp, "Найти папки, где есть файлы одного шаблона,\nно нет файлов другого.\nПример: есть *_pr, нет *_01")
        self.frame_compare = tk.Frame(content); self.frame_compare.pack(fill=tk.X, pady=4)
        tk.Label(self.frame_compare, text="Сравнить с:").grid(row=0, column=0, sticky=tk.W)
        self.entry_compare = tk.Entry(self.frame_compare, font=("Consolas", 10))
        self.entry_compare.grid(row=0, column=1, sticky=tk.EW, padx=5)
        self.frame_compare.columnconfigure(1, weight=1)
        self._tt(self.entry_compare, "Второй шаблон для сравнения")
        self.compare_mode = tk.StringVar(value="missing_pair")
        tk.Radiobutton(self.frame_compare, text="Есть основной, НЕТ парного",
                       variable=self.compare_mode, value="missing_pair"
                       ).grid(row=1, column=0, columnspan=2, sticky=tk.W, pady=2)
        tk.Radiobutton(self.frame_compare, text="Есть парный, НЕТ основного",
                       variable=self.compare_mode, value="missing_main"
                       ).grid(row=2, column=0, columnspan=2, sticky=tk.W)
        ttk.Separator(content, orient='horizontal').pack(fill=tk.X, pady=4)
        tk.Label(content, text="Без сравнения — что показывать:", font=("Segoe UI", 9, "bold")).pack(anchor=tk.W)
        self.find_mode = tk.StringVar(value="not_exists")
        tk.Radiobutton(content, text="Где они ЕСТЬ", variable=self.find_mode, value="exists").pack(anchor=tk.W, padx=10)
        tk.Radiobutton(content, text="Где их НЕТ", variable=self.find_mode, value="not_exists").pack(anchor=tk.W, padx=10)
        self.norm_var = tk.BooleanVar(value=True)
        chk_norm = tk.Checkbutton(content, text="Считать 1 = 01, _02_2 = _02",
                                  variable=self.norm_var, font=("Segoe UI", 9, "bold"))
        chk_norm.pack(anchor=tk.W, pady=(4, 0))
        self._tt(chk_norm, "Числовой режим для масок вида *_NN:\n"
                           "*_01 находит _01, _1, _001;\n"
                           "файл _02_2 считается файлом _02.\n"
                           "На прочие маски (*_pr, *.psd, abc*, *test*)\n"
                           "не влияет.")
        ttk.Separator(content, orient='horizontal').pack(fill=tk.X, pady=4)
        tk.Label(content, text="Искать:", font=("Segoe UI", 9, "bold")).pack(anchor=tk.W)
        self.scan_target_var = tk.StringVar(value=SCAN_TARGET_FOLDERS)
        for val, lbl, tip in (
                (SCAN_TARGET_FOLDERS, "Папки (по шаблону, как раньше)",
                 "Сканировать папки по шаблону поиска.\nПоведение как раньше."),
                (SCAN_TARGET_FILES, "Файлы (по списку артикулов)",
                 "Искать ФАЙЛЫ в папке и подпапках: артикул = префикс имени\n"
                 "файла до «_» или пробела (67256.PNG, 67256 1.PNG → 67256).\n"
                 "Файл попадает в результат, если его артикул есть в списке\n"
                 "(галочка «Использовать фильтр по списку артикулов»)."),
                (SCAN_TARGET_BOTH, "Папки и файлы",
                 "Папки — по шаблону поиска, плюс файлы по списку артикулов\n"
                 "(в папках, которые не попали в результаты как папки).")):
            rb = tk.Radiobutton(content, text=lbl, variable=self.scan_target_var, value=val)
            rb.pack(anchor=tk.W, padx=10)
            self._tt(rb, tip)
        ttk.Separator(content, orient='horizontal').pack(fill=tk.X, pady=4)
        self.use_list_var = tk.BooleanVar(value=False)
        chk_list = tk.Checkbutton(content, text="Использовать фильтр по списку артикулов",
                                  variable=self.use_list_var, font=("Segoe UI", 9, "bold"))
        chk_list.pack(anchor=tk.W, pady=(4, 0))
        self._tt(chk_list, "Искать только артикулы из указанного списка")
        row_list = tk.Frame(content); row_list.pack(fill=tk.X, pady=(4, 0), padx=20)
        # Кнопка пакуется ПЕРВОЙ (side=RIGHT): иначе длинная подпись слева
        # занимает ширину, и кнопка «Редактор списка» обрезается справа.
        self.btn_edit_list = tk.Button(row_list, text="📝 Редактор списка",
                                       command=self._edit_list)
        self.btn_edit_list.pack(side=tk.RIGHT, padx=(8, 0))
        self.lbl_list_info = tk.Label(row_list, text="Список: пуст", anchor=tk.W,
                                      justify=tk.LEFT, fg="#444", font=("Segoe UI", 8))
        self.lbl_list_info.pack(side=tk.LEFT, fill=tk.X, expand=True)
        btn = tk.Frame(main); btn.pack(fill=tk.X, side=tk.BOTTOM, pady=10, padx=10)
        tk.Button(btn, text="Отмена", command=self._cancel, width=12).pack(side=tk.RIGHT, padx=5)
        tk.Button(btn, text="OK", command=self._ok, width=12, bg="#e1f5fe").pack(side=tk.RIGHT)

    def _edit_list(self):
        dlg = ArticleListDialog(
            self, self.current.get('list_articles', []),
            self.current.get('list_match', 'exact'),
            self.current.get('article_list_settings', {}))
        self.wait_window(dlg)
        if dlg.result is not None:
            items, mode, als = dlg.result
            self.current['list_articles'] = items
            self.current['list_match'] = mode
            self.current['article_list_settings'] = als
            self._update_list_info()

    def _update_list_info(self):
        items = self.current.get('list_articles', [])
        mode = self.current.get('list_match', 'exact')
        mode_str = 'точное' if mode == 'exact' else 'содержит'
        txt = f'Список: {len(items)} арт. ({mode_str})'
        als = normalize_article_list_settings(
            self.current.get('article_list_settings', {}))
        if als.get('file'):
            txt += f" | Excel: {os.path.basename(als['file'])}"
        # Длинную подпись подрезаем, чтобы она не выдавливала кнопку «Редактор списка»
        if len(txt) > 46:
            txt = txt[:45].rstrip() + "…"
        self.lbl_list_info.config(text=txt)

    def _on_ext(self):
        st = tk.NORMAL if self.ext_choice.get() == EXT_CUSTOM else tk.DISABLED
        self.entry_custom_ext.config(state=st)

    def _on_compare(self):
        st = tk.NORMAL if self.compare_var.get() else tk.DISABLED
        for c in self.frame_compare.winfo_children():
            try: c.config(state=st)
            except tk.TclError: pass

    def _load(self):
        s = self.current
        self.entry_mask.insert(0, s.get('mask', '*_01'))
        self.entry_compare.insert(0, s.get('compare_mask', '*_01'))
        self.ext_choice.set(s.get('ext_choice', EXT_ALL))
        self.entry_custom_ext.insert(0, s.get('custom_ext', '.jpg, .png'))
        self.compare_var.set(s.get('compare', False))
        self.compare_mode.set(s.get('compare_mode', 'missing_pair'))
        self.find_mode.set(s.get('find_mode', 'not_exists'))
        self.norm_var.set(s.get('mask_normalize', True))
        self.use_list_var.set(s.get('use_list', False))
        self.scan_target_var.set(normalize_scan_target(s.get('scan_target', 'folders')))
        self._on_ext(); self._on_compare(); self._update_list_info()

    def _ok(self):
        mask = self.entry_mask.get().strip()
        if not mask:
            messagebox.showerror("Ошибка", "Укажите шаблон поиска"); return
        if self.compare_var.get():
            cmask = self.entry_compare.get().strip()
            if not cmask:
                messagebox.showerror("Ошибка", "Укажите шаблон для сравнения"); return
        else: cmask = ""
        ch = self.ext_choice.get()
        if ch == EXT_ALL: exts = None
        elif ch == EXT_IMAGES: exts = IMAGE_EXTS
        elif ch == EXT_JPG: exts = {'.jpg', '.jpeg'}
        elif ch == EXT_PNG: exts = {'.png'}
        else:
            raw = self.entry_custom_ext.get().lower()
            exts = set()
            for item in raw.replace(';', ',').split(','):
                item = item.strip()
                if item:
                    if not item.startswith('.'): item = '.' + item
                    exts.add(item)
            if not exts:
                messagebox.showerror("Ошибка", "Укажите расширения"); return
        self.result = {'mask': mask, 'compare_mask': cmask,
            'compare': self.compare_var.get(), 'compare_mode': self.compare_mode.get(),
            'find_mode': self.find_mode.get(), 'ext_choice': ch,
            'mask_normalize': self.norm_var.get(),
            'scan_target': normalize_scan_target(self.scan_target_var.get()),
            'custom_ext': self.entry_custom_ext.get(), 'exts': exts,
            'use_list': self.use_list_var.get(),
            'list_articles': list(self.current.get('list_articles', [])),
            'list_match': self.current.get('list_match', 'exact'),
            'article_list_settings': normalize_article_list_settings(
                self.current.get('article_list_settings', {}))}
        self.destroy()

    def _cancel(self):
        self.result = None; self.destroy()


# ============================================================
#  ДИАЛОГ ОБЩИХ НАСТРОЕК
# ============================================================
class GeneralSettingsDialog(tk.Toplevel):
    def __init__(self, parent, current, app_ref):
        super().__init__(parent)
        self.app = app_ref
        self.title("Общие настройки")
        self.geometry("520x560"); self.resizable(False, False)
        self.transient(parent); self.grab_set()
        self.result = None
        self.current = dict(current)
        self._build(); self._load()
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{x}+{y}")

    def _tt(self, widget, text):
        ToolTip(widget, text, self.app)

    def _build(self):
        pad = {'padx': 10, 'pady': 6}
        tk.Label(self, text="Производительность", font=("Segoe UI", 9, "bold")).pack(anchor=tk.W, **pad)
        self.pool_var = tk.BooleanVar(value=False)
        chk_pool = tk.Checkbutton(self, text="Использовать пул потоков при обработке файлов",
                                  variable=self.pool_var)
        chk_pool.pack(anchor=tk.W, padx=20)
        self._tt(chk_pool, "Многопоточная обработка ускоряет работу\nпри большом количестве файлов.")
        tk.Label(self, text="Применяется только к файлам (не к папкам).",
                 fg="#888", font=("Segoe UI", 8)).pack(anchor=tk.W, padx=30)
        row_tc = tk.Frame(self); row_tc.pack(anchor=tk.W, padx=20, pady=(2, 0))
        tk.Label(row_tc, text="Потоков:").pack(side=tk.LEFT)
        self.spin_threads = tk.Spinbox(row_tc, from_=2, to=16, width=4)
        self.spin_threads.pack(side=tk.LEFT, padx=5)
        ttk.Separator(self, orient='horizontal').pack(fill=tk.X, padx=10, pady=10)
        tk.Label(self, text="Поведение", font=("Segoe UI", 9, "bold")).pack(anchor=tk.W, **pad)
        self.auto_open_var = tk.BooleanVar(value=False)
        chk_auto = tk.Checkbutton(self, text="Открывать последнюю папку при запуске",
                                  variable=self.auto_open_var)
        chk_auto.pack(anchor=tk.W, padx=20)
        self._tt(chk_auto, "Автоматически подставлять в поле «Папка»\nпоследний использованный путь.")
        ttk.Separator(self, orient='horizontal').pack(fill=tk.X, padx=10, pady=10)
        tk.Label(self, text="Интерфейс", font=("Segoe UI", 9, "bold")).pack(anchor=tk.W, **pad)
        self.tooltips_var = tk.BooleanVar(value=True)
        chk_tt = tk.Checkbutton(self, text="Показывать всплывающие подсказки",
                                variable=self.tooltips_var)
        chk_tt.pack(anchor=tk.W, padx=20)
        self._tt(chk_tt, "Показывать краткие пояснения при наведении\nмыши на элементы управления.")
        ttk.Separator(self, orient='horizontal').pack(fill=tk.X, padx=10, pady=10)
        tk.Label(self, text="Сохранение состояния", font=("Segoe UI", 9, "bold")).pack(anchor=tk.W, **pad)
        self.save_editor_var = tk.BooleanVar(value=True)
        tk.Checkbutton(self, text="Сохранять сессию редактора",
                       variable=self.save_editor_var).pack(anchor=tk.W, padx=20)
        self.save_scan_var = tk.BooleanVar(value=True)
        tk.Checkbutton(self, text="Сохранять настройки скана",
                       variable=self.save_scan_var).pack(anchor=tk.W, padx=20)
        btn = tk.Frame(self); btn.pack(fill=tk.X, side=tk.BOTTOM, pady=10, padx=10)
        tk.Button(btn, text="Отмена", command=self._cancel, width=12).pack(side=tk.RIGHT, padx=5)
        tk.Button(btn, text="OK", command=self._ok, width=12, bg="#e1f5fe").pack(side=tk.RIGHT)

    def _load(self):
        s = self.current
        self.pool_var.set(s.get('use_thread_pool', False))
        self.spin_threads.delete(0, tk.END)
        self.spin_threads.insert(0, str(s.get('thread_count', 4)))
        self.auto_open_var.set(s.get('auto_open_last_path', False))
        self.tooltips_var.set(s.get('show_tooltips', True))
        self.save_editor_var.set(s.get('save_editor_session', True))
        self.save_scan_var.set(s.get('save_scan_settings', True))

    def _ok(self):
        try:
            tc = int(self.spin_threads.get() or 4)
            tc = max(2, min(16, tc))
        except ValueError: tc = 4
        self.result = {'use_thread_pool': self.pool_var.get(), 'thread_count': tc,
            'auto_open_last_path': self.auto_open_var.get(),
            'show_tooltips': self.tooltips_var.get(),
            'save_editor_session': self.save_editor_var.get(),
            'save_scan_settings': self.save_scan_var.get()}
        self.destroy()

    def _cancel(self):
        self.result = None; self.destroy()


# ============================================================
#  ДИАЛОГ ТАБЛИЦЫ РЕЗУЛЬТАТОВ СКАНА
# ============================================================
class ScanTableDialog(tk.Toplevel):
    def __init__(self, parent, records, checked_indices):
        super().__init__(parent)
        self.title('Отметьте папки для обработки')
        self.geometry('900x520'); self.transient(parent); self.grab_set()
        self.records = records
        self.checked = set(checked_indices)
        self.result = None
        self._build(); self._populate()
        self.protocol('WM_DELETE_WINDOW', self._cancel)
        self.update_idletasks()
        x = parent.winfo_x() + (parent.winfo_width() - self.winfo_width()) // 2
        y = parent.winfo_y() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f'+{x}+{y}')

    def _build(self):
        bar = tk.Frame(self); bar.pack(fill=tk.X, padx=8, pady=(8, 4))
        tk.Button(bar, text='Все', command=self._all, width=10).pack(side=tk.LEFT, padx=2)
        tk.Button(bar, text='Ничего', command=self._none, width=10).pack(side=tk.LEFT, padx=2)
        tk.Button(bar, text='Инвертировать', command=self._invert, width=14).pack(side=tk.LEFT, padx=2)
        cols = ('check', 'article', 'folder', 'files')
        self.tree = ttk.Treeview(self, columns=cols, show='headings', selectmode='none')
        self.tree.heading('check', text='☑')
        self.tree.heading('article', text='Артикул')
        self.tree.heading('folder', text='Папка')
        self.tree.heading('files', text='Файлов')
        self.tree.column('check', width=50, anchor=tk.CENTER)
        self.tree.column('article', width=200, anchor=tk.W)
        self.tree.column('folder', width=500, anchor=tk.W)
        self.tree.column('files', width=90, anchor=tk.CENTER)
        self.tree.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)
        self.tree.bind('<Button-1>', self._on_click)
        self.lbl_count = tk.Label(self, text='', anchor=tk.W, fg='#333', font=('Segoe UI', 9))
        self.lbl_count.pack(fill=tk.X, padx=10)
        btn = tk.Frame(self); btn.pack(fill=tk.X, side=tk.BOTTOM, pady=10, padx=10)
        tk.Button(btn, text='Отмена', command=self._cancel, width=12).pack(side=tk.RIGHT, padx=4)
        tk.Button(btn, text='OK', command=self._ok, width=12, bg='#e1f5fe').pack(side=tk.RIGHT)

    def _populate(self):
        for item in self.tree.get_children(): self.tree.delete(item)
        for i, rec in enumerate(self.records):
            mark = '☑' if i in self.checked else '☐'
            self.tree.insert('', tk.END, iid=str(i),
                             values=(mark, rec['article'], rec['folder_rel'], len(rec['files'])))
        self._update_count()

    def _update_count(self):
        self.lbl_count.config(text=f'Отмечено: {len(self.checked)} из {len(self.records)}')

    def _on_click(self, event):
        if self.tree.identify('region', event.x, event.y) != 'cell': return
        if self.tree.identify_column(event.x) != '#1': return
        item = self.tree.identify_row(event.y)
        if not item: return
        idx = int(item)
        if idx in self.checked:
            self.checked.discard(idx); self.tree.set(item, 'check', '☐')
        else:
            self.checked.add(idx); self.tree.set(item, 'check', '☑')
        self._update_count()

    def _all(self):
        self.checked = set(range(len(self.records))); self._populate()
    def _none(self):
        self.checked = set(); self._populate()
    def _invert(self):
        self.checked = set(range(len(self.records))) - self.checked; self._populate()
    def _ok(self):
        self.result = set(self.checked); self.destroy()
    def _cancel(self):
        self.result = None; self.destroy()


# ============================================================
#  ОКНО «РЕЗУЛЬТАТЫ ОПЕРАЦИИ. ДАЛЬНЕЙШЕЕ ДЕЙСТВИЕ»
# ============================================================
class OperationResultsDialog(tk.Toplevel):
    """Окно «Результаты операции. Дальнейшее действие».

    Строится ДИНАМИЧЕСКИ по структуре отчёта редактора: на каждую группу —
    строка с названием, количеством и кнопками:
      «Скопировать в папку…», «Переместить в папку…»,
      «Удалить (в корзину)», «Оставить без изменений».
    Действия применяются к ЦЕЛЕВЫМ файлам операции (item['target']).
    Окно не модальное (без grab_set) — закрытию программы не мешает.
    """

    TITLE = "Результаты операции. Дальнейшее действие"
    ACTION_BUTTONS = (
        ('copy', "Скопировать в папку…"),
        ('move', "Переместить в папку…"),
        ('delete', "Удалить (в корзину)"),
        ('leave', "Оставить без изменений"),
    )
    ERROR_ROWS_LIMIT = 50                  # строк ошибок на группу в окне

    def __init__(self, parent, structure, on_close=None):
        super().__init__(parent)
        self.title(self.TITLE)
        self.structure = structure or {'groups': []}
        self.on_close = on_close
        self.group_rows = {}
        self.error_labels = []             # тексты ошибок — перенос по ширине окна
        self.lbl_empty = None
        self.lbl_status = None
        self._build()
        self.protocol("WM_DELETE_WINDOW", self._close)
        self.bind("<Configure>", self._on_configure)
        self.update_idletasks()
        try:
            w = min(1180, max(760, self.winfo_reqwidth() + 20))
            h = min(700, max(220, self.winfo_reqheight() + 10))
            x = parent.winfo_x() + max(0, (parent.winfo_width() - w) // 2)
            y = parent.winfo_y() + max(0, (parent.winfo_height() - h) // 2)
            self.geometry(f"{w}x{h}+{x}+{y}")
        except Exception:
            self.geometry("960x320")

    def _build(self):
        pad = tk.Frame(self); pad.pack(fill=tk.BOTH, expand=True, padx=12, pady=10)
        tk.Label(pad, text=self.TITLE, font=("Segoe UI", 11, "bold")).pack(anchor=tk.W)
        groups = self.structure.get('groups') or []
        if not groups:
            self.lbl_empty = tk.Label(pad, text="Нет групп для действий",
                                      font=("Segoe UI", 10), fg="#555")
            self.lbl_empty.pack(anchor=tk.W, pady=(10, 0))
            tk.Button(pad, text="Закрыть", command=self._close).pack(anchor=tk.E, pady=(12, 0))
            return
        tk.Label(pad,
                 text=(f"Артикулов: {self.structure.get('articles', 0)}, "
                       f"файлов: {self.structure.get('files', 0)}. "
                       f"Выберите, что сделать с файлами каждой группы "
                       f"(действия — с файлами в целевой папке):"),
                 fg="#555", justify=tk.LEFT).pack(anchor=tk.W, pady=(2, 6))
        for g in groups:
            items = g.get('items') or []
            key = g.get('key') or g.get('title') or ''
            row = tk.Frame(pad, bd=1, relief=tk.GROOVE)
            row.pack(fill=tk.X, pady=3)
            if g.get('lines') and not items:
                # Группа-итог без файлов («Обнуление имён») — только текст, без кнопок.
                tk.Label(row, text="\n".join(str(x) for x in g['lines']),
                         font=("Segoe UI", 9), fg="#222", justify=tk.LEFT,
                         anchor=tk.W).pack(side=tk.LEFT, padx=8, pady=6)
                continue
            if key in REPORT_NO_ACTION_GROUPS:
                # «Ошибки» / «Длинные пути»: файлов в целевой папке НЕТ — кнопки
                # действий («Скопировать / Переместить / Удалить») скрыты,
                # показывается только текст ошибок.
                lbl = tk.Label(row, text=f"{g.get('title', key)} — {len(items)}",
                               font=("Segoe UI", 9, "bold"), fg="#b91c1c",
                               anchor=tk.W, justify=tk.LEFT)
                lbl.pack(anchor=tk.W, padx=8, pady=(6, 0))
                body = "\n".join(
                    f"  {'[~]' if key == 'broken' else '[!]'} {e.get('file', '')} — "
                    f"{e.get('error', '')}"
                    for e in items[:self.ERROR_ROWS_LIMIT])
                if len(items) > self.ERROR_ROWS_LIMIT:
                    body += f"\n  … ещё {len(items) - self.ERROR_ROWS_LIMIT}"
                txt = tk.Label(row, text=body, font=("Segoe UI", 9), fg="#333",
                               anchor=tk.W, justify=tk.LEFT)
                txt.pack(anchor=tk.W, padx=8, pady=(2, 6))
                self.error_labels.append(txt)
                self.group_rows[key] = {'label': lbl, 'buttons': {},
                                        'items': items,
                                        'title': g.get('title', key)}
                continue
            n_art = len({e.get('article', '') for e in items})
            cnt = f"{n_art} арт., {len(items)} {files_word(len(items))}"
            lbl = tk.Label(row, text=f"{g.get('title', key)} — {cnt}",
                           font=("Segoe UI", 9, "bold"), fg="#222")
            lbl.pack(side=tk.LEFT, padx=8, pady=6)
            box = tk.Frame(row); box.pack(side=tk.RIGHT)
            buttons = {}
            for act, text in self.ACTION_BUTTONS:
                b = tk.Button(box, text=text,
                              command=lambda k=key, a=act: self._on_action(k, a))
                b.pack(side=tk.LEFT, padx=3, pady=4)
                buttons[act] = b
            self.group_rows[key] = {'label': lbl, 'buttons': buttons,
                                    'items': items, 'title': g.get('title', key)}
        self.lbl_status = tk.Label(pad, text="", fg="#555", anchor=tk.W, justify=tk.LEFT)
        self.lbl_status.pack(fill=tk.X, pady=(6, 0))
        tk.Button(pad, text="Закрыть", command=self._close).pack(anchor=tk.E, pady=(6, 0))

    def _on_configure(self, event=None):
        """Ширина окна изменилась — переносим длинные строки ошибок по ширине."""
        try:
            width = event.width if event is not None else self.winfo_width()
        except Exception:
            return
        wrap = max(320, int(width) - 80)
        for lbl in self.error_labels:
            try: lbl.config(wraplength=wrap)
            except Exception: pass

    # ---------- кнопки ----------
    def _on_action(self, group_key, action):
        if action == 'leave':
            self._close(); return
        row = self.group_rows.get(group_key)
        if not row:
            return
        if action in ('copy', 'move'):
            title = ("Куда скопировать файлы группы" if action == 'copy'
                     else "Куда переместить файлы группы")
            d = filedialog.askdirectory(parent=self, title=title)
            if not d:
                return
            self.run_action(group_key, action, d)
        else:
            self.run_action(group_key, action)

    def run_action(self, group_key, action, dst_dir=None):
        """Выполнить действие над файлами группы. Возвращает (done, errors)."""
        row = self.group_rows.get(group_key)
        if not row:
            return 0, [f"нет группы: {group_key}"]
        if action == 'leave':
            return 0, []
        if group_key in REPORT_NO_ACTION_GROUPS:
            # «Ошибки» / «Длинные пути»: файлов в целевой папке нет, кнопки
            # действий для этих групп скрыты — и само действие не выполняется.
            return 0, [f"действия для группы «{row.get('title', group_key)}» недоступны"]
        items = row.get('items') or []
        if action == 'delete':
            if not messagebox.askyesno(
                    "Удалить в корзину",
                    f"Удалить {len(items)} {files_word(len(items))} группы "
                    f"«{row.get('title', group_key)}» в Корзину Windows?",
                    parent=self):
                return 0, []
        done, errors = apply_group_action(items, action, dst_dir)
        self._after_action(group_key, action, done, errors)
        return done, errors

    def _after_action(self, group_key, action, done, errors):
        row = self.group_rows.get(group_key)
        names = {'copy': 'скопировано', 'move': 'перемещено',
                 'delete': 'удалено в Корзину'}
        tail = (f" — {names.get(action, action)}: {done}"
                + (f", ошибок: {len(errors)}" if errors else ""))
        if row:
            try: row['label'].config(text=row['label'].cget('text') + tail)
            except Exception: pass
            for b in row['buttons'].values():
                try: b.config(state=tk.DISABLED)
                except Exception: pass
        msg = f"«{row.get('title') if row else group_key}»{tail}"
        if errors:
            msg += "\n  " + "\n  ".join(errors[:10])
            if len(errors) > 10:
                msg += f"\n  … ещё {len(errors) - 10}"
        if self.lbl_status is not None:
            try:
                self.lbl_status.config(text=msg,
                                       fg=("#b91c1c" if errors else "#15803d"))
            except Exception: pass

    def _close(self):
        cb, self.on_close = self.on_close, None
        if cb:
            try: cb(self)
            except Exception: pass
        try: self.destroy()
        except Exception: pass


# ============================================================
#  ОКНО «ОБНУЛЕНИЕ ИМЁН — КАРТА КОНФЛИКТОВ»
# ============================================================
class ZeroNameMapDialog(tk.Toplevel):
    """Мини-отчёт перед операцией «Обнулить имя до артикула».

    Показывает артикулы, где на одно имя (<артикул>.<расширение>) претендует
    больше одного файла: конфликтные файлы будут пропущены (не перезаписаны,
    суффикс «_2» не добавляется).
    Кнопки: «Продолжить» (result=True) / «Отмена» (result=False).
    """
    TITLE = "Обнуление имён — карта конфликтов"

    def __init__(self, parent, conflicts=None, limit=20):
        super().__init__(parent)
        self.title(self.TITLE)
        self.conflicts = conflicts or {}
        self.limit = limit
        self.result = None
        self._build()
        self.transient(parent); self.grab_set()
        self.protocol("WM_DELETE_WINDOW", self._cancel)
        self.update_idletasks()
        try:
            w = min(900, max(560, self.winfo_reqwidth() + 30))
            h = min(600, max(200, self.winfo_reqheight() + 10))
            x = parent.winfo_x() + max(0, (parent.winfo_width() - w) // 2)
            y = parent.winfo_y() + max(0, (parent.winfo_height() - h) // 2)
            self.geometry(f"{w}x{h}+{x}+{y}")
        except Exception:
            self.geometry("640x320")

    def lines(self):
        """Текст окна: «Найдено N артикулов с конфликтами (M файлов).» + примеры."""
        return zero_conflict_lines(self.conflicts, self.limit)

    def _build(self):
        pad = tk.Frame(self); pad.pack(fill=tk.BOTH, expand=True, padx=12, pady=10)
        tk.Label(pad, text=self.TITLE, font=("Segoe UI", 11, "bold")).pack(anchor=tk.W)
        frame = tk.Frame(pad); frame.pack(fill=tk.BOTH, expand=True, pady=(6, 0))
        self.txt = tk.Text(frame, height=10, wrap=tk.NONE, font=("Consolas", 9))
        sb = tk.Scrollbar(frame, orient=tk.VERTICAL, command=self.txt.yview)
        self.txt.config(yscrollcommand=sb.set)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        self.txt.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.txt.insert("1.0", "\n".join(self.lines()))
        self.txt.config(state=tk.DISABLED)
        tk.Label(pad,
                 text=("Конфликтные файлы будут пропущены (не перезаписываются, "
                       "суффикс _2 не добавляется)."),
                 fg="#555", font=("Segoe UI", 8)).pack(anchor=tk.W, pady=(4, 0))
        btn = tk.Frame(pad); btn.pack(fill=tk.X, pady=(8, 0))
        tk.Button(btn, text="Отмена", command=self._cancel, width=12).pack(side=tk.RIGHT, padx=4)
        tk.Button(btn, text="Продолжить", command=self._ok, width=14,
                  bg="#e1f5fe").pack(side=tk.RIGHT)

    def _ok(self):
        self.result = True; self.destroy()

    def _cancel(self):
        self.result = False; self.destroy()


# ============================================================
#  ОСНОВНОЕ ОКНО
# ============================================================
class App:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_NAME} v{APP_VERSION}")
        self.root.geometry("1280x900")
        self.root.minsize(1000, 780)

        self.log_queue = queue.Queue()
        self.is_processing = False
        self.stop_requested = False
        self.anim_dots = 0
        self.anim_running = False
        self.anim_prefix = "Обработка"

        self.tooltips_enabled = True

        self.scan_settings = dict(DEFAULT_SCAN)
        self.general_settings = dict(DEFAULT_GENERAL)
        self.last_scan_results = []
        self.checked_scan_indices = set()
        # Структура отчёта последней операции редактора (группы по факту) —
        # из неё строится текст отчёта, CSV и окно «Результаты операции».
        self.last_editor_report = None
        self._results_window = None

        self.editor_source = tk.StringVar(value="scan")
        self.editor_manual_path = tk.StringVar(value="")

        self.work_folders = tk.BooleanVar(value=True)
        self.folder_action = tk.StringVar(value="copy")
        self.folder_replace_from = tk.StringVar(value="")
        self.folder_replace_to = tk.StringVar(value="")
        self.folder_add_position = tk.StringVar(value="suffix")

        self.work_files = tk.BooleanVar(value=False)
        self.file_action = tk.StringVar(value="copy")
        self.file_replace_from = tk.StringVar(value="")
        self.file_replace_to = tk.StringVar(value="")
        self.file_add_position = tk.StringVar(value="suffix")
        # Нормализация номера в имени файла (_1 -> _01, _001 -> _01, _02_2 -> _02_2)
        self.file_normalize = tk.BooleanVar(value=False)
        self.file_normalize_number = tk.StringVar(value="")
        # Обнуление имени до артикула (67256_1.PNG -> 67256.PNG; конфликты пропускаем)
        self.file_zero_name = tk.BooleanVar(value=False)
        # Дублирование файла с суффиксами/префиксом (67246.png -> 67246_01.png, 67246_pr.png)
        self.file_duplicate_variants = tk.BooleanVar(value=False)
        self.file_variant_suffixes = tk.StringVar(value="")
        self.file_variant_prefix = tk.StringVar(value="")
        self.file_variant_delete_src = tk.BooleanVar(value=False)
        # Подготовка изображений (всё по умолчанию ВЫКЛ):
        #   суффикс/префикс имени, раскладка по папкам артикулов, ресайз PNG/JPG
        self.file_prefix = tk.StringVar(value="")
        self.file_suffix = tk.StringVar(value="")
        self.file_group_article = tk.BooleanVar(value=False)
        # Дубликаты артикулов: копировать только артикулы с >1 файлом в _duplicates/
        self.file_duplicates_only = tk.BooleanVar(value=False)
        self.file_resize = tk.BooleanVar(value=False)
        self.file_resize_width = tk.StringVar(value="1024")
        self.file_resize_height = tk.StringVar(value="1024")
        self.file_resize_dpi = tk.StringVar(value="72")
        # Конвертация форматов изображений: jpg / png / webp / bmp / tiff.
        # PSD не конвертируется (пропускается). По умолчанию ВЫКЛ.
        self.file_convert_format = tk.BooleanVar(value=False)
        self.file_convert_target = tk.StringVar(value="jpg")
        self.file_convert_quality = tk.StringVar(value="100")
        self.file_convert_delete_src = tk.BooleanVar(value=False)
        self.file_filter_mode = tk.StringVar(value="all")

        self.editor_filter_exts = tk.StringVar(value="")
        self.editor_filter_mask = tk.StringVar(value="")
        self.editor_filter_size_min = tk.StringVar(value="")
        self.editor_filter_size_max = tk.StringVar(value="")
        self.editor_filter_date_create_from = tk.StringVar(value="")
        self.editor_filter_date_create_to = tk.StringVar(value="")
        self.editor_filter_date_mod_from = tk.StringVar(value="")
        self.editor_filter_date_mod_to = tk.StringVar(value="")

        self.editor_where = tk.StringVar(value="other")
        self.editor_dest_path = tk.StringVar(value="")

        self.editor_skip_existing = tk.BooleanVar(value=True)
        self.editor_update_date = tk.BooleanVar(value=False)
        self.editor_keep_structure = tk.BooleanVar(value=True)

        self.status_var = tk.StringVar(value="Готово.")

        self.load_settings()
        self.tooltips_enabled = self.general_settings.get('show_tooltips', True)
        self.build_ui()

        # Адаптивная вёрстка блока «Дублировать файл…» и переносы подсказок.
        # Сразу после сборки окна ширина ещё нулевая (окно не показано), поэтому
        # пересобираем раскладку после update_idletasks() и ещё раз, когда окно
        # реально показано (иначе при старте оставалась «широкая» раскладка, а
        # подсказки — с нулевым wraplength; в реальном окне это выглядело как
        # «адаптивность не сработала»).
        try:
            self.root.update_idletasks()
        except Exception:
            pass
        self._reflow_variant_block()
        self.root.after(80, self._reflow_variant_block)

        self._report_libraries_at_startup()

        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.root.after(100, self.poll_queue)

    def _report_libraries_at_startup(self):
        """Диагностика окружения при старте: консоль + статус-бар + журнал скана."""
        log_libraries_report()
        self.status_var.set("Библиотеки: " + libraries_status_text())
        self.log_message("scan", "=== ArtFlow Manager v" + __version__ + " ===")
        self.log_message("scan", "Библиотеки: " + libraries_status_text())
        if not HAS_SEND2TRASH:
            self.log_message("scan", "[!] send2trash не найден — действия «Удалить» заблокированы.")
        if not HAS_OPENPYXL:
            self.log_message("scan", "[!] openpyxl не найден — чтение списков .xlsx недоступно.")
        if not HAS_DOCX:
            self.log_message("scan", "[!] python-docx не найден — чтение списков .docx недоступно.")

    def _tt(self, widget, text):
        ToolTip(widget, text, self)

    # ---------- Настройки ----------
    def load_settings(self):
        data = {}
        if os.path.exists(SETTINGS_FILE):
            try:
                with open(SETTINGS_FILE, 'r', encoding='utf-8') as f:
                    data = json.load(f)
            except Exception as e:
                print(f"Ошибка загрузки настроек: {e}")
        if 'scan_settings' in data:
            s = dict(data['scan_settings'])
            ch = s.get('ext_choice', EXT_ALL)
            if ch == EXT_IMAGES: s['exts'] = IMAGE_EXTS
            elif ch == EXT_ALL: s['exts'] = None
            elif ch == EXT_JPG: s['exts'] = {'.jpg', '.jpeg'}
            elif ch == EXT_PNG: s['exts'] = {'.png'}
            elif ch == EXT_CUSTOM:
                raw = s.get('custom_ext', '').lower()
                exts = set()
                for it in raw.replace(';', ',').split(','):
                    it = it.strip()
                    if it:
                        if not it.startswith('.'): it = '.' + it
                        exts.add(it)
                s['exts'] = exts
            self.scan_settings.update(s)
        # выбор листов/колонок Excel — всегда полный словарь (в т.ч. для старых settings.json)
        self.scan_settings['article_list_settings'] = normalize_article_list_settings(
            self.scan_settings.get('article_list_settings', {}))
        if 'general_settings' in data:
            self.general_settings.update(data['general_settings'])
        self.path_var = tk.StringVar(value=data.get('last_path', ''))
        if self.general_settings.get('save_editor_session', True):
            es = data.get('editor_session', {})
            self.editor_source.set(es.get('source', 'scan'))
            self.editor_manual_path.set(es.get('manual_path', ''))
            self.work_folders.set(es.get('work_folders', True))
            self.folder_action.set(es.get('folder_action', 'copy'))
            self.folder_replace_from.set(es.get('folder_replace_from', ''))
            self.folder_replace_to.set(es.get('folder_replace_to', ''))
            self.folder_add_position.set(es.get('folder_add_position', 'suffix'))
            self.work_files.set(es.get('work_files', False))
            self.file_action.set(es.get('file_action', 'copy'))
            self.file_replace_from.set(es.get('file_replace_from', ''))
            self.file_replace_to.set(es.get('file_replace_to', ''))
            self.file_add_position.set(es.get('file_add_position', 'suffix'))
            self.file_normalize.set(es.get('file_normalize', False))
            self.file_normalize_number.set(es.get('file_normalize_number', ''))
            self.file_zero_name.set(es.get('file_zero_name', False))
            self.file_duplicate_variants.set(es.get('file_duplicate_variants', False))
            self.file_variant_suffixes.set(es.get('file_variant_suffixes', ''))
            self.file_variant_prefix.set(es.get('file_variant_prefix', ''))
            self.file_variant_delete_src.set(es.get('file_variant_delete_src', False))
            self.file_prefix.set(es.get('file_prefix', ''))
            self.file_suffix.set(es.get('file_suffix', ''))
            self.file_group_article.set(es.get('file_group_by_article', False))
            self.file_duplicates_only.set(es.get('file_duplicates_only', False))
            self.file_resize.set(es.get('file_resize', False))
            self.file_resize_width.set(str(es.get('file_resize_width', '1024')))
            self.file_resize_height.set(str(es.get('file_resize_height', '1024')))
            self.file_resize_dpi.set(str(es.get('file_resize_dpi', '72')))
            self.file_convert_format.set(es.get('file_convert_format', False))
            self.file_convert_target.set(
                normalize_convert_format(es.get('file_convert_target', 'jpg')))
            self.file_convert_quality.set(str(es.get('file_convert_quality', '100')))
            self.file_convert_delete_src.set(es.get('file_convert_delete_src', False))
            self.file_filter_mode.set(es.get('file_filter_mode', 'all'))
            self.editor_where.set(es.get('where', 'other'))
            self.editor_dest_path.set(es.get('dest_path', ''))
            self.editor_skip_existing.set(es.get('skip_existing', True))
            self.editor_update_date.set(es.get('update_date', False))
            self.editor_keep_structure.set(es.get('keep_structure', True))
            self.editor_filter_exts.set(es.get('filter_exts', ''))
            self.editor_filter_mask.set(es.get('filter_mask', ''))
            self.editor_filter_size_min.set(es.get('filter_size_min', ''))
            self.editor_filter_size_max.set(es.get('filter_size_max', ''))
            self.editor_filter_date_create_from.set(es.get('filter_dc_from', ''))
            self.editor_filter_date_create_to.set(es.get('filter_dc_to', ''))
            self.editor_filter_date_mod_from.set(es.get('filter_dm_from', ''))
            self.editor_filter_date_mod_to.set(es.get('filter_dm_to', ''))

    def save_settings(self):
        scan_save = {k: v for k, v in self.scan_settings.items() if k != 'exts'}
        data = {'last_path': self.path_var.get().strip() if hasattr(self, 'path_var') else '',
                'scan_settings': scan_save,
                'general_settings': dict(self.general_settings)}
        if self.general_settings.get('save_editor_session', True):
            data['editor_session'] = {
                'source': self.editor_source.get(), 'manual_path': self.editor_manual_path.get(),
                'work_folders': self.work_folders.get(), 'folder_action': self.folder_action.get(),
                'folder_replace_from': self.folder_replace_from.get(),
                'folder_replace_to': self.folder_replace_to.get(),
                'folder_add_position': self.folder_add_position.get(),
                'work_files': self.work_files.get(), 'file_action': self.file_action.get(),
                'file_replace_from': self.file_replace_from.get(),
                'file_replace_to': self.file_replace_to.get(),
                'file_add_position': self.file_add_position.get(),
                'file_normalize': self.file_normalize.get(),
                'file_normalize_number': self.file_normalize_number.get(),
                'file_zero_name': self.file_zero_name.get(),
                'file_duplicate_variants': self.file_duplicate_variants.get(),
                'file_variant_suffixes': self.file_variant_suffixes.get(),
                'file_variant_prefix': self.file_variant_prefix.get(),
                'file_variant_delete_src': self.file_variant_delete_src.get(),
                'file_prefix': self.file_prefix.get(),
                'file_suffix': self.file_suffix.get(),
                'file_group_by_article': self.file_group_article.get(),
                'file_duplicates_only': self.file_duplicates_only.get(),
                'file_resize': self.file_resize.get(),
                'file_resize_width': self.file_resize_width.get(),
                'file_resize_height': self.file_resize_height.get(),
                'file_resize_dpi': self.file_resize_dpi.get(),
                'file_convert_format': self.file_convert_format.get(),
                'file_convert_target': self.file_convert_target.get(),
                'file_convert_quality': self.file_convert_quality.get(),
                'file_convert_delete_src': self.file_convert_delete_src.get(),
                'file_filter_mode': self.file_filter_mode.get(),
                'where': self.editor_where.get(), 'dest_path': self.editor_dest_path.get(),
                'skip_existing': self.editor_skip_existing.get(),
                'update_date': self.editor_update_date.get(),
                'keep_structure': self.editor_keep_structure.get(),
                'filter_exts': self.editor_filter_exts.get(),
                'filter_mask': self.editor_filter_mask.get(),
                'filter_size_min': self.editor_filter_size_min.get(),
                'filter_size_max': self.editor_filter_size_max.get(),
                'filter_dc_from': self.editor_filter_date_create_from.get(),
                'filter_dc_to': self.editor_filter_date_create_to.get(),
                'filter_dm_from': self.editor_filter_date_mod_from.get(),
                'filter_dm_to': self.editor_filter_date_mod_to.get()}
        try:
            with open(SETTINGS_FILE, 'w', encoding='utf-8') as f:
                json.dump(data, f, ensure_ascii=False, indent=4)
        except Exception as e:
            print(f"Ошибка сохранения настроек: {e}")

    def on_closing(self):
        self.save_settings(); self.root.destroy()

    # ---------- UI ----------
    def build_ui(self):
        # Верхняя панель кнопок — на всю ширину
        top_buttons = tk.Frame(self.root)
        top_buttons.pack(fill=tk.X, padx=10, pady=(10, 2))

        tk.Frame(top_buttons).pack(side=tk.LEFT, fill=tk.X, expand=True)

        btn_gen = tk.Button(top_buttons, text="⚙ Настройки", command=self.open_general_settings)
        btn_gen.pack(side=tk.LEFT, padx=(0, 5))
        self._tt(btn_gen, "Общие настройки программы")
        btn_help = tk.Button(top_buttons, text="📖 Справка", command=self.show_help)
        btn_help.pack(side=tk.LEFT, padx=(0, 5))
        self._tt(btn_help, "Открыть подробную инструкцию")
        btn_about = tk.Button(top_buttons, text="? О программе", command=self.show_about)
        btn_about.pack(side=tk.LEFT)
        self._tt(btn_about, "Сведения о программе")

        # Строка пути
        top_path = tk.Frame(self.root)
        top_path.pack(fill=tk.X, padx=10, pady=(2, 8))

        tk.Label(top_path, text="Папка:").pack(side=tk.LEFT)
        self.entry_path = tk.Entry(top_path, textvariable=self.path_var)
        self.entry_path.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        self._bind_entry(self.entry_path)
        self._tt(self.entry_path, "Корневая папка для сканирования.\nМожно ввести путь вручную или выбрать через Обзор.")

        btn_browse = tk.Button(top_path, text="Обзор...", command=self.browse_folder)
        btn_browse.pack(side=tk.LEFT)
        self._tt(btn_browse, "Выбрать корневую папку в диалоге")

        # Аудит — на всю ширину
        box_scan = tk.LabelFrame(self.root, text=" Аудит (сканирование) ",
                                 font=("Segoe UI", 9, "bold"), fg="#e65100", padx=8, pady=6)
        box_scan.pack(fill=tk.X, padx=10, pady=(0, 5))
        row_scan = tk.Frame(box_scan); row_scan.pack(fill=tk.X)
        self.btn_scan = tk.Button(row_scan, text="🔍 Сканировать",
                                  command=self.start_scan, bg="#fff3e0", width=16)
        self.btn_scan.pack(side=tk.LEFT, padx=(0, 5))
        self._tt(self.btn_scan, "Начать сканирование выбранной папки")
        self.btn_stop_scan = tk.Button(row_scan, text="⏹ Остановить",
                                       command=self.request_stop, bg="#ffcdd2",
                                       width=16, state=tk.DISABLED)
        self.btn_stop_scan.pack(side=tk.LEFT, padx=(0, 5))
        self._tt(self.btn_stop_scan, "Прервать сканирование")
        self.btn_scan_settings = tk.Button(row_scan, text="⚙ Настройки скана",
                                           command=self.open_scan_settings, width=18)
        self.btn_scan_settings.pack(side=tk.LEFT, padx=(0, 5))
        self._tt(self.btn_scan_settings, "Шаблон поиска, расширения, сравнение,\nфильтр по списку артикулов")
        self.lbl_scan_info = tk.Label(box_scan, text="", anchor=tk.W,
                                      fg="#444", font=("Segoe UI", 8))
        self.lbl_scan_info.pack(fill=tk.X, pady=(6, 0))

        # Сплиттер: редактор слева, логи справа
        self.paned = tk.PanedWindow(self.root, orient=tk.HORIZONTAL,
                                     sashrelief=tk.RAISED, sashwidth=6,
                                     bg="#e0e0e0")
        self.paned.pack(fill=tk.BOTH, expand=True, padx=10, pady=(0, 5))

        self.left_panel = tk.Frame(self.paned)
        self.paned.add(self.left_panel, minsize=500, width=800, stretch="always")

        # Левая панель прокручивается по вертикали: блок редактора вырос
        # (суффикс/префикс, подготовка изображений), и на окне обычной высоты
        # нижние строки (прогресс, «Записей: N») иначе обрезались бы.
        self.left_canvas = tk.Canvas(self.left_panel, highlightthickness=0, bd=0)
        self.left_scroll = tk.Scrollbar(self.left_panel, orient=tk.VERTICAL,
                                        command=self.left_canvas.yview)
        self.left_canvas.configure(yscrollcommand=self.left_scroll.set)
        self.left_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        self.left_canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        self.left_inner = tk.Frame(self.left_canvas)
        self.left_win = self.left_canvas.create_window((0, 0), window=self.left_inner,
                                                      anchor="nw")
        self.left_inner.bind("<Configure>", self._on_left_inner_configure)
        self.left_canvas.bind("<Configure>", self._on_left_canvas_configure)
        self.left_panel.bind("<Enter>", self._left_wheel_on)
        self.left_panel.bind("<Leave>", self._left_wheel_off)

        self.right_panel = tk.Frame(self.paned)
        self.paned.add(self.right_panel, minsize=250, width=430, stretch="never")

        self._build_editor_block(self.left_inner)
        self._build_notebook(self.right_panel)

        # Статус-строка
        status = tk.Frame(self.root, bg="#eceff1")
        status.pack(fill=tk.X, side=tk.BOTTOM)
        tk.Label(status, textvariable=self.status_var, anchor=tk.W,
                 bg="#eceff1", fg="#333", font=("Segoe UI", 8)
                 ).pack(side=tk.LEFT, fill=tk.X, expand=True, padx=8, pady=3)
        tk.Label(status, text=f"{APP_NAME} v{APP_VERSION}",
                 anchor=tk.E, bg="#eceff1", fg="#888", font=("Segoe UI", 8)
                 ).pack(side=tk.RIGHT, padx=8, pady=3)

        for var in (self.folder_replace_from, self.folder_replace_to, self.folder_add_position,
                    self.file_replace_from, self.file_replace_to, self.file_add_position,
                    self.file_normalize, self.file_normalize_number,
                    self.editor_dest_path, self.editor_update_date,
                    self.editor_where, self.folder_action, self.file_action):
            var.trace_add("write", lambda *a: self.update_editor_state())

        self.update_scan_info()
        self.update_editor_state()

    # ---------- Прокрутка левой панели (блок редактора) ----------
    def _on_left_inner_configure(self, event=None):
        try:
            self.left_canvas.configure(scrollregion=self.left_canvas.bbox("all"))
        except Exception:
            pass

    def _on_left_canvas_configure(self, event):
        try:
            self.left_canvas.itemconfigure(self.left_win, width=event.width)
        except Exception:
            pass

    def _left_wheel(self, event):
        """Колесо мыши над левой панелью: прокрутка только если есть куда."""
        try:
            need = self.left_inner.winfo_reqheight() > self.left_canvas.winfo_height()
            if not need:
                return
            delta = -1 if getattr(event, 'delta', 0) > 0 else 1
            self.left_canvas.yview_scroll(delta, "units")
        except Exception:
            pass

    def _left_wheel_on(self, event=None):
        self.left_canvas.bind_all("<MouseWheel>", self._left_wheel)

    def _left_wheel_off(self, event=None):
        self.left_canvas.unbind_all("<MouseWheel>")

    # ---------- Адаптивный блок «Дублировать файл с суффиксами/префиксами» ----------
    def _on_variant_configure(self, event=None):
        """Ширина блока изменилась (окно сузили/расширили) — перестроить поля."""
        self._reflow_variant_block(getattr(event, 'width', None))

    def _variant_widths(self):
        """Ширины (px), которые нужны полям блока в разных раскладках."""
        try:
            w = {
                'lbl_s': self.lbl_variant_suffixes.winfo_reqwidth(),
                'ent_s': self.entry_variant_suffixes.winfo_reqwidth(),
                'lbl_p': self.lbl_variant_prefix.winfo_reqwidth(),
                'ent_p': self.entry_variant_prefix.winfo_reqwidth(),
                'chk': self.chk_variant_delete_src.winfo_reqwidth(),
            }
        except Exception:
            return None
        w['wide'] = w['lbl_s'] + w['ent_s'] + w['lbl_p'] + w['ent_p'] + w['chk'] + 44
        w['mid'] = w['lbl_s'] + w['ent_s'] + w['lbl_p'] + w['ent_p'] + 24
        w['narrow'] = max(w['lbl_s'] + w['ent_s'], w['lbl_p'] + w['ent_p'],
                          w['chk']) + 16
        return w

    def _reflow_variant_block(self, width=None):
        """Разложить поля блока «Дублировать файл …» по фактической ширине.

        Три вида (выбирается по ширине блока):
          wide   — «Суффиксы» и «Префикс» + галочка «Удалить исходный файл»
                   в одну строку (как было раньше);
          mid    — «Суффиксы» и «Префикс» в одну строку, галочка под ними;
          narrow — «Суффиксы», «Префикс» и галочка — каждый на своей строке.
        Текст галочки и подсказка переносятся (wraplength) — за правый край
        окна ничего не уезжает.
        """
        widths = self._variant_widths()
        if not widths:
            return
        if width is None:
            try:
                width = self.variant_inner.winfo_width()
            except Exception:
                width = 0
        if not width or width <= 1:
            width = widths['wide']               # окно ещё не показано — минимум
        if width >= widths['wide']:
            mode = 'wide'
        elif width >= widths['mid']:
            mode = 'mid'
        else:
            mode = 'narrow'
        if mode != self._variant_mode:
            self._variant_mode = mode
            widgets = (self.lbl_variant_suffixes, self.entry_variant_suffixes,
                       self.lbl_variant_prefix, self.entry_variant_prefix,
                       self.chk_variant_delete_src)
            for wdg in widgets:
                wdg.grid_forget()
            for col in range(5):
                self.variant_inner.columnconfigure(col, weight=0)
            self.variant_inner.columnconfigure(1, weight=1)
            if mode == 'wide':
                self.variant_inner.columnconfigure(3, weight=1)
                self.lbl_variant_suffixes.grid(row=0, column=0, sticky="w")
                self.entry_variant_suffixes.grid(row=0, column=1, sticky="ew",
                                                 padx=(4, 10))
                self.lbl_variant_prefix.grid(row=0, column=2, sticky="w")
                self.entry_variant_prefix.grid(row=0, column=3, sticky="ew",
                                               padx=(4, 10))
                self.chk_variant_delete_src.grid(row=0, column=4, sticky="w")
            elif mode == 'mid':
                self.variant_inner.columnconfigure(3, weight=1)
                self.lbl_variant_suffixes.grid(row=0, column=0, sticky="w")
                self.entry_variant_suffixes.grid(row=0, column=1, sticky="ew",
                                                 padx=(4, 10))
                self.lbl_variant_prefix.grid(row=0, column=2, sticky="w")
                self.entry_variant_prefix.grid(row=0, column=3, sticky="ew",
                                               padx=(4, 0))
                self.chk_variant_delete_src.grid(row=1, column=0, columnspan=4,
                                                 sticky="w", pady=(2, 0))
            else:
                self.lbl_variant_suffixes.grid(row=0, column=0, sticky="w")
                self.entry_variant_suffixes.grid(row=0, column=1, sticky="ew",
                                                 padx=(4, 0))
                self.lbl_variant_prefix.grid(row=1, column=0, sticky="w", pady=(2, 0))
                self.entry_variant_prefix.grid(row=1, column=1, sticky="ew",
                                               padx=(4, 0), pady=(2, 0))
                self.chk_variant_delete_src.grid(row=2, column=0, columnspan=2,
                                                 sticky="w", pady=(2, 0))
        # Текст галочки, подсказка и прочие длинные пояснения — с переносом по
        # ФАКТИЧЕСКОЙ ширине строки. Раньше к ширине блока прибавлялся отступ-
        # «распорка» (width=15), из-за чего wraplength выходил больше доступного
        # места: текст не переносился, а обрезался справа (и не только у этого
        # блока — пояснения ниже тоже уезжали за край).
        self._apply_wraplengths()

    def _wrapped_hints(self):
        """Виджеты-пояснения блока редактора, которым нужен перенос по ширине."""
        out = []
        for name in ('chk_file_duplicate_variants', 'lbl_variant_hint',
                     'lbl_group_explain', 'lbl_duplicates_hint', 'lbl_zero_hint',
                     'lbl_file_example', 'lbl_file_explain', 'lbl_resize_hint',
                     'chk_convert_format', 'lbl_convert_hint'):
            w = getattr(self, name, None)
            if w is not None:
                out.append(w)
        return out

    def _apply_wraplengths(self):
        """Перенос строк у пояснений: wraplength = реально доступная ширина.

        Доступное место считается по родительской строке: ширина строки минус
        отступ слева до самого виджета (winfo_x) минус небольшой зазор. Так
        текст переносится, а не обрезается при сужении окна или перетаскивании
        разделителя панелей. Если места в строке совсем мало (< 200 px — окно
        ещё не показано или в строке перед подсказкой стоит длинная галочка),
        перенос не ставим: впритык текст выглядел бы хуже, чем одна строка.
        """
        for w in self._wrapped_hints():
            try:
                parent = w.nametowidget(w.winfo_parent())
                avail = parent.winfo_width() - w.winfo_x() - 8
            except Exception:
                continue
            if avail < 200:
                # Места в строке мало (впереди длинная галочка) — возвращаем
                # одну строку, как было раньше: впритык текст хуже читается.
                try:
                    if int(str(w.cget('wraplength')) or 0) != 0:
                        w.configure(wraplength=0)
                except Exception:
                    pass
                continue
            try:
                w.configure(wraplength=avail)
            except Exception:
                pass

    def _build_editor_block(self, parent):
        box = tk.LabelFrame(parent, text=" Редактор ",
                            font=("Segoe UI", 9, "bold"), fg="#2e7d32",
                            padx=8, pady=6)
        box.pack(fill=tk.BOTH, expand=True, padx=0, pady=0)

        row_src = tk.Frame(box); row_src.pack(fill=tk.X, pady=(0, 3))
        tk.Label(row_src, text="Источник:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        rb_scan = tk.Radiobutton(row_src, text="Отмеченное из таблицы скана",
                                 variable=self.editor_source, value="scan",
                                 command=self.update_editor_state)
        rb_scan.pack(side=tk.LEFT, padx=(0, 10))
        self._tt(rb_scan, "Работать с папками, отмеченными в таблице скана")
        self.btn_open_table = tk.Button(row_src, text="📋 Открыть таблицу",
                                        command=self.open_scan_table, width=22)
        self.btn_open_table.pack(side=tk.LEFT, padx=(0, 5))
        self._tt(self.btn_open_table, "Отметить папки для обработки")
        self.lbl_checked_info = tk.Label(row_src, text="", fg="#444", font=("Segoe UI", 8))
        self.lbl_checked_info.pack(side=tk.LEFT, padx=(0, 15))
        rb_manual = tk.Radiobutton(row_src, text="Папка вручную", variable=self.editor_source,
                                   value="manual", command=self.update_editor_state)
        rb_manual.pack(side=tk.LEFT)
        self._tt(rb_manual, "Работать с папкой без сканирования")

        row_manual = tk.Frame(box); row_manual.pack(fill=tk.X, pady=(0, 5))
        tk.Label(row_manual, text="", width=15).pack(side=tk.LEFT)
        self.entry_manual = tk.Entry(row_manual, textvariable=self.editor_manual_path)
        self.entry_manual.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        self._bind_entry(self.entry_manual)
        self._tt(self.entry_manual, "Папка для обработки без скана")
        self.btn_manual = tk.Button(row_manual, text="Обзор...", command=self.browse_manual)
        self.btn_manual.pack(side=tk.LEFT)
        self._tt(self.btn_manual, "Выбрать папку вручную")

        box_f = tk.LabelFrame(box, text=" Работа с папками ",
                              font=("Segoe UI", 9, "bold"), fg="#1565c0", padx=8, pady=4)
        box_f.pack(fill=tk.X, pady=(0, 4))
        row_fh = tk.Frame(box_f); row_fh.pack(fill=tk.X)
        self.chk_work_folders = tk.Checkbutton(row_fh, text="Обрабатывать папки",
            variable=self.work_folders, command=self.update_editor_state,
            font=("Segoe UI", 9, "bold"))
        self.chk_work_folders.pack(side=tk.LEFT)
        self._tt(self.chk_work_folders, "Включить обработку самих папок")

        row_fa = tk.Frame(box_f); row_fa.pack(fill=tk.X, pady=(3, 2))
        tk.Label(row_fa, text="Действие:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        self.rb_folder_delete = None
        for val, label, tip in [
            ('copy', 'Копировать', "Создать копию папки"),
            ('move', 'Переместить', "Переместить папку"),
            ('delete', 'Удалить (в корзину)', "Удалить папку в Корзину Windows")]:
            if val == 'delete' and not HAS_SEND2TRASH:
                tip += "\nНедоступно: не установлена send2trash"
            rb = tk.Radiobutton(row_fa, text=label, variable=self.folder_action, value=val,
                                command=self.update_editor_state)
            rb.pack(side=tk.LEFT, padx=(0, 15))
            self._tt(rb, tip)
            if val == 'delete':
                self.rb_folder_delete = rb

        row_fn = tk.Frame(box_f); row_fn.pack(fill=tk.X, pady=(2, 0))
        tk.Label(row_fn, text="Изменить имя:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        tk.Label(row_fn, text="Заменить").pack(side=tk.LEFT)
        self.entry_folder_from = tk.Entry(row_fn, textvariable=self.folder_replace_from, width=12)
        self.entry_folder_from.pack(side=tk.LEFT, padx=4)
        self._bind_entry(self.entry_folder_from)
        self._tt(self.entry_folder_from, "Что заменить в имени папки")
        tk.Label(row_fn, text="на").pack(side=tk.LEFT)
        self.entry_folder_to = tk.Entry(row_fn, textvariable=self.folder_replace_to, width=12)
        self.entry_folder_to.pack(side=tk.LEFT, padx=4)
        self._bind_entry(self.entry_folder_to)
        self._tt(self.entry_folder_to, "На что заменить (можно оставить пустым —\nтогда подстрока удаляется)")
        self.frame_folder_add_pos = tk.Frame(row_fn)
        rb_fp = tk.Radiobutton(self.frame_folder_add_pos, text="В начало",
                               variable=self.folder_add_position, value="prefix",
                               command=self.update_editor_state)
        rb_fp.pack(side=tk.LEFT, padx=(4, 4))
        self._tt(rb_fp, "Добавить подстроку в начало имени папки")
        rb_fs = tk.Radiobutton(self.frame_folder_add_pos, text="В конец",
                               variable=self.folder_add_position, value="suffix",
                               command=self.update_editor_state)
        rb_fs.pack(side=tk.LEFT)
        self._tt(rb_fs, "Добавить подстроку в конец имени папки")

        row_fi = tk.Frame(box_f); row_fi.pack(fill=tk.X, pady=(2, 0))
        tk.Label(row_fi, text="", width=15).pack(side=tk.LEFT)
        fi_inner = tk.Frame(row_fi); fi_inner.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.lbl_folder_example = tk.Label(fi_inner, text="", fg="#1565c0",
                                           font=("Consolas", 9), anchor=tk.W, justify=tk.LEFT)
        self.lbl_folder_example.pack(anchor=tk.W)
        self.lbl_folder_explain = tk.Label(fi_inner, text="", fg="#888",
                                           font=("Segoe UI", 8), anchor=tk.W, justify=tk.LEFT)
        self.lbl_folder_explain.pack(anchor=tk.W)

        box_ff = tk.LabelFrame(box, text=" Работа с файлами внутри ",
                               font=("Segoe UI", 9, "bold"), fg="#6a1b9a", padx=8, pady=4)
        box_ff.pack(fill=tk.X, pady=(4, 4))
        row_ffh = tk.Frame(box_ff); row_ffh.pack(fill=tk.X)
        self.chk_work_files = tk.Checkbutton(row_ffh, text="Обрабатывать файлы",
            variable=self.work_files, command=self.update_editor_state,
            font=("Segoe UI", 9, "bold"))
        self.chk_work_files.pack(side=tk.LEFT)
        self._tt(self.chk_work_files, "Включить обработку файлов внутри папок.\nБлокируется, если папки выбраны на удаление.")
        # --- Раскладка файлов по папкам артикулов (внутри целевой папки) ---
        self.chk_group_article = tk.Checkbutton(row_ffh,
            text="Раскладывать файлы по папкам артикулов",
            variable=self.file_group_article, command=self.update_editor_state)
        self.chk_group_article.pack(side=tk.LEFT, padx=(18, 0))
        self._tt(self.chk_group_article,
                 "Каждый файл кладётся в подпапку с именем артикула:\n"
                 "   <целевая папка>\\67256\\67256_pr.PNG\n"
                 "Артикул — имя папки-источника (файл лежит в папке-артикуле)\n"
                 "или префикс имени файла до «_» / пробела.\n"
                 "Работает только при «В другую папку» и НЕ вместе с\n"
                 "«Сохранять структуру подпапок» — опции взаимоисключающие.")
        # --- Подсказка о взаимоисключающих опциях ---
        row_ffg = tk.Frame(box_ff); row_ffg.pack(fill=tk.X, pady=(1, 0))
        tk.Label(row_ffg, text="", width=13).pack(side=tk.LEFT)
        self.lbl_group_explain = tk.Label(row_ffg,
            text="Взаимоисключающие опции: «Сохранять структуру подпапок» ↔ "
                 "«Раскладывать файлы по папкам артикулов»",
            fg="#888", font=("Segoe UI", 8), anchor=tk.W)
        self.lbl_group_explain.pack(side=tk.LEFT)
        # --- Дубликаты артикулов: копировать только артикулы с >1 файлом ---
        row_dup = tk.Frame(box_ff); row_dup.pack(fill=tk.X, pady=(2, 0))
        tk.Label(row_dup, text="", width=13).pack(side=tk.LEFT)
        self.chk_duplicates_only = tk.Checkbutton(row_dup,
            text="Копировать только дубликаты в _duplicates/",
            variable=self.file_duplicates_only, command=self.update_editor_state)
        self.chk_duplicates_only.pack(side=tk.LEFT)
        self._tt(self.chk_duplicates_only,
                 "Дубликат — артикул, у которого больше одного файла\n"
                 "(с учётом фильтра файлов, в т.ч. по расширению).\n"
                 "Копируются только файлы таких артикулов:\n"
                 "   <целевая папка>\\_duplicates\\<файлы>\n"
                 "с «Раскладывать по папкам артикулов»:\n"
                 "   <целевая папка>\\_duplicates\\<артикул>\\<файлы>\n"
                 "Работает только при «В другую папку» и не при «Удалить».")
        self.lbl_duplicates_hint = tk.Label(row_dup,
            text="67256.PNG + 67256 1.PNG → артикул 67256 (2 файла)",
            fg="#888", font=("Segoe UI", 8), anchor=tk.W)
        self.lbl_duplicates_hint.pack(side=tk.LEFT, padx=(12, 0))
        row_ffw = tk.Frame(box_ff); row_ffw.pack(fill=tk.X, pady=(3, 2))
        tk.Label(row_ffw, text="Что:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        self.rb_file_all = tk.Radiobutton(row_ffw, text="Все файлы",
                       variable=self.file_filter_mode, value="all",
                       command=self.update_editor_state)
        self.rb_file_all.pack(side=tk.LEFT, padx=(0, 10))
        self._tt(self.rb_file_all, "Обрабатывать все файлы внутри папок")
        self.rb_file_filtered = tk.Radiobutton(row_ffw, text="Файлы по фильтру",
                       variable=self.file_filter_mode, value="filtered",
                       command=self.update_editor_state)
        self.rb_file_filtered.pack(side=tk.LEFT)
        self._tt(self.rb_file_filtered, "Обрабатывать только файлы,\nподходящие под фильтр")
        self.frame_filters = tk.LabelFrame(box_ff, text=" Фильтр файлов ",
                                           font=("Segoe UI", 8), padx=6, pady=4)
        self._build_filters(self.frame_filters)
        row_ffa = tk.Frame(box_ff); row_ffa.pack(fill=tk.X, pady=(3, 2))
        tk.Label(row_ffa, text="Действие:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        self.rb_file_delete = None
        for val, label, tip in [
            ('copy', 'Копировать', "Создать копию файла"),
            ('move', 'Переместить', "Переместить файл"),
            ('delete', 'Удалить (в корзину)', "Удалить файл в Корзину Windows")]:
            if val == 'delete' and not HAS_SEND2TRASH:
                tip += "\nНедоступно: не установлена send2trash"
            rb = tk.Radiobutton(row_ffa, text=label, variable=self.file_action, value=val,
                                command=self.update_editor_state)
            rb.pack(side=tk.LEFT, padx=(0, 15))
            self._tt(rb, tip)
            if val == 'delete':
                self.rb_file_delete = rb
        row_ffn = tk.Frame(box_ff); row_ffn.pack(fill=tk.X, pady=(2, 0))
        tk.Label(row_ffn, text="Изменить имя:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        tk.Label(row_ffn, text="Заменить").pack(side=tk.LEFT)
        self.entry_file_from = tk.Entry(row_ffn, textvariable=self.file_replace_from, width=12)
        self.entry_file_from.pack(side=tk.LEFT, padx=4)
        self._bind_entry(self.entry_file_from)
        self._tt(self.entry_file_from, "Что заменить в имени файла")
        tk.Label(row_ffn, text="на").pack(side=tk.LEFT)
        self.entry_file_to = tk.Entry(row_ffn, textvariable=self.file_replace_to, width=12)
        self.entry_file_to.pack(side=tk.LEFT, padx=4)
        self._bind_entry(self.entry_file_to)
        self._tt(self.entry_file_to, "На что заменить (можно оставить пустым —\nтогда подстрока удаляется)")
        self.frame_file_add_pos = tk.Frame(row_ffn)
        rb_fp2 = tk.Radiobutton(self.frame_file_add_pos, text="В начало",
                                variable=self.file_add_position, value="prefix",
                                command=self.update_editor_state)
        rb_fp2.pack(side=tk.LEFT, padx=(4, 4))
        self._tt(rb_fp2, "Добавить подстроку в начало имени файла")
        rb_fs2 = tk.Radiobutton(self.frame_file_add_pos, text="В конец",
                                variable=self.file_add_position, value="suffix",
                                command=self.update_editor_state)
        rb_fs2.pack(side=tk.LEFT)
        self._tt(rb_fs2, "Добавить подстроку в конец имени файла")
        # --- Суффикс / префикс имени файла (перед расширением, для всех форматов) ---
        tk.Label(row_ffn, text="Суффикс:").pack(side=tk.LEFT, padx=(6, 0))
        self.entry_file_suffix = tk.Entry(row_ffn, textvariable=self.file_suffix, width=6)
        self.entry_file_suffix.pack(side=tk.LEFT, padx=3)
        self._bind_entry(self.entry_file_suffix)
        self._tt(self.entry_file_suffix,
                 "Добавить в КОНЕЦ имени файла, перед расширением.\n"
                 "Например:  _pr   →   67256_pr.PNG\n"
                 "Работает для всех расширений (.PNG, .jpg, .psd …).")
        tk.Label(row_ffn, text="Префикс:").pack(side=tk.LEFT, padx=(6, 0))
        self.entry_file_prefix = tk.Entry(row_ffn, textvariable=self.file_prefix, width=6)
        self.entry_file_prefix.pack(side=tk.LEFT, padx=3)
        self._bind_entry(self.entry_file_prefix)
        self._tt(self.entry_file_prefix,
                 "Добавить в НАЧАЛО имени файла.\n"
                 "Например:  new_   →   new_67256.PNG")
        row_ffnorm = tk.Frame(box_ff); row_ffnorm.pack(fill=tk.X, pady=(3, 0))
        tk.Label(row_ffnorm, text="", width=15).pack(side=tk.LEFT)
        self.chk_file_normalize = tk.Checkbutton(row_ffnorm,
            text="Нормализовать номер:   _1 → _01,   _001 → _01",
            variable=self.file_normalize, command=self.update_editor_state)
        self.chk_file_normalize.pack(side=tk.LEFT)
        self._tt(self.chk_file_normalize,
                 "Привести номер в имени файла к двузначному виду.\n"
                 "Работает ВМЕСТО «Заменить … на …» (те поля блокируются).\n"
                 "Имя должно разбираться как <папка>_<номер>[_<вариант>]:\n"
                 "  19159_1.jpg   → 19159_01.jpg\n"
                 "  36999_5_1.jpg → 36999_05_1.jpg  (вариант _1 сохраняется)\n"
                 "  32477_02_2.jpg — без изменений (номер уже правильный)\n"
                 "Прочие файлы (19159_pr.jpg) не трогаются.")
        tk.Label(row_ffnorm, text="только №:").pack(side=tk.LEFT, padx=(10, 2))
        self.entry_file_normalize_number = tk.Entry(row_ffnorm,
            textvariable=self.file_normalize_number, width=5)
        self.entry_file_normalize_number.pack(side=tk.LEFT)
        self._bind_entry(self.entry_file_normalize_number)
        self._tt(self.entry_file_normalize_number,
                 "Нормализовать только этот номер (например 1).\nПусто — все номера.")
        self.btn_preview_norm = tk.Button(row_ffnorm, text="👁 Предпросмотр",
                                          command=self.preview_normalize)
        self.btn_preview_norm.pack(side=tk.LEFT, padx=(10, 0))
        self._tt(self.btn_preview_norm,
                 "Показать в журнале редактора «было → станет».\n"
                 "Ничего не меняет — только отчёт.")
        # --- Обнулить имя до артикула: 67256_1.PNG → 67256.PNG ---
        row_ffzero = tk.Frame(box_ff); row_ffzero.pack(fill=tk.X, pady=(3, 0))
        tk.Label(row_ffzero, text="", width=15).pack(side=tk.LEFT)
        self.chk_file_zero_name = tk.Checkbutton(row_ffzero,
            text="Обнулить имя до артикула",
            variable=self.file_zero_name, command=self.update_editor_state)
        self.chk_file_zero_name.pack(side=tk.LEFT)
        self._tt(self.chk_file_zero_name,
                 "Убрать из имени файла все хвосты — оставить артикул:\n"
                 "  67256_1.PNG  → 67256.PNG\n"
                 "  67256_pr.PNG → 67256.PNG\n"
                 "  67256 1.PNG  → 67256.PNG\n"
                 "Файл 67256.PNG (уже материнский) не трогается.\n"
                 "Если новое имя уже занято — файл ПРОПУСКАЕТСЯ\n"
                 "(не перезаписывается, «_2» не добавляется).\n"
                 "Перед запуском показывается карта конфликтов.")
        self.lbl_zero_hint = tk.Label(row_ffzero,
            text="67256_1.PNG → 67256.PNG   ·   конфликтные имена пропускаются",
            fg="#888", font=("Segoe UI", 8), anchor=tk.W)
        self.lbl_zero_hint.pack(side=tk.LEFT, padx=(12, 0))
        # --- Дублировать файл с суффиксами/префиксами ---
        # Блок АДАПТИВНЫЙ: поля «Суффиксы / Префикс / Удалить исходный файл»
        # перестраиваются под ширину окна (см. _reflow_variant_block) — при
        # сужении окна уходят на следующую строку, а не за правый край.
        row_ffdup = tk.Frame(box_ff); row_ffdup.pack(fill=tk.X, pady=(3, 0))
        self.lbl_variant_indent = tk.Label(row_ffdup, text="", width=15)
        self.lbl_variant_indent.pack(side=tk.LEFT, anchor=tk.N)
        self.chk_file_duplicate_variants = tk.Checkbutton(row_ffdup,
            text="Дублировать файл с суффиксами/префиксами",
            variable=self.file_duplicate_variants, command=self.update_editor_state,
            anchor=tk.W, justify=tk.LEFT)
        self.chk_file_duplicate_variants.pack(side=tk.LEFT, anchor=tk.W)
        self._tt(self.chk_file_duplicate_variants,
                 "Для каждого файла создаются копии с указанными суффиксами:\n"
                 "   суффиксы _01, _pr  →  67246_01.png, 67246_pr.png\n"
                 "   префикс new_       →  new_67246_01.png, new_67246_pr.png\n"
                 "Содержимое копий одинаковое (как у исходного файла).\n"
                 "Суффиксы перечисляются через запятую.\n"
                 "Работает вместе с ресайзом и раскладкой по артикулам.")
        self.frame_variant_fields = tk.Frame(box_ff)
        self.frame_variant_fields.pack(fill=tk.X, pady=(1, 0))
        self.lbl_variant_fields_indent = tk.Label(self.frame_variant_fields,
                                                  text="", width=15)
        self.lbl_variant_fields_indent.pack(side=tk.LEFT, anchor=tk.N)
        self.variant_inner = tk.Frame(self.frame_variant_fields)
        self.variant_inner.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.lbl_variant_suffixes = tk.Label(self.variant_inner,
                                             text="Суффиксы (через запятую):",
                                             anchor=tk.W, justify=tk.LEFT)
        self.entry_variant_suffixes = tk.Entry(self.variant_inner,
            textvariable=self.file_variant_suffixes, width=18)
        self._bind_entry(self.entry_variant_suffixes)
        self._tt(self.entry_variant_suffixes,
                 "Суффиксы копий через запятую. Например:  _01, _pr\n"
                 "Пусто — операция не выполняется.")
        self.lbl_variant_prefix = tk.Label(self.variant_inner,
                                           text="Префикс (опционально):",
                                           anchor=tk.W, justify=tk.LEFT)
        self.entry_variant_prefix = tk.Entry(self.variant_inner,
            textvariable=self.file_variant_prefix, width=8)
        self._bind_entry(self.entry_variant_prefix)
        self._tt(self.entry_variant_prefix,
                 "Добавляется в НАЧАЛО имени каждой копии.\n"
                 "Например:  new_   →   new_67246_01.png")
        self.chk_variant_delete_src = tk.Checkbutton(self.variant_inner,
            text="Удалить исходный файл",
            variable=self.file_variant_delete_src, command=self.update_editor_state)
        self._tt(self.chk_variant_delete_src,
                 "После создания копий исходный файл удаляется\n"
                 "в Корзину Windows (send2trash).")
        self._variant_mode = None
        self.variant_inner.bind("<Configure>", self._on_variant_configure)
        self._reflow_variant_block()
        row_ffdup2 = tk.Frame(box_ff); row_ffdup2.pack(fill=tk.X, pady=(1, 0))
        self.lbl_variant_hint_indent = tk.Label(row_ffdup2, text="", width=15)
        self.lbl_variant_hint_indent.pack(side=tk.LEFT, anchor=tk.N)
        self.lbl_variant_hint = tk.Label(row_ffdup2,
            text=("Для каждого файла создаются копии с указанными суффиксами "
                  "(например, 67246_01.png, 67246_pr.png). Содержимое одинаковое"),
            fg="#888", font=("Segoe UI", 8), anchor=tk.W, justify=tk.LEFT)
        self.lbl_variant_hint.pack(side=tk.LEFT)
        row_ffi = tk.Frame(box_ff); row_ffi.pack(fill=tk.X, pady=(2, 0))
        tk.Label(row_ffi, text="", width=15).pack(side=tk.LEFT)
        ffi_inner = tk.Frame(row_ffi); ffi_inner.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self.lbl_file_example = tk.Label(ffi_inner, text="", fg="#6a1b9a",
                                         font=("Consolas", 9), anchor=tk.W, justify=tk.LEFT)
        self.lbl_file_example.pack(anchor=tk.W)
        self.lbl_file_explain = tk.Label(ffi_inner, text="", fg="#888",
                                         font=("Segoe UI", 8), anchor=tk.W, justify=tk.LEFT)
        self.lbl_file_explain.pack(anchor=tk.W)

        # --- Подготовка изображений: изменение размера PNG/JPG ---
        row_rz1 = tk.Frame(box_ff); row_rz1.pack(fill=tk.X, pady=(3, 0))
        tk.Label(row_rz1, text="", width=15).pack(side=tk.LEFT)
        self.chk_file_resize = tk.Checkbutton(row_rz1,
            text="Изменять размер изображений (PNG/JPG)",
            variable=self.file_resize, command=self.update_editor_state)
        self.chk_file_resize.pack(side=tk.LEFT)
        self._tt(self.chk_file_resize,
                 "Пропорции сохраняются, обрезки нет.\n"
                 "Заданы ширина И высота — картинка вписывается в рамку,\n"
                 "свободное место прозрачное (PNG) или белое (JPG).\n"
                 "Задана только ширина (или только высота) — вторая\n"
                 "сторона считается по пропорциям.")
        self.lbl_resize_hint = tk.Label(row_rz1, text="PSD не изменяется (копируется как есть)",
                                        fg="#888", font=("Segoe UI", 8), anchor=tk.W)
        self.lbl_resize_hint.pack(side=tk.LEFT, padx=(12, 0))
        row_rz2 = tk.Frame(box_ff); row_rz2.pack(fill=tk.X, pady=(2, 0))
        tk.Label(row_rz2, text="", width=15).pack(side=tk.LEFT)
        tk.Label(row_rz2, text="Ширина (px):").pack(side=tk.LEFT)
        self.entry_resize_w = tk.Entry(row_rz2, textvariable=self.file_resize_width, width=6)
        self.entry_resize_w.pack(side=tk.LEFT, padx=(4, 10))
        self._bind_entry(self.entry_resize_w)
        self._tt(self.entry_resize_w,
                 "Ширина результата в пикселях.\nПусто — размер считается по высоте.")
        tk.Label(row_rz2, text="Высота (px):").pack(side=tk.LEFT)
        self.entry_resize_h = tk.Entry(row_rz2, textvariable=self.file_resize_height, width=6)
        self.entry_resize_h.pack(side=tk.LEFT, padx=(4, 10))
        self._bind_entry(self.entry_resize_h)
        self._tt(self.entry_resize_h,
                 "Высота результата в пикселях.\nПусто — размер считается по ширине.")
        tk.Label(row_rz2, text="DPI:").pack(side=tk.LEFT)
        self.entry_resize_dpi = tk.Entry(row_rz2, textvariable=self.file_resize_dpi, width=5)
        self.entry_resize_dpi.pack(side=tk.LEFT, padx=4)
        self._bind_entry(self.entry_resize_dpi)
        self._tt(self.entry_resize_dpi, "Плотность (DPI), записывается в файл. По умолчанию 72.")

        # --- Конвертация форматов изображений (jpg / png / webp / bmp / tiff) ---
        row_cv1 = tk.Frame(box_ff); row_cv1.pack(fill=tk.X, pady=(3, 0))
        tk.Label(row_cv1, text="", width=15).pack(side=tk.LEFT)
        self.chk_convert_format = tk.Checkbutton(row_cv1,
            text="Конвертировать формат",
            variable=self.file_convert_format, command=self.update_editor_state)
        self.chk_convert_format.pack(side=tk.LEFT)
        self._tt(self.chk_convert_format,
                 "Пересохранить изображения в выбранный формат:\n"
                 "   jpg / png / webp / bmp / tiff\n"
                 "PSD не конвертируется — пропускается.\n"
                 "PNG → JPG/BMP: прозрачность заливается белым.\n"
                 "Файл, уже в целевом формате, не конвертируется.\n"
                 "Взаимоисключающе с «Обнулить имя до артикула» и\n"
                 "«Дублировать файл с суффиксами/префиксами».")
        self.lbl_convert_hint = tk.Label(row_cv1,
            text="Конвертирует изображения в выбранный формат. PSD не конвертируется",
            fg="#888", font=("Segoe UI", 8), anchor=tk.W)
        self.lbl_convert_hint.pack(side=tk.LEFT, padx=(12, 0))
        row_cv2 = tk.Frame(box_ff); row_cv2.pack(fill=tk.X, pady=(2, 0))
        tk.Label(row_cv2, text="", width=15).pack(side=tk.LEFT)
        tk.Label(row_cv2, text="В формат:").pack(side=tk.LEFT)
        self.cmb_convert_target = ttk.Combobox(row_cv2, state="readonly",
            textvariable=self.file_convert_target, width=7,
            values=list(CONVERT_FORMATS))
        self.cmb_convert_target.pack(side=tk.LEFT, padx=(4, 10))
        self._tt(self.cmb_convert_target,
                 "Целевой формат: jpg, png, webp, bmp, tiff.\n"
                 "Файл, который уже в этом формате, не конвертируется.")
        tk.Label(row_cv2, text="Качество JPG (1–100):").pack(side=tk.LEFT)
        self.entry_convert_quality = tk.Entry(row_cv2,
            textvariable=self.file_convert_quality, width=5)
        self.entry_convert_quality.pack(side=tk.LEFT, padx=(4, 10))
        self._bind_entry(self.entry_convert_quality)
        self._tt(self.entry_convert_quality,
                 "Качество сжатия для JPG и WebP: 1–100.\nПо умолчанию 100 (максимум).")
        self.chk_convert_delete_src = tk.Checkbutton(row_cv2,
            text="Удалить исходный после конвертации",
            variable=self.file_convert_delete_src, command=self.update_editor_state)
        self.chk_convert_delete_src.pack(side=tk.LEFT)
        self._tt(self.chk_convert_delete_src,
                 "После успешной конвертации исходный файл\n"
                 "удаляется в Корзину Windows (send2trash).\n"
                 "Если файл уже в целевом формате — не удаляется.")

        box_where = tk.LabelFrame(box, text=" Куда ", font=("Segoe UI", 9, "bold"),
                                  fg="#333", padx=8, pady=4)
        box_where.pack(fill=tk.X, pady=(4, 4))
        row_wh = tk.Frame(box_where); row_wh.pack(fill=tk.X)
        rb_other = tk.Radiobutton(row_wh, text="В другую папку", variable=self.editor_where,
                                  value="other", command=self.update_editor_state)
        rb_other.pack(side=tk.LEFT, padx=(0, 10))
        self._tt(rb_other, "Копировать/переместить в другую папку")
        self.entry_dst = tk.Entry(row_wh, textvariable=self.editor_dest_path, width=30)
        self.entry_dst.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=5)
        self._bind_entry(self.entry_dst)
        self._tt(self.entry_dst, "Целевая папка назначения")
        self.btn_dst = tk.Button(row_wh, text="Обзор...", command=self.browse_dst)
        self.btn_dst.pack(side=tk.LEFT, padx=(0, 10))
        self._tt(self.btn_dst, "Выбрать целевую папку")
        rb_same = tk.Radiobutton(row_wh, text="В ту же папку", variable=self.editor_where,
                                 value="same", command=self.update_editor_state)
        rb_same.pack(side=tk.LEFT)
        self._tt(rb_same, "Работать в исходной папке (только переименование)")

        row_opt = tk.Frame(box); row_opt.pack(fill=tk.X, pady=(4, 0))
        tk.Label(row_opt, text="Опции:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        self.chk_skip = tk.Checkbutton(row_opt, text="Пропускать существующие",
                                       variable=self.editor_skip_existing)
        self.chk_skip.pack(side=tk.LEFT, padx=(0, 15))
        self._tt(self.chk_skip, "Не перезаписывать, если объект\nс таким именем уже есть")
        self.chk_date = tk.Checkbutton(row_opt, text="Обновлять дату файлов",
                                       variable=self.editor_update_date,
                                       command=self.update_editor_state)
        self.chk_date.pack(side=tk.LEFT, padx=(0, 15))
        self._tt(self.chk_date, "Обновить дату файлов до текущей:\nи «Создан», и «Изменён».\nЕсли имя не указано — только обновление даты.")
        self.chk_struct = tk.Checkbutton(row_opt, text="Сохранять структуру подпапок",
                                         variable=self.editor_keep_structure,
                                         command=self.update_editor_state)
        self.chk_struct.pack(side=tk.LEFT)
        self._tt(self.chk_struct,
                 "При копировании в другую папку сохранять вложенность папок.\n"
                 "Взаимоисключающая опция с «Раскладывать файлы по папкам\n"
                 "артикулов»: включена одна — вторая серая и снята.")

        row_run = tk.Frame(box); row_run.pack(fill=tk.X, pady=(6, 0))
        self.btn_apply = tk.Button(row_run, text="▶ Применить",
                                   command=self.start_editor, bg="#c8e6c9", width=18)
        self.btn_apply.pack(side=tk.LEFT, padx=(0, 6))
        self._tt(self.btn_apply, "Запустить операцию редактора")
        self.btn_stop_editor = tk.Button(row_run, text="⏹ Остановить",
                                         command=self.request_stop, bg="#ffcdd2",
                                         width=16, state=tk.DISABLED)
        self.btn_stop_editor.pack(side=tk.LEFT, padx=(0, 10))
        self._tt(self.btn_stop_editor, "Прервать операцию")
        self.btn_undo = tk.Button(row_run, text="↶ Отменить последнюю операцию",
                                  command=self.undo_last_operation, width=30)
        self.btn_undo.pack(side=tk.LEFT)
        self._tt(self.btn_undo, "Откатить последнюю операцию по журналу.\nУдаление в Корзину не откатывается.")
        self.lbl_journal = tk.Label(row_run, text="", fg="#666", font=("Segoe UI", 8))
        self.lbl_journal.pack(side=tk.LEFT, padx=10)

        self.progress = ttk.Progressbar(box, mode='determinate', maximum=100)
        self.progress.pack(fill=tk.X, pady=(6, 0))
        self.lbl_progress = tk.Label(box, text="", anchor=tk.W,
                                     fg="#444", font=("Segoe UI", 8))
        self.lbl_progress.pack(fill=tk.X)
        self.lbl_editor_info = tk.Label(box, text="Записей: 0", anchor=tk.E,
                                        fg="#444", font=("Segoe UI", 8))
        self.lbl_editor_info.pack(fill=tk.X)

        self.update_journal_label()

    def _build_filters(self, parent):
        r1 = tk.Frame(parent); r1.pack(fill=tk.X, pady=1)
        tk.Label(r1, text="Расширения:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        e = tk.Entry(r1, textvariable=self.editor_filter_exts, width=18); e.pack(side=tk.LEFT, padx=4)
        self._bind_entry(e); self._tt(e, "Список расширений через запятую")
        tk.Label(r1, text="Маска:").pack(side=tk.LEFT, padx=(10, 0))
        e = tk.Entry(r1, textvariable=self.editor_filter_mask, width=18); e.pack(side=tk.LEFT, padx=4)
        self._bind_entry(e); self._tt(e, "Маска имени файла (например, *_01).\nБез точки в маске сравнивается имя БЕЗ расширения.\n*_01 находит _01, _1, _001 и _02_2 как _02.")
        r2 = tk.Frame(parent); r2.pack(fill=tk.X, pady=1)
        tk.Label(r2, text="Размер КБ:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        tk.Label(r2, text="от").pack(side=tk.LEFT)
        e = tk.Entry(r2, textvariable=self.editor_filter_size_min, width=10); e.pack(side=tk.LEFT, padx=3)
        self._bind_entry(e)
        tk.Label(r2, text="до").pack(side=tk.LEFT)
        e = tk.Entry(r2, textvariable=self.editor_filter_size_max, width=10); e.pack(side=tk.LEFT, padx=3)
        self._bind_entry(e)
        r3 = tk.Frame(parent); r3.pack(fill=tk.X, pady=1)
        tk.Label(r3, text="Дата создания:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        tk.Label(r3, text="от").pack(side=tk.LEFT)
        e = tk.Entry(r3, textvariable=self.editor_filter_date_create_from, width=13); e.pack(side=tk.LEFT, padx=3)
        self._bind_entry(e)
        tk.Label(r3, text="до").pack(side=tk.LEFT)
        e = tk.Entry(r3, textvariable=self.editor_filter_date_create_to, width=13); e.pack(side=tk.LEFT, padx=3)
        self._bind_entry(e)
        r4 = tk.Frame(parent); r4.pack(fill=tk.X, pady=1)
        tk.Label(r4, text="Дата изменения:", width=15, anchor=tk.W).pack(side=tk.LEFT)
        tk.Label(r4, text="от").pack(side=tk.LEFT)
        e = tk.Entry(r4, textvariable=self.editor_filter_date_mod_from, width=13); e.pack(side=tk.LEFT, padx=3)
        self._bind_entry(e)
        tk.Label(r4, text="до").pack(side=tk.LEFT)
        e = tk.Entry(r4, textvariable=self.editor_filter_date_mod_to, width=13); e.pack(side=tk.LEFT, padx=3)
        self._bind_entry(e)
        # ---- Подсказка форматов дат: grid, ровный столбик ----
        tip = tk.Frame(parent)
        tip.pack(fill=tk.X, pady=(3, 0), padx=15)
        tip.columnconfigure(1, weight=0)
        tk.Label(tip, text="Форматы дат:",
                 fg="#888", font=("Segoe UI", 7),
                 anchor=tk.W, justify=tk.LEFT
                 ).grid(row=0, column=0, sticky=tk.W)
        tk.Label(tip, text="01.01.2025, 01-01-2025, 01/01/2025",
                 fg="#888", font=("Segoe UI", 7),
                 anchor=tk.W, justify=tk.LEFT
                 ).grid(row=0, column=1, sticky=tk.W, padx=(4, 0))
        tk.Label(tip, text="2025.01.01, 2025-01-01, 2025/01/01",
                 fg="#888", font=("Segoe UI", 7),
                 anchor=tk.W, justify=tk.LEFT
                 ).grid(row=1, column=1, sticky=tk.W, padx=(4, 0))

    def _build_notebook(self, parent):
        nb_frame = tk.Frame(parent); nb_frame.pack(fill=tk.BOTH, expand=True, padx=0, pady=0)
        self.notebook = ttk.Notebook(nb_frame); self.notebook.pack(fill=tk.BOTH, expand=True)
        tab1 = tk.Frame(self.notebook); self.notebook.add(tab1, text=" Сканирование — отчёт ")
        bar1 = tk.Frame(tab1); bar1.pack(fill=tk.X, pady=(4, 0))
        tk.Button(bar1, text="Очистить", command=lambda: self.clear_log(self.log_scan)).pack(side=tk.LEFT, padx=2)
        tk.Button(bar1, text="💾 Сохранить отчёт",
                  command=lambda: self.save_log(self.log_scan, "scan_report.txt")).pack(side=tk.LEFT, padx=2)
        self.log_scan = scrolledtext.ScrolledText(tab1, wrap=tk.WORD, state=tk.DISABLED,
                                                  bg="#fafafa", font=("Consolas", 10))
        self.log_scan.pack(fill=tk.BOTH, expand=True, pady=4)
        self._setup_log_tags(self.log_scan)
        tab2 = tk.Frame(self.notebook); self.notebook.add(tab2, text=" Редактор — отчёт ")
        bar2 = tk.Frame(tab2); bar2.pack(fill=tk.X, pady=(4, 0))
        tk.Button(bar2, text="Очистить", command=lambda: self.clear_log(self.log_edit)).pack(side=tk.LEFT, padx=2)
        tk.Button(bar2, text="💾 Сохранить отчёт",
                  command=lambda: self.save_log(self.log_edit, "editor_report.txt")).pack(side=tk.LEFT, padx=2)
        self.btn_edit_csv = tk.Button(bar2, text="📊 Сохранить в CSV",
                                      command=self.save_report_csv)
        self.btn_edit_csv.pack(side=tk.LEFT, padx=2)
        self.btn_results = tk.Button(bar2, text="📋 Результаты",
                                     command=self.show_operation_results)
        self.btn_results.pack(side=tk.LEFT, padx=2)
        self.log_edit = scrolledtext.ScrolledText(tab2, wrap=tk.WORD, state=tk.DISABLED,
                                                  bg="#f7fbe7", font=("Consolas", 10))
        self.log_edit.pack(fill=tk.BOTH, expand=True, pady=4)
        self._setup_log_tags(self.log_edit)

    # ---------- Логи ----------
    def clear_log(self, widget):
        widget.config(state=tk.NORMAL); widget.delete(1.0, tk.END); widget.config(state=tk.DISABLED)

    def save_log(self, widget, default_name):
        fp = filedialog.asksaveasfilename(defaultextension=".txt",
            filetypes=[("Текстовые файлы", "*.txt"), ("Все файлы", "*.*")],
            initialfile=default_name)
        if fp:
            try:
                content = widget.get(1.0, tk.END)
                with open(fp, "w", encoding="utf-8") as f: f.write(content)
                messagebox.showinfo("Успех", f"Сохранено:\n{fp}")
            except Exception as e:
                messagebox.showerror("Ошибка", f"Не удалось: {e}")

    @staticmethod
    def _setup_log_tags(widget):
        """Теги подсветки журнала: error — красный, success — зелёный, duplicate — жёлтый."""
        for name, opts in LOG_TAG_STYLES.items():
            try: widget.tag_configure(name, **opts)
            except Exception: pass

    def log_message(self, which, msg, tag=None):
        widget = self.log_scan if which == "scan" else self.log_edit
        widget.config(state=tk.NORMAL)
        use_tag = tag if tag is not None else log_line_tag(msg)
        if use_tag:
            widget.insert(tk.END, msg + "\n", use_tag)
        else:
            widget.insert(tk.END, msg + "\n")
        widget.see(tk.END); widget.config(state=tk.DISABLED)

    # ---------- Структура отчёта, CSV, «Результаты операции» ----------
    def save_report_csv(self):
        """Кнопка «📊 Сохранить в CSV» — структура отчёта последней операции."""
        st = getattr(self, 'last_editor_report', None)
        if not st or not st.get('groups'):
            messagebox.showinfo(
                "Нет данных",
                "Нет структуры отчёта: сначала выполните операцию в редакторе.")
            return
        fp = filedialog.asksaveasfilename(
            defaultextension=".csv",
            filetypes=[("CSV (Excel)", "*.csv"), ("Все файлы", "*.*")],
            initialfile="editor_report.csv")
        if not fp:
            return
        try:
            n = write_report_csv(st, fp)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось сохранить CSV:\n{e}"); return
        messagebox.showinfo("Успех", f"Сохранено строк: {n}\n{fp}")

    def _maybe_show_operation_results(self):
        """После операции в редакторе — окно «Результаты операции. Дальнейшее действие»."""
        st = getattr(self, 'last_editor_report', None)
        if not st or not st.get('groups') or st.get('interrupted'):
            return
        try:
            self.root.after(60, self.show_operation_results)
        except Exception:
            pass

    def show_operation_results(self):
        """Окно «Результаты операции. Дальнейшее действие» по структуре отчёта."""
        st = getattr(self, 'last_editor_report', None)
        if not st:
            messagebox.showinfo("Нет результатов",
                                "Сначала выполните операцию в редакторе.")
            return None
        win = getattr(self, '_results_window', None)
        if win is not None:
            try:
                if win.winfo_exists():
                    win.lift(); return win
            except Exception:
                pass
        win = OperationResultsDialog(self.root, st, on_close=self._on_results_closed)
        self._results_window = win
        return win

    def _on_results_closed(self, win):
        if getattr(self, '_results_window', None) is win:
            self._results_window = None

    # ---------- Горячие клавиши ----------
    def _on_ctrl_key(self, event):
        w, c = event.widget, event.keycode
        if c == VK_V: return self._paste(w)
        if c == VK_C: return self._copy(w)
        if c == VK_X: return self._cut(w)
        if c == VK_A: return self._select_all(w)
        return None

    def _on_shift_key(self, event):
        w, c = event.widget, event.keycode
        if c == VK_INSERT: return self._paste(w)
        if c == VK_DELETE: return self._cut(w)
        return None

    def _paste(self, widget, event=None):
        try:
            text = self.root.clipboard_get()
            if not isinstance(text, str): return "break"
            text = text.replace("\r", "").replace("\n", "").strip()
            try: widget.delete(tk.SEL_FIRST, tk.SEL_LAST)
            except tk.TclError: pass
            widget.insert(tk.INSERT, text)
        except Exception: pass
        return "break"

    def _copy(self, widget, event=None):
        try:
            sel = widget.selection_get()
            self.root.clipboard_clear(); self.root.clipboard_append(sel)
        except Exception: pass
        return "break"

    def _cut(self, widget, event=None):
        try:
            sel = widget.selection_get()
            self.root.clipboard_clear(); self.root.clipboard_append(sel)
            widget.delete(tk.SEL_FIRST, tk.SEL_LAST)
        except Exception: pass
        return "break"

    def _select_all(self, widget, event=None):
        try: widget.select_range(0, tk.END); widget.icursor(tk.END)
        except Exception: pass
        return "break"

    def _context_menu(self, event):
        w = event.widget
        m = tk.Menu(self.root, tearoff=0)
        m.add_command(label="Вырезать", command=lambda: self._cut(w))
        m.add_command(label="Копировать", command=lambda: self._copy(w))
        m.add_command(label="Вставить", command=lambda: self._paste(w))
        m.add_separator()
        m.add_command(label="Выделить всё", command=lambda: self._select_all(w))
        try: m.tk_popup(event.x_root, event.y_root)
        finally: m.grab_release()
        return "break"

    def _bind_entry(self, entry):
        entry.bind("<Control-KeyPress>", self._on_ctrl_key)
        entry.bind("<Shift-KeyPress>", self._on_shift_key)
        entry.bind("<Button-3>", self._context_menu)

    # ---------- Диалоги ----------
    def show_about(self):
        AboutDialog(self.root)

    def show_help(self):
        HelpDialog(self.root)

    def browse_folder(self):
        f = filedialog.askdirectory()
        if f: self.path_var.set(f); self.save_settings()
    def browse_manual(self):
        f = filedialog.askdirectory()
        if f: self.editor_manual_path.set(f)
    def browse_dst(self):
        f = filedialog.askdirectory()
        if f: self.editor_dest_path.set(f)

    def open_scan_settings(self):
        dlg = ScanSettingsDialog(self.root, self.scan_settings, self)
        self.root.wait_window(dlg)
        if dlg.result:
            self.scan_settings.update(dlg.result)
            self.update_scan_info(); self.save_settings(); self.update_editor_state()

    def open_general_settings(self):
        dlg = GeneralSettingsDialog(self.root, self.general_settings, self)
        self.root.wait_window(dlg)
        if dlg.result:
            self.general_settings.update(dlg.result)
            self.tooltips_enabled = self.general_settings.get('show_tooltips', True)
            self.save_settings()

    def open_scan_table(self):
        if not self.last_scan_results:
            messagebox.showinfo("Нет данных", "Результат скана пуст. Сначала выполните сканирование.")
            return
        dlg = ScanTableDialog(self.root, self.last_scan_results, self.checked_scan_indices)
        self.root.wait_window(dlg)
        if dlg.result is not None:
            self.checked_scan_indices = set(dlg.result); self.update_editor_state()

    # ---------- Информация ----------
    def update_scan_info(self):
        s = self.scan_settings
        exts = s.get('exts')
        ext_str = "все файлы" if exts is None else ", ".join(sorted(exts))
        if s.get('compare'):
            mode = "нет парного" if s.get('compare_mode') == 'missing_pair' else "нет основного"
            txt = f"Скан: сравнение | {s['mask']} ↔ {s['compare_mask']} | {mode} | {ext_str}"
        else:
            mode = "ЕСТЬ" if s.get('find_mode') == 'exists' else "НЕТ"
            txt = f"Скан: поиск | {s['mask']} | где {mode} | {ext_str}"
        if parse_number_mask(s.get('mask', '')) is not None or \
           (s.get('compare') and parse_number_mask(s.get('compare_mask', '')) is not None):
            txt += " | номера: " + ("ВКЛ" if s.get('mask_normalize', True) else "ВЫКЛ")
        if s.get('use_list'):
            n = len(s.get('list_articles', []))
            mm = 'точн' if s.get('list_match') == 'exact' else 'содерж'
            txt += f" | список: {n} ({mm})"
        target = normalize_scan_target(s.get('scan_target', 'folders'))
        if target != SCAN_TARGET_FOLDERS:
            txt += f" | искать: {SCAN_TARGET_LABELS.get(target, target)}"
        self.lbl_scan_info.config(text=txt)

    def _get_sample_article_from_list(self):
        for a in self.scan_settings.get('list_articles', []):
            if a.isdigit(): return a
        return "art001"

    def _get_sample_ext(self):
        ch = self.scan_settings.get('ext_choice', EXT_ALL)
        if ch == EXT_JPG: return ".jpg"
        elif ch == EXT_PNG: return ".png"
        elif ch == EXT_CUSTOM:
            raw = self.scan_settings.get('custom_ext', '')
            first = raw.split(',')[0].strip()
            if first:
                if not first.startswith('.'): first = '.' + first
                return first
            return ".jpg"
        return ".jpg"

    def _get_scan_sample_filename(self):
        if not self.last_scan_results: return None
        idx = min(self.checked_scan_indices) if self.checked_scan_indices else 0
        if not (0 <= idx < len(self.last_scan_results)): return None
        rec = self.last_scan_results[idx]
        for fname in rec.get('files', []):
            base, ext = os.path.splitext(fname)
            if ext: return fname
        return None

    def _get_scan_sample_folder(self):
        if not self.last_scan_results: return None
        idx = min(self.checked_scan_indices) if self.checked_scan_indices else 0
        if not (0 <= idx < len(self.last_scan_results)): return None
        return os.path.basename(self.last_scan_results[idx]['folder_abs'])

    def _get_sample_folder_name(self):
        name = self._get_scan_sample_folder()
        if name: return name
        return self._get_sample_article_from_list()

    def _get_sample_file_name(self):
        name = self._get_scan_sample_filename()
        if name: return name
        return f"{self._get_sample_article_from_list()}{self._get_sample_ext()}"

    def _apply_rename_all(self, base, ren_from, ren_to, add_position):
        if ren_from:
            return base.replace(ren_from, ren_to)
        elif ren_to:
            if add_position == "prefix": return ren_to + base
            return base + ren_to
        return base

    def _get_normalize_want(self):
        """Поле «только №» -> (номер | None, текст ошибки | None)."""
        raw = self.file_normalize_number.get().strip() if hasattr(self, 'file_normalize_number') else ""
        if not raw:
            return None, None
        try:
            num = int(raw)
            if num < 0: raise ValueError
        except ValueError:
            return None, (f"Номер «{raw}» — нужно целое неотрицательное число\n"
                          f"(например 1 — нормализовать только номер 01).")
        return num, None

    def preview_normalize(self):
        """Предпросмотр нормализации номера: только пишет в журнал, ничего не меняет."""
        if self.is_processing:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции.")
            return
        want, err = self._get_normalize_want()
        if err:
            messagebox.showerror("Ошибка", err); return
        source_items, err = self._get_source_items()
        if err:
            messagebox.showerror("Ошибка", err); return
        filters = None
        if self.file_filter_mode.get() == "filtered":
            filters, ferr = self._parse_filters()
            if ferr == "CANCEL": return
            if ferr:
                messagebox.showerror("Ошибка даты", ferr); return

        LIMIT = 500
        lines = []
        n_change = n_same = n_notnum = n_exists = n_missing = 0
        for rec in source_items:
            folder_name = os.path.basename(os.path.normpath(rec['folder_abs']))
            for fname in rec.get('files', []):
                src_file = os.path.join(rec['folder_abs'], fname)
                if not safe_isfile(src_file):
                    n_missing += 1
                    continue
                if (self.file_filter_mode.get() == "filtered"
                        and not self._file_matches_filters(src_file, filters)):
                    continue
                new_name = normalize_filename(fname, folder_name, want)
                if new_name is None:
                    n_notnum += 1
                    if len(lines) < LIMIT:
                        lines.append(f"  [~] {fname}  →  (не разбирается как "
                                     f"«{folder_name}_<номер>» — не трогаем)")
                elif new_name == fname:
                    n_same += 1
                    if len(lines) < LIMIT:
                        lines.append(f"  [=] {fname}  →  {new_name}   (без изменений)")
                elif safe_exists(os.path.join(rec['folder_abs'], new_name)):
                    n_exists += 1
                    if len(lines) < LIMIT:
                        lines.append(f"  [!] {fname}  →  {new_name}   (уже существует — будет пропущен)")
                else:
                    n_change += 1
                    if len(lines) < LIMIT:
                        lines.append(f"  [+] {fname}  →  {new_name}")

        total = n_change + n_same + n_notnum + n_exists
        self.log_message("edit", "")
        self.log_message("edit", "=== ПРЕДПРОСМОТР НОРМАЛИЗАЦИИ НОМЕРА (ничего не изменено) ===")
        self.log_message("edit", "Номер: " + ("любой" if want is None else str(want).zfill(2)))
        for ln in lines:
            self.log_message("edit", ln)
        if total > LIMIT:
            self.log_message("edit", f"  … показано {LIMIT} строк из {total}")
        if n_missing > 0:
            self.log_message("edit", f"  (пропущено несуществующих файлов: {n_missing})")
        self.log_message("edit",
                         f"Итого: переименовать {n_change}, без изменений {n_same}, "
                         f"не число {n_notnum}, имя занято {n_exists}")
        self.log_message("edit", "=" * 55)
        self.status_var.set(f"Предпросмотр нормализации: переименовать {n_change}")

    def _update_folder_example(self):
        if not hasattr(self, 'lbl_folder_example'): return
        if not self.work_folders.get():
            self.lbl_folder_example.config(text="")
            self.lbl_folder_explain.config(text="")
            return
        action = self.folder_action.get()
        where = self.editor_where.get()
        ren_from = self.folder_replace_from.get()
        ren_to = self.folder_replace_to.get()
        add_pos = self.folder_add_position.get()
        if hasattr(self, 'frame_folder_add_pos'):
            if not ren_from and ren_to:
                self.frame_folder_add_pos.pack(side=tk.LEFT, padx=(4, 0))
            else:
                self.frame_folder_add_pos.pack_forget()
        base = self._get_sample_folder_name()
        if action == "delete":
            self.lbl_folder_example.config(text=f"Пример: {base} → (в корзину)")
            self.lbl_folder_explain.config(text="Папка будет удалена вместе с содержимым.")
            return
        new_base = self._apply_rename_all(base, ren_from, ren_to, add_pos)
        changed = (new_base != base)
        if where == "other" and changed:
            dest_dir = self.editor_dest_path.get().strip()
            short = dest_dir.rstrip("\\/").replace("/", "\\").split("\\")[-1] if dest_dir else "dest"
            example = f"Пример: {base} → ...\\{short}\\{new_base}"
        else:
            example = f"Пример: {base} → {new_base}"
        if not ren_from and not ren_to:
            example += "   (имя папки не изменится)"
        self.lbl_folder_example.config(text=example)
        if action == "copy" and where == "same": act = "Создастся копия папки. Оригинал останется."
        elif action == "move" and where == "same": act = "Папка переименуется на месте. Оригинал исчезнет."
        elif action == "copy" and where == "other": act = "Копия папки появится в целевой папке. Оригинал останется."
        elif action == "move" and where == "other": act = "Папка переедет в целевую папку. Оригинал исчезнет."
        else: act = ""
        if not ren_from and not ren_to:
            name = "Имя папки не изменится."
        elif ren_from and not ren_to:
            name = f"Все «{ren_from}» удалятся из имени."
        elif not ren_from and ren_to:
            pos = "в начало" if add_pos == "prefix" else "в конец"
            name = f"«{ren_to}» добавится {pos} имени."
        else:
            name = f"Все «{ren_from}» заменятся на «{ren_to}»."
        if not changed and ren_from:
            name = f"«{ren_from}» не найдено в имени папки."
        if where == "same" and not changed and action in ("copy", "move"):
            act = "Имя не изменится. Копия в ту же папку невозможна — папка уже на месте."
            name = ""
        self.lbl_folder_explain.config(text=(act + " " + name).strip())

    def _update_file_example(self):
        if not hasattr(self, 'lbl_file_example'): return
        if not self.work_files.get():
            self.lbl_file_example.config(text="")
            self.lbl_file_explain.config(text="")
            return
        action = self.file_action.get()
        where = self.editor_where.get()
        ren_from = self.file_replace_from.get()
        ren_to = self.file_replace_to.get()
        add_pos = self.file_add_position.get()
        upd_date = self.editor_update_date.get()
        # Префикс / суффикс имени файла (те же поля, что и в _process_file_item)
        pfx = self.file_prefix.get() if hasattr(self, 'file_prefix') else ""
        sfx = self.file_suffix.get() if hasattr(self, 'file_suffix') else ""
        if hasattr(self, 'frame_file_add_pos'):
            if not ren_from and ren_to:
                self.frame_file_add_pos.pack(side=tk.LEFT, padx=(4, 0))
            else:
                self.frame_file_add_pos.pack_forget()
        src_full = self._get_sample_file_name()
        base, ext = os.path.splitext(src_full)
        if action == "delete":
            self.lbl_file_example.config(text=f"Пример: {src_full} → (в корзину)")
            self.lbl_file_explain.config(text="Файл будет удалён в Корзину Windows.")
            return
        if self.file_normalize.get():
            # Предпросмотр нормализации номера: _1 → _01, _001 → _01, _02_2 → _02_2
            want, _err = self._get_normalize_want()
            folder_sample = self._get_sample_folder_name()
            norm_full = normalize_filename(src_full, folder_sample, want)
            if norm_full is not None and (pfx or sfx):
                nb, ne = os.path.splitext(norm_full)
                norm_full = f"{pfx}{nb}{sfx}{ne}"
            if norm_full is None:
                example = (f"Пример: {src_full} → (не разбирается как "
                           f"«{folder_sample}_<номер>» — не трогаем)")
                explain = "Нормализация номера: такой файл останется с прежним именем."
            elif norm_full == src_full:
                example = f"Пример: {src_full} → {norm_full}   (номер уже правильный)"
                explain = "Нормализация номера: имя не изменится."
            else:
                example = f"Пример: {src_full} → {norm_full}"
                explain = ("Нормализация номера: номер станет двузначным, "
                           "вариант после него (_2, _1) сохранится.")
            self.lbl_file_example.config(text=example)
            self.lbl_file_explain.config(text=explain)
            return
        if self.file_zero_name.get():
            # Предпросмотр «Обнулить имя до артикула»: остаётся только артикул.
            art = file_article(src_full)
            zero_full = zero_name_target(src_full, art)
            if zero_full == src_full:
                example = f"Пример: {src_full} → {zero_full}   (уже материнское имя)"
                explain = "Обнулить имя до артикула: имя не изменится."
            else:
                example = f"Пример: {src_full} → {zero_full}"
                explain = ("Обнулить имя до артикула: останется только артикул "
                           "(хвосты _1, _pr, пробелы убираются). "
                           "Занятое имя — файл пропускается.")
            self.lbl_file_example.config(text=example)
            self.lbl_file_explain.config(text=explain)
            return
        new_base = self._apply_rename_all(base, ren_from, ren_to, add_pos)
        if pfx or sfx:
            new_base = f"{pfx}{new_base}{sfx}"
        # Конвертация формата: расширение в примере — целевое.
        out_ext = ext
        converted = False
        if (self.file_convert_format.get() and ext.lower() not in PSD_EXTS
                and ext.lower() in CONVERT_SOURCE_EXTS):
            cv_fmt = normalize_convert_format(self.file_convert_target.get())
            if ext.lower() not in CONVERT_SAME_EXTS.get(cv_fmt, ()):
                out_ext = convert_target_ext(cv_fmt)
                converted = True
        dst_full = new_base + out_ext
        changed = (new_base != base) or (out_ext != ext)
        if where == "other" and changed:
            dest_dir = self.editor_dest_path.get().strip()
            short = dest_dir.rstrip("\\/").replace("/", "\\").split("\\")[-1] if dest_dir else "dest"
            if self.file_group_article.get() if hasattr(self, 'file_group_article') else False:
                example = f"Пример: {src_full} → ...\\{short}\\<артикул>\\{dst_full}"
            else:
                example = f"Пример: {src_full} → ...\\{short}\\{dst_full}"
        else:
            example = f"Пример: {src_full} → {dst_full}"
        if not ren_from and not ren_to and not pfx and not sfx and not converted:
            example += "   (имя файла не изменится)"
        self.lbl_file_example.config(text=example)
        if action == "copy" and where == "same": act = "Создастся копия файла. Оригинал останется."
        elif action == "move" and where == "same": act = "Файл переименуется на месте. Оригинал исчезнет."
        elif action == "copy" and where == "other": act = "Копия появится в целевой папке. Оригинал останется."
        elif action == "move" and where == "other": act = "Файл переедет в целевую папку. Оригинал исчезнет."
        else: act = ""
        if not ren_from and not ren_to:
            name = ("Имя файла не изменится." if not (pfx or sfx or converted) else "")
            if upd_date:
                act = "Дата файла будет обновлена."
        elif ren_from and not ren_to:
            name = f"Все «{ren_from}» удалятся из имени."
        elif not ren_from and ren_to:
            pos = "в начало" if add_pos == "prefix" else "в конец"
            name = f"«{ren_to}» добавится {pos} имени."
        else:
            name = f"Все «{ren_from}» заменятся на «{ren_to}»."
        if converted:
            fmt_name = normalize_convert_format(self.file_convert_target.get()).upper()
            cv_text = f"Формат изменится на {fmt_name}."
            name = (name + " " + cv_text).strip() if name else cv_text
        if not changed and ren_from:
            name = f"«{ren_from}» не найдено в имени файла."
        if pfx or sfx:
            parts = []
            if pfx: parts.append(f"префикс «{pfx}»")
            if sfx: parts.append(f"суффикс «{sfx}» (перед расширением)")
            extra = "Добавится " + " и ".join(parts) + "."
            name = (extra + " " + name).strip()
        if where == "same" and not changed and action in ("copy", "move"):
            if upd_date:
                act = "Имя не изменится. Копия не создастся — файл уже на месте, но дата файла будет обновлена."
                name = ""
            else:
                act = "Имя не изменится. Копия в ту же папку невозможна — файл уже на месте."
                name = ""
        self.lbl_file_explain.config(text=(act + " " + name).strip())

    def update_editor_state(self):
        # === Удаление доступно только при наличии send2trash ===
        if not HAS_SEND2TRASH:
            if self.folder_action.get() == 'delete':
                self.folder_action.set('copy')
            if self.file_action.get() == 'delete':
                self.file_action.set('copy')
        st_del = tk.NORMAL if HAS_SEND2TRASH else tk.DISABLED
        for rb in (getattr(self, 'rb_folder_delete', None),
                   getattr(self, 'rb_file_delete', None)):
            if rb is not None:
                rb.config(state=st_del)

        # === Работа с папками ===
        folder_ok = self.work_folders.get()
        folder_action = self.folder_action.get()
        st_f = tk.NORMAL if folder_ok else tk.DISABLED
        for w in [self.entry_folder_from, self.entry_folder_to]:
            w.config(state=st_f)

        # === Работа с файлами ===
        files_blocked_by_delete = (folder_ok and folder_action == 'delete')
        if files_blocked_by_delete: self.work_files.set(False)
        file_ok = self.work_files.get() and not files_blocked_by_delete
        st_ff = tk.NORMAL if file_ok else tk.DISABLED
        # Аудит конфликтов: при действии «Удалить» (файлы) переименование,
        # суффикс/префикс, нормализация номера и ресайз не применяются —
        # файл просто уходит в Корзину. Поля блокируются, чтобы не выглядели
        # рабочими; радиокнопки действия/«Что» остаются активными.
        delete_on = bool(file_ok and self.file_action.get() == 'delete')
        st_edit = tk.DISABLED if delete_on else st_ff
        norm_on = bool(file_ok and self.file_normalize.get() and not delete_on)
        zero_on = bool(file_ok and self.file_zero_name.get() and not delete_on)
        variant_on = bool(file_ok and self.file_duplicate_variants.get() and not delete_on)
        # При включённой нормализации номера / обнулении имени ручная замена
        # «Заменить … на …» не используется.
        st_ren = tk.DISABLED if (norm_on or zero_on or delete_on) else st_ff
        for w in [self.entry_file_from, self.entry_file_to]:
            w.config(state=st_ren)
        self.chk_file_normalize.config(state=st_edit)
        self.entry_file_normalize_number.config(state=tk.NORMAL if norm_on else tk.DISABLED)
        self.btn_preview_norm.config(state=tk.NORMAL if norm_on else tk.DISABLED)
        # --- «Обнулить имя до артикула» ↔ «Дублировать с суффиксами» ↔
        #     «Конвертировать формат» — взаимоисключающие (активна одна) ---
        convert_on = bool(file_ok and self.file_convert_format.get() and not delete_on)
        self.chk_file_zero_name.config(
            state=(tk.DISABLED if (st_edit == tk.DISABLED or variant_on
                                   or convert_on) else tk.NORMAL))
        self.chk_file_duplicate_variants.config(
            state=(tk.DISABLED if (st_edit == tk.DISABLED or zero_on
                                   or convert_on) else tk.NORMAL))
        # «Конвертировать формат»: при действии «Удалить» (delete_on/st_edit)
        # и при включённых «Обнулить имя» / «Дублировать» — серая.
        self.chk_convert_format.config(
            state=(tk.DISABLED if (st_edit == tk.DISABLED or zero_on
                                   or variant_on) else tk.NORMAL))
        # Поля конвертации активны только при включённой галочке.
        st_cv = tk.NORMAL if convert_on else tk.DISABLED
        self.cmb_convert_target.config(state=("readonly" if convert_on else tk.DISABLED))
        self.entry_convert_quality.config(state=st_cv)
        self.lbl_convert_hint.config(fg=("#222" if convert_on else "#888"))
        if not HAS_SEND2TRASH and self.file_convert_delete_src.get():
            self.file_convert_delete_src.set(False)
        self.chk_convert_delete_src.config(
            state=(st_cv if HAS_SEND2TRASH else tk.DISABLED))
        self.lbl_zero_hint.config(fg=("#222" if zero_on else "#888"))
        st_var = tk.NORMAL if variant_on else tk.DISABLED
        for w in (self.entry_variant_suffixes, self.entry_variant_prefix):
            w.config(state=st_var)
        self.lbl_variant_hint.config(fg=("#222" if variant_on else "#888"))
        if not HAS_SEND2TRASH and self.file_variant_delete_src.get():
            self.file_variant_delete_src.set(False)
        self.chk_variant_delete_src.config(
            state=(st_var if HAS_SEND2TRASH else tk.DISABLED))
        self.rb_file_all.config(state=st_ff)
        self.rb_file_filtered.config(state=st_ff)
        if files_blocked_by_delete:
            self.chk_work_files.config(state=tk.DISABLED)
        else:
            self.chk_work_files.config(state=tk.NORMAL)

        if file_ok and self.file_filter_mode.get() == "filtered":
            self.frame_filters.pack(fill=tk.X, pady=(3, 3))
        else:
            self.frame_filters.pack_forget()

        manual = self.editor_source.get() == "manual"
        st = tk.NORMAL if manual else tk.DISABLED
        self.entry_manual.config(state=st)
        self.btn_manual.config(state=st)
        if manual:
            self.btn_open_table.config(state=tk.DISABLED)
            self.lbl_checked_info.config(text="")
        else:
            n_total = len(self.last_scan_results)
            n_chk = len(self.checked_scan_indices)
            if n_total == 0:
                self.btn_open_table.config(state=tk.DISABLED, text="📋 Таблица (пусто)")
                self.lbl_checked_info.config(text="")
            else:
                if n_chk == 0: note = "не отмечено"
                elif n_chk == n_total: note = f"выбрано всё ({n_total})"
                else: note = f"выбрано {n_chk} из {n_total}"
                self.btn_open_table.config(state=tk.NORMAL, text=f"📋 Открыть таблицу ({n_total})")
                self.lbl_checked_info.config(text=f"({note})")

        other = self.editor_where.get() == "other"
        st = tk.NORMAL if other else tk.DISABLED
        self.entry_dst.config(state=st)
        self.btn_dst.config(state=st)

        # === Подготовка изображений: суффикс/префикс, артикулы, ресайз ===
        self.entry_file_suffix.config(state=st_edit)
        self.entry_file_prefix.config(state=st_edit)
        self.chk_file_resize.config(state=st_edit)
        resize_on = bool(file_ok and self.file_resize.get() and not delete_on)
        st_rz = tk.NORMAL if resize_on else tk.DISABLED
        for w in (self.entry_resize_w, self.entry_resize_h, self.entry_resize_dpi):
            w.config(state=st_rz)

        # --- Взаимоисключающие опции (автоблокировка):
        #     «Сохранять структуру подпапок» ↔ «Раскладывать файлы по папкам
        #     артикулов». Активна одна — вторая серая и снята; обе сняты —
        #     обе доступны. Раскладка по артикулам, кроме того, возможна
        #     только при «В другую папку» и не при действии «Удалить».
        group_avail = bool(file_ok and other and not delete_on)
        if not group_avail:
            # Раскладка недоступна (не «В другую папку» / нет файлов / «Удалить»):
            # галочка просто серая, значение не трогаем — вернётся при смене режима.
            self.chk_group_article.config(state=tk.DISABLED)
            self.chk_struct.config(state=tk.NORMAL)
        elif self.file_group_article.get():
            # Раскладка по артикулам включена → структура подпапок снимается и серая
            if self.editor_keep_structure.get():
                self.editor_keep_structure.set(False)
            self.chk_group_article.config(state=tk.NORMAL)
            self.chk_struct.config(state=tk.DISABLED)
        elif self.editor_keep_structure.get():
            # Структура подпапок включена → раскладка по артикулам снимается и серая
            self.chk_group_article.config(state=tk.DISABLED)
            self.chk_struct.config(state=tk.NORMAL)
        else:
            self.chk_group_article.config(state=tk.NORMAL)
            self.chk_struct.config(state=tk.NORMAL)

        # --- Дубликаты артикулов: только «В другую папку» и не при «Удалить» ---
        dup_ok = bool(group_avail)
        if not dup_ok and self.file_duplicates_only.get():
            self.file_duplicates_only.set(False)
        self.chk_duplicates_only.config(state=tk.NORMAL if dup_ok else tk.DISABLED)

        # --- «Обновлять дату файлов» не нужна, когда всё выбранное — удаление ---
        active_actions = []
        if self.work_folders.get():
            active_actions.append(self.folder_action.get())
        if self.work_files.get():
            active_actions.append(self.file_action.get())
        upd_avail = any(a != 'delete' for a in active_actions)
        if not upd_avail and self.editor_update_date.get():
            self.editor_update_date.set(False)
        self.chk_date.config(state=tk.NORMAL if upd_avail else tk.DISABLED)

        # === Логика блокировки ===
        block_reason = None
        if not self.work_folders.get() and not self.work_files.get():
            block_reason = "Включите хотя бы одно действие — папки или файлы"
        if self.editor_source.get() == "scan" and self.last_scan_results and not self.checked_scan_indices:
            block_reason = "Отметьте хотя бы одну папку в таблице"

        same = self.editor_where.get() == "same"
        upd_date = self.editor_update_date.get()

        if block_reason is None and same:
            if self.work_folders.get() and self.folder_action.get() in ('copy', 'move'):
                if not self.folder_replace_from.get() and not self.folder_replace_to.get():
                    block_reason = "Папки: имя не меняется — копия/перемещение в ту же папку невозможны"
            if block_reason is None and self.work_files.get() and self.file_action.get() in ('copy', 'move'):
                if (not self.file_replace_from.get() and not self.file_replace_to.get()
                        and not upd_date and not self.file_normalize.get()
                        and not self.file_zero_name.get()
                        and not self.file_duplicate_variants.get()
                        and not self.file_convert_format.get()):
                    block_reason = "Файлы: имя не меняется — копия/перемещение в ту же папку невозможны"

        if (block_reason is None and not HAS_SEND2TRASH
                and (self.folder_action.get() == 'delete' or self.file_action.get() == 'delete')):
            block_reason = "Удаление недоступно: не установлена send2trash"

        if block_reason:
            self.btn_apply.config(state=tk.DISABLED)
            self.lbl_editor_info.config(text=f"⚠ {block_reason}")
        else:
            self.btn_apply.config(state=tk.NORMAL)
            self.lbl_editor_info.config(text=f"Записей: {len(self.last_scan_results)}")

        self._update_folder_example()
        self._update_file_example()

    def update_journal_label(self):
        j = load_journal()
        if j:
            n_files = len(j.get('files', []))
            n_folders = len(j.get('folders', []))
            n_deleted = len(j.get('deleted', []))
            n_total = n_files + n_folders + n_deleted
            if n_total > 0:
                action = j.get('action', '?')
                self.lbl_journal.config(text=f"Журнал: {action} ({n_total} эл.)")
                self.btn_undo.config(state=tk.NORMAL)
                return
        self.lbl_journal.config(text="Журнал пуст")
        self.btn_undo.config(state=tk.DISABLED)

    # ---------- Анимация ----------
    def start_animation(self, prefix="Обработка"):
        self.anim_running = True; self.anim_dots = 0; self.anim_prefix = prefix; self._animate()
    def stop_animation(self): self.anim_running = False
    def _animate(self):
        if not self.anim_running: return
        self.anim_dots = (self.anim_dots + 1) % 4
        if not self.stop_requested:
            self.status_var.set(f"⏳ {self.anim_prefix}{'.' * self.anim_dots}")
        self.root.after(400, self._animate)
    def request_stop(self):
        if self.is_processing:
            self.stop_requested = True; self.status_var.set("⏹ Останавливаю…")

    # ---------- Сканирование ----------
    def start_scan(self):
        path = self.path_var.get().strip().strip('"').strip("'")
        if not path or not safe_exists(path):
            messagebox.showerror("Ошибка", "Выберите существующую папку"); return
        if self.is_processing: return
        self.is_processing = True; self.stop_requested = False
        self.btn_scan.config(state=tk.DISABLED)
        self.btn_scan_settings.config(state=tk.DISABLED)
        self.btn_apply.config(state=tk.DISABLED)
        self.btn_stop_scan.config(state=tk.NORMAL)
        self.btn_stop_editor.config(state=tk.DISABLED)
        self.start_animation("Сканирование")
        self.clear_log(self.log_scan)
        self.progress.config(mode='indeterminate'); self.progress.start(10)
        self.lbl_progress.config(text="Сканирование...")
        threading.Thread(target=self._scan_worker,
                         args=(path, dict(self.scan_settings)), daemon=True).start()

    def _scan_worker(self, root_dir, st):
        t0 = datetime.datetime.now()
        mask = st['mask']
        cmask = st.get('compare_mask', '')
        compare = st.get('compare', False)
        cmode = st.get('compare_mode', 'missing_pair')
        fmode = st.get('find_mode', 'exists')
        exts = st.get('exts')
        use_list = st.get('use_list', False)
        list_articles = list(st.get('list_articles', []))
        list_match = st.get('list_match', 'exact')
        list_refresh_note = ""
        # Excel-источник списка: если сохранён файл и он изменился (или список пуст),
        # перечитываем артикулы по сохранённым листам/колонкам (article_list_settings)
        als = normalize_article_list_settings(st.get('article_list_settings', {}))
        if use_list and als.get('file'):
            fp = als['file']
            if safe_exists(fp):
                try:
                    file_mtime = os.path.getmtime(fp)
                    changed = abs(file_mtime - float(als.get('file_mtime') or 0)) > 1e-6
                    if changed or not list_articles:
                        sheet_arg, column_arg = xlsx_selection_from_settings(als)
                        fresh, xinfo = load_list_from_xlsx(
                            fp, sheet_name=sheet_arg, column=column_arg, return_info=True)
                        if fresh:
                            list_articles = fresh
                            parts = ", ".join(
                                f"{s['name']}:{s['column']} ({s['count']})"
                                for s in xinfo.get('sheets', []))
                            list_refresh_note = (
                                f"Список обновлён из Excel: {len(fresh)} арт. "
                                f"({os.path.basename(fp)}" +
                                (f": {parts}" if parts else "") + ")")
                except Exception as e:
                    list_refresh_note = (
                        f"[!] Не удалось перечитать список из Excel: "
                        f"{type(e).__name__}: {e}")
        list_set_lower = {a.lower() for a in list_articles} if list_articles else set()
        list_lower = [a.lower() for a in list_articles] if list_match == 'contains' else []

        def folder_matches_list(folder_name):
            if not use_list or not list_articles: return True
            n = folder_name.lower()
            if list_match == 'exact': return n in list_set_lower
            return any(a in n for a in list_lower)

        match_main = make_matcher(mask)
        match_cmp = make_matcher(cmask) if compare else None
        suf_main = make_suffix(mask); suf_cmp = make_suffix(cmask) if compare else ''
        # Числовой режим: маски вида *_NN сравниваются как числа (см. split_numbered)
        normalize = st.get('mask_normalize', True)
        num_main = parse_number_mask(mask) if normalize else None
        num_cmp = parse_number_mask(cmask) if (compare and normalize) else None
        # Что искать: папки (как раньше) / файлы по списку артикулов / и то, и другое
        scan_target = normalize_scan_target(st.get('scan_target', 'folders'))
        want_folders = scan_target in (SCAN_TARGET_FOLDERS, SCAN_TARGET_BOTH)
        want_files = scan_target in (SCAN_TARGET_FILES, SCAN_TARGET_BOTH)
        total_folders = 0; total_main = 0; total_cmp = 0
        found = []; missing = []; results = []; skipped_by_list = 0
        file_found = []             # относительные пути найденных файлов (для отчёта)
        skipped_files_by_list = 0   # файлов не из списка артикулов
        interrupted = False
        stack = [(root_dir, "")]
        while stack:
            if self.stop_requested: interrupted = True; break
            abs_path, rel_path = stack.pop()
            # Имя папки нужно ДО чтения файлов: в числовом режиме оно якорь артикула
            folder_name = os.path.basename(os.path.normpath(abs_path))
            try:
                with os.scandir(long_path(abs_path)) as it:
                    dirs, main_a, cmp_a, all_files = [], set(), set(), []
                    file_hits = []      # файлы, чей артикул есть в списке (режим «файлы»)
                    for entry in it:
                        try:
                            if entry.is_dir(follow_symlinks=False): dirs.append(entry.name); continue
                            if not entry.is_file(follow_symlinks=False): continue
                        except OSError: continue
                        fname = entry.name; all_files.append(fname)
                        dot = fname.rfind('.')
                        if dot > 0: np, ep = fname[:dot], fname[dot:].lower()
                        else: np, ep = fname, ''
                        if exts is not None and ep not in exts: continue
                        # Режим «Искать файлы»: артикул — префикс имени файла до «_»
                        # или пробела (67256.PNG / 67256 1.PNG → 67256); файл
                        # отбирается, если его артикул есть в списке (use_list).
                        if want_files:
                            art = file_article(fname, abs_path)
                            if (not use_list) or article_matches_list(
                                    art, list_articles, list_match):
                                file_hits.append(fname)
                            else:
                                skipped_files_by_list += 1
                        if num_main is not None:
                            if matches_number_mask(np, folder_name, num_main):
                                total_main += 1; main_a.add(folder_name)
                        elif match_main(np, ep):
                            total_main += 1; main_a.add(extract_article(np, suf_main))
                        if compare:
                            if num_cmp is not None:
                                if matches_number_mask(np, folder_name, num_cmp):
                                    total_cmp += 1; cmp_a.add(folder_name)
                            elif match_cmp(np, ep):
                                total_cmp += 1; cmp_a.add(extract_article(np, suf_cmp))
            except (PermissionError, FileNotFoundError, OSError): continue
            total_folders += 1
            folder_record_added = False
            if want_folders:
                if not folder_matches_list(folder_name):
                    # Папка не из списка: как папку её пропускаем, но файлы в режиме
                    # «папки и файлы» всё равно проверяем (блок ниже).
                    skipped_by_list += 1
                else:
                    in_result = False; arts_here = []
                    if not compare:
                        if fmode == 'exists' and main_a:
                            in_result = True; arts_here = sorted(main_a); found.append((rel_path, arts_here))
                        elif fmode == 'not_exists' and not main_a:
                            in_result = True; missing.append((rel_path, []))
                    else:
                        if cmode == 'missing_pair':
                            diff = main_a - cmp_a
                            if diff: in_result = True; arts_here = sorted(diff); missing.append((rel_path, arts_here))
                        else:
                            diff = cmp_a - main_a
                            if diff: in_result = True; arts_here = sorted(diff); missing.append((rel_path, arts_here))
                    # Корневая папка (rel_path == "") — это сам выбранный путь, а не папка
                    # внутри него. В таблицу редактора она попадает только тогда, когда в ней
                    # реально есть совпадения: иначе в отчёте появлялась лишняя строка «.»
                    # с нулём файлов (в логе «6 папок», а записей — 7).
                    if in_result and not (rel_path == "" and not arts_here):
                        results.append({'article': arts_here[0] if arts_here else os.path.basename(abs_path),
                                        'folder_abs': abs_path,
                                        'folder_rel': rel_path if rel_path else ".",
                                        'files': all_files})
                        folder_record_added = True
            # Режим «Искать файлы»: одна запись редактора на папку, в 'files' —
            # ТОЛЬКО найденные файлы (редактор обработает именно их).
            # В режиме «папки и файлы» запись папки уже содержит все её файлы,
            # поэтому вторую запись на ту же папку не добавляем.
            if want_files and file_hits:
                hits_sorted = sorted(file_hits)
                for fn in hits_sorted:
                    file_found.append(fn if rel_path == "" else os.path.join(rel_path, fn))
                if not folder_record_added:
                    results.append({'article': file_article(hits_sorted[0], abs_path),
                                    'folder_abs': abs_path,
                                    'folder_rel': rel_path if rel_path else ".",
                                    'files': hits_sorted,
                                    'file_results': True})
            for d in dirs:
                sub_abs = os.path.join(abs_path, d)
                sub_rel = os.path.join(rel_path, d) if rel_path else d
                stack.append((sub_abs, sub_rel))
        dur = datetime.datetime.now() - t0
        self.last_scan_results = results
        self.checked_scan_indices = set(range(len(results)))
        q = self.log_queue
        if interrupted:
            q.put(("scan", "⏹ ОПЕРАЦИЯ ПРЕРВАНА ПОЛЬЗОВАТЕЛЕМ"))
            q.put(("scan", f"Найдено до остановки: {len(results)} записей"))
            q.put(("DONE_SCAN", f"⏹ Сканирование прервано. Найдено: {len(results)} записей"))
        else:
            q.put(("scan", "Искать: " + SCAN_TARGET_LABELS.get(scan_target, scan_target)))
            if want_folders:
                q.put(("scan", f"Шаблон: {mask}"))
                if compare: q.put(("scan", f"Сравнение: {cmask}"))
                q.put(("scan", "Нормализация номеров: " +
                              ("ВКЛ (`_1`=`_01`, `_02_2`=`_02`)" if normalize else "ВЫКЛ")))
            if use_list:
                if list_refresh_note:
                    q.put(("scan", list_refresh_note))
                mm = 'точное' if list_match == 'exact' else 'содержит'
                q.put(("scan", f"Фильтр по списку: ВКЛ ({len(list_articles)} арт., {mm})"))
                if want_folders:
                    q.put(("scan", f"Пропущено папок (нет в списке): {skipped_by_list}"))
                if want_files:
                    q.put(("scan", f"Пропущено файлов (нет в списке): {skipped_files_by_list}"))
            else:
                q.put(("scan", "Фильтр по списку: ВЫКЛ"))
            if want_files and (not use_list or not list_articles):
                q.put(("scan", "Внимание: список артикулов не задан — в режиме «файлы» "
                               "берутся ВСЕ файлы (с учётом расширений)"))
            q.put(("scan", f"Всего папок: {total_folders}")); q.put(("scan", ""))
            if want_folders:
                if compare:
                    if cmode == 'missing_pair': q.put(("scan", f"РЕЖИМ: где есть '{mask}', но НЕТ '{cmask}'"))
                    else: q.put(("scan", f"РЕЖИМ: где есть '{cmask}', но НЕТ '{mask}'"))
                    articles = []
                    for _, arts in missing: articles.extend(arts)
                    seen, uniq = set(), []
                    for a in articles:
                        if a and a not in seen: seen.add(a); uniq.append(a)
                    q.put(("scan", f"Найдено артикулов: {len(uniq)}"))
                    q.put(("scan", "")); q.put(("scan", f"--- Артикулы ({len(uniq)}) ---")); q.put(("scan", ""))
                    for a in uniq: q.put(("scan", a))
                else:
                    if fmode == 'exists':
                        q.put(("scan", f"РЕЖИМ: где есть '{mask}'"))
                        articles = []
                        for _, arts in found: articles.extend(arts)
                        seen, uniq = set(), []
                        for a in articles:
                            if a and a not in seen: seen.add(a); uniq.append(a)
                        q.put(("scan", f"Найдено артикулов: {len(uniq)}"))
                        q.put(("scan", "")); q.put(("scan", f"--- Артикулы ({len(uniq)}) ---")); q.put(("scan", ""))
                        for a in uniq: q.put(("scan", a))
                    else:
                        folders_only = [r for r, _ in missing if r != ""]
                        q.put(("scan", f"РЕЖИМ: где НЕТ '{mask}'"))
                        q.put(("scan", f"Найдено папок: {len(folders_only)}"))
                        q.put(("scan", "")); q.put(("scan", f"--- Папки ({len(folders_only)}) ---")); q.put(("scan", ""))
                        for r in folders_only: q.put(("scan", r))
            if want_files:
                q.put(("scan", ""))
                if use_list and list_articles:
                    q.put(("scan", "РЕЖИМ: файлы по списку артикулов "
                                   f"({len(list_articles)} арт., "
                                   f"{'точное' if list_match == 'exact' else 'содержит'})"))
                else:
                    q.put(("scan", "РЕЖИМ: файлы (список артикулов не задан)"))
                q.put(("scan", f"Найдено файлов: {len(file_found)}"))
                if file_found:
                    q.put(("scan", ""))
                    q.put(("scan", f"--- Файлы ({len(file_found)}) ---"))
                    q.put(("scan", ""))
                    for p in file_found[:SCAN_FILE_LIST_LIMIT]:
                        q.put(("scan", p))
                    if len(file_found) > SCAN_FILE_LIST_LIMIT:
                        q.put(("scan", f"… ещё {len(file_found) - SCAN_FILE_LIST_LIMIT}"))
            q.put(("scan", ""))
            q.put(("scan", f"Время сканирования: {dur}"))
            q.put(("scan", f"Найдено для редактора: {len(results)} записей"))
            q.put(("scan", f"Все {len(results)} записей отмечены по умолчанию."))
            q.put(("DONE_SCAN", f"Сканирование завершено ({len(results)} записей"
                                 + (f", найдено файлов: {len(file_found)}" if want_files else "")
                                 + ")"))

    # ---------- Очередь ----------
    def poll_queue(self):
        try:
            while True:
                msg = self.log_queue.get_nowait()
                if isinstance(msg, tuple):
                    kind, text = msg[0], msg[1]
                    tag = msg[2] if len(msg) > 2 else None
                    if kind == "DONE_SCAN":
                        self.is_processing = False; self.stop_animation()
                        self.progress.stop(); self.progress.config(mode='determinate')
                        self.progress['value'] = 100; self.lbl_progress.config(text="")
                        self.status_var.set(text)
                        self.btn_scan.config(state=tk.NORMAL)
                        self.btn_scan_settings.config(state=tk.NORMAL)
                        self.btn_stop_scan.config(state=tk.DISABLED)
                        self.btn_stop_editor.config(state=tk.DISABLED)
                        self.update_editor_state()
                    elif kind == "DONE_EDIT":
                        self.is_processing = False; self.stop_animation()
                        self.progress.stop(); self.progress.config(mode='determinate')
                        self.progress['value'] = 100; self.lbl_progress.config(text="")
                        self.status_var.set(text)
                        self.btn_scan.config(state=tk.NORMAL)
                        self.btn_scan_settings.config(state=tk.NORMAL)
                        self.btn_stop_scan.config(state=tk.DISABLED)
                        self.btn_stop_editor.config(state=tk.DISABLED)
                        self.update_editor_state(); self.update_journal_label()
                        self._maybe_show_operation_results()
                    elif kind == "PROGRESS":
                        try:
                            cur, total = text
                            pct = int(cur * 100 / total) if total else 0
                            self.progress['value'] = pct
                            self.lbl_progress.config(text=f"Обработано: {cur} из {total} ({pct}%)")
                        except Exception: pass
                    else:
                        self.log_message(kind, text, tag)
                else:
                    self.status_var.set(str(msg))
        except queue.Empty:
            pass
        self.root.after(80, self.poll_queue)

    # ---------- Сбор данных ----------
    def _collect_items_from_path(self, root_dir):
        items = []
        stack = [(root_dir, "")]
        while stack:
            abs_path, rel_path = stack.pop()
            try:
                with os.scandir(long_path(abs_path)) as it:
                    dirs, files = [], []
                    for entry in it:
                        try:
                            if entry.is_dir(follow_symlinks=False): dirs.append(entry.name)
                            elif entry.is_file(follow_symlinks=False): files.append(entry.name)
                        except OSError: continue
            except (PermissionError, FileNotFoundError, OSError): continue
            items.append({'article': os.path.basename(abs_path), 'folder_abs': abs_path,
                          'folder_rel': rel_path if rel_path else ".", 'files': files})
            for d in dirs:
                sub_abs = os.path.join(abs_path, d)
                sub_rel = os.path.join(rel_path, d) if rel_path else d
                stack.append((sub_abs, sub_rel))
        return items

    def _parse_filters(self):
        """Разбирает поля фильтра. Возвращает (filters_dict, error_message).
        error_message — строка, если какая-то дата не распознана; иначе None.
        """
        f = {}
        # Расширения
        raw = self.editor_filter_exts.get().strip().lower()
        if raw:
            exts = set()
            for item in raw.replace(';', ',').split(','):
                item = item.strip()
                if item:
                    if not item.startswith('.'): item = '.' + item
                    exts.add(item)
            f['exts'] = exts
        # Маска
        mask = self.editor_filter_mask.get().strip()
        if mask: f['mask'] = mask
        # Размер
        try:
            v = self.editor_filter_size_min.get().strip()
            if v: f['size_min'] = float(v) * 1024
        except ValueError: pass
        try:
            v = self.editor_filter_size_max.get().strip()
            if v: f['size_max'] = float(v) * 1024
        except ValueError: pass

        # Даты с полным контролем форматов
        date_fields = [
            ('date_create_from', self.editor_filter_date_create_from, 'Дата создания (от)'),
            ('date_create_to',   self.editor_filter_date_create_to,   'Дата создания (до)'),
            ('date_mod_from',    self.editor_filter_date_mod_from,    'Дата изменения (от)'),
            ('date_mod_to',      self.editor_filter_date_mod_to,      'Дата изменения (до)'),
        ]
        for key, entry, label in date_fields:
            raw = entry.get().strip()
            if not raw:
                continue
            ts, status = parse_date(raw)
            if status == 'invalid':
                return None, (f"Не удалось понять дату: «{raw}» (поле «{label}»).\n\n"
                              f"Поддерживаются форматы:\n"
                              f"  01.01.2025, 01-01-2025, 01/01/2025\n"
                              f"  2025.01.01, 2025-01-01, 2025/01/01\n\n"
                              f"Месяц всегда в середине.\n"
                              f"Исправьте поле или очистите его, чтобы отключить фильтр.")
            elif status == 'too_old':
                if not messagebox.askyesno(
                    "Очень ранняя дата",
                    f"Дата «{raw}» (поле «{label}») слишком ранняя (до 1900 года).\n\n"
                    f"Продолжить?"):
                    return None, "CANCEL"
            elif status == 'future':
                if not messagebox.askyesno(
                    "Дата из будущего",
                    f"Дата «{raw}» (поле «{label}») позже, чем «сегодня + 1 год».\n\n"
                    f"Продолжить?"):
                    return None, "CANCEL"
            if ts is not None:
                # Фильтр «до» должен включать весь указанный день. parse_date()
                # возвращает 00:00:00 этой даты, а сравнение идёт через «>»,
                # поэтому файлы, изменённые в этот день после полуночи, раньше
                # отсекались. Берём последнюю секунду того же дня.
                if key.endswith('_to'):
                    day = datetime.datetime.fromtimestamp(ts)
                    ts = day.replace(hour=23, minute=59, second=59,
                                     microsecond=999999).timestamp()
                f[key] = ts
        return f, None

    def _file_matches_filters(self, filepath, filters):
        if not filters: return True
        # long_path: длинные пути (>248 символов) без префикса \\?\ os.stat не
        # открывает, фильтр молча отбрасывал файл и операция ничего не делала.
        try: st = os.stat(long_path(filepath))
        except (OSError, ValueError): return False
        if 'exts' in filters:
            if os.path.splitext(filepath)[1].lower() not in filters['exts']: return False
        if 'mask' in filters:
            m = filters['mask'].strip()
            name = os.path.basename(filepath)
            stem = os.path.splitext(name)[0]
            # Числовая маска (*_NN) — та же логика, что и в скане: номер числом,
            # якорь — имя папки, хвост-вариант (_02_2) игнорируется.
            want = parse_number_mask(m) if self.scan_settings.get('mask_normalize', True) else None
            if want is not None:
                folder = os.path.basename(os.path.dirname(filepath))
                if not matches_number_mask(stem, folder, want): return False
            else:
                # Маска с точкой (*.psd, *_01.*) — сравниваем с полным именем,
                # без точки (*_01, *_pr, abc*, *test*) — с именем без расширения.
                target = name if '.' in m else stem
                if not fnmatch.fnmatch(target.lower(), m.lower()): return False
        if 'size_min' in filters and st.st_size < filters['size_min']: return False
        if 'size_max' in filters and st.st_size > filters['size_max']: return False
        if 'date_create_from' in filters and st.st_ctime < filters['date_create_from']: return False
        if 'date_create_to' in filters and st.st_ctime > filters['date_create_to']: return False
        if 'date_mod_from' in filters and st.st_mtime < filters['date_mod_from']: return False
        if 'date_mod_to' in filters and st.st_mtime > filters['date_mod_to']: return False
        return True

    # ---------- Редактор ----------
    def _zero_conflict_map(self, source_items, filters=None, file_filter_mode="all"):
        """Карта конфликтов «Обнулить имя до артикула»: {артикул: [имена файлов]}.

        Учитывается тот же отбор файлов, что и в операции (фильтр файлов, если
        включён режим «Файлы по фильтру»). Конфликт — на одно имя
        (<артикул><расширение>) претендует больше одного файла.
        """
        def _accept(path):
            if file_filter_mode == 'filtered' and filters:
                return self._file_matches_filters(path, filters)
            return True
        return build_zero_conflict_map(collect_article_files(source_items, _accept))

    def _get_source_items(self):
        if self.editor_source.get() == "scan":
            if not self.last_scan_results:
                return None, "Нет данных скана. Выполните сканирование."
            if not self.checked_scan_indices:
                return None, "Ничего не отмечено. Откройте таблицу и отметьте хотя бы одну папку."
            items = [self.last_scan_results[i]
                     for i in sorted(self.checked_scan_indices)
                     if 0 <= i < len(self.last_scan_results)]
            return items, None
        else:
            manual = self.editor_manual_path.get().strip().strip('"').strip("'")
            if not manual or not safe_exists(manual):
                return None, "Укажите существующую папку-источник"
            items = self._collect_items_from_path(manual)
            # «Папка вручную» + «Обрабатывать файлы» + фильтр по списку артикулов:
            # оставляем только файлы, чей артикул (префикс имени до «_»/пробела)
            # есть в списке из Excel. Фильтр выключен — берём все файлы, как раньше.
            use_list = self.scan_settings.get('use_list', False)
            list_articles = list(self.scan_settings.get('list_articles', []) or [])
            if use_list and list_articles and self.work_files.get():
                list_match = self.scan_settings.get('list_match', 'exact')
                kept = []
                for rec in items:
                    files = [fn for fn in rec.get('files', [])
                             if article_matches_list(
                                 file_article(fn, rec.get('folder_abs', '')),
                                 list_articles, list_match)]
                    if files:
                        rec = dict(rec); rec['files'] = files
                        kept.append(rec)
                items = kept
            return items, None

    def _count_will_change(self, source_items, is_folder, ren_from, ren_to, add_pos,
                           normalize=False, want=None):
        changed = 0
        if is_folder:
            for rec in source_items:
                base = os.path.basename(rec['folder_abs'])
                new = self._apply_rename_all(base, ren_from, ren_to, add_pos)
                if new != base: changed += 1
        elif normalize:
            # Считаем по нормализации номера, а не по замене подстроки.
            for rec in source_items:
                folder_name = os.path.basename(os.path.normpath(rec['folder_abs']))
                for fname in rec.get('files', []):
                    new_name = normalize_filename(fname, folder_name, want)
                    if new_name is not None and new_name != fname: changed += 1
        else:
            for rec in source_items:
                for fname in rec.get('files', []):
                    base, ext = os.path.splitext(fname)
                    new = self._apply_rename_all(base, ren_from, ren_to, add_pos)
                    if new != base: changed += 1
        return changed

    def start_editor(self):
        if self.is_processing: return
        source_items, err = self._get_source_items()
        if err:
            messagebox.showerror("Ошибка", err); return
        if not self.work_folders.get() and not self.work_files.get():
            messagebox.showerror("Ошибка", "Включите хотя бы одно действие — папки или файлы."); return

        where = self.editor_where.get()
        folder_action = self.folder_action.get() if self.work_folders.get() else None
        file_action = self.file_action.get() if self.work_files.get() else None
        folder_ren_from = self.folder_replace_from.get() if self.work_folders.get() else ""
        folder_ren_to = self.folder_replace_to.get() if self.work_folders.get() else ""
        folder_add_pos = self.folder_add_position.get()
        file_ren_from = self.file_replace_from.get() if self.work_files.get() else ""
        file_ren_to = self.file_replace_to.get() if self.work_files.get() else ""
        file_add_pos = self.file_add_position.get()
        file_filter_mode = self.file_filter_mode.get()
        upd_date = self.editor_update_date.get()

        # Нормализация номера (_1 → _01) — отдельная операция вместо замены подстроки.
        file_normalize = self.file_normalize.get() if self.work_files.get() else False
        file_norm_want, norm_err = self._get_normalize_want() if file_normalize else (None, None)
        if norm_err:
            messagebox.showerror("Ошибка", norm_err); return

        # «Обнулить имя до артикула»: 67256_1.PNG → 67256.PNG (хвосты убираются,
        # конфликтные имена пропускаются). При действии «Удалить» не применяется.
        file_zero_name = (bool(self.file_zero_name.get())
                          and self.work_files.get() and file_action != 'delete')
        # «Дублировать файл с суффиксами/префиксами»: 67246.png →
        # 67246_01.png, 67246_pr.png (копии с тем же содержимым).
        dup_variants = (bool(self.file_duplicate_variants.get())
                        and self.work_files.get() and file_action != 'delete')
        variant_suffixes = (parse_variant_suffixes(self.file_variant_suffixes.get())
                            if dup_variants else [])
        variant_prefix = self.file_variant_prefix.get().strip() if dup_variants else ""
        variant_delete_src = (bool(self.file_variant_delete_src.get())
                              and dup_variants and file_action != 'delete')
        if file_zero_name and dup_variants:
            messagebox.showerror("Ошибка",
                "Опции «Обнулить имя до артикула» и «Дублировать файл с суффиксами/\n"
                "префиксами» несовместимы — включите только одну из них.")
            return
        if dup_variants and not variant_suffixes:
            messagebox.showwarning("Суффиксы не заданы",
                "Для «Дублировать файл с суффиксами/префиксами» укажите суффиксы\n"
                "через запятую (например:  _01, _pr).\n\nОперация не выполняется.")
            return

        # «Конвертировать формат»: jpg / png / webp / bmp / tiff (Pillow).
        # Взаимоисключающе с «Обнулить имя до артикула» и «Дублировать файл
        # с суффиксами/префиксами»; при действии «Удалить» не применяется.
        file_convert = (bool(self.file_convert_format.get())
                        and self.work_files.get() and file_action != 'delete')
        convert_fmt = None
        convert_quality = 100
        convert_delete_src = False
        if file_convert:
            if file_zero_name or dup_variants:
                messagebox.showerror("Ошибка",
                    "Опция «Конвертировать формат» несовместима с «Обнулить имя\n"
                    "до артикула» и «Дублировать файл с суффиксами/префиксами» —\n"
                    "включите только одну из них.")
                return
            convert_fmt = normalize_convert_format(self.file_convert_target.get())
            convert_quality = convert_quality_value(self.file_convert_quality.get(), 100)
            convert_delete_src = bool(self.file_convert_delete_src.get())
            if convert_delete_src and not HAS_SEND2TRASH:
                convert_delete_src = False
            if not HAS_PIL:
                messagebox.showwarning("Pillow не установлен",
                    "Для конвертации форматов нужна библиотека Pillow.\n\n"
                    "Установка:  pip install Pillow\n\n"
                    "Конвертация будет ПРОПУЩЕНА — файлы скопируются как есть.")
                convert_fmt = None
                convert_delete_src = False

        # Подготовка изображений: суффикс/префикс имени, раскладка по артикулам, ресайз.
        # Всё добавляемое: при пустых полях и снятых галочках поведение прежнее.
        file_prefix = self.file_prefix.get() if self.work_files.get() else ""
        file_suffix = self.file_suffix.get() if self.work_files.get() else ""
        group_by_article = (bool(self.file_group_article.get())
                            if self.work_files.get() else False)
        if where != "other":
            group_by_article = False   # раскладка идёт только в целевую папку (dst)
        # Дубликаты артикулов: копировать только артикулы с >1 файлом в dst\_duplicates\
        duplicates_only = (bool(self.file_duplicates_only.get())
                           if self.work_files.get() else False)
        if duplicates_only and where != "other":
            messagebox.showerror("Ошибка",
                "«Копировать только дубликаты в _duplicates/» работает только\n"
                "при «В другую папку» — выберите целевую папку.")
            return
        if duplicates_only and file_action == 'delete':
            messagebox.showerror("Ошибка",
                "«Копировать только дубликаты в _duplicates/» несовместимо\n"
                "с действием «Удалить» — файлы должны копироваться.")
            return
        resize_on = bool(self.file_resize.get()) if self.work_files.get() else False
        resize_w = resize_h = 0
        resize_dpi = 72
        if resize_on:
            resize_w = parse_px(self.file_resize_width.get())
            resize_h = parse_px(self.file_resize_height.get())
            resize_dpi = parse_px(self.file_resize_dpi.get()) or 72
            if resize_w <= 0 and resize_h <= 0:
                messagebox.showerror("Ошибка",
                    "Изменение размера изображений: укажите ширину и/или высоту\n"
                    "в пикселях (например 1024 и 1024).")
                return
            if not HAS_PIL:
                messagebox.showwarning("Pillow не установлен",
                    "Для изменения размера изображений нужна библиотека Pillow.\n\n"
                    "Установка:  pip install Pillow\n\n"
                    "Изменение размера будет ПРОПУЩЕНО — файлы скопируются как есть.")
                resize_on = False

        # Безопасное удаление: без send2trash операция отклоняется целиком —
        # удалять в обход Корзины программа не будет.
        if (folder_action == 'delete' or file_action == 'delete') and not HAS_SEND2TRASH:
            messagebox.showerror("Безопасное удаление недоступно", DELETE_UNAVAILABLE_MSG)
            return

        # Проверка дат в фильтре файлов (если включён режим «по фильтру»)
        filters = None
        if self.work_files.get() and file_filter_mode == "filtered":
            filters, err = self._parse_filters()
            if err == "CANCEL":
                return
            if err:
                messagebox.showerror("Ошибка даты", err)
                return

        if folder_action and folder_action != 'delete' and folder_ren_from and not folder_ren_to:
            base = self._get_sample_folder_name()
            sample = f"{base}{folder_ren_from}  →  {base}"
            if not messagebox.askyesno("Внимание",
                f"Папки: поле «на» пустое.\nВсе «{folder_ren_from}» будут удалены из имён.\n\nПример: {sample}\n\nПродолжить?"):
                return
        if file_action and file_action != 'delete' and file_ren_from and not file_ren_to:
            sample = self._get_sample_file_name()
            b, e = os.path.splitext(sample)
            sample2 = f"{b.replace(file_ren_from, '')}{e}"
            if not messagebox.askyesno("Внимание",
                f"Файлы: поле «на» пустое.\nВсе «{file_ren_from}» будут удалены из имён.\n\nПример: {sample} → {sample2}\n\nПродолжить?"):
                return

        total_changes = 0
        not_empty_ren = False
        if self.work_folders.get() and folder_action != 'delete' and folder_ren_from:
            total_changes += self._count_will_change(source_items, True, folder_ren_from, folder_ren_to, folder_add_pos)
            not_empty_ren = True
        if self.work_files.get() and file_action != 'delete' and (file_ren_from or file_normalize):
            total_changes += self._count_will_change(source_items, False, file_ren_from, file_ren_to,
                                                     file_add_pos, normalize=file_normalize,
                                                     want=file_norm_want)
            not_empty_ren = True
        if (not_empty_ren and total_changes == 0 and not upd_date
                and not file_prefix and not file_suffix
                and not file_zero_name and not dup_variants
                and not file_convert):
            if not messagebox.askyesno("Ничего не изменится",
                "Ни в одном имени не найдено указанных подстрок для замены.\n"
                "Переименования не будет. Файлы и папки будут скопированы/перемещены\n"
                "с прежними именами (если действие «Копировать/Переместить»).\n\n"
                "Продолжить всё равно?"):
                return

        dst = ""
        if where == "other":
            need_dst = False
            if self.work_folders.get() and folder_action != 'delete': need_dst = True
            if self.work_files.get() and file_action != 'delete': need_dst = True
            if need_dst:
                dst = self.editor_dest_path.get().strip().strip('"').strip("'")
                if not dst:
                    messagebox.showerror("Ошибка", "Укажите целевую папку"); return
                try: os.makedirs(long_path(dst), exist_ok=True)
                except Exception as e:
                    messagebox.showerror("Ошибка", f"Не удалось создать целевую папку:\n{e}"); return

        warnings = []
        if self.work_files.get() and file_action == "delete":
            warnings.append("Файлы будут удалены в Корзину Windows.")
        if folder_action == "delete":
            warnings.append("Папки будут удалены в Корзину Windows вместе с содержимым.")
        if warnings:
            txt = "\n".join(warnings) + "\n\nПродолжить?"
            if not messagebox.askyesno("Подтверждение", txt): return

        # --- Карта конфликтов «Обнулить имя до артикула» ------------------------
        # Мини-отчёт перед операцией: где на одно имя (<артикул><расширение>)
        # претендует больше одного файла. «Отмена» — операция не запускается.
        if file_zero_name:
            conflicts = self._zero_conflict_map(source_items, filters, file_filter_mode)
            dlg = ZeroNameMapDialog(self.root, conflicts)
            self.root.wait_window(dlg)
            if not dlg.result:
                return

        # Все tkinter-переменные снимаются ЗДЕСЬ, в главном потоке: Tkinter не
        # потокобезопасен, а раньше _editor_worker читал их из фонового потока
        # (риск `RuntimeError: main thread is not in main loop` и зависаний).
        params = {
            'work_folders': self.work_folders.get(),
            'folder_action': folder_action,
            'folder_ren_from': folder_ren_from,
            'folder_ren_to': folder_ren_to,
            'folder_add_pos': folder_add_pos,
            'work_files': self.work_files.get(),
            'file_action': file_action,
            'file_ren_from': file_ren_from,
            'file_ren_to': file_ren_to,
            'file_add_pos': file_add_pos,
            'file_filter_mode': file_filter_mode,
            'where': where,
            'dst': dst,
            'skip': self.editor_skip_existing.get(),
            'upd_date': upd_date,
            'keep_struct': self.editor_keep_structure.get(),
            'file_prefix': file_prefix,
            'file_suffix': file_suffix,
            'group_by_article': group_by_article,
            'duplicates_only': duplicates_only,
            'resize': resize_on,
            'resize_w': resize_w,
            'resize_h': resize_h,
            'resize_dpi': resize_dpi,
            'zero_name': file_zero_name,
            'dup_variants': dup_variants,
            'variant_suffixes': variant_suffixes,
            'variant_prefix': variant_prefix,
            'variant_delete_src': variant_delete_src,
            'convert_fmt': convert_fmt,
            'convert_quality': convert_quality,
            'convert_delete_src': convert_delete_src,
            'src_label': ('отмеченное в скане' if self.editor_source.get() == 'scan'
                          else self.editor_manual_path.get()),
        }

        self.is_processing = True
        self.stop_requested = False
        self.btn_scan.config(state=tk.DISABLED)
        self.btn_scan_settings.config(state=tk.DISABLED)
        self.btn_apply.config(state=tk.DISABLED)
        self.btn_undo.config(state=tk.DISABLED)
        self.btn_stop_editor.config(state=tk.NORMAL)
        self.btn_stop_scan.config(state=tk.DISABLED)
        self.start_animation("Редактор")
        self.clear_log(self.log_edit)
        self.last_editor_report = None
        self.progress.config(mode='determinate', value=0, maximum=100)
        self.lbl_progress.config(text="Подготовка...")
        threading.Thread(target=self._editor_worker,
                         args=(source_items, filters, params, file_normalize, file_norm_want),
                         daemon=True).start()

    def _editor_worker(self, source_items, filters, params, normalize=False, norm_want=None):
        t0 = datetime.datetime.now()
        stat = {'files_ok': 0, 'folders_ok': 0, 'errors': 0, 'deleted': 0,
                'long_path': 0, 'broken': 0,
                'not_renamed': 0, 'skipped_no_match': 0, 'skipped_no_number': 0,
                'skipped_exists': 0, 'skipped_same': 0,
                'resize_png': 0, 'resize_jpg': 0, 'resize_padded': 0,
                'resize_psd': 0, 'resize_failed': 0,
                'dup_files': 0,
                'zero_renamed': 0, 'zero_conflict': 0, 'zero_same': 0,
                'variant_files': 0, 'variant_source_deleted': 0,
                'convert_ok': 0, 'convert_psd': 0, 'convert_failed': 0,
                'convert_src_deleted': 0}
        q = self.log_queue

        # Значения tkinter-переменных уже сняты в start_editor() (главный поток).
        work_folders = params['work_folders']
        folder_action = params['folder_action']
        folder_ren_from = params['folder_ren_from']
        folder_ren_to = params['folder_ren_to']
        folder_add_pos = params['folder_add_pos']

        work_files = params['work_files']
        file_action = params['file_action']
        file_ren_from = params['file_ren_from']
        file_ren_to = params['file_ren_to']
        file_add_pos = params['file_add_pos']
        file_filter_mode = params['file_filter_mode']

        where = params['where']
        dst = params['dst']
        skip = params['skip']
        upd_date = params['upd_date']
        keep_struct = params['keep_struct']
        src_label = params['src_label']
        # Подготовка изображений — всё добавляемое, старые params без этих
        # ключей работают как раньше (значения по умолчанию = «выключено»).
        file_prefix = params.get('file_prefix', '')
        file_suffix = params.get('file_suffix', '')
        group_by_article = bool(params.get('group_by_article', False))
        resize_on = bool(params.get('resize', False))
        resize_w = params.get('resize_w', 0) or 0
        resize_h = params.get('resize_h', 0) or 0
        resize_dpi = params.get('resize_dpi', 72) or 72
        duplicates_only = bool(params.get('duplicates_only', False))
        # «Обнулить имя до артикула» и «Дублировать файл с суффиксами/префиксами».
        zero_name = bool(params.get('zero_name', False))
        dup_variants = bool(params.get('dup_variants', False))
        variant_suffixes = list(params.get('variant_suffixes', []) or [])
        variant_prefix = params.get('variant_prefix', '') or ''
        variant_delete_src = bool(params.get('variant_delete_src', False))
        # «Конвертировать формат» (None — выключено). Старые params без ключа
        # работают как раньше: конвертации нет.
        convert_fmt = (normalize_convert_format(params.get('convert_fmt'))
                       if params.get('convert_fmt') else None)
        convert_quality = convert_quality_value(params.get('convert_quality', 100))
        convert_delete_src = bool(params.get('convert_delete_src', False))

        # --- ДУБЛИКАТЫ АРТИКУЛОВ ------------------------------------------------
        # Артикул — то же имя, что и для раскладки по папкам артикулов
        # (article_folder_name). Файлы считаются с учётом фильтра файлов, если
        # он задан (в т.ч. фильтра по расширению). Артикул с > 1 файлом —
        # дубликат; при «Копировать только дубликаты» берутся только его файлы.
        dup_pass = bool(work_files and not (work_folders and folder_action == 'delete'))
        dup_articles = {}
        dup_label = ext_filter_label((filters or {}).get('exts'))
        if dup_pass:
            def _dup_accept(path):
                if file_filter_mode == 'filtered' and filters:
                    return self._file_matches_filters(path, filters)
                return True
            dup_articles = find_duplicate_articles(
                collect_article_files(source_items, _dup_accept))

        journal = {'timestamp': t0.strftime('%Y-%m-%d %H:%M:%S'),
                   'action': 'mixed', 'files': [], 'folders': [], 'deleted': []}
        # Факты операции для СТРУКТУРЫ ОТЧЁТА (группы: дубликаты, _pr,
        # одиночные, ошибки) — из неё строится текст отчёта, CSV и окно
        # «Результаты операции. Дальнейшее действие».
        entries = []
        entries_lock = threading.Lock()

        q.put(("edit", f"=== РЕДАКТОР: {t0.strftime('%Y-%m-%d %H:%M:%S')} ==="))
        q.put(("edit", f"Источник: {src_label}"))
        q.put(("edit", f"Куда: {'в другую папку ' + dst if where == 'other' else 'в ту же папку'}"))
        if work_folders: q.put(("edit", f"Папки: {folder_action}"))
        if work_files and not (work_folders and folder_action == 'delete'):
            q.put(("edit", f"Файлы: {file_action}"))
        if work_files and normalize and file_action != 'delete':
            if norm_want is None: sel = "все номера"
            else: sel = f"только номер {str(norm_want).zfill(2)}"
            q.put(("edit", f"Файлы: НОРМАЛИЗАЦИЯ НОМЕРА (_1 → _01, _001 → _01, "
                           f"вариант _02_2 сохраняется) — {sel}"))
        if work_files and file_action != 'delete' and (file_prefix or file_suffix):
            q.put(("edit", f"Имя файла: префикс «{file_prefix}», суффикс «{file_suffix}»"))
        if work_files and file_action != 'delete' and group_by_article:
            q.put(("edit", "Раскладка по папкам артикулов: ВКЛ (dst\\<артикул>\\<файл>)"))
        if work_files and file_action != 'delete' and resize_on:
            q.put(("edit", f"Изменение размера: ВКЛ (ширина {resize_w or '—'}, "
                           f"высота {resize_h or '—'}, DPI {resize_dpi}); "
                           f"PSD не изменяется"))
        if work_files and file_action != 'delete' and zero_name:
            q.put(("edit", "Обнулить имя до артикула: ВКЛ (<артикул><расширение>; "
                           "конфликтные имена пропускаются, «_2» не добавляется)"))
        if work_files and file_action != 'delete' and dup_variants:
            q.put(("edit", "Дублировать с суффиксами: ВКЛ ("
                           + ", ".join(variant_suffixes)
                           + (f"; префикс «{variant_prefix}»" if variant_prefix else "")
                           + ("; исходный файл удаляется в корзину"
                              if variant_delete_src else "; исходный остаётся") + ")"))
        if work_files and file_action != 'delete' and convert_fmt:
            q.put(("edit", f"Конвертировать формат: ВКЛ → {convert_fmt.upper()} "
                           f"(качество {convert_quality}); PSD не конвертируется"
                           + ("; исходный файл удаляется в корзину"
                              if convert_delete_src else "; исходный остаётся")))
        if dup_pass:
            q.put(("edit", duplicates_log_line(dup_articles, dup_label)))
        if dup_pass and duplicates_only:
            q.put(("edit",
                   "Копировать ТОЛЬКО дубликаты: ВКЛ → "
                   + os.path.join(dst, DUPLICATES_DIRNAME)
                   + ("\\<артикул>" if group_by_article else "")))
        q.put(("edit", f"Всего записей: {len(source_items)}"))
        q.put(("edit", ""))

        total_ops = 0
        for rec in source_items:
            if work_files and not (work_folders and folder_action == 'delete'):
                for fname in rec.get('files', []):
                    src_file = os.path.join(rec['folder_abs'], fname)
                    if not safe_isfile(src_file): continue
                    if file_filter_mode == 'filtered' and not self._file_matches_filters(src_file, filters):
                        continue
                    if duplicates_only and article_folder_name(
                            rec['folder_abs'], fname,
                            rec.get('folder_rel', '')) not in dup_articles:
                        continue
                    total_ops += 1
            if work_folders: total_ops += 1

        done = 0
        interrupted = False
        lock = threading.Lock()
        # Файлы обрабатываются отдельным шагом (действие не «удалить»), поэтому
        # шаг «Папки» создаёт только дерево директорий: иначе содержимое папки
        # копировалось бы в целевую папку дважды — пофайлово и целиком.
        structure_only = bool(work_files and file_action != 'delete')

        use_pool = (self.general_settings.get('use_thread_pool', False)
                    and work_files and file_action in ('copy', 'move')
                    and not (where == 'same' and upd_date))
        pool_threads = 4
        if use_pool:
            try: pool_threads = max(2, min(16, int(self.general_settings.get('thread_count', 4))))
            except Exception: pool_threads = 4
        ex = None
        if use_pool:
            ex = ThreadPoolExecutor(max_workers=pool_threads)
            q.put(("edit", f"Многопоточность файлов: ВКЛ ({pool_threads} потоков)"))
        else:
            q.put(("edit", "Многопоточность файлов: ВЫКЛ"))

        try:
            for rec in source_items:
                if self.stop_requested:
                    interrupted = True; break
                src_folder = rec['folder_abs']
                rel_folder = rec['folder_rel']

                # «В другую папку» + «Папки» вместе с «Файлами»: файлы должны
                # лечь в ту же папку, которую создаёт шаг «Папки», то есть с
                # НОВЫМ именем. Раньше путь файлов строился по rel_folder и они
                # попадали в dst/<старое имя>, а папка — в dst/<новое имя>.
                # Если папка не переименовывается, file_rel_folder == rel_folder.
                folders_renamed = bool(work_folders and folder_action
                                       and folder_action != 'delete' and where == 'other')
                file_rel_folder = (self._folder_target_rel(
                        rel_folder, os.path.basename(src_folder),
                        folder_ren_from, folder_ren_to, folder_add_pos)
                    if folders_renamed else rel_folder)
                if work_files and not (work_folders and folder_action == 'delete'):
                    file_names = list(rec.get('files', []))
                    filtered = []
                    for fname in file_names:
                        src_file = os.path.join(src_folder, fname)
                        if not safe_isfile(src_file): continue
                        if file_filter_mode == 'filtered' and not self._file_matches_filters(src_file, filters):
                            continue
                        filtered.append(fname)
                    if duplicates_only:
                        # «Копировать только дубликаты»: оставляем файлы артикулов
                        # с > 1 файлом (артикул — как в раскладке по папкам).
                        filtered = [fn for fn in filtered
                                    if article_folder_name(src_folder, fn, rel_folder)
                                    in dup_articles]
                    if filtered:
                        if use_pool and len(filtered) > 1:
                            futs = [ex.submit(self._process_file_item,
                                              src_folder, file_rel_folder, fn,
                                              file_action, file_ren_from, file_ren_to, file_add_pos,
                                              where, dst, skip, upd_date, keep_struct,
                                              journal, stat, lock,
                                              normalize, norm_want,
                                              group_by_article=group_by_article,
                                              file_prefix=file_prefix, file_suffix=file_suffix,
                                              resize=resize_on, resize_w=resize_w,
                                              resize_h=resize_h, resize_dpi=resize_dpi,
                                              to_duplicates=duplicates_only,
                                              zero_name=zero_name,
                                              dup_variants=dup_variants,
                                              variant_suffixes=variant_suffixes,
                                              variant_prefix=variant_prefix,
                                              variant_delete_src=variant_delete_src,
                                              convert_fmt=convert_fmt,
                                              convert_quality=convert_quality,
                                              convert_delete_src=convert_delete_src,
                                              entries=entries, entries_lock=entries_lock)
                                    for fn in filtered]
                            for _ in as_completed(futs):
                                with lock:
                                    done += 1
                                    if done % 10 == 0 or done == total_ops:
                                        q.put(("PROGRESS", (done, total_ops)))
                        else:
                            for fname in filtered:
                                if self.stop_requested:
                                    interrupted = True; break
                                self._process_file_item(src_folder, file_rel_folder, fname,
                                                        file_action, file_ren_from, file_ren_to, file_add_pos,
                                                        where, dst, skip, upd_date, keep_struct,
                                                        journal, stat, None,
                                                        normalize, norm_want,
                                                        group_by_article=group_by_article,
                                                        file_prefix=file_prefix, file_suffix=file_suffix,
                                                        resize=resize_on, resize_w=resize_w,
                                                        resize_h=resize_h, resize_dpi=resize_dpi,
                                                        to_duplicates=duplicates_only,
                                                        zero_name=zero_name,
                                                        dup_variants=dup_variants,
                                                        variant_suffixes=variant_suffixes,
                                                        variant_prefix=variant_prefix,
                                                        variant_delete_src=variant_delete_src,
                                                        convert_fmt=convert_fmt,
                                                        convert_quality=convert_quality,
                                                        convert_delete_src=convert_delete_src,
                                                        entries=entries, entries_lock=entries_lock)
                                done += 1
                                if done % 10 == 0 or done == total_ops:
                                    q.put(("PROGRESS", (done, total_ops)))
                if work_folders and not interrupted:
                    self._process_folder_item(rec, folder_action, folder_ren_from, folder_ren_to, folder_add_pos,
                                              where, dst, skip, journal, stat, q,
                                              structure_only=structure_only,
                                              keep_struct=keep_struct,
                                              upd_date=upd_date,
                                              entries=entries, entries_lock=entries_lock)
                    done += 1
                    if done % 10 == 0 or done == total_ops:
                        q.put(("PROGRESS", (done, total_ops)))
        finally:
            if ex is not None:
                ex.shutdown(wait=False)

        dur = datetime.datetime.now() - t0
        # Удалённые файлы/папки лежат в journal['deleted'], а не в files/folders.
        # Раньше они не учитывались в n_ok, поэтому операция «только удаление»
        # вообще не попадала в журнал (и откат не знал, что было удалено).
        n_files_j = len(journal['files'])
        n_folders_j = len(journal['folders'])
        n_deleted_j = len(journal['deleted'])
        n_ok = n_files_j + n_folders_j + n_deleted_j
        if n_ok > 0:
            if n_deleted_j and not (n_files_j or n_folders_j):
                journal['action'] = 'delete'
            save_journal(journal)

        q.put(("edit", ""))
        q.put(("edit", "=" * 55))
        if interrupted:
            q.put(("edit", "⏹ ОПЕРАЦИЯ ПРЕРВАНА ПОЛЬЗОВАТЕЛЕМ"))
        q.put(("edit", "ИТОГОВАЯ СТАТИСТИКА:"))
        q.put(("edit", f"Время: {dur}"))
        q.put(("edit", f"Папок успешно: {stat['folders_ok']}"))
        q.put(("edit", f"Файлов успешно: {stat['files_ok']}"))
        if stat['not_renamed'] > 0:
            q.put(("edit", f"  из них без переименования: {stat['not_renamed']}"))
        q.put(("edit", f"Удалено: {stat['deleted']}"))
        q.put(("edit", f"Ошибок: {stat['errors']}"))
        if stat.get('long_path', 0) > 0:
            # Длинные пути — не «Ошибки», а отдельная группа отчёта «Длинные пути».
            q.put(("edit", f"Длинные пути (WinError -2147024809): {stat['long_path']} — "
                           f"пропущено, см. группу «Длинные пути» в отчёте"))
        if stat.get('broken', 0) > 0:
            # Битые файлы (Pillow их не прочитал) — не «Ошибки», а отдельная
            # группа отчёта «Битые файлы»: файлы не копируются, остаются как есть.
            q.put(("edit", f"Битые файлы: {stat['broken']} — пропущено, "
                           f"см. группу «Битые файлы» в отчёте"))
        total_skip = (stat['skipped_no_match'] + stat['skipped_no_number']
                      + stat['skipped_exists'] + stat['skipped_same'])
        q.put(("edit", f"Пропущено всего: {total_skip}"))
        if stat['skipped_no_match'] > 0:
            q.put(("edit", f"  • «подстрока» не найдена в имени: {stat['skipped_no_match']}"))
        if stat['skipped_no_number'] > 0:
            q.put(("edit", f"  • номер не разобран (не <папка>_<номер>): {stat['skipped_no_number']}"))
        if stat['skipped_exists'] > 0:
            q.put(("edit", f"  • уже существует в целевой папке: {stat['skipped_exists']}"))
        if stat['skipped_same'] > 0:
            q.put(("edit", f"  • имя не изменилось, В ту же папку: {stat['skipped_same']}"))
        if resize_on:
            q.put(("edit",
                   f"Изменение размера: PNG {stat['resize_png']} шт., "
                   f"JPG {stat['resize_jpg']} шт., вписано с полями "
                   f"{stat['resize_padded']} шт., PSD пропущено "
                   f"{stat['resize_psd']} шт."))
            if stat['resize_failed'] > 0:
                q.put(("edit", f"  • не удалось изменить размер (битые файлы — "
                               f"пропущены): {stat['resize_failed']}"))
        if dup_pass and duplicates_only:
            q.put(("edit", f"Дубликаты: {len(dup_articles)} артикулов, "
                           f"{stat['dup_files']} файлов скопировано в "
                           f"{DUPLICATES_DIRNAME}/"))
        if work_files and file_action != 'delete' and zero_name:
            q.put(("edit", f"Обнуление имён: переименовано {stat['zero_renamed']}, "
                           f"пропущено (конфликт) {stat['zero_conflict']}, "
                           f"уже материнские {stat['zero_same']}"))
        if work_files and file_action != 'delete' and dup_variants:
            q.put(("edit", f"Дубликаты с суффиксами: создано копий "
                           f"{stat['variant_files']}"
                           + (f", исходных удалено {stat['variant_source_deleted']}"
                              if variant_delete_src else "")))
        if work_files and file_action != 'delete' and convert_fmt:
            # Строка отчёта по конвертации форматов (см. HELP_TEXT).
            q.put(("edit", f"Конвертировано в {convert_fmt.upper()}: {stat['convert_ok']}, "
                           f"удалено исходных: {stat['convert_src_deleted']}"))
            if stat['convert_psd'] > 0:
                q.put(("edit", f"  • PSD не конвертируется (пропущено): {stat['convert_psd']}"))
            if stat['convert_failed'] > 0:
                q.put(("edit", f"  • не удалось конвертировать "
                               f"(битые файлы — пропущены): {stat['convert_failed']}"))
        q.put(("edit", "=" * 55))

        # --- СТРУКТУРА ОТЧЁТА (группы по факту операции) --------------------
        # Текст этого блока генерируется из структуры; она же уходит в CSV и
        # в окно «Результаты операции. Дальнейшее действие».
        zero_stats = None
        if work_files and file_action != 'delete' and zero_name:
            zero_stats = {'renamed': stat['zero_renamed'],
                          'conflict': stat['zero_conflict'],
                          'same': stat['zero_same']}
        structure = build_editor_report(entries, zero_stats=zero_stats)
        structure['interrupted'] = interrupted
        structure['timestamp'] = t0.strftime('%Y-%m-%d %H:%M:%S')
        self.last_editor_report = structure
        q.put(("edit", ""))
        q.put(("edit", "=" * 55))
        report_lines = report_structure_lines(structure, REPORT_LINE_WIDTH)
        if report_lines:
            for text, tag in report_lines:
                q.put(("edit", text, tag))
        else:
            q.put(("edit", "Групп для дальнейших действий нет."))
        q.put(("edit", "=" * 55))

        total_ok = stat['files_ok'] + stat['folders_ok']
        msg = (f"Готово. Успешно: {total_ok}, удалено: {stat['deleted']}, "
               f"пропущено: {total_skip}, ошибок: {stat['errors']}")
        if stat.get('broken', 0) > 0:
            msg += f", битых файлов: {stat['broken']}"
        if interrupted:
            msg = "⏹ Прервано. " + msg
        q.put(("DONE_EDIT", msg))

    def _build_new_base(self, base, ren_from, ren_to, add_position):
        if ren_from: return base.replace(ren_from, ren_to)
        elif ren_to:
            if add_position == "prefix": return ren_to + base
            return base + ren_to
        return base

    def _rename_reason(self, base, ren_from, ren_to):
        if ren_from and ren_from not in base: return 'no_match'
        if not ren_from and not ren_to: return 'same'
        return None

    @staticmethod
    def _rel_parent(rel_folder):
        """Родительская часть относительного пути папки ('' для корня скана)."""
        return os.path.dirname(rel_folder) if rel_folder not in ("", ".") else ""

    def _folder_target_rel(self, rel_folder, base, ren_from, ren_to, add_pos):
        """Относительный путь папки внутри dst — ровно так, как её кладёт
        _process_folder_item(): родитель сохраняется, последний компонент —
        НОВОЕ имя (или прежнее, если переименования нет).

        Один и тот же расчёт используется и для самой папки, и для файлов из неё:
        иначе файлы уезжают в dst/<старое имя>, а папка — в dst/<новое имя>.
        """
        new_name = self._build_new_base(base, ren_from, ren_to, add_pos)
        return os.path.join(self._rel_parent(rel_folder), new_name)

    def _process_folder_item(self, rec, action, ren_from, ren_to, add_pos,
                             where, dst, skip, journal, stat, q,
                             structure_only=False, keep_struct=True, upd_date=False,
                             entries=None, entries_lock=None):
        src_folder = rec['folder_abs']
        rel_folder = rec['folder_rel']
        base = os.path.basename(src_folder)
        new_name = self._build_new_base(base, ren_from, ren_to, add_pos)
        # Список файлов дерева снимается ДО операции: при включённом «Обновлять
        # дату файлов» текущая дата ставится ровно скопированным файлам, а не
        # всем, что уже лежит в целевой папке.
        tree_files = self._tree_files(src_folder) if upd_date else []
        try:
            if action == 'delete':
                if not HAS_SEND2TRASH:
                    stat['errors'] += 1
                    q.put(("edit", f"[!] Удаление папки отменено (нет send2trash): {rel_folder}"))
                    return
                safe_send2trash(src_folder)
                stat['deleted'] += 1
                journal['deleted'].append({'path': src_folder})
                q.put(("edit", f"[x] Удалена папка: {rel_folder}"))
                return
            if where == "same":
                if new_name == base:
                    reason = self._rename_reason(base, ren_from, ren_to)
                    if reason == 'no_match':
                        stat['skipped_no_match'] += 1
                        q.put(("edit", f"[~] Пропущена папка: {base} — «{ren_from}» не найдено в имени"))
                    else:
                        stat['skipped_same'] += 1
                        q.put(("edit", f"[~] Пропущена папка: {base} — имя не изменилось"))
                    return
                new_path = os.path.join(os.path.dirname(src_folder), new_name)
                if safe_exists(new_path) and skip:
                    stat['skipped_exists'] += 1
                    q.put(("edit", f"[~] Пропущена папка: {base} — «{new_name}» уже существует"))
                    return
                if action == 'move': shutil.move(long_path(src_folder), long_path(new_path))
                else: shutil.copytree(long_path(src_folder), long_path(new_path))
                if upd_date:
                    self._apply_tree_times_now(new_path, tree_files)
                stat['folders_ok'] += 1
                journal['folders'].append({'from': src_folder, 'to': new_path})
                q.put(("edit", f"[+] Папка: {base} → {new_name}"))
            else:
                # «В другую папку»: структура повторяется в dst, но последний
                # компонент пути — это НОВОЕ имя папки. Раньше здесь брался
                # rel_folder целиком и переименование при копировании/переносе
                # терялось (папка ложилась в dst под старым именем).
                # Тот же расчёт пути использует _editor_worker() для файлов этой
                # папки — иначе файлы уезжают в dst/<старое имя>, а папка в dst/<новое>.
                target = os.path.join(dst, self._folder_target_rel(
                    rel_folder, base, ren_from, ren_to, add_pos))
                if structure_only:
                    # «Папки» и «Файлы» включены одновременно: файлы уже
                    # разложены шагом «Файлы», поэтому здесь создаётся ТОЛЬКО
                    # дерево директорий. Раньше папка копировалась целиком и
                    # содержимое попадало в dst дважды — пофайлово (с новыми
                    # именами) и рекурсивно (со старыми).
                    nested = self._create_folder_structure(src_folder, target,
                                                           keep_struct, action,
                                                           upd_date)
                    if nested:
                        verb = 'перенесено' if action == 'move' else 'скопировано'
                        q.put(("edit", f"[i] Подпапки {base}: {verb} файлов — {nested}"))
                    if action == 'move':
                        # Как и shutil.move(): при переносе исходная папка должна
                        # исчезнуть. Убираются только опустевшие каталоги.
                        self._remove_empty_dirs(src_folder)
                    stat['folders_ok'] += 1
                    if new_name == base: stat['not_renamed'] += 1
                    journal['folders'].append({'from': src_folder, 'to': target})
                    if new_name == base:
                        q.put(("edit", f"[+] Создана структура папки: {base} → {target}"))
                    else:
                        q.put(("edit", f"[+] Создана структура папки: {base} → {new_name}  ({target})"))
                    return
                if safe_exists(target) and skip:
                    stat['skipped_exists'] += 1
                    q.put(("edit", f"[~] Пропущена папка: {base} — «{target}» уже существует"))
                    return
                if action == 'move': shutil.move(long_path(src_folder), long_path(target))
                else: shutil.copytree(long_path(src_folder), long_path(target), dirs_exist_ok=True)
                if upd_date:
                    self._apply_tree_times_now(target, tree_files)
                stat['folders_ok'] += 1
                if new_name == base: stat['not_renamed'] += 1
                journal['folders'].append({'from': src_folder, 'to': target})
                if new_name == base:
                    q.put(("edit", f"[+] Папка: {base} → {target}"))
                else:
                    q.put(("edit", f"[+] Папка: {base} → {new_name}  ({target})"))
        except Exception as e:
            if is_long_path_error(e):
                # Длинный путь — отдельная группа отчёта «Длинные пути», не «Ошибки».
                stat['long_path'] = stat.get('long_path', 0) + 1
                q.put(("edit", f"[!] Путь слишком длинный — папка пропущена: {rel_folder}"))
                err_text = LONG_PATH_ERROR_TEXT
            else:
                stat['errors'] += 1
                q.put(("edit", f"[!] ОШИБКА папки {rel_folder}: {e}"))
                err_text = str(e)
            if entries is not None:
                ent = make_report_entry(base, f"(папка) {rel_folder}",
                                        action_label(action, where), "", None, err_text)
                if entries_lock:
                    with entries_lock: entries.append(ent)
                else:
                    entries.append(ent)

    def _create_folder_structure(self, src_folder, target, keep_struct=True,
                                 action='copy', upd_date=False):
        """Создать в target дерево каталогов исходной папки — БЕЗ файлов верхнего уровня.

        Режим «только структура» (когда «Папки» и «Файлы» включены одновременно):
        файлы верхнего уровня уже разложены шагом «Файлы», поэтому повторно они
        не копируются — именно это и давало дубли в целевой папке.

        Если включено «Сохранять структуру подпапок», дерево подпапок повторяется
        вместе с их файлами: шаг «Файлы» их не видит (rec['files'] содержит файлы
        только текущего уровня), и без этого они бы просто потерялись.

        Копирование: без «Обновлять дату» — shutil.copy2 (как раньше, дата
        изменения источника сохраняется), с ней — shutil.copy и явная
        простановка текущих дат (copy2 переносил старый «Изменён»).

        Возвращает число обработанных файлов из подпапок.
        """
        os.makedirs(long_path(target), exist_ok=True)
        if not keep_struct:
            return 0
        nested = 0
        # os.walk по long_path: дерево глубже 260 символов тоже обходится.
        for dirpath, _dirnames, filenames in os.walk(long_path(src_folder)):
            dirpath = strip_long_path(dirpath)
            rel = os.path.relpath(dirpath, src_folder)
            if rel in (".", ""):
                continue          # файлы верхнего уровня копирует шаг «Файлы»
            out_dir = os.path.join(target, rel)
            os.makedirs(long_path(out_dir), exist_ok=True)
            for fname in filenames:
                s_file = os.path.join(dirpath, fname)
                t_file = os.path.join(out_dir, fname)
                if action == 'move':
                    shutil.move(long_path(s_file), long_path(t_file))
                elif upd_date:
                    shutil.copy(long_path(s_file), long_path(t_file))     # метаданные не нужны
                else:
                    shutil.copy2(long_path(s_file), long_path(t_file))
                if upd_date:
                    try: set_file_times_now(t_file)
                    except Exception: pass
                nested += 1
        return nested

    @staticmethod
    def _tree_files(folder):
        """Относительные пути всех файлов папки (для повторной простановки дат)."""
        rels = []
        for dirpath, _dirnames, filenames in os.walk(long_path(folder)):
            dirpath = strip_long_path(dirpath)
            for fname in filenames:
                rels.append(os.path.relpath(os.path.join(dirpath, fname), folder))
        return rels

    @staticmethod
    def _apply_tree_times_now(folder, rel_files):
        """Проставить текущие «Создан»/«Изменён» файлам, попавшим в folder.

        Нужно после shutil.copytree и переноса между дисками: оба переносят
        старую дату изменения на копию, поэтому «Изменён» оставался прежним,
        а «Создан» был сегодняшним.
        """
        for rel in rel_files:
            path = os.path.join(folder, rel)
            if safe_isfile(path):
                try: set_file_times_now(path)
                except Exception: pass

    @staticmethod
    def _remove_empty_dirs(folder):
        """Удалить опустевшие каталоги в folder (снизу вверх), включая саму folder.

        Нужно в режиме «только структура» при переносе: файлы уже уехали в
        целевую папку, и пустые папки на старом месте оставаться не должны.
        Каталоги, в которых остались файлы, не трогаются.
        """
        for dirpath, _dirnames, _files in os.walk(long_path(folder), topdown=False):
            try: os.rmdir(long_path(dirpath))
            except OSError: pass

    @staticmethod
    def _resize_note(res):
        """Хвост строки лога про изменение размера ('' — ресайза не было)."""
        if not res or not res.get('ok'):
            return ""
        if res.get('skipped'):
            return "  ·  PSD не изменяется — скопирован как есть"
        ow, oh = res.get('orig', (0, 0))
        nw, nh = res.get('size', (0, 0))
        kind = 'PNG' if res.get('kind') == 'png' else 'JPG'
        tail = ", с полями" if res.get('padded') else ""
        return f"  ·  {kind} {ow}×{oh} → {nw}×{nh}{tail}"

    @staticmethod
    def _convert_note(res, fmt):
        """Хвост строки лога про конвертацию формата ('' — конвертации не было)."""
        if not res or not res.get('ok'):
            return ""
        name = (fmt or res.get('kind') or '').upper()
        ow, oh = res.get('orig', (0, 0))
        nw, nh = res.get('size', (0, 0))
        if (nw, nh) != (ow, oh):
            return f"  ·  {name} {ow}×{oh} → {nw}×{nh}"
        return f"  ·  {name}"

    def _write_target_file(self, src_file, target_file, fname, ext, action,
                           resize=False, resize_w=0, resize_h=0, resize_dpi=72,
                           inc=None, q=None, convert_fmt=None, convert_quality=100):
        """Положить файл в target_file: обычное копирование/перенос или ресайз.

        При resize=True:
          * .png/.jpg/.jpeg — размер меняется через Pillow (resize_image_file),
            пропорции сохраняются, обрезки нет;
          * .psd — НЕ изменяется, копируется как есть (учитывается в статистике);
          * прочие расширения — как есть.
        При convert_fmt: файл пересохраняется в этот формат (convert_image_file);
        если одновременно resize=True — размер меняется «в памяти» ДО конвертации.
        При «move» исходник здесь НЕ удаляется: его после успешного ресайза/
        конвертации отправляет в Корзину _process_file_item (safe_send2trash).

        БИТЫЙ ФАЙЛ (ошибка Pillow — файл им не читается): НЕ копируем, НЕ
        переименовываем и НЕ удаляем — файл остаётся как есть, целевой файл не
        создаётся. В результат кладётся res['broken'] = True (+ res['error'] —
        текст ошибки), в лог — «[~] Пропущен: битый файл (не читается Pillow):
        <имя> — <ошибка>».

        Файл не копируется сам в себя: если цель совпала с исходником
        (например, «В другую папку», а целевая папка = папка-источник и имя не
        менялось), копирования нет — res['same'] = True (иначе shutil.copy /
        shutil.move подняли бы SameFileError).

        Возвращает словарь результата ресайза/конвертации (или None, если не
        было; для обычного копирования возможен {'same': True}).
        """
        ext_l = (ext or '').lower()

        def same_path(a, b):
            """Один и тот же путь? (нормализованные, без префикса \\\\?\\)."""
            try:
                pa = os.path.normcase(os.path.abspath(strip_long_path(a)))
                pb = os.path.normcase(os.path.abspath(strip_long_path(b)))
            except Exception:
                return False
            return pa == pb

        def plain(dst=None):
            """Скопировать/переместить файл как есть.

            None — сделано; словарь — особый случай (цель совпала с исходником:
            {'same': True} — файл сам в себя не копируется, иначе shutil.copy /
            shutil.move подняли бы SameFileError).
            """
            target = dst or target_file
            if same_path(target, src_file):
                return {'same': True}
            if action == 'move': shutil.move(long_path(src_file), long_path(target))
            else: shutil.copy(long_path(src_file), long_path(target))
            return None

        def broken(res):
            """Битый файл (Pillow его не прочитал): НЕ копируем, оставляем как есть.

            Целевой файл не создаётся, исходник не тронут. В лог — «[~] Пропущен:
            битый файл (не читается Pillow): <имя> — <ошибка>», в результат —
            res['broken'] = True (вызывающий пишет файл в группу «Битые файлы»).
            """
            res = dict(res or {})
            res['ok'] = False
            res['broken'] = True
            err = res.get('error') or 'не читается Pillow'
            res['error'] = err
            if q:
                q.put(("edit", f"[~] Пропущен: битый файл (не читается Pillow): "
                               f"{fname} — {err}"))
            return res

        # --- Конвертация формата (Pillow) ---
        if convert_fmt:
            res = convert_image_file(
                src_file, target_file, convert_fmt, convert_quality,
                resize_w if resize else 0, resize_h if resize else 0, resize_dpi)
            if res.get('ok'):
                if inc:
                    inc('convert_ok')
                    if resize and res.get('padded'): inc('resize_padded')
                # Исходник при «Переместить» удаляет вызывающий
                # (_process_file_item) через safe_send2trash — в Корзину,
                # а не os.remove мимо неё.
                return res
            # Ошибка Pillow — файл битый (не читается): НЕ копируем и НЕ создаём
            # целевой файл, исходник остаётся как есть.
            if inc: inc('convert_failed')
            return broken(res)

        if not resize:
            return plain()
        if ext_l in PSD_EXTS:
            if inc: inc('resize_psd')
            out = plain()
            if out: return out
            return {'ok': True, 'kind': 'psd', 'skipped': True}
        if ext_l in RESIZE_EXTS:
            res = resize_image_file(src_file, target_file, resize_w, resize_h, resize_dpi)
            if res.get('ok'):
                # Исходник при «Переместить» — через Корзину (см. _process_file_item).
                if inc:
                    inc('resize_png' if res.get('kind') == 'png' else 'resize_jpg')
                    if res.get('padded'): inc('resize_padded')
                return res
            # Ошибка Pillow — файл битый: не копируем, оставляем как есть.
            if inc: inc('resize_failed')
            return broken(res)
        return plain()

    def _process_file_item(self, src_folder, rel_folder, fname,
                           action, ren_from, ren_to, add_pos,
                           where, dst, skip, upd_date, keep_struct,
                           journal, stat, lock,
                           normalize=False, norm_want=None,
                           group_by_article=False, file_prefix="", file_suffix="",
                           resize=False, resize_w=0, resize_h=0, resize_dpi=72,
                           to_duplicates=False, zero_name=False,
                           dup_variants=False, variant_suffixes=None,
                           variant_prefix="", variant_delete_src=False,
                           convert_fmt=None, convert_quality=100,
                           convert_delete_src=False,
                           entries=None, entries_lock=None):
        q = self.log_queue
        src_file = os.path.join(src_folder, fname)
        base, ext = os.path.splitext(fname)
        # Артикул файла — нужен и для отчёта (группы «дубликаты» / «_pr» /
        # «одиночные» / «ошибки»), и для «Обнулить имя до артикула».
        article = article_folder_name(src_folder, fname, rel_folder)
        norm_error = None
        if normalize:
            # Нормализация номера: _1 -> _01, _001 -> _01, вариант (_02_2) сохраняется.
            folder_name = os.path.basename(os.path.normpath(src_folder))
            new_name = normalize_filename(fname, folder_name, norm_want)
            if new_name is None:
                norm_error = f"номер не разобран как «{folder_name}_<номер>»"
                new_base = base
            else:
                new_base = os.path.splitext(new_name)[0]
        else:
            new_base = self._build_new_base(base, ren_from, ren_to, add_pos)
            new_name = new_base + ext

        # Префикс и суффикс — отдельные поля редактора: prefix + stem + suffix + ext
        # (суффикс ВСЕГДА перед расширением, работает для всех форматов: .PNG, .jpg, .psd …).
        # Применяются ПОСЛЕ замены подстроки / нормализации номера.
        if file_prefix or file_suffix:
            new_base = f"{file_prefix}{new_base}{file_suffix}"
            new_name = new_base + ext

        if zero_name:
            # «Обнулить имя до артикула»: все хвосты отбрасываются —
            # 67256_1.PNG / 67256_pr.PNG / 67256 1.PNG → 67256.PNG.
            new_base = article
            new_name = zero_name_target(fname, article)

        # --- Конвертация формата (опция «Конвертировать формат») ---
        # Решаем ДО записи: меняется ли расширение и конвертируем ли файл.
        #   PSD                — не конвертируется (пропуск с пометкой);
        #   уже целевой формат — не конвертируется (копируется как обычно);
        #   не изображение     — копируется как есть, имя не меняется.
        ext_l = ext.lower()
        convert_fmt_n = normalize_convert_format(convert_fmt) if convert_fmt else None
        convert_ext = None        # целевое расширение, если файл конвертируется
        convert_skip = None       # причина пропуска (PSD)
        if convert_fmt_n:
            if ext_l in PSD_EXTS:
                convert_skip = "PSD не конвертируется"
            elif ext_l in CONVERT_SOURCE_EXTS:
                if ext_l not in CONVERT_SAME_EXTS.get(convert_fmt_n, ()):
                    convert_ext = convert_target_ext(convert_fmt_n)
        if convert_ext:
            # Имя: <новое имя без расширения><целевое расширение>.
            new_name = new_base + convert_ext

        def inc(key, delta=1):
            if lock:
                with lock: stat[key] += delta
            else: stat[key] += delta

        # Запись факта операции в структуру отчёта
        # (группы «дубликаты» / «_pr» / «одиночные» / «битые файлы» / «ошибки»).
        def note(fname_new, target, size=None, error="", label=None, broken=False):
            if entries is None:
                return
            ent = make_report_entry(article, fname_new,
                                    label or action_label(action, where),
                                    target or "", size, error, broken=broken)
            if entries_lock:
                with entries_lock: entries.append(ent)
            else:
                entries.append(ent)

        def content_changed(res):
            """True, если содержимое файла изменено (ресайз / конвертация).

            Случай «PSD не изменяется (skipped)» и ошибка Pillow (ok=False,
            файл скопирован как есть) содержимое НЕ меняют.
            """
            if not res or not res.get('ok') or res.get('skipped'):
                return False
            return bool(convert_ext or resize)

        def convert_ok(res):
            """True, если конвертация формата действительно выполнена."""
            return bool(convert_ext and res and res.get('ok'))

        def jfile(target_path, changed=False):
            """Запись в journal['files'] (+ content_changed — для отката)."""
            entry = {'from': src_file, 'to': target_path}
            if changed:
                entry['content_changed'] = True
            if lock:
                with lock: journal['files'].append(entry)
            else:
                journal['files'].append(entry)

        def trash_src(path):
            """Удалить в Корзину; TEMP-ступень — сообщить в лог исходный путь."""
            res = safe_send2trash(path)
            if isinstance(res, dict) and res.get('via') == 'temp':
                q.put(("edit", f"[i] Удалено через %TEMP%\\artflow_trash: {path} — "
                               f"исходный путь записан в restore_map.json "
                               f"(«Восстановить» из Корзины вернёт файл во временный путь)"))
            return res

        def finish_convert(res):
            """Хвост лога + «Удалить исходный после конвертации» / «Переместить».

            Возвращает строку-хвост для строки журнала: при конвертации —
            «· JPG 800×600 → 1024×1024» (или «· JPG»), иначе хвост ресайза.
            Исходник удаляется в Корзину, если галочка включена, конвертация
            удалась и действие не «Переместить» (там исходник исчезает сам).
            При «Переместить» + ресайз/конвертация исходник уходит в Корзину
            (safe_send2trash) — содержимое созданного файла отличается от него.
            """
            if (action == 'move' and res and res.get('ok') and not res.get('skipped')
                    and (convert_ext or resize) and safe_exists(src_file)):
                try:
                    trash_src(src_file)
                except Exception as e:
                    q.put(("edit", f"[!] Исходный файл не удалён в корзину: {fname} — {e}"))
            if not convert_ext:
                return self._resize_note(res)
            if convert_delete_src and action != 'move' and res and res.get('ok'):
                if not HAS_SEND2TRASH:
                    inc('errors')
                    q.put(("edit", f"[!] Исходный файл не удалён (нет send2trash): {fname}"))
                else:
                    trash_src(src_file)
                    inc('convert_src_deleted')
                    if lock:
                        with lock: journal['deleted'].append({'path': src_file})
                    else:
                        journal['deleted'].append({'path': src_file})
                    q.put(("edit", f"[x] Исходный файл удалён в корзину: {fname}"))
            return self._convert_note(res, convert_fmt_n)

        try:
            if action == 'delete':
                if not HAS_SEND2TRASH:
                    inc('errors')
                    q.put(("edit", f"[!] Удаление файла отменено (нет send2trash): {fname}"))
                    note(fname, "", None, "удаление в Корзину недоступно (нет send2trash)")
                    return
                trash_src(src_file)
                inc('deleted')
                if lock:
                    with lock: journal['deleted'].append({'path': src_file})
                else:
                    journal['deleted'].append({'path': src_file})
                q.put(("edit", f"[x] Удалён файл: {fname}"))
                return

            if norm_error is not None:
                inc('skipped_no_number')
                q.put(("edit", f"[~] Пропущен файл: {fname} — {norm_error}"))
                return

            if convert_skip:
                # PSD не конвертируется — файл пропускается (не копируется).
                inc('convert_psd')
                q.put(("edit", f"[~] Пропущен файл: {fname} — {convert_skip}"))
                return

            if dup_variants:
                # «Дублировать файл с суффиксами/префиксами»: для каждого суффикса
                # создаётся копия <префикс><имя><суффикс><расширение>, содержимое
                # то же. Исходный файл остаётся, либо удаляется в Корзину, если
                # включена галочка «Удалить исходный файл».
                if not variant_suffixes:
                    inc('errors')
                    q.put(("edit", f"[!] Пропущен файл: {fname} — "
                                   f"не заданы суффиксы для дублирования"))
                    return
                if where == "same":
                    var_dir = src_folder
                elif to_duplicates:
                    var_dir = os.path.join(dst, DUPLICATES_DIRNAME)
                    if group_by_article:
                        var_dir = os.path.join(var_dir, article)
                elif group_by_article:
                    var_dir = os.path.join(dst, article)
                elif keep_struct:
                    var_dir = os.path.join(dst, rel_folder if rel_folder not in ("", ".") else "")
                else:
                    var_dir = dst
                os.makedirs(long_path(var_dir), exist_ok=True)
                made = 0
                for sfx in variant_suffixes:
                    vname = variant_name(variant_prefix, new_base, sfx, ext)
                    vpath = os.path.join(var_dir, vname)
                    if safe_exists(vpath):
                        inc('skipped_exists')
                        q.put(("edit", f"[~] Пропущен дубликат: {vname} — уже существует"))
                        continue
                    res = self._write_target_file(src_file, vpath, fname, ext, 'copy',
                                                  resize, resize_w, resize_h, resize_dpi,
                                                  inc, q)
                    if res and res.get('broken'):
                        # Битый файл (Pillow не прочитал): копия не создаётся, и
                        # остальные суффиксы пробовать незачем — файл-то один.
                        inc('broken')
                        note(fname, "", None, res.get('error') or 'не читается Pillow',
                             broken=True)
                        break
                    if upd_date:
                        set_file_times_now(vpath)
                    made += 1
                    inc('variant_files')
                    jfile(vpath, content_changed(res))
                    note(vname, vpath, file_size_or_none(vpath), label='дублировать')
                    q.put(("edit", f"[+] Дубликат: {fname} → {vname}{self._resize_note(res)}"))
                if made:
                    inc('files_ok')
                if variant_delete_src:
                    if not HAS_SEND2TRASH:
                        inc('errors')
                        q.put(("edit", f"[!] Исходный файл не удалён (нет send2trash): {fname}"))
                    elif made:
                        trash_src(src_file)
                        inc('variant_source_deleted')
                        if lock:
                            with lock: journal['deleted'].append({'path': src_file})
                        else:
                            journal['deleted'].append({'path': src_file})
                        q.put(("edit", f"[x] Исходный файл удалён в корзину: {fname}"))
                return

            if where == "same":
                if zero_name and new_name == fname:
                    # Файл уже с именем-артикулом (67256.PNG) — не трогаем.
                    inc('zero_same')
                    q.put(("edit", f"[=] Уже материнское имя: {fname} — не изменяется"))
                    return
                if upd_date and new_name == fname:
                    try:
                        set_file_times_now(src_file)
                        inc('files_ok')
                        q.put(("edit", f"[~] Обновлена дата: {fname}"))
                        note(fname, src_file, file_size_or_none(src_file),
                             label='обновить дату')
                    except Exception as e:
                        inc('errors')
                        q.put(("edit", f"[!] ОШИБКА обновления даты {fname}: {e}"))
                        note(fname, src_file, None, str(e))
                    return

                if new_name == fname:
                    if normalize:
                        inc('skipped_same')
                        q.put(("edit", f"[~] Пропущен файл: {fname} — номер уже в правильном формате"))
                        return
                    reason = self._rename_reason(base, ren_from, ren_to)
                    if reason == 'no_match':
                        inc('skipped_no_match')
                        q.put(("edit", f"[~] Пропущен файл: {fname} — «{ren_from}» не найдено в имени"))
                    else:
                        inc('skipped_same')
                        q.put(("edit", f"[~] Пропущен файл: {fname} — имя не изменилось"))
                    return

                target_file = os.path.join(src_folder, new_name)
                # При нормализации / обнулении имени занятое имя — всегда пропуск
                # (не перезаписываем чужой файл), даже если галочка «Пропускать
                # существующие» снята. При обнулении это ещё и «конфликт имён».
                if safe_exists(target_file) and (skip or normalize or zero_name):
                    if zero_name:
                        inc('zero_conflict')
                        q.put(("edit", f"[~] Пропущен файл: {fname} — «{new_name}» "
                                       f"уже существует (конфликт имён)"))
                    else:
                        inc('skipped_exists')
                        q.put(("edit", f"[~] Пропущен файл: {fname} — «{new_name}» уже существует"))
                    return
                res = self._write_target_file(src_file, target_file, fname, ext, action,
                                              resize, resize_w, resize_h, resize_dpi,
                                              inc, q,
                                              convert_fmt=(convert_fmt_n if convert_ext else None),
                                              convert_quality=convert_quality)
                if res and res.get('same'):
                    # Цель совпала с исходником (тот же путь) — файл сам в себя
                    # не копируется (shutil.copy → SameFileError): он уже на
                    # месте, ошибкой это не считается.
                    q.put(("edit", f"[~] Файл уже на месте: {fname}"))
                    return
                if res and res.get('broken'):
                    # Битый файл (Pillow не прочитал): НЕ копируем и не трогаем —
                    # исходник остаётся как есть, файл идёт в группу «Битые файлы».
                    inc('broken')
                    note(fname, "", None, res.get('error') or 'не читается Pillow',
                         broken=True)
                    return
                if upd_date:
                    # «Создан» и «Изменён» — оба текущие (см. set_file_times_now).
                    set_file_times_now(target_file)
                inc('files_ok')
                if zero_name: inc('zero_renamed')
                jfile(target_file, content_changed(res))
                note(new_name, target_file, file_size_or_none(target_file),
                     label=('обнулить' if zero_name else
                            ('конвертировать' if convert_ok(res) else None)))
                q.put(("edit", f"[+] Файл: {fname} → {new_name}{finish_convert(res)}"))
            else:
                if to_duplicates:
                    # «Копировать только дубликаты»: dst\_duplicates\<новое имя>,
                    # а с раскладкой по артикулам — dst\_duplicates\<артикул>\<новое имя>.
                    dup_dir = os.path.join(dst, DUPLICATES_DIRNAME)
                    if group_by_article:
                        art = article_folder_name(src_folder, fname, rel_folder)
                        target_file = os.path.join(dup_dir, art, new_name)
                    else:
                        target_file = os.path.join(dup_dir, new_name)
                elif group_by_article:
                    # Раскладка по папкам артикулов: dst\<артикул>\<новое имя>
                    # (папка артикула создаётся автоматически, см. makedirs ниже).
                    art = article_folder_name(src_folder, fname, rel_folder)
                    target_file = os.path.join(dst, art, new_name)
                elif keep_struct:
                    target_file = os.path.join(dst, rel_folder if rel_folder not in ("", ".") else "", new_name)
                else:
                    target_file = os.path.join(dst, new_name)
                os.makedirs(long_path(os.path.dirname(target_file)), exist_ok=True)
                if safe_exists(target_file) and (skip or normalize or zero_name):
                    if zero_name:
                        inc('zero_conflict')
                        q.put(("edit", f"[~] Пропущен файл: {fname} — «{target_file}» "
                                       f"уже существует (конфликт имён)"))
                    else:
                        inc('skipped_exists')
                        q.put(("edit", f"[~] Пропущен файл: {fname} — «{target_file}» уже существует"))
                    return
                res = self._write_target_file(src_file, target_file, fname, ext, action,
                                              resize, resize_w, resize_h, resize_dpi,
                                              inc, q,
                                              convert_fmt=(convert_fmt_n if convert_ext else None),
                                              convert_quality=convert_quality)
                if res and res.get('same'):
                    # Цель совпала с исходником — это сам исходник (например,
                    # «В другую папку», а целевая папка = папка-источник и имя не
                    # менялось): копировать файл сам в себя нельзя, он уже на месте.
                    q.put(("edit", f"[~] Файл уже на месте: {fname}"))
                    return
                if res and res.get('broken'):
                    # Битый файл (Pillow не прочитал): НЕ копируем и не трогаем —
                    # исходник остаётся как есть, файл идёт в группу «Битые файлы».
                    inc('broken')
                    note(fname, "", None, res.get('error') or 'не читается Pillow',
                         broken=True)
                    return
                if upd_date:
                    # «Создан» и «Изменён» — оба текущие (см. set_file_times_now).
                    set_file_times_now(target_file)
                inc('files_ok')
                if to_duplicates: inc('dup_files')
                if new_name == fname: inc('not_renamed')
                if zero_name:
                    # Имя уже материнское — файл перенесён как есть (не переименовывался).
                    if new_name == fname: inc('zero_same')
                    else: inc('zero_renamed')
                jfile(target_file, content_changed(res))
                note(new_name, target_file, file_size_or_none(target_file),
                     label=('обнулить' if zero_name else
                            ('конвертировать' if convert_ok(res) else None)))
                q.put(("edit", f"[+] Файл: {fname} → {target_file}{finish_convert(res)}"))
        except Exception as e:
            if is_long_path_error(e):
                # Длинный путь (WinError -2147024809) — отдельная группа отчёта
                # «Длинные пути», не «Ошибки»: файл не потерян, до него не достучаться.
                inc('long_path')
                q.put(("edit", f"[!] Путь слишком длинный — файл пропущен: {fname}"))
                note(fname, "", None, LONG_PATH_ERROR_TEXT)
            else:
                inc('errors')
                q.put(("edit", f"[!] ОШИБКА файла {fname}: {e}"))
                note(fname, "", None, str(e))

    # ---------- Откат ----------
    def undo_last_operation(self):
        if self.is_processing:
            messagebox.showinfo("Занято", "Дождитесь завершения текущей операции."); return
        j = load_journal()
        if not j:
            messagebox.showinfo("Нет журнала", "Нет данных для отката."); return
        n_files = len(j.get('files', []))
        n_folders = len(j.get('folders', []))
        n_deleted = len(j.get('deleted', []))
        # Файлы, у которых содержимое изменено (ресайз / конвертация формата):
        # журнал помнит это флагом content_changed (старые журналы — без него).
        n_changed = sum(1 for it in j.get('files', []) if it.get('content_changed'))
        action = j.get('action', '?')
        if n_files + n_folders == 0 and n_deleted == 0:
            messagebox.showinfo("Пусто", "Журнал пуст."); return
        txt = (f"Отменить последнюю операцию?\n\nТип: {action}\n"
               f"Дата: {j.get('timestamp', '?')}\n\nБудет откачено:\n"
               f"  • Файлов: {n_files}\n  • Папок: {n_folders}\n")
        if n_deleted > 0:
            txt += f"  • Удалённых: {n_deleted} (откат НЕВОЗМОЖЕН — восстановите из Корзины)\n"
        if n_changed > 0:
            txt += (f"  • С изменённым содержимым (ресайз/конвертация): {n_changed}\n"
                    "\n⚠ ВНИМАНИЕ: у этих файлов содержимое уже изменено.\n"
                    "   Откат вернёт файлы с ИЗМЕНЁННЫМ содержимым —\n"
                    "   исходное содержимое не восстановить (размер/формат\n"
                    "   останутся новыми).\n")
        if not HAS_SEND2TRASH:
            txt += ("\n⚠ send2trash не найден: созданные операцией копии удалены НЕ будут —\n"
                    "   их нужно будет убрать вручную.\n")
        txt += "\nПродолжить?"
        if not messagebox.askyesno("Откат операции", txt): return
        self.is_processing = True
        self.stop_requested = False
        self.btn_apply.config(state=tk.DISABLED)
        self.btn_undo.config(state=tk.DISABLED)
        self.btn_scan.config(state=tk.DISABLED)
        self.btn_scan_settings.config(state=tk.DISABLED)
        self.start_animation("Откат")
        self.last_editor_report = None
        self.log_message("edit", "")
        self.log_message("edit", f"=== ОТКАТ ОПЕРАЦИИ ОТ {j.get('timestamp', '?')} ===")
        threading.Thread(target=self._undo_worker, args=(j,), daemon=True).start()

    def _undo_worker(self, j):
        q = self.log_queue
        ok, err, skipped = 0, 0, 0
        for item in j.get('files', []):
            src = item.get('from'); dst = item.get('to')
            try:
                if safe_exists(dst) and not safe_exists(src):
                    os.makedirs(long_path(os.path.dirname(src)), exist_ok=True)
                    shutil.move(long_path(dst), long_path(src)); ok += 1
                    q.put(("edit", f"[↶] Возвращён файл: {dst} → {src}"))
                elif safe_exists(dst) and safe_exists(src):
                    if not HAS_SEND2TRASH:
                        err += 1
                        q.put(("edit", f"[!] Копия не удалена (нет send2trash): {dst}"))
                        continue
                    safe_send2trash(dst)
                    ok += 1
                    q.put(("edit", f"[↶] Удалена копия файла: {dst}"))
                else:
                    skipped += 1
                    q.put(("edit", f"[?] Нет файла для отката: {dst}"))
            except Exception as e:
                err += 1
                q.put(("edit", f"[!] ОШИБКА отката файла {dst}: {e}"))
        for item in j.get('folders', []):
            src = item.get('from'); dst = item.get('to')
            try:
                if safe_exists(dst) and not safe_exists(src):
                    os.makedirs(long_path(os.path.dirname(src)), exist_ok=True)
                    shutil.move(long_path(dst), long_path(src)); ok += 1
                    q.put(("edit", f"[↶] Возвращена папка: {dst} → {src}"))
                elif safe_exists(dst) and safe_exists(src):
                    if not HAS_SEND2TRASH:
                        err += 1
                        q.put(("edit", f"[!] Копия не удалена (нет send2trash): {dst}"))
                        continue
                    safe_send2trash(dst)
                    ok += 1
                    q.put(("edit", f"[↶] Удалена копия папки: {dst}"))
                else:
                    skipped += 1
                    q.put(("edit", f"[?] Нет папки для отката: {dst}"))
            except Exception as e:
                err += 1
                q.put(("edit", f"[!] ОШИБКА отката папки {dst}: {e}"))
        n_deleted = len(j.get('deleted', []))
        if n_deleted > 0:
            q.put(("edit", f"[i] Удалённых файлов/папок: {n_deleted}. Восстановите из Корзины Windows вручную."))
        try:
            if ok > 0:
                # JOURNAL_FILE — служебный файл самой программы (не данные пользователя),
                # поэтому удаляется напрямую, без Корзины.
                os.remove(JOURNAL_FILE)
                q.put(("edit", "[✓] Журнал очищен."))
        except Exception as e:
            q.put(("edit", f"[!] Не удалось удалить журнал: {e}"))
        q.put(("edit", ""))
        q.put(("edit", "=" * 55))
        q.put(("edit", f"ОТКАТ ЗАВЕРШЁН: успешно {ok}, пропущено {skipped}, ошибок {err}"))
        q.put(("edit", "=" * 55))
        q.put(("DONE_EDIT", f"Откат завершён: успешно {ok}, пропущено {skipped}, ошибок {err}"))


if __name__ == "__main__":
    # Проверка библиотек — ДО создания главного окна. Если чего-то не хватает,
    # пользователь увидит кастомное окно со списком пакетов и кнопкой «ОК»
    # (в .exe консоли нет, поэтому голый ImportError выглядел бы как молчание).
    ensure_dependencies()
    root = tk.Tk()
    app = App(root)
    root.mainloop()