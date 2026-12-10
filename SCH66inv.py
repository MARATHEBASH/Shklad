# -*- coding: utf-8 -*-
"""
Sklad — учёт инвентаря
=========================
Приложение для учёта инвентаря с поддержкой:
- Фотографий позиций
- Группировки по инвентарным номерам
- Перемещений и накладных
- Экспорта в Excel/PDF
- Импорта из Excel/CSV
- Автоматических бэкапов
- Аудита изменений

python SCH66inv.py
"""

import os
import sys
import json
import shutil
import sqlite3
import logging
import threading
import random
import time
import webbrowser
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, colorchooser
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

# --- Опциональные зависимости ---
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
    HAS_DND = True
except ImportError:
    HAS_DND = False

try:
    from version import VERSION, AUTHOR, APP_NAME, CHANGELOG
except ImportError:
    VERSION, AUTHOR, APP_NAME, CHANGELOG = "1.0.0", "ALEXANDROVICH", "SCH66inv", []

try:
    from PIL import Image, ImageTk
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

try:
    from reportlab.lib.pagesizes import A4, landscape
    from reportlab.lib import colors as rl_colors
    from reportlab.lib.units import mm
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False

# ============ ПРОВЕРКА ОБНОВЛЕНИЙ ============
def check_for_updates(parent):
    """Проверяет наличие новой версии на GitHub."""
    import urllib.request

    GITHUB_REPO = "MARATHEBASH/Shklad"  
    CURRENT_VERSION = VERSION

    def _check():
        try:
            url = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
            req = urllib.request.Request(url, headers={"User-Agent": "Shklad-App"})
            with urllib.request.urlopen(req, timeout=10) as response:
                data = json.loads(response.read().decode())

            latest_version = data.get("tag_name", "").lstrip("v")
            download_url = data.get("html_url")

            # Сравниваем версии по частям (1.6.8 > 1.6.7), а не как строки
            def version_tuple(v):
                try:
                    return tuple(int(x) for x in v.split("."))
                except (ValueError, AttributeError):
                    return (0,)

            is_newer = False
            if latest_version:
                try:
                    is_newer = version_tuple(latest_version) > version_tuple(CURRENT_VERSION)
                except Exception:
                    is_newer = False

            if is_newer:
                answer = messagebox.askyesno(
                    "Доступно обновление",
                    f"Доступна новая версия: v{latest_version}\n"
                    f"У вас установлена: v{CURRENT_VERSION}\n\n"
                    f"Перейти на страницу загрузки?",
                    parent=parent)
                if answer:
                    webbrowser.open(download_url)
            else:
                messagebox.showinfo(
                    "Обновление",
                    f"У вас последняя версия: v{CURRENT_VERSION}",
                    parent=parent)
        except Exception as e:
            logging.error("Ошибка проверки обновлений: %s", e)
            messagebox.showerror(
                "Ошибка",
                f"Не удалось проверить обновления:\n{e}",
                parent=parent)

    threading.Thread(target=_check, daemon=True).start()


# ============ ПУТИ ============
def resource_path(rel):
    """Возвращает путь к ресурсу (работает и в .py, и в .exe)."""
    if getattr(sys, "frozen", False):
        base = getattr(sys, "_MEIPASS", os.path.dirname(sys.executable))
        p = os.path.join(base, rel)
        if os.path.exists(p):
            return p
        return os.path.join(os.path.dirname(sys.executable), rel)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), rel)


if getattr(sys, "frozen", False):
    exe_dir = os.path.dirname(sys.executable)
    if os.path.basename(exe_dir).lower() == "dist":
        BASE_DIR = os.path.dirname(exe_dir)
    elif os.path.basename(os.path.dirname(exe_dir)).lower() == "dist":
        BASE_DIR = os.path.dirname(os.path.dirname(exe_dir))
    else:
        BASE_DIR = exe_dir
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DB_NAME = os.path.join(BASE_DIR, "inventory.db")
SETTINGS_FILE = os.path.join(BASE_DIR, "settings.json")
LOG_FILE = os.path.join(BASE_DIR, "app.log")
BACKUP_DIR = os.path.join(BASE_DIR, "backup")
PHOTOS_DIR = os.path.join(BASE_DIR, "photos")
PHOTOS_TRASH_DIR = os.path.join(PHOTOS_DIR, "trash")

for d in (BACKUP_DIR, PHOTOS_DIR, PHOTOS_TRASH_DIR):
    os.makedirs(d, exist_ok=True)

logging.basicConfig(
    filename=LOG_FILE, level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s", encoding="utf-8"
)


# ============ PDF: КИРИЛЛИЧЕСКИЙ ШРИФТ ============
PDF_FONT_NAME = "Helvetica"
PDF_FONT_BOLD = "Helvetica-Bold"

if HAS_REPORTLAB:
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    def _find_cyrillic_font():
        candidates = [
            # Пользовательские (рядом с программой)
            (os.path.join(BASE_DIR, "DejaVuSans.ttf"),
             os.path.join(BASE_DIR, "DejaVuSans-Bold.ttf")),
            # Windows
            (r"C:\Windows\Fonts\arial.ttf", r"C:\Windows\Fonts\arialbd.ttf"),
            (r"C:\Windows\Fonts\DejaVuSans.ttf", r"C:\Windows\Fonts\DejaVuSans-Bold.ttf"),
            # Linux
            ("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
             "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"),
            ("/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
             "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"),
            # macOS
            ("/Library/Fonts/Arial.ttf", "/Library/Fonts/Arial Bold.ttf"),
            ("/System/Library/Fonts/Supplemental/Arial.ttf",
             "/System/Library/Fonts/Supplemental/Arial Bold.ttf"),
        ]
        for reg, bold in candidates:
            if os.path.exists(reg):
                return reg, (bold if os.path.exists(bold) else reg)
        return None, None

    _reg, _bold = _find_cyrillic_font()
    if _reg:
        try:
            pdfmetrics.registerFont(TTFont("RusFont", _reg))
            pdfmetrics.registerFont(TTFont("RusFont-Bold", _bold))
            PDF_FONT_NAME = "RusFont"
            PDF_FONT_BOLD = "RusFont-Bold"
            logging.info("PDF-шрифт: %s", _reg)
        except Exception as e:
            logging.warning("Не удалось зарегистрировать шрифт для PDF: %s", e)
    else:
        logging.warning("Кириллический TTF-шрифт не найден — PDF будет с квадратиками")


# ============ ТЕМЫ ============
THEMES = {
    "solarized_light": {
        "name": "Solarized Light",
        "bg":        "#fdf6e3",
        "fg":        "#586e75",
        "panel":     "#eee8d5",
        "accent":    "#268bd2",
        "accent_fg": "#fdf6e3",
        "border":    "#d3cbb7",
        "row_alt":   "#f5efdc",
        "success":   "#859900",
        "danger":    "#dc322f",
        "muted":     "#839496",
        "sel_bg":    "#b5d6e0",
        "sel_fg":    "#073642",
        "group_bg":  "#e8e0c8",
    },
    "solarized_dark": {
        "name": "Solarized Dark",
        "bg":        "#002b36",
        "fg":        "#839496",
        "panel":     "#073642",
        "accent":    "#268bd2",
        "accent_fg": "#fdf6e3",
        "border":    "#586e75",
        "row_alt":   "#073642",
        "success":   "#859900",
        "danger":    "#dc322f",
        "muted":     "#657b83",
        "sel_bg":    "#2aa198",
        "sel_fg":    "#fdf6e3",
        "group_bg":  "#0a4652",
    },
    "gruvbox": {
        "name": "Gruvbox Dark",
        "bg":        "#282828",
        "fg":        "#ebdbb2",
        "panel":     "#3c3836",
        "accent":    "#d79921",
        "accent_fg": "#282828",
        "border":    "#504945",
        "row_alt":   "#32302f",
        "success":   "#b8bb26",
        "danger":    "#fb4934",
        "muted":     "#928374",
        "sel_bg":    "#d79921",
        "sel_fg":    "#282828",
        "group_bg":  "#45403d",
    },
    "monokai": {
        "name": "Monokai",
        "bg":        "#272822",
        "fg":        "#f8f8f2",
        "panel":     "#3e3d32",
        "accent":    "#a6e22e",
        "accent_fg": "#272822",
        "border":    "#49483e",
        "row_alt":   "#2e2e28",
        "success":   "#a6e22e",
        "danger":    "#f92672",
        "muted":     "#75715e",
        "sel_bg":    "#75715e",
        "sel_fg":    "#f8f8f2",
        "group_bg":  "#3a3a30",
    },
    "winter": {
        "name": "Зима ❄️",
        "bg":        "#f0f8ff",
        "fg":        "#1a3a5c",
        "panel":     "#e0f0ff",
        "accent":    "#4682b4",
        "accent_fg": "#ffffff",
        "border":    "#b0c8e0",
        "row_alt":   "#e8f4ff",
        "success":   "#2e8b57",
        "danger":    "#cd5c5c",
        "muted":     "#6a8caf",
        "sel_bg":    "#b0d4f1",
        "sel_fg":    "#0a2a4a",
        "group_bg":  "#d0e8f8",
    },
}

def theme_colors():
    # Берем тему из THEMES по ключу из настроек
    theme_key = SETTINGS.get("theme", "solarized_light")
    
    # Если ключа нет в THEMES (например, старый формат "light"/"dark"), 
    # используем solarized_light или solarized_dark по умолчанию
    if theme_key not in THEMES:
        theme_key = "solarized_dark" if theme_key == "dark" else "solarized_light"
    
    theme = THEMES[theme_key]
    
    # Если в теме не задан sel_bg — вычисляем контрастный автоматически
    if "sel_bg" not in theme or not theme.get("sel_bg"):
        theme = dict(theme)  # копируем, чтобы не менять оригинал
        theme["sel_bg"] = _contrast_color(theme.get("panel", "#ffffff"), factor=0.35)
        theme["sel_fg"] = theme.get("fg", "#000000")
        
    return theme


def get_theme():
    """Возвращает словарь активной темы (по ключу из SETTINGS)."""
    key = SETTINGS.get("theme", "solarized_light")
    if key in THEMES:
        return THEMES[key]
    # Совместимость со старыми значениями
    if key == "dark":
        return THEMES["solarized_dark"]
    return THEMES["solarized_light"]

def _contrast_color(hex_color, factor=0.35):
    """
    Возвращает контрастный цвет для выделения.
    Если фон тёмный — делает его светлее, если светлый — темнее.
    """
    hex_color = hex_color.lstrip("#")
    try:
        r, g, b = int(hex_color[0:2], 16), int(hex_color[2:4], 16), int(hex_color[4:6], 16)
    except ValueError:
        return "#cccccc"
        
    # Яркость (0–255)
    brightness = (r * 299 + g * 587 + b * 114) / 1000
    
    if brightness < 128:
        # Тёмный фон → делаем светлее (выделение будет заметным)
        r = min(255, int(r + (255 - r) * factor))
        g = min(255, int(g + (255 - g) * factor))
        b = min(255, int(b + (255 - b) * factor))
    else:
        # Светлый фон → делаем темнее
        r = int(r * (1 - factor))
        g = int(g * (1 - factor))
        b = int(b * (1 - factor))
        
    return f"#{r:02x}{g:02x}{b:02x}"


# ============ СТАТУСЫ ============
DEFAULT_STATUSES = ["в эксплуатации", "не работает", "на складе", "в ремонте", "списано"]

DEFAULT_STATUS_COLORS = {
    "в эксплуатации": "#e6edcf",
    "не работает":    "#f7dedb",
    "в ремонте":      "#f4e9c6",
    "на складе":      "#dcecef",
    "списано":        "#e8e4d7",
}

DEFAULT_STATUS_COLORS_DARK = {
    "в эксплуатации": "#073642",
    "не работает":    "#5c3035",
    "в ремонте":      "#5f5230",
    "на складе":      "#174652",
    "списано":        "#3f4b4e",
}


# ============ НАСТРОЙКИ ============
DEFAULT_SETTINGS = {
    "organization": "Организация",
    "backup_count": 30,
    "backup_on_start": True,
    "backup_enabled": True,
    "backup_interval_value": 1,
    "backup_interval_unit": "hour",   # "minute" | "hour" | "day"
    "theme": "solarized_light",
    "update_holder_on_doc": True,
    "labels_per_row": 3,
    "status_colors": {},
    "custom_statuses": list(DEFAULT_STATUSES),
}


def load_settings():
    if os.path.exists(SETTINGS_FILE):
        try:
            with open(SETTINGS_FILE, "r", encoding="utf-8") as f:
                s = json.load(f)
            for k, v in DEFAULT_SETTINGS.items():
                s.setdefault(k, v)
            # Миграция старых значений темы
            old = s.get("theme", "")
            if old == "dark":
                s["theme"] = "solarized_dark"
            elif old == "light":
                s["theme"] = "solarized_light"
            elif old not in ("solarized_light", "solarized_dark", "gruvbox", "monokai", "winter"):
                # Если тема удалена (dracula, nord, one_dark, github_light)
                s["theme"] = "solarized_light"
            return s
        except Exception:
            pass
    return dict(DEFAULT_SETTINGS)


def save_settings(s):
    with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
        json.dump(s, f, ensure_ascii=False, indent=2)


SETTINGS = load_settings()

# Фоновый планировщик бэкапов
_backup_thread = None
_backup_stop_event = threading.Event()


def get_statuses():
    custom = SETTINGS.get("custom_statuses")
    if custom and isinstance(custom, list) and len(custom) > 0:
        return list(custom)
    return list(DEFAULT_STATUSES)


def _is_dark_theme(theme_key=None):
    """Определяет, тёмная ли тема (по яркости bg)."""
    if theme_key is None:
        theme_key = SETTINGS.get("theme", "solarized_light")
    t = THEMES.get(theme_key) or THEMES["solarized_light"]
    bg = t.get("bg", "#ffffff").lstrip("#")
    try:
        r = int(bg[0:2], 16)
        g = int(bg[2:4], 16)
        b = int(bg[4:6], 16)
        return (0.299 * r + 0.587 * g + 0.114 * b) < 128
    except Exception:
        return False


def get_status_color(status, theme=None):
    """theme: ключ темы ('dracula', 'nord', ...) или None (текущая)."""
    t = THEMES.get(theme or SETTINGS.get("theme", "solarized_light")) or THEMES["solarized_light"]
    is_dark = _is_dark_theme(theme)

    if status == "в эксплуатации":
        return t["panel"]

    user = SETTINGS.get("status_colors", {}).get(status)
    if user:
        return user

    if is_dark:
        return DEFAULT_STATUS_COLORS_DARK.get(status, t["panel"])
    return DEFAULT_STATUS_COLORS.get(status, t["panel"])


# ============ БД ============
def init_db():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()

    # --- items ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            inv_number TEXT NOT NULL,
            name TEXT NOT NULL,
            holder TEXT NOT NULL,
            location TEXT,
            quantity INTEGER NOT NULL DEFAULT 1,
            status TEXT NOT NULL DEFAULT 'в эксплуатации',
            photo TEXT,
            date_added TEXT
        )
    """)

    # --- documents ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS documents (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            number INTEGER NOT NULL UNIQUE,
            date_created TEXT NOT NULL,
            from_holder TEXT,
            to_holder TEXT,
            reason TEXT,
            file_path TEXT,
            items_json TEXT
        )
    """)

    # --- movements ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS movements (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            date TEXT NOT NULL,
            inv_number TEXT,
            item_name TEXT,
            from_holder TEXT,
            to_holder TEXT,
            from_location TEXT,
            to_location TEXT,
            doc_number INTEGER,
            note TEXT
        )
    """)

    # Миграция: добавляем колонки, если их нет
    cur.execute("PRAGMA table_info(movements)")
    mov_cols = [r[1] for r in cur.fetchall()]
    if "from_location" not in mov_cols:
        cur.execute("ALTER TABLE movements ADD COLUMN from_location TEXT")
    if "to_location" not in mov_cols:
        cur.execute("ALTER TABLE movements ADD COLUMN to_location TEXT")

    # --- item_history ---
    cur.execute("""
        CREATE TABLE IF NOT EXISTS item_history (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            item_id INTEGER,
            inv_number TEXT,
            field TEXT,
            old_value TEXT,
            new_value TEXT,
            changed_at TEXT
        )
    """)

    # --- Миграции items ---
    cur.execute("PRAGMA table_info(items)")
    cols = [r[1] for r in cur.fetchall()]
    if "quantity" not in cols:
        cur.execute("ALTER TABLE items ADD COLUMN quantity INTEGER NOT NULL DEFAULT 1")
    if "status" not in cols:
        cur.execute("ALTER TABLE items ADD COLUMN status TEXT NOT NULL DEFAULT 'в эксплуатации'")
    if "photo" not in cols:
        cur.execute("ALTER TABLE items ADD COLUMN photo TEXT")

    # --- Миграция: убираем UNIQUE с inv_number ---
    cur.execute("PRAGMA index_list(items)")
    has_unique_inv = False
    for idx in cur.fetchall():
        idx_name = idx[1]
        is_unique = idx[2]
        if is_unique:
            cur.execute(f"PRAGMA index_info({idx_name})")
            icols = [r[2] for r in cur.fetchall()]
            if icols == ["inv_number"]:
                has_unique_inv = True
                break

    if has_unique_inv:
        logging.info("Миграция: убираем UNIQUE с items.inv_number")
        cur.execute("ALTER TABLE items RENAME TO items_old")
        cur.execute("""
            CREATE TABLE items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                inv_number TEXT NOT NULL,
                name TEXT NOT NULL,
                holder TEXT NOT NULL,
                location TEXT,
                quantity INTEGER NOT NULL DEFAULT 1,
                status TEXT NOT NULL DEFAULT 'в эксплуатации',
                photo TEXT,
                date_added TEXT
            )
        """)
        cur.execute("""
            INSERT INTO items (id, inv_number, name, holder, location,
                               quantity, status, photo, date_added)
            SELECT id, inv_number, name, holder, location,
                   quantity, status, photo, date_added
            FROM items_old
        """)
        cur.execute("DROP TABLE items_old")

    # --- Миграции movements ---
    cur.execute("PRAGMA table_info(movements)")
    mcols = [r[1] for r in cur.fetchall()]
    if "from_location" not in mcols:
        cur.execute("ALTER TABLE movements ADD COLUMN from_location TEXT")
    if "to_location" not in mcols:
        cur.execute("ALTER TABLE movements ADD COLUMN to_location TEXT")

    conn.commit()
    conn.close()


def db_conn():
    conn = sqlite3.connect(DB_NAME)
    # Регистронезависимый поиск для ЛЮБОГО языка (русский, английский, ...).
    # SQLite LOWER() не работает с кириллицей без этого.
    # .casefold() — надёжнее .lower() (обрабатывает ß, İ и т.п.)
    conn.create_function(
        "lower_all", 1,
        lambda s: s.casefold() if isinstance(s, str) else s
    )
    return conn


# ============ БЭКАП ============
def do_backup():
    if not os.path.exists(DB_NAME):
        return
    ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
    dst = os.path.join(BACKUP_DIR, f"inventory_{ts}.db")
    try:
        shutil.copy2(DB_NAME, dst)
        logging.info("Бэкап: %s", dst)
    except Exception as e:
        logging.error("Ошибка бэкапа: %s", e)
        return
    files = sorted(
        [os.path.join(BACKUP_DIR, f) for f in os.listdir(BACKUP_DIR) if f.endswith(".db")],
        key=os.path.getmtime, reverse=True
    )
    keep = SETTINGS.get("backup_count", 30)
    for old in files[keep:]:
        try:
            os.remove(old)
        except Exception:
            pass


def _backup_interval_seconds():
    try:
        val = int(SETTINGS.get("backup_interval_value", 1))
    except (ValueError, TypeError):
        val = 1
    unit = SETTINGS.get("backup_interval_unit", "hour")
    if unit == "minute":
        sec = val * 60
    elif unit == "day":
        sec = val * 86400
    else:
        sec = val * 3600
    return max(60, sec)


def _backup_loop():
    while not _backup_stop_event.is_set():
        interval = _backup_interval_seconds()
        if _backup_stop_event.wait(timeout=interval):
            break
        try:
            do_backup()
        except Exception:
            logging.exception("Ошибка фонового бэкапа")


def start_backup_scheduler():
    global _backup_thread
    stop_backup_scheduler()
    if not SETTINGS.get("backup_enabled", True):
        return
    _backup_stop_event.clear()
    _backup_thread = threading.Thread(target=_backup_loop, daemon=True)
    _backup_thread.start()
    logging.info("Планировщик бэкапа запущен (каждые %d сек)", _backup_interval_seconds())


def stop_backup_scheduler():
    global _backup_thread
    if _backup_thread is not None:
        _backup_stop_event.set()
        try:
            _backup_thread.join(timeout=2)
        except Exception:
            pass
        _backup_thread = None
# ============ ДАННЫЕ ============
def get_items(search="", holder_filter="", status_filter="", location_filter=""):
    conn = db_conn()
    cur = conn.cursor()
    q = """
        SELECT id, inv_number, name, holder, location, quantity, status, date_added
        FROM items WHERE 1=1
    """
    params = []
    if search:
        for w in search.split():
            like = f"%{w.casefold()}%"   
            q += (" AND (lower_all(inv_number) LIKE ? OR lower_all(name) LIKE ? "
                  "OR lower_all(holder) LIKE ? OR lower_all(location) LIKE ? "
                  "OR lower_all(status) LIKE ? OR lower_all(date_added) LIKE ? "
                  "OR CAST(quantity AS TEXT) LIKE ?)")
            params += [like, like, like, like, like, like, like]
    if holder_filter and holder_filter != "Все":
        q += " AND holder = ?"
        params.append(holder_filter)
    if status_filter and status_filter != "Все":
        q += " AND status = ?"
        params.append(status_filter)
    if location_filter and location_filter != "Все":
        q += " AND location = ?"
        params.append(location_filter)
    q += " ORDER BY inv_number, id ASC"
    cur.execute(q, params)
    rows = cur.fetchall()
    conn.close()
    return rows


def get_item_by_id(item_id):
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("""
        SELECT id, inv_number, name, holder, location, quantity, status, photo, date_added
        FROM items WHERE id=?
    """, (item_id,))
    row = cur.fetchone()
    conn.close()
    return row


def find_items_by_inv_name(inv_number, item_name):
    conn = db_conn()
    cur = conn.cursor()
    if item_name:
        cur.execute("""
            SELECT id, inv_number, name, holder, location, quantity, status, photo, date_added
            FROM items WHERE inv_number=? AND name=?
            ORDER BY id
        """, (inv_number, item_name))
    else:
        cur.execute("""
            SELECT id, inv_number, name, holder, location, quantity, status, photo, date_added
            FROM items WHERE inv_number=?
            ORDER BY id
        """, (inv_number,))
    rows = cur.fetchall()
    conn.close()
    return rows


def distinct_values(field):
    conn = db_conn()
    cur = conn.cursor()
    cur.execute(f"SELECT DISTINCT {field} FROM items WHERE {field} IS NOT NULL AND {field} != '' ORDER BY {field}")
    vals = [r[0] for r in cur.fetchall()]
    conn.close()
    return vals


def item_used_in_documents(inv_numbers):
    if not inv_numbers:
        return {}
    inv_set = {str(x).strip() for x in inv_numbers}
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("SELECT number, items_json FROM documents")
    rows = cur.fetchall()
    conn.close()
    result = {inv: [] for inv in inv_set}
    for number, items_json in rows:
        if not items_json:
            continue
        try:
            items = json.loads(items_json)
            for it in items:
                if it and len(it) > 0:
                    inv = str(it[0]).strip()
                    if inv in result and number not in result[inv]:
                        result[inv].append(number)
        except Exception:
            continue
    return result


def next_document_number():
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("SELECT number FROM documents ORDER BY number")
    used = {row[0] for row in cur.fetchall()}
    conn.close()
    n = 1
    while n in used:
        n += 1
    return n


def next_inv_number(prefix="INV-"):
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("SELECT inv_number FROM items WHERE inv_number LIKE ?", (f"{prefix}%",))
    max_n = 0
    for (inv,) in cur.fetchall():
        try:
            n = int(str(inv)[len(prefix):])
            if n > max_n:
                max_n = n
        except (ValueError, TypeError):
            continue
    conn.close()
    return f"{prefix}{max_n + 1:04d}"


def get_documents():
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("""
        SELECT id, number, date_created, from_holder, to_holder, reason, file_path
        FROM documents ORDER BY number
    """)
    rows = cur.fetchall()
    conn.close()
    return rows


def get_movements(limit=500):
    conn = db_conn()
    cur = conn.cursor()
    cur.execute("""
        SELECT id, date, inv_number, item_name, from_holder, to_holder,
               from_location, to_location, doc_number
        FROM movements ORDER BY id DESC LIMIT ?
    """, (limit,))
    rows = cur.fetchall()
    conn.close()
    return rows


# ============ ПЕРЕМЕЩЕНИЕ ============
def move_items(item_ids, new_holder, new_location, status, reason="перемещение", note=""):
    conn = db_conn()
    cur = conn.cursor()
    moved = 0
    errors = 0
    now = datetime.now().strftime("%d.%m.%Y %H:%M")
    for item_id in item_ids:
        try:
            cur.execute("""
                SELECT inv_number, name, holder, location
                FROM items WHERE id=?
            """, (item_id,))
            row = cur.fetchone()
            if not row:
                errors += 1
                continue
            inv, name, old_holder, old_location = row
            cur.execute("""
                UPDATE items SET holder=?, location=?, status=?
                WHERE id=?
            """, (new_holder, new_location, status, item_id))
            extra = ""
            if old_location and new_location and old_location != new_location:
                extra = f" | {old_location} → {new_location}"
            if note:
                extra += f" | {note}"
            cur.execute("""
                INSERT INTO movements (date, inv_number, item_name, from_holder,
                                       to_holder, from_location, to_location,
                                       doc_number, note)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (now, inv, name, old_holder, new_holder,
                  old_location or "—", new_location or "—", 0,
                  f"{reason}{extra}"))
            moved += 1
        except Exception:
            logging.exception("Ошибка перемещения id=%s", item_id)
            errors += 1
    conn.commit()
    conn.close()
    return moved, errors


def log_item_change(item_id, inv_number, field, old_value, new_value):
    if str(old_value) == str(new_value):
        return
    try:
        conn = db_conn()
        conn.execute("""
            INSERT INTO item_history (item_id, inv_number, field, old_value, new_value, changed_at)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (item_id, inv_number, field,
              "" if old_value is None else str(old_value),
              "" if new_value is None else str(new_value),
              datetime.now().strftime("%d.%m.%Y %H:%M")))
        conn.commit()
        conn.close()
    except Exception:
        logging.exception("Ошибка записи истории позиции id=%s", item_id)


# ============ EXCEL: НАКЛАДНАЯ ============
def create_transfer_document(items, filename, doc_number, from_holder="",
                             to_holder="", reason="перемещение", organization=""):
    wb = Workbook()
    ws = wb.active
    ws.title = "Накладная"
    thin = Side(border_style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left = Alignment(horizontal="left", vertical="center", wrap_text=True)
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF", size=11)

    if organization:
        ws.merge_cells("A1:G1")
        ws["A1"] = organization
        ws["A1"].font = Font(bold=True, size=10)
        ws["A1"].alignment = center

    ws.merge_cells("A2:G2")
    ws["A2"] = "НАКЛАДНАЯ НА ПЕРЕМЕЩЕНИЕ ОБЪЕКТОВ ОСНОВНЫХ СРЕДСТВ"
    ws["A2"].font = Font(bold=True, size=13)
    ws["A2"].alignment = center

    ws.merge_cells("A3:G3")
    ws["A3"] = f"Дата: {datetime.now().strftime('%d.%m.%Y')}    Накладная № {doc_number}"
    ws["A3"].alignment = center

    labels = [("A5", "От кого (ФИО):", from_holder),
              ("A6", "Кому (ФИО):", to_holder),
              ("A7", "Основание:", reason)]
    for cell, label, val in labels:
        ws[cell] = label
        ws[cell].font = Font(bold=True)
        ws[cell].alignment = Alignment(vertical="center")
        row = int(cell[1:])
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
        c = ws.cell(row=row, column=2, value=val)
        c.border = border
        c.alignment = Alignment(vertical="center", wrap_text=False)

    headers = ["№", "Инв. номер", "Наименование", "За кем числится",
               "Местонахождение", "Кол-во", "Ед."]
    row_start = 9
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=row_start, column=col, value=h)
        c.font = header_font
        c.alignment = center
        c.border = border
        c.fill = header_fill

    r = row_start + 1
    total_qty = 0
    for idx, item in enumerate(items, start=1):
        inv, name, holder, location, qty = item
        total_qty += qty
        values = [idx, inv, name, holder, location, qty, "шт."]
        for col, v in enumerate(values, start=1):
            c = ws.cell(row=r, column=col, value=v)
            c.border = border
            c.alignment = center if col in (1, 2, 6, 7) else left
        r += 1

    ws.cell(row=r, column=1, value="Итого:").font = Font(bold=True)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    ws.cell(row=r, column=6, value=total_qty).font = Font(bold=True)
    ws.cell(row=r, column=6).alignment = center
    for col in range(1, 8):
        ws.cell(row=r, column=col).border = border

    r += 2
    ws.cell(row=r, column=1, value="Сдал:").font = Font(bold=True)
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    ws.cell(row=r, column=2, value="_______________ /_______________/").alignment = center

    ws.cell(row=r, column=5, value="Принял:").font = Font(bold=True)
    ws.merge_cells(start_row=r, start_column=6, end_row=r, end_column=7)
    ws.cell(row=r, column=6, value="_______________ /_______________/").alignment = center

    widths = [22, 15, 30, 25, 20, 8, 6]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = w

    ws.print_area = f"A1:G{r}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(filename)


# ============ EXCEL: БИРКИ ============
def create_labels_document(items, filename, per_row=3, copies_per_item=1, label_mode="full"):
    """
    items: список (inv, name, holder, location, qty)
    per_row: бирок в ряд
    copies_per_item: сколько копий бирки на одну позицию (0 = по qty)
    label_mode:
        "number"                  — только номер            → 1 строка
        "number_location"         — номер + кабинет         → 2 строки
        "number_holder"           — номер + ФИО             → 2 строки
        "number_holder_location"  — номер + ФИО + кабинет   → 3 строки
        "full"                    — то же, что number_holder_location
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Номера"

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = 9
    ws.page_margins.left = 0.35
    ws.page_margins.right = 0.35
    ws.page_margins.top = 0.35
    ws.page_margins.bottom = 0.35

    thin = Side(border_style="thin", color="888888")
    box_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    num_font   = Font(bold=True, size=14, name="Arial")
    mid_font   = Font(size=11, name="Arial")
    small_font = Font(size=11, name="Arial", color="333333")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Ширины колонок (сетка из per_row бирок, каждая — 3 колонки)
    col_widths = []
    for _ in range(per_row):
        col_widths += [1.2, 17, 1.2]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    # Сколько строк занимает одна бирка (зависит от режима)
    def _label_lines(mode):
        if mode == "number":
            return 1
        if mode in ("number_location", "number_holder"):
            return 2
        return 3  # number_holder_location / full

    rows_per_label = _label_lines(label_mode)
    row_gap = 0
    top_gap = 1
    row = top_gap

    def write_label(start_row, start_col, item):
        inv, name, holder, location, qty = item

        # --- Рамка: только на rows_per_label строк, 3 колонки ---
        for rr in range(start_row, start_row + rows_per_label):
            for cc in range(start_col, start_col + 3):
                ws.cell(row=rr, column=cc).border = box_border

        # --- Строка 1: НОМЕР (всегда) ---
        ws.merge_cells(start_row=start_row, start_column=start_col,
                       end_row=start_row, end_column=start_col + 2)
        c = ws.cell(row=start_row, column=start_col,
                    value=(str(inv).strip() if inv is not None else ""))
        c.font = num_font
        c.alignment = center

        # --- Строки 2–3: по режиму ---
        if label_mode == "number":
            return

        if label_mode == "number_location":
            line2 = str(location).strip() if location is not None else ""
            ws.merge_cells(start_row=start_row + 1, start_column=start_col,
                           end_row=start_row + 1, end_column=start_col + 2)
            c = ws.cell(row=start_row + 1, column=start_col, value=line2)
            c.font = mid_font
            c.alignment = center
            return

        if label_mode == "number_holder":
            line2 = str(holder).strip() if holder is not None else ""
            ws.merge_cells(start_row=start_row + 1, start_column=start_col,
                           end_row=start_row + 1, end_column=start_col + 2)
            c = ws.cell(row=start_row + 1, column=start_col, value=line2)
            c.font = mid_font
            c.alignment = center
            return

        # number_holder_location / full: 3 строки
        line2 = str(holder).strip() if holder is not None else ""
        line3 = str(location).strip() if location is not None else ""

        ws.merge_cells(start_row=start_row + 1, start_column=start_col,
                       end_row=start_row + 1, end_column=start_col + 2)
        c = ws.cell(row=start_row + 1, column=start_col, value=line2)
        c.font = mid_font
        c.alignment = center

        ws.merge_cells(start_row=start_row + 2, start_column=start_col,
                       end_row=start_row + 2, end_column=start_col + 2)
        c = ws.cell(row=start_row + 2, column=start_col, value=line3)
        c.font = small_font
        c.alignment = center

    # --- Разворачиваем список с учётом копий ---
    expanded = []
    for it in items:
        inv, name, holder, location, qty = it
        try:
            q = int(qty) if qty else 1
        except (ValueError, TypeError):
            q = 1
        n = copies_per_item if (copies_per_item and copies_per_item > 0) else q
        for _ in range(n):
            expanded.append(it)

    # --- Рисуем бирки ---
    idx = 0
    for item in expanded:
        col_in_row = idx % per_row
        if col_in_row == 0 and idx > 0:
            row += rows_per_label + row_gap
        start_col = col_in_row * 3 + 1
        write_label(row, start_col, item)
        idx += 1

    # --- Высоты строк ---
    total_rows = row + rows_per_label + 1
    for r in range(1, total_rows):
        ws.row_dimensions[r].height = 14
    # Первая строка каждой бирки — выше (там номер)
    for r in range(top_gap, total_rows, rows_per_label + row_gap):
        ws.row_dimensions[r].height = 20
        if rows_per_label >= 2:
            ws.row_dimensions[r + 1].height = 16
        if rows_per_label >= 3:
            ws.row_dimensions[r + 2].height = 14

    wb.save(filename)


# ============ EXCEL: ШАБЛОН ============
def create_import_template(filename):
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = Workbook()
    ws = wb.active
    ws.title = "Импорт"

    headers = ["Инв. номер", "Наименование", "За кем числится",
               "Местонахождение", "Кол-во", "Статус"]
    header_fill = PatternFill("solid", fgColor="4472C4")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = header_font
        c.fill = header_fill
        c.alignment = center
        c.border = border

    examples = [
        ("INV-0001", "Принтер HP LaserJet", "Иванов В.А.", "Каб. 305", 1, "в эксплуатации"),
        ("INV-0002", "Монитор Dell 24\"", "Иванов В.А.", "Каб. 305", 1, "в эксплуатации"),
        ("", "", "", "", "", ""),
    ]
    hint_font = Font(italic=True, color="888888")
    for r_idx, row in enumerate(examples, start=2):
        for c_idx, val in enumerate(row, start=1):
            c = ws.cell(row=r_idx, column=c_idx, value=val)
            c.font = hint_font
            c.border = border

    widths = [18, 40, 25, 20, 10, 18]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = w

    statuses = get_statuses()
    if statuses:
        dv = DataValidation(type="list",
                            formula1='"' + ",".join(statuses) + '"',
                            allow_blank=True,
                            showDropDown=False)
        dv.error = "Выберите статус из списка"
        dv.errorTitle = "Недопустимый статус"
        dv.prompt = "Выберите статус из списка"
        dv.promptTitle = "Статус"
        ws.add_data_validation(dv)
        dv.add("F2:F1000")

    ws.cell(row=6, column=1, value="Заполните строки начиная с 2-й. "
            "Примеры выше можно удалить. Статус выбирается из выпадающего списка (столбец F)."
            ).font = Font(italic=True, color="666666")

    wb.save(filename)


# ============ EXCEL: ЭКСПОРТ ============
def export_inventory(items, filename):
    wb = Workbook()
    ws = wb.active
    ws.title = "Инвентарь"
    headers = ["№", "Инв. номер", "Наименование", "За кем числится",
               "Местонахождение", "Кол-во", "Статус", "Дата добавления"]
    for col, h in enumerate(headers, start=1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="4472C4")
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = Border(left=Side(style="thin"), right=Side(style="thin"),
                          top=Side(style="thin"), bottom=Side(style="thin"))
    r = 2
    for idx, row in enumerate(items, start=1):
        # row: (id, inv_number, name, holder, location, qty, status, date)
        values = [idx] + list(row[1:])
        for col, v in enumerate(values, start=1):
            c = ws.cell(row=r, column=col, value=v)
            c.border = Border(left=Side(style="thin"), right=Side(style="thin"),
                              top=Side(style="thin"), bottom=Side(style="thin"))
        r += 1
    for i, w in enumerate([5, 15, 35, 25, 20, 8, 15, 15], start=1):
        ws.column_dimensions[chr(64 + i)].width = w
    wb.save(filename)


# ============ PDF: ЭКСПОРТ ============
def export_inventory_pdf(items, filename, title="Инвентарь"):
    if not HAS_REPORTLAB:
        raise RuntimeError(
            "Для экспорта в PDF установите reportlab:\n\n"
            "    pip install reportlab"
        )
    doc = SimpleDocTemplate(
        filename, pagesize=landscape(A4),
        leftMargin=10*mm, rightMargin=10*mm,
        topMargin=10*mm, bottomMargin=10*mm,
        title=title,
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "TitleRus", parent=styles["Title"], fontSize=14, leading=18,
        fontName=PDF_FONT_BOLD,
    )
    cell_style = ParagraphStyle(
        "CellRus", parent=styles["Normal"], fontSize=8, leading=10,
        fontName=PDF_FONT_NAME,
    )
    header_style = ParagraphStyle(
        "HeadRus", parent=styles["Normal"], fontSize=8, leading=10,
        textColor=rl_colors.white, fontName=PDF_FONT_BOLD,
    )

    story = []
    story.append(Paragraph(title, title_style))
    story.append(Paragraph(
        f"Дата: {datetime.now().strftime('%d.%m.%Y %H:%M')}    "
        f"Всего позиций: {len(items)}", cell_style))
    story.append(Spacer(1, 4*mm))

    headers = ["№", "Инв. номер", "Наименование", "За кем числится",
               "Местонахождение", "Кол-во", "Статус", "Дата"]
    data = [[Paragraph(h, header_style) for h in headers]]
    for idx, row in enumerate(items, start=1):
        inv = row[1] if len(row) > 1 else ""
        name = row[2] if len(row) > 2 else ""
        holder = row[3] if len(row) > 3 else ""
        location = row[4] if len(row) > 4 else ""
        qty = row[5] if len(row) > 5 else ""
        status = row[6] if len(row) > 6 else ""
        date = row[7] if len(row) > 7 else ""
        data.append([
            Paragraph(str(idx), cell_style),
            Paragraph(str(inv or ""), cell_style),
            Paragraph(str(name or ""), cell_style),
            Paragraph(str(holder or ""), cell_style),
            Paragraph(str(location or ""), cell_style),
            Paragraph(str(qty or ""), cell_style),
            Paragraph(str(status or ""), cell_style),
            Paragraph(str(date or ""), cell_style),
        ])

    col_widths = [10*mm, 25*mm, 70*mm, 40*mm, 35*mm, 15*mm, 30*mm, 22*mm]
    table = Table(data, colWidths=col_widths, repeatRows=1)
    table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor("#4472C4")),
        ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
        ("GRID", (0, 0), (-1, -1), 0.3, rl_colors.HexColor("#999999")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1),
         [rl_colors.white, rl_colors.HexColor("#f2f2f2")]),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
    ]))
    story.append(table)
    doc.build(story)

def create_transfer_document_pdf(items, filename, doc_number, from_holder="",
                                 to_holder="", reason="перемещение", organization=""):
    """PDF-версия накладной на перемещение."""
    if not HAS_REPORTLAB:
        raise RuntimeError(
            "Для экспорта в PDF установите reportlab:\n\n"
            "    pip install reportlab"
        )

    doc = SimpleDocTemplate(
        filename, pagesize=A4,
        leftMargin=15*mm, rightMargin=15*mm,
        topMargin=15*mm, bottomMargin=15*mm,
        title=f"Накладная № {doc_number}",
    )

    styles = getSampleStyleSheet()
    org_style = ParagraphStyle(
        "OrgRus", parent=styles["Normal"], fontSize=10, leading=12,
        fontName=PDF_FONT_BOLD, alignment=1,
    )
    title_style = ParagraphStyle(
        "TitleRus", parent=styles["Title"], fontSize=13, leading=16,
        fontName=PDF_FONT_BOLD, alignment=1,
    )
    sub_style = ParagraphStyle(
        "SubRus", parent=styles["Normal"], fontSize=10, leading=12,
        fontName=PDF_FONT_NAME, alignment=1,
    )
    label_style = ParagraphStyle(
        "LabelRus", parent=styles["Normal"], fontSize=9, leading=12,
        fontName=PDF_FONT_BOLD,
    )
    cell_style = ParagraphStyle(
        "CellRus", parent=styles["Normal"], fontSize=9, leading=11,
        fontName=PDF_FONT_NAME,
    )
    header_style = ParagraphStyle(
        "HeadRus", parent=styles["Normal"], fontSize=9, leading=11,
        textColor=rl_colors.white, fontName=PDF_FONT_BOLD, alignment=1,
    )

    story = []

    if organization:
        story.append(Paragraph(organization, org_style))
        story.append(Spacer(1, 3*mm))

    story.append(Paragraph(
        "НАКЛАДНАЯ НА ПЕРЕМЕЩЕНИЕ ОБЪЕКТОВ ОСНОВНЫХ СРЕДСТВ",
        title_style))
    story.append(Spacer(1, 2*mm))
    story.append(Paragraph(
        f"Дата: {datetime.now().strftime('%d.%m.%Y')}    Накладная № {doc_number}",
        sub_style))
    story.append(Spacer(1, 6*mm))

    # Шапка
    header_rows = [
        ["От кого (ФИО):", from_holder or "—"],
        ["Кому (ФИО):", to_holder or "—"],
        ["Основание:", reason or "—"],
    ]
    header_data = [
        [Paragraph(k, label_style), Paragraph(v, cell_style)]
        for k, v in header_rows
    ]
    header_tbl = Table(header_data, colWidths=[40*mm, 140*mm])
    header_tbl.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.3, rl_colors.HexColor("#999999")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("BACKGROUND", (0, 0), (0, -1), rl_colors.HexColor("#f2f2f2")),
        ("LEFTPADDING", (0, 0), (-1, -1), 4),
        ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]))
    story.append(header_tbl)
    story.append(Spacer(1, 6*mm))

    # Таблица позиций
    headers = ["№", "Инв. номер", "Наименование", "За кем числится",
               "Местонахождение", "Кол-во", "Ед."]
    data = [[Paragraph(h, header_style) for h in headers]]

    total_qty = 0
    for idx, item in enumerate(items, start=1):
        inv, name, holder, location, qty = item
        total_qty += qty
        data.append([
            Paragraph(str(idx), cell_style),
            Paragraph(str(inv or ""), cell_style),
            Paragraph(str(name or ""), cell_style),
            Paragraph(str(holder or ""), cell_style),
            Paragraph(str(location or ""), cell_style),
            Paragraph(str(qty), cell_style),
            Paragraph("шт.", cell_style),
        ])

    # Итого
    data.append([
        Paragraph("Итого:", header_style),
        Paragraph("", header_style),
        Paragraph("", header_style),
        Paragraph("", header_style),
        Paragraph("", header_style),
        Paragraph(str(total_qty), header_style),
        Paragraph("", header_style),
    ])

    col_widths = [10*mm, 30*mm, 65*mm, 35*mm, 35*mm, 15*mm, 10*mm]
    table = Table(data, colWidths=col_widths, repeatRows=1)
    style_cmds = [
        ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor("#4472C4")),
        ("TEXTCOLOR", (0, 0), (-1, 0), rl_colors.white),
        ("GRID", (0, 0), (-1, -1), 0.3, rl_colors.HexColor("#999999")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (0, 0), (0, -1), "CENTER"),
        ("ALIGN", (1, 1), (1, -1), "CENTER"),
        ("ALIGN", (5, 1), (6, -1), "CENTER"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -2),
         [rl_colors.white, rl_colors.HexColor("#f2f2f2")]),
        ("BACKGROUND", (0, -1), (-1, -1), rl_colors.HexColor("#e0e0e0")),
        ("LEFTPADDING", (0, 0), (-1, -1), 3),
        ("RIGHTPADDING", (0, 0), (-1, -1), 3),
        ("TOPPADDING", (0, 0), (-1, -1), 3),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
    ]
    table.setStyle(TableStyle(style_cmds))
    story.append(table)
    story.append(Spacer(1, 10*mm))

    # Подписи
    sign_data = [
        [Paragraph("Сдал:", label_style),
         Paragraph("_______________ /_______________/", cell_style),
         Paragraph("Принял:", label_style),
         Paragraph("_______________ /_______________/", cell_style)],
    ]
    sign_tbl = Table(sign_data, colWidths=[18*mm, 65*mm, 18*mm, 65*mm])
    sign_tbl.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
    ]))
    story.append(sign_tbl)

    doc.build(story)


# ============ ИМПОРТ ============
def import_inventory(filename):
    wb = load_workbook(filename)
    ws = wb.active
    rows = list(ws.iter_rows(min_row=2, values_only=True))
    conn = db_conn()
    cur = conn.cursor()
    added = dup = errors = 0
    for row in rows:
        if not row or not row[0]:
            continue
        try:
            inv = str(row[0]).strip()
            name = str(row[1]).strip() if len(row) > 1 and row[1] else ""
            holder = str(row[2]).strip() if len(row) > 2 and row[2] else ""
            location = str(row[3]).strip() if len(row) > 3 and row[3] else ""
            qty = 1
            if len(row) > 4 and row[4] not in (None, ""):
                try:
                    qty = int(row[4])
                except (ValueError, TypeError):
                    qty = 1
            status = str(row[5]).strip() if len(row) > 5 and row[5] else "в эксплуатации"
            if not inv or not name or not holder:
                errors += 1
                continue
            cur.execute("""
                INSERT INTO items (inv_number, name, holder, location, quantity, status, date_added)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (inv, name, holder, location, qty, status,
                  datetime.now().strftime("%d.%m.%Y")))
            added += 1
        except sqlite3.IntegrityError:
            dup += 1
        except Exception:
            logging.exception("Импорт: ошибка строки")
            errors += 1
    conn.commit()
    conn.close()
    return added, dup, errors


def import_csv(filename):
    import csv
    conn = db_conn()
    cur = conn.cursor()
    added = dup = errors = 0
    try:
        with open(filename, "r", encoding="utf-8-sig", newline="") as f:
            sample = f.read(2048)
            f.seek(0)
            delim = ";" if sample.count(";") > sample.count(",") else ","
            reader = csv.reader(f, delimiter=delim)
            rows = list(reader)
    except Exception as e:
        conn.close()
        raise e
    for row in rows[1:]:
        if not row or not row[0].strip():
            continue
        try:
            inv = row[0].strip()
            name = row[1].strip() if len(row) > 1 else ""
            holder = row[2].strip() if len(row) > 2 else ""
            location = row[3].strip() if len(row) > 3 else ""
            qty = 1
            if len(row) > 4 and row[4].strip():
                try:
                    qty = int(row[4])
                except ValueError:
                    qty = 1
            status = row[5].strip() if len(row) > 5 and row[5].strip() else "в эксплуатации"
            if not inv or not name or not holder:
                errors += 1
                continue
            cur.execute("""
                INSERT INTO items (inv_number, name, holder, location, quantity, status, date_added)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (inv, name, holder, location, qty, status,
                  datetime.now().strftime("%d.%m.%Y")))
            added += 1
        except sqlite3.IntegrityError:
            dup += 1
        except Exception:
            logging.exception("CSV импорт: ошибка строки")
            errors += 1
    conn.commit()
    conn.close()
    return added, dup, errors


# ============ ГРУППОВОЕ ДОБАВЛЕНИЕ ============
def bulk_add_items(common, rows):
    conn = db_conn()
    cur = conn.cursor()
    added = dup = errors = 0
    errors_detail = []
    for inv, name in rows:
        inv = (inv or "").strip()
        name = (name or "").strip()
        if not inv or not name:
            errors += 1
            errors_detail.append(f"Пустой номер или наименование: {inv or '?'}")
            continue
        try:
            cur.execute("""
                INSERT INTO items (inv_number, name, holder, location, quantity, status, date_added)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (inv, name, common["holder"], common["location"],
                  common["quantity"], common["status"],
                  datetime.now().strftime("%d.%m.%Y")))
            added += 1
        except sqlite3.IntegrityError:
            dup += 1
            errors_detail.append(f"Дубликат: {inv}")
        except Exception as e:
            errors += 1
            errors_detail.append(f"{inv}: {e}")
    conn.commit()
    conn.close()
    return added, dup, errors, errors_detail


# ============ УТИЛИТЫ ОКНА ============
def set_window_icon(win):
    icon_file = resource_path("icon.ico")
    if os.path.exists(icon_file):
        try:
            win.iconbitmap(icon_file)
        except Exception:
            pass


def center_window(win, parent=None):
    win.update_idletasks()
    # Если окно скрыто (withdraw), размеры могут быть 1x1 — берём из geometry
    w = win.winfo_width()
    h = win.winfo_height()
    if w <= 1 or h <= 1:
        try:
            geom = win.geometry()  # "1500x850+100+100"
            if "x" in geom:
                size_part = geom.split("+")[0]
                w_str, h_str = size_part.split("x")
                w = int(w_str)
                h = int(h_str)
        except Exception:
            w = win.winfo_reqwidth()
            h = win.winfo_reqheight()
    if parent is not None and parent.winfo_exists():
        px = parent.winfo_rootx()
        py = parent.winfo_rooty()
        pw = parent.winfo_width()
        ph = parent.winfo_height()
        if pw <= 1 or ph <= 1:
            sw = win.winfo_screenwidth()
            sh = win.winfo_screenheight()
            x = (sw - w) // 2
            y = (sh - h) // 2
        else:
            x = px + (pw - w) // 2
            y = py + (ph - h) // 2
    else:
        sw = win.winfo_screenwidth()
        sh = win.winfo_screenheight()
        x = (sw - w) // 2
        y = (sh - h) // 2
    if x < 0:
        x = 0
    if y < 0:
        y = 0
    win.geometry(f"+{x}+{y}")
    set_window_icon(win)


def bind_escape(win):
    win.bind("<Escape>", lambda e: win.destroy())


def open_webbrowser(url):
    threading.Thread(target=webbrowser.open, args=(url,), daemon=True).start()

def open_help_file():
    """Открывает файл справки рядом с программой."""
    candidates = [
        resource_path("help.html"),
        os.path.join(BASE_DIR, "help.html"),
        resource_path("help.txt"),
        os.path.join(BASE_DIR, "help.txt"),
        resource_path("help.pdf"),
        os.path.join(BASE_DIR, "help.pdf"),
    ]
    for path in candidates:
        if os.path.exists(path):
            try:
                if path.lower().endswith(".html"):
                    webbrowser.open(f"file:///{path.replace(os.sep, '/')}")
                elif path.lower().endswith(".pdf"):
                    os.startfile(path) if os.name == "nt" else webbrowser.open(f"file:///{path}")
                else:
                    if os.name == "nt":
                        os.startfile(path)
                    else:
                        webbrowser.open(f"file:///{path}")
                return
            except Exception as e:
                logging.exception("Не удалось открыть справку: %s", path)
                messagebox.showerror("Ошибка", f"Не удалось открыть справку:\n{path}\n\n{e}")
                return
    messagebox.showinfo(
        "Справка не найдена",
        "Файл справки (help.html или help.txt) не найден рядом с программой.\n\n"
        "Положите файл help.html в папку с программой."
    )


# ============ АВТОДОПОЛНЕНИЕ ============
class AutocompleteEntry(tk.Entry):
    """Entry с автодополнением из списка значений."""

    def __init__(self, master, values_getter, **kwargs):
        super().__init__(master, **kwargs)
        self._values_getter = values_getter
        self._popup = None
        self._listbox = None
        self.bind("<KeyRelease>", self._on_key_release)
        self.bind("<Down>", self._on_down)
        self.bind("<Up>", self._on_up)
        self.bind("<Return>", self._on_return)
        self.bind("<Escape>", self._hide_popup)
        self.bind("<FocusOut>", lambda e: self.after(100, self._hide_popup))
        self.bind("<Tab>", lambda e: self._hide_popup())

    def _values(self):
        try:
            return list(self._values_getter() or [])
        except Exception:
            return []

    def _on_key_release(self, event):
        if event.keysym in ("Down", "Up", "Return", "Escape", "Tab"):
            return
        text = self.get().strip()
        values = self._values()
        if not text:
            self._hide_popup()
            return
        matches = [v for v in values if text.lower() in str(v).lower()]
        if not matches:
            self._hide_popup()
            return
        self._show_popup(matches[:20])

    def _show_popup(self, matches):
        if self._popup is not None and self._popup.winfo_exists():
            self._listbox.delete(0, "end")
            for m in matches:
                self._listbox.insert("end", m)
            return
        self._popup = tk.Toplevel(self)
        self._popup.wm_overrideredirect(True)
        self._popup.attributes("-topmost", True)
        self._listbox = tk.Listbox(self._popup, height=min(8, len(matches)),
                                   exportselection=False)
        for m in matches:
            self._listbox.insert("end", m)
        self._listbox.pack(fill="both", expand=True)
        self._listbox.bind("<<ListboxSelect>>", self._on_select)
        self._listbox.bind("<Return>", self._on_select)
        self._listbox.bind("<Double-Button-1>", self._on_select)
        self._position_popup()

    def _position_popup(self):
        if not self._popup or not self._popup.winfo_exists():
            return
        x = self.winfo_rootx()
        y = self.winfo_rooty() + self.winfo_height()
        w = self.winfo_width()
        h = min(8, self._listbox.size()) * 20 + 4
        self._popup.geometry(f"{w}x{h}+{x}+{y}")

    def _on_select(self, event=None):
        if not self._listbox:
            return
        sel = self._listbox.curselection()
        if not sel:
            return
        value = self._listbox.get(sel[0])
        self.delete(0, "end")
        self.insert(0, value)
        self._hide_popup()
        self.icursor("end")
        self.event_generate("<<AutocompleteSelected>>")

    def _on_down(self, event):
        if self._listbox and self._popup and self._popup.winfo_exists():
            if self._listbox.size() > 0:
                self._listbox.selection_clear(0, "end")
                self._listbox.selection_set(0)
                self._listbox.activate(0)
                self._listbox.focus_set()
            return "break"

    def _on_up(self, event):
        if self._listbox and self._popup and self._popup.winfo_exists():
            self._hide_popup()
            return "break"

    def _on_return(self, event):
        if self._listbox and self._popup and self._popup.winfo_exists():
            self._on_select()
            return "break"

    def _hide_popup(self, event=None):
        if self._popup is not None:
            try:
                self._popup.destroy()
            except Exception:
                pass
            self._popup = None
            self._listbox = None
# ============ О ПРОГРАММЕ ============
def show_about(parent):
    c = theme_colors()
    dlg = tk.Toplevel(parent)
    dlg.title("О программе")
    # ... (заголовок, версия, автор) ...

    tk.Label(dlg, text="О программе / связь:",
             font=("Segoe UI", 10, "bold"),
             bg=c["bg"], fg=c["fg"]).pack(anchor="w", padx=20)

    frame = tk.Frame(dlg, bg=c["bg"])
    frame.pack(fill="both", expand=True, padx=20, pady=(5, 10))
    txt = tk.Text(frame, height=15, wrap="word", font=("Segoe UI Emoji", 9),
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  highlightthickness=1, highlightbackground=c["border"])
    sb = tk.Scrollbar(frame, command=txt.yview)
    txt.configure(yscrollcommand=sb.set)
    txt.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")

    # === СЕЗОННЫЙ СИМВОЛ ===
    def _get_bullet_char():
        now = datetime.now()
        m, d = now.month, now.day
        if (m == 12 and d >= 1) or (m == 1) or (m == 2) or (m == 3 and d <= 1):
            return "❄"
        return "🐱"

    bullet = _get_bullet_char()

    if CHANGELOG:
        for i, line in enumerate(CHANGELOG):
            if not line.strip():
                txt.insert("end-1c", "\n")
                continue
            if line.lower().startswith("telegram:"):
                label, handle = line.split(":", 1)
                handle = handle.strip()
                username = handle.lstrip("@")
                url = f"https://t.me/{username}"
                tag = f"telegram_link_{i}"
                txt.insert("end-1c", f"{bullet} {label}: ")
                link_start = txt.index("end-1c")
                display = handle if len(handle) <= 50 else handle[:47] + "…"
                txt.insert("end-1c", display)
                link_end = txt.index("end-1c")
                txt.tag_add(tag, link_start, link_end)
                txt.tag_configure(tag, foreground=c["accent"], underline=True)
                txt.tag_bind(tag, "<Button-1>",
                             lambda event, link=url: open_webbrowser(link))
                txt.tag_bind(tag, "<Enter>", lambda event: txt.configure(cursor="hand2"))
                txt.tag_bind(tag, "<Leave>", lambda event: txt.configure(cursor=""))
                txt.insert("end-1c", "\n\n")
            else:
                txt.insert("end-1c", f"{bullet} {line}\n\n")
    else:
        txt.insert("end-1c", "—")
    txt.configure(state="disabled")

    tk.Button(dlg, text="Закрыть", command=dlg.destroy, width=15,
              bg=c["accent"], fg=c["accent_fg"], relief="flat",
              font=("Segoe UI", 10, "bold"), cursor="hand2").pack(pady=(0, 20))

    center_window(dlg, parent)


# ============ ДИАЛОГ СТАТУСОВ ============
class StatusColorsDialog(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("Статусы и цвета")
        self.geometry("620x620")
        c = theme_colors()
        self.configure(bg=c["bg"])
        self.transient(parent)
        self.grab_set()
        bind_escape(self)

        tk.Label(self, text="Статусы и цвета подсветки",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 14, "bold")).pack(pady=(15, 5))
        tk.Label(self,
                 text="Переименуй, добавь, удали или выбери цвет для каждого статуса",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 9, "italic")).pack(pady=(0, 10))

        self.rows_data = []
        theme = SETTINGS.get("theme", "solarized_light")
        for s in get_statuses():
            self.rows_data.append({
                "orig": s,
                "name": s,
                "color": SETTINGS.get("status_colors", {}).get(s) or get_status_color(s, theme),
            })

        container = tk.Frame(self, bg=c["bg"])
        container.pack(fill="both", expand=True, padx=15)

        canvas = tk.Canvas(container, bg=c["bg"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(container, orient="vertical", command=canvas.yview)
        self.rows_frame = tk.Frame(canvas, bg=c["bg"])

        self.rows_frame.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=self.rows_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        self.row_widgets = []
        for idx in range(len(self.rows_data)):
            self._make_row(idx)

        add_frame = tk.Frame(self, bg=c["bg"])
        add_frame.pack(fill="x", padx=15, pady=(8, 4))
        tk.Button(add_frame, text="+ Добавить статус", command=self.add_row,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=12, pady=6, font=("Segoe UI", 10),
                  cursor="hand2").pack(side="left")

        btns = tk.Frame(self, bg=c["bg"])
        btns.pack(pady=15)
        tk.Button(btns, text="Сохранить", command=self.save_all,
                  bg=c["success"], fg="#fff", relief="flat", bd=0,
                  padx=25, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2").pack(side="left", padx=5)
        tk.Button(btns, text="Сбросить к стандартным", command=self.reset_all,
                  bg=c["danger"], fg="#fff", relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10),
                  cursor="hand2").pack(side="left", padx=5)
        tk.Button(btns, text="Отмена", command=self.destroy,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10),
                  cursor="hand2").pack(side="left", padx=5)

        center_window(self, parent)

    def _rebuild_rows(self):
        for w in self.row_widgets:
            w["frame"].destroy()
        self.row_widgets.clear()
        for idx in range(len(self.rows_data)):
            self._make_row(idx)

    def _make_row(self, idx):
        c = theme_colors()
        item = self.rows_data[idx]
        row = tk.Frame(self.rows_frame, bg=c["bg"])
        row.pack(fill="x", pady=4)

        name_var = tk.StringVar(value=item["name"])
        entry = tk.Entry(row, textvariable=name_var, width=24,
                         bg=c["panel"], fg=c["fg"], relief="flat",
                         highlightthickness=1, highlightbackground=c["border"],
                         font=("Segoe UI", 10))
        entry.pack(side="left", padx=(0, 8), ipady=3)

        color_btn = tk.Button(row, text="", width=6, height=1,
                              bg=item["color"], relief="flat", bd=0,
                              cursor="hand2", activebackground=item["color"])
        color_btn.pack(side="left", padx=5)

        def pick(st=idx):
            cur = self.rows_data[st]["color"]
            chosen = colorchooser.askcolor(color=cur, title="Цвет статуса")
            if chosen and chosen[1]:
                self.rows_data[st]["color"] = chosen[1]
                self.row_widgets[st]["color_btn"].configure(
                    bg=chosen[1], activebackground=chosen[1])

        color_btn.configure(command=pick)

        def do_delete(i=idx):
            self.delete_row(i)

        del_btn = tk.Button(row, text="×", width=3,
                            bg=c["panel"], fg=c["danger"], relief="flat", bd=0,
                            font=("Segoe UI", 11, "bold"), cursor="hand2",
                            command=do_delete)
        del_btn.pack(side="left", padx=5)

        def on_name_change(*a, i=idx, v=name_var):
            if i < len(self.rows_data):
                self.rows_data[i]["name"] = v.get()
        name_var.trace_add("write", on_name_change)

        self.row_widgets.append({
            "frame": row,
            "name_var": name_var,
            "color_btn": color_btn,
            "del_btn": del_btn,
        })

    def add_row(self):
        self.rows_data.append({
            "orig": None,
            "name": f"новый статус {len(self.rows_data) + 1}",
            "color": "#ffffff",
        })
        self._rebuild_rows()

    def delete_row(self, idx):
        orig = self.rows_data[idx]["orig"]
        if orig:
            try:
                conn = db_conn()
                cur = conn.cursor()
                cur.execute("SELECT COUNT(*) FROM items WHERE status=?", (orig,))
                cnt = cur.fetchone()[0]
                conn.close()
            except Exception:
                cnt = 0
            if cnt > 0:
                if not messagebox.askyesno(
                        "Статус используется",
                        f"Статус «{orig}» используется в {cnt} позициях.\n\n"
                        f"Если удалить его из списка, у этих позиций статус\n"
                        f"останется в базе, но перестанет подсвечиваться\n"
                        f"и выбираться из списка.\n\n"
                        f"Продолжить?"):
                    return
        self.rows_data.pop(idx)
        self._rebuild_rows()

    def save_all(self):
        names = []
        seen = set()
        for item in self.rows_data:
            nm = (item["name"] or "").strip()
            if not nm:
                messagebox.showwarning("Внимание", "Пустое название статуса недопустимо")
                return
            if nm in seen:
                messagebox.showwarning("Внимание", f"Дубликат статуса: «{nm}»")
                return
            seen.add(nm)
            names.append(nm)
        if not names:
            messagebox.showwarning("Внимание", "Список статусов пуст")
            return

        new_colors = {}
        for item in self.rows_data:
            nm = (item["name"] or "").strip()
            new_colors[nm] = item["color"]

        conn = db_conn()
        try:
            for item in self.rows_data:
                orig = item["orig"]
                nm = (item["name"] or "").strip()
                if orig and orig != nm:
                    conn.execute("UPDATE items SET status=? WHERE status=?", (nm, orig))
            conn.commit()
        except Exception as e:
            conn.rollback()
            conn.close()
            messagebox.showerror("Ошибка", f"Не удалось обновить статусы в базе:\n{e}")
            return
        conn.close()

        SETTINGS["custom_statuses"] = names
        SETTINGS["status_colors"] = new_colors
        save_settings(SETTINGS)
        messagebox.showinfo("Готово", "Статусы сохранены")
        self.destroy()
        self.app.refresh_items()
        self.app.refresh_dashboard()

    def reset_all(self):
        if not messagebox.askyesno("Сброс",
                                   "Вернуть стандартный список статусов и цвета?"):
            return
        SETTINGS["custom_statuses"] = list(DEFAULT_STATUSES)
        SETTINGS["status_colors"] = {}
        save_settings(SETTINGS)
        self.destroy()
        self.app.refresh_items()
        self.app.refresh_dashboard()


# ============ ОКНО ИМПОРТА (drag-and-drop) ============
class ImportDropDialog(tk.Toplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("Импорт из Excel")
        self.geometry("560x380")
        c = theme_colors()
        self.configure(bg=c["bg"])
        self.transient(parent)
        self.grab_set()
        bind_escape(self)

        tk.Label(self, text="Импорт из Excel",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 14, "bold")).pack(pady=(20, 5))
        tk.Label(self, text="Перетащи файл .xlsx в область ниже или нажми «Выбрать файл»",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 9, "italic")).pack(pady=(0, 15))

        self.drop_frame = tk.Frame(self, bg=c["panel"],
                                   highlightthickness=2,
                                   highlightbackground=c["border"],
                                   highlightcolor=c["border"])
        self.drop_frame.pack(fill="both", expand=True, padx=30, pady=(0, 15))

        self.drop_label = tk.Label(
            self.drop_frame,
            text=("📂\n\n"
                  "Перетащите сюда файл .xlsx\n\n"
                  "или нажмите «Выбрать файл»"),
            bg=c["panel"], fg=c["fg"],
            font=("Segoe UI", 12), justify="center")
        self.drop_label.pack(expand=True, fill="both", padx=20, pady=20)

        if HAS_DND:
            try:
                self.drop_frame.drop_target_register(DND_FILES)
                self.drop_frame.dnd_bind("<<Drop>>", self._on_drop)
                self.drop_label.drop_target_register(DND_FILES)
                self.drop_label.dnd_bind("<<Drop>>", self._on_drop)
            except Exception:
                pass
        else:
            self.drop_label.configure(
                text=("📂\n\n"
                      "Drag-and-drop недоступен\n"
                      "(не установлен tkinterdnd2)\n\n"
                      "Нажмите «Выбрать файл»"))

        btns = tk.Frame(self, bg=c["bg"])
        btns.pack(pady=(0, 20))
        tk.Button(btns, text="📁 Выбрать файл", command=self._choose_file,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)
        tk.Button(btns, text="📄 Скачать шаблон", command=self._download_template,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)
        tk.Button(btns, text="Отмена", command=self.destroy,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)

        center_window(self, parent)

    def _on_drop(self, event):
        raw = event.data.strip()
        if raw.startswith("{") and raw.endswith("}"):
            raw = raw[1:-1]
        if "} {" in raw:
            raw = raw.split("} {")[0].lstrip("{")
        self._process_file(raw)

    def _choose_file(self):
        fn = filedialog.askopenfilename(
            parent=self,
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Все файлы", "*.*")])
        if not fn:
            return
        self._process_file(fn)

    def _process_file(self, path):
        path = path.strip().strip('"')
        if not path.lower().endswith((".xlsx", ".xlsm")):
            messagebox.showwarning("Не тот файл",
                                   "Нужен файл Excel (.xlsx или .xlsm).",
                                   parent=self)
            return
        if not os.path.exists(path):
            messagebox.showerror("Ошибка", f"Файл не найден:\n{path}", parent=self)
            return
        try:
            self.app.root.config(cursor="watch")
            self.app.root.update_idletasks()
            added, dup, errors = import_inventory(path)
            self.app.root.config(cursor="")
            messagebox.showinfo(
                "Импорт завершён",
                f"Файл: {os.path.basename(path)}\n\n"
                f"Добавлено: {added}\nДублей: {dup}\nОшибок: {errors}",
                parent=self)
            self.app.refresh_items()
            self.app.refresh_dashboard()
            self.destroy()
        except Exception as e:
            self.app.root.config(cursor="")
            messagebox.showerror("Ошибка импорта", str(e), parent=self)

    def _download_template(self):
        fn = filedialog.asksaveasfilename(
            parent=self,
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="Шаблон_импорта_инвентаря.xlsx")
        if not fn:
            return
        try:
            create_import_template(fn)
            messagebox.showinfo("Готово",
                                f"Шаблон сохранён:\n{fn}\n\n"
                                f"Заполни его и перетащи обратно в это окно.",
                                parent=self)
        except Exception as e:
            messagebox.showerror("Ошибка", str(e), parent=self)
# ============ ОСНОВНОЕ ПРИЛОЖЕНИЕ ============
class InventoryApp:
    def __init__(self, root):
        self.root = root
        self.root.title(f"{APP_NAME} v{VERSION} — учёт инвентаря")
        self.root.geometry("1500x850")
        self.root.minsize(1200, 650)
        self._sort_state = {}
        self._iid_to_id = {}
        self._doc_iid_to_id = {}
        self._mov_iid_to_id = {}
        self._group_iids = {}
        self._mov_item_map = {}
        self._apply_theme()
        self._build_menu()
        self._build_ui()
        self._bind_hotkeys()
        self.refresh_items()
        self.refresh_documents()
        self.refresh_movements()
        self.refresh_dashboard()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _on_close(self):
        stop_backup_scheduler()
        self.root.destroy()

    def _apply_theme(self):
        c = theme_colors()
        self.root.configure(bg=c["bg"])
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(".", background=c["bg"], foreground=c["fg"],
                        fieldbackground=c["panel"], bordercolor=c["border"],
                        lightcolor=c["border"], darkcolor=c["border"])
        try:
            style.theme_use(style.theme_use())  # переприменяем текущую тему
        except Exception:
            pass
        style.configure("TNotebook", background=c["bg"], borderwidth=0,
                        tabmargins=[2, 6, 2, 0])
        style.configure("TNotebook.Tab", padding=[18, 9],
                        background=c["panel"], foreground=c["fg"],
                        font=("Segoe UI Emoji", 11), borderwidth=0)
        # selected — ДОЛЖЕН быть после configure, иначе перекрывается
        style.map("TNotebook.Tab",
                  background=[("selected", c["accent"])],
                  foreground=[("selected", c["accent_fg"])],
                  padding=[("selected", [18, 10])])
        style.layout("TNotebook.Tab", [
            ("Notebook.tab", {"sticky": "nswe", "children": [
                ("Notebook.padding", {"side": "top", "sticky": "nswe", "children": [
                    ("Notebook.label", {"side": "top", "sticky": ""}),
                ]}),
            ]}),
        ])
        style.configure("Treeview", background=c["panel"], fieldbackground=c["panel"],
                        foreground=c["fg"], rowheight=28, borderwidth=0,
                        font=("Segoe UI", 10))
        style.configure("Treeview.Heading", background=c["accent"],
                        foreground=c["accent_fg"], font=("Segoe UI", 10, "bold"),
                        relief="flat", padding=[6, 6])
        style.map("Treeview",
                  background=[("selected", c["sel_bg"])],
                  foreground=[("selected", c["sel_fg"])])
        style.configure("TFrame", background=c["bg"])
        style.configure("TLabel", background=c["bg"], foreground=c["fg"])
        style.configure("TEntry", fieldbackground=c["panel"], foreground=c["fg"],
                        borderwidth=0)
        style.configure("TCombobox", fieldbackground=c["panel"], foreground=c["fg"],
                        arrowcolor=c["fg"], background=c["panel"],
                        borderwidth=0, padding=[8, 4])
        style.map("TCombobox",
                  fieldbackground=[("readonly", c["panel"])],
                  foreground=[("readonly", c["fg"])])
        style.configure("Vertical.TScrollbar", background=c["panel"],
                        troughcolor=c["bg"], bordercolor=c["border"],
                        arrowcolor=c["fg"], borderwidth=0)
        style.configure("Horizontal.TScrollbar", background=c["panel"],
                        troughcolor=c["bg"], bordercolor=c["border"],
                        arrowcolor=c["fg"], borderwidth=0)

    def _toggle_theme(self):
        keys = list(THEMES.keys())
        current = SETTINGS.get("theme", "solarized_light")
        if current not in keys:
            current = "solarized_light"
        next_idx = (keys.index(current) + 1) % len(keys)
        SETTINGS["theme"] = keys[next_idx]
        save_settings(SETTINGS)
        for w in self.root.winfo_children():
            w.destroy()
        self._apply_theme()
        self._build_menu()
        self._build_ui()
        self._bind_hotkeys()
        self.refresh_items()
        self.refresh_documents()
        self.refresh_movements()
        self.refresh_dashboard()
        # Фикс: принудительно выбрать текущую вкладку и перерисовать
        self.root.update_idletasks()
        try:
            self.notebook.update_idletasks()
            self.notebook.select(self.notebook.index("current"))
        except Exception:
            pass

    def _btn(self, parent, text, cmd, color=None, fg=None):
        c = theme_colors()
        return tk.Button(parent, text=text, command=cmd,
                         bg=color or c["panel"], fg=fg or c["fg"],
                         activebackground=c["accent"], activeforeground=c["accent_fg"],
                         relief="flat", bd=0, padx=14, pady=7,
                         font=("Segoe UI", 10), cursor="hand2",
                         highlightthickness=0)

    def _build_menu(self):
        # Меню «Файл» убрано — настройки вынесены во вкладку.
        self.root.config(menu="")

    def _build_ui(self):
        c = theme_colors()
        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=10)

        self.tab_inv = tk.Frame(self.notebook, bg=c["bg"])
        self.tab_docs = tk.Frame(self.notebook, bg=c["bg"])
        self.tab_moves = tk.Frame(self.notebook, bg=c["bg"])
        self.tab_dash = tk.Frame(self.notebook, bg=c["bg"])
        self.tab_settings = tk.Frame(self.notebook, bg=c["bg"])

        # === Сезонные иконки (случайная снежинка зимой) ===
        def _season_icon(normal_icon):
            now = datetime.now()
            m, d = now.month, now.day
            if (m == 12 and d >= 1) or (m == 1) or (m == 2) or (m == 3 and d <= 1):
                snowflakes = ["❄", "❅", "❆", "✻", "✼", "✽", "❉", "❊"]
                return random.choice(snowflakes)
            return normal_icon

        # === Вкладки ===
        self.notebook.add(self.tab_inv,
                          text=f"{_season_icon('📦')}  Инвентарь")
        self.notebook.add(self.tab_docs,
                          text=f"{_season_icon('📄')}  Накладные")
        self.notebook.add(self.tab_moves,
                          text=f"{_season_icon('🔁')}  Перемещения")
        self.notebook.add(self.tab_dash,
                          text=f"{_season_icon('📊')}  Сводка")
        if hasattr(self, "tab_settings"):
            self.notebook.add(self.tab_settings,
                              text=f"{_season_icon('⚙')}  Настройки")

        self._build_inventory_tab()
        self._build_documents_tab()
        self._build_movements_tab()
        self._build_dashboard_tab()
        self._build_settings_tab()

        # Фикс: принудительно выбрать первую вкладку и перерисовать
        self.notebook.select(self.tab_inv)
        self.root.update_idletasks()
        self.notebook.update_idletasks()

    # ===== ВКЛАДКА ИНВЕНТАРЬ =====
    def _build_inventory_tab(self):
        c = theme_colors()
        top = tk.Frame(self.tab_inv, bg=c["bg"])
        top.pack(fill="x", padx=8, pady=(8, 4))

        tk.Label(top, text="Поиск:", bg=c["bg"], fg=c["fg"],
                 font=("Segoe UI", 10)).pack(side="left")
        self.search_var = tk.StringVar()
        self.search_var.trace_add("write", lambda *a: self.refresh_items())
        self.search_entry = tk.Entry(top, textvariable=self.search_var, width=25,
                     bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                     highlightthickness=1, highlightbackground=c["border"],
                     font=("Segoe UI", 10), insertbackground=c["fg"])
        self.search_entry.pack(side="left", padx=5, ipady=4)

        tk.Label(top, text="Владелец:", bg=c["bg"], fg=c["fg"]).pack(side="left", padx=(10, 3))
        self.holder_var = tk.StringVar(value="Все")
        self.holder_cb = ttk.Combobox(top, textvariable=self.holder_var, width=18, state="readonly")
        self.holder_cb.pack(side="left")
        self.holder_cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_items())

        tk.Label(top, text="Статус:", bg=c["bg"], fg=c["fg"]).pack(side="left", padx=(10, 3))
        self.status_var = tk.StringVar(value="Все")
        self.status_cb = ttk.Combobox(top, textvariable=self.status_var,
                                      values=["Все"] + get_statuses(),
                                      width=15, state="readonly")
        self.status_cb.pack(side="left")
        self.status_cb.bind("<<ComboboxSelected>>", lambda e: self.refresh_items())

        self._btn(top, "✖", self.reset_filters).pack(side="left", padx=(4, 0))

        btns = tk.Frame(self.tab_inv, bg=c["bg"])
        btns.pack(fill="x", padx=8, pady=4)

        self._btn(btns, "+ Добавить", self.add_item, c["success"], "#fff").pack(side="left", padx=2, pady=2)
        self._btn(btns, "++ Массовое добавление", self.bulk_add_dialog,
                  c["accent"], c["accent_fg"]).pack(side="left", padx=2, pady=2)
        self._btn(btns, "☑ Групповое изменение", self.group_edit).pack(side="left", padx=2, pady=2)

        export_btn = tk.Menubutton(btns, text="📤 Экспорт ▾",
                                   bg=c["panel"], fg=c["fg"],
                                   activebackground=c["accent"],
                                   activeforeground=c["accent_fg"],
                                   relief="flat", bd=0,
                                   padx=14, pady=7,
                                   font=("Segoe UI", 10),
                                   cursor="hand2",
                                   highlightthickness=0)
        export_menu = tk.Menu(export_btn, tearoff=0,
                              bg=c["panel"], fg=c["fg"],
                              activebackground=c["accent"],
                              activeforeground=c["accent_fg"], bd=0)
        export_menu.add_command(label="📊 Экспорт в Excel",
                                command=self.export_all)
        if HAS_REPORTLAB:
            export_menu.add_command(label="📄 Экспорт в PDF",
                                    command=self.export_all_pdf)
        else:
            export_menu.add_command(label="📄 Экспорт в PDF (нужен reportlab)",
                                    command=self._pdf_not_installed,
                                    state="disabled")
        export_btn["menu"] = export_menu
        export_btn.pack(side="left", padx=2, pady=2)

        import_btn = tk.Menubutton(btns, text="📥 Импорт ▾",
                                   bg=c["panel"], fg=c["fg"],
                                   activebackground=c["accent"],
                                   activeforeground=c["accent_fg"],
                                   relief="flat", bd=0,
                                   padx=14, pady=7,
                                   font=("Segoe UI", 10),
                                   cursor="hand2",
                                   highlightthickness=0)
        import_menu = tk.Menu(import_btn, tearoff=0,
                              bg=c["panel"], fg=c["fg"],
                              activebackground=c["accent"],
                              activeforeground=c["accent_fg"], bd=0)
        import_menu.add_command(label="📄 Скачать шаблон Excel",
                                command=self.download_template)
        import_menu.add_command(label="📥 Загрузить Excel…",
                                command=self.open_import_dialog)
        import_menu.add_separator()
        import_menu.add_command(label="📄 Импорт из CSV…",
                                command=self.import_csv_dialog)
        import_btn["menu"] = import_menu
        import_btn.pack(side="left", padx=2, pady=2)

        self.count_label = tk.Label(btns, text="Всего: 0",
                                    bg=c["bg"], fg=c["muted"],
                                    font=("Segoe UI", 10, "italic"))
        self.count_label.pack(side="right", padx=10)

        frame = tk.Frame(self.tab_inv, bg=c["bg"])
        frame.pack(fill="both", expand=True, padx=8, pady=(4, 8))

        cols = ("inv", "name", "holder", "location", "qty", "status", "date")
        self.tree = ttk.Treeview(frame, columns=cols, show="tree headings",
                                 selectmode="extended")
        self.tree.heading("#0", text="")
        self.tree.column("#0", width=36, anchor="center", stretch=False)
        headers = {
            "inv": ("Номер", 130),
            "name": ("Наименование", 300), "holder": ("За кем числится", 180),
            "location": ("Местонахождение", 160), "qty": ("Кол-во", 70),
            "status": ("Статус", 130), "date": ("Дата", 100),
        }
        for k, (txt, w) in headers.items():
            self.tree.heading(k, text=txt, command=lambda col=k: self.sort_by(col))
            self.tree.column(k, width=w, anchor="w")

        ys = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        xs = ttk.Scrollbar(frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscroll=ys.set, xscroll=xs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        self.tree.bind("<Button-3>", self._item_context_menu)
        self.tree.bind("<Double-1>", self._on_double_click)
        self.tree.bind("<<TreeviewSelect>>",
                       lambda e: self._update_selection_colors())

    def reset_filters(self):
        self.search_var.set("")
        self.holder_var.set("Все")
        self.status_var.set("Все")
        self.refresh_items()

    def _on_double_click(self, event):
        region = self.tree.identify_region(event.x, event.y)
        if region not in ("cell", "tree"):
            return
        row = self.tree.identify_row(event.y)
        if not row:
            return
        item_id = self._iid_to_id.get(row)
        if item_id is not None and item_id > 0:
            self.show_item_description(item_id)

    def _item_context_menu(self, event):
        row = self.tree.identify_row(event.y)
        if not row:
            return
        if row not in self.tree.selection():
            self.tree.selection_set(row)
        c = theme_colors()
        m = tk.Menu(self.root, tearoff=0, bg=c["panel"], fg=c["fg"],
                    activebackground=c["accent"], activeforeground=c["accent_fg"],
                    bd=0)
        m.add_command(label="✎ Редактировать", command=self.edit_item)
        m.add_command(label="📋 Копировать", command=self.copy_item)
        m.add_command(label="➡ Переместить", command=self.move_dialog)
        m.add_command(label="🕘 История перемещений", command=self.show_item_history)
        m.add_command(label="🕘 История изменений", command=self.show_item_changes)
        m.add_separator()
        m.add_command(label="Создать накладную", command=self.make_document_selected)
        m.add_command(label="Печать номеров (выбранные)", command=self.print_labels)
        m.add_separator()
        m.add_command(label="Удалить", command=self.delete_item)
        m.tk_popup(event.x_root, event.y_root)

    def _bind_hotkeys(self):
        self.root.bind_all("<Control-a>", self._handle_select_all)
        self.root.bind("<Control-Key-1>", lambda e: self.notebook.select(self.tab_inv))
        self.root.bind("<Control-Key-2>", lambda e: self.notebook.select(self.tab_docs))
        self.root.bind("<Control-Key-3>", lambda e: self.notebook.select(self.tab_moves))
        self.root.bind("<Control-Key-4>", lambda e: self.notebook.select(self.tab_dash))
        self.root.bind("<F5>", lambda e: (self.refresh_items(),
                                          self.refresh_movements(),
                                          self.refresh_documents(),
                                          self.refresh_dashboard()))
        self.root.bind("<Control-f>", lambda e: self.search_entry.focus_set())
        self.root.bind("<Control-n>", lambda e: self.add_item())
        self.root.bind("<Delete>", self._on_delete_key)
        self.root.bind("<F1>", lambda e: open_help_file())

    def _on_delete_key(self, event=None):
        if event is not None:
            w = event.widget
            if isinstance(w, (tk.Entry, ttk.Entry, tk.Text)):
                return
        if self.tree.focus():
            self.delete_item()

    def _handle_select_all(self, event=None):
        if event is None:
            return
        widget = event.widget
        if isinstance(widget, (tk.Entry, ttk.Entry)):
            widget.selection_range(0, tk.END)
            widget.icursor(tk.END)
            return "break"
        if isinstance(widget, tk.Text):
            widget.tag_add(tk.SEL, "1.0", "end-1c")
            widget.mark_set(tk.INSERT, "end-1c")
            widget.see(tk.INSERT)
            return "break"
        if widget in (self.tree, self.doc_tree, self.mov_tree):
            widget.selection_set(widget.get_children())
            widget.focus_set()
            return "break"

    def _apply_sort_to_tree(self, col, direction):
        items = [(self.tree.set(k, col), k) for k in self.tree.get_children("")]
        try:
            items.sort(key=lambda t: float(t[0]), reverse=(direction == "desc"))
        except ValueError:
            items.sort(key=lambda t: t[0].lower(), reverse=(direction == "desc"))
        for i, (_, k) in enumerate(items):
            self.tree.move(k, "", i)

    def sort_by(self, col):
        if not self.tree.get_children():
            return
        state = self._sort_state.get(col)
        if state is None:
            new_state = "asc"
        elif state == "asc":
            new_state = "desc"
        else:
            new_state = None

        prev_sel_ids = set()
        for iid in self.tree.selection():
            item_id = self._iid_to_id.get(iid)
            if item_id is not None and item_id > 0:
                prev_sel_ids.add(item_id)

        if new_state is None:
            self._sort_state = {}
            saved_yview = self.tree.yview()
            self.refresh_items()
            if saved_yview:
                self.tree.yview_moveto(saved_yview[0])
            return

        self._sort_state = {col: new_state}
        self._apply_sort_to_tree(col, new_state)

        if prev_sel_ids:
            self.tree.selection_remove(self.tree.selection())
            for iid, item_id in self._iid_to_id.items():
                if item_id in prev_sel_ids:
                    self.tree.selection_add(iid)
            self._update_selection_colors()

    # ===== ДОКУМЕНТЫ =====
    def _build_documents_tab(self):
        c = theme_colors()
        tk.Label(self.tab_docs,
                 text="История сформированных накладных",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 10, "italic")
                 ).pack(anchor="w", padx=10, pady=(10, 4))

        search_frame = tk.Frame(self.tab_docs, bg=c["bg"])
        search_frame.pack(fill="x", padx=10, pady=4)

        tk.Label(search_frame, text="Поиск:", bg=c["bg"], fg=c["fg"]).pack(side="left")
        self.doc_search_var = tk.StringVar()
        self.doc_search_var.trace_add("write", lambda *_: self.refresh_documents())
        tk.Entry(
            search_frame,
            textvariable=self.doc_search_var,
            width=35,
            bg=c["panel"], fg=c["fg"],
            relief="flat",
            highlightthickness=1, highlightbackground=c["border"],
            insertbackground=c["fg"],
        ).pack(side="left", padx=5, ipady=4)

        btns = tk.Frame(self.tab_docs, bg=c["bg"])
        btns.pack(fill="x", padx=10, pady=4)

        self.doc_count_label = tk.Label(btns, text="Всего: 0",
                                        bg=c["bg"], fg=c["muted"],
                                        font=("Segoe UI", 10, "italic"))
        self.doc_count_label.pack(side="right", padx=10)

        frame = tk.Frame(self.tab_docs, bg=c["bg"])
        frame.pack(fill="both", expand=True, padx=10, pady=(4, 10))
        cols = ("number", "date", "from_holder", "to_holder", "reason", "file")
        self.doc_tree = ttk.Treeview(frame, columns=cols, show="headings", selectmode="extended")
        headers = {
            "number": ("№", 80), "date": ("Дата", 150),
            "from_holder": ("От кого", 180), "to_holder": ("Кому", 180),
            "reason": ("Основание", 200), "file": ("Файл", 400),
        }
        for k, (txt, w) in headers.items():
            self.doc_tree.heading(k, text=txt)
            self.doc_tree.column(k, width=w, anchor="w")
        ys = ttk.Scrollbar(frame, orient="vertical", command=self.doc_tree.yview)
        xs = ttk.Scrollbar(frame, orient="horizontal", command=self.doc_tree.xview)
        self.doc_tree.configure(yscroll=ys.set, xscroll=xs.set)
        self.doc_tree.grid(row=0, column=0, sticky="nsew")
        self.doc_tree.bind("<Button-3>", self._doc_context_menu)
        self.doc_tree.bind("<Double-1>", lambda e: self.open_doc_file())
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

    # ===== ПЕРЕМЕЩЕНИЯ =====
    def _build_movements_tab(self):
        c = theme_colors()
        tk.Label(
            self.tab_moves,
            text="Журнал всех перемещений",
            bg=c["bg"], fg=c["muted"],
            font=("Segoe UI", 10, "italic"),
        ).pack(anchor="w", padx=10, pady=(10, 4))

        search_frame = tk.Frame(self.tab_moves, bg=c["bg"])
        search_frame.pack(fill="x", padx=10, pady=4)

        tk.Label(search_frame, text="Поиск:", bg=c["bg"], fg=c["fg"]).pack(side="left")

        self.mov_search_var = tk.StringVar()
        self.mov_search_var.trace_add("write", lambda *_: self.refresh_movements())

        tk.Entry(
            search_frame,
            textvariable=self.mov_search_var,
            width=35,
            bg=c["panel"], fg=c["fg"],
            relief="flat",
            highlightthickness=1, highlightbackground=c["border"],
            insertbackground=c["fg"],
        ).pack(side="left", padx=5, ipady=4)

        btns = tk.Frame(self.tab_moves, bg=c["bg"])
        btns.pack(fill="x", padx=10, pady=4)

        self.mov_count_label = tk.Label(btns, text="Всего: 0",
                                        bg=c["bg"], fg=c["muted"],
                                        font=("Segoe UI", 10, "italic"))
        self.mov_count_label.pack(side="right", padx=10)

        frame = tk.Frame(self.tab_moves, bg=c["bg"])
        frame.pack(fill="both", expand=True, padx=10, pady=(4, 10))

        cols = ("date", "inv", "name", "from_h", "to_h", "from_loc", "to_loc", "doc")
        self.mov_tree = ttk.Treeview(
            frame, columns=cols, show="headings", selectmode="extended"
        )
        headers = {
            "date": ("Дата", 150),
            "inv": ("Номер", 140),
            "name": ("Наименование", 280),
            "from_h": ("От кого", 160),
            "to_h": ("Кому", 160),
            "from_loc": ("Откуда", 140),
            "to_loc": ("Куда", 140),
            "doc": ("№ накладной", 110),
        }
        for k, (txt, w) in headers.items():
            self.mov_tree.heading(k, text=txt)
            self.mov_tree.column(k, width=w, anchor="w")

        ys = ttk.Scrollbar(frame, orient="vertical", command=self.mov_tree.yview)
        xs = ttk.Scrollbar(frame, orient="horizontal", command=self.mov_tree.xview)
        self.mov_tree.configure(yscroll=ys.set, xscroll=xs.set)
        self.mov_tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        self.mov_tree.bind("<Double-1>", self._on_movement_double_click)
        self.mov_tree.bind("<Button-3>", self._movement_context_menu)

    def _on_movement_double_click(self, event):
        region = self.mov_tree.identify_region(event.x, event.y)
        if region not in ("cell", "tree"):
            return
        row = self.mov_tree.identify_row(event.y)
        if not row:
            return
        v = self.mov_tree.item(row, "values")
        if len(v) < 3:
            return
        # v = (date, inv, name, from_h, to_h, from_loc, to_loc, doc)
        inv = v[1]
        item_name = v[2]
        candidates = find_items_by_inv_name(inv, item_name)
        if not candidates:
            candidates = find_items_by_inv_name(inv, "")
        if not candidates:
            messagebox.showinfo("Инфо",
                                f"Позиция «{inv} — {item_name}» не найдена в инвентаре.\n\n"
                                f"Возможно, она была удалена.")
            return
        if len(candidates) == 1:
            self.show_item_description(candidates[0][0], read_only=True)
            return
        self._choose_item_for_description(candidates)

    def _movement_context_menu(self, event):
        row = self.mov_tree.identify_row(event.y)
        if not row:
            return
        if row not in self.mov_tree.selection():
            self.mov_tree.selection_set(row)
        sel = self.mov_tree.selection()
        c = theme_colors()
        m = tk.Menu(self.root, tearoff=0, bg=c["panel"], fg=c["fg"],
                    activebackground=c["accent"], activeforeground=c["accent_fg"],
                    bd=0)
        m.add_command(label="🔍 Открыть позицию",
                      command=lambda e=event: self._on_movement_double_click(
                          type("E", (), {"x": e.x, "y": e.y})()))
        m.add_separator()
        if len(sel) > 1:
            m.add_command(label=f"🗑 Удалить выбранные ({len(sel)})",
                          command=self.delete_movements)
        else:
            m.add_command(label="🗑 Удалить запись", command=self.delete_movements)
        m.tk_popup(event.x_root, event.y_root)

    def _show_history_for_movement_row(self):
        """Открывает историю перемещений для выбранной строки в журнале."""
        sel = self.mov_tree.selection()
        if not sel:
            return
        v = self.mov_tree.item(sel[0], "values")
        if len(v) < 3:
            return
        inv = v[1]
        name = v[2]

        conn = db_conn()
        cur = conn.cursor()
        cur.execute("""
            SELECT date, from_holder, to_holder, from_location, to_location,
                   doc_number, note
            FROM movements WHERE inv_number=? ORDER BY id ASC
        """, (inv,))
        rows = cur.fetchall()
        conn.close()

        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title(f"История: {inv}")
        dlg.geometry("800x540")
        dlg.minsize(600, 400)
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text=f"История перемещений: {inv} — {name}",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 13, "bold")).pack(pady=(15, 5))

        if not rows:
            tk.Label(dlg, text="Перемещений не было",
                     bg=c["bg"], fg=c["muted"],
                     font=("Segoe UI", 11, "italic")).pack(pady=30)
        else:
            frame = tk.Frame(dlg, bg=c["bg"])
            frame.pack(fill="both", expand=True, padx=15, pady=10)

            txt = tk.Text(
                frame, wrap="word", height=18,
                bg=c["panel"], fg=c["fg"],
                relief="flat", bd=0,
                highlightthickness=1, highlightbackground=c["border"],
                font=("Segoe UI", 10), insertbackground=c["fg"],
                padx=10, pady=8,
            )
            ys = ttk.Scrollbar(frame, orient="vertical", command=txt.yview)
            xs = ttk.Scrollbar(frame, orient="horizontal", command=txt.xview)
            txt.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)

            txt.grid(row=0, column=0, sticky="nsew")
            ys.grid(row=0, column=1, sticky="ns")
            xs.grid(row=1, column=0, sticky="ew")
            frame.rowconfigure(0, weight=1)
            frame.columnconfigure(0, weight=1)

            txt.tag_configure("date", foreground=c["muted"],
                              font=("Segoe UI", 10))
            txt.tag_configure("arrow", foreground=c["accent"],
                              font=("Segoe UI", 10, "bold"))
            txt.tag_configure("doc", foreground=c["muted"],
                              font=("Segoe UI", 9, "italic"))
            txt.tag_configure("note", foreground=c["fg"],
                              font=("Segoe UI", 10),
                              lmargin1=20, lmargin2=20)
            txt.tag_configure("sep", foreground=c["border"])

            for i, r in enumerate(rows):
                date, from_h, to_h, loc_from, loc_to, doc_num, note = r
                doc_display = doc_num if doc_num and doc_num != 0 else "—"
                txt.insert("end", f"📅 {date}\n", "date")
                # ФИО
                txt.insert("end", f"   👤 {from_h or '—'} ➜ {to_h or '—'}\n", "arrow")
                # Место
                if loc_from or loc_to:
                    txt.insert("end", f"   📍 {loc_from or '—'} → {loc_to or '—'}\n", "date")
                # Накладная
                txt.insert("end", f"   📄 Накл. № {doc_display}\n", "doc")
                # Примечание
                if note:
                    txt.insert("end", f"   💬 {note}\n", "note")
                if i < len(rows) - 1:
                    txt.insert("end", "─" * 70 + "\n", "sep")
            txt.configure(state="disabled")

        tk.Button(dlg, text="Закрыть", command=dlg.destroy,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(pady=(10, 15))

        center_window(dlg, self.root)

    def _choose_item_for_description(self, candidates):
        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title("Выбор позиции")
        dlg.geometry("620x360")
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text=f"Найдено {len(candidates)} позиций с этим номером",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 13, "bold")).pack(pady=(15, 5))
        tk.Label(dlg, text="Выберите, какую открыть:",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 9, "italic")).pack(pady=(0, 10))

        frame = tk.Frame(dlg, bg=c["bg"])
        frame.pack(fill="both", expand=True, padx=15, pady=5)

        cols = ("inv", "name", "holder", "location", "qty")
        tree = ttk.Treeview(frame, columns=cols, show="headings", height=10)
        for k, (txt, w) in {
            "inv": ("Инв. номер", 120),
            "name": ("Наименование", 220),
            "holder": ("За кем", 130),
            "location": ("Место", 100),
            "qty": ("Кол-во", 60),
        }.items():
            tree.heading(k, text=txt)
            tree.column(k, width=w, anchor="w")

        ys = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscroll=ys.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        self._mov_item_map = {}
        for r in candidates:
            iid = tree.insert("", "end",
                              values=(r[1], r[2], r[3], r[4], r[5]))
            self._mov_item_map[iid] = r[0]

        def open_selected(*a):
            sel = tree.selection()
            if not sel:
                return
            item_id = self._mov_item_map.get(sel[0])
            if item_id is not None:
                dlg.destroy()
                self.show_item_description(item_id, read_only=True)

        tree.bind("<Double-1>", open_selected)

        btns = tk.Frame(dlg, bg=c["bg"])
        btns.pack(pady=(10, 15))
        tk.Button(btns, text="Открыть", command=open_selected,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)
        tk.Button(btns, text="Отмена", command=dlg.destroy,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)

        center_window(dlg, self.root)

    # ===== СВОДКА =====
    def _build_dashboard_tab(self):
        c = theme_colors()
        self.dash_frame = tk.Frame(self.tab_dash, bg=c["bg"])
        self.dash_frame.pack(fill="both", expand=True, padx=20, pady=20)

    # ===== ВКЛАДКА НАСТРОЙКИ =====
    def _build_settings_tab(self):
        c = theme_colors()
        # Внешний контейнер с прокруткой — на случай маленького экрана
        outer = tk.Frame(self.tab_settings, bg=c["bg"])
        outer.pack(fill="both", expand=True, padx=0, pady=0)

        canvas = tk.Canvas(outer, bg=c["bg"], highlightthickness=0)
        scrollbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        inner = tk.Frame(canvas, bg=c["bg"])

        inner.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )
        canvas.create_window((0, 0), window=inner, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)
        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Заголовок
        tk.Label(inner, text="Настройки", bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 16, "bold")).pack(anchor="w", padx=20, pady=(15, 10))

        # ---- Организация ----
        tk.Label(inner, text="Организация (в шапке накладной):",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10, "bold")
                 ).pack(anchor="w", padx=20, pady=(5, 3))
        org_e = tk.Entry(inner, bg=c["panel"], fg=c["fg"], relief="flat",
                         highlightthickness=1, highlightbackground=c["border"],
                         insertbackground=c["fg"], font=("Segoe UI", 10))
        org_e.insert(0, SETTINGS.get("organization", ""))
        org_e.pack(fill="x", padx=20, ipady=4)

        # ---- Тема оформления ----
        tk.Label(inner, text="Тема оформления:",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10, "bold")
                 ).pack(anchor="w", padx=20, pady=(15, 3))
        theme_row = tk.Frame(inner, bg=c["bg"])
        theme_row.pack(fill="x", padx=20)

        theme_keys = list(THEMES.keys())
        theme_names = [THEMES[k]["name"] for k in theme_keys]
        current_key = SETTINGS.get("theme", "solarized_light")
        if current_key not in theme_keys:
            current_key = "solarized_light"
        theme_name_var = tk.StringVar(value=THEMES[current_key]["name"])
        ttk.Combobox(theme_row, textvariable=theme_name_var,
                     values=theme_names, state="readonly", width=26
                     ).pack(side="left")

        def apply_theme_now():
            name = theme_name_var.get()
            for k in theme_keys:
                if THEMES[k]["name"] == name:
                    SETTINGS["theme"] = k
                    break
            save_settings(SETTINGS)
            for w in self.root.winfo_children():
                w.destroy()
            self._apply_theme()
            self._build_menu()
            self._build_ui()
            self._bind_hotkeys()
            self.refresh_items()
            self.refresh_documents()
            self.refresh_movements()
            self.refresh_dashboard()
            # Переключаемся обратно на «Настройки»
            try:
                self.notebook.select(self.tab_settings)
            except Exception:
                pass

        tk.Button(theme_row, text="Применить", command=apply_theme_now,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=14, pady=4, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=8)

        # ---- Бэкапы ----
        tk.Label(inner, text="Бэкапы:", bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=20, pady=(20, 6))

        backup_enabled_var = tk.BooleanVar(value=SETTINGS.get("backup_enabled", True))
        tk.Checkbutton(inner, text="Делать бэкапы автоматически",
                       variable=backup_enabled_var,
                       bg=c["bg"], fg=c["fg"], selectcolor=c["panel"],
                       activebackground=c["bg"], activeforeground=c["fg"],
                       highlightthickness=0, font=("Segoe UI", 10)
                       ).pack(anchor="w", padx=20)

        interval_row = tk.Frame(inner, bg=c["bg"])
        interval_row.pack(fill="x", padx=20, pady=(8, 4))
        tk.Label(interval_row, text="Интервал:", width=12, anchor="w",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10)).pack(side="left")

        interval_value_var = tk.StringVar(
            value=str(SETTINGS.get("backup_interval_value", 1)))
        tk.Entry(interval_row, textvariable=interval_value_var,
                 width=6, bg=c["panel"], fg=c["fg"], relief="flat",
                 highlightthickness=1, highlightbackground=c["border"],
                 insertbackground=c["fg"], font=("Segoe UI", 10)
                 ).pack(side="left", padx=(0, 6), ipady=3)

        unit_labels = {"minute": "минут", "hour": "часов", "day": "дней"}
        unit_var = tk.StringVar(value=unit_labels.get(
            SETTINGS.get("backup_interval_unit", "hour"), "часов"))
        ttk.Combobox(interval_row, textvariable=unit_var,
                     values=["минут", "часов", "дней"],
                     state="readonly", width=10).pack(side="left")
        tk.Label(interval_row, text="(мин. 1 минута)",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 9, "italic")).pack(side="left", padx=8)

        count_row = tk.Frame(inner, bg=c["bg"])
        count_row.pack(fill="x", padx=20, pady=(4, 4))
        tk.Label(count_row, text="Хранить:", width=12, anchor="w",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10)).pack(side="left")
        bc_e = tk.Entry(count_row, bg=c["panel"], fg=c["fg"], relief="flat",
                        highlightthickness=1, highlightbackground=c["border"],
                        insertbackground=c["fg"], width=6, font=("Segoe UI", 10))
        bc_e.insert(0, str(SETTINGS.get("backup_count", 30)))
        bc_e.pack(side="left", padx=(0, 6), ipady=3)
        tk.Label(count_row, text="последних бэкапов",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10)).pack(side="left")

        backup_on_start_var = tk.BooleanVar(value=SETTINGS.get("backup_on_start", True))
        tk.Checkbutton(inner, text="Делать бэкап при запуске приложения",
                       variable=backup_on_start_var,
                       bg=c["bg"], fg=c["fg"], selectcolor=c["panel"],
                       activebackground=c["bg"], activeforeground=c["fg"],
                       highlightthickness=0, font=("Segoe UI", 10)
                       ).pack(anchor="w", padx=20, pady=(4, 0))

        now_row = tk.Frame(inner, bg=c["bg"])
        now_row.pack(fill="x", padx=20, pady=(10, 4))
        tk.Button(now_row, text="💾 Сделать бэкап сейчас",
                  command=self._backup_now,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=14, pady=6, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left")
        tk.Button(now_row, text="📂 Открыть папку бэкапов",
                  command=lambda: self._open_folder(BACKUP_DIR),
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=14, pady=6, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=8)

        tk.Button(inner, text="♻ Восстановить из бэкапа…",
                  command=self.restore_from_backup,
                  bg=c["danger"], fg="#fff", relief="flat", bd=0,
                  padx=14, pady=6, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0
                  ).pack(anchor="w", padx=20, pady=(6, 0))

        # ---- Прочее ----
        tk.Label(inner, text="Прочее:", bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 12, "bold")).pack(anchor="w", padx=20, pady=(20, 6))

        upd_var = tk.BooleanVar(value=SETTINGS.get("update_holder_on_doc", True))
        tk.Checkbutton(inner, text="По умолчанию обновлять владельца после накладной",
                       variable=upd_var, bg=c["bg"], fg=c["fg"],
                       selectcolor=c["panel"], activebackground=c["bg"],
                       activeforeground=c["fg"], highlightthickness=0,
                       font=("Segoe UI", 10)
                       ).pack(anchor="w", padx=20)

        other_row = tk.Frame(inner, bg=c["bg"])
        other_row.pack(fill="x", padx=20, pady=(10, 0))
        tk.Button(other_row, text="🎨 Статусы и цвета",
                  command=self.open_status_colors,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=14, pady=6, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=(0, 8))
        tk.Button(other_row, text="ℹ О программе",
                  command=lambda: show_about(self.root),
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=14, pady=6, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=(0, 8))
        tk.Button(other_row, text="🔄 Проверить обновления",
                  command=lambda: check_for_updates(self.root),
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=14, pady=6, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left")

        # ---- Кнопка «Сохранить» ----
        def save_all_settings():
            SETTINGS["organization"] = org_e.get().strip()
            try:
                SETTINGS["backup_count"] = max(1, int(bc_e.get()))
            except ValueError:
                SETTINGS["backup_count"] = 30

            try:
                iv = max(1, int(interval_value_var.get()))
            except ValueError:
                iv = 1
            unit_map = {"минут": "minute", "часов": "hour", "дней": "day"}
            SETTINGS["backup_interval_value"] = iv
            SETTINGS["backup_interval_unit"] = unit_map.get(unit_var.get(), "hour")

            SETTINGS["backup_enabled"] = backup_enabled_var.get()
            SETTINGS["backup_on_start"] = backup_on_start_var.get()
            SETTINGS["update_holder_on_doc"] = upd_var.get()
            save_settings(SETTINGS)
            start_backup_scheduler()
            messagebox.showinfo("Готово", "Настройки сохранены")

        btn_row = tk.Frame(inner, bg=c["bg"])
        btn_row.pack(fill="x", padx=20, pady=(20, 25))
        tk.Button(btn_row, text="💾 Сохранить настройки",
                  command=save_all_settings,
                  bg=c["success"], fg="#fff", relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left")


    def _build_calendar(self, parent):
        c = theme_colors()
        today = datetime.now()
        if not hasattr(self, "_cal_year"):
            self._cal_year = today.year
        if not hasattr(self, "_cal_month"):
            self._cal_month = today.month

        cal_frame = tk.Frame(parent, bg=c["panel"])
        cal_frame.pack(fill="x", padx=15, pady=(0, 8))

        nav = tk.Frame(cal_frame, bg=c["panel"])
        nav.pack(fill="x", pady=(0, 4))

        def prev_month():
            m = self._cal_month - 1
            y = self._cal_year
            if m < 1:
                m = 12
                y -= 1
            self._cal_month = m
            self._cal_year = y
            self._rebuild_calendar()

        def next_month():
            m = self._cal_month + 1
            y = self._cal_year
            if m > 12:
                m = 1
                y += 1
            self._cal_month = m
            self._cal_year = y
            self._rebuild_calendar()

        tk.Button(nav, text="‹", command=prev_month, width=2,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  font=("Segoe UI", 12, "bold"), cursor="hand2").pack(side="left")
        self._cal_title = tk.Label(nav, text="", bg=c["panel"], fg=c["fg"],
                                   font=("Segoe UI", 10, "bold"))
        self._cal_title.pack(side="left", expand=True)
        tk.Button(nav, text="›", command=next_month, width=2,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  font=("Segoe UI", 12, "bold"), cursor="hand2").pack(side="right")

        self._cal_grid = tk.Frame(cal_frame, bg=c["panel"])
        self._cal_grid.pack()
        self._rebuild_calendar()

    def _rebuild_calendar(self):
        import calendar as _cal
        c = theme_colors()
        month_names = ["", "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
                       "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]
        self._cal_title.configure(text=f"{month_names[self._cal_month]} {self._cal_year}")

        for w in self._cal_grid.winfo_children():
            w.destroy()

        day_names = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
        for i, d in enumerate(day_names):
            fg = c["danger"] if i >= 5 else c["muted"]
            tk.Label(self._cal_grid, text=d, bg=c["panel"], fg=fg,
                     font=("Segoe UI", 8, "bold"), width=4).grid(row=0, column=i, padx=1, pady=1)

        today = datetime.now()
        month_days = _cal.monthcalendar(self._cal_year, self._cal_month)

        for r, week in enumerate(month_days, start=1):
            for col, day in enumerate(week):
                if day == 0:
                    tk.Label(self._cal_grid, text="", bg=c["panel"],
                             width=4).grid(row=r, column=col, padx=1, pady=1)
                else:
                    is_today = (day == today.day
                                and self._cal_month == today.month
                                and self._cal_year == today.year)
                    fg = c["accent_fg"] if is_today else c["fg"]
                    bg = c["accent"] if is_today else c["panel"]
                    tk.Label(self._cal_grid, text=str(day), bg=bg, fg=fg,
                             font=("Segoe UI", 8, "bold" if is_today else "normal"),
                             width=4).grid(row=r, column=col, padx=1, pady=1)

    def _get_daily_wisdom(self):
        wisdom_list = [
            "Не откладывай на завтра то, что можно сделать послезавтра.",
            "Лучший способ начать — перестать говорить и начать делать.",
            "Тот, кто не рискует, не пьёт шампанского.",
            "Улыбнись — и мир улыбнётся тебе в ответ.",
            "Терпение и труд всё перетрут.",
            "Не ошибается тот, кто ничего не делает.",
            "Работа — не волк. Работа — это ворк, а волк — это ходить.",
            "Слово — серебро, молчание — золото.",
            "Всё гениальное — просто.",
            "Если жизнь — это вызов, я перезвоню.",
            "Не имей сто рублей, а имей сто друзей.",
            "Семь раз отмерь, один раз отрежь.",
            "Тише едешь — дальше будешь.",
            "Не всё то золото, что блестит.",
            "Один в поле не воин.",
            "Повторение — мать учения.",
            "Если закрыть глаза, становится темно.",
            "Без труда не вытащишь и рыбку из пруда.",
            "Школа — не сцепление, можно и кинуть.",
            "Век живи — век учись.",
            "Цель без плана — это просто мечта.",
            "Кто рано встает — тому весь день спать хочется.",
            "Быть или не быть — вот в чём вопрос.",
            "Одна ошибка и ты ошибся.",
            "Стремитесь не к успеху, а к ценностям, которые он дает.",
            "В гостях хорошо, а дома лучше.",
            "Надо любить жизнь больше, чем смысл жизни.",
            "Не спеши языком, торопись делом.",
            "Глаза боятся, а руки делают.",
            "Мыслю, следовательно, существую.",
            "Шаг влево, шаг вправо — два шага.",
        ]
        now = datetime.now()
        idx = (now.year * 10000 + now.month * 100 + now.day) % len(wisdom_list)
        return wisdom_list[idx]

    def refresh_dashboard(self):
        c = theme_colors()
        for w in self.dash_frame.winfo_children():
            w.destroy()

        conn = db_conn()
        cur = conn.cursor()
        cur.execute("SELECT COUNT(*), COALESCE(SUM(quantity), 0) FROM items")
        total_items, total_qty = cur.fetchone()
        cur.execute("SELECT status, COUNT(*), COALESCE(SUM(quantity), 0) FROM items GROUP BY status")
        by_status = cur.fetchall()
        cur.execute("""SELECT holder, COUNT(*), COALESCE(SUM(quantity),0)
                       FROM items GROUP BY holder ORDER BY COUNT(*) DESC LIMIT 5""")
        top_holders = cur.fetchall()
        cur.execute("""SELECT location, COUNT(*) FROM items
                       WHERE location IS NOT NULL AND location != ''
                       GROUP BY location ORDER BY COUNT(*) DESC LIMIT 5""")
        top_locations = cur.fetchall()
        cur.execute("SELECT COUNT(*) FROM documents")
        total_docs = cur.fetchone()[0]
        cur.execute("SELECT COUNT(*) FROM movements")
        total_moves = cur.fetchone()[0]
        conn.close()

        cards = tk.Frame(self.dash_frame, bg=c["bg"])
        cards.pack(fill="x")
        data = [
            ("Позиций", str(total_items), c["accent"]),
            ("Единиц всего", str(total_qty), c["success"]),
            ("Накладных", str(total_docs), c["accent"]),
            ("Перемещений", str(total_moves), c["success"]),
        ]
        for i, (label, val, color) in enumerate(data):
            f = tk.Frame(cards, bg=c["panel"], highlightthickness=1,
                         highlightbackground=c["border"])
            f.grid(row=0, column=i, padx=6, pady=6, sticky="nsew")
            cards.columnconfigure(i, weight=1)
            tk.Label(f, text=val, bg=c["panel"], fg=color,
                     font=("Segoe UI", 24, "bold")).pack(pady=(15, 0))
            tk.Label(f, text=label, bg=c["panel"], fg=c["muted"],
                     font=("Segoe UI", 10)).pack(pady=(0, 15))

        cols = tk.Frame(self.dash_frame, bg=c["bg"])
        cols.pack(fill="both", expand=True, pady=10)

        def block(parent, title, rows, col_idx):
            f = tk.Frame(parent, bg=c["panel"], highlightthickness=1,
                         highlightbackground=c["border"])
            f.grid(row=0, column=col_idx, padx=6, pady=6, sticky="nsew")
            parent.columnconfigure(col_idx, weight=1)
            tk.Label(f, text=title, bg=c["panel"], fg=c["fg"],
                     font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(12, 6))
            for name, val in rows:
                row = tk.Frame(f, bg=c["panel"])
                row.pack(fill="x", padx=15, pady=2)
                tk.Label(row, text=name, bg=c["panel"], fg=c["fg"],
                         font=("Segoe UI", 10), anchor="w").pack(side="left")
                tk.Label(row, text=str(val), bg=c["panel"], fg=c["accent"],
                         font=("Segoe UI", 10, "bold")).pack(side="right")
            tk.Frame(f, bg=c["panel"], height=10).pack()

        block(cols, "По статусам",
              [(s, f"{cnt} поз. / {qty} шт.") for s, cnt, qty in by_status], 0)
        block(cols, "Топ-5 сотрудников",
              [(h, f"{cnt} поз. / {qty} шт.") for h, cnt, qty in top_holders], 1)

        cols2 = tk.Frame(self.dash_frame, bg=c["bg"])
        cols2.pack(fill="x", pady=(0, 10))
        block(cols2, "Топ местонахождений", [(l, c2) for l, c2 in top_locations], 0)

        right = tk.Frame(cols2, bg=c["panel"], highlightthickness=1,
                         highlightbackground=c["border"])
        right.grid(row=0, column=1, padx=6, pady=6, sticky="nsew")
        cols2.columnconfigure(1, weight=1)

        tk.Label(right, text="Календарь", bg=c["panel"], fg=c["fg"],
                 font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(12, 4))
        self._build_calendar(right)

        tk.Label(right, text="Мудрость дня", bg=c["panel"], fg=c["fg"],
                 font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=15, pady=(12, 4))
        tk.Label(right, text=self._get_daily_wisdom(),
                 bg=c["panel"], fg=c["muted"],
                 font=("Segoe UI", 10, "italic"),
                 wraplength=280, justify="left").pack(anchor="w", padx=15, pady=(0, 15))

    # ===== ОБНОВЛЕНИЕ СПИСКОВ =====
    def refresh_items(self):
        prev_sel_ids = set()
        for iid in self.tree.selection():
            item_id = self._iid_to_id.get(iid)
            if item_id is not None and item_id > 0:
                prev_sel_ids.add(item_id)

        saved_yview = self.tree.yview()

        for row in self.tree.get_children():
            self.tree.delete(row)

        theme = SETTINGS.get("theme", "solarized_light")
        c = theme_colors()
        self.tree.tag_configure("odd", background=c["row_alt"])
        self.tree.tag_configure("group", background=c["group_bg"],
                                font=("Segoe UI", 10, "bold"))
        statuses = get_statuses()
        for status in statuses:
            self.tree.tag_configure(f"status_{status}",
                                    background=get_status_color(status, theme))
        self.tree.tag_configure("selected_row",
                                background=c["sel_bg"],
                                foreground=c["sel_fg"])

        items = get_items(
            self.search_var.get().strip(),
            self.holder_var.get(),
            self.status_var.get(),
        )

        groups = {}
        order = []
        for row in items:
            inv = row[1]
            if inv not in groups:
                groups[inv] = []
                order.append(inv)
            groups[inv].append(row)

        self._iid_to_id = {}
        self._group_iids = {}

        for inv in order:
            rows = groups[inv]
            if len(rows) > 1:
                parent_vals = ("", f"{inv}  ({len(rows)} поз.)",
                               "", "", "", "", "")
                parent_iid = self.tree.insert(
                    "", "end", text="", values=parent_vals, tags=("group",),
                    open=False)
                child_iids = []
                for i, row in enumerate(rows):
                    item_id = row[0]
                    visible = row[1:]
                    status = row[6] if len(row) > 6 else ""
                    if status in statuses and status != "в эксплуатации":
                        tags = (f"status_{status}",)
                    elif i % 2:
                        tags = ("odd",)
                    else:
                        tags = ()
                    child = self.tree.insert(
                        parent_iid, "end", text="",
                        values=visible, tags=tags)
                    self._iid_to_id[child] = item_id
                    child_iids.append(child)
                self._group_iids[parent_iid] = child_iids
            else:
                row = rows[0]
                item_id = row[0]
                visible = row[1:]
                status = row[6] if len(row) > 6 else ""
                if status in statuses and status != "в эксплуатации":
                    tags = (f"status_{status}",)
                else:
                    tags = ()
                iid = self.tree.insert("", "end", text="", values=visible, tags=tags)
                self._iid_to_id[iid] = item_id

        if self._sort_state:
            col, direction = list(self._sort_state.items())[0]
            self._apply_sort_to_tree(col, direction)

        self._update_selection_colors()
        self.count_label.configure(text=f"Всего: {len(items)}")

        if saved_yview:
            try:
                self.tree.yview_moveto(saved_yview[0])
            except Exception:
                pass

        holders_list = distinct_values("holder")
        holders = ["Все"] + holders_list
        self.holder_cb["values"] = holders
        current_holder = self.holder_var.get()
        if current_holder != "Все" and current_holder not in holders_list:
            self.holder_var.set("Все")

        statuses_in_filter = ["Все"] + statuses
        self.status_cb["values"] = statuses_in_filter
        current_status = self.status_var.get()
        if current_status != "Все" and current_status not in statuses:
            self.status_var.set("Все")

    def _update_selection_colors(self):
        statuses = get_statuses()
        selected = set(self.tree.selection())
        for iid in self.tree.get_children():
            self._update_one(iid, selected, statuses)

    def _update_one(self, iid, selected, statuses):
        if iid in self._group_iids:
            self.tree.item(iid, tags=("group",))
            for child in self._group_iids[iid]:
                self._update_one_child(child, selected, statuses)
            return
        self._update_one_child(iid, selected, statuses)

    def _update_one_child(self, iid, selected, statuses):
        values = self.tree.item(iid, "values")
        status = values[5] if len(values) > 5 else ""
        if iid in selected:
            self.tree.item(iid, tags=("selected_row",))
        else:
            if status in statuses and status != "в эксплуатации":
                self.tree.item(iid, tags=(f"status_{status}",))
            else:
                idx = self.tree.index(iid)
                self.tree.item(iid, tags=("odd",) if idx % 2 else ())

    def refresh_documents(self):
        for row in self.doc_tree.get_children():
            self.doc_tree.delete(row)
        search = self.doc_search_var.get().strip().casefold()
        self._doc_iid_to_id = {}
        count = 0
        for row in get_documents():
            if search and not any(
                search in str(value or "").casefold()
                for value in row[1:]
            ):
                continue
            iid = self.doc_tree.insert("", "end", values=row[1:])
            self._doc_iid_to_id[iid] = row[0]
            count += 1
        if hasattr(self, "doc_count_label"):
            self.doc_count_label.configure(text=f"Всего: {count}")

    def refresh_movements(self):
        for row in self.mov_tree.get_children():
            self.mov_tree.delete(row)
        search = self.mov_search_var.get().strip().casefold()
        self._mov_iid_to_id = {}
        count = 0
        for row in get_movements():
            # row: (id, date, inv_number, item_name, from_holder, to_holder,
            #       from_location, to_location, doc_number)
            if search:
                row_str = " ".join(str(v) for v in row if v is not None).casefold()
                if search not in row_str:
                    continue
            loc_from = row[6] or ""
            loc_to = row[7] or ""
            if loc_from or loc_to:
                loc_display = f"{loc_from or '—'} → {loc_to or '—'}"
            else:
                loc_display = "—"
            # row: (id, date, inv, name, from_h, to_h, from_loc, to_loc, doc)
            values = (
                row[1],  # date
                row[2],  # inv
                row[3],  # name
                row[4],  # from_h
                row[5],  # to_h
                row[6],  # from_loc
                row[7],  # to_loc
                row[8],  # doc
            )
            iid = self.mov_tree.insert("", "end", values=values)
            self._mov_iid_to_id[iid] = row[0]
            count += 1
        if hasattr(self, "mov_count_label"):
            self.mov_count_label.configure(text=f"Всего: {count}")

    def delete_movements(self):
        sel = self.mov_tree.selection()
        if not sel:
            messagebox.showinfo("Инфо", "Выберите записи для удаления")
            return
        preview_lines = []
        for s in sel:
            v = self.mov_tree.item(s, "values")
            preview_lines.append(f"  • {v[0]} — {v[1]} ({v[3] or '?'} → {v[4] or '?'})")
        preview = "\n".join(preview_lines[:10])
        if len(preview_lines) > 10:
            preview += f"\n  … и ещё {len(preview_lines) - 10}"
        if not messagebox.askyesno(
                "Удалить перемещения",
                f"Удалить {len(sel)} записей из журнала перемещений?\n\n{preview}",
                parent=self.root):
            return
        conn = db_conn()
        for s in sel:
            mov_id = self._mov_iid_to_id.get(s)
            if mov_id is not None:
                conn.execute("DELETE FROM movements WHERE id=?", (mov_id,))
        conn.commit()
        conn.close()
        logging.info("Удалено записей перемещений: %d", len(sel))
        self.refresh_movements()
        self.refresh_dashboard()

    # ===== ОПИСАНИЕ ПОЗИЦИИ =====
    def show_item_description(self, item_id, read_only=False):
        row = get_item_by_id(item_id)
        if not row:
            return
        _id, inv, name, holder, location, qty, status, photo_path, date_added = row

        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title(f"Позиция: {inv}")
        screen_w = dlg.winfo_screenwidth()
        screen_h = dlg.winfo_screenheight()
        w = min(820, screen_w - 80)
        h = min(780, screen_h - 100)
        dlg.geometry(f"{w}x{h}")
        dlg.minsize(700, 600)
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        header = tk.Frame(dlg, bg=c["bg"])
        header.pack(fill="x", padx=20, pady=(15, 5))
        tk.Label(header, text=f"{inv} — {name}",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 15, "bold"),
                 anchor="w", justify="left").pack(fill="x")

        info = tk.Frame(dlg, bg=c["panel"], highlightthickness=1,
                        highlightbackground=c["border"])
        info.pack(fill="x", padx=20, pady=(5, 10))

        def field(label, value):
            f = tk.Frame(info, bg=c["panel"])
            f.pack(fill="x", padx=15, pady=4)
            tk.Label(f, text=label, width=16, anchor="w",
                     bg=c["panel"], fg=c["muted"],
                     font=("Segoe UI", 10)).pack(side="left")
            tk.Label(f, text=value or "—", anchor="w",
                     bg=c["panel"], fg=c["fg"],
                     font=("Segoe UI", 10, "bold"),
                     wraplength=560, justify="left").pack(side="left", fill="x", expand=True)

        field("Инв. номер:", inv)
        field("Наименование:", name)
        field("За кем числится:", holder)
        field("Местонахождение:", location)
        field("Количество:", str(qty))
        field("Статус:", status)
        field("Дата:", date_added)

        bottom = tk.Frame(dlg, bg=c["bg"])
        bottom.pack(fill="x", pady=(0, 8))

        def open_edit():
            dlg.destroy()
            for iid, iid_id in self._iid_to_id.items():
                if iid_id == item_id:
                    parent = self.tree.parent(iid)
                    if parent:
                        self.tree.item(parent, open=True)
                    self.tree.selection_set(iid)
                    self.tree.see(iid)
                    break
            self.edit_item()

        if not read_only:
            tk.Button(bottom, text="✎ Редактировать", command=open_edit,
                      bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                      padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                      cursor="hand2", highlightthickness=0).pack(side="left", padx=20)

        tk.Button(bottom, text="Закрыть", command=dlg.destroy,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="right", padx=20)

        photo_frame = tk.Frame(dlg, bg=c["panel"], highlightthickness=1,
                               highlightbackground=c["border"])
        photo_frame.pack(fill="x", padx=20, pady=(0, 10))
        photo_frame.configure(height=380)
        photo_frame.pack_propagate(False)

        tk.Label(photo_frame, text="📷 Фото",
                 bg=c["panel"], fg=c["fg"],
                 font=("Segoe UI", 11, "bold"),
                 anchor="w").pack(fill="x", padx=15, pady=(8, 4))

        preview_frame = tk.Frame(photo_frame, bg=c["panel"])
        preview_frame.pack(fill="both", expand=True, padx=15, pady=(0, 8))

        def render_photo():
            for w in preview_frame.winfo_children():
                w.destroy()
            if photo_path and os.path.exists(photo_path):
                try:
                    if HAS_PIL:
                        img = Image.open(photo_path)
                        img.thumbnail((720, 320), Image.LANCZOS)
                        ph = ImageTk.PhotoImage(img)
                        lbl = tk.Label(preview_frame, image=ph, bg=c["panel"])
                        lbl.image = ph
                        lbl.pack(pady=5)
                    else:
                        tk.Label(preview_frame, text=f"Pillow не установлен\n{photo_path}",
                                 bg=c["panel"], fg=c["muted"],
                                 font=("Segoe UI", 10, "italic"),
                                 justify="center").pack(expand=True, pady=20)
                except Exception as e:
                    tk.Label(preview_frame, text=f"Не удалось открыть фото:\n{e}",
                             bg=c["panel"], fg=c["danger"],
                             font=("Segoe UI", 10)).pack(expand=True, pady=20)
            else:
                tk.Label(preview_frame, text="📷  Фото не прикреплено",
                         bg=c["panel"], fg=c["muted"],
                         font=("Segoe UI", 11, "italic")).pack(expand=True, pady=30)

        render_photo()

        center_window(dlg, self.root)

    # ===== ДИАЛОГИ =====
    def item_dialog(self, title, data=None):
        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title(title)
        screen_h = dlg.winfo_screenheight()
        screen_w = dlg.winfo_screenwidth()
        w = min(600, screen_w - 80)
        h = min(800, screen_h - 100)
        dlg.geometry(f"{w}x{h}")
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        bind_escape(dlg)

        fields = [
            ("Номер *", "inv_number"),
            ("Наименование *", "name"),
            ("За кем числится *", "holder"),
            ("Местонахождение", "location"),
            ("Количество *", "quantity"),
            ("Статус", "status"),
        ]
        entries = {}
        statuses = get_statuses()
        for i, (label, key) in enumerate(fields):
            tk.Label(dlg, text=label, bg=c["bg"], fg=c["fg"],
                     font=("Segoe UI", 10)).grid(row=i, column=0, sticky="w", padx=15, pady=8)
            if key == "status":
                default_status = statuses[0] if statuses else "в эксплуатации"
                var = tk.StringVar(value=default_status)
                cb = ttk.Combobox(dlg, textvariable=var, values=statuses,
                                  state="readonly", width=37)
                cb.grid(row=i, column=1, padx=10, pady=8)
                entries[key] = var
                if data and len(data) > 6 and data[6]:
                    var.set(data[6])
                continue
            if key == "holder":
                e = AutocompleteEntry(
                    dlg,
                    values_getter=lambda: distinct_values("holder"),
                    width=40, bg=c["panel"], fg=c["fg"], relief="flat",
                    highlightthickness=1, highlightbackground=c["border"],
                    font=("Segoe UI", 10), insertbackground=c["fg"])
                e.grid(row=i, column=1, padx=10, pady=8, ipady=4)
                if data:
                    e.insert(0, data[3] if data[3] else "")
                entries[key] = e
                continue
            if key == "location":
                e = AutocompleteEntry(
                    dlg,
                    values_getter=lambda: distinct_values("location"),
                    width=40, bg=c["panel"], fg=c["fg"], relief="flat",
                    highlightthickness=1, highlightbackground=c["border"],
                    font=("Segoe UI", 10), insertbackground=c["fg"])
                e.grid(row=i, column=1, padx=10, pady=8, ipady=4)
                if data:
                    e.insert(0, data[4] if data[4] else "")
                entries[key] = e
                continue
            if key == "inv_number":
                e = AutocompleteEntry(
                    dlg,
                    values_getter=lambda: distinct_values("inv_number"),
                    width=40, bg=c["panel"], fg=c["fg"], relief="flat",
                    highlightthickness=1, highlightbackground=c["border"],
                    font=("Segoe UI", 10), insertbackground=c["fg"])
            else:
                e = tk.Entry(dlg, width=40, bg=c["panel"], fg=c["fg"], relief="flat",
                             highlightthickness=1, highlightbackground=c["border"],
                             font=("Segoe UI", 10), insertbackground=c["fg"])
            e.grid(row=i, column=1, padx=10, pady=8, ipady=4)
            if data:
                if key == "inv_number":
                    e.insert(0, data[1] if data[1] is not None else "")
                elif key == "name":
                    e.insert(0, data[2] if data[2] is not None else "")
                elif key == "quantity":
                    e.insert(0, data[5] if data[5] is not None else "")
            else:
                if key == "inv_number":
                    e.insert(0, next_inv_number())
                elif key == "quantity":
                    e.insert(0, "1")
            entries[key] = e

        result = {}

        def save():
            vals = {}
            for k, v in entries.items():
                vals[k] = v.get().strip()
            if not vals["inv_number"] or not vals["name"] or not vals["holder"]:
                messagebox.showwarning("Внимание", "Заполните обязательные поля (*)")
                return
            try:
                qty = int(vals["quantity"])
                if qty < 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Внимание", "Количество должно быть целым неотрицательным")
                return
            vals["quantity"] = qty
            result["data"] = vals
            dlg.destroy()

        if data is None:
            hint = tk.Label(dlg, text="📷 Фото можно добавить после сохранения позиции",
                            bg=c["bg"], fg=c["muted"],
                            font=("Segoe UI", 9, "italic"))
            hint.grid(row=len(fields), column=0, columnspan=2, pady=(0, 5))

        if data is not None:
            item_id_for_photo = data[0]
            photo_path = data[7] if len(data) > 7 else None

            conn = db_conn()
            cur = conn.cursor()
            cur.execute("SELECT photo FROM items WHERE id=?", (item_id_for_photo,))
            r = cur.fetchone()
            conn.close()
            if r and r[0]:
                photo_path = r[0]

            photo_section = tk.Frame(dlg, bg=c["bg"])
            photo_section.grid(row=len(fields), column=0, columnspan=2, sticky="ew",
                               padx=15, pady=(5, 0))

            tk.Label(photo_section, text="📷 Фото позиции:",
                     bg=c["bg"], fg=c["fg"],
                     font=("Segoe UI", 10, "bold")).pack(anchor="w", pady=(5, 3))

            preview = tk.Frame(photo_section, bg=c["panel"],
                               highlightthickness=1, highlightbackground=c["border"],
                               height=120)
            preview.pack(fill="x", pady=(0, 5))
            preview.pack_propagate(False)

            def render_mini_photo():
                for w in preview.winfo_children():
                    w.destroy()
                if photo_path and os.path.exists(photo_path):
                    try:
                        if HAS_PIL:
                            img = Image.open(photo_path)
                            img.thumbnail((300, 110), Image.LANCZOS)
                            ph = ImageTk.PhotoImage(img)
                            lbl = tk.Label(preview, image=ph, bg=c["panel"])
                            lbl.image = ph
                            lbl.pack(expand=True, pady=3)
                        else:
                            tk.Label(preview, text="(Pillow не установлен)",
                                     bg=c["panel"], fg=c["muted"],
                                     font=("Segoe UI", 9, "italic")).pack(expand=True)
                    except Exception:
                        tk.Label(preview, text="(ошибка загрузки фото)",
                                 bg=c["panel"], fg=c["danger"],
                                 font=("Segoe UI", 9)).pack(expand=True)
                else:
                    tk.Label(preview, text="📷 Фото не прикреплено",
                             bg=c["panel"], fg=c["muted"],
                             font=("Segoe UI", 9, "italic")).pack(expand=True)

            dlg.after_idle(render_mini_photo)

            photo_btns = tk.Frame(photo_section, bg=c["bg"])
            photo_btns.pack(fill="x")

            def do_attach():
                nonlocal photo_path
                fn = filedialog.askopenfilename(
                    parent=dlg,
                    filetypes=[("Изображения", "*.jpg *.jpeg *.png *.bmp *.gif")])
                if not fn:
                    return
                conn = db_conn()
                cur = conn.cursor()
                cur.execute("SELECT photo FROM items WHERE id=?", (item_id_for_photo,))
                old = cur.fetchone()
                old_path = old[0] if old else None
                conn.close()

                dst = os.path.join(PHOTOS_DIR, f"{item_id_for_photo}{os.path.splitext(fn)[1]}")
                try:
                    shutil.copy2(fn, dst)
                    conn = db_conn()
                    conn.execute("UPDATE items SET photo=? WHERE id=?",
                                 (dst, item_id_for_photo))
                    conn.commit()
                    conn.close()
                    if old_path and os.path.exists(old_path) and old_path != dst:
                        try:
                            dst_trash = os.path.join(
                                PHOTOS_TRASH_DIR,
                                f"{item_id_for_photo}_old_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
                                f"{os.path.splitext(old_path)[1]}"
                            )
                            shutil.move(old_path, dst_trash)
                        except Exception:
                            try:
                                os.remove(old_path)
                            except Exception:
                                pass
                    photo_path = dst
                    render_mini_photo()
                    update_photo_btns()
                    self.refresh_items()
                except Exception as e:
                    messagebox.showerror("Ошибка", str(e), parent=dlg)

            def do_delete():
                nonlocal photo_path
                if not messagebox.askyesno(
                        "Удалить фото",
                        f"Удалить фото позиции {data[1]}?\n\n"
                        f"Файл будет перемещён в корзину (photos/trash/), "
                        f"откуда его можно восстановить вручную.",
                        parent=dlg):
                    return
                try:
                    if photo_path and os.path.exists(photo_path):
                        dst_trash = os.path.join(
                            PHOTOS_TRASH_DIR,
                            f"{item_id_for_photo}_deleted_{datetime.now().strftime('%Y%m%d_%H%M%S')}"
                            f"{os.path.splitext(photo_path)[1]}"
                        )
                        shutil.move(photo_path, dst_trash)
                    conn = db_conn()
                    conn.execute("UPDATE items SET photo=NULL WHERE id=?",
                                 (item_id_for_photo,))
                    conn.commit()
                    conn.close()
                    photo_path = None
                    render_mini_photo()
                    update_photo_btns()
                    self.refresh_items()
                except Exception as e:
                    messagebox.showerror("Ошибка", str(e), parent=dlg)

            def update_photo_btns():
                for w in photo_btns.winfo_children():
                    w.destroy()
                if photo_path and os.path.exists(photo_path):
                    tk.Button(photo_btns, text="📷 Изменить фото", command=do_attach,
                              bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                              padx=12, pady=5, font=("Segoe UI", 10),
                              cursor="hand2", highlightthickness=0).pack(side="left", padx=(0, 5))
                    tk.Button(photo_btns, text="🗑 Удалить фото", command=do_delete,
                              bg=c["danger"], fg="#fff", relief="flat", bd=0,
                              padx=12, pady=5, font=("Segoe UI", 10),
                              cursor="hand2", highlightthickness=0).pack(side="left")
                else:
                    tk.Button(photo_btns, text="📷 Добавить фото", command=do_attach,
                              bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                              padx=12, pady=5, font=("Segoe UI", 10),
                              cursor="hand2", highlightthickness=0).pack(side="left")

            update_photo_btns()

        btn_row = tk.Frame(dlg, bg=c["bg"])
        btn_row.grid(row=len(fields) + 1, column=0, columnspan=2, pady=20)
        tk.Button(btn_row, text="Сохранить", command=save, bg=c["success"], fg="#fff",
                  relief="flat", bd=0, padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)
        tk.Button(btn_row, text="Отмена", command=dlg.destroy,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)

        center_window(dlg, self.root)
        self.root.wait_window(dlg)
        return result.get("data")

    def add_item(self):
        vals = self.item_dialog("Добавить позицию")
        if not vals:
            return
        try:
            conn = db_conn()
            conn.execute("""
                INSERT INTO items (inv_number, name, holder, location, quantity, status, date_added)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (vals["inv_number"], vals["name"], vals["holder"], vals["location"],
                  vals["quantity"], vals["status"], datetime.now().strftime("%d.%m.%Y")))
            conn.commit()
            conn.close()
            logging.info("Добавлено: %s", vals["inv_number"])
            self.refresh_items()
            self.refresh_dashboard()
        except Exception as e:
            logging.exception("Ошибка добавления")
            messagebox.showerror("Ошибка", f"Не удалось сохранить:\n{e}")

    def copy_item(self):
        sel = self.tree.selection()
        if len(sel) != 1:
            messagebox.showinfo("Инфо", "Выберите одну позицию для копирования")
            return
        item_id = self._iid_to_id.get(sel[0])
        if item_id is None or item_id < 0:
            messagebox.showinfo("Инфо", "Выберите конкретную позицию (не группу)")
            return
        row = get_item_by_id(item_id)
        if not row:
            return
        fake_row = list(row)
        fake_row[0] = -1
        vals = self.item_dialog("Копировать позицию", data=fake_row)
        if not vals:
            return
        try:
            conn = db_conn()
            conn.execute("""
                INSERT INTO items (inv_number, name, holder, location, quantity, status, date_added)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (vals["inv_number"], vals["name"], vals["holder"], vals["location"],
                  vals["quantity"], vals["status"], datetime.now().strftime("%d.%m.%Y")))
            conn.commit()
            conn.close()
            logging.info("Скопировано: %s", vals["inv_number"])
            self.refresh_items()
            self.refresh_dashboard()
        except Exception as e:
            logging.exception("Ошибка копирования")
            messagebox.showerror("Ошибка", f"Не удалось сохранить:\n{e}")

    def edit_item(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Инфо", "Выберите запись")
            return
        if len(sel) > 1:
            messagebox.showinfo("Инфо", "Выберите одну запись для редактирования")
            return
        item_id = self._iid_to_id.get(sel[0])
        if item_id is None or item_id < 0:
            messagebox.showinfo("Инфо", "Выберите конкретную позицию (не группу)")
            return
        row = get_item_by_id(item_id)
        if not row:
            return
        vals = self.item_dialog("Редактировать", data=row)
        if not vals:
            return
        try:
            conn = db_conn()
            conn.execute("""
                UPDATE items SET inv_number=?, name=?, holder=?, location=?, quantity=?, status=?
                WHERE id=?
            """, (vals["inv_number"], vals["name"], vals["holder"], vals["location"],
                  vals["quantity"], vals["status"], item_id))
            conn.commit()
            conn.close()
            _id_old, inv_old, name_old, holder_old, loc_old, qty_old, st_old, _ph, _da = row
            log_item_change(item_id, vals["inv_number"], "inv_number", inv_old, vals["inv_number"])
            log_item_change(item_id, vals["inv_number"], "name", name_old, vals["name"])
            log_item_change(item_id, vals["inv_number"], "holder", holder_old, vals["holder"])
            log_item_change(item_id, vals["inv_number"], "location", loc_old, vals["location"])
            log_item_change(item_id, vals["inv_number"], "quantity", qty_old, vals["quantity"])
            log_item_change(item_id, vals["inv_number"], "status", st_old, vals["status"])
            logging.info("Изменено: %s", vals["inv_number"])
            self.refresh_items()
            self.refresh_dashboard()
        except Exception as e:
            logging.exception("Ошибка редактирования")
            messagebox.showerror("Ошибка", f"Не удалось сохранить:\n{e}")

    def delete_item(self):
        sel = self.tree.selection()
        if not sel:
            return
        ids = []
        names = []
        inv_numbers = []
        for s in sel:
            if s in self._group_iids:
                continue
            v = self.tree.item(s, "values")
            item_id = self._iid_to_id.get(s)
            if item_id is None or item_id < 0:
                continue
            inv = v[0] if len(v) > 0 else ""
            name = v[1] if len(v) > 1 else ""
            ids.append(item_id)
            names.append(f"  • {inv} — {name}")
            inv_numbers.append(inv)
        if not ids:
            messagebox.showinfo("Инфо", "Не выбрано ни одной конкретной позиции")
            return

        used_map = item_used_in_documents(inv_numbers)
        used_in = set()
        for inv in inv_numbers:
            for num in used_map.get(str(inv).strip(), []):
                used_in.add(num)

        preview = "\n".join(names[:10])
        if len(names) > 10:
            preview += f"\n  … и ещё {len(names) - 10}"

        if used_in:
            used_list = ", ".join(str(n) for n in sorted(used_in))
            if not messagebox.askyesno(
                    "Позиция в накладной",
                    f"Удаляемые позиции есть в накладных № {used_list}.\n\n"
                    f"Если удалить, в истории накладной останется запись,\n"
                    f"но самой позиции уже не будет.\n\n"
                    f"Удалить {len(ids)} записей?\n\n{preview}",
                    parent=self.root):
                return
        else:
            if not messagebox.askyesno("Подтверждение",
                                       f"Удалить {len(ids)} записей?\n\n{preview}",
                                       parent=self.root):
                return

        conn = db_conn()
        for item_id in ids:
            conn.execute("DELETE FROM items WHERE id=?", (item_id,))
        conn.commit()
        conn.close()
        logging.info("Удалено записей: %d", len(ids))
        self.refresh_items()
        self.refresh_dashboard()

    def move_dialog(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Инфо", "Выберите позиции для перемещения")
            return
        ids = []
        rows = []
        for s in sel:
            if s in self._group_iids:
                continue
            v = self.tree.item(s, "values")
            item_id = self._iid_to_id.get(s)
            if item_id is None or item_id < 0:
                continue
            ids.append(item_id)
            rows.append(v)
        if not ids:
            messagebox.showinfo("Инфо", "Не выбрано ни одной конкретной позиции")
            return

        cur_locations = {v[3] for v in rows}
        cur_statuses = {v[5] for v in rows}
        common_location = list(cur_locations)[0] if len(cur_locations) == 1 else ""
        common_status = list(cur_statuses)[0] if len(cur_statuses) == 1 else ""

        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title("Перемещение позиций")
        dlg.geometry("560x460")
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text=f"Перемещение ({len(ids)} поз.)",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 14, "bold")).pack(pady=(15, 5))
        tk.Label(dlg, text="Текущие значения подставлены — поменяй только нужное",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 9, "italic")).pack(pady=(0, 10))

        info_frame = tk.Frame(dlg, bg=c["bg"])
        info_frame.pack(fill="x", padx=15, pady=(0, 8))
        tk.Label(info_frame, text="Сейчас:", bg=c["bg"], fg=c["fg"],
                 font=("Segoe UI", 10, "bold")).pack(anchor="w")
        if len(ids) == 1:
            info_txt = f"  {rows[0][0]} — {rows[0][1]}"
            tk.Label(info_frame, text=info_txt, bg=c["bg"], fg=c["muted"],
                     font=("Segoe UI", 9)).pack(anchor="w")
        else:
            tk.Label(info_frame, text=f"  {len(ids)} позиций (подробности в таблице)",
                     bg=c["bg"], fg=c["muted"],
                     font=("Segoe UI", 9)).pack(anchor="w")

        def labeled_field(parent, label, default_value, values_getter=None):
            f = tk.Frame(parent, bg=c["bg"])
            f.pack(fill="x", padx=15, pady=5)
            tk.Label(f, text=label, width=18, anchor="w",
                     bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10)).pack(side="left")
            if values_getter is not None:
                e = AutocompleteEntry(
                    f, values_getter=values_getter,
                    bg=c["panel"], fg=c["fg"], relief="flat",
                    highlightthickness=1, highlightbackground=c["border"],
                    insertbackground=c["fg"])
            else:
                e = tk.Entry(f, bg=c["panel"], fg=c["fg"], relief="flat",
                             highlightthickness=1, highlightbackground=c["border"],
                             insertbackground=c["fg"])
            e.insert(0, default_value)
            e.pack(side="left", fill="x", expand=True, ipady=4)
            return e

        tk.Label(dlg, text="Переместить:", bg=c["bg"], fg=c["fg"],
                 font=("Segoe UI", 10, "bold")).pack(anchor="w", padx=15, pady=(8, 2))
        new_holder_e = labeled_field(dlg, "Новый владелец *", "",
                                     values_getter=lambda: distinct_values("holder"))
        new_location_e = labeled_field(dlg, "Новое место", common_location,
                                       values_getter=lambda: distinct_values("location"))

        f = tk.Frame(dlg, bg=c["bg"])
        f.pack(fill="x", padx=15, pady=5)
        tk.Label(f, text="Статус", width=18, anchor="w",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10)).pack(side="left")
        statuses = get_statuses()
        default_status = common_status if common_status in statuses else (statuses[0] if statuses else "в эксплуатации")
        status_var = tk.StringVar(value=default_status)
        ttk.Combobox(f, textvariable=status_var, values=statuses,
                     state="readonly", width=30).pack(side="left", fill="x", expand=True, ipady=2)

        note_e = labeled_field(dlg, "Примечание", "")

        if len(ids) > 1:
            tk.Label(dlg, text="⚠ Новые значения применятся ко всем выбранным позициям",
                     bg=c["bg"], fg=c["danger"],
                     font=("Segoe UI", 9, "italic")).pack(pady=(5, 0))

        def do_move():
            new_holder = new_holder_e.get().strip()
            new_location = new_location_e.get().strip()
            new_status = status_var.get()
            note = note_e.get().strip()
            if not new_holder:
                messagebox.showwarning("Внимание", "Укажи нового владельца", parent=dlg)
                return
            moved, errors = move_items(ids, new_holder, new_location, new_status,
                                       reason="перемещение", note=note)
            messagebox.showinfo("Готово",
                                f"Перемещено: {moved}\nОшибок: {errors}",
                                parent=dlg)
            dlg.destroy()
            self.refresh_items()
            self.refresh_movements()
            self.refresh_dashboard()

        btns = tk.Frame(dlg, bg=c["bg"])
        btns.pack(pady=15)
        tk.Button(btns, text="Переместить", command=do_move,
                  bg=c["success"], fg="#fff", relief="flat", bd=0,
                  padx=25, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)
        tk.Button(btns, text="Отмена", command=dlg.destroy,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)

        center_window(dlg, self.root)
        new_holder_e.focus_set()

    def show_item_history(self):
        sel = self.tree.selection()
        if not sel:
            return
        s = sel[0]
        if s in self._group_iids:
            child = self._group_iids[s][0]
            v = self.tree.item(child, "values")
        else:
            v = self.tree.item(s, "values")
        inv = v[0]
        name = v[1]
        conn = db_conn()
        cur = conn.cursor()
        cur.execute("""
            SELECT date, from_holder, to_holder, doc_number, note
            FROM movements WHERE inv_number=? ORDER BY id DESC
        """, (inv,))
        rows = cur.fetchall()
        conn.close()

        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title(f"История: {inv}")
        dlg.geometry("800x540")
        dlg.minsize(600, 400)
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text=f"История перемещений: {inv} — {name}",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 13, "bold")).pack(pady=(15, 5))

        if not rows:
            tk.Label(dlg, text="Перемещений не было",
                     bg=c["bg"], fg=c["muted"],
                     font=("Segoe UI", 11, "italic")).pack(pady=30)
        else:
            frame = tk.Frame(dlg, bg=c["bg"])
            frame.pack(fill="both", expand=True, padx=15, pady=10)

            txt = tk.Text(
                frame, wrap="word", height=18,
                bg=c["panel"], fg=c["fg"],
                relief="flat", bd=0,
                highlightthickness=1, highlightbackground=c["border"],
                font=("Segoe UI", 10), insertbackground=c["fg"],
                padx=10, pady=8,
            )
            ys = ttk.Scrollbar(frame, orient="vertical", command=txt.yview)
            xs = ttk.Scrollbar(frame, orient="horizontal", command=txt.xview)
            txt.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)

            txt.grid(row=0, column=0, sticky="nsew")
            ys.grid(row=0, column=1, sticky="ns")
            xs.grid(row=1, column=0, sticky="ew")
            frame.rowconfigure(0, weight=1)
            frame.columnconfigure(0, weight=1)

            txt.tag_configure("date", foreground=c["muted"],
                              font=("Segoe UI", 10))
            txt.tag_configure("arrow", foreground=c["accent"],
                              font=("Segoe UI", 10, "bold"))
            txt.tag_configure("doc", foreground=c["muted"],
                              font=("Segoe UI", 9, "italic"))
            txt.tag_configure("note", foreground=c["fg"],
                              font=("Segoe UI", 10),
                              lmargin1=20, lmargin2=20)
            txt.tag_configure("sep", foreground=c["border"])

            for i, r in enumerate(rows):
                date, from_h, to_h, doc_num, note = r
                doc_display = doc_num if doc_num and doc_num != 0 else "—"
                txt.insert("end", f"📅 {date}\n", "date")
                txt.insert("end", f"   👤 {from_h or '—'} ", "arrow")
                txt.insert("end", f"➜ {to_h or '—'}", "arrow")
                txt.insert("end", f"   📄 Накл. № {doc_display}\n", "doc")
                txt.insert("end", f"   💬 {note or '—'}\n", "note")
                if i < len(rows) - 1:
                    txt.insert("end", "─" * 70 + "\n", "sep")
            txt.configure(state="disabled")

        tk.Button(dlg, text="Закрыть", command=dlg.destroy,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(pady=(10, 15))

        center_window(dlg, self.root)

    def show_item_changes(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Инфо", "Выберите позицию")
            return
        s = sel[0]
        if s in self._group_iids:
            child = self._group_iids[s][0]
            item_id = self._iid_to_id.get(child)
            v = self.tree.item(child, "values")
        else:
            item_id = self._iid_to_id.get(s)
            v = self.tree.item(s, "values")
        if item_id is None or item_id < 0:
            return
        inv = v[0]
        conn = db_conn()
        cur = conn.cursor()
        cur.execute("""
            SELECT changed_at, field, old_value, new_value
            FROM item_history WHERE item_id=? ORDER BY id DESC
        """, (item_id,))
        rows = cur.fetchall()
        conn.close()

        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title(f"История изменений: {inv}")
        dlg.geometry("720x460")
        dlg.minsize(500, 320)
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text=f"История изменений: {inv}",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 13, "bold")).pack(pady=(15, 5))

        if not rows:
            tk.Label(dlg, text="Изменений не было",
                     bg=c["bg"], fg=c["muted"],
                     font=("Segoe UI", 11, "italic")).pack(pady=30)
        else:
            frame = tk.Frame(dlg, bg=c["bg"])
            frame.pack(fill="both", expand=True, padx=15, pady=10)
            cols = ("date", "field", "old", "new")
            tree = ttk.Treeview(frame, columns=cols, show="headings", height=15)
            for k, (txt, w) in {
                "date": ("Дата", 150),
                "field": ("Поле", 120),
                "old": ("Было", 200),
                "new": ("Стало", 200),
            }.items():
                tree.heading(k, text=txt)
                tree.column(k, width=w, anchor="w", stretch=True)
            ys = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
            xs = ttk.Scrollbar(frame, orient="horizontal", command=tree.xview)
            tree.configure(yscroll=ys.set, xscroll=xs.set)
            tree.grid(row=0, column=0, sticky="nsew")
            ys.grid(row=0, column=1, sticky="ns")
            xs.grid(row=1, column=0, sticky="ew")
            frame.rowconfigure(0, weight=1)
            frame.columnconfigure(0, weight=1)
            field_names = {
                "inv_number": "Инв. номер", "name": "Наименование",
                "holder": "За кем числится", "location": "Местонахождение",
                "quantity": "Кол-во", "status": "Статус",
            }
            for r in rows:
                tree.insert("", "end", values=(r[0], field_names.get(r[1], r[1]),
                                               r[2] or "—", r[3] or "—"))

        tk.Button(dlg, text="Закрыть", command=dlg.destroy,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(pady=(10, 15))

        center_window(dlg, self.root)

    def group_edit(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Инфо", "Выберите несколько записей")
            return
        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title("Групповое изменение")
        dlg.geometry("480x340")
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text=f"Выбрано записей: {len(sel)}", bg=c["bg"], fg=c["fg"],
                 font=("Segoe UI", 11, "bold")).pack(pady=10)

        result = {}

        def ask_entry(label, key):
            f = tk.Frame(dlg, bg=c["bg"])
            f.pack(fill="x", padx=15, pady=6)
            tk.Label(f, text=label, width=15, anchor="w",
                     bg=c["bg"], fg=c["fg"]).pack(side="left")
            e = AutocompleteEntry(
                f, values_getter=lambda k=key: distinct_values(k),
                bg=c["panel"], fg=c["fg"], relief="flat",
                highlightthickness=1, highlightbackground=c["border"],
                insertbackground=c["fg"])
            e.pack(side="left", fill="x", expand=True, ipady=3)
            result[key] = e

        ask_entry("Местонахождение:", "location")
        ask_entry("За кем числится:", "holder")

        f = tk.Frame(dlg, bg=c["bg"])
        f.pack(fill="x", padx=15, pady=6)
        tk.Label(f, text="Статус:", width=15, anchor="w",
                 bg=c["bg"], fg=c["fg"]).pack(side="left")
        status_var = tk.StringVar(value="")
        ttk.Combobox(f, textvariable=status_var,
                     values=[""] + get_statuses(),
                     state="readonly").pack(side="left", fill="x", expand=True, ipady=2)
        result["status"] = status_var

        def apply():
            conn = db_conn()
            for s in sel:
                if s in self._group_iids:
                    continue
                item_id = self._iid_to_id.get(s)
                if item_id is None or item_id < 0:
                    continue
                for k, e in result.items():
                    v = e.get().strip()
                    if v:
                        conn.execute(f"UPDATE items SET {k}=? WHERE id=?", (v, item_id))
            conn.commit()
            conn.close()
            logging.info("Групповое изменение: %d записей", len(sel))
            dlg.destroy()
            self.refresh_items()
            self.refresh_dashboard()

        tk.Button(dlg, text="Применить", command=apply, bg=c["accent"], fg=c["accent_fg"],
                  relief="flat", bd=0, padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(pady=15)

        center_window(dlg, self.root)

    def bulk_add_dialog(self):
        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title("Массовое добавление")
        dlg.geometry("900x780")
        dlg.minsize(700, 600)
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text="Массовое добавление",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 14, "bold")).pack(pady=(15, 5))
        tk.Label(dlg, text="Заполни общие поля один раз и добавь список вещей",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 9, "italic")).pack(pady=(0, 10))

        common_frame = tk.Frame(dlg, bg=c["bg"])
        common_frame.pack(fill="x", padx=15, pady=(0, 8))

        def make_label(parent, text):
            return tk.Label(parent, text=text, bg=c["bg"], fg=c["fg"],
                            font=("Segoe UI", 10), width=18, anchor="w")

        r1 = tk.Frame(common_frame, bg=c["bg"])
        r1.pack(fill="x", pady=4)
        make_label(r1, "За кем числится *").pack(side="left")
        holder_e = AutocompleteEntry(
            r1, values_getter=lambda: distinct_values("holder"),
            bg=c["panel"], fg=c["fg"], relief="flat",
            highlightthickness=1, highlightbackground=c["border"],
            font=("Segoe UI", 10), insertbackground=c["fg"])
        holder_e.pack(side="left", fill="x", expand=True, ipady=3)

        r2 = tk.Frame(common_frame, bg=c["bg"])
        r2.pack(fill="x", pady=4)
        make_label(r2, "Местонахождение").pack(side="left")
        loc_e = AutocompleteEntry(
            r2, values_getter=lambda: distinct_values("location"),
            bg=c["panel"], fg=c["fg"], relief="flat",
            highlightthickness=1, highlightbackground=c["border"],
            font=("Segoe UI", 10), insertbackground=c["fg"])
        loc_e.pack(side="left", fill="x", expand=True, ipady=3)

        r3 = tk.Frame(common_frame, bg=c["bg"])
        r3.pack(fill="x", pady=4)
        make_label(r3, "Статус").pack(side="left")
        statuses = get_statuses()
        status_var = tk.StringVar(value=statuses[0] if statuses else "в эксплуатации")
        ttk.Combobox(r3, textvariable=status_var, values=statuses,
                     state="readonly", width=22).pack(side="left", padx=(0, 15))
        tk.Label(r3, text="Кол-во:", bg=c["bg"], fg=c["fg"],
                 font=("Segoe UI", 10)).pack(side="left", padx=(0, 4))
        qty_e = tk.Entry(r3, width=6, bg=c["panel"], fg=c["fg"], relief="flat",
                         highlightthickness=1, highlightbackground=c["border"],
                         font=("Segoe UI", 10), insertbackground=c["fg"])
        qty_e.insert(0, "1")
        qty_e.pack(side="left", ipady=3)

        tk.Label(dlg, text="Список вещей (номер + наименование):",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10, "bold")
                 ).pack(anchor="w", padx=15, pady=(10, 4))

        list_frame = tk.Frame(dlg, bg=c["bg"])
        list_frame.pack(fill="both", expand=True, padx=15, pady=(0, 6))

        cols = ("inv", "name")
        bulk_tree = ttk.Treeview(list_frame, columns=cols, show="headings", height=12)
        bulk_tree.heading("inv", text="Инв. номер")
        bulk_tree.heading("name", text="Наименование")
        bulk_tree.column("inv", width=140, anchor="w")
        bulk_tree.column("name", width=600, anchor="w")
        ys = ttk.Scrollbar(list_frame, orient="vertical", command=bulk_tree.yview)
        bulk_tree.configure(yscroll=ys.set)
        bulk_tree.pack(side="left", fill="both", expand=True)
        ys.pack(side="right", fill="y")

        add_row_frame = tk.Frame(dlg, bg=c["bg"])
        add_row_frame.pack(fill="x", padx=15, pady=(0, 8))

        inv_entry = AutocompleteEntry(
            add_row_frame, values_getter=lambda: distinct_values("inv_number"),
            width=20, bg=c["panel"], fg=c["fg"],
            relief="flat", highlightthickness=1,
            highlightbackground=c["border"],
            font=("Segoe UI", 10), insertbackground=c["fg"])
        inv_entry.pack(side="left", padx=(0, 5), ipady=3)

        name_entry = tk.Entry(add_row_frame, bg=c["panel"], fg=c["fg"],
                              relief="flat", highlightthickness=1,
                              highlightbackground=c["border"],
                              font=("Segoe UI", 10), insertbackground=c["fg"])
        name_entry.pack(side="left", fill="x", expand=True, padx=(0, 5), ipady=3)

        def add_current_row(*args):
            inv = inv_entry.get().strip()
            nm = name_entry.get().strip()
            if not inv or not nm:
                messagebox.showwarning("Внимание", "Введите номер и наименование", parent=dlg)
                return
            bulk_tree.insert("", "end", values=(inv, nm))
            inv_entry.delete(0, "end")
            name_entry.delete(0, "end")
            inv_entry.focus_set()

        tk.Button(add_row_frame, text="+ Добавить строку", command=add_current_row,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=12, pady=6, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left")

        inv_entry.bind("<Return>", add_current_row)
        name_entry.bind("<Return>", add_current_row)

        def delete_selected():
            for s in bulk_tree.selection():
                bulk_tree.delete(s)

        def import_excel_into_bulk():
            fn = filedialog.askopenfilename(parent=dlg, filetypes=[("Excel", "*.xlsx")])
            if not fn:
                return
            try:
                wb2 = load_workbook(fn)
                ws2 = wb2.active
                added = 0
                for row in ws2.iter_rows(min_row=2, values_only=True):
                    if not row or not row[0]:
                        continue
                    inv = str(row[0]).strip()
                    nm = str(row[1]).strip() if len(row) > 1 and row[1] else ""
                    if inv and nm:
                        bulk_tree.insert("", "end", values=(inv, nm))
                        added += 1
                messagebox.showinfo("Импорт", f"Добавлено в список: {added}", parent=dlg)
            except Exception as e:
                messagebox.showerror("Ошибка", str(e), parent=dlg)

        tools = tk.Frame(dlg, bg=c["bg"])
        tools.pack(fill="x", padx=15, pady=(0, 8))
        tk.Button(tools, text="✖ Удалить выбранные", command=delete_selected,
                  bg=c["danger"], fg="#fff", relief="flat", bd=0,
                  padx=12, pady=6, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=(0, 5))
        tk.Button(tools, text="📥 Загрузить из Excel", command=import_excel_into_bulk,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=12, pady=6, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)
        tk.Label(tools, text="(A: номер, B: наименование)",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 9, "italic")).pack(side="left", padx=8)

        bottom = tk.Frame(dlg, bg=c["bg"])
        bottom.pack(fill="x", padx=15, pady=(6, 15))

        def save_all():
            holder = holder_e.get().strip()
            location = loc_e.get().strip()
            status = status_var.get().strip()
            try:
                qty = int(qty_e.get())
                if qty < 0:
                    raise ValueError
            except ValueError:
                messagebox.showwarning("Внимание", "Количество должно быть целым неотрицательным", parent=dlg)
                return
            if not holder:
                messagebox.showwarning("Внимание", "Укажите, за кем числится", parent=dlg)
                return
            rows = []
            for item in bulk_tree.get_children():
                vals = bulk_tree.item(item, "values")
                rows.append((vals[0], vals[1]))
            if not rows:
                messagebox.showwarning("Внимание", "Список вещей пуст", parent=dlg)
                return
            common = {"holder": holder, "location": location,
                      "status": status, "quantity": qty}
            added, dup, errors, detail = bulk_add_items(common, rows)
            msg = f"Добавлено: {added}\nДубликатов: {dup}\nОшибок: {errors}"
            if detail:
                msg += "\n\n" + "\n".join(detail[:15])
                if len(detail) > 15:
                    msg += f"\n… и ещё {len(detail) - 15}"
            messagebox.showinfo("Готово", msg, parent=dlg)
            dlg.destroy()
            self.refresh_items()
            self.refresh_dashboard()

        tk.Button(bottom, text="Сохранить всё", command=save_all,
                  bg=c["success"], fg="#fff", relief="flat", bd=0,
                  padx=25, pady=10, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=(0, 5))
        tk.Button(bottom, text="Отмена", command=dlg.destroy,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=10, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left")

        center_window(dlg, self.root)
        inv_entry.focus_set()

    def export_all(self):
        items = get_items(self.search_var.get().strip(),
                          self.holder_var.get(), self.status_var.get())
        if not items:
            messagebox.showinfo("Инфо", "Нет данных")
            return
        fn = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Инвентарь_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
        if not fn:
            return
        try:
            self.root.config(cursor="watch")
            self.root.update_idletasks()
            export_inventory(items, fn)
            self.root.config(cursor="")
            logging.info("Экспорт: %s (%d)", fn, len(items))
            messagebox.showinfo("Готово", f"Сохранено:\n{fn}")
        except Exception as e:
            self.root.config(cursor="")
            messagebox.showerror("Ошибка", str(e))

    def export_all_pdf(self):
        if not HAS_REPORTLAB:
            messagebox.showerror(
                "Нет reportlab",
                "Для экспорта в PDF установите библиотеку:\n\n"
                "    pip install reportlab\n\n"
                "Затем перезапустите приложение.")
            return
        items = get_items(self.search_var.get().strip(),
                          self.holder_var.get(), self.status_var.get())
        if not items:
            messagebox.showinfo("Инфо", "Нет данных")
            return
        fn = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            initialfile=f"Инвентарь_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf")
        if not fn:
            return
        try:
            self.root.config(cursor="watch")
            self.root.update_idletasks()
            export_inventory_pdf(items, fn, title="Инвентарь")
            self.root.config(cursor="")
            logging.info("Экспорт PDF: %s (%d)", fn, len(items))
            messagebox.showinfo("Готово", f"PDF сохранён:\n{fn}")
        except Exception as e:
            self.root.config(cursor="")
            logging.exception("Ошибка экспорта PDF")
            messagebox.showerror("Ошибка PDF", str(e))

    def _pdf_not_installed(self):
        messagebox.showinfo(
            "PDF недоступен",
            "Для экспорта в PDF установите библиотеку:\n\n"
            "    pip install reportlab\n\n"
            "Затем перезапустите приложение.")

    def download_template(self):
        fn = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            initialfile="Шаблон_импорта_инвентаря.xlsx")
        if not fn:
            return
        try:
            create_import_template(fn)
            messagebox.showinfo("Готово",
                                f"Шаблон сохранён:\n{fn}\n\n"
                                f"Заполни его и используй «Импорт → Загрузить Excel».")
        except Exception as e:
            messagebox.showerror("Ошибка", str(e))

    def open_import_dialog(self):
        ImportDropDialog(self.root, self)

    def import_csv_dialog(self):
        fn = filedialog.askopenfilename(
            parent=self.root,
            filetypes=[("CSV", "*.csv"), ("Все файлы", "*.*")])
        if not fn:
            return
        try:
            self.root.config(cursor="watch")
            self.root.update_idletasks()
            added, dup, errors = import_csv(fn)
            self.root.config(cursor="")
            messagebox.showinfo("Импорт CSV",
                                f"Файл: {os.path.basename(fn)}\n\n"
                                f"Добавлено: {added}\nДублей: {dup}\nОшибок: {errors}")
            self.refresh_items()
            self.refresh_dashboard()
        except Exception as e:
            self.root.config(cursor="")
            messagebox.showerror("Ошибка импорта CSV", str(e))

    def ask_label_params(self):
        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title("Печать номеров")
        dlg.geometry("480x440")
        dlg.minsize(440, 400)
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text="Настройки бирок", bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 14, "bold")).pack(pady=(15, 5))
        tk.Label(dlg, text="Выберите, что печатать и сколько копий",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 9, "italic")).pack(pady=(0, 10))

        # --- Что печатать ---
        mode_row = tk.Frame(dlg, bg=c["bg"])
        mode_row.pack(fill="x", padx=15, pady=6)
        tk.Label(mode_row, text="Что печатать:", width=18, anchor="w",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10)).pack(side="left")

        mode_labels = {
            "Только номер": "number",
            "Номер + кабинет": "number_location",
            "Номер + ФИО": "number_holder",
            "Номер + ФИО + кабинет": "number_holder_location",
        }
        # По умолчанию — пусто, пользователь сам выберет из списка
        mode_var = tk.StringVar(value="")
        mode_cb = ttk.Combobox(mode_row, textvariable=mode_var,
                               values=list(mode_labels.keys()),
                               state="readonly", width=28)
        mode_cb.pack(side="left", fill="x", expand=True)

        # --- Копий на позицию ---
        copies_row = tk.Frame(dlg, bg=c["bg"])
        copies_row.pack(fill="x", padx=15, pady=6)
        tk.Label(copies_row, text="Копий на позицию:", width=18, anchor="w",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10)).pack(side="left")
        copies_var = tk.StringVar(value="1")
        copies_e = tk.Entry(copies_row, textvariable=copies_var, width=6,
                            bg=c["panel"], fg=c["fg"], relief="flat",
                            highlightthickness=1, highlightbackground=c["border"],
                            insertbackground=c["fg"])
        copies_e.pack(side="left", ipady=3)
        tk.Label(copies_row, text="(0 = по количеству единиц)",
                 bg=c["bg"], fg=c["muted"],
                 font=("Segoe UI", 9, "italic")).pack(side="left", padx=6)

        # --- Бирок в ряд ---
        per_row_row = tk.Frame(dlg, bg=c["bg"])
        per_row_row.pack(fill="x", padx=15, pady=6)
        tk.Label(per_row_row, text="Бирок в ряд:", width=18, anchor="w",
                 bg=c["bg"], fg=c["fg"], font=("Segoe UI", 10)).pack(side="left")
        per_row_var = tk.IntVar(value=SETTINGS.get("labels_per_row", 3))
        ttk.Combobox(per_row_row, textvariable=per_row_var, values=[2, 3, 4],
                     state="readonly", width=5).pack(side="left")

        result = {}

        def ok():
            mode_label_ru = mode_var.get().strip()
            if not mode_label_ru:
                messagebox.showwarning("Внимание",
                                       "Выберите, что печатать на бирке",
                                       parent=dlg)
                return
            try:
                copies = int(copies_var.get())
                if copies < 0:
                    copies = 0
            except ValueError:
                copies = 1
            result["data"] = {
                "per_row": per_row_var.get(),
                "copies": copies,
                "mode": mode_labels.get(mode_label_ru, "number_holder_location"),
                "mode_label": mode_label_ru,
            }
            dlg.destroy()

        btns = tk.Frame(dlg, bg=c["bg"])
        btns.pack(pady=15)
        tk.Button(btns, text="Сформировать", command=ok,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=20, pady=10, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)
        tk.Button(btns, text="Отмена", command=dlg.destroy,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=10, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)

        center_window(dlg, self.root)
        self.root.wait_window(dlg)
        return result.get("data")

    def print_labels(self):
        sel = self.tree.selection()
        items = []
        for s in sel:
            if s in self._group_iids:
                for child in self._group_iids[s]:
                    v = self.tree.item(child, "values")
                    items.append((v[0], v[1], v[2], v[3], int(v[4])))
            else:
                v = self.tree.item(s, "values")
                item_id = self._iid_to_id.get(s)
                if item_id is not None and item_id > 0:
                    items.append((v[0], v[1], v[2], v[3], int(v[4])))
        if not items:
            rows = get_items(self.search_var.get().strip(),
                             self.holder_var.get(), self.status_var.get())
            items = [(r[1], r[2], r[3], r[4], r[5]) for r in rows]
            title = f"Будет напечатано: все видимые ({len(items)})"
        else:
            title = f"Выбрано позиций: {len(items)}"
        if not items:
            messagebox.showinfo("Инфо", "Нет позиций для печати")
            return

        if not messagebox.askyesno(
                "Печать номеров",
                f"{title}\n\n"
                f"Будут сформированы бирки (сетка наклеек).\n"
                f"Продолжить?"):
            return

        params = self.ask_label_params()
        if not params:
            return
        SETTINGS["labels_per_row"] = params["per_row"]
        save_settings(SETTINGS)

        fn = filedialog.asksaveasfilename(
            defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")],
            initialfile=f"Бирки_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx")
        if not fn:
            return
        try:
            self.root.config(cursor="watch")
            self.root.update_idletasks()
            create_labels_document(
                items, fn,
                per_row=params["per_row"],
                copies_per_item=params.get("copies", 1),
                label_mode=params.get("mode", "number_holder_location"),
            )
            self.root.config(cursor="")
            logging.info("Печать номеров: %s (%d)", fn, len(items))
            messagebox.showinfo(
                "Готово",
                f"Бирки сохранены:\n{fn}\n\n"
                f"Режим: {params.get('mode_label', 'Выбрано')}\n"
                f"Копий на позицию: {params.get('copies', 1)}")
        except Exception as e:
            self.root.config(cursor="")
            logging.exception("Ошибка печати номеров")
            messagebox.showerror("Ошибка", str(e))

    def ask_document_params(self, doc_number, init_from="", init_to="", init_location=""):
        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title("Параметры накладной")
        dlg.geometry("540x500")
        dlg.minsize(500, 460)
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text=f"Накладная № {doc_number}", bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 14, "bold")).pack(pady=(15, 8))

        # --- Поля ---
        fields = [("От кого (ФИО)", init_from),
                  ("Кому (ФИО)", init_to),
                  ("Основание", "перемещение")]
        entries = {}
        for label, default in fields:
            f = tk.Frame(dlg, bg=c["bg"])
            f.pack(fill="x", padx=15, pady=6)
            tk.Label(f, text=label, width=15, anchor="w",
                     bg=c["bg"], fg=c["fg"]).pack(side="left")
            if "ФИО" in label:
                e = AutocompleteEntry(
                    f, values_getter=lambda: distinct_values("holder"),
                    bg=c["panel"], fg=c["fg"], relief="flat",
                    highlightthickness=1, highlightbackground=c["border"],
                    insertbackground=c["fg"])
            else:
                e = tk.Entry(f, bg=c["panel"], fg=c["fg"], relief="flat",
                             highlightthickness=1, highlightbackground=c["border"],
                             insertbackground=c["fg"])
            e.insert(0, default)
            e.pack(side="left", fill="x", expand=True, ipady=3)
            entries[label] = e

        # --- Новое местоположение ---
        loc_row = tk.Frame(dlg, bg=c["bg"])
        loc_row.pack(fill="x", padx=15, pady=6)
        tk.Label(loc_row, text="Новое место", width=15, anchor="w",
                 bg=c["bg"], fg=c["fg"]).pack(side="left")
        loc_e = AutocompleteEntry(
            loc_row, values_getter=lambda: distinct_values("location"),
            bg=c["panel"], fg=c["fg"], relief="flat",
            highlightthickness=1, highlightbackground=c["border"],
            insertbackground=c["fg"])
        loc_e.insert(0, init_location)
        loc_e.pack(side="left", fill="x", expand=True, ipady=3)

        # --- Формат файла ---
        fmt_row = tk.Frame(dlg, bg=c["bg"])
        fmt_row.pack(fill="x", padx=15, pady=6)
        tk.Label(fmt_row, text="Формат файла", width=15, anchor="w",
                 bg=c["bg"], fg=c["fg"]).pack(side="left")

        format_choices = ["Excel (.xlsx)"]
        if HAS_REPORTLAB:
            format_choices.append("PDF (.pdf)")

        fmt_var = tk.StringVar(value=format_choices[0])
        fmt_cb = ttk.Combobox(fmt_row, textvariable=fmt_var,
                              values=format_choices, state="readonly", width=25)
        fmt_cb.pack(side="left", fill="x", expand=True)

        # --- Чекбоксы ---
        update_owner = tk.BooleanVar(value=SETTINGS.get("update_holder_on_doc", True))
        tk.Checkbutton(dlg, text="Обновить владельца у выбранных позиций после создания",
                       variable=update_owner, bg=c["bg"], fg=c["fg"],
                       selectcolor=c["panel"], activebackground=c["bg"],
                       activeforeground=c["fg"], highlightthickness=0
                       ).pack(anchor="w", padx=15, pady=(10, 0))

        update_location = tk.BooleanVar(value=False)
        tk.Checkbutton(dlg, text="Обновить местоположение у выбранных позиций",
                       variable=update_location, bg=c["bg"], fg=c["fg"],
                       selectcolor=c["panel"], activebackground=c["bg"],
                       activeforeground=c["fg"], highlightthickness=0
                       ).pack(anchor="w", padx=15, pady=(4, 0))

        result = {}

        def ok():
            chosen_fmt = fmt_var.get()
            result["data"] = {
                "from_holder": entries["От кого (ФИО)"].get().strip(),
                "to_holder": entries["Кому (ФИО)"].get().strip(),
                "reason": entries["Основание"].get().strip() or "перемещение",
                "update_owner": update_owner.get(),
                "update_location": update_location.get(),
                "new_location": loc_e.get().strip(),
                "format": "pdf" if "PDF" in chosen_fmt else "excel",
            }
            dlg.destroy()

        btns = tk.Frame(dlg, bg=c["bg"])
        btns.pack(pady=15)
        tk.Button(btns, text="Сформировать", command=ok,
                  bg=c["accent"], fg=c["accent_fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)
        tk.Button(btns, text="Отмена", command=dlg.destroy,
                  bg=c["panel"], fg=c["fg"], relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10),
                  cursor="hand2", highlightthickness=0).pack(side="left", padx=5)

        center_window(dlg, self.root)
        self.root.wait_window(dlg)
        return result.get("data")

    def make_document_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Инфо", "Выберите позиции для накладной")
            return
        items = []
        ids = []
        for s in sel:
            if s in self._group_iids:
                for child in self._group_iids[s]:
                    v = self.tree.item(child, "values")
                    item_id = self._iid_to_id.get(child)
                    if item_id is None or item_id < 0:
                        continue
                    items.append((v[0], v[1], v[2], v[3], int(v[4])))
                    ids.append(item_id)
            else:
                v = self.tree.item(s, "values")
                item_id = self._iid_to_id.get(s)
                if item_id is None or item_id < 0:
                    continue
                items.append((v[0], v[1], v[2], v[3], int(v[4])))
                ids.append(item_id)
        if not items:
            messagebox.showinfo("Инфо", "Не выбрано ни одной конкретной позиции")
            return
        self._save_doc(items, ids)

    def _save_doc(self, items, ids=None):
        doc_number = next_document_number()
        init_from = ""
        init_location = ""
        if ids:
            holders = set()
            locations = set()
            try:
                conn = db_conn()
                cur = conn.cursor()
                for item_id in ids:
                    cur.execute("SELECT holder, location FROM items WHERE id=?", (item_id,))
                    r = cur.fetchone()
                    if r:
                        if r[0]:
                            holders.add(r[0])
                        if r[1]:
                            locations.add(r[1])
                conn.close()
            except Exception:
                pass
            if len(holders) == 1:
                init_from = list(holders)[0]
            if len(locations) == 1:
                init_location = list(locations)[0]

        params = self.ask_document_params(
            doc_number,
            init_from=init_from,
            init_location=init_location,
        )
        if not params:
            return

        if params.get("format") == "pdf" and HAS_REPORTLAB:
            ext = ".pdf"
            filetypes = [("PDF", "*.pdf")]
            default_name = f"Накладная_{doc_number}_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf"
        else:
            ext = ".xlsx"
            filetypes = [("Excel", "*.xlsx")]
            default_name = f"Накладная_{doc_number}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"

        fn = filedialog.asksaveasfilename(
            defaultextension=ext, filetypes=filetypes,
            initialfile=default_name)
        if not fn:
            return

        try:
            self.root.config(cursor="watch")
            self.root.update_idletasks()

            new_location = params.get("new_location", "") if params.get("update_location") else ""
            to_holder = params.get("to_holder", "") if params.get("update_owner") else ""

            # 1. Обновляем БД и movements ДО генерации накладной
            conn = db_conn()
            cur = conn.cursor()
            for item_id in (ids or []):
                # Получаем старые значения
                cur.execute("""
                    SELECT inv_number, name, location, holder
                    FROM items WHERE id=?
                """, (item_id,))
                r = cur.fetchone()
                if not r:
                    continue
                inv_number, item_name, old_location, old_holder = r
                old_location = old_location or ""
                old_holder = old_holder or ""

                final_location = new_location if new_location else old_location
                final_holder = to_holder if to_holder else old_holder

                # Обновляем items
                cur.execute("""
                    UPDATE items SET location=?, holder=? WHERE id=?
                """, (final_location, final_holder, item_id))

                # Пишем в movements ОДНИМ INSERT (с inv_number, item_name)
                cur.execute("""
                    INSERT INTO movements (date, inv_number, item_name,
                                           from_holder, to_holder,
                                           from_location, to_location,
                                           doc_number, note)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    datetime.now().strftime("%d.%m.%Y %H:%M"),
                    inv_number or "—",
                    item_name or "—",
                    old_holder or "—",
                    final_holder or "—",
                    old_location or "—",
                    final_location or "—",
                    doc_number,
                    params["reason"],
                ))

            conn.commit()
            conn.close()

            # 3. Обновляем items в памяти (для накладной)
            updated_items = []
            for it in items:
                inv, name, holder, location, qty = it
                updated_items.append((
                    inv, name,
                    to_holder if to_holder else holder,
                    new_location if new_location else location,
                    qty,
                ))

            # 4. Генерируем накладную с НОВЫМИ значениями
            if params.get("format") == "pdf" and HAS_REPORTLAB:
                create_transfer_document_pdf(updated_items, fn, doc_number,
                                             from_holder=params["from_holder"],
                                             to_holder=params["to_holder"],
                                             reason=params["reason"],
                                             organization=SETTINGS.get("organization", ""))
            else:
                create_transfer_document(updated_items, fn, doc_number,
                                         from_holder=params["from_holder"],
                                         to_holder=params["to_holder"],
                                         reason=params["reason"],
                                         organization=SETTINGS.get("organization", ""))

            conn = db_conn()
            conn.execute("""
                INSERT INTO documents (number, date_created, from_holder, to_holder,
                                       reason, file_path, items_json)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (doc_number, datetime.now().strftime("%d.%m.%Y %H:%M"),
                  params["from_holder"], params["to_holder"], params["reason"],
                  fn, json.dumps(items, ensure_ascii=False)))
            conn.commit()
            conn.close()
            self.root.config(cursor="")
            logging.info("Накладная №%d создана: %s", doc_number, fn)
            self.refresh_documents()
            self.refresh_movements()
            self.refresh_items()
            self.refresh_dashboard()
            messagebox.showinfo("Готово", f"Накладная № {doc_number} сохранена:\n{fn}")
        except Exception as e:
            self.root.config(cursor="")
            logging.exception("Ошибка создания накладной")
            messagebox.showerror("Ошибка", str(e))

    def open_doc_file(self):
        sel = self.doc_tree.selection()
        if not sel:
            return
        path = self.doc_tree.item(sel[0], "values")[5]
        if not path or not os.path.exists(path):
            messagebox.showinfo("Инфо", "Файл не найден на диске")
            return
        try:
            os.startfile(path)
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть файл:\n{path}\n\n{e}")

    def _doc_context_menu(self, event):
        row = self.doc_tree.identify_row(event.y)
        if not row:
            return
        if row not in self.doc_tree.selection():
            self.doc_tree.selection_set(row)
        sel = self.doc_tree.selection()
        c = theme_colors()
        m = tk.Menu(self.root, tearoff=0, bg=c["panel"], fg=c["fg"],
                    activebackground=c["accent"], activeforeground=c["accent_fg"],
                    bd=0)
        m.add_command(label="📄 Открыть накладную", command=self.open_doc_file)
        m.add_command(label="🖨 Печать", command=self.print_doc)
        m.add_command(label="📂 Открыть папку с файлом", command=self.open_doc_folder)
        m.add_separator()
        if len(sel) > 1:
            m.add_command(label=f"🗑 Удалить выбранные ({len(sel)})",
                          command=self.delete_documents_bulk)
        else:
            m.add_command(label="🗑 Удалить накладную", command=self.delete_document)
        m.tk_popup(event.x_root, event.y_root)

    def open_doc_folder(self):
        sel = self.doc_tree.selection()
        if not sel:
            return
        path = self.doc_tree.item(sel[0], "values")[5]
        if not path or not os.path.exists(path):
            messagebox.showinfo("Инфо", "Файл не найден на диске")
            return
        try:
            if os.name == "nt":
                import subprocess
                subprocess.Popen(["explorer", "/select,", os.path.normpath(path)])
            elif sys.platform == "darwin":
                import subprocess
                subprocess.Popen(["open", "-R", path])
            else:
                import subprocess
                subprocess.Popen(["xdg-open", os.path.dirname(path)])
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку:\n{e}")

    def print_doc(self):
        sel = self.doc_tree.selection()
        if not sel:
            return
        path = self.doc_tree.item(sel[0], "values")[5]
        self._print_file(path)

    def _print_file(self, path):
        if not path or not os.path.exists(path):
            messagebox.showinfo("Инфо", "Файл не найден")
            return
        try:
            os.startfile(path, "print")
        except Exception as e:
            messagebox.showerror("Ошибка печати", f"Не удалось отправить на печать:\n{path}\n\n{e}")

    def delete_document(self):
        sel = self.doc_tree.selection()
        if not sel:
            messagebox.showinfo("Инфо", "Выберите накладную")
            return
        v = self.doc_tree.item(sel[0], "values")
        number = v[0]
        doc_id = self._doc_iid_to_id.get(sel[0])
        if doc_id is None:
            return
        if not messagebox.askyesno(
                "Подтверждение",
                f"Удалить накладную № {number} из истории?\n"
                f"Её номер освободится и будет выдан следующей накладной.\n"
                f"Файл .xlsx на диске останется."):
            return
        conn = db_conn()
        conn.execute("DELETE FROM documents WHERE id=?", (doc_id,))
        conn.commit()
        conn.close()
        logging.info("Накладная №%s удалена из истории", number)
        self.refresh_documents()
        self.refresh_dashboard()

    def delete_documents_bulk(self):
        sel = self.doc_tree.selection()
        if not sel:
            messagebox.showinfo("Инфо", "Выберите накладные")
            return
        if len(sel) < 2:
            self.delete_document()
            return

        preview_lines = []
        for s in sel:
            v = self.doc_tree.item(s, "values")
            preview_lines.append(f"  • № {v[0]} от {v[1]} ({v[2]} → {v[3]})")
        preview = "\n".join(preview_lines[:10])
        if len(preview_lines) > 10:
            preview += f"\n  … и ещё {len(preview_lines) - 10}"

        if not messagebox.askyesno(
                "Удалить накладные",
                f"Удалить {len(sel)} накладных из истории?\n\n"
                f"Их номера освободятся и будут выданы следующим.\n"
                f"Файлы .xlsx / .pdf на диске останутся.\n\n"
                f"{preview}",
                parent=self.root):
            return

        conn = db_conn()
        deleted = 0
        try:
            for s in sel:
                doc_id = self._doc_iid_to_id.get(s)
                if doc_id is not None:
                    conn.execute("DELETE FROM documents WHERE id=?", (doc_id,))
                    deleted += 1
            conn.commit()
        except Exception as e:
            conn.rollback()
            conn.close()
            logging.exception("Ошибка удаления накладных")
            messagebox.showerror("Ошибка", f"Не удалось удалить:\n{e}")
            return
        conn.close()
        logging.info("Удалено накладных: %d", deleted)
        self.refresh_documents()
        self.refresh_dashboard()
        messagebox.showinfo("Готово", f"Удалено накладных: {deleted}")

    def open_settings(self):
        # Перенаправляем на вкладку «Настройки»
        try:
            self.notebook.select(self.tab_settings)
        except Exception:
            pass

    def _backup_now(self):
        try:
            do_backup()
            messagebox.showinfo("Готово", "Бэкап создан в папке backup/")
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось создать бэкап:\n{e}")

    def _open_folder(self, path):
        try:
            if os.name == "nt":
                os.startfile(path)
            elif sys.platform == "darwin":
                import subprocess
                subprocess.Popen(["open", path])
            else:
                import subprocess
                subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("Ошибка", f"Не удалось открыть папку:\n{e}")

    def restore_from_backup(self):
        files = sorted(
            [os.path.join(BACKUP_DIR, f) for f in os.listdir(BACKUP_DIR) if f.endswith(".db")],
            key=os.path.getmtime, reverse=True
        )
        if not files:
            messagebox.showinfo("Инфо", "Бэкапов не найдено")
            return
        c = theme_colors()
        dlg = tk.Toplevel(self.root)
        dlg.title("Восстановление из бэкапа")
        dlg.geometry("620x420")
        dlg.configure(bg=c["bg"])
        dlg.transient(self.root)
        dlg.grab_set()
        bind_escape(dlg)

        tk.Label(dlg, text="Выберите бэкап для восстановления",
                 bg=c["bg"], fg=c["accent"],
                 font=("Segoe UI", 13, "bold")).pack(pady=(15, 5))
        tk.Label(dlg, text="⚠ Текущая база будет заменена. Перед заменой создастся резервная копия.",
                 bg=c["bg"], fg=c["danger"],
                 font=("Segoe UI", 9, "italic")).pack(pady=(0, 10))

        frame = tk.Frame(dlg, bg=c["bg"])
        frame.pack(fill="both", expand=True, padx=15, pady=5)
        cols = ("file", "size", "mtime")
        tree = ttk.Treeview(frame, columns=cols, show="headings", height=10)
        for k, (txt, w) in {
            "file": ("Файл", 260),
            "size": ("Размер, КБ", 100),
            "mtime": ("Дата", 160),
        }.items():
            tree.heading(k, text=txt)
            tree.column(k, width=w, anchor="w")
        ys = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
        tree.configure(yscroll=ys.set)
        tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)

        for f in files:
            size_kb = os.path.getsize(f) // 1024
            mtime = datetime.fromtimestamp(os.path.getmtime(f)).strftime("%d.%m.%Y %H:%M")
            tree.insert("", "end", iid=f, values=(os.path.basename(f), size_kb, mtime))

        def do_restore():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo("Инфо", "Выберите файл бэкапа", parent=dlg)
                return
            src = sel[0]
            if not messagebox.askyesno(
                    "Восстановить?",
                    f"Заменить текущую базу на:\n{os.path.basename(src)}?\n\n"
                    f"Текущая база будет сохранена в backup/ перед заменой.\n"
                    f"Приложение нужно будет перезапустить.",
                    parent=dlg):
                return
            ts = datetime.now().strftime("%Y-%m-%d_%H%M%S")
            cur_backup = os.path.join(BACKUP_DIR, f"before_restore_{ts}.db")
            try:
                if os.path.exists(DB_NAME):
                    shutil.copy2(DB_NAME, cur_backup)
                shutil.copy2(src, DB_NAME)
                messagebox.showinfo("Готово",
                                    f"База восстановлена из:\n{os.path.basename(src)}\n\n"
                                    f"Текущая база сохранена в:\n{os.path.basename(cur_backup)}\n\n"
                                    f"Перезапустите приложение.",
                                    parent=dlg)
                dlg.destroy()
                self.root.quit()
            except Exception as e:
                messagebox.showerror("Ошибка", str(e), parent=dlg)

        tk.Button(dlg, text="Восстановить", command=do_restore,
                  bg=c["danger"], fg="#fff", relief="flat", bd=0,
                  padx=20, pady=8, font=("Segoe UI", 10, "bold"),
                  cursor="hand2", highlightthickness=0).pack(pady=(10, 15))

        center_window(dlg, self.root)

    def open_status_colors(self):
        StatusColorsDialog(self.root, self)


# ============ ЗАПУСК ============
if __name__ == "__main__":
    import time
    import threading

    # === ГЛАВНОЕ ОКНО ===
    if HAS_DND:
        try:
            root = TkinterDnD.Tk()
        except Exception:
            root = tk.Tk()
    else:
        root = tk.Tk()

    root.withdraw()  # скрываем до окончания загрузки
    root.update_idletasks()

    # Применяем иконку сразу
    icon_file = resource_path("icon.ico")
    if os.path.exists(icon_file):
        try:
            root.iconbitmap(icon_file)
        except Exception:
            pass

    # === ЗАСТАВКА ===
    splash_root = tk.Toplevel(root)
    splash_root.overrideredirect(True)
    splash_root.configure(bg="#1a2639")

    SW, SH = 500, 320
    screen_w = splash_root.winfo_screenwidth()
    screen_h = splash_root.winfo_screenheight()
    x = (screen_w - SW) // 2
    y = (screen_h - SH) // 2
    splash_root.geometry(f"{SW}x{SH}+{x}+{y}")
    splash_root.lift()
    splash_root.attributes("-topmost", True)

    # Картинка или зимний fallback
    try:
        from PIL import Image, ImageTk
        splash_img = Image.open(resource_path("splash.png"))
        splash_img = splash_img.resize((400, 200), Image.LANCZOS)
        splash_photo = ImageTk.PhotoImage(splash_img)
        lbl = tk.Label(splash_root, image=splash_photo, bg="#1a2639")
        lbl.image = splash_photo
        lbl.pack(pady=(30, 10))
        # Версия под картинкой
        tk.Label(splash_root, text=f"Шклад v{VERSION}",
                 font=("Segoe UI", 10, "bold"),
                 bg="#1a2639", fg="#c0caf5").pack(pady=(0, 5))
        tk.Label(splash_root, text="Учёт инвентаря",
                 font=("Segoe UI", 9, "italic"),
                 bg="#1a2639", fg="#565f89").pack(pady=(0, 10))
    except Exception:
        import random
        canvas_snow = tk.Canvas(splash_root, width=SW, height=SH,
                                 bg="#1a2639", highlightthickness=0)
        canvas_snow.place(x=0, y=0, relwidth=1, relheight=1)

        flakes = []
        for _ in range(15):
            fx = random.randint(0, SW)
            fy = random.randint(-SH, 0)
            size = random.choice([10, 12, 14, 16])
            char = random.choice(["❄", "❅", "❆", "✻", "✼", "✽", "❉", "❊"])
            item = canvas_snow.create_text(fx, fy, text=char,
                                            font=("Segoe UI Emoji", size),
                                            fill="#7aa2f7")
            flakes.append({"id": item, "x": fx, "y": fy, "speed": random.uniform(1.0, 2.5)})

        def animate_snow():
            for f in flakes:
                f["y"] += f["speed"]
                if f["y"] > SH:
                    f["y"] = -20
                    f["x"] = random.randint(0, SW)
                canvas_snow.coords(f["id"], f["x"], f["y"])
            splash_root.after(16, animate_snow)

        animate_snow()

        title_frame = tk.Frame(splash_root, bg="#1a2639")
        title_frame.place(relx=0.5, rely=0.4, anchor="center")
        tk.Label(title_frame, text="Шклад",
                 font=("Segoe UI", 32, "bold"),
                 bg="#1a2639", fg="#7aa2f7").pack()
        tk.Label(title_frame, text="Учёт инвентаря",
                 font=("Segoe UI", 12),
                 bg="#1a2639", fg="#c0caf5").pack(pady=(0, 6))
        tk.Label(title_frame, text=f"Версия v{VERSION}",
                 font=("Segoe UI", 9, "italic"),
                 bg="#1a2639", fg="#565f89").pack()

    # Полоса загрузки
    bar_frame = tk.Frame(splash_root, bg="#1a2639")
    bar_frame.pack(side="bottom", pady=(0, 30))
    bar_canvas = tk.Canvas(bar_frame, width=400, height=8,
                           bg="#243149", highlightthickness=0)
    bar_canvas.pack()
    bar_rect = bar_canvas.create_rectangle(0, 0, 0, 8, fill="#7aa2f7", outline="")

    status_label = tk.Label(splash_root, text="Загрузка...",
                            font=("Segoe UI", 9), bg="#1a2639", fg="#565f89")
    status_label.pack(side="bottom", pady=(0, 5))

    splash_root.update()

    # === ФЛАГИ (защита от зацикливания) ===
    state = {
        "finished": False,
        "progress": 0,
        "animating": True,
    }

    # === АНИМАЦИЯ ПОЛОСЫ ===
    def animate_bar():
        if not state["animating"]:
            return
        if state["progress"] < 100:
            state["progress"] += 2
            if state["progress"] > 100:
                state["progress"] = 100
            bar_canvas.coords(bar_rect, 0, 0, state["progress"] * 4, 8)
            if state["progress"] >= 90:
                status_label.configure(text="Почти готово...")
            if state["progress"] < 100:
                splash_root.after(30, animate_bar)

    animate_bar()

    start_time = time.time()
    MIN_SHOW = 6.0  # 
    MAX_SHOW = 30.0


    # === ЗАВЕРШЕНИЕ (один раз) ===
    def finish_splash(error=None):
        if state["finished"]:
            return
        state["finished"] = True
        state["animating"] = False

        if error:
            status_label.configure(text=f"Ошибка: {error}")
            splash_root.update()
            splash_root.after(2000, _show_main)
        else:
            state["progress"] = 100
            bar_canvas.coords(bar_rect, 0, 0, 400, 8)
            status_label.configure(text="Готово!")
            splash_root.update()
            splash_root.after(300, _show_main)

    # === ПОКАЗ ГЛАВНОГО ОКНА ===
    def _show_main():
        try:
            splash_root.destroy()
        except Exception:
            pass
        try:
            root.deiconify()
            root.update_idletasks()
            center_window(root)
            root.lift()
            root.focus_force()
        except Exception as e:
            import traceback
            traceback.print_exc()

    # === ЗАГРУЗКА ДАННЫХ (в фоне) ===
    def load_data():
        try:
            init_db()
            if SETTINGS.get("backup_on_start"):
                do_backup()
            start_backup_scheduler()
            # UI — в главном потоке
            root.after(0, create_app)
        except Exception as e:
            import traceback
            traceback.print_exc()
            root.after(0, lambda: finish_splash(str(e)))

    # === СОЗДАНИЕ UI (в главном потоке) ===
    def create_app():
        try:
            app = InventoryApp(root)
            root.update_idletasks()
            center_window(root)

            def _apply_icon():
                if os.path.exists(icon_file):
                    try:
                        root.iconbitmap(icon_file)
                        try:
                            root.iconbitmap(default=icon_file)
                        except Exception:
                            pass
                    except Exception:
                        pass
            _apply_icon()
            root.after(200, _apply_icon)
            root.after(1000, _apply_icon)

            # Ждём MIN_SHOW секунд
            elapsed = time.time() - start_time
            if elapsed < MIN_SHOW:
                wait_ms = int((MIN_SHOW - elapsed) * 1000)
                root.after(wait_ms, finish_splash)
            else:
                finish_splash()
        except Exception as e:
            import traceback
            traceback.print_exc()
            finish_splash(str(e))

    # === ТАЙМАУТ (30 секунд) ===
    def timeout_check():
        if state["finished"]:
            return
        elapsed = time.time() - start_time
        if elapsed > MAX_SHOW:
            finish_splash("Превышено время загрузки (30 сек)")
        else:
            root.after(1000, timeout_check)

    timeout_check()

    # === СТАРТ ===
    threading.Thread(target=load_data, daemon=True).start()

    root.mainloop()