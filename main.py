import glob
import os
import shutil
import sqlite3
from datetime import datetime

from kivy.app import App
from kivy.core.text import LabelBase
from kivy.core.window import Window
from kivy.metrics import dp, sp
from kivy.graphics import Color, Rectangle, Triangle
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.behaviors import ButtonBehavior
from kivy.uix.image import Image as KivyImage
from kivy.uix.textinput import TextInput
from kivy.uix.popup import Popup
from kivy.uix.spinner import Spinner, SpinnerOption

class DashboardTile(ButtonBehavior, BoxLayout):
    pass


class ListCard(ButtonBehavior, BoxLayout):
    pass


import arabic_reshaper
try:
    from bidi.algorithm import get_display
except ImportError:
    from bidi import get_display

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

# =========================================================
# الخطوط
# =========================================================
BASE_DIR = (
    os.path.dirname(os.path.abspath(__file__))
    if "__file__" in globals()
    else os.getcwd()
)

ARABIC_FONT = None
for pattern in [
    os.path.join(BASE_DIR, "*.ttf"),
    "/storage/emulated/0/Download/*.ttf",
    "/sdcard/Download/*.ttf",
]:
    for candidate in glob.glob(pattern):
        if os.path.isfile(candidate) and os.path.getsize(candidate) > 1024:
            try:
                LabelBase.register(name="Arabic", fn_regular=candidate)
                ARABIC_FONT = "Arabic"
                break
            except Exception:
                pass
    if ARABIC_FONT:
        break

# =========================================================
# الألوان
# =========================================================
NAVY = (0.10, 0.16, 0.11, 1)
BLUE = (0.20, 0.29, 0.20, 1)
SILVER = (0.91, 0.88, 0.78, 1)
LIGHT = (0.97, 0.95, 0.88, 1)
WHITE = (1, 0.99, 0.94, 1)
DARK = (0.16, 0.18, 0.13, 1)
GREEN = (0.18, 0.39, 0.25, 1)
RED = (0.66, 0.22, 0.18, 1)
GRAY = (0.43, 0.45, 0.38, 1)
ORANGE = (0.72, 0.54, 0.20, 1)
GOLD = (0.72, 0.56, 0.24, 1)
POS = (0.14, 0.45, 0.25, 1)
NEG = (0.66, 0.22, 0.18, 1)
MUTED = (0.36, 0.38, 0.31, 1)

LIGHT_THEME = {
    "NAVY": (0.10, 0.16, 0.11, 1), "BLUE": (0.20, 0.29, 0.20, 1),
    "SILVER": (0.91, 0.88, 0.78, 1), "LIGHT": (0.97, 0.95, 0.88, 1),
    "WHITE": (1, 0.99, 0.94, 1), "DARK": (0.16, 0.18, 0.13, 1),
    "GREEN": (0.18, 0.39, 0.25, 1), "RED": (0.66, 0.22, 0.18, 1),
    "GRAY": (0.43, 0.45, 0.38, 1), "ORANGE": (0.72, 0.54, 0.20, 1),
    "GOLD": (0.72, 0.56, 0.24, 1),
    "POS": (0.14, 0.45, 0.25, 1), "NEG": (0.66, 0.22, 0.18, 1),
    "MUTED": (0.36, 0.38, 0.31, 1),
}
DARK_THEME = {
    "NAVY": (0.06, 0.10, 0.07, 1), "BLUE": (0.12, 0.20, 0.14, 1),
    "SILVER": (0.20, 0.24, 0.18, 1), "LIGHT": (0.09, 0.12, 0.09, 1),
    "WHITE": (0.94, 0.91, 0.81, 1), "DARK": (0.93, 0.90, 0.80, 1),
    "GREEN": (0.22, 0.48, 0.30, 1), "RED": (0.70, 0.28, 0.23, 1),
    "GRAY": (0.68, 0.67, 0.57, 1), "ORANGE": (0.82, 0.64, 0.29, 1),
    "GOLD": (0.72, 0.56, 0.24, 1),
    "POS": (0.47, 0.80, 0.54, 1), "NEG": (0.94, 0.54, 0.48, 1),
    "MUTED": (0.74, 0.72, 0.62, 1),
}

CURRENCIES = ["USD", "EUR"]

RP_RECEIPT = "قبض"
RP_PAYMENT = "دفع"
RP_OPEN_DEBIT = "رصيد افتتاحي (لنا)"
RP_OPEN_CREDIT = "رصيد افتتاحي (علينا)"

BACKUP_DIR_DEFAULT = "/storage/emulated/0/Download/AccountingBackups"
EXPORT_DIR_DEFAULT = "/storage/emulated/0/Download"


class PlainTextInput(TextInput):
    """حقل عادي بنفس واجهة الحقل العربي (للأرقام أو عند غياب الخط)."""

    @property
    def raw_text(self):
        return self.text

    def set_raw_text(self, value):
        self.text = value


class ArabicTextInput(TextInput):
    def __init__(self, **kwargs):
        initial = kwargs.pop("text", "")
        super().__init__(**kwargs)
        self._raw_text = initial or ""
        self._suppress = False
        if self._raw_text:
            self._refresh()

    def _reshape(self, text):
        if not text:
            return ""
        try:
            return get_display(arabic_reshaper.reshape(text))
        except Exception:
            return text

    def _refresh(self):
        self._suppress = True
        try:
            self.text = self._reshape(self._raw_text)
        finally:
            self._suppress = False

    def insert_text(self, substring, from_undo=False):
        if self._suppress:
            return super().insert_text(substring, from_undo)
        self._raw_text += substring
        self._refresh()
        self.cursor = (len(self.text), 0)

    def do_backspace(self, from_undo=False, mode="bkspc"):
        if self._suppress:
            return super().do_backspace(from_undo, mode)
        if self._raw_text:
            self._raw_text = self._raw_text[:-1]
            self._refresh()
            self.cursor = (len(self.text), 0)

    @property
    def raw_text(self):
        return self._raw_text

    def set_raw_text(self, value):
        self._raw_text = value or ""
        self._refresh()
        self.cursor = (len(self.text), 0)


class ArabicSpinnerOption(SpinnerOption):
    def __init__(self, **kwargs):
        if ARABIC_FONT:
            kwargs.setdefault("font_name", ARABIC_FONT)
        kwargs.setdefault("font_size", sp(16))
        kwargs.setdefault("background_normal", "")
        kwargs.setdefault("background_down", "")
        kwargs.setdefault("background_color", WHITE)
        kwargs.setdefault("color", NAVY)
        super().__init__(**kwargs)
        with self.canvas.after:
            Color(*GRAY)
            self._sep = Rectangle(pos=(0, 0), size=(0, dp(1)))
        self.bind(pos=self._update_sep, size=self._update_sep)

    def _update_sep(self, *_):
        self._sep.pos = (self.x, self.y)
        self._sep.size = (self.width, dp(1))


class StyledSpinner(Spinner):
    """قائمة منسدلة بخلفية فاتحة ونص واضح وسهم صغير."""

    def __init__(self, **kwargs):
        kwargs.setdefault("option_cls", ArabicSpinnerOption)
        kwargs.setdefault("background_normal", "")
        kwargs.setdefault("background_down", "")
        kwargs.setdefault("background_color", WHITE)
        kwargs.setdefault("color", NAVY)
        kwargs.setdefault("font_size", sp(16))
        if ARABIC_FONT:
            kwargs.setdefault("font_name", ARABIC_FONT)
        super().__init__(**kwargs)
        with self.canvas.after:
            Color(*NAVY)
            self._arrow = Triangle(points=[0, 0, 0, 0, 0, 0])
        self.bind(pos=self._update_arrow, size=self._update_arrow)
        self._update_arrow()

    def _update_arrow(self, *_):
        cx = self.x + dp(18)
        cy = self.center_y
        self._arrow.points = [
            cx - dp(6), cy + dp(3), cx + dp(6), cy + dp(3), cx, cy - dp(4),
        ]


ARABIC_DIGITS = str.maketrans("0123456789", "٠١٢٣٤٥٦٧٨٩")
ARABIC_TO_ASCII = str.maketrans("٠١٢٣٤٥٦٧٨٩", "0123456789")
PERSIAN_DIGITS = "۰۱۲۳۴۵۶۷۸۹"

def arabic_digits(value):
    return str(value).translate(ARABIC_DIGITS)

def normalize_numeric(value):
    # نقبل الأرقام العربية الهندية ونحوّلها للحساب؛ الأرقام الفارسية تُرفض.
    raw = str(value or "")
    raw = "".join(ch for ch in raw if ch not in PERSIAN_DIGITS)
    return raw.translate(ARABIC_TO_ASCII).replace("٫", ".").replace("٬", "")

def numeric_input_filter(substring, from_undo=False):
    out = []
    for ch in substring:
        if ch in PERSIAN_DIGITS:
            continue
        if ch in "0123456789":
            out.append(arabic_digits(ch))
        elif ch in "٠١٢٣٤٥٦٧٨٩.٫-":
            out.append("." if ch == "٫" else ch)
    return "".join(out)

def ar(value):
    text = arabic_digits(value)
    if not ARABIC_FONT:
        return text
    try:
        return get_display(arabic_reshaper.reshape(text))
    except Exception:
        return text


def now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M")


class BoodesApp(App):

    def build(self):
        Window.clearcolor = LIGHT
        Window.softinput_mode = "resize"
        os.makedirs(self.user_data_dir, exist_ok=True)

        self.backup_dir = self._resolve_dir(
            BACKUP_DIR_DEFAULT, os.path.join(self.user_data_dir, "backups")
        )
        self.export_dir = self._resolve_dir(
            EXPORT_DIR_DEFAULT, os.path.join(self.user_data_dir, "exports")
        )
        self.db_path = os.path.join(self.user_data_dir, "boodes.db")
        self.init_database()
        db = self.connect()
        saved_theme = db.execute(
            "SELECT value FROM app_settings WHERE key='dark_mode'"
        ).fetchone()
        db.close()
        self.dark_mode = bool(saved_theme and saved_theme[0] == '1')
        self.apply_theme(self.dark_mode)

        self.root_box = BoxLayout(orientation="vertical", spacing=dp(6), padding=dp(8))
        self._set_bg(self.root_box, LIGHT)
        self.home()

        if not ARABIC_FONT:
            self.message("لم يتم العثور على خط عربي .ttf.\nضع خطاً في Download.")
        return self.root_box

    def _resolve_dir(self, preferred, fallback):
        for folder in (preferred, fallback):
            try:
                os.makedirs(folder, exist_ok=True)
                test = os.path.join(folder, ".write_test")
                with open(test, "w") as f:
                    f.write("ok")
                os.remove(test)
                return folder
            except Exception:
                continue
        return self.user_data_dir

    def _fk(self):
        return {"font_name": ARABIC_FONT} if ARABIC_FONT else {}

    def connect(self):
        db = sqlite3.connect(self.db_path)
        db.execute("PRAGMA foreign_keys=ON")
        return db

    def init_database(self):
        db = self.connect()
        cur = db.cursor()
        cur.execute("""
            CREATE TABLE IF NOT EXISTS customers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                phone TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS receipts_payments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer_id INTEGER NOT NULL,
                kind TEXT NOT NULL,
                amount REAL NOT NULL,
                currency TEXT NOT NULL,
                note TEXT,
                created_at TEXT NOT NULL,
                FOREIGN KEY(customer_id) REFERENCES customers(id)
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS transfers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer1 INTEGER NOT NULL,
                customer2 INTEGER NOT NULL,
                amount1 REAL NOT NULL,
                currency1 TEXT NOT NULL,
                amount2 REAL NOT NULL,
                currency2 TEXT NOT NULL,
                fee1 REAL DEFAULT 0,
                fee1_direction TEXT DEFAULT 'عليه',
                fee2 REAL DEFAULT 0,
                fee2_direction TEXT DEFAULT 'عليه',
                note TEXT,
                created_at TEXT NOT NULL,
                FOREIGN KEY(customer1) REFERENCES customers(id),
                FOREIGN KEY(customer2) REFERENCES customers(id)
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS internal_transfers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                sender_id INTEGER NOT NULL,
                sender_amount REAL NOT NULL,
                sender_currency TEXT NOT NULL,
                cash_amount REAL NOT NULL,
                cash_currency TEXT NOT NULL,
                fee REAL DEFAULT 0,
                beneficiary_name TEXT DEFAULT '',
                status TEXT DEFAULT 'pending',
                delivered_at TEXT,
                note TEXT,
                created_at TEXT NOT NULL,
                FOREIGN KEY(sender_id) REFERENCES customers(id)
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS exchanges (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer_id INTEGER,
                customer_name TEXT,
                give_currency TEXT NOT NULL,
                give_amount REAL NOT NULL,
                take_currency TEXT NOT NULL,
                take_amount REAL NOT NULL,
                rate_used REAL,
                rate_market REAL,
                profit_usd REAL DEFAULT 0,
                note TEXT,
                created_at TEXT NOT NULL,
                FOREIGN KEY(customer_id) REFERENCES customers(id)
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS external_transfers (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                source_kind TEXT NOT NULL,
                source_customer_id INTEGER,
                source_amount REAL NOT NULL,
                source_currency TEXT NOT NULL,
                source_fee REAL DEFAULT 0,
                source_fee_currency TEXT DEFAULT 'USD',
                source_fee_direction TEXT DEFAULT 'لنا',
                destination_kind TEXT NOT NULL,
                destination_customer_id INTEGER,
                destination_amount REAL NOT NULL,
                destination_currency TEXT NOT NULL,
                destination_fee REAL DEFAULT 0,
                destination_fee_currency TEXT DEFAULT 'USD',
                destination_fee_direction TEXT DEFAULT 'علينا',
                profit_usd REAL DEFAULT 0,
                eur_rate_used REAL,
                note TEXT,
                created_at TEXT NOT NULL,
                FOREIGN KEY(source_customer_id) REFERENCES customers(id),
                FOREIGN KEY(destination_customer_id) REFERENCES customers(id)
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS local_cashbox (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                kind TEXT NOT NULL,
                amount REAL NOT NULL,
                currency TEXT NOT NULL,
                source TEXT,
                note TEXT,
                created_at TEXT NOT NULL
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS valuation_runs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                eur_usd REAL NOT NULL,
                syp_per_usd REAL NOT NULL,
                created_at TEXT NOT NULL,
                note TEXT
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS valuation_details (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                run_id INTEGER NOT NULL,
                entity_type TEXT NOT NULL,
                entity_id INTEGER,
                entity_name TEXT NOT NULL,
                amount_usd REAL NOT NULL,
                FOREIGN KEY(run_id) REFERENCES valuation_runs(id) ON DELETE CASCADE
            )
        """)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS app_settings (
                key TEXT PRIMARY KEY, value TEXT NOT NULL
            )
        """)
        # Safe schema upgrades: preserve all existing accounting records.
        exchange_cols = {row[1] for row in cur.execute("PRAGMA table_info(exchanges)").fetchall()}
        exchange_additions = {
            "exchange_type": "TEXT DEFAULT 'cash'",
            "customer2_id": "INTEGER",
            "fee1": "REAL DEFAULT 0",
            "fee1_currency": "TEXT DEFAULT 'USD'",
            "fee1_direction": "TEXT DEFAULT 'لنا'",
            "fee2": "REAL DEFAULT 0",
            "fee2_currency": "TEXT DEFAULT 'USD'",
            "fee2_direction": "TEXT DEFAULT 'لنا'",
        }
        for column, definition in exchange_additions.items():
            if column not in exchange_cols:
                cur.execute(f"ALTER TABLE exchanges ADD COLUMN {column} {definition}")
        cols = {row[1] for row in cur.execute("PRAGMA table_info(internal_transfers)").fetchall()}
        if "profit_usd" not in cols:
            cur.execute("ALTER TABLE internal_transfers ADD COLUMN profit_usd REAL DEFAULT 0")
        if "eur_rate_used" not in cols:
            cur.execute("ALTER TABLE internal_transfers ADD COLUMN eur_rate_used REAL")
        transfer_cols = {row[1] for row in cur.execute("PRAGMA table_info(transfers)").fetchall()}
        if "profit_usd" not in transfer_cols:
            cur.execute("ALTER TABLE transfers ADD COLUMN profit_usd REAL DEFAULT 0")
        if "eur_rate_used" not in transfer_cols:
            cur.execute("ALTER TABLE transfers ADD COLUMN eur_rate_used REAL")
        db.commit()
        db.close()

    def get_base_eur_rate(self, conn=None):
        owns = conn is None
        db = conn or self.connect()
        row = db.execute("SELECT value FROM app_settings WHERE key='base_eur_usd'").fetchone()
        if owns:
            db.close()
        try:
            value = float(row[0]) if row else 0.0
            return value if value > 0 else None
        except (TypeError, ValueError):
            return None

    @staticmethod
    def to_usd(amount, currency, eur_rate):
        return float(amount) if currency == "USD" else float(amount) * float(eur_rate)

    def apply_theme(self, dark=False):
        global NAVY, BLUE, SILVER, LIGHT, WHITE, DARK, GREEN, RED, GRAY, ORANGE, GOLD
        global POS, NEG, MUTED
        palette = DARK_THEME if dark else LIGHT_THEME
        for key, value in palette.items():
            globals()[key] = value
        BoodesApp.button.__defaults__ = (SILVER, NAVY, dp(56))
        BoodesApp.label.__defaults__ = (17, DARK, dp(42))
        Window.clearcolor = LIGHT

    def toggle_theme(self, instance=None):
        self.dark_mode = not getattr(self, "dark_mode", False)
        db = self.connect()
        db.execute("INSERT OR REPLACE INTO app_settings(key, value) VALUES('dark_mode', ?)",
                   ('1' if self.dark_mode else '0',))
        db.commit()
        db.close()
        self.apply_theme(self.dark_mode)
        self._set_bg(self.root_box, LIGHT)
        self.home()

    def _set_bg(self, widget, color):
        with widget.canvas.before:
            Color(*color)
            rect = Rectangle(pos=widget.pos, size=widget.size)
        widget.bind(
            pos=lambda obj, v: setattr(rect, "pos", v),
            size=lambda obj, v: setattr(rect, "size", v),
        )

    def label(self, text, size=17, color=DARK, height=dp(42)):
        if color == NAVY:
            color = DARK
        lbl = Label(
            text=ar(text), font_size=sp(size), color=color,
            size_hint_y=None, height=height,
            halign="center", valign="middle", **self._fk(),
        )
        lbl.bind(size=lambda obj, v: setattr(obj, "text_size", v))
        return lbl

    def button(self, text, callback, color=SILVER, text_color=NAVY, height=dp(56)):
        if text_color == NAVY:
            text_color = DARK
        btn = Button(
            text=ar(text), font_size=sp(16), color=text_color,
            background_normal="", background_down="",
            background_color=color, size_hint_y=None, height=height, **self._fk(),
        )
        btn.bind(on_press=callback)
        return btn

    def icon_button(self, text, callback, icon_name, color=SILVER,
                    text_color=NAVY, height=dp(92)):
        """Clickable dashboard tile; its caption is always present, even without an image."""
        tile = DashboardTile(orientation="vertical", spacing=dp(2),
                         padding=[dp(5), dp(4), dp(5), dp(4)],
                         size_hint_y=None, height=height)
        with tile.canvas.before:
            Color(*color)
            bg = Rectangle(pos=tile.pos, size=tile.size)
        tile.bind(pos=lambda obj, value: setattr(bg, "pos", value),
                  size=lambda obj, value: setattr(bg, "size", value))

        icon_path = os.path.join(BASE_DIR, "assets", "icons", icon_name + ".png")
        if os.path.isfile(icon_path):
            visual = KivyImage(source=icon_path, size_hint=(1, 0.62),
                               allow_stretch=True, keep_ratio=True)
        else:
            # Keep a visible icon placeholder until optional artwork is bundled.
            symbols = {
                "local_cashbox": "▣", "base_cashbox": "▤", "customers": "♙",
                "receipt": "＋", "payment": "－", "opening_balance": "◫",
                "exchange": "⇄", "exchange_log": "▤", "transfer": "⇆",
                "transfer_log": "☷", "internal_transfer": "➜",
                "pending_transfer": "◷", "reports": "▥", "excel": "XLS",
                "backup": "▣", "restore": "↻",
            }
            visual = Label(text=symbols.get(icon_name, "◆"),
                           font_size=sp(30), color=GOLD,
                           size_hint=(1, 0.58), halign="center", valign="middle")
        tile.add_widget(visual)

        if text_color == NAVY:
            text_color = DARK
        caption = Label(text=ar(text), font_size=sp(13), color=text_color,
                        size_hint=(1, 0.42), halign="center", valign="middle",
                        **self._fk())
        caption.bind(size=lambda obj, value: setattr(obj, "text_size", value))
        tile.add_widget(caption)
        tile.bind(on_press=callback)
        return tile

    def input_field(self, hint, number=False):
        common = dict(
            hint_text=ar(hint), multiline=False,
            input_filter=numeric_input_filter if number else None,
            font_size=sp(17), size_hint_y=None, height=dp(50),
            foreground_color=NAVY, background_normal="", background_active="",
            background_color=WHITE, cursor_color=NAVY, hint_text_color=(0.45, 0.45, 0.40, 1),
            padding=[dp(12), dp(12)], halign="right", **self._fk(),
        )
        if number or not ARABIC_FONT:
            field = PlainTextInput(**common)
            field._boodes_numeric = bool(number)
            return field
        field = ArabicTextInput(**common)
        field._boodes_numeric = False
        return field

    @staticmethod
    def ft(field):
        value = getattr(field, "raw_text", field.text)
        if getattr(field, "_boodes_numeric", False):
            return normalize_numeric(value)
        return value

    def currency_spinner(self, value="USD"):
        curr = value if value in CURRENCIES else "USD"
        return StyledSpinner(
            text=curr, values=CURRENCIES, option_cls=ArabicSpinnerOption,
            size_hint_y=None, height=dp(46), font_size=sp(16),
            color=NAVY, **self._fk(),
        )

    def clear(self):
        self.root_box.clear_widgets()

    def header(self, title, back=True):
        bar = BoxLayout(size_hint_y=None, height=dp(58),
                        spacing=dp(8), padding=[dp(8), dp(6)])
        self._set_bg(bar, NAVY)
        bar.add_widget(self.label(title, 20, WHITE, dp(46)))
        if back:
            b = self.button("الرئيسية", lambda x: self.home(), SILVER, NAVY, dp(44))
            b.size_hint_x = None
            b.width = dp(105)
            bar.add_widget(b)
        self.root_box.add_widget(bar)

    def page(self, title):
        self.clear()
        self.header(title)

    def make_scroll(self):
        scroll = ScrollView(do_scroll_x=False)
        items = GridLayout(cols=1, spacing=dp(6), padding=dp(2), size_hint_y=None)
        items.bind(minimum_height=items.setter("height"))
        scroll.add_widget(items)
        return scroll, items

    def popup(self, content, height=0.7):
        wrapper = BoxLayout(orientation="vertical", padding=dp(6))
        self._set_bg(wrapper, LIGHT)
        wrapper.add_widget(content)
        p = Popup(title="", content=wrapper, size_hint=(0.94, height),
                  background_color=WHITE, separator_color=SILVER, auto_dismiss=True)
        p.open()
        return p

    def message(self, text):
        box = BoxLayout(orientation="vertical", padding=dp(14), spacing=dp(10))
        body = self.label(text, 17, DARK, dp(80))
        body.size_hint_y = 1
        box.add_widget(body)
        p = self.popup(box, 0.36 if len(text) < 60 else 0.5)
        box.add_widget(self.button("حسناً", lambda x: p.dismiss(), BLUE, WHITE, dp(48)))

    def confirm(self, text, yes_cb):
        box = BoxLayout(orientation="vertical", padding=dp(14), spacing=dp(10))
        body = self.label(text, 18, DARK, dp(80))
        body.size_hint_y = 1
        box.add_widget(body)
        p = self.popup(box, 0.36)
        row = BoxLayout(spacing=dp(8), size_hint_y=None, height=dp(50))
        cancel_btn = self.button("إلغاء", lambda x: p.dismiss(), SILVER, DARK, dp(48))
        cancel_btn.size_hint_x = 0.4
        yes_btn = self.button("نعم، تأكيد", lambda x: (p.dismiss(), yes_cb()),
                              RED, WHITE, dp(48))
        yes_btn.size_hint_x = 0.6
        row.add_widget(cancel_btn)
        row.add_widget(yes_btn)
        box.add_widget(row)

    def form_label(self, text, size=13, color=None, height=dp(24)):
        lbl = Label(
            text=ar(text), font_size=sp(size), color=color or DARK,
            size_hint_y=None, height=height, halign="right", valign="middle",
            padding=(dp(4), 0), **self._fk(),
        )
        lbl.bind(size=lambda obj, v: setattr(obj, "text_size", v))
        return lbl

    def form_row(self, *widgets, height=dp(50)):
        row = BoxLayout(size_hint_y=None, height=height, spacing=dp(8))
        for w in widgets:
            w.size_hint_y = None
            w.height = height
            row.add_widget(w)
        return row

    def form_value(self, text, height=dp(44)):
        lbl = Label(
            text=ar(text), font_size=sp(15), color=NAVY,
            size_hint_y=None, height=height, halign="right", valign="middle",
            padding=(dp(12), 0), **self._fk(),
        )
        lbl.bind(size=lambda obj, v: setattr(obj, "text_size", v))
        self._set_bg(lbl, WHITE)
        return lbl

    def form_scroll(self, *widgets):
        scroll = ScrollView(do_scroll_x=False)
        inner = GridLayout(cols=1, spacing=dp(8), padding=dp(2), size_hint_y=None)
        inner.bind(minimum_height=inner.setter("height"))
        for w in widgets:
            inner.add_widget(w)
        scroll.add_widget(inner)
        return scroll

    def form_footer(self, box, holder, save_cb):
        footer = BoxLayout(size_hint_y=None, height=dp(52), spacing=dp(8))
        cancel_btn = self.button(
            "إلغاء", lambda x: holder["p"].dismiss() if holder["p"] else None,
            BLUE, WHITE, dp(48),
        )
        cancel_btn.size_hint_x = 0.4
        save_btn = self.button("حفظ", save_cb, GREEN, WHITE, dp(48))
        save_btn.size_hint_x = 0.6
        footer.add_widget(cancel_btn)
        footer.add_widget(save_btn)
        box.add_widget(footer)

    def form_pair_row(self, side_widget, main_widget):
        side_widget.size_hint_x = 0.36
        main_widget.size_hint_x = 0.64
        return self.form_row(side_widget, main_widget)

    def form_card(self, title, *widgets):
        card = GridLayout(cols=1, spacing=dp(5), padding=dp(10), size_hint_y=None)
        card.bind(minimum_height=card.setter("height"))
        self._set_bg(card, SILVER)
        card.add_widget(self.form_label(title, 15, POS, dp(28)))
        for w in widgets:
            card.add_widget(w)
        return card

    def txt(self, value, size=13, color=None, halign="right", height=dp(22),
            shorten=False):
        lbl = Label(
            text=ar(value), font_size=sp(size), color=color or DARK,
            size_hint_y=None, height=height, halign=halign, valign="middle",
            shorten=shorten, shorten_from="left", **self._fk(),
        )
        lbl.bind(size=lambda obj, v: setattr(obj, "text_size", v))
        return lbl

    def divider(self):
        line = BoxLayout(size_hint_y=None, height=dp(1))
        self._set_bg(line, (MUTED[0], MUTED[1], MUTED[2], 0.30))
        return line

    def empty_state(self, message):
        return self.txt(message, 14, MUTED, "center", dp(70))

    def info_row(self, label, value, color=None, size=14, height=dp(30)):
        row = BoxLayout(size_hint_y=None, height=height, spacing=dp(6))
        val = self.txt(value, size, color or DARK, "left", height, True)
        val.size_hint_x = 0.5
        lab = self.txt(label, size - 1, MUTED, "right", height, True)
        lab.size_hint_x = 0.5
        row.add_widget(val)
        row.add_widget(lab)
        return row

    def info_card(self, *rows, title=None):
        card = GridLayout(cols=1, spacing=dp(2), padding=dp(10), size_hint_y=None)
        card.bind(minimum_height=card.setter("height"))
        self._set_bg(card, SILVER)
        if title:
            card.add_widget(self.form_label(title, 15, POS, dp(28)))
        for i, row in enumerate(rows):
            if i:
                card.add_widget(self.divider())
            card.add_widget(row)
        return card

    def stat_card(self, title, value_text, value_color, rows=()):
        card = GridLayout(cols=1, spacing=dp(2), padding=dp(10), size_hint_y=None)
        card.bind(minimum_height=card.setter("height"))
        self._set_bg(card, SILVER)
        head = BoxLayout(size_hint_y=None, height=dp(42))
        amount = self.txt(value_text, 24, value_color, "left", dp(42))
        amount.size_hint_x = 0.62
        ttl = self.txt(title, 16, DARK, "right", dp(42))
        ttl.size_hint_x = 0.38
        head.add_widget(amount)
        head.add_widget(ttl)
        card.add_widget(head)
        for r in rows:
            card.add_widget(self.divider())
            card.add_widget(r)
        return card

    def note_card(self, note):
        card = GridLayout(cols=1, spacing=dp(4), padding=dp(10), size_hint_y=None)
        card.bind(minimum_height=card.setter("height"))
        self._set_bg(card, SILVER)
        card.add_widget(self.txt("ملاحظات", 13, MUTED, "right", dp(22)))
        body = Label(
            text=ar(note), font_size=sp(14), color=DARK, size_hint_y=None,
            halign="right", valign="top", **self._fk(),
        )
        body.bind(width=lambda o, w: setattr(o, "text_size", (w, None)))
        body.bind(texture_size=lambda o, ts: setattr(o, "height", ts[1] + dp(6)))
        card.add_widget(body)
        return card

    def list_card(self, title, amount=None, amount_color=None, lines=(),
                  accent=None, callback=None):
        lines = [l for l in lines if l]
        height = max(dp(52), dp(44 + 21 * len(lines)))
        card = ListCard(orientation="horizontal", size_hint_y=None, height=height)
        self._set_bg(card, SILVER)
        body = BoxLayout(orientation="vertical", spacing=dp(1),
                         padding=[dp(12), dp(6), dp(10), dp(6)])
        top = BoxLayout(size_hint_y=None, height=dp(28))
        if amount is not None:
            amt = self.txt(amount, 15, amount_color or DARK, "left", dp(28), True)
            amt.size_hint_x = 0.45
            top.add_widget(amt)
        ttl = self.txt(title, 15, DARK, "right", dp(28), True)
        ttl.size_hint_x = 0.55 if amount is not None else 1
        top.add_widget(ttl)
        body.add_widget(top)
        for line in lines:
            body.add_widget(self.txt(line, 12, MUTED, "right", dp(20), True))
        card.add_widget(body)
        strip = BoxLayout(size_hint_x=None, width=dp(5))
        self._set_bg(strip, accent or GRAY)
        card.add_widget(strip)
        if callback:
            card.bind(on_press=callback)
        return card

    def big_action(self, title, subtitle, color, callback, height=dp(78)):
        card = ListCard(orientation="vertical", size_hint_y=None, height=height,
                        padding=[dp(12), dp(8)], spacing=dp(2))
        self._set_bg(card, color)
        card.add_widget(self.txt(title, 17, WHITE, "center", dp(30)))
        card.add_widget(self.txt(subtitle, 13, WHITE, "center", dp(24)))
        card.bind(on_press=callback)
        return card

    def action_bar(self, *specs, height=dp(50)):
        row = BoxLayout(size_hint_y=None, height=height, spacing=dp(8))
        for text, cb, color, tcolor in specs:
            row.add_widget(self.button(text, cb, color, tcolor, height))
        return row

    def detail_popup(self, title, rows, actions, note="", status=None,
                     primary=None, height=0.85):
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(8))
        box.add_widget(self.label(title, 20, DARK, dp(36)))
        if status:
            pill_text, pill_bg, pill_fg = status
            pill = self.label(pill_text, 14, pill_fg, dp(32))
            self._set_bg(pill, pill_bg)
            box.add_widget(pill)
        widgets = [self.info_card(*[self.info_row(*r) for r in rows])]
        if note:
            widgets.append(self.note_card(note))
        box.add_widget(self.form_scroll(*widgets))

        holder = {"p": None}

        def wrap(cb):
            def run(inst):
                if holder["p"]:
                    holder["p"].dismiss()
                cb()
            return run

        if primary:
            ptext, pcb, pcolor, pfg = primary
            box.add_widget(self.button(ptext, wrap(pcb), pcolor, pfg, dp(48)))
        bar = BoxLayout(size_hint_y=None, height=dp(50), spacing=dp(8))
        for atext, acb, acolor, afg in actions:
            bar.add_widget(self.button(atext, wrap(acb), acolor, afg, dp(48)))
        box.add_widget(bar)
        holder["p"] = self.popup(box, height)
        return holder["p"]

    def cashbox_stat_card(self, cur, d):
        net = ((d["rp_in"] + d["ex_in"] + d["ed_in"] + d.get("ext_in", 0) + d["man_in"])
               - (d["rp_out"] + d["ex_out"] + d["ed_out"] + d.get("ext_out", 0)
                  + d["man_out"] + d["internal_out"]))
        rows = [
            self.info_row("سندات", f"+{d['rp_in']:,.0f}  /  -{d['rp_out']:,.0f}"),
            self.info_row("صرافة", f"+{d['ex_in']:,.0f}  /  -{d['ex_out']:,.0f}"),
            self.info_row("حوالات خارجية", f"+{d.get('ext_in', 0):,.2f}  /  -{d.get('ext_out', 0):,.2f}"),
            self.info_row("يدوي", f"+{d['man_in']:,.0f}  /  -{d['man_out']:,.0f}"),
            self.info_row("حوالات مسلّمة", f"-{d['internal_out']:,.2f}"),
        ]
        return self.stat_card(cur, f"{net:+,.2f}", POS if net >= 0 else NEG, rows)

    def fill_valuation(self, items, records):
        special = {r[0]: r[3] for r in records if r[0] != "customer"}
        base = special.get("base", 0)
        items.add_widget(self.stat_card(
            "الصندوق الأساس", f"{base:+,.2f} USD", POS if base >= 0 else NEG, [
                self.info_row("الصندوق المحلي", f"{special.get('local', 0):+,.2f} USD"),
                self.info_row("ديون العملاء", f"{special.get('customers', 0):+,.2f} USD"),
            ]))
        cust_rows = [r for r in records if r[0] == "customer"]
        if cust_rows:
            items.add_widget(self.section_header("العملاء"))
            items.add_widget(self.info_card(*[
                self.info_row(r[2], f"{r[3]:+,.2f} USD", POS if r[3] >= 0 else NEG)
                for r in cust_rows
            ]))

    def section_header(self, title):
        bar = BoxLayout(size_hint_y=None, height=dp(36), padding=[dp(10), 0])
        self._set_bg(bar, BLUE)
        bar.add_widget(self.label(title, 16, GOLD, dp(36)))
        return bar

    def home(self, instance=None):
        self.clear()
        top = BoxLayout(orientation="vertical", size_hint_y=None,
                        height=dp(92), padding=dp(8), spacing=dp(2))
        self._set_bg(top, NAVY)
        top.add_widget(self.label("boodes", 25, WHITE, dp(48)))
        top.add_widget(self.label("محاسبة وصرافة", 14, SILVER, dp(26)))
        self.root_box.add_widget(top)

        self.root_box.add_widget(self.label("لوحة التحكم", 18, NAVY, dp(34)))
        self.root_box.add_widget(self.button(
            "تبديل المظهر: " + ("الوضع الداكن" if not self.dark_mode else "الوضع الفاتح"),
            self.toggle_theme, GOLD, NAVY, dp(40),
        ))

        self.root_box.add_widget(self.icon_button(
            "الصندوق المحلي — النقد الفعلي", self.local_cashbox_page,
            "local_cashbox", GOLD, WHITE, dp(76),
        ))
        self.root_box.add_widget(self.icon_button(
            "الصندوق الأساس — الإجمالي", self.base_cashbox,
            "base_cashbox", BLUE, WHITE, dp(76),
        ))

        scroll = ScrollView(do_scroll_x=False)
        content = GridLayout(
            cols=1, spacing=dp(8), size_hint_y=None,
            padding=[dp(4), dp(4), dp(4), dp(56)],
        )
        content.bind(minimum_height=content.setter("height"))

        groups = [
            ("العمليات", [
                ("سند قبض", lambda x: self.choose_customer_for_rp(RP_RECEIPT), "receipt"),
                ("سند دفع", lambda x: self.choose_customer_for_rp(RP_PAYMENT), "payment"),
                ("رصيد افتتاحي", self.open_balance_menu, "opening_balance"),
                ("عملية صرافة", self.exchange_form, "exchange"),
                ("تحويل بين العملاء", self.transfer_form, "transfer"),
                ("حوالة داخلية", self.internal_transfer_list, "internal_transfer"),
                ("حوالة خارجية", self.external_transfer_list, "transfer"),
            ]),
            ("السجلات", [
                ("العملاء", self.customers_page, "customers"),
                ("سجل الصرافة", self.exchange_list, "exchange_log"),
                ("سجل التحويلات", self.transfer_list, "transfer_log"),
                ("الحوالات المعلّقة", self.pending_internal_transfers, "pending_transfer"),
            ]),
            ("التقارير", [
                ("التقارير", self.reports, "reports"),
                ("تصدير Excel", self.export_excel, "excel"),
            ]),
            ("النسخ الاحتياطي", [
                ("نسخ احتياطي", self.backup_database, "backup"),
                ("استعادة نسخة", self.restore_page, "restore"),
            ]),
        ]
        for group_title, tiles in groups:
            content.add_widget(self.section_header(group_title))
            grid = GridLayout(cols=2, spacing=dp(9), size_hint_y=None)
            grid.bind(minimum_height=grid.setter("height"))
            for title, action, icon_name in tiles:
                grid.add_widget(self.icon_button(
                    title, action, icon_name, SILVER, NAVY, dp(92)
                ))
            content.add_widget(grid)

        scroll.add_widget(content)
        self.root_box.add_widget(scroll)

    def get_customers(self):
        db = self.connect()
        rows = db.execute("SELECT id, name FROM customers ORDER BY name").fetchall()
        db.close()
        return rows

    def customers_page(self, instance=None):
        self.page("العملاء")
        self.root_box.add_widget(self.action_bar(
            ("إضافة عميل", self.add_customer, GREEN, WHITE),
        ))
        search = self.input_field("ابحث بالاسم")
        self.root_box.add_widget(search)
        scroll, items = self.make_scroll()
        self.root_box.add_widget(scroll)

        def refresh(term=""):
            items.clear_widgets()
            db = self.connect()
            rows = db.execute(
                "SELECT id, name, phone FROM customers WHERE name LIKE ? ORDER BY name",
                ("%" + term + "%",),
            ).fetchall()
            db.close()
            if not rows:
                items.add_widget(self.empty_state("لا يوجد عملاء"))
            for cid, name, phone in rows:
                items.add_widget(self.list_card(
                    name, lines=[phone] if phone else [], accent=GOLD,
                    callback=lambda x, id=cid: self.customer_details(id),
                ))

        search.bind(text=lambda o, v: refresh(self.ft(search)))
        refresh()

    def add_customer(self, instance=None, customer_id=None):
        editing = customer_id is not None
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(8))
        box.add_widget(self.label(
            "تعديل العميل" if editing else "عميل جديد", 20, DARK, dp(36)
        ))
        name = self.input_field("الاسم الكامل")
        phone = self.input_field("اختياري")

        if editing:
            db = self.connect()
            row = db.execute(
                "SELECT name, phone FROM customers WHERE id=?", (customer_id,)
            ).fetchone()
            db.close()
            if row:
                name.set_raw_text(row[0])
                phone.set_raw_text(row[1] or "")

        box.add_widget(self.form_scroll(self.form_card(
            "بيانات العميل",
            self.form_label("اسم العميل"), name,
            self.form_label("رقم الهاتف"), phone,
        )))

        holder = {"p": None}

        def save(btn):
            n = self.ft(name).strip()
            ph = self.ft(phone).strip()
            if not n:
                self.message("أدخل اسم العميل")
                return
            db = self.connect()
            if editing:
                db.execute("UPDATE customers SET name=?, phone=? WHERE id=?",
                           (n, ph, customer_id))
            else:
                db.execute("INSERT INTO customers(name, phone) VALUES(?, ?)", (n, ph))
            db.commit()
            db.close()
            if holder["p"]:
                holder["p"].dismiss()
            self.customers_page()
            self.message("تم الحفظ")

        self.form_footer(box, holder, save)
        holder["p"] = self.popup(box, 0.55)

    def delete_customer(self, cid):
        db = self.connect()
        n_rp = db.execute(
            "SELECT COUNT(*) FROM receipts_payments WHERE customer_id=?", (cid,)
        ).fetchone()[0]
        n_tr = db.execute(
            "SELECT COUNT(*) FROM transfers WHERE customer1=? OR customer2=?", (cid, cid)
        ).fetchone()[0]
        n_it = db.execute(
            "SELECT COUNT(*) FROM internal_transfers WHERE sender_id=?", (cid,)
        ).fetchone()[0]
        n_ex = db.execute(
            "SELECT COUNT(*) FROM exchanges WHERE customer_id=? OR customer2_id=?", (cid, cid)
        ).fetchone()[0]
        n_external = db.execute("""
            SELECT COUNT(*) FROM external_transfers
            WHERE (source_kind='customer' AND source_customer_id=?)
               OR (destination_kind='customer' AND destination_customer_id=?)
        """, (cid, cid)).fetchone()[0]
        balances = {c: self.balance(cid, c, db) for c in CURRENCIES}
        db.close()

        if n_rp or n_tr or n_it or n_ex or n_external:
            self.message("لا يمكن الحذف: للعميل حركات مرتبطة.")
            return
        if any(abs(v) > 0.000001 for v in balances.values()):
            self.message("لا يمكن الحذف: رصيد العميل ليس صفراً.")
            return

        def do_delete():
            db2 = self.connect()
            db2.execute("DELETE FROM customers WHERE id=?", (cid,))
            db2.commit()
            db2.close()
            self.customers_page()
            self.message("تم الحذف")

        self.confirm("تأكيد الحذف؟", do_delete)

    def customer_details(self, cid):
        self.page("حساب العميل")
        db = self.connect()
        customer = db.execute(
            "SELECT name, phone FROM customers WHERE id=?", (cid,)
        ).fetchone()
        if not customer:
            db.close()
            self.message("العميل غير موجود")
            self.customers_page()
            return

        balances = {c: self.balance(cid, c, db) for c in CURRENCIES}
        rp_rows = db.execute("""
            SELECT id, kind, amount, currency, note, created_at
            FROM receipts_payments WHERE customer_id=? ORDER BY id DESC
        """, (cid,)).fetchall()
        tr_rows = db.execute("""
            SELECT id, customer1, customer2, amount1, currency1,
                   amount2, currency2, created_at
            FROM transfers WHERE customer1=? OR customer2=?
            ORDER BY id DESC
        """, (cid, cid)).fetchall()
        it_rows = db.execute("""
            SELECT id, sender_amount, sender_currency, cash_amount, cash_currency,
                   fee, beneficiary_name, status, created_at
            FROM internal_transfers WHERE sender_id=? ORDER BY id DESC
        """, (cid,)).fetchall()
        ex_rows = db.execute("""
            SELECT e.id, e.exchange_type, e.customer_name, c2.name,
                   e.give_currency, e.give_amount, e.take_currency, e.take_amount,
                   e.profit_usd, e.created_at
            FROM exchanges e LEFT JOIN customers c2 ON c2.id=e.customer2_id
            WHERE e.customer_id=? OR e.customer2_id=? ORDER BY e.id DESC
        """, (cid, cid)).fetchall()
        ext_rows = db.execute("""
            SELECT id, source_kind, source_amount, source_currency, destination_kind,
                   destination_amount, destination_currency, profit_usd, created_at
            FROM external_transfers WHERE (source_kind='customer' AND source_customer_id=?)
               OR (destination_kind='customer' AND destination_customer_id=?) ORDER BY id DESC
        """, (cid, cid)).fetchall()
        all_names = dict(db.execute("SELECT id, name FROM customers").fetchall())
        db.close()

        head = GridLayout(cols=1, spacing=dp(4), padding=dp(10), size_hint_y=None)
        head.bind(minimum_height=head.setter("height"))
        self._set_bg(head, SILVER)
        name_row = BoxLayout(size_hint_y=None, height=dp(40), spacing=dp(8))
        edit_btn = self.button(
            "تعديل", lambda x: self.add_customer(customer_id=cid), BLUE, WHITE, dp(40)
        )
        edit_btn.size_hint_x = 0.28
        name_row.add_widget(edit_btn)
        name_row.add_widget(self.txt(customer[0], 20, DARK, "right", dp(40)))
        head.add_widget(name_row)
        if customer[1]:
            head.add_widget(self.txt("الهاتف: " + customer[1], 13, MUTED, "right", dp(22)))
        self.root_box.add_widget(head)

        tiles = BoxLayout(size_hint_y=None, height=dp(92), spacing=dp(8))
        for cur in CURRENCIES:
            amt = balances[cur]
            tile = ListCard(orientation="vertical", padding=dp(6), spacing=dp(1))
            self._set_bg(tile, SILVER)
            tile.add_widget(self.txt(cur, 13, MUTED, "center", dp(20)))
            tile.add_widget(self.txt(
                f"{amt:+,.2f}", 20, POS if amt >= 0 else NEG, "center", dp(34)
            ))
            caption = "عليه" if amt > 0.005 else ("له" if amt < -0.005 else "متوازن")
            tile.add_widget(self.txt(caption, 12, MUTED, "center", dp(20)))
            tile.bind(on_press=lambda x, c=cur: self.currency_details(cid, c))
            tiles.add_widget(tile)
        self.root_box.add_widget(tiles)

        scroll, items = self.make_scroll()
        if rp_rows:
            items.add_widget(self.section_header("السندات"))
        for tid, kind, amount, currency, note, date in rp_rows:
            if kind == RP_RECEIPT:
                color, amount_color = POS, POS
            elif kind == RP_PAYMENT:
                color, amount_color = NEG, NEG
            else:
                color, amount_color = ORANGE, DARK
            items.add_widget(self.list_card(
                kind, f"{amount:,.2f} {currency}", amount_color,
                [date + ((" | " + note) if note else "")], color,
                lambda x, t=tid: self.rp_details(t, cid),
            ))

        if tr_rows:
            items.add_widget(self.section_header("التحويلات"))
        for tid, c1, c2, a1, cur1, a2, cur2, date in tr_rows:
            items.add_widget(self.list_card(
                f"{all_names.get(c1, '؟')} → {all_names.get(c2, '؟')}",
                f"{a1:,.2f} {cur1}", DARK,
                [f"يقابله: {a2:,.2f} {cur2}", date], GRAY,
                lambda x, t=tid: self.transfer_details(t, cid),
            ))

        if it_rows:
            items.add_widget(self.section_header("حوالات داخلية"))
        for tid, sa, sc, ca, cc, fee, ben, status, date in it_rows:
            delivered = status == "delivered"
            items.add_widget(self.list_card(
                f"إلى: {ben or '؟'}", f"{sa:,.2f} {sc}", DARK,
                [f"أجور {(fee or 0):,.2f} | التسليم {ca:,.2f} {cc}",
                 ("مسلّمة" if delivered else "معلّقة") + " | " + date],
                POS if delivered else ORANGE,
                lambda x, t=tid: self.internal_transfer_details(t, cid),
            ))

        if ext_rows:
            items.add_widget(self.section_header("حوالات خارجية"))
            for eid, sk, sa, sc, dk, da, dc, pr, date in ext_rows:
                items.add_widget(self.list_card(
                    "حوالة خارجية", f"{sa:,.2f} {sc} / {da:,.2f} {dc}",
                    POS if (pr or 0) >= 0 else NEG, [date], GOLD,
                    lambda x, e=eid: self.external_transfer_details(e),
                ))

        if ex_rows:
            items.add_widget(self.section_header("صرافة"))
        for eid, mode, name, second_name, gc, ga, tc, ta, pr, date in ex_rows:
            pr = pr or 0
            mode_label = {"cash": "نقدية بالصندوق", "account": "على حساب عميل", "between": "بين عميلين"}.get(mode, "صرافة")
            parties = f"{name or 'زبون عابر'}" + (f" → {second_name}" if mode == "between" and second_name else "")
            items.add_widget(self.list_card(
                f"{mode_label}: {parties}", f"ربح {pr:+,.2f} USD", POS if pr >= 0 else NEG,
                [f"أعطينا {ga:,.2f} {gc} | أخذنا {ta:,.2f} {tc}", date], GOLD,
                lambda x, e=eid: self.exchange_details(e, cid),
            ))

        if not (rp_rows or tr_rows or it_rows or ex_rows or ext_rows):
            items.add_widget(self.empty_state("لا توجد حركات لهذا العميل"))
        items.add_widget(BoxLayout(size_hint_y=None, height=dp(10)))
        items.add_widget(self.button(
            "حذف العميل", lambda x: self.delete_customer(cid), RED, WHITE, dp(46)
        ))
        self.root_box.add_widget(scroll)

    def currency_details(self, cid, currency):
        self.page(f"كشف {currency}")
        db = self.connect()
        cust = db.execute("SELECT name FROM customers WHERE id=?", (cid,)).fetchone()
        rows = db.execute("""
            SELECT kind, amount, note, created_at FROM receipts_payments
            WHERE customer_id=? AND currency=? ORDER BY id DESC
        """, (cid, currency)).fetchall()
        ext_ledger = []
        for a, cur, fee, fee_cur, fee_dir, note, date in db.execute("""
            SELECT source_amount, source_currency, source_fee, source_fee_currency,
                   source_fee_direction, note, created_at FROM external_transfers
            WHERE source_kind='customer' AND source_customer_id=?
        """, (cid,)).fetchall():
            if cur == currency:
                ext_ledger.append(("حوالة خارجية — مبلغ مستحق لنا", a, note, date, "+"))
            if fee_cur == currency and fee:
                ext_ledger.append(("أجور حوالة خارجية — " + fee_dir, fee, note, date,
                                   "+" if fee_dir == "لنا" else "−"))
        for a, cur, fee, fee_cur, fee_dir, note, date in db.execute("""
            SELECT destination_amount, destination_currency, destination_fee,
                   destination_fee_currency, destination_fee_direction, note, created_at
            FROM external_transfers WHERE destination_kind='customer' AND destination_customer_id=?
        """, (cid,)).fetchall():
            if cur == currency:
                ext_ledger.append(("حوالة خارجية — مبلغ مستحق للعميل", a, note, date, "−"))
            if fee_cur == currency and fee:
                ext_ledger.append(("أجور حوالة خارجية — " + fee_dir, fee, note, date,
                                   "+" if fee_dir == "لنا" else "−"))
        for a, note, date in db.execute("""SELECT take_amount,note,created_at FROM exchanges
            WHERE exchange_type IN ('account','between') AND customer_id=? AND take_currency=?""",(cid,currency)).fetchall():
            ext_ledger.append(("صرافة — مبلغ مستحق لنا",a,note,date,"+"))
        for a, note, date in db.execute("""SELECT give_amount,note,created_at FROM exchanges
            WHERE exchange_type='account' AND customer_id=? AND give_currency=?""",(cid,currency)).fetchall():
            ext_ledger.append(("صرافة — مبلغ مستحق للعميل",a,note,date,"−"))
        for a, note, date in db.execute("""SELECT give_amount,note,created_at FROM exchanges
            WHERE exchange_type='between' AND customer2_id=? AND give_currency=?""",(cid,currency)).fetchall():
            ext_ledger.append(("صرافة — مبلغ مستحق للعميل",a,note,date,"−"))
        for a, direction, note, date in db.execute("""SELECT fee1,fee1_direction,note,created_at FROM exchanges
            WHERE exchange_type IN ('account','between') AND customer_id=? AND fee1_currency=? AND fee1>0""",(cid,currency)).fetchall():
            ext_ledger.append(("أجور الصرافة — "+direction,a,note,date,"+" if direction=="لنا" else "−"))
        for a, direction, note, date in db.execute("""SELECT fee2,fee2_direction,note,created_at FROM exchanges
            WHERE exchange_type='between' AND customer2_id=? AND fee2_currency=? AND fee2>0""",(cid,currency)).fetchall():
            ext_ledger.append(("أجور الصرافة — "+direction,a,note,date,"+" if direction=="لنا" else "−"))
        bal = self.balance(cid, currency, db)
        db.close()

        caption = "عليه" if bal > 0.005 else ("له" if bal < -0.005 else "متوازن")
        self.root_box.add_widget(self.stat_card(
            cust[0] if cust else "", f"{bal:+,.2f} {currency}",
            POS if bal >= 0 else NEG, [self.info_row("الحالة", caption)],
        ))

        scroll, items = self.make_scroll()
        if not rows and not ext_ledger:
            items.add_widget(self.empty_state("لا توجد حركات"))
        ledger = []
        for kind, amount, note, date in rows:
            plus = kind in (RP_PAYMENT, RP_OPEN_DEBIT)
            minus = kind in (RP_RECEIPT, RP_OPEN_CREDIT)
            sign = "+" if plus else ("−" if minus else "")
            ledger.append((date, kind, amount, note, sign))
        ledger.extend(ext_ledger and [(r[3], r[0], r[1], r[2], r[4]) for r in ext_ledger] or [])
        ledger.sort(key=lambda r: r[0], reverse=True)
        for date, kind, amount, note, sign in ledger:
            color = POS if sign == "+" else (NEG if sign == "−" else DARK)
            items.add_widget(self.list_card(
                kind, f"{sign}{amount:,.2f} {currency}", color,
                [date + ((" | " + note) if note else "")], color,
            ))
        self.root_box.add_widget(scroll)
        self.root_box.add_widget(self.action_bar(
            ("رجوع", lambda x: self.customer_details(cid), SILVER, DARK),
        ))

    def balance(self, cid, currency, conn=None):
        owns = conn is None
        db = conn or self.connect()

        receipt = db.execute("""
            SELECT COALESCE(SUM(amount), 0) FROM receipts_payments
            WHERE customer_id=? AND currency=? AND kind=?
        """, (cid, currency, RP_RECEIPT)).fetchone()[0] or 0

        payment = db.execute("""
            SELECT COALESCE(SUM(amount), 0) FROM receipts_payments
            WHERE customer_id=? AND currency=? AND kind=?
        """, (cid, currency, RP_PAYMENT)).fetchone()[0] or 0

        open_debit = db.execute("""
            SELECT COALESCE(SUM(amount), 0) FROM receipts_payments
            WHERE customer_id=? AND currency=? AND kind=?
        """, (cid, currency, RP_OPEN_DEBIT)).fetchone()[0] or 0

        open_credit = db.execute("""
            SELECT COALESCE(SUM(amount), 0) FROM receipts_payments
            WHERE customer_id=? AND currency=? AND kind=?
        """, (cid, currency, RP_OPEN_CREDIT)).fetchone()[0] or 0

        result = payment + open_debit - receipt - open_credit

        sent = db.execute("""
            SELECT COALESCE(SUM(amount1), 0) FROM transfers
            WHERE customer1=? AND currency1=?
        """, (cid, currency)).fetchone()[0] or 0
        received = db.execute("""
            SELECT COALESCE(SUM(amount2), 0) FROM transfers
            WHERE customer2=? AND currency2=?
        """, (cid, currency)).fetchone()[0] or 0
        result += sent - received

        for fee, direction in db.execute("""
            SELECT COALESCE(fee1, 0), fee1_direction FROM transfers
            WHERE customer1=? AND currency1=?
        """, (cid, currency)).fetchall():
            result += (fee or 0) if direction == "عليه" else -(fee or 0)

        for fee, direction in db.execute("""
            SELECT COALESCE(fee2, 0), fee2_direction FROM transfers
            WHERE customer2=? AND currency2=?
        """, (cid, currency)).fetchall():
            result += (fee or 0) if direction == "عليه" else -(fee or 0)

        # صرافة الحساب: النقدية فقط تؤثر على الصندوق؛ صرافة الحساب تؤثر على العملاء.
        ex_take = db.execute("""SELECT COALESCE(SUM(take_amount),0) FROM exchanges
            WHERE exchange_type IN ('account','between') AND customer_id=? AND take_currency=?""",(cid,currency)).fetchone()[0] or 0
        ex_give_same = db.execute("""SELECT COALESCE(SUM(give_amount),0) FROM exchanges
            WHERE exchange_type='account' AND customer_id=? AND give_currency=?""",(cid,currency)).fetchone()[0] or 0
        ex_give_second = db.execute("""SELECT COALESCE(SUM(give_amount),0) FROM exchanges
            WHERE exchange_type='between' AND customer2_id=? AND give_currency=?""",(cid,currency)).fetchone()[0] or 0
        ex_fee_first = db.execute("""SELECT COALESCE(SUM(CASE WHEN fee1_direction='لنا' THEN fee1 ELSE -fee1 END),0)
            FROM exchanges WHERE exchange_type IN ('account','between') AND customer_id=? AND fee1_currency=?""",(cid,currency)).fetchone()[0] or 0
        ex_fee_second = db.execute("""SELECT COALESCE(SUM(CASE WHEN fee2_direction='لنا' THEN fee2 ELSE -fee2 END),0)
            FROM exchanges WHERE exchange_type='between' AND customer2_id=? AND fee2_currency=?""",(cid,currency)).fetchone()[0] or 0
        # في كشف الحساب: المبلغ المستحق لنا من العميل موجب، والمبلغ المستحق
        # للعميل سالب؛ لذلك مبلغ الأخذ موجب ومبلغ الدفع سالب.
        result += ex_take - ex_give_same - ex_give_second + ex_fee_first + ex_fee_second

        # الحوالات الخارجية: المصدر يزيد ما لنا، والوجهة تزيد ما علينا.
        ext_source = db.execute("""
            SELECT COALESCE(SUM(source_amount), 0) FROM external_transfers
            WHERE source_kind='customer' AND source_customer_id=? AND source_currency=?
        """, (cid, currency)).fetchone()[0] or 0
        ext_dest = db.execute("""
            SELECT COALESCE(SUM(destination_amount), 0) FROM external_transfers
            WHERE destination_kind='customer' AND destination_customer_id=? AND destination_currency=?
        """, (cid, currency)).fetchone()[0] or 0
        ext_fee_source = db.execute("""
            SELECT COALESCE(SUM(CASE WHEN source_fee_direction='لنا' THEN source_fee ELSE -source_fee END), 0)
            FROM external_transfers
            WHERE source_kind='customer' AND source_customer_id=? AND source_fee_currency=?
        """, (cid, currency)).fetchone()[0] or 0
        ext_fee_dest = db.execute("""
            SELECT COALESCE(SUM(CASE WHEN destination_fee_direction='لنا' THEN destination_fee ELSE -destination_fee END), 0)
            FROM external_transfers
            WHERE destination_kind='customer' AND destination_customer_id=? AND destination_fee_currency=?
        """, (cid, currency)).fetchone()[0] or 0
        result += ext_source - ext_dest + ext_fee_source + ext_fee_dest

        internal_due = db.execute("""
            SELECT COALESCE(SUM(sender_amount + COALESCE(fee, 0)), 0)
            FROM internal_transfers WHERE sender_id=? AND sender_currency=?
        """, (cid, currency)).fetchone()[0] or 0
        result += internal_due

        if owns:
            db.close()
        return result

    # ========================================
    # السندات
    # ========================================
    def choose_customer_for_rp(self, kind):
        customers = self.get_customers()
        if not customers:
            self.message("أضف عميلاً أولاً")
            return
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(8))
        box.add_widget(self.label(f"اختر العميل — {kind}", 19, DARK, dp(36)))
        scroll, items = self.make_scroll()
        holder = {"p": None}
        for cid, name in customers:
            def cb(inst, id=cid):
                if holder["p"]:
                    holder["p"].dismiss()
                self.rp_form(id, kind)
            items.add_widget(self.list_card(name, accent=GOLD, callback=cb))
        box.add_widget(scroll)
        box.add_widget(self.action_bar(
            ("إلغاء", lambda x: holder["p"].dismiss(), SILVER, DARK), height=dp(48),
        ))
        holder["p"] = self.popup(box, 0.78)

    def open_balance_menu(self, instance=None):
        self.page("الرصيد الافتتاحي")
        self.root_box.add_widget(self.txt(
            "سجّل ديونك القديمة قبل بدء الاستخدام", 14, MUTED, "center", dp(36)
        ))
        self.root_box.add_widget(self.big_action(
            "رصيد افتتاحي لنا", "العميل مدين لنا", GREEN,
            lambda x: self.choose_customer_for_rp(RP_OPEN_DEBIT),
        ))
        self.root_box.add_widget(self.big_action(
            "رصيد افتتاحي علينا", "نحن مدينون للعميل", RED,
            lambda x: self.choose_customer_for_rp(RP_OPEN_CREDIT),
        ))
        self.root_box.add_widget(self.txt(
            "الرصيد الافتتاحي لا يؤثر على الصندوق المحلي", 12, MUTED, "center", dp(30)
        ))
        self.root_box.add_widget(self.action_bar(
            ("سجل كل السندات", self.rp_list_all, BLUE, WHITE),
        ))

    def rp_form(self, cid, kind, tid=None):
        editing = tid is not None
        old = None
        if editing:
            db = self.connect()
            old = db.execute("""
                SELECT customer_id, kind, amount, currency, note
                FROM receipts_payments WHERE id=?
            """, (tid,)).fetchone()
            db.close()
            if not old:
                self.message("السند غير موجود")
                return
            cid = old[0]
            kind = old[1]

        db = self.connect()
        cust = db.execute("SELECT name FROM customers WHERE id=?", (cid,)).fetchone()
        db.close()
        name = cust[0] if cust else "؟"

        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(6))
        box.add_widget(self.label(
            ("تعديل " if editing else "") + f"{kind}", 20, DARK, dp(36)
        ))

        amount = self.input_field("0.00", True)
        currency = self.currency_spinner(old[3] if editing else "USD")
        note = self.input_field("اكتب بياناً (اختياري)")

        if editing:
            amount.text = arabic_digits(old[2])
            note.set_raw_text(old[4] or "")

        box.add_widget(self.form_scroll(self.form_card(
            "بيانات السند",
            self.form_label("العميل"), self.form_value(name),
            self.form_label("المبلغ"), self.form_pair_row(currency, amount),
            self.form_label("البيان"), note,
        )))

        holder = {"p": None}

        def save(btn):
            try:
                v = float(self.ft(amount))
                if v <= 0:
                    raise ValueError
            except ValueError:
                self.message("أدخل مبلغاً صحيحاً أكبر من صفر")
                return
            nv = self.ft(note).strip()
            cur_val = currency.text
            db2 = self.connect()
            if editing:
                db2.execute("""
                    UPDATE receipts_payments SET amount=?, currency=?, note=? WHERE id=?
                """, (v, cur_val, nv, tid))
            else:
                db2.execute("""
                    INSERT INTO receipts_payments
                        (customer_id, kind, amount, currency, note, created_at)
                    VALUES(?, ?, ?, ?, ?, ?)
                """, (cid, kind, v, cur_val, nv, now_text()))
            db2.commit()
            db2.close()
            if holder["p"]:
                holder["p"].dismiss()
            self.customer_details(cid)

        self.form_footer(box, holder, save)
        holder["p"] = self.popup(box, 0.75)

    def rp_details(self, tid, cid):
        db = self.connect()
        row = db.execute("""
            SELECT rp.kind, rp.amount, rp.currency, rp.note, rp.created_at, c.name
            FROM receipts_payments rp
            LEFT JOIN customers c ON c.id = rp.customer_id
            WHERE rp.id=?
        """, (tid,)).fetchone()
        db.close()
        if not row:
            self.message("غير موجود")
            return
        kind, amount, currency, note, date, cname = row

        def remove():
            db2 = self.connect()
            db2.execute("DELETE FROM receipts_payments WHERE id=?", (tid,))
            db2.commit()
            db2.close()
            if cid:
                self.customer_details(cid)
            else:
                self.rp_list_all()

        if kind == RP_RECEIPT:
            pill, color = (kind, GREEN, WHITE), POS
        elif kind == RP_PAYMENT:
            pill, color = (kind, RED, WHITE), NEG
        else:
            pill, color = (kind, ORANGE, NAVY), None
        self.detail_popup(
            "تفاصيل السند",
            [
                ("العميل", cname or "؟"),
                ("المبلغ", f"{amount:,.2f} {currency}", color),
                ("التاريخ", date),
            ],
            [
                ("تعديل", lambda: self.rp_form(cid, kind, tid), SILVER, DARK),
                ("حذف", lambda: self.confirm("حذف السند؟", remove), RED, WHITE),
            ],
            note=note, status=pill, height=0.66,
        )

    def rp_list_all(self, instance=None):
        self.page("سجل السندات")
        scroll, items = self.make_scroll()
        db = self.connect()
        rows = db.execute("""
            SELECT rp.id, c.name, rp.kind, rp.amount, rp.currency,
                   rp.note, rp.created_at
            FROM receipts_payments rp
            LEFT JOIN customers c ON c.id = rp.customer_id
            ORDER BY rp.id DESC
        """).fetchall()
        db.close()
        if not rows:
            items.add_widget(self.empty_state("لا توجد سندات"))
        for tid, name, kind, amount, currency, note, date in rows:
            if kind == RP_RECEIPT:
                color, amount_color = POS, POS
            elif kind == RP_PAYMENT:
                color, amount_color = NEG, NEG
            else:
                color, amount_color = ORANGE, DARK
            items.add_widget(self.list_card(
                name or "؟", f"{amount:,.2f} {currency}", amount_color,
                [kind + " | " + date + ((" | " + note) if note else "")], color,
                lambda x, t=tid: self.rp_details(t, None),
            ))
        self.root_box.add_widget(scroll)

    # ========================================
    # الصرافة
    # ========================================
    def exchange_form(self, instance=None, ex_id=None):
        editing = ex_id is not None
        old = None
        if editing:
            db = self.connect()
            old = db.execute("""
                SELECT customer_id, customer_name, give_currency, give_amount,
                       take_currency, take_amount, profit_usd, note, rate_market,
                       COALESCE(exchange_type,'cash'), customer2_id,
                       COALESCE(fee1,0), COALESCE(fee1_currency,'USD'),
                       COALESCE(fee1_direction,'لنا'), COALESCE(fee2,0),
                       COALESCE(fee2_currency,'USD'), COALESCE(fee2_direction,'لنا')
                FROM exchanges WHERE id=?
            """, (ex_id,)).fetchone()
            db.close()
            if not old:
                self.message("عملية الصرافة غير موجودة")
                return

        customers = self.get_customers()
        name_by_id = {cid: name for cid, name in customers}
        customer_values = [ar(f"{name} · {cid}") for cid, name in customers]
        customer_map = {ar(f"{name} · {cid}"): cid for cid, name in customers}
        walkin = ar("زبون عابر")
        first_values = [walkin] + customer_values
        mode_map = {
            ar("نقدية بالصندوق"): "cash",
            ar("على حساب عميل"): "account",
            ar("بين حسابَي عميلين"): "between",
        }
        mode_names = {v: k for k, v in mode_map.items()}
        old_mode = old[9] if editing else "cash"
        mode = StyledSpinner(text=mode_names.get(old_mode, mode_names["cash"]),
            values=list(mode_map), option_cls=ArabicSpinnerOption,
            size_hint_y=None, height=dp(44), color=NAVY, **self._fk())
        first_default = (ar(f"{name_by_id.get(old[0], '')} · {old[0]}")
                         if editing and old[0] in name_by_id else walkin)
        first_customer = StyledSpinner(text=first_default, values=first_values,
            option_cls=ArabicSpinnerOption, size_hint_y=None, height=dp(44),
            color=NAVY, **self._fk())
        second_default_id = old[10] if editing else (customers[1][0] if len(customers)>1 else (customers[0][0] if customers else None))
        second_default = ar(f"{name_by_id.get(second_default_id, '')} · {second_default_id}") if second_default_id in name_by_id else (customer_values[0] if customer_values else walkin)
        second_customer = StyledSpinner(text=second_default, values=customer_values or [walkin],
            option_cls=ArabicSpinnerOption, size_hint_y=None, height=dp(44),
            color=NAVY, **self._fk())
        cash_name = self.input_field("اسم اختياري للعملية النقدية")
        take_amount = self.input_field("المبلغ الذي نستلمه", True)
        take_currency = self.currency_spinner(old[4] if editing else "EUR")
        give_amount = self.input_field("المبلغ الذي ندفعه", True)
        give_currency = self.currency_spinner(old[2] if editing else "USD")
        fee1 = self.input_field("أجور الطرف الأول", True)
        fee1_currency = self.currency_spinner(old[12] if editing else "USD")
        fee1_direction = StyledSpinner(text=ar(old[13] if editing else "لنا"),
            values=[ar("لنا"), ar("علينا")], option_cls=ArabicSpinnerOption,
            size_hint_y=None, height=dp(42), color=NAVY, **self._fk())
        fee2 = self.input_field("أجور الطرف الثاني", True)
        fee2_currency = self.currency_spinner(old[15] if editing else "USD")
        fee2_direction = StyledSpinner(text=ar(old[16] if editing else "لنا"),
            values=[ar("لنا"), ar("علينا")], option_cls=ArabicSpinnerOption,
            size_hint_y=None, height=dp(42), color=NAVY, **self._fk())
        note = self.input_field("اكتب ملاحظة (اختياري)")
        base_rate = self.get_base_eur_rate()
        rate = old[8] if editing and old[8] else base_rate
        profit = self.input_field("0.00", True)
        profit.readonly = True
        calc_label = self.label("الربح: —", 14, GREEN, dp(34))

        if editing:
            take_amount.text = arabic_digits(old[5]); give_amount.text = arabic_digits(old[3])
            profit.text = arabic_digits(old[6] or 0)
            fee1.text = arabic_digits(old[11] or 0); fee2.text = arabic_digits(old[14] or 0)
            cash_name.set_raw_text(old[1] or ""); note.set_raw_text(old[7] or "")

        def mode_value(): return mode_map.get(mode.text, "cash")
        def update_visibility(*_):
            m = mode_value()
            first_customer.opacity = 1 if m in ("account", "between") else 0
            first_customer.disabled = m == "cash"
            first_customer.height = dp(44) if m in ("account", "between") else dp(1)
            second_customer.opacity = 1 if m == "between" else 0
            second_customer.disabled = m != "between"
            second_customer.height = dp(44) if m == "between" else dp(1)
            cash_name.opacity = 1 if m == "cash" else 0
            cash_name.disabled = m != "cash"
            cash_name.height = dp(50) if m == "cash" else dp(1)
            fee2_card.opacity = 1 if m in ("cash", "between") else 0
            fee2_card.disabled = m == "account"
            fee2_card.height = dp(150) if m in ("cash", "between") else dp(1)
        def calculate(*_):
            try:
                er = rate or 1.0
                if (take_currency.text == "EUR" or give_currency.text == "EUR"
                    or (float(self.ft(fee1) or 0)>0 and fee1_currency.text=="EUR")
                    or (mode_value() in ("cash","between") and float(self.ft(fee2) or 0)>0 and fee2_currency.text=="EUR")) and not rate:
                    calc_label.text = ar("احفظ سعر اليورو الأساس أولاً")
                    calc_label.color = ORANGE
                    return
                ta=float(self.ft(take_amount)); ga=float(self.ft(give_amount))
                f1=float(self.ft(fee1) or 0); f2=float(self.ft(fee2) or 0)
                s1=f1 if fee1_direction.text==ar("لنا") else -f1
                s2=f2 if fee2_direction.text==ar("لنا") else -f2
                value=self.to_usd(ta,take_currency.text,er)-self.to_usd(ga,give_currency.text,er)
                value += self.to_usd(s1,fee1_currency.text,er)
                if mode_value() in ("cash","between"):
                    value += self.to_usd(s2,fee2_currency.text,er)
                profit.text=arabic_digits(f"{value:.2f}")
                calc_label.text=ar(f"الربح: {value:+,.2f} USD")
                calc_label.color=POS if value>=0 else NEG
            except (ValueError,TypeError):
                calc_label.text=ar("أدخل المبالغ لحساب الربح"); calc_label.color=GRAY

        fee2_card = self.form_card("أجور الطرف الثاني", self.form_pair_row(fee2_currency,fee2),
                                   self.form_label("نوع الأجور"), fee2_direction)
        mode.bind(text=update_visibility)
        mode.bind(text=calculate)
        for w in (take_amount,give_amount,fee1,fee2): w.bind(text=calculate)
        for w in (take_currency,give_currency,fee1_currency,fee2_currency,fee1_direction,fee2_direction): w.bind(text=calculate)
        update_visibility(); calculate()

        body=BoxLayout(orientation="vertical",padding=dp(10),spacing=dp(6))
        body.add_widget(self.label(("تعديل " if editing else "")+"عملية صرافة",20,DARK,dp(36)))
        body.add_widget(self.form_scroll(
            self.form_card("نوع الصرافة",mode),
            self.form_card("الحسابات",self.form_label("العميل الأول"),first_customer,
                           self.form_label("العميل الثاني — عند الصرافة بين عميلين"),second_customer,
                           self.form_label("اسم العملية النقدية (اختياري)"),cash_name),
            self.form_card("المبالغ",self.form_label("المبلغ الذي نستلمه"),self.form_pair_row(take_currency,take_amount),
                           self.form_label("المبلغ الذي ندفعه"),self.form_pair_row(give_currency,give_amount)),
            self.form_card("أجور الطرف الأول",self.form_pair_row(fee1_currency,fee1),
                           self.form_label("نوع الأجور"),fee1_direction),
            fee2_card,
            self.form_card("سعر الأساس",self.form_value(f"سعر اليورو الأساس: {rate:.6f} USD" if rate else "لم يتم ضبط سعر اليورو الأساس")),
            self.form_card("الربح",calc_label,profit,self.form_label("الربح محسوب تلقائياً بالدولار")),
            self.form_card("ملاحظات",note),
        ))
        holder={"p":None}
        def save(_):
            m=mode_value(); cid=customer_map.get(first_customer.text) if m in ("account","between") else None
            cid2=customer_map.get(second_customer.text) if m=="between" else None
            try:
                ta=float(self.ft(take_amount)); ga=float(self.ft(give_amount))
                f1=float(self.ft(fee1) or 0); f2=float(self.ft(fee2) or 0)
                if ta<=0 or ga<=0 or f1<0 or f2<0: raise ValueError
                if m in ("account","between") and cid is None: raise ValueError
                if m=="between" and (cid2 is None or cid2==cid): raise ValueError
                if (take_currency.text=="EUR" or give_currency.text=="EUR" or
                    (f1>0 and fee1_currency.text=="EUR") or
                    (m in ("cash","between") and f2>0 and fee2_currency.text=="EUR")) and not rate:
                    self.message("احفظ سعر اليورو الأساس قبل تسجيل العملية"); return
            except (ValueError,TypeError):
                self.message("تحقق من المبالغ واختيار العملاء"); return
            # احسب الربح مجدداً عند الحفظ من القيم الحالية، ولا تعتمد على نص الحقل.
            er = rate or 1.0
            signed_fee1 = f1 if fee1_direction.text == ar("لنا") else -f1
            signed_fee2 = f2 if fee2_direction.text == ar("لنا") else -f2
            pval = (self.to_usd(ta, take_currency.text, er)
                    - self.to_usd(ga, give_currency.text, er)
                    + self.to_usd(signed_fee1, fee1_currency.text, er))
            if m in ("cash", "between"):
                pval += self.to_usd(signed_fee2, fee2_currency.text, er)
            customer_name = (self.ft(cash_name).strip() or "زبون عابر") if m=="cash" else name_by_id.get(cid,"")
            f2_saved = f2 if m in ("cash","between") else 0
            f2_dir = "لنا" if fee2_direction.text==ar("لنا") else "علينا"
            f1_dir = "لنا" if fee1_direction.text==ar("لنا") else "علينا"
            vals=(cid,customer_name,give_currency.text,ga,take_currency.text,ta,
                  ga/ta if ta else 0,rate,pval,self.ft(note).strip(),m,cid2,
                  f1,fee1_currency.text,f1_dir,f2_saved,fee2_currency.text,f2_dir)
            db2=self.connect()
            if editing:
                db2.execute("""UPDATE exchanges SET customer_id=?,customer_name=?,give_currency=?,give_amount=?,take_currency=?,take_amount=?,
                    rate_used=?,rate_market=?,profit_usd=?,note=?,exchange_type=?,customer2_id=?,fee1=?,fee1_currency=?,fee1_direction=?,
                    fee2=?,fee2_currency=?,fee2_direction=? WHERE id=?""",vals+(ex_id,))
            else:
                db2.execute("""INSERT INTO exchanges (customer_id,customer_name,give_currency,give_amount,take_currency,take_amount,
                    rate_used,rate_market,profit_usd,note,exchange_type,customer2_id,fee1,fee1_currency,fee1_direction,fee2,fee2_currency,fee2_direction,created_at)
                    VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",vals+(now_text(),))
            db2.commit(); db2.close()
            if holder["p"]: holder["p"].dismiss()
            self.exchange_list()
        self.form_footer(body,holder,save)
        holder["p"]=self.popup(body,0.96)

    def exchange_list(self, instance=None):
        self.page("سجل الصرافة")
        self.root_box.add_widget(self.action_bar(
            ("عملية صرافة جديدة", self.exchange_form, GREEN, WHITE),
        ))
        scroll, items = self.make_scroll()
        db = self.connect()
        rows = db.execute("""
            SELECT e.id, e.exchange_type, e.customer_name, c2.name,
                   e.take_currency, e.take_amount, e.give_currency, e.give_amount,
                   e.profit_usd, e.created_at
            FROM exchanges e LEFT JOIN customers c2 ON c2.id=e.customer2_id
            ORDER BY e.id DESC
        """).fetchall()
        db.close()
        if not rows:
            items.add_widget(self.empty_state("لا توجد عمليات"))
        for eid, mode, name, second_name, tc, ta, gc, ga, pr, date in rows:
            pr = pr or 0
            mode_label = {"cash": "نقدية بالصندوق", "account": "على حساب عميل", "between": "بين عميلين"}.get(mode, "صرافة")
            parties = (name or "زبون عابر") + (f" → {second_name}" if mode == "between" and second_name else "")
            items.add_widget(self.list_card(
                f"{mode_label}: {parties}", f"{pr:+,.2f} USD", POS if pr >= 0 else NEG,
                [f"أخذنا: {ta:,.2f} {tc}  |  أعطينا: {ga:,.2f} {gc}", date], GOLD,
                lambda x, e=eid: self.exchange_details(e),
            ))
        self.root_box.add_widget(scroll)

    def exchange_details(self, ex_id, owner_id=None):
        db = self.connect()
        row = db.execute("""SELECT e.customer_id,e.customer_name,e.take_currency,e.take_amount,
            e.give_currency,e.give_amount,e.profit_usd,e.note,e.created_at,
            COALESCE(e.exchange_type,'cash'),e.customer2_id,c2.name,
            COALESCE(e.fee1,0),COALESCE(e.fee1_currency,'USD'),COALESCE(e.fee1_direction,'لنا'),
            COALESCE(e.fee2,0),COALESCE(e.fee2_currency,'USD'),COALESCE(e.fee2_direction,'لنا')
            FROM exchanges e LEFT JOIN customers c2 ON c2.id=e.customer2_id WHERE e.id=?""",(ex_id,)).fetchone()
        db.close()
        if not row:
            self.message("غير موجودة"); return
        cid,name,tc,ta,gc,ga,pr,note,date,mode,cid2,name2,f1,f1c,f1d,f2,f2c,f2d=row
        pr=pr or 0
        mode_label={"cash":"نقدية بالصندوق","account":"على حساب عميل","between":"بين حسابَي عميلين"}.get(mode,"صرافة")
        def remove():
            db2=self.connect(); db2.execute("DELETE FROM exchanges WHERE id=?",(ex_id,)); db2.commit(); db2.close()
            self.customer_details(owner_id) if owner_id is not None else self.exchange_list()
        rows=[("النوع",mode_label),("العميل الأول",name or "زبون عابر")]
        if mode=="between": rows.append(("العميل الثاني",name2 or "؟"))
        rows.extend([("أخذنا",f"{ta:,.2f} {tc}",POS),("أعطينا",f"{ga:,.2f} {gc}",NEG),
                     ("أجور الطرف الأول",f"{f1:,.2f} {f1c} — {f1d}"),
                     ("أجور الطرف الثاني",f"{f2:,.2f} {f2c} — {f2d}"),
                     ("الربح",f"{pr:+,.2f} USD",POS if pr>=0 else NEG),("التاريخ",date)])
        self.detail_popup("تفاصيل الصرافة",rows,[
            ("تعديل",lambda:self.exchange_form(ex_id=ex_id),SILVER,DARK),
            ("حذف",lambda:self.confirm("حذف العملية؟",remove),RED,WHITE)],note=note,height=0.88)

    # ========================================
    # التحويل بين العملاء
    # ========================================
    def transfer_form(self, instance=None, transfer_id=None, owner_id=None):
        editing = transfer_id is not None
        old = None
        if editing:
            db = self.connect()
            old = db.execute("""
                SELECT customer1, customer2, amount1, currency1,
                       amount2, currency2, fee1, fee1_direction,
                       fee2, fee2_direction, note, eur_rate_used
                FROM transfers WHERE id=?
            """, (transfer_id,)).fetchone()
            db.close()
            if not old:
                self.message("التحويل غير موجود")
                return

        customers = self.get_customers()
        if len(customers) < 2:
            self.message("أضف عميلين على الأقل")
            return

        names = {cid: name for cid, name in customers}
        ids = list(names.keys())
        disp_to_id = {ar(f"{name} · {cid}"): cid for cid, name in customers}
        disp_values = [ar(f"{name} · {cid}") for cid, name in customers]
        dir_values = [ar("عليه"), ar("له")]
        dir_map = {ar("عليه"): "عليه", ar("له"): "له"}

        def make_spinner(cid):
            return StyledSpinner(
                text=ar(f"{names[cid]} · {cid}"), values=disp_values,
                option_cls=ArabicSpinnerOption,
                size_hint_y=None, height=dp(44), color=NAVY, **self._fk(),
            )

        c1 = make_spinner(old[0] if editing else ids[0])
        amt1 = self.input_field("0.00", True)
        cur1 = self.currency_spinner(old[3] if editing else "USD")
        c2 = make_spinner(old[1] if editing else ids[1])
        amt2 = self.input_field("0.00", True)
        cur2 = self.currency_spinner(old[5] if editing else "USD")
        fee1 = self.input_field("0.00", True)
        d1 = StyledSpinner(
            text=ar(old[7] if editing else "عليه"), values=dir_values,
            option_cls=ArabicSpinnerOption,
            size_hint_y=None, height=dp(42), color=NAVY, **self._fk(),
        )
        fee2 = self.input_field("0.00", True)
        d2 = StyledSpinner(
            text=ar(old[9] if editing else "عليه"), values=dir_values,
            option_cls=ArabicSpinnerOption,
            size_hint_y=None, height=dp(42), color=NAVY, **self._fk(),
        )
        note = self.input_field("اكتب ملاحظة (اختياري)")
        eur_rate_used = (old[11] if editing and old[11] else self.get_base_eur_rate())
        profit_preview = self.label("ربح التحويل التقديري: —", 14, POS, dp(42))
        self._set_bg(profit_preview, SILVER)

        def calc_customer_transfer_profit():
            try:
                if (cur1.text == "EUR" or cur2.text == "EUR") and not eur_rate_used:
                    profit_preview.text = ar("احفظ سعر اليورو الأساس أولاً لحساب فرق التصريف")
                    profit_preview.color = ORANGE
                    return None
                er = eur_rate_used or 1.0
                v1 = self.to_usd(float(self.ft(amt1)), cur1.text, er)
                v2 = self.to_usd(float(self.ft(amt2)), cur2.text, er)
                x1 = float(self.ft(fee1) or 0) * (1 if d1.text == ar("عليه") else -1)
                x2 = float(self.ft(fee2) or 0) * (1 if d2.text == ar("عليه") else -1)
                fee_value = self.to_usd(x1, cur1.text, er) + self.to_usd(x2, cur2.text, er)
                value = v1 - v2 + fee_value
                profit_preview.text = ar(f"ربح التحويل التقديري: {value:+,.2f} USD")
                profit_preview.color = POS if value >= 0 else NEG
                return value
            except (TypeError, ValueError):
                profit_preview.text = ar("أدخل المبالغ لحساب الربح")
                profit_preview.color = GRAY
                return None

        for widget in (amt1, amt2, fee1, fee2):
            widget.bind(text=lambda *_: calc_customer_transfer_profit())
        for widget in (cur1, cur2, d1, d2):
            widget.bind(text=lambda *_: calc_customer_transfer_profit())

        if editing:
            amt1.text = arabic_digits(old[2])
            amt2.text = arabic_digits(old[4])
            fee1.text = arabic_digits(old[6] or 0)
            fee2.text = arabic_digits(old[8] or 0)
            note.set_raw_text(old[10] or "")
        calc_customer_transfer_profit()

        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(6))
        box.add_widget(self.label(
            ("تعديل " if editing else "") + "تحويل بين العملاء", 20, DARK, dp(36)
        ))

        from_card = self.form_card(
            "المحوّل (عليه)",
            self.form_label("العميل المحوّل"), c1,
            self.form_label("مبلغ التحويل"),
            self.form_pair_row(cur1, amt1),
            self.form_label("الأجور (اختياري) وعلى من تُحتسب"),
            self.form_pair_row(d1, fee1),
        )
        to_card = self.form_card(
            "المستفيد (له)",
            self.form_label("العميل المستفيد"), c2,
            self.form_label("مبلغ المستفيد"),
            self.form_pair_row(cur2, amt2),
            self.form_label("الأجور (اختياري) وعلى من تُحتسب"),
            self.form_pair_row(d2, fee2),
        )
        notes_card = self.form_card("ملاحظات", note)

        scroll = ScrollView(do_scroll_x=False)
        inner = GridLayout(cols=1, spacing=dp(8), padding=dp(2), size_hint_y=None)
        inner.bind(minimum_height=inner.setter("height"))
        for w in (from_card, to_card, profit_preview, notes_card):
            inner.add_widget(w)
        scroll.add_widget(inner)
        box.add_widget(scroll)

        holder = {"p": None}

        def save(btn):
            id1 = disp_to_id.get(c1.text)
            id2 = disp_to_id.get(c2.text)
            if id1 is None or id2 is None or id1 == id2:
                self.message("اختر عميلين مختلفين")
                return
            try:
                a1 = float(self.ft(amt1))
                a2 = float(self.ft(amt2))
                f1 = float(self.ft(fee1) or 0)
                f2 = float(self.ft(fee2) or 0)
                if a1 <= 0 or a2 <= 0 or f1 < 0 or f2 < 0:
                    raise ValueError
            except ValueError:
                self.message("تحقق من المبالغ")
                return
            nv = self.ft(note).strip()
            if (cur1.text == "EUR" or cur2.text == "EUR") and not eur_rate_used:
                self.message("احفظ سعر اليورو الأساس أولاً قبل تحويل مبلغ باليورو")
                return
            er = eur_rate_used or 1.0
            direction1 = dir_map.get(d1.text, "عليه")
            direction2 = dir_map.get(d2.text, "عليه")
            fee1_signed = f1 if direction1 == "عليه" else -f1
            fee2_signed = f2 if direction2 == "عليه" else -f2
            profit_value = (self.to_usd(a1, cur1.text, er)
                            - self.to_usd(a2, cur2.text, er)
                            + self.to_usd(fee1_signed, cur1.text, er)
                            + self.to_usd(fee2_signed, cur2.text, er))
            db2 = self.connect()
            values = (
                id1, id2, a1, cur1.text, a2, cur2.text,
                f1, direction1, f2, direction2, nv, profit_value, eur_rate_used,
            )
            if editing:
                db2.execute("""
                    UPDATE transfers
                    SET customer1=?, customer2=?, amount1=?, currency1=?,
                        amount2=?, currency2=?, fee1=?, fee1_direction=?,
                        fee2=?, fee2_direction=?, note=?, profit_usd=?, eur_rate_used=?
                    WHERE id=?
                """, values + (transfer_id,))
            else:
                db2.execute("""
                    INSERT INTO transfers
                        (customer1, customer2, amount1, currency1,
                         amount2, currency2, fee1, fee1_direction,
                         fee2, fee2_direction, note, profit_usd, eur_rate_used, created_at)
                    VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, values + (now_text(),))
            db2.commit()
            db2.close()
            if holder["p"]:
                holder["p"].dismiss()
            if owner_id is not None:
                self.customer_details(owner_id)
            else:
                self.transfer_list()

        footer = BoxLayout(size_hint_y=None, height=dp(52), spacing=dp(8))
        cancel_btn = self.button(
            "إلغاء", lambda x: holder["p"].dismiss() if holder["p"] else None,
            BLUE, WHITE, dp(48),
        )
        cancel_btn.size_hint_x = 0.4
        save_btn = self.button("حفظ", save, GREEN, WHITE, dp(48))
        save_btn.size_hint_x = 0.6
        footer.add_widget(cancel_btn)
        footer.add_widget(save_btn)
        box.add_widget(footer)
        holder["p"] = self.popup(box, 0.94)

    def transfer_list(self, instance=None):
        self.page("سجل التحويلات")
        self.root_box.add_widget(self.action_bar(
            ("تحويل جديد", self.transfer_form, GREEN, WHITE),
        ))
        scroll, items = self.make_scroll()
        db = self.connect()
        rows = db.execute("""
            SELECT t.id, c1.name, c2.name, t.amount1, t.currency1,
                   t.amount2, t.currency2, t.created_at
            FROM transfers t
            LEFT JOIN customers c1 ON c1.id = t.customer1
            LEFT JOIN customers c2 ON c2.id = t.customer2
            ORDER BY t.id DESC
        """).fetchall()
        db.close()
        if not rows:
            items.add_widget(self.empty_state("لا توجد تحويلات"))
        for tid, n1, n2, a1, cur1, a2, cur2, date in rows:
            items.add_widget(self.list_card(
                f"{n1 or '؟'} → {n2 or '؟'}", f"{a1:,.2f} {cur1}", DARK,
                [f"يقابله: {a2:,.2f} {cur2}", date], GRAY,
                lambda x, t=tid: self.transfer_details(t),
            ))
        self.root_box.add_widget(scroll)

    def transfer_details(self, transfer_id, owner_id=None):
        db = self.connect()
        row = db.execute("""
            SELECT c1.name, c2.name, t.amount1, t.currency1,
                   t.amount2, t.currency2, t.fee1, t.fee1_direction,
                   t.fee2, t.fee2_direction, t.note, t.created_at,
                   t.profit_usd, t.eur_rate_used
            FROM transfers t
            LEFT JOIN customers c1 ON c1.id = t.customer1
            LEFT JOIN customers c2 ON c2.id = t.customer2
            WHERE t.id=?
        """, (transfer_id,)).fetchone()
        db.close()
        if not row:
            self.message("غير موجود")
            return
        n1, n2, a1, cur1, a2, cur2, f1, d1, f2, d2, note, date, profit_usd, rate_used = row
        f1 = f1 or 0
        f2 = f2 or 0
        profit_usd = profit_usd or 0

        def remove():
            db2 = self.connect()
            db2.execute("DELETE FROM transfers WHERE id=?", (transfer_id,))
            db2.commit()
            db2.close()
            if owner_id is not None:
                self.customer_details(owner_id)
            else:
                self.transfer_list()

        rows = [
            ("المحوّل", n1 or "؟"),
            ("مبلغ التحويل", f"{a1:,.2f} {cur1}"),
            ("المستفيد", n2 or "؟"),
            ("مبلغ المستفيد", f"{a2:,.2f} {cur2}"),
        ]
        if f1:
            rows.append(("أجور المحوّل", f"{f1:,.2f} {cur1} ({d1})"))
        if f2:
            rows.append(("أجور المستفيد", f"{f2:,.2f} {cur2} ({d2})"))
        rows.append(("ربح التحويل", f"{profit_usd:+,.2f} USD",
                     POS if profit_usd >= 0 else NEG))
        if rate_used:
            rows.append(("سعر اليورو المستخدم", f"{rate_used:.6f}"))
        rows.append(("التاريخ", date))

        self.detail_popup(
            "تفاصيل التحويل", rows,
            [
                ("تعديل", lambda: self.transfer_form(
                    transfer_id=transfer_id, owner_id=owner_id), SILVER, DARK),
                ("حذف", lambda: self.confirm("حذف التحويل؟", remove), RED, WHITE),
            ],
            note=note, height=0.82,
        )

    # ========================================
    # الحوالات الداخلية
    # ========================================
    def internal_transfer_list(self, instance=None):
        self.page("الحوالات الداخلية")
        self.root_box.add_widget(self.action_bar(
            ("حوالة جديدة", self.internal_transfer_form, GREEN, WHITE),
            ("المعلّقة", self.pending_internal_transfers, BLUE, WHITE),
        ))
        scroll, items = self.make_scroll()
        db = self.connect()
        rows = db.execute("""
            SELECT i.id, c.name, i.beneficiary_name, i.sender_amount,
                   i.sender_currency, i.cash_amount, i.cash_currency,
                   i.fee, i.status, i.created_at
            FROM internal_transfers i
            JOIN customers c ON c.id = i.sender_id
            ORDER BY i.id DESC
        """).fetchall()
        db.close()
        if not rows:
            items.add_widget(self.empty_state("لا توجد حوالات"))
        for iid, name, ben, sa, sc, ca, cc, fee, status, date in rows:
            delivered = status == "delivered"
            items.add_widget(self.list_card(
                f"{name} → {ben or '؟'}", f"{sa:,.2f} {sc}", DARK,
                [f"أجور {(fee or 0):,.2f} | التسليم: {ca:,.2f} {cc}",
                 ("مسلّمة" if delivered else "معلّقة") + " | " + date],
                POS if delivered else ORANGE,
                lambda x, i=iid: self.internal_transfer_details(i),
            ))
        self.root_box.add_widget(scroll)

    def pending_internal_transfers(self, instance=None):
        self.page("الحوالات المعلّقة")
        scroll, items = self.make_scroll()
        db = self.connect()
        rows = db.execute("""
            SELECT i.id, c.name, i.beneficiary_name, i.sender_amount,
                   i.sender_currency, i.cash_amount, i.cash_currency,
                   i.fee, i.created_at
            FROM internal_transfers i
            JOIN customers c ON c.id = i.sender_id
            WHERE i.status = 'pending'
            ORDER BY i.id DESC
        """).fetchall()
        db.close()
        if not rows:
            items.add_widget(self.empty_state("لا توجد حوالات معلّقة"))
        for iid, name, ben, sa, sc, ca, cc, fee, date in rows:
            items.add_widget(self.list_card(
                f"{name} → {ben or '؟'}", f"{sa:,.2f} {sc}", DARK,
                [f"أجور {(fee or 0):,.2f} | التسليم: {ca:,.2f} {cc}", date],
                ORANGE,
                lambda x, i=iid: self.internal_transfer_details(i),
            ))
        self.root_box.add_widget(scroll)

    def internal_transfer_form(self, instance=None, transfer_id=None, owner_id=None):
        editing = transfer_id is not None
        old = None
        if editing:
            db = self.connect()
            old = db.execute("""
                SELECT sender_id, sender_amount, sender_currency,
                       cash_amount, cash_currency, fee, beneficiary_name, note, status, eur_rate_used
                FROM internal_transfers WHERE id=?
            """, (transfer_id,)).fetchone()
            db.close()
            if not old:
                self.message("غير موجودة")
                return

        customers = self.get_customers()
        if not customers:
            self.message("أضف عميلاً أولاً")
            return
        names = {cid: name for cid, name in customers}
        disp_to_id = {ar(f"{name} · {cid}"): cid for cid, name in customers}
        disp_values = [ar(f"{name} · {cid}") for cid, name in customers]

        init_id = old[0] if editing else (owner_id if owner_id in names else customers[0][0])

        sender = StyledSpinner(
            text=ar(f"{names.get(init_id, customers[0][1])} · {init_id}"), values=disp_values,
            option_cls=ArabicSpinnerOption,
            size_hint_y=None, height=dp(46), color=NAVY, **self._fk(),
        )
        beneficiary = self.input_field("الاسم الكامل")
        sender_amount = self.input_field("0.00", True)
        sender_currency = self.currency_spinner(old[2] if editing else "USD")
        cash_amount = self.input_field("0.00", True)
        cash_currency = self.currency_spinner(old[4] if editing else "USD")
        fee = self.input_field("0.00", True)
        note = self.input_field("اكتب ملاحظة (اختياري)")
        eur_rate_used = (old[9] if editing and old[9] else self.get_base_eur_rate())
        profit_preview = self.label("الربح التقديري: —", 14, POS, dp(42))
        self._set_bg(profit_preview, SILVER)

        def calc_internal_profit():
            try:
                if (sender_currency.text == "EUR" or cash_currency.text == "EUR") and not eur_rate_used:
                    profit_preview.text = ar("احفظ سعر اليورو الأساس أولاً لحساب الربح")
                    profit_preview.color = ORANGE
                    return None
                er = eur_rate_used or 1.0
                sa_v = self.to_usd(float(self.ft(sender_amount)), sender_currency.text, er)
                ca_v = self.to_usd(float(self.ft(cash_amount)), cash_currency.text, er)
                fee_v = self.to_usd(float(self.ft(fee) or 0), sender_currency.text, er)
                value = sa_v - ca_v + fee_v
                profit_preview.text = ar(f"ربح الحوالة التقديري: {value:+,.2f} USD")
                profit_preview.color = POS if value >= 0 else NEG
                return value
            except (TypeError, ValueError):
                profit_preview.text = ar("أدخل المبالغ لحساب الربح")
                profit_preview.color = GRAY
                return None

        for widget in (sender_amount, cash_amount, fee):
            widget.bind(text=lambda *_: calc_internal_profit())
        sender.bind(text=lambda *_: calc_internal_profit())
        sender_currency.bind(text=lambda *_: calc_internal_profit())
        cash_currency.bind(text=lambda *_: calc_internal_profit())

        if editing:
            sender_amount.text = arabic_digits(old[1])
            cash_amount.text = arabic_digits(old[3])
            fee.text = arabic_digits(old[5] or 0)
            beneficiary.set_raw_text(old[6] or "")
            note.set_raw_text(old[7] or "")
        calc_internal_profit()

        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(6))
        box.add_widget(self.label(
            ("تعديل " if editing else "") + "حوالة داخلية", 20, DARK, dp(36)
        ))
        box.add_widget(self.label(
            "يُخصم مبلغ التسليم من الصندوق المحلي عند تأكيد التسليم فقط",
            11, ORANGE, dp(28),
        ))

        def amount_row(currency_widget, amount_widget):
            currency_widget.size_hint_x = 0.36
            amount_widget.size_hint_x = 0.64
            return self.form_row(currency_widget, amount_widget)

        parties_card = self.form_card(
            "المرسل والمستفيد",
            self.form_label("المرسل (عميل)"), sender,
            self.form_label("اسم المستفيد"), beneficiary,
        )
        amounts_card = self.form_card(
            "المبالغ",
            self.form_label("مبلغ الحوالة المستحق على المرسل"),
            amount_row(sender_currency, sender_amount),
            self.form_label("مبلغ التسليم الفعلي للمستفيد"),
            amount_row(cash_currency, cash_amount),
            self.form_label("الأجور بعملة الحوالة (تُضاف لدين المرسل)"),
            fee,
        )
        notes_card = self.form_card("ملاحظات", note)

        scroll = ScrollView(do_scroll_x=False)
        inner = GridLayout(cols=1, spacing=dp(8), padding=dp(2), size_hint_y=None)
        inner.bind(minimum_height=inner.setter("height"))
        for w in (parties_card, amounts_card, profit_preview, notes_card):
            inner.add_widget(w)
        scroll.add_widget(inner)
        box.add_widget(scroll)

        holder = {"p": None}

        def save(btn):
            sid = disp_to_id.get(sender.text)
            ben = self.ft(beneficiary).strip()
            nv = self.ft(note).strip()
            try:
                sa = float(self.ft(sender_amount))
                ca = float(self.ft(cash_amount))
                f = float(self.ft(fee) or 0)
                if (sid is None or not ben or sa <= 0 or ca <= 0 or f < 0
                        or sender_currency.text not in CURRENCIES
                        or cash_currency.text not in CURRENCIES):
                    raise ValueError
            except ValueError:
                self.message("تحقق من البيانات")
                return
            if (sender_currency.text == "EUR" or cash_currency.text == "EUR") and not eur_rate_used:
                self.message("احفظ سعر اليورو الأساس أولاً قبل تسجيل حوالة باليورو")
                return
            er = eur_rate_used or 1.0
            profit_value = (self.to_usd(sa, sender_currency.text, er)
                            - self.to_usd(ca, cash_currency.text, er)
                            + self.to_usd(f, sender_currency.text, er))
            values = (sid, sa, sender_currency.text, ca, cash_currency.text,
                      f, ben, nv, profit_value, eur_rate_used)

            def persist_transfer():
                db2 = self.connect()
                try:
                    if editing:
                        db2.execute("""
                            UPDATE internal_transfers
                            SET sender_id=?, sender_amount=?, sender_currency=?,
                                cash_amount=?, cash_currency=?, fee=?, beneficiary_name=?, note=?,
                                profit_usd=?, eur_rate_used=?
                            WHERE id=?
                        """, values + (transfer_id,))
                    else:
                        db2.execute("""
                            INSERT INTO internal_transfers
                                (sender_id, sender_amount, sender_currency,
                                 cash_amount, cash_currency, fee, beneficiary_name,
                                 note, profit_usd, eur_rate_used, status, created_at)
                            VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'pending', ?)
                        """, values + (now_text(),))
                    db2.commit()
                finally:
                    db2.close()
                if holder["p"]:
                    holder["p"].dismiss()
                if owner_id is not None:
                    self.customer_details(owner_id)
                else:
                    self.internal_transfer_list()

            if editing and old[8] == "delivered":
                self.confirm(
                    "هذه الحوالة مسلّمة. تعديلها سيعيد احتساب أثرها على الصندوق والأرباح. هل تتابع؟",
                    persist_transfer,
                )
            else:
                persist_transfer()

        footer = BoxLayout(size_hint_y=None, height=dp(52), spacing=dp(8))
        cancel_btn = self.button(
            "إلغاء", lambda x: holder["p"].dismiss() if holder["p"] else None,
            BLUE, WHITE, dp(48),
        )
        cancel_btn.size_hint_x = 0.4
        save_btn = self.button("حفظ", save, GREEN, WHITE, dp(48))
        save_btn.size_hint_x = 0.6
        footer.add_widget(cancel_btn)
        footer.add_widget(save_btn)
        box.add_widget(footer)
        holder["p"] = self.popup(box, 0.94)

    def internal_transfer_details(self, transfer_id, owner_id=None):
        db = self.connect()
        row = db.execute("""
            SELECT c.name, i.sender_amount, i.sender_currency,
                   i.cash_amount, i.cash_currency, i.fee, i.profit_usd, i.eur_rate_used,
                   i.beneficiary_name, i.note, i.status, i.created_at, i.delivered_at
            FROM internal_transfers i
            JOIN customers c ON c.id = i.sender_id
            WHERE i.id=?
        """, (transfer_id,)).fetchone()
        db.close()
        if not row:
            self.message("غير موجودة")
            return
        name, sa, sc, ca, cc, fee, profit_usd, rate_used, ben, note, status, date, delivered_at = row
        fee = fee or 0
        profit_usd = profit_usd or 0

        def deliver():
            db2 = self.connect()
            try:
                # حالة الحوالة والخصم المحاسبي يُعتمدان معاً داخل معاملة واحدة.
                db2.execute("BEGIN IMMEDIATE")
                cur = db2.execute("""
                    UPDATE internal_transfers
                    SET status='delivered', delivered_at=?
                    WHERE id=? AND status='pending'
                """, (now_text(), transfer_id))
                if cur.rowcount != 1:
                    db2.rollback()
                    db2.close()
                    self.message("هذه الحوالة مسلّمة مسبقاً أو لم تعد معلّقة")
                    return
                db2.commit()
            except Exception:
                db2.rollback()
                db2.close()
                self.message("تعذّر تأكيد التسليم؛ لم يتم اعتماد أي تغيير")
                return
            db2.close()
            self.internal_transfer_details(transfer_id, owner_id)

        def remove():
            db2 = self.connect()
            db2.execute("DELETE FROM internal_transfers WHERE id=?", (transfer_id,))
            db2.commit()
            db2.close()
            if owner_id is not None:
                self.customer_details(owner_id)
            else:
                self.internal_transfer_list()

        rows = [
            ("المرسل", name),
            ("المستفيد", ben or "؟"),
            ("مبلغ الحوالة على المرسل", f"{sa:,.2f} {sc}"),
            ("مبلغ التسليم للمستفيد", f"{ca:,.2f} {cc}"),
            ("الأجور", f"{fee:,.2f} {sc}"),
            ("الإجمالي على المرسل", f"{sa + fee:,.2f} {sc}"),
            ("ربح الحوالة", f"{profit_usd:+,.2f} USD", POS if profit_usd >= 0 else NEG),
        ]
        if rate_used:
            rows.append(("سعر اليورو المستخدم", f"{rate_used:.6f}"))
        rows.append(("التاريخ", date))
        if delivered_at:
            rows.append(("تاريخ التسليم", delivered_at))

        delivered = status == "delivered"
        pill = ("مسلّمة", GREEN, WHITE) if delivered else ("معلّقة", ORANGE, NAVY)
        primary = None
        if status == "pending":
            primary = ("تأكيد التسليم",
                       lambda: self.confirm("تأكيد التسليم؟", deliver), GREEN, WHITE)

        delete_prompt = (
            "هذه حوالة مسلّمة. حذفها سيعيد احتساب رصيد الصندوق والأرباح. هل تتابع؟"
            if delivered else "حذف الحوالة المعلّقة؟"
        )
        self.detail_popup(
            "تفاصيل الحوالة", rows,
            [
                ("تعديل", lambda: self.internal_transfer_form(
                    transfer_id=transfer_id, owner_id=owner_id), SILVER, DARK),
                ("حذف", lambda: self.confirm(delete_prompt, remove), RED, WHITE),
            ],
            note=note, status=pill, primary=primary, height=0.92,
        )

    # ========================================
    # الحوالات الخارجية
    # ========================================
    def external_transfer_list(self, instance=None):
        self.page("الحوالات الخارجية")
        self.root_box.add_widget(self.button(
            "+ حوالة خارجية جديدة", self.external_transfer_form, GREEN, WHITE, dp(48)
        ))
        scroll, items = self.make_scroll()
        db = self.connect()
        rows = db.execute("""
            SELECT e.id, e.source_kind, cs.name, e.source_amount, e.source_currency,
                   e.destination_kind, cd.name, e.destination_amount, e.destination_currency,
                   e.profit_usd, e.created_at
            FROM external_transfers e
            LEFT JOIN customers cs ON cs.id=e.source_customer_id
            LEFT JOIN customers cd ON cd.id=e.destination_customer_id
            ORDER BY e.id DESC
        """).fetchall()
        db.close()
        if not rows:
            items.add_widget(self.empty_state("لا توجد حوالات خارجية بعد"))
        for row in rows:
            eid, sk, sn, sa, sc, dk, dn, da, dc, profit, date = row
            source = (sn or "حساب عميل") if sk == "customer" else "الصندوق المحلي"
            dest = (dn or "حساب عميل") if dk == "customer" else "الصندوق المحلي"
            items.add_widget(self.list_card(
                f"{source} → {dest}", f"{sa:,.2f} {sc}  /  {da:,.2f} {dc}",
                POS if (profit or 0) >= 0 else NEG,
                [f"الربح: {(profit or 0):+,.2f} USD", date], GOLD,
                lambda x, i=eid: self.external_transfer_details(i),
            ))
        self.root_box.add_widget(scroll)

    def external_transfer_form(self, instance=None, transfer_id=None):
        editing = transfer_id is not None
        old = None
        if editing:
            db = self.connect()
            old = db.execute("""
                SELECT source_kind, source_customer_id, source_amount, source_currency,
                       source_fee, source_fee_currency, source_fee_direction,
                       destination_kind, destination_customer_id, destination_amount,
                       destination_currency, destination_fee, destination_fee_currency,
                       destination_fee_direction, note, eur_rate_used
                FROM external_transfers WHERE id=?
            """, (transfer_id,)).fetchone()
            db.close()
            if not old:
                self.message("الحوالة غير موجودة")
                return
        customers = self.get_customers()
        if not customers:
            self.message("أضف عميلاً أولاً أو اختر الصندوق في الطرفين")
        names = {cid: name for cid, name in customers}
        display_to_id = {ar(f"{name} · {cid}"): cid for cid, name in customers}
        customer_values = [ar(f"{name} · {cid}") for cid, name in customers] or [ar("لا يوجد عملاء")]
        kind_values = [ar("الصندوق المحلي"), ar("حساب عميل")]
        direction_values = [ar("لنا"), ar("علينا")]

        def make_kind(value):
            return StyledSpinner(text=ar("الصندوق المحلي" if value == "cash" else "حساب عميل"),
                values=kind_values, option_cls=ArabicSpinnerOption,
                size_hint_y=None, height=dp(42), color=NAVY, **self._fk())
        def make_customer(cid):
            fallback_id = customers[0][0] if customers else None
            selected_id = cid if cid in names else fallback_id
            selected = (ar(f"{names[selected_id]} · {selected_id}")
                        if selected_id is not None else ar("لا يوجد عملاء"))
            return StyledSpinner(text=selected, values=customer_values,
                option_cls=ArabicSpinnerOption, size_hint_y=None, height=dp(42),
                color=NAVY, **self._fk())
        def make_fee_direction(value):
            return StyledSpinner(text=ar(value), values=direction_values,
                option_cls=ArabicSpinnerOption, size_hint_y=None, height=dp(42),
                color=NAVY, **self._fk())

        source_kind = make_kind(old[0] if editing else "customer")
        source_customer = make_customer(old[1] if editing else None)
        source_amount = self.input_field("المبلغ الأول", True)
        source_currency = self.currency_spinner(old[3] if editing else "EUR")
        source_fee = self.input_field("أجور الطرف الأول (اختياري)", True)
        source_fee_currency = self.currency_spinner(old[5] if editing else "EUR")
        source_fee_direction = make_fee_direction(old[6] if editing else "لنا")

        destination_kind = make_kind(old[7] if editing else "cash")
        destination_customer = make_customer(old[8] if editing else None)
        destination_amount = self.input_field("المبلغ الثاني", True)
        destination_currency = self.currency_spinner(old[10] if editing else "USD")
        destination_fee = self.input_field("أجور الطرف الثاني (اختياري)", True)
        destination_fee_currency = self.currency_spinner(old[12] if editing else "USD")
        destination_fee_direction = make_fee_direction(old[13] if editing else "علينا")
        note = self.input_field("ملاحظات (اختياري)")
        rate = old[15] if editing else self.get_base_eur_rate()
        preview = self.label("الربح التقديري: —", 14, POS, dp(38))
        self._set_bg(preview, SILVER)

        def selected_kind(spinner):
            return "cash" if spinner.text == ar("الصندوق المحلي") else "customer"
        def show_customer(spinner, widget):
            widget.opacity = 1 if selected_kind(spinner) == "customer" else 0
            widget.disabled = selected_kind(spinner) != "customer"
            widget.height = dp(42) if selected_kind(spinner) == "customer" else dp(1)
        source_kind.bind(text=lambda *_: show_customer(source_kind, source_customer))
        destination_kind.bind(text=lambda *_: show_customer(destination_kind, destination_customer))
        show_customer(source_kind, source_customer)
        show_customer(destination_kind, destination_customer)

        def calc_profit(*_):
            try:
                if (source_currency.text == "EUR" or destination_currency.text == "EUR"
                    or (float(self.ft(source_fee) or 0) > 0 and source_fee_currency.text == "EUR")
                    or (float(self.ft(destination_fee) or 0) > 0 and destination_fee_currency.text == "EUR")) and not rate:
                    preview.text = ar("احفظ سعر اليورو الأساس أولاً")
                    preview.color = ORANGE
                    return
                er = rate or 1.0
                src = self.to_usd(float(self.ft(source_amount)), source_currency.text, er)
                dst = self.to_usd(float(self.ft(destination_amount)), destination_currency.text, er)
                sf = float(self.ft(source_fee) or 0) * (1 if source_fee_direction.text == ar("لنا") else -1)
                df = float(self.ft(destination_fee) or 0) * (1 if destination_fee_direction.text == ar("لنا") else -1)
                sfv = self.to_usd(sf, source_fee_currency.text, er)
                dfv = self.to_usd(df, destination_fee_currency.text, er)
                value = src - dst + sfv + dfv
                preview.text = ar(f"الربح التقديري: {value:+,.2f} USD")
                preview.color = POS if value >= 0 else NEG
            except (ValueError, TypeError):
                preview.text = ar("أدخل المبلغين لحساب الربح")
                preview.color = GRAY
        for w in (source_amount, destination_amount, source_fee, destination_fee):
            w.bind(text=calc_profit)
        for w in (source_currency, destination_currency, source_fee_currency,
                  destination_fee_currency, source_fee_direction, destination_fee_direction):
            w.bind(text=calc_profit)
        if editing:
            source_amount.text = arabic_digits(old[2]); source_fee.text = arabic_digits(old[4] or 0)
            destination_amount.text = arabic_digits(old[9]); destination_fee.text = arabic_digits(old[11] or 0)
            note.set_raw_text(old[14] or "")
        calc_profit()

        def leg_card(title, kind, customer, amount, currency, fee, fee_currency, fee_direction):
            return self.form_card(title,
                self.form_label("جهة التسجيل"), kind,
                self.form_label("العميل (عند اختيار حساب عميل)"), customer,
                self.form_label("المبلغ والعملة"), self.form_pair_row(currency, amount),
                self.form_label("الأجور — لنا أو علينا"), self.form_pair_row(fee_direction, fee),
                self.form_label("عملة الأجور"), fee_currency)

        body = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(6))
        body.add_widget(self.label(("تعديل " if editing else "") + "حوالة خارجية", 20, DARK, dp(36)))
        body.add_widget(self.label("كل طرف مستقل: صندوق أو حساب عميل، وعملة مستقلة", 12, ORANGE, dp(30)))
        scroll = ScrollView(do_scroll_x=False)
        inner = GridLayout(cols=1, spacing=dp(8), size_hint_y=None)
        inner.bind(minimum_height=inner.setter("height"))
        inner.add_widget(leg_card("المبلغ الأول — مصدر الحوالة", source_kind, source_customer,
                                  source_amount, source_currency, source_fee, source_fee_currency, source_fee_direction))
        inner.add_widget(leg_card("المبلغ الثاني — وجهة الحوالة", destination_kind, destination_customer,
                                  destination_amount, destination_currency, destination_fee, destination_fee_currency, destination_fee_direction))
        inner.add_widget(preview)
        inner.add_widget(self.form_card("ملاحظات", note))
        scroll.add_widget(inner); body.add_widget(scroll)
        holder = {"p": None}
        def save(_):
            sk = selected_kind(source_kind); dk = selected_kind(destination_kind)
            sid = display_to_id.get(source_customer.text) if sk == "customer" else None
            did = display_to_id.get(destination_customer.text) if dk == "customer" else None
            try:
                sa = float(self.ft(source_amount)); da = float(self.ft(destination_amount))
                sf = float(self.ft(source_fee) or 0); df = float(self.ft(destination_fee) or 0)
                if sa <= 0 or da <= 0 or sf < 0 or df < 0:
                    raise ValueError
                if sk == "customer" and sid is None: raise ValueError
                if dk == "customer" and did is None: raise ValueError
                if source_currency.text not in CURRENCIES or destination_currency.text not in CURRENCIES: raise ValueError
                if source_fee_currency.text not in CURRENCIES or destination_fee_currency.text not in CURRENCIES: raise ValueError
            except (ValueError, TypeError):
                self.message("تحقق من المبالغ والعملات والعملاء")
                return
            if (source_currency.text == "EUR" or destination_currency.text == "EUR"
                or (sf > 0 and source_fee_currency.text == "EUR")
                or (df > 0 and destination_fee_currency.text == "EUR")) and not rate:
                self.message("احفظ سعر اليورو الأساس قبل تسجيل حوالة باليورو")
                return
            er = rate or 1.0
            sf_signed = sf if source_fee_direction.text == ar("لنا") else -sf
            df_signed = df if destination_fee_direction.text == ar("لنا") else -df
            profit_value = (self.to_usd(sa, source_currency.text, er)
                - self.to_usd(da, destination_currency.text, er)
                + self.to_usd(sf_signed, source_fee_currency.text, er)
                + self.to_usd(df_signed, destination_fee_currency.text, er))
            values = (sk, sid, sa, source_currency.text, sf, source_fee_currency.text,
                "لنا" if source_fee_direction.text == ar("لنا") else "علينا",
                dk, did, da, destination_currency.text, df, destination_fee_currency.text,
                "لنا" if destination_fee_direction.text == ar("لنا") else "علينا",
                profit_value, rate, self.ft(note).strip())
            db2 = self.connect()
            try:
                if editing:
                    db2.execute("""UPDATE external_transfers SET source_kind=?,source_customer_id=?,source_amount=?,source_currency=?,
                        source_fee=?,source_fee_currency=?,source_fee_direction=?,destination_kind=?,destination_customer_id=?,
                        destination_amount=?,destination_currency=?,destination_fee=?,destination_fee_currency=?,destination_fee_direction=?,
                        profit_usd=?,eur_rate_used=?,note=? WHERE id=?""", values + (transfer_id,))
                else:
                    db2.execute("""INSERT INTO external_transfers (source_kind,source_customer_id,source_amount,source_currency,
                        source_fee,source_fee_currency,source_fee_direction,destination_kind,destination_customer_id,
                        destination_amount,destination_currency,destination_fee,destination_fee_currency,destination_fee_direction,
                        profit_usd,eur_rate_used,note,created_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""", values + (now_text(),))
                db2.commit()
            except Exception as exc:
                db2.rollback(); self.message("تعذر حفظ الحوالة: " + str(exc)); db2.close(); return
            db2.close()
            if holder["p"]: holder["p"].dismiss()
            self.external_transfer_list()
        self.form_footer(body, holder, save)
        holder["p"] = self.popup(body, 0.96)

    def external_transfer_details(self, transfer_id):
        db = self.connect()
        row = db.execute("""SELECT e.*, cs.name, cd.name FROM external_transfers e
            LEFT JOIN customers cs ON cs.id=e.source_customer_id
            LEFT JOIN customers cd ON cd.id=e.destination_customer_id WHERE e.id=?""", (transfer_id,)).fetchone()
        db.close()
        if not row:
            self.message("الحوالة غير موجودة"); return
        (eid, sk, sid, sa, sc, sf, sfc, sfd, dk, did, da, dc, df, dfc, dfd,
         profit, rate, note, date, sn, dn) = row
        def desc(kind, name): return name if kind == "customer" else "الصندوق المحلي"
        def remove():
            db2=self.connect(); db2.execute("DELETE FROM external_transfers WHERE id=?", (transfer_id,)); db2.commit(); db2.close(); self.external_transfer_list()
        self.detail_popup("تفاصيل الحوالة الخارجية", [
            ("المصدر", desc(sk, sn)), ("المبلغ الأول", f"{sa:,.2f} {sc}"),
            ("أجور المصدر", f"{sf:,.2f} {sfc} — {sfd}"),
            ("الوجهة", desc(dk, dn)), ("المبلغ الثاني", f"{da:,.2f} {dc}"),
            ("أجور الوجهة", f"{df:,.2f} {dfc} — {dfd}"),
            ("الربح بالدولار", f"{profit:+,.2f} USD", POS if profit >= 0 else NEG),
            ("التاريخ", date)], [
            ("تعديل", lambda: self.external_transfer_form(transfer_id=transfer_id), SILVER, DARK),
            ("حذف", lambda: self.confirm("حذف الحوالة؟ ستنعكس آثارها على الأرصدة والصندوق", remove), RED, WHITE)],
            note=note, height=0.9)

    # ========================================
    # الصندوق المحلي
    # ========================================
    def local_cashbox_breakdown(self, currency, conn=None):
        owns = conn is None
        db = conn or self.connect()

        rp_in = db.execute(
            "SELECT COALESCE(SUM(amount), 0) FROM receipts_payments WHERE kind=? AND currency=?",
            (RP_RECEIPT, currency),
        ).fetchone()[0] or 0
        rp_out = db.execute(
            "SELECT COALESCE(SUM(amount), 0) FROM receipts_payments WHERE kind=? AND currency=?",
            (RP_PAYMENT, currency),
        ).fetchone()[0] or 0

        ex_in = db.execute("""SELECT COALESCE(SUM(take_amount),0) FROM exchanges
            WHERE COALESCE(exchange_type,'cash')='cash' AND take_currency=?""",(currency,)).fetchone()[0] or 0
        ex_out = db.execute("""SELECT COALESCE(SUM(give_amount),0) FROM exchanges
            WHERE COALESCE(exchange_type,'cash')='cash' AND give_currency=?""",(currency,)).fetchone()[0] or 0
        ex_fee_in = db.execute("""SELECT COALESCE(SUM(fee1),0) FROM exchanges
            WHERE COALESCE(exchange_type,'cash')='cash' AND fee1_currency=? AND fee1_direction='لنا'""",(currency,)).fetchone()[0] or 0
        ex_fee_out = db.execute("""SELECT COALESCE(SUM(fee1),0) FROM exchanges
            WHERE COALESCE(exchange_type,'cash')='cash' AND fee1_currency=? AND fee1_direction='علينا'""",(currency,)).fetchone()[0] or 0
        ex_fee_in += db.execute("""SELECT COALESCE(SUM(fee2),0) FROM exchanges
            WHERE COALESCE(exchange_type,'cash')='cash' AND fee2_currency=? AND fee2_direction='لنا'""",(currency,)).fetchone()[0] or 0
        ex_fee_out += db.execute("""SELECT COALESCE(SUM(fee2),0) FROM exchanges
            WHERE COALESCE(exchange_type,'cash')='cash' AND fee2_currency=? AND fee2_direction='علينا'""",(currency,)).fetchone()[0] or 0
        ex_in += ex_fee_in
        ex_out += ex_fee_out

        ed_in = 0
        ed_out = 0

        internal_out = db.execute("""
            SELECT COALESCE(SUM(cash_amount), 0)
            FROM internal_transfers
            WHERE status='delivered' AND cash_currency=?
        """, (currency,)).fetchone()[0] or 0

        ext_source_in = db.execute("""
            SELECT COALESCE(SUM(source_amount), 0) FROM external_transfers
            WHERE source_kind='cash' AND source_currency=?
        """, (currency,)).fetchone()[0] or 0
        ext_destination_out = db.execute("""
            SELECT COALESCE(SUM(destination_amount), 0) FROM external_transfers
            WHERE destination_kind='cash' AND destination_currency=?
        """, (currency,)).fetchone()[0] or 0
        ext_fee_in = db.execute("""
            SELECT COALESCE(SUM(source_fee), 0) FROM external_transfers
            WHERE source_kind='cash' AND source_fee_currency=? AND source_fee_direction='لنا'
        """, (currency,)).fetchone()[0] or 0
        ext_fee_out = db.execute("""
            SELECT COALESCE(SUM(source_fee), 0) FROM external_transfers
            WHERE source_kind='cash' AND source_fee_currency=? AND source_fee_direction='علينا'
        """, (currency,)).fetchone()[0] or 0
        ext_fee_in += db.execute("""
            SELECT COALESCE(SUM(destination_fee), 0) FROM external_transfers
            WHERE destination_kind='cash' AND destination_fee_currency=? AND destination_fee_direction='لنا'
        """, (currency,)).fetchone()[0] or 0
        ext_fee_out += db.execute("""
            SELECT COALESCE(SUM(destination_fee), 0) FROM external_transfers
            WHERE destination_kind='cash' AND destination_fee_currency=? AND destination_fee_direction='علينا'
        """, (currency,)).fetchone()[0] or 0

        man_rows = db.execute("""
            SELECT kind, COALESCE(SUM(amount), 0) FROM local_cashbox
            WHERE currency=? GROUP BY kind
        """, (currency,)).fetchall()
        manual = dict(man_rows)
        man_in = manual.get("in", 0) or 0
        man_out = manual.get("out", 0) or 0

        if owns:
            db.close()

        return {
            "rp_in": rp_in, "rp_out": rp_out,
            "ex_in": ex_in, "ex_out": ex_out,
            "ed_in": ed_in, "ed_out": ed_out,
            "ext_in": ext_source_in + ext_fee_in,
            "ext_out": ext_destination_out + ext_fee_out,
            "man_in": man_in, "man_out": man_out,
            "internal_out": internal_out,
        }

    def local_cashbox_totals(self, currency, conn=None):
        d = self.local_cashbox_breakdown(currency, conn)
        received = d["rp_in"] + d["ex_in"] + d["ed_in"] + d["ext_in"] + d["man_in"]
        paid = (d["rp_out"] + d["ex_out"] + d["ed_out"] + d["ext_out"]
                + d["man_out"] + d["internal_out"])
        return received, paid

    def local_cashbox_page(self, instance=None):
        self.page("الصندوق المحلي")
        scroll, items = self.make_scroll()
        items.add_widget(self.section_header("الكاش بين يديك"))
        db = self.connect()
        for cur in CURRENCIES:
            items.add_widget(self.cashbox_stat_card(
                cur, self.local_cashbox_breakdown(cur, db)
            ))
        rows = db.execute("""
            SELECT id, kind, amount, currency, source, note, created_at
            FROM local_cashbox ORDER BY id DESC
        """).fetchall()
        ext_cash_rows = db.execute("""
            SELECT id, source_kind, source_amount, source_currency, destination_kind,
                   destination_amount, destination_currency, created_at
            FROM external_transfers
            WHERE source_kind='cash' OR destination_kind='cash'
            ORDER BY id DESC
        """).fetchall()
        db.close()

        items.add_widget(self.section_header("الحوالات الخارجية المؤثرة بالصندوق"))
        if not ext_cash_rows:
            items.add_widget(self.empty_state("لا توجد حوالات خارجية أثرت على الصندوق"))
        for eid, sk, sa, sc, dk, da, dc, date in ext_cash_rows:
            cash_parts = []
            if sk == "cash": cash_parts.append(f"دخول {sa:,.2f} {sc}")
            if dk == "cash": cash_parts.append(f"خروج {da:,.2f} {dc}")
            items.add_widget(self.list_card(
                "حوالة خارجية", " | ".join(cash_parts), DARK, [date], GOLD,
                lambda x, e=eid: self.external_transfer_details(e),
            ))

        items.add_widget(self.section_header("السجل اليدوي"))
        if not rows:
            items.add_widget(self.empty_state("لا توجد حركات يدوية — أضف رأس مالك"))
        for lid, kind, amount, currency, source, note, date in rows:
            is_in = kind == "in"
            color = POS if is_in else NEG
            sign = "+" if is_in else "−"
            kind_text = "قبض يدوي" if is_in else "دفع يدوي"
            items.add_widget(self.list_card(
                source or kind_text, f"{sign}{amount:,.2f} {currency}", color,
                [kind_text + " | " + date + ((" | " + note) if note else "")], color,
                lambda x, l=lid: self.local_cashbox_details(l),
            ))
        self.root_box.add_widget(scroll)

    def local_cashbox_form(self, kind, lid=None):
        editing = lid is not None
        old = None
        if editing:
            db = self.connect()
            old = db.execute("""
                SELECT kind, amount, currency, source, note FROM local_cashbox WHERE id=?
            """, (lid,)).fetchone()
            db.close()
            if not old:
                self.message("غير موجودة")
                return
            kind = old[0]

        title = "قبض يدوي" if kind == "in" else "دفع يدوي"
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(6))
        box.add_widget(self.label(
            ("تعديل " if editing else "") + title, 20, DARK, dp(36)
        ))

        source = self.input_field("مثال: رأس مال")
        amount = self.input_field("0.00", True)
        currency = self.currency_spinner(old[2] if editing else "USD")
        note = self.input_field("اكتب ملاحظة (اختياري)")

        if editing:
            amount.text = arabic_digits(old[1])
            source.set_raw_text(old[3] or "")
            note.set_raw_text(old[4] or "")

        box.add_widget(self.form_scroll(self.form_card(
            "تفاصيل الحركة",
            self.form_label("المصدر / الجهة"), source,
            self.form_label("المبلغ"), self.form_pair_row(currency, amount),
            self.form_label("ملاحظات"), note,
        )))

        holder = {"p": None}

        def save(btn):
            try:
                v = float(self.ft(amount))
                if v <= 0:
                    raise ValueError
            except ValueError:
                self.message("أدخل مبلغاً صحيحاً")
                return
            sv = self.ft(source).strip()
            nv = self.ft(note).strip()
            db2 = self.connect()
            if editing:
                db2.execute("""
                    UPDATE local_cashbox SET amount=?, currency=?, source=?, note=?
                    WHERE id=?
                """, (v, currency.text, sv, nv, lid))
            else:
                db2.execute("""
                    INSERT INTO local_cashbox
                        (kind, amount, currency, source, note, created_at)
                    VALUES(?, ?, ?, ?, ?, ?)
                """, (kind, v, currency.text, sv, nv, now_text()))
            db2.commit()
            db2.close()
            if holder["p"]:
                holder["p"].dismiss()
            self.local_cashbox_page()

        self.form_footer(box, holder, save)
        holder["p"] = self.popup(box, 0.75)

    def local_cashbox_details(self, lid):
        db = self.connect()
        row = db.execute("""
            SELECT kind, amount, currency, source, note, created_at
            FROM local_cashbox WHERE id=?
        """, (lid,)).fetchone()
        db.close()
        if not row:
            self.message("غير موجودة")
            return
        kind, amount, currency, source, note, date = row

        def remove():
            db2 = self.connect()
            db2.execute("DELETE FROM local_cashbox WHERE id=?", (lid,))
            db2.commit()
            db2.close()
            self.local_cashbox_page()

        is_in = kind == "in"
        color = POS if is_in else NEG
        sign = "+" if is_in else "−"
        rows = [("النوع", "قبض" if is_in else "دفع", color)]
        if source:
            rows.append(("المصدر / الجهة", source))
        rows.append(("المبلغ", f"{sign}{amount:,.2f} {currency}", color))
        rows.append(("التاريخ", date))
        self.detail_popup(
            "قبض يدوي" if is_in else "دفع يدوي", rows,
            [
                ("تعديل", lambda: self.local_cashbox_form(kind, lid), SILVER, DARK),
                ("حذف", lambda: self.confirm("حذف الحركة؟", remove), RED, WHITE),
            ],
            note=note, height=0.62,
        )

    # ========================================
    # الصندوق الأساس (جديد — يعرض الإجمالي مباشرة)
    # ========================================
    def base_cashbox(self, instance=None):
        self.page("الصندوق الأساس")
        db = self.connect()
        rate = self.get_base_eur_rate(db)
        customers = db.execute("SELECT id, name FROM customers").fetchall()
        local_usd = 0.0
        customers_usd = 0.0
        for cur in CURRENCIES:
            rec, paid = self.local_cashbox_totals(cur, db)
            customer_total = sum(self.balance(cid, cur, db) for cid, _ in customers)
            if cur == "EUR" and rate is None:
                continue
            factor = 1.0 if cur == "USD" else rate
            local_usd += (rec - paid) * factor
            customers_usd += customer_total * factor
        db.close()

        scroll, items = self.make_scroll()
        items.add_widget(self.section_header("القيمة الإجمالية بالدولار الأمريكي"))
        if rate is None:
            items.add_widget(self.txt(
                "تنبيه: لم يُسجّل سعر اليورو الأساس بعد. أدخل السعر واحفظه أولاً.",
                13, NEG, "center", dp(54),
            ))
        else:
            total = local_usd + customers_usd
            items.add_widget(self.stat_card(
                "الإجمالي", f"{total:+,.2f} USD", POS if total >= 0 else NEG, [
                    self.info_row("أرصدة العملاء", f"{customers_usd:+,.2f} USD"),
                    self.info_row("الصندوق المحلي", f"{local_usd:+,.2f} USD"),
                    self.info_row("سعر الأساس المحفوظ", f"1 EUR = {rate:.6f} USD"),
                ]))

        rate_input = self.input_field("1.10", True)
        if rate is not None:
            rate_input.text = arabic_digits(rate)

        def save_rate(btn):
            try:
                value = float(self.ft(rate_input).replace(",", "."))
                if value <= 0:
                    raise ValueError
            except (TypeError, ValueError):
                self.message("أدخل سعر يورو صحيحاً أكبر من صفر")
                return
            db2 = self.connect()
            db2.execute("INSERT OR REPLACE INTO app_settings(key, value) VALUES('base_eur_usd', ?)", (str(value),))
            db2.commit()
            db2.close()
            self.base_cashbox()
            self.message("تم حفظ سعر اليورو الأساس")

        items.add_widget(self.form_card(
            "سعر اليورو الأساس",
            self.form_label("1 EUR = ? USD — مستقل عن تقويم العملات"),
            rate_input,
            self.button("حفظ سعر اليورو الأساس", save_rate, GREEN, WHITE, dp(48)),
        ))
        self.root_box.add_widget(scroll)
        self.root_box.add_widget(self.action_bar(
            ("فحص البيانات", self.debug_data, SILVER, DARK),
            ("تقويم العملات", self.valuation_page, BLUE, WHITE),
        ))

    # ========================================
    # فحص البيانات
    # ========================================
    def debug_data(self, instance=None):
        self.page("فحص البيانات")
        self.root_box.add_widget(self.txt(
            "كل سند كما هو محفوظ في قاعدة البيانات", 12, MUTED, "center", dp(28)
        ))

        scroll, items = self.make_scroll()
        db = self.connect()

        items.add_widget(self.section_header("السندات المسجلة"))
        rows = db.execute("""
            SELECT rp.id, c.name, rp.kind, rp.amount, rp.currency
            FROM receipts_payments rp
            LEFT JOIN customers c ON c.id = rp.customer_id
            ORDER BY rp.id DESC
        """).fetchall()
        if rows:
            items.add_widget(self.info_card(*[
                self.info_row(f"#{rid} {name or '؟'}",
                              f"{kind} — {amount:,.2f} {currency}", None, 12, dp(28))
                for rid, name, kind, amount, currency in rows
            ]))
        else:
            items.add_widget(self.empty_state("لا توجد سندات"))

        items.add_widget(self.section_header("أرصدة العملاء الفعلية"))
        customers = db.execute("SELECT id, name FROM customers").fetchall()
        bal_rows = []
        for cid, name in customers:
            parts = []
            for c in CURRENCIES:
                bal = self.balance(cid, c, db)
                if abs(bal) > 0.0001:
                    parts.append(f"{bal:+,.2f} {c}")
            if parts:
                bal_rows.append(self.info_row(name, " | ".join(parts), None, 13))
        if bal_rows:
            items.add_widget(self.info_card(*bal_rows))
        else:
            items.add_widget(self.empty_state("لا توجد أرصدة"))

        items.add_widget(self.section_header("الصندوق المحلي"))
        for c in CURRENCIES:
            items.add_widget(self.cashbox_stat_card(
                c, self.local_cashbox_breakdown(c, db)
            ))

        db.close()
        self.root_box.add_widget(scroll)

    # ========================================
    # تقويم العملات
    # ========================================
    def valuation_page(self, instance=None):
        self.page("تقويم العملات")
        self.root_box.add_widget(self.txt(
            "حساب شكلي — لا يغيّر الأرصدة", 13, MUTED, "center", dp(30)
        ))

        eur = self.input_field("1.10", True)
        eur.text = "1.10"
        note = self.input_field("اكتب ملاحظة (اختياري)")
        self.root_box.add_widget(self.form_card(
            "إعدادات التقويم",
            self.form_label("سعر اليورو (1 EUR = ? USD)"), eur,
            self.form_label("ملاحظة"), note,
        ))

        def calculate(btn):
            try:
                er = float(self.ft(eur))
                if er <= 0:
                    raise ValueError
            except ValueError:
                self.message("أدخل سعراً صحيحاً")
                return

            db = self.connect()
            customers = db.execute("SELECT id, name FROM customers ORDER BY name").fetchall()
            records = []

            def to_usd(amt, cur):
                if cur == "USD":
                    return amt
                return amt * er

            local_usd = 0
            for c in CURRENCIES:
                rec, paid = self.local_cashbox_totals(c, db)
                local_usd += to_usd(rec - paid, c)
            records.append(("local", None, "الصندوق المحلي", local_usd))

            cust_usd = 0
            for c in CURRENCIES:
                total = sum(self.balance(cid, c, db) for cid, _ in customers)
                cust_usd += to_usd(total, c)
            records.append(("customers", None, "ديون العملاء", cust_usd))

            base_usd = local_usd + cust_usd
            records.append(("base", None, "الصندوق الأساس", base_usd))

            for cid, name in customers:
                amt_usd = 0
                for c in CURRENCIES:
                    amt_usd += to_usd(self.balance(cid, c, db), c)
                records.append(("customer", cid, name, amt_usd))

            nv = self.ft(note).strip()
            cur = db.cursor()
            cur.execute("""
                INSERT INTO valuation_runs (eur_usd, syp_per_usd, created_at, note)
                VALUES(?, ?, ?, ?)
            """, (er, 1, now_text(), nv))
            run_id = cur.lastrowid
            cur.executemany("""
                INSERT INTO valuation_details
                    (run_id, entity_type, entity_id, entity_name, amount_usd)
                VALUES(?, ?, ?, ?, ?)
            """, [(run_id, *r) for r in records])
            db.commit()
            db.close()

            self.page("نتيجة التقويم")
            self.root_box.add_widget(self.txt(
                f"1 EUR = {er:.4f} USD", 13, MUTED, "center", dp(28),
            ))
            sc, it = self.make_scroll()
            self.fill_valuation(it, records)
            self.root_box.add_widget(sc)
            self.root_box.add_widget(self.action_bar(
                ("السجل", self.valuation_history, SILVER, DARK),
                ("تقويم جديد", self.valuation_page, BLUE, WHITE),
            ))

        self.root_box.add_widget(self.action_bar(
            ("السجل", self.valuation_history, SILVER, DARK),
            ("احتساب وحفظ", calculate, GREEN, WHITE),
        ))

    def valuation_history(self, instance=None):
        self.page("سجل التقويم")
        db = self.connect()
        rows = db.execute("""
            SELECT id, eur_usd, created_at, note
            FROM valuation_runs ORDER BY id DESC
        """).fetchall()
        db.close()

        scroll, items = self.make_scroll()
        if not rows:
            items.add_widget(self.empty_state("لا توجد عمليات"))
        for rid, er, date, note in rows:
            items.add_widget(self.list_card(
                f"تقويم #{rid}", None, None,
                [date, f"1 EUR = {er:.4f} USD" + ((" | " + note) if note else "")],
                GRAY, lambda x, r=rid: self.valuation_run_details(r),
            ))
        self.root_box.add_widget(scroll)

    def valuation_run_details(self, run_id):
        db = self.connect()
        run = db.execute("""
            SELECT eur_usd, created_at, note
            FROM valuation_runs WHERE id=?
        """, (run_id,)).fetchone()
        rows = db.execute("""
            SELECT entity_type, entity_id, entity_name, amount_usd
            FROM valuation_details WHERE run_id=? ORDER BY id
        """, (run_id,)).fetchall()
        db.close()
        if not run:
            self.message("غير موجود")
            return
        er, date, note = run
        self.page("تفاصيل التقويم")
        head_rows = [
            self.info_row("التاريخ", date),
            self.info_row("سعر اليورو", f"1 EUR = {er:.4f} USD"),
        ]
        if note:
            head_rows.append(self.info_row("ملاحظة", note))
        self.root_box.add_widget(self.info_card(*head_rows))
        sc, it = self.make_scroll()
        self.fill_valuation(it, rows)
        self.root_box.add_widget(sc)

    # ========================================
    # التقارير
    # ========================================
    def reports(self, instance=None):
        self.page("التقارير")
        scroll, items = self.make_scroll()
        db = self.connect()
        customers = db.execute("SELECT id, name FROM customers ORDER BY name").fetchall()

        items.add_widget(self.section_header("الملخص العام"))
        for cur in CURRENCIES:
            cust_total = sum(self.balance(cid, cur, db) for cid, _ in customers)
            rec, paid = self.local_cashbox_totals(cur, db)
            cash = rec - paid
            base = cust_total + cash
            items.add_widget(self.stat_card(
                f"الأساس {cur}", f"{base:+,.2f}", POS if base >= 0 else NEG, [
                    self.info_row("أرصدة العملاء", f"{cust_total:+,.2f}"),
                    self.info_row("الصندوق المحلي", f"{cash:+,.2f}"),
                ]))

        total_profit = db.execute(
            "SELECT COALESCE(SUM(profit_usd), 0) FROM exchanges"
        ).fetchone()[0] or 0
        count_ex = db.execute("SELECT COUNT(*) FROM exchanges").fetchone()[0]
        # لا نعرض ربح الحوالة المعلقة كربح محقق قبل تأكيد التسليم.
        internal_profit = db.execute(
            "SELECT COALESCE(SUM(profit_usd), 0) FROM internal_transfers WHERE status='delivered'"
        ).fetchone()[0] or 0
        internal_count = db.execute(
            "SELECT COUNT(*) FROM internal_transfers WHERE status='delivered'"
        ).fetchone()[0]
        pending_internal_profit = db.execute(
            "SELECT COALESCE(SUM(profit_usd), 0) FROM internal_transfers WHERE status='pending'"
        ).fetchone()[0] or 0
        pending_internal_count = db.execute(
            "SELECT COUNT(*) FROM internal_transfers WHERE status='pending'"
        ).fetchone()[0]
        customer_transfer_profit = db.execute(
            "SELECT COALESCE(SUM(profit_usd), 0) FROM transfers"
        ).fetchone()[0] or 0
        customer_transfer_count = db.execute("SELECT COUNT(*) FROM transfers").fetchone()[0]
        external_profit = db.execute(
            "SELECT COALESCE(SUM(profit_usd), 0) FROM external_transfers"
        ).fetchone()[0] or 0
        external_count = db.execute("SELECT COUNT(*) FROM external_transfers").fetchone()[0]
        all_profit = total_profit + internal_profit + customer_transfer_profit + external_profit
        db.close()

        items.add_widget(self.section_header("الأرباح"))
        items.add_widget(self.stat_card(
            "إجمالي الأرباح", f"{all_profit:+,.2f} USD",
            POS if all_profit >= 0 else NEG, [
                self.info_row("ربح الصرافة",
                              f"{total_profit:+,.2f} USD ({count_ex})",
                              POS if total_profit >= 0 else NEG),
                self.info_row("ربح الحوالات الداخلية المسلّمة",
                              f"{internal_profit:+,.2f} USD ({internal_count})",
                              POS if internal_profit >= 0 else NEG),
                self.info_row("ربح متوقع للحوالات المعلّقة",
                              f"{pending_internal_profit:+,.2f} USD ({pending_internal_count})",
                              POS if pending_internal_profit >= 0 else NEG),
                self.info_row("ربح التحويل بين العملاء",
                              f"{customer_transfer_profit:+,.2f} USD ({customer_transfer_count})",
                              POS if customer_transfer_profit >= 0 else NEG),
                self.info_row("ربح الحوالات الخارجية",
                              f"{external_profit:+,.2f} USD ({external_count})",
                              POS if external_profit >= 0 else NEG),
            ]))
        self.root_box.add_widget(scroll)

    # ========================================
    # النسخ الاحتياطي
    # ========================================
    def backup_database(self, instance=None):
        source = None
        target = None
        try:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            dest = os.path.join(self.backup_dir, f"boodes_{stamp}.db")
            source = sqlite3.connect(self.db_path)
            target = sqlite3.connect(dest)
            source.backup(target)
            target.close(); target = None
            source.close(); source = None
            self.message("تم النسخ الاحتياطي بنجاح:\n" + dest)
        except Exception as e:
            self.message("فشل النسخ الاحتياطي:\n" + str(e))
        finally:
            if target:
                target.close()
            if source:
                source.close()

    def restore_page(self, instance=None):
        self.page("استعادة نسخة")
        warn = self.label("سيتم استبدال البيانات الحالية", 14, WHITE, dp(40))
        self._set_bg(warn, RED)
        self.root_box.add_widget(warn)
        scroll, items = self.make_scroll()
        try:
            files = sorted(
                [f for f in os.listdir(self.backup_dir) if f.endswith(".db")],
                reverse=True,
            )
        except Exception:
            files = []

        for f in files[:30]:
            path = os.path.join(self.backup_dir, f)
            try:
                when = datetime.strptime(
                    f[:-3][-15:], "%Y%m%d_%H%M%S"
                ).strftime("%Y-%m-%d  %H:%M")
            except ValueError:
                when = f
            title = ("نسخة أمان قبل الاستعادة" if f.startswith("before_restore")
                     else "نسخة احتياطية")
            items.add_widget(self.list_card(
                title, None, None, [when, f], GOLD,
                lambda x, p=path: self.confirm_restore(p),
            ))

        if not files:
            items.add_widget(self.empty_state("لا توجد نسخ"))
        self.root_box.add_widget(scroll)

    def confirm_restore(self, path):
        def do():
            staged_path = self.db_path + ".restore_tmp"
            try:
                if not os.path.isfile(path):
                    raise ValueError("ملف النسخة غير موجود")

                # سلامة SQLite وحدها لا تكفي؛ يجب أن تكون قاعدة Boodes.
                test = sqlite3.connect(path)
                try:
                    check = test.execute("PRAGMA integrity_check").fetchone()
                    if not check or check[0] != "ok":
                        raise ValueError("ملف النسخة تالف")
                    tables = {r[0] for r in test.execute(
                        "SELECT name FROM sqlite_master WHERE type='table'")}
                    required = {"customers", "receipts_payments", "transfers",
                                "internal_transfers", "exchanges", "local_cashbox",
                                "app_settings"}
                    missing = required - tables
                    if missing:
                        raise ValueError("هذه ليست نسخة Boodes مكتملة؛ الجداول الناقصة: "
                                         + ", ".join(sorted(missing)))
                finally:
                    test.close()

                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                safety_path = os.path.join(self.backup_dir, f"before_restore_{stamp}.db")
                live_db = sqlite3.connect(self.db_path)
                safety_db = sqlite3.connect(safety_path)
                try:
                    live_db.backup(safety_db)
                finally:
                    safety_db.close()
                    live_db.close()

                # النسخ إلى ملف مؤقت في المجلد نفسه ثم فحصه قبل الاستبدال الذري.
                shutil.copy2(path, staged_path)
                staged = sqlite3.connect(staged_path)
                try:
                    check = staged.execute("PRAGMA integrity_check").fetchone()
                    if not check or check[0] != "ok":
                        raise ValueError("تعذر التحقق من النسخة المرحلية")
                finally:
                    staged.close()
                os.replace(staged_path, self.db_path)

                self.init_database()
                db = self.connect()
                row = db.execute(
                    "SELECT value FROM app_settings WHERE key='dark_mode'"
                ).fetchone()
                db.close()
                self.dark_mode = bool(row and row[0] == "1")
                self.apply_theme(self.dark_mode)
                self._set_bg(self.root_box, LIGHT)
                self.home()
                self.message("تمت الاستعادة بنجاح، وحُفظت نسخة أمان للبيانات السابقة")
            except Exception as e:
                try:
                    if os.path.exists(staged_path):
                        os.remove(staged_path)
                except Exception:
                    pass
                self.message("فشلت الاستعادة: " + str(e))

        self.confirm("استبدال كل البيانات؟", do)

    # ========================================
    # تصدير Excel
    # ========================================
    def export_excel(self, instance=None):
        if not OPENPYXL_AVAILABLE:
            self.message("openpyxl غير مثبتة")
            return
        try:
            wb = Workbook()
            hfill = PatternFill("solid", fgColor="0E1A30")
            hfont = Font(bold=True, color="FFFFFF", size=12)
            thin = Border(
                left=Side(style="thin"), right=Side(style="thin"),
                top=Side(style="thin"), bottom=Side(style="thin"),
            )

            def sh(ws, cols):
                for c in range(1, cols + 1):
                    cell = ws.cell(1, c)
                    cell.fill = hfill
                    cell.font = hfont
                    cell.alignment = Alignment(horizontal="center")
                    cell.border = thin

            db = self.connect()

            ws = wb.active
            ws.title = "العملاء"
            ws.append(["الرقم", "الاسم", "الهاتف", "USD", "EUR"])
            sh(ws, 5)
            for cid, name, phone in db.execute(
                "SELECT id, name, phone FROM customers ORDER BY name"
            ).fetchall():
                ws.append([
                    cid, name, phone or "",
                    round(self.balance(cid, "USD", db), 2),
                    round(self.balance(cid, "EUR", db), 2),
                ])

            ws2 = wb.create_sheet("السندات")
            ws2.append(["الرقم", "العميل", "النوع", "المبلغ", "العملة", "البيان", "التاريخ"])
            sh(ws2, 7)
            for r in db.execute("""
                SELECT rp.id, c.name, rp.kind, rp.amount, rp.currency,
                       rp.note, rp.created_at
                FROM receipts_payments rp
                LEFT JOIN customers c ON c.id = rp.customer_id
                ORDER BY rp.id DESC
            """).fetchall():
                ws2.append(list(r))

            ws3 = wb.create_sheet("الصرافة")
            ws3.append([
                "الرقم", "النوع", "العميل الأول", "العميل الثاني", "أخذنا", "عملة",
                "أعطينا", "عملة", "أجور أولى", "عملة", "نوعها", "أجور ثانية", "عملة", "نوعها",
                "الربح USD", "ملاحظات", "التاريخ", "سعر الأساس EUR/USD", "سعر العملية المحسوب",
            ])
            sh(ws3, 19)
            for r in db.execute("""
                SELECT e.id, e.exchange_type, e.customer_name, c2.name, e.take_amount, e.take_currency,
                       e.give_amount, e.give_currency, e.fee1, e.fee1_currency, e.fee1_direction,
                       e.fee2, e.fee2_currency, e.fee2_direction, e.profit_usd, e.note, e.created_at,
                       e.rate_market, e.rate_used
                FROM exchanges e LEFT JOIN customers c2 ON c2.id=e.customer2_id ORDER BY e.id DESC
            """).fetchall():
                ws3.append(list(r))

            ws4 = wb.create_sheet("التحويلات")
            ws4.append([
                "الرقم", "المحوّل", "المستفيد", "مبلغ المحوّل", "عملة",
                "مبلغ المستفيد", "عملة", "الأجور الأولى", "اتجاهها", "الأجور الثانية", "اتجاهها",
                "الربح USD", "سعر الأساس EUR/USD", "التاريخ",
            ])
            sh(ws4, 14)
            for r in db.execute("""
                SELECT t.id, c1.name, c2.name, t.amount1, t.currency1,
                       t.amount2, t.currency2, t.fee1, t.fee1_direction, t.fee2,
                       t.fee2_direction, t.profit_usd, t.eur_rate_used, t.created_at
                FROM transfers t
                LEFT JOIN customers c1 ON c1.id = t.customer1
                LEFT JOIN customers c2 ON c2.id = t.customer2
                ORDER BY t.id DESC
            """).fetchall():
                ws4.append(list(r))

            ws5 = wb.create_sheet("الحوالات")
            ws5.append([
                "الرقم", "المرسل", "المستفيد", "المبلغ", "العملة",
                "الأجور", "الحالة", "التاريخ", "مبلغ التسليم", "عملة التسليم",
                "الربح USD", "سعر الأساس EUR/USD", "تاريخ التسليم", "ملاحظات",
            ])
            sh(ws5, 14)
            for r in db.execute("""
                SELECT i.id, c.name, i.beneficiary_name, i.sender_amount,
                       i.sender_currency, i.fee, i.status, i.created_at,
                       i.cash_amount, i.cash_currency, i.profit_usd, i.eur_rate_used,
                       i.delivered_at, i.note
                FROM internal_transfers i
                JOIN customers c ON c.id = i.sender_id
                ORDER BY i.id DESC
            """).fetchall():
                ws5.append(list(r))

            ws6 = wb.create_sheet("الصندوق المحلي - يدوي")
            ws6.append(["الرقم", "النوع", "المبلغ", "العملة", "المصدر", "ملاحظات", "التاريخ"])
            sh(ws6, 7)
            for r in db.execute(
                "SELECT id, kind, amount, currency, source, note, created_at FROM local_cashbox ORDER BY id DESC"
            ).fetchall():
                k = "قبض" if r[1] == "in" else "دفع"
                ws6.append([r[0], k, r[2], r[3], r[4] or "", r[5] or "", r[6]])

            ws7 = wb.create_sheet("الصندوق الأساس")
            ws7.append(["العملة", "أرصدة العملاء", "الصندوق المحلي", "الإجمالي"])
            sh(ws7, 4)
            customers_all = db.execute("SELECT id, name FROM customers").fetchall()
            for cur in CURRENCIES:
                cd = sum(self.balance(cid, cur, db) for cid, _ in customers_all)
                rec, paid = self.local_cashbox_totals(cur, db)
                cash = rec - paid
                ws7.append([cur, round(cd, 2), round(cash, 2),
                            round(cd + cash, 2)])

            ws8 = wb.create_sheet("الحوالات الخارجية")
            ws8.append(["الرقم", "نوع المصدر", "عميل المصدر", "المبلغ الأول", "عملة الأول",
                        "أجور المصدر", "عملة الأجور", "نوع الأجور",
                        "نوع الوجهة", "عميل الوجهة", "المبلغ الثاني", "عملة الثاني",
                        "أجور الوجهة", "عملة الأجور", "نوع الأجور",
                        "ربح USD", "ملاحظات", "التاريخ"])
            sh(ws8, 18)
            for r in db.execute("""
                SELECT e.id, e.source_kind, cs.name, e.source_amount, e.source_currency,
                       e.source_fee, e.source_fee_currency, e.source_fee_direction,
                       e.destination_kind, cd.name, e.destination_amount, e.destination_currency,
                       e.destination_fee, e.destination_fee_currency, e.destination_fee_direction,
                       e.profit_usd, e.note, e.created_at
                FROM external_transfers e
                LEFT JOIN customers cs ON cs.id=e.source_customer_id
                LEFT JOIN customers cd ON cd.id=e.destination_customer_id
                ORDER BY e.id DESC
            """).fetchall():
                ws8.append(list(r))

            db.close()
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            path = os.path.join(self.export_dir, f"boodes_{stamp}.xlsx")
            wb.save(path)
            self.message("تم التصدير:\n" + path)
        except Exception as e:
            self.message("فشل التصدير:\n" + str(e))


if __name__ == "__main__":
    BoodesApp().run()