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

LIGHT_THEME = {
    "NAVY": (0.10, 0.16, 0.11, 1), "BLUE": (0.20, 0.29, 0.20, 1),
    "SILVER": (0.91, 0.88, 0.78, 1), "LIGHT": (0.97, 0.95, 0.88, 1),
    "WHITE": (1, 0.99, 0.94, 1), "DARK": (0.16, 0.18, 0.13, 1),
    "GREEN": (0.18, 0.39, 0.25, 1), "RED": (0.66, 0.22, 0.18, 1),
    "GRAY": (0.43, 0.45, 0.38, 1), "ORANGE": (0.72, 0.54, 0.20, 1),
    "GOLD": (0.72, 0.56, 0.24, 1),
}
DARK_THEME = {
    "NAVY": (0.06, 0.10, 0.07, 1), "BLUE": (0.12, 0.20, 0.14, 1),
    "SILVER": (0.20, 0.24, 0.18, 1), "LIGHT": (0.09, 0.12, 0.09, 1),
    "WHITE": (0.94, 0.91, 0.81, 1), "DARK": (0.93, 0.90, 0.80, 1),
    "GREEN": (0.22, 0.48, 0.30, 1), "RED": (0.70, 0.28, 0.23, 1),
    "GRAY": (0.68, 0.67, 0.57, 1), "ORANGE": (0.82, 0.64, 0.29, 1),
    "GOLD": (0.72, 0.56, 0.24, 1),
}

CURRENCIES = ["USD", "EUR"]

RP_RECEIPT = "قبض"
RP_PAYMENT = "دفع"
RP_OPEN_DEBIT = "رصيد افتتاحي (لنا)"
RP_OPEN_CREDIT = "رصيد افتتاحي (علينا)"

BACKUP_DIR_DEFAULT = "/storage/emulated/0/Download/AccountingBackups"
EXPORT_DIR_DEFAULT = "/storage/emulated/0/Download"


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


def ar(value):
    text = str(value)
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
        Window.softinput_mode = "below_target"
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
        lbl = Label(
            text=ar(text), font_size=sp(size), color=color,
            size_hint_y=None, height=height,
            halign="center", valign="middle", **self._fk(),
        )
        lbl.bind(size=lambda obj, v: setattr(obj, "text_size", v))
        return lbl

    def button(self, text, callback, color=SILVER, text_color=NAVY, height=dp(56)):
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
            input_filter="float" if number else None,
            font_size=sp(17), size_hint_y=None, height=dp(50),
            foreground_color=NAVY, background_normal="", background_active="",
            background_color=WHITE, cursor_color=NAVY, hint_text_color=GRAY,
            padding=[dp(12), dp(12)], halign="right", **self._fk(),
        )
        if number or not ARABIC_FONT:
            return TextInput(**common)
        return ArabicTextInput(**common)

    @staticmethod
    def ft(field):
        return getattr(field, "raw_text", field.text)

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
        box.add_widget(self.label(text, 17, NAVY, dp(80)))
        p = self.popup(box, 0.36)
        box.add_widget(self.button("حسناً", lambda x: p.dismiss(), NAVY, WHITE, dp(48)))

    def confirm(self, text, yes_cb):
        box = BoxLayout(orientation="vertical", padding=dp(14), spacing=dp(10))
        box.add_widget(self.label(text, 17, RED, dp(80)))
        p = self.popup(box, 0.38)
        row = BoxLayout(spacing=dp(8), size_hint_y=None, height=dp(50))
        row.add_widget(self.button("نعم", lambda x: (p.dismiss(), yes_cb()),
                                    RED, WHITE, dp(48)))
        row.add_widget(self.button("إلغاء", lambda x: p.dismiss(), height=dp(48)))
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
        card.add_widget(self.form_label(title, 15, GREEN, dp(28)))
        for w in widgets:
            card.add_widget(w)
        return card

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
        self.root_box.add_widget(
            self.button("إضافة عميل", self.add_customer, GREEN, WHITE, dp(52))
        )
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
                items.add_widget(self.label("لا يوجد عملاء", 16))
            for cid, name, phone in rows:
                caption = name + (" - " + phone if phone else "")
                items.add_widget(self.button(
                    caption,
                    lambda x, id=cid: self.customer_details(id),
                    WHITE, NAVY, dp(56),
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
            "SELECT COUNT(*) FROM exchanges WHERE customer_id=?", (cid,)
        ).fetchone()[0]
        balances = {c: self.balance(cid, c, db) for c in CURRENCIES}
        db.close()

        if n_rp or n_tr or n_it or n_ex:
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
            SELECT id, customer_name, give_currency, give_amount,
                   take_currency, take_amount, profit_usd, created_at
            FROM exchanges WHERE customer_id=? ORDER BY id DESC
        """, (cid,)).fetchall()
        all_names = dict(db.execute("SELECT id, name FROM customers").fetchall())
        db.close()

        self.root_box.add_widget(self.label(customer[0], 22, NAVY))
        if customer[1]:
            self.root_box.add_widget(self.label("الهاتف: " + customer[1], 14))
        self.root_box.add_widget(self.button(
            "تعديل البيانات",
            lambda x: self.add_customer(customer_id=cid),
            height=dp(46),
        ))

        self.root_box.add_widget(self.label("الأرصدة", 17, NAVY, dp(34)))
        for cur in CURRENCIES:
            amt = balances[cur]
            color = GREEN if amt >= 0 else RED
            self.root_box.add_widget(self.button(
                f"{cur} : {amt:+,.2f}",
                lambda x, c=cur: self.currency_details(cid, c),
                color if amt < 0 else SILVER,
                WHITE if amt < 0 else NAVY,
                dp(44),
            ))

        self.root_box.add_widget(self.label("السندات", 16, NAVY, dp(30)))
        s1, i1 = self.make_scroll()
        for tid, kind, amount, currency, note, date in rp_rows:
            text = f"{kind} | {amount:,.2f} {currency}\n{date}"
            if note:
                text += "\n" + note
            i1.add_widget(self.button(
                text, lambda x, t=tid: self.rp_details(t, cid),
                WHITE, DARK, dp(70),
            ))
        if not rp_rows:
            i1.add_widget(self.label("لا توجد سندات", 13))
        self.root_box.add_widget(s1)

        if tr_rows:
            self.root_box.add_widget(self.label("التحويلات", 16, NAVY, dp(30)))
            s2, i2 = self.make_scroll()
            for tid, c1, c2, a1, cur1, a2, cur2, date in tr_rows:
                text = (f"{all_names.get(c1, '؟')} → {all_names.get(c2, '؟')}\n"
                        f"{a1:,.2f} {cur1} ↔ {a2:,.2f} {cur2}\n{date}")
                i2.add_widget(self.button(
                    text, lambda x, t=tid: self.transfer_details(t, cid),
                    SILVER, NAVY, dp(80),
                ))
            self.root_box.add_widget(s2)

        if it_rows:
            self.root_box.add_widget(self.label("حوالات داخلية", 16, NAVY, dp(30)))
            s3, i3 = self.make_scroll()
            for tid, sa, sc, ca, cc, fee, ben, status, date in it_rows:
                state = "مسلّمة" if status == "delivered" else "معلّقة"
                text = (f"إلى: {ben or '؟'}\n"
                        f"{sa:,.2f} {sc} + أجور {fee:,.2f} | التسليم {ca:,.2f} {cc}\n"
                        f"{state} | {date}")
                i3.add_widget(self.button(
                    text, lambda x, t=tid: self.internal_transfer_details(t, cid),
                    WHITE, NAVY, dp(86),
                ))
            self.root_box.add_widget(s3)

        if ex_rows:
            self.root_box.add_widget(self.label("صرافة", 16, NAVY, dp(30)))
            s4, i4 = self.make_scroll()
            for eid, name, gc, ga, tc, ta, pr, date in ex_rows:
                text = (f"أعطيناه {ga:,.2f} {gc} | أخذنا {ta:,.2f} {tc}\n"
                        f"ربح {pr:+,.2f} USD | {date}")
                i4.add_widget(self.button(
                    text, lambda x, e=eid: self.exchange_details(e, cid),
                    SILVER, NAVY, dp(74),
                ))
            self.root_box.add_widget(s4)

        actions = GridLayout(cols=2, spacing=dp(6), size_hint_y=None, height=dp(52))
        actions.add_widget(self.button(
            "قبض", lambda x: self.rp_form(cid, RP_RECEIPT), SILVER, NAVY, dp(48)
        ))
        actions.add_widget(self.button(
            "دفع", lambda x: self.rp_form(cid, RP_PAYMENT), SILVER, NAVY, dp(48)
        ))
        self.root_box.add_widget(actions)

        self.root_box.add_widget(self.button(
            "حذف العميل", lambda x: self.delete_customer(cid), RED, WHITE, dp(48)
        ))

    def currency_details(self, cid, currency):
        self.page(f"كشف {currency}")
        db = self.connect()
        cust = db.execute("SELECT name FROM customers WHERE id=?", (cid,)).fetchone()
        rows = db.execute("""
            SELECT kind, amount, note, created_at FROM receipts_payments
            WHERE customer_id=? AND currency=? ORDER BY id DESC
        """, (cid, currency)).fetchall()
        bal = self.balance(cid, currency, db)
        db.close()

        self.root_box.add_widget(self.label(cust[0] if cust else "", 19, NAVY))
        self.root_box.add_widget(self.label(
            f"{currency} : {bal:+,.2f}", 20,
            GREEN if bal >= 0 else RED,
        ))

        scroll, items = self.make_scroll()
        for kind, amount, note, date in rows:
            sign = ""
            if kind in (RP_RECEIPT, RP_OPEN_CREDIT):
                sign = "−"
            elif kind in (RP_PAYMENT, RP_OPEN_DEBIT):
                sign = "+"
            text = f"{sign} {kind} | {amount:,.2f}\n{date}"
            if note:
                text += "\n" + note
            items.add_widget(self.label(text, 14, DARK, dp(64)))
        if not rows:
            items.add_widget(self.label("لا توجد حركات", 14))
        self.root_box.add_widget(scroll)

        self.root_box.add_widget(self.button(
            "رجوع", lambda x: self.customer_details(cid), height=dp(48)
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
        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(7))
        box.add_widget(self.label(f"اختر العميل — {kind}", 18, NAVY))
        scroll, items = self.make_scroll()
        holder = {"p": None}
        for cid, name in customers:
            def cb(inst, id=cid):
                if holder["p"]:
                    holder["p"].dismiss()
                self.rp_form(id, kind)
            items.add_widget(self.button(name, cb, height=dp(50)))
        box.add_widget(scroll)
        holder["p"] = self.popup(box, 0.75)

    def open_balance_menu(self, instance=None):
        self.page("الرصيد الافتتاحي")
        self.root_box.add_widget(self.label(
            "سجّل ديونك القديمة قبل بدء الاستخدام", 13, GRAY, dp(34)
        ))
        self.root_box.add_widget(self.button(
            "رصيد افتتاحي لنا — العميل مدين لنا",
            lambda x: self.choose_customer_for_rp(RP_OPEN_DEBIT),
            GREEN, WHITE, dp(64),
        ))
        self.root_box.add_widget(self.button(
            "رصيد افتتاحي علينا — نحن مدينون للعميل",
            lambda x: self.choose_customer_for_rp(RP_OPEN_CREDIT),
            RED, WHITE, dp(64),
        ))
        self.root_box.add_widget(self.label(
            "الرصيد الافتتاحي لا يؤثر على الصندوق المحلي",
            11, ORANGE, dp(30),
        ))
        self.root_box.add_widget(self.button(
            "سجل كل السندات", self.rp_list_all, BLUE, WHITE, dp(46)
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
            amount.text = str(old[2])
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
                v = float(amount.text)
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
            SELECT kind, amount, currency, note, created_at
            FROM receipts_payments WHERE id=?
        """, (tid,)).fetchone()
        db.close()
        if not row:
            self.message("غير موجود")
            return
        kind, amount, currency, note, date = row

        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(8))
        box.add_widget(self.label(kind, 19, NAVY))
        box.add_widget(self.label(f"{amount:,.2f} {currency}", 18))
        box.add_widget(self.label(date, 14))
        if note:
            box.add_widget(self.label(note, 14))

        holder = {"p": None}

        def do_edit(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.rp_form(cid, kind, tid)

        def do_delete(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.confirm("حذف السند؟", remove)

        def remove():
            db2 = self.connect()
            db2.execute("DELETE FROM receipts_payments WHERE id=?", (tid,))
            db2.commit()
            db2.close()
            if cid:
                self.customer_details(cid)
            else:
                self.rp_list_all()

        box.add_widget(self.button("تعديل", do_edit, height=dp(46)))
        box.add_widget(self.button("حذف", do_delete, RED, WHITE, dp(46)))
        holder["p"] = self.popup(box, 0.65)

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
            items.add_widget(self.label("لا توجد سندات", 16))
        for tid, name, kind, amount, currency, note, date in rows:
            text = f"{name or '؟'}\n{kind} | {amount:,.2f} {currency}\n{date}"
            if note:
                text += " | " + note
            items.add_widget(self.button(
                text, lambda x, t=tid: self.rp_details(t, None),
                WHITE, NAVY, dp(76),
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
                       take_currency, take_amount, profit_usd, note, rate_market
                FROM exchanges WHERE id=?
            """, (ex_id,)).fetchone()
            db.close()
            if not old:
                self.message("العملية غير موجودة")
                return

        customers = self.get_customers()
        walkin_lbl = "زبون عابر"
        cust_values = [ar(walkin_lbl)] + [ar(name) for _, name in customers]
        cust_map = {ar(walkin_lbl): None}
        cust_map.update({ar(name): cid for cid, name in customers})

        init_disp = ar(walkin_lbl)
        if editing and old[0]:
            db = self.connect()
            n = db.execute("SELECT name FROM customers WHERE id=?", (old[0],)).fetchone()
            db.close()
            if n:
                init_disp = ar(n[0])

        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(5))
        box.add_widget(self.label(
            ("تعديل " if editing else "") + "عملية صرافة", 20, DARK, dp(36)
        ))
        box.add_widget(self.label(
            "تأخذ عملة وتعطي عملة — الربح يُحسب تلقائياً",
            11, ORANGE, dp(26),
        ))

        cust_spinner = StyledSpinner(
            text=init_disp, values=cust_values,
            option_cls=ArabicSpinnerOption,
            size_hint_y=None, height=dp(44), color=NAVY, **self._fk(),
        )
        walkin_name = self.input_field("الاسم (اختياري)")
        take_amount = self.input_field("0.00", True)
        take_currency = self.currency_spinner(old[4] if editing else "EUR")
        give_amount = self.input_field("0.00", True)
        give_currency = self.currency_spinner(old[2] if editing else "USD")
        rate_eur = self.input_field("1.10", True)
        rate_eur.text = str(old[8]) if editing and old[8] is not None else "1.10"
        profit = self.input_field("0.00", True)
        note = self.input_field("اكتب ملاحظة (اختياري)")

        if editing:
            take_amount.text = str(old[5])
            give_amount.text = str(old[3])
            profit.text = str(old[6] or 0)
            note.set_raw_text(old[7] or "")
            if old[1] and old[0] is None:
                walkin_name.set_raw_text(old[1])

        calc_label = self.label("", 14, GREEN, dp(32))

        def do_calc(inst=None):
            try:
                ta = float(take_amount.text)
                ga = float(give_amount.text)
                er = float(rate_eur.text)
            except ValueError:
                calc_label.text = ar("أدخل الكميات والسعر")
                calc_label.color = ORANGE
                return
            tv = ta if take_currency.text == "USD" else ta * er
            gv = ga if give_currency.text == "USD" else ga * er
            p = tv - gv
            profit.text = f"{p:.2f}"
            calc_label.text = ar(f"الربح: {p:+,.2f} USD")
            calc_label.color = GREEN if p >= 0 else RED

        customer_card = self.form_card(
            "بيانات الزبون",
            self.form_label("العميل"), cust_spinner,
            self.form_label("اسم الزبون العابر (اختياري)"), walkin_name,
        )
        amounts_card = self.form_card(
            "المبالغ",
            self.form_label("ما نأخذه من الزبون"),
            self.form_pair_row(take_currency, take_amount),
            self.form_label("ما نعطيه للزبون"),
            self.form_pair_row(give_currency, give_amount),
            self.form_label("سعر اليورو (1 EUR = ? USD)"), rate_eur,
        )
        profit_card = self.form_card(
            "الربح",
            self.button("احسب الربح", do_calc, BLUE, WHITE, dp(44)),
            calc_label,
            self.form_label("الربح بالدولار (قابل للتعديل)"), profit,
        )
        notes_card = self.form_card("ملاحظات", note)
        box.add_widget(self.form_scroll(
            customer_card, amounts_card, profit_card, notes_card
        ))

        holder = {"p": None}

        def save(btn):
            cid = cust_map.get(cust_spinner.text)
            wn = self.ft(walkin_name).strip()
            nv = self.ft(note).strip()
            try:
                ta = float(take_amount.text)
                ga = float(give_amount.text)
                p = float(profit.text or 0)
                er = float(rate_eur.text or 1.10)
                if ta <= 0 or ga <= 0:
                    raise ValueError
            except ValueError:
                self.message("تحقق من المبالغ والأسعار")
                return
            if cid is None and not wn:
                wn = walkin_lbl
            # احفظ اسم العميل المختار للعرض التاريخي، واسم الحقل فقط للزبون العابر.
            saved_customer_name = wn if cid is None else dict(customers).get(cid, "")

            db2 = self.connect()
            values = (
                cid, saved_customer_name, take_currency.text, ta, give_currency.text, ga,
                ga / ta if ta else 0, er, p, nv,
            )
            if editing:
                db2.execute("""
                    UPDATE exchanges
                    SET customer_id=?, customer_name=?, take_currency=?, take_amount=?,
                        give_currency=?, give_amount=?, rate_used=?, rate_market=?,
                        profit_usd=?, note=?
                    WHERE id=?
                """, values + (ex_id,))
            else:
                db2.execute("""
                    INSERT INTO exchanges
                        (customer_id, customer_name, take_currency, take_amount,
                         give_currency, give_amount, rate_used, rate_market,
                         profit_usd, note, created_at)
                    VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, values + (now_text(),))
            db2.commit()
            db2.close()
            if holder["p"]:
                holder["p"].dismiss()
            self.exchange_list()

        self.form_footer(box, holder, save)
        holder["p"] = self.popup(box, 0.94)

    def exchange_list(self, instance=None):
        self.page("سجل الصرافة")
        self.root_box.add_widget(self.button(
            "عملية صرافة جديدة", self.exchange_form, GREEN, WHITE, dp(50)
        ))
        scroll, items = self.make_scroll()
        db = self.connect()
        rows = db.execute("""
            SELECT id, customer_name, take_currency, take_amount,
                   give_currency, give_amount, profit_usd, created_at
            FROM exchanges ORDER BY id DESC
        """).fetchall()
        db.close()
        if not rows:
            items.add_widget(self.label("لا توجد عمليات", 16))
        for eid, name, tc, ta, gc, ga, pr, date in rows:
            text = (f"{name or 'زبون عابر'}\n"
                    f"أخذنا: {ta:,.2f} {tc}  |  أعطينا: {ga:,.2f} {gc}\n"
                    f"ربح: {pr:+,.2f} USD  |  {date}")
            items.add_widget(self.button(
                text, lambda x, e=eid: self.exchange_details(e),
                WHITE, NAVY, dp(88),
            ))
        self.root_box.add_widget(scroll)

    def exchange_details(self, ex_id, owner_id=None):
        db = self.connect()
        row = db.execute("""
            SELECT customer_id, customer_name, take_currency, take_amount,
                   give_currency, give_amount, profit_usd, note, created_at
            FROM exchanges WHERE id=?
        """, (ex_id,)).fetchone()
        db.close()
        if not row:
            self.message("غير موجودة")
            return
        cid, name, tc, ta, gc, ga, pr, note, date = row

        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(6))
        box.add_widget(self.label("تفاصيل الصرافة", 19, NAVY, dp(34)))
        box.add_widget(self.label(name or "زبون عابر", 15, BLUE, dp(28)))
        box.add_widget(self.label(f"أخذنا: {ta:,.2f} {tc}", 15, GREEN, dp(30)))
        box.add_widget(self.label(f"أعطينا: {ga:,.2f} {gc}", 15, RED, dp(30)))
        box.add_widget(self.label(
            f"الربح: {pr:+,.2f} USD", 15,
            GREEN if pr >= 0 else RED, dp(30),
        ))
        box.add_widget(self.label("التاريخ: " + date, 13, GRAY, dp(26)))
        if note:
            box.add_widget(self.label(note, 13, DARK, dp(28)))

        holder = {"p": None}

        def do_edit(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.exchange_form(ex_id=ex_id)

        def do_delete(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.confirm("حذف العملية؟", remove)

        def remove():
            db2 = self.connect()
            db2.execute("DELETE FROM exchanges WHERE id=?", (ex_id,))
            db2.commit()
            db2.close()
            if owner_id is not None:
                self.customer_details(owner_id)
            else:
                self.exchange_list()

        box.add_widget(self.button("تعديل", do_edit, height=dp(46)))
        box.add_widget(self.button("حذف", do_delete, RED, WHITE, dp(46)))
        holder["p"] = self.popup(box, 0.75)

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
        disp_to_id = {ar(name): cid for cid, name in customers}
        disp_values = [ar(name) for _, name in customers]
        dir_values = [ar("عليه"), ar("له")]
        dir_map = {ar("عليه"): "عليه", ar("له"): "له"}

        def make_spinner(cid):
            return StyledSpinner(
                text=ar(names[cid]), values=disp_values,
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
        profit_preview = self.label("ربح التحويل التقديري: —", 14, GREEN, dp(42))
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
                profit_preview.color = GREEN if value >= 0 else RED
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
            amt1.text = str(old[2])
            amt2.text = str(old[4])
            fee1.text = str(old[6] or 0)
            fee2.text = str(old[8] or 0)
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
                a1 = float(amt1.text)
                a2 = float(amt2.text)
                f1 = float(fee1.text or 0)
                f2 = float(fee2.text or 0)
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
        self.root_box.add_widget(self.button(
            "تحويل جديد", self.transfer_form, GREEN, WHITE, dp(50)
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
            items.add_widget(self.label("لا توجد تحويلات", 16))
        for tid, n1, n2, a1, cur1, a2, cur2, date in rows:
            text = (f"{n1 or '؟'} → {n2 or '؟'}\n"
                    f"{a1:,.2f} {cur1} ↔ {a2:,.2f} {cur2}\n{date}")
            items.add_widget(self.button(
                text, lambda x, t=tid: self.transfer_details(t),
                WHITE, NAVY, dp(80),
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

        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(6))
        box.add_widget(self.label("تفاصيل التحويل", 19, NAVY, dp(34)))
        box.add_widget(self.label(f"من: {n1} — {a1:,.2f} {cur1}", 15, DARK, dp(30)))
        box.add_widget(self.label(f"إلى: {n2} — {a2:,.2f} {cur2}", 15, DARK, dp(30)))
        box.add_widget(self.label(f"ربح التحويل: {profit_usd or 0:+,.2f} USD", 15, GREEN if (profit_usd or 0) >= 0 else RED, dp(30)))
        if rate_used:
            box.add_widget(self.label(f"سعر اليورو المستخدم: {rate_used:.6f}", 12, GRAY, dp(24)))
        if f1 or f2:
            box.add_widget(self.label(
                f"أجور المحوّل: {f1} ({d1}) | أجور المستفيد: {f2} ({d2})",
                13, DARK, dp(28),
            ))
        box.add_widget(self.label("التاريخ: " + date, 12, GRAY, dp(24)))
        if note:
            box.add_widget(self.label(note, 13, DARK, dp(28)))

        holder = {"p": None}

        def do_edit(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.transfer_form(transfer_id=transfer_id, owner_id=owner_id)

        def do_delete(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.confirm("حذف التحويل؟", remove)

        def remove():
            db2 = self.connect()
            db2.execute("DELETE FROM transfers WHERE id=?", (transfer_id,))
            db2.commit()
            db2.close()
            if owner_id is not None:
                self.customer_details(owner_id)
            else:
                self.transfer_list()

        box.add_widget(self.button("تعديل", do_edit, height=dp(46)))
        box.add_widget(self.button("حذف", do_delete, RED, WHITE, dp(46)))
        holder["p"] = self.popup(box, 0.8)

    # ========================================
    # الحوالات الداخلية
    # ========================================
    def internal_transfer_list(self, instance=None):
        self.page("الحوالات الداخلية")
        self.root_box.add_widget(self.button(
            "حوالة جديدة", self.internal_transfer_form, GREEN, WHITE, dp(50)
        ))
        self.root_box.add_widget(self.button(
            "المعلّقة", self.pending_internal_transfers, BLUE, WHITE, dp(46)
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
            items.add_widget(self.label("لا توجد حوالات", 15))
        for iid, name, ben, sa, sc, ca, cc, fee, status, date in rows:
            state = "مسلّمة" if status == "delivered" else "معلّقة"
            text = (f"{name} → {ben or '؟'}\n"
                    f"الحوالة: {sa:,.2f} {sc} + أجور {fee:,.2f}\n"
                    f"التسليم: {ca:,.2f} {cc} | {state} | {date}")
            items.add_widget(self.button(
                text, lambda x, i=iid: self.internal_transfer_details(i),
                WHITE, NAVY, dp(84),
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
            items.add_widget(self.label("لا توجد حوالات معلّقة", 15, GREEN))
        for iid, name, ben, sa, sc, ca, cc, fee, date in rows:
            text = (f"{name} → {ben or '؟'}\n"
                    f"الحوالة: {sa:,.2f} {sc} + أجور {fee:,.2f}\n"
                    f"التسليم: {ca:,.2f} {cc} | {date}")
            items.add_widget(self.button(
                text, lambda x, i=iid: self.internal_transfer_details(i),
                SILVER, NAVY, dp(80),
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
        disp_to_id = {ar(name): cid for cid, name in customers}
        disp_values = [ar(name) for _, name in customers]

        init_id = old[0] if editing else (owner_id if owner_id in names else customers[0][0])

        sender = StyledSpinner(
            text=ar(names.get(init_id, customers[0][1])), values=disp_values,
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
        profit_preview = self.label("الربح التقديري: —", 14, GREEN, dp(42))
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
                profit_preview.color = GREEN if value >= 0 else RED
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
            sender_amount.text = str(old[1])
            cash_amount.text = str(old[3])
            fee.text = str(old[5] or 0)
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
                sa = float(sender_amount.text)
                ca = float(cash_amount.text)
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
            db2 = self.connect()
            values = (sid, sa, sender_currency.text, ca, cash_currency.text,
                      f, ben, nv, profit_value, eur_rate_used)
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
            db2.close()
            if holder["p"]:
                holder["p"].dismiss()
            if owner_id is not None:
                self.customer_details(owner_id)
            else:
                self.internal_transfer_list()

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

        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(6))
        box.add_widget(self.label("تفاصيل الحوالة", 19, NAVY, dp(34)))
        box.add_widget(self.label(f"المرسل: {name}", 15, DARK, dp(28)))
        box.add_widget(self.label(f"المستفيد: {ben or '؟'}", 15, DARK, dp(28)))
        box.add_widget(self.label(f"مبلغ الحوالة على المرسل: {sa:,.2f} {sc}", 15, DARK, dp(28)))
        box.add_widget(self.label(f"مبلغ التسليم للمستفيد: {ca:,.2f} {cc}", 15, DARK, dp(28)))
        box.add_widget(self.label(f"أجور: {fee:,.2f} {sc}", 13, DARK, dp(26)))
        box.add_widget(self.label(f"إجمالي على المرسل: {sa + fee:,.2f} {sc}", 15, BLUE, dp(28)))
        box.add_widget(self.label(f"ربح الحوالة: {profit_usd or 0:+,.2f} USD", 15, GREEN if (profit_usd or 0) >= 0 else RED, dp(30)))
        if rate_used:
            box.add_widget(self.label(f"سعر اليورو المستخدم: {rate_used:.6f}", 12, GRAY, dp(24)))
        box.add_widget(self.label(
            "الحالة: " + ("مسلّمة" if status == "delivered" else "معلّقة"),
            14, GREEN if status == "delivered" else ORANGE, dp(28),
        ))
        box.add_widget(self.label("التاريخ: " + date, 12, GRAY, dp(24)))
        if delivered_at:
            box.add_widget(self.label("تاريخ التسليم: " + delivered_at, 12, GRAY, dp(24)))
        if note:
            box.add_widget(self.label(note, 13, DARK, dp(28)))

        holder = {"p": None}

        def do_deliver(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.confirm("تأكيد التسليم؟", deliver)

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

        def do_edit(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.internal_transfer_form(transfer_id=transfer_id, owner_id=owner_id)

        def do_delete(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.confirm("حذف الحوالة؟", remove)

        def remove():
            db2 = self.connect()
            db2.execute("DELETE FROM internal_transfers WHERE id=?", (transfer_id,))
            db2.commit()
            db2.close()
            if owner_id is not None:
                self.customer_details(owner_id)
            else:
                self.internal_transfer_list()

        if status == "pending":
            box.add_widget(self.button("تأكيد التسليم", do_deliver, GREEN, WHITE, dp(48)))
        box.add_widget(self.button("تعديل", do_edit, height=dp(44)))
        box.add_widget(self.button("حذف", do_delete, RED, WHITE, dp(44)))

        holder["p"] = self.popup(box, 0.85)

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

        ex_in = db.execute(
            "SELECT COALESCE(SUM(take_amount), 0) FROM exchanges WHERE take_currency=?",
            (currency,),
        ).fetchone()[0] or 0
        ex_out = db.execute(
            "SELECT COALESCE(SUM(give_amount), 0) FROM exchanges WHERE give_currency=?",
            (currency,),
        ).fetchone()[0] or 0

        ed_in = 0
        ed_out = 0

        internal_out = db.execute("""
            SELECT COALESCE(SUM(cash_amount), 0)
            FROM internal_transfers
            WHERE status='delivered' AND cash_currency=?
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
            "man_in": man_in, "man_out": man_out,
            "internal_out": internal_out,
        }

    def local_cashbox_totals(self, currency, conn=None):
        d = self.local_cashbox_breakdown(currency, conn)
        received = d["rp_in"] + d["ex_in"] + d["ed_in"] + d["man_in"]
        paid = (d["rp_out"] + d["ex_out"] + d["ed_out"]
                + d["man_out"] + d["internal_out"])
        return received, paid

    def local_cashbox_page(self, instance=None):
        self.page("الصندوق المحلي")
        self.root_box.add_widget(self.label(
            "الكاش بين يديك", 16, NAVY, dp(30)
        ))

        scroll, items = self.make_scroll()
        db = self.connect()
        for cur in CURRENCIES:
            d = self.local_cashbox_breakdown(cur, db)
            net = ((d["rp_in"] + d["ex_in"] + d["ed_in"] + d["man_in"])
                   - (d["rp_out"] + d["ex_out"] + d["ed_out"]
                      + d["man_out"] + d["internal_out"]))
            text = (f"{cur}\n"
                    f"الرصيد: {net:+,.2f}\n"
                    f"سندات: +{d['rp_in']:,.0f} / -{d['rp_out']:,.0f}\n"
                    f"صرافة: +{d['ex_in']:,.0f} / -{d['ex_out']:,.0f}\n"
                    f"يدوي: +{d['man_in']:,.0f} / -{d['man_out']:,.0f}\n"
                    f"حوالات مسلّمة: -{d['internal_out']:,.2f}")
            items.add_widget(self.label(
                text, 12, GREEN if net >= 0 else RED, dp(140)
            ))
        db.close()
        self.root_box.add_widget(scroll)

        actions = BoxLayout(size_hint_y=None, height=dp(52), spacing=dp(6))
        actions.add_widget(self.button(
            "قبض يدوي", lambda x: self.local_cashbox_form("in"),
            GREEN, WHITE, dp(48),
        ))
        actions.add_widget(self.button(
            "دفع يدوي", lambda x: self.local_cashbox_form("out"),
            RED, WHITE, dp(48),
        ))
        self.root_box.add_widget(actions)

        self.root_box.add_widget(self.label("السجل اليدوي", 16, NAVY, dp(30)))

        scroll2, items2 = self.make_scroll()
        db = self.connect()
        rows = db.execute("""
            SELECT id, kind, amount, currency, source, note, created_at
            FROM local_cashbox ORDER BY id DESC
        """).fetchall()
        db.close()

        if not rows:
            items2.add_widget(self.label(
                "لا توجد حركات يدوية — أضف رأس مالك", 13, GRAY, dp(52)
            ))
        for lid, kind, amount, currency, source, note, date in rows:
            sign = "+" if kind == "in" else "−"
            color = GREEN if kind == "in" else RED
            k = "قبض" if kind == "in" else "دفع"
            text = f"{k} | {sign}{amount:,.2f} {currency}"
            if source:
                text = f"{source}\n{text}"
            text += f"\n{date}"
            if note:
                text += " | " + note
            items2.add_widget(self.button(
                text, lambda x, l=lid: self.local_cashbox_details(l),
                WHITE, color, dp(76),
            ))
        self.root_box.add_widget(scroll2)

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
            amount.text = str(old[1])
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
                v = float(amount.text)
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

        k = "قبض" if kind == "in" else "دفع"
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(6))
        box.add_widget(self.label(k, 18, NAVY, dp(32)))
        if source:
            box.add_widget(self.label("المصدر: " + source, 14, DARK, dp(26)))
        sign = "+" if kind == "in" else "−"
        color = GREEN if kind == "in" else RED
        box.add_widget(self.label(f"{sign}{amount:,.2f} {currency}", 17, color, dp(30)))
        box.add_widget(self.label("التاريخ: " + date, 12, GRAY, dp(24)))
        if note:
            box.add_widget(self.label(note, 13, DARK, dp(26)))

        holder = {"p": None}

        def do_edit(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.local_cashbox_form(kind, lid)

        def do_delete(inst):
            if holder["p"]:
                holder["p"].dismiss()
            self.confirm("حذف الحركة؟", remove)

        def remove():
            db2 = self.connect()
            db2.execute("DELETE FROM local_cashbox WHERE id=?", (lid,))
            db2.commit()
            db2.close()
            self.local_cashbox_page()

        box.add_widget(self.button("تعديل", do_edit, height=dp(44)))
        box.add_widget(self.button("حذف", do_delete, RED, WHITE, dp(44)))
        holder["p"] = self.popup(box, 0.7)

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
        missing_rate = False
        for cur in CURRENCIES:
            rec, paid = self.local_cashbox_totals(cur, db)
            customer_total = sum(self.balance(cid, cur, db) for cid, _ in customers)
            if cur == "EUR" and rate is None:
                missing_rate = True
                continue
            factor = 1.0 if cur == "USD" else rate
            local_usd += (rec - paid) * factor
            customers_usd += customer_total * factor
        db.close()

        self.root_box.add_widget(self.label(
            "القيمة الإجمالية بالدولار الأمريكي", 17, NAVY, dp(42)
        ))
        if rate is None:
            self.root_box.add_widget(self.label(
                "تنبيه: لم يُسجّل سعر اليورو الأساس بعد. أدخل السعر واحفظه أولاً.",
                13, RED, dp(54),
            ))
        else:
            total = local_usd + customers_usd
            self.root_box.add_widget(self.label(
                f"الإجمالي: {total:+,.2f} USD", 24, GREEN if total >= 0 else RED, dp(64)
            ))
            self.root_box.add_widget(self.label(
                f"أرصدة العملاء: {customers_usd:+,.2f} USD\nالصندوق المحلي: {local_usd:+,.2f} USD",
                13, DARK, dp(62),
            ))
            self.root_box.add_widget(self.label(
                f"سعر الأساس المحفوظ: 1 EUR = {rate:.6f} USD", 13, BLUE, dp(34)
            ))

        rate_input = self.input_field("سعر اليورو الأساس مقابل الدولار", True)
        if rate is not None:
            rate_input.text = str(rate)
        self.root_box.add_widget(self.label(
            "سعر اليورو الأساس (مستقل عن تقويم العملات)", 13, DARK, dp(30)
        ))
        self.root_box.add_widget(rate_input)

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

        self.root_box.add_widget(self.button(
            "حفظ سعر اليورو الأساس", save_rate, GREEN, WHITE, dp(48)
        ))
        self.root_box.add_widget(self.button(
            "فحص البيانات المسجلة", self.debug_data, ORANGE, WHITE, dp(46)
        ))
        self.root_box.add_widget(self.button(
            "تقويم العملات", self.valuation_page, BLUE, WHITE, dp(46)
        ))

    # ========================================
    # فحص البيانات
    # ========================================
    def debug_data(self, instance=None):
        self.page("فحص البيانات")
        self.root_box.add_widget(self.label(
            "كل سند كما هو محفوظ في قاعدة البيانات", 12, ORANGE, dp(32)
        ))

        scroll, items = self.make_scroll()
        db = self.connect()

        items.add_widget(self.label("السندات المسجلة", 16, NAVY, dp(30)))
        rows = db.execute("""
            SELECT rp.id, c.name, rp.kind, rp.amount, rp.currency
            FROM receipts_payments rp
            LEFT JOIN customers c ON c.id = rp.customer_id
            ORDER BY rp.id DESC
        """).fetchall()
        if not rows:
            items.add_widget(self.label("لا توجد سندات", 13, GRAY, dp(28)))
        for rid, name, kind, amount, currency in rows:
            warn = ""
            if "افتتاحي" in kind:
                warn = " ⚠️"
            items.add_widget(self.label(
                f"#{rid} {name or '؟'}: {kind}\n{amount:,.2f} {currency}{warn}",
                13, DARK, dp(48),
            ))

        items.add_widget(self.label("أرصدة العملاء الفعلية", 16, NAVY, dp(30)))
        customers = db.execute("SELECT id, name FROM customers").fetchall()
        for cid, name in customers:
            parts = []
            for c in CURRENCIES:
                bal = self.balance(cid, c, db)
                if abs(bal) > 0.0001:
                    parts.append(f"{bal:+,.2f} {c}")
            if parts:
                items.add_widget(self.label(
                    f"{name}: {' | '.join(parts)}", 13, BLUE, dp(36),
                ))

        items.add_widget(self.label("الصندوق المحلي", 16, NAVY, dp(30)))
        for c in CURRENCIES:
            d = self.local_cashbox_breakdown(c, db)
            net = ((d["rp_in"] + d["ex_in"] + d["ed_in"] + d["man_in"])
                   - (d["rp_out"] + d["ex_out"] + d["ed_out"]
                      + d["man_out"] + d["internal_out"]))
            items.add_widget(self.label(
                f"{c}: {net:+,.2f}\n"
                f"  سندات: +{d['rp_in']:,.0f} / -{d['rp_out']:,.0f}\n"
                f"  صرافة: +{d['ex_in']:,.0f} / -{d['ex_out']:,.0f}\n"
                f"  يدوي: +{d['man_in']:,.0f} / -{d['man_out']:,.0f}\n"
                f"  حوالات مسلّمة: -{d['internal_out']:,.2f}",
                11, GREEN if net >= 0 else RED, dp(96),
            ))

        db.close()
        self.root_box.add_widget(scroll)

    # ========================================
    # تقويم العملات
    # ========================================
    def valuation_page(self, instance=None):
        self.page("تقويم العملات")
        self.root_box.add_widget(self.label(
            "حساب شكلي — لا يغيّر الأرصدة", 12, ORANGE, dp(30)
        ))

        eur = self.input_field("1 EUR = ? USD", True)
        eur.text = "1.10"
        note = self.input_field("ملاحظة")

        for title, w in [("سعر اليورو", eur), ("ملاحظة", note)]:
            self.root_box.add_widget(self.label(title, 13, DARK, dp(26)))
            self.root_box.add_widget(w)

        def calculate(btn):
            try:
                er = float(eur.text)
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
            self.root_box.add_widget(self.label(
                f"1 EUR = {er:.4f} USD", 13, GRAY, dp(32),
            ))
            sc, it = self.make_scroll()
            for _, _, name, amt in records:
                it.add_widget(self.label(
                    f"{name}: {amt:+,.2f} USD",
                    14, GREEN if amt >= 0 else RED, dp(40),
                ))
            self.root_box.add_widget(sc)
            self.root_box.add_widget(self.button(
                "تقويم جديد", self.valuation_page, BLUE, WHITE, dp(44)
            ))
            self.root_box.add_widget(self.button(
                "السجل", self.valuation_history, SILVER, NAVY, dp(42)
            ))

        self.root_box.add_widget(self.button(
            "احتساب وحفظ", calculate, GREEN, WHITE, dp(52)
        ))
        self.root_box.add_widget(self.button(
            "السجل", self.valuation_history, BLUE, WHITE, dp(44)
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
        for rid, er, date, note in rows:
            text = (f"#{rid} | {date}\n"
                    f"1 EUR = {er:.4f} USD\n{note or ''}")
            items.add_widget(self.button(
                text, lambda x, r=rid: self.valuation_run_details(r),
                WHITE, NAVY, dp(66),
            ))
        if not rows:
            items.add_widget(self.label("لا توجد عمليات", 15))
        self.root_box.add_widget(scroll)

    def valuation_run_details(self, run_id):
        db = self.connect()
        run = db.execute("""
            SELECT eur_usd, created_at, note
            FROM valuation_runs WHERE id=?
        """, (run_id,)).fetchone()
        rows = db.execute("""
            SELECT entity_name, amount_usd FROM valuation_details
            WHERE run_id=? ORDER BY id
        """, (run_id,)).fetchall()
        db.close()
        if not run:
            self.message("غير موجود")
            return
        er, date, note = run
        self.page("تفاصيل التقويم")
        self.root_box.add_widget(self.label(
            f"{date}\n1 EUR = {er:.4f} USD\n{note or ''}",
            13, GRAY, dp(64),
        ))
        sc, it = self.make_scroll()
        for name, amt in rows:
            it.add_widget(self.label(
                f"{name}: {amt:+,.2f} USD",
                14, GREEN if amt >= 0 else RED, dp(40),
            ))
        self.root_box.add_widget(sc)

    # ========================================
    # التقارير
    # ========================================
    def reports(self, instance=None):
        self.page("التقارير")
        scroll, items = self.make_scroll()
        db = self.connect()
        customers = db.execute("SELECT id, name FROM customers ORDER BY name").fetchall()

        items.add_widget(self.label("الملخص العام", 18, NAVY, dp(34)))
        for cur in CURRENCIES:
            cust_total = sum(self.balance(cid, cur, db) for cid, _ in customers)
            rec, paid = self.local_cashbox_totals(cur, db)
            cash = rec - paid
            base = cust_total + cash
            items.add_widget(self.label(
                f"{cur}\n"
                f"أرصدة العملاء: {cust_total:+,.2f}\n"
                f"الصندوق المحلي: {cash:+,.2f} | الأساس: {base:+,.2f}",
                12, GREEN if base >= 0 else RED, dp(68),
            ))

        items.add_widget(self.label("أرباح الصرافة", 17, NAVY, dp(32)))
        total_profit = db.execute(
            "SELECT COALESCE(SUM(profit_usd), 0) FROM exchanges"
        ).fetchone()[0] or 0
        count_ex = db.execute("SELECT COUNT(*) FROM exchanges").fetchone()[0]
        items.add_widget(self.label(
            f"ربح الصرافة: {total_profit:+,.2f} USD  ({count_ex} عملية)",
            14, GREEN if total_profit >= 0 else RED, dp(42),
        ))
        internal_profit = db.execute(
            "SELECT COALESCE(SUM(profit_usd), 0) FROM internal_transfers"
        ).fetchone()[0] or 0
        internal_count = db.execute("SELECT COUNT(*) FROM internal_transfers").fetchone()[0]
        items.add_widget(self.label(
            f"ربح الحوالات الداخلية: {internal_profit:+,.2f} USD ({internal_count} حوالة)",
            14, GREEN if internal_profit >= 0 else RED, dp(42),
        ))
        customer_transfer_profit = db.execute(
            "SELECT COALESCE(SUM(profit_usd), 0) FROM transfers"
        ).fetchone()[0] or 0
        customer_transfer_count = db.execute("SELECT COUNT(*) FROM transfers").fetchone()[0]
        items.add_widget(self.label(
            f"ربح التحويل بين العملاء: {customer_transfer_profit:+,.2f} USD ({customer_transfer_count} عملية)",
            14, GREEN if customer_transfer_profit >= 0 else RED, dp(42),
        ))
        all_profit = total_profit + internal_profit + customer_transfer_profit
        items.add_widget(self.label(
            f"إجمالي الأرباح: {all_profit:+,.2f} USD",
            17, GREEN if all_profit >= 0 else RED, dp(48),
        ))

        db.close()
        self.root_box.add_widget(scroll)

    # ========================================
    # النسخ الاحتياطي
    # ========================================
    def backup_database(self, instance=None):
        try:
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            dest = os.path.join(self.backup_dir, f"boodes_{stamp}.db")
            shutil.copy2(self.db_path, dest)
            self.message("تم النسخ:\n" + dest)
        except Exception as e:
            self.message("فشل:\n" + str(e))

    def restore_page(self, instance=None):
        self.page("استعادة نسخة")
        self.root_box.add_widget(self.label(
            "سيتم استبدال البيانات الحالية", 14, RED, dp(40)
        ))
        scroll, items = self.make_scroll()
        try:
            files = sorted(
                [f for f in os.listdir(self.backup_dir) if f.endswith(".db")],
                reverse=True,
            )
        except Exception:
            files = []

        holder = {"p": None}
        for f in files[:30]:
            path = os.path.join(self.backup_dir, f)

            def cb(inst, p=path):
                if holder["p"]:
                    holder["p"].dismiss()
                self.confirm_restore(p)

            items.add_widget(self.button(f, cb, WHITE, NAVY, dp(52)))

        if not files:
            items.add_widget(self.label("لا توجد نسخ", 15))
        self.root_box.add_widget(scroll)

    def confirm_restore(self, path):
        def do():
            try:
                test = sqlite3.connect(path)
                try:
                    ok = test.execute("PRAGMA integrity_check").fetchone()[0]
                finally:
                    test.close()
                if ok != "ok":
                    raise ValueError("ملف النسخة تالف")
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                shutil.copy2(self.db_path,
                             os.path.join(self.backup_dir, f"before_restore_{stamp}.db"))
                shutil.copy2(path, self.db_path)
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
                self.message("تمت الاستعادة")
            except Exception as e:
                self.message("فشلت: " + str(e))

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
                "الرقم", "العميل", "أخذنا", "عملة", "أعطينا", "عملة",
                "الربح USD", "ملاحظات", "التاريخ",
            ])
            sh(ws3, 9)
            for r in db.execute("""
                SELECT id, customer_name, take_amount, take_currency,
                       give_amount, give_currency, profit_usd, note, created_at
                FROM exchanges ORDER BY id DESC
            """).fetchall():
                ws3.append(list(r))

            ws4 = wb.create_sheet("التحويلات")
            ws4.append([
                "الرقم", "المحوّل", "المستفيد", "مبلغ المحوّل", "عملة",
                "مبلغ المستفيد", "عملة", "التاريخ",
            ])
            sh(ws4, 8)
            for r in db.execute("""
                SELECT t.id, c1.name, c2.name, t.amount1, t.currency1,
                       t.amount2, t.currency2, t.created_at
                FROM transfers t
                LEFT JOIN customers c1 ON c1.id = t.customer1
                LEFT JOIN customers c2 ON c2.id = t.customer2
                ORDER BY t.id DESC
            """).fetchall():
                ws4.append(list(r))

            ws5 = wb.create_sheet("الحوالات")
            ws5.append([
                "الرقم", "المرسل", "المستفيد", "المبلغ", "العملة",
                "الأجور", "الحالة", "التاريخ",
            ])
            sh(ws5, 8)
            for r in db.execute("""
                SELECT i.id, c.name, i.beneficiary_name, i.sender_amount,
                       i.sender_currency, i.fee, i.status, i.created_at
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

            db.close()
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            path = os.path.join(self.export_dir, f"boodes_{stamp}.xlsx")
            wb.save(path)
            self.message("تم التصدير:\n" + path)
        except Exception as e:
            self.message("فشل التصدير:\n" + str(e))


if __name__ == "__main__":
    BoodesApp().run()