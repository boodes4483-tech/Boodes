# -*- coding: utf-8 -*-
"""Boodes 2.0 - USD/EUR, offline SQLite, Arabic Kivy UI with keyboard and base-cashbox support."""
import os, glob, sqlite3, shutil, hashlib, hmac, secrets, time
from contextlib import contextmanager
from datetime import datetime

from kivy.app import App
from kivy.core.text import LabelBase
from kivy.core.window import Window
from kivy.metrics import dp, sp
from kivy.clock import Clock
from kivy.graphics import Color, Rectangle, RoundedRectangle, Ellipse, Line
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.uix.image import Image
from kivy.uix.button import Button
from kivy.uix.widget import Widget
from kivy.uix.textinput import TextInput
from kivy.uix.popup import Popup
from kivy.uix.spinner import Spinner, SpinnerOption

try:
    import arabic_reshaper
    from bidi.algorithm import get_display
    def ar(s):
        try: return get_display(arabic_reshaper.reshape(str(s)))
        except Exception: return str(s)
except Exception:
    def ar(s): return str(s)

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
except Exception:
    Workbook = None

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
NAVY=(.10,.16,.11,1); GREEN=(.18,.39,.25,1); GOLD=(.72,.56,.24,1)
LIGHT=(.97,.95,.88,1); WHITE=(1,.99,.94,1); DARK=(.16,.18,.13,1)
SILVER=(.91,.88,.78,1); RED=(.66,.22,.18,1); GRAY=(.43,.45,.38,1)
CURRENCIES=('USD','EUR')

def stamp(): return datetime.now().strftime('%Y-%m-%d %H:%M:%S')

FONT=None
for pattern in (os.path.join(BASE_DIR,'*.ttf'), '/storage/emulated/0/Download/*.ttf','/sdcard/Download/*.ttf'):
    for path in glob.glob(pattern):
        try:
            if os.path.getsize(path)>1024:
                LabelBase.register(name='BoodesArabic', fn_regular=path); FONT='BoodesArabic'; break
        except Exception: pass
    if FONT: break

class ArabicSpinnerOption(SpinnerOption):
    def __init__(self, **kw):
        kw.setdefault('font_name', FONT or 'Roboto'); kw.setdefault('font_size', sp(15))
        super().__init__(**kw)

class CashboxIcon(Widget):
    """Vector cash-safe icon; drawn by Kivy so it does not depend on emoji fonts or image assets."""
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self.bind(pos=self.redraw, size=self.redraw)
        self.redraw()

    def redraw(self, *_):
        self.canvas.clear()
        x, y = self.pos
        w, h = self.size
        if w <= 0 or h <= 0:
            return
        body = (x + w * .29, y + h * .12, w * .43, h * .76)
        door = (x + w * .34, y + h * .19, w * .32, h * .62)
        coin_d = min(w * .23, h * .46)
        coin_x = x + w * .64
        coin_y = y + h * .10
        with self.canvas:
            # Deep olive safe body with a gold outline.
            Color(*NAVY)
            RoundedRectangle(pos=body[:2], size=body[2:], radius=[dp(7)])
            Color(*GOLD)
            Line(rounded_rectangle=(body[0], body[1], body[2], body[3], dp(7)), width=dp(1.8))
            # Safe door and central locking wheel.
            Color(*GREEN)
            RoundedRectangle(pos=door[:2], size=door[2:], radius=[dp(4)])
            Color(*GOLD)
            Line(rounded_rectangle=(door[0], door[1], door[2], door[3], dp(4)), width=dp(1.2))
            Color(*GOLD)
            Ellipse(pos=(x + w * .46, y + h * .43), size=(h * .16, h * .16))
            Color(*NAVY)
            Ellipse(pos=(x + w * .46 + h * .045, y + h * .43 + h * .045), size=(h * .07, h * .07))
            # Gold coin in front of the safe.
            Color(.91, .70, .20, 1)
            Ellipse(pos=(coin_x, coin_y), size=(coin_d, coin_d))
            Color(.48, .32, .08, 1)
            Line(circle=(coin_x + coin_d / 2, coin_y + coin_d / 2, coin_d * .39), width=dp(1.2))
            Line(points=[coin_x + coin_d * .50, coin_y + coin_d * .22,
                         coin_x + coin_d * .50, coin_y + coin_d * .78], width=dp(1.5))


class HomeMenuIcon(Widget):
    """Small Kivy-drawn menu icons; no external PNG or emoji font required."""
    def __init__(self, icon_name, **kwargs):
        self.icon_name = icon_name
        super().__init__(**kwargs)
        self.bind(pos=self.redraw, size=self.redraw)
        self.redraw()

    def redraw(self, *_):
        self.canvas.clear()
        x, y = self.pos
        w, h = self.size
        if w <= 0 or h <= 0:
            return
        cx, cy = x + w * .5, y + h * .5
        u = min(w, h) * .68
        left, right = cx - u * .34, cx + u * .34
        bottom, top = cy - u * .43, cy + u * .43
        gold = GOLD
        with self.canvas:
            Color(*gold)
            if self.icon_name == 'base':
                # Base cashbox: balanced ledger columns and a gold total coin.
                Line(points=[cx-u*.34, bottom+u*.08, cx+u*.34, bottom+u*.08], width=dp(2.4))
                Line(points=[cx, bottom+u*.08, cx, top-u*.06], width=dp(2.2))
                Line(points=[cx-u*.28, top-u*.08, cx+u*.28, top-u*.08], width=dp(2.2))
                Line(points=[cx-u*.24, cy+u*.16, cx-u*.24, bottom+u*.12], width=dp(2.4))
                Line(points=[cx+u*.24, cy+u*.16, cx+u*.24, bottom+u*.12], width=dp(2.4))
                Ellipse(pos=(cx-u*.13, cy-u*.02), size=(u*.26, u*.26))
            elif self.icon_name == 'customers':
                # Customer register: three people, with clear heads and shoulders.
                for px, py, radius in ((cx, cy+u*.20, u*.12), (cx-u*.25, cy+u*.10, u*.095), (cx+u*.25, cy+u*.10, u*.095)):
                    Ellipse(pos=(px-radius, py-radius), size=(radius*2, radius*2))
                Line(points=[cx-u*.20, bottom+u*.10, cx-u*.16, cy-u*.03, cx, cy-u*.12,
                             cx+u*.16, cy-u*.03, cx+u*.20, bottom+u*.10], width=dp(2.2))
                Line(points=[left, bottom+u*.06, left+u*.05, cy-u*.05, cx-u*.20, cy-u*.12], width=dp(2.0))
                Line(points=[right, bottom+u*.06, right-u*.05, cy-u*.05, cx+u*.20, cy-u*.12], width=dp(2.0))
            elif self.icon_name == 'rates':
                # Currency rates: two coins with exchange arrows.
                Ellipse(pos=(left+u*.02, cy-u*.12), size=(u*.34, u*.34))
                Ellipse(pos=(right-u*.36, cy-u*.12), size=(u*.34, u*.34))
                Line(points=[left+u*.12, top-u*.04, right-u*.02, top-u*.04,
                             right-u*.14, top+u*.04], width=dp(2.2))
                Line(points=[right-u*.12, bottom+u*.02, left+u*.02, bottom+u*.02,
                             left+u*.14, bottom-u*.06], width=dp(2.2))
            elif self.icon_name in ('receipt', 'payment', 'transfer_history'):
                # Ledger sheet with a distinct receipt/payment mark.
                Line(rounded_rectangle=(left, bottom, u*.68, u*.86, dp(4)), width=dp(2.0))
                for yy in (cy + u*.17, cy, cy - u*.17):
                    Line(points=[left+u*.13, yy, right-u*.08, yy], width=dp(1.7))
                if self.icon_name == 'receipt':
                    Line(points=[cx+u*.12, cy-u*.28, cx+u*.27, cy-u*.28], width=dp(2.2))
                    Line(points=[cx+u*.195, cy-u*.20, cx+u*.195, cy-u*.36], width=dp(2.2))
                elif self.icon_name == 'payment':
                    Line(points=[cx+u*.12, cy-u*.28, cx+u*.27, cy-u*.28], width=dp(2.2))
            elif self.icon_name in ('customer_transfer', 'internal_transfer'):
                # Two clear opposing transfer arrows.
                Line(points=[left, cy+u*.19, right-u*.05, cy+u*.19], width=dp(2.5))
                Line(points=[right-u*.18, cy+u*.31, right-u*.05, cy+u*.19,
                             right-u*.18, cy+u*.07], width=dp(2.5))
                Line(points=[right, cy-u*.19, left+u*.05, cy-u*.19], width=dp(2.5))
                Line(points=[left+u*.18, cy-u*.31, left+u*.05, cy-u*.19,
                             left+u*.18, cy-u*.07], width=dp(2.5))
                if self.icon_name == 'customer_transfer':
                    Ellipse(pos=(cx-u*.10, cy-u*.04), size=(u*.20, u*.20))
            elif self.icon_name == 'pending_transfers':
                Line(circle=(cx, cy, u*.38), width=dp(2.4), close=True)
                Line(points=[cx, cy, cx, cy+u*.22], width=dp(2.5))
                Line(points=[cx, cy, cx+u*.19, cy-u*.10], width=dp(2.5))
            elif self.icon_name == 'reports':
                Line(points=[left, bottom, left, top, right, top], width=dp(2.0))
                Rectangle(pos=(left+u*.10, bottom), size=(u*.13, u*.25))
                Rectangle(pos=(left+u*.29, bottom), size=(u*.13, u*.43))
                Rectangle(pos=(left+u*.48, bottom), size=(u*.13, u*.62))
            elif self.icon_name == 'security':
                # Shield with a closed lock for the app-protection settings.
                Line(points=[cx, top, right, cy+u*.20, right-u*.04, cy-u*.16, cx, bottom,
                             left+u*.04, cy-u*.16, left, cy+u*.20, cx, top], width=dp(2.2), close=True)
                RoundedRectangle(pos=(cx-u*.17, cy-u*.13), size=(u*.34, u*.25), radius=[dp(3)])
                Line(rounded_rectangle=(cx-u*.17, cy-u*.13, u*.34, u*.25, dp(3)), width=dp(1.8))
                Line(points=[cx-u*.11, cy+u*.12, cx-u*.11, cy+u*.23, cx+u*.11, cy+u*.23, cx+u*.11, cy+u*.12], width=dp(2.0))
            elif self.icon_name == 'backup':
                RoundedRectangle(pos=(left, bottom+u*.02), size=(u*.68, u*.43), radius=[dp(4)])
                Line(rectangle=(left, bottom+u*.02, u*.68, u*.43), width=dp(1.8))
                Line(points=[cx, cy-u*.02, cx, top], width=dp(2.6))
                Line(points=[cx-u*.17, top-u*.17, cx, top, cx+u*.17, top-u*.17], width=dp(2.6))
            elif self.icon_name == 'excel_export':
                Line(points=[left, bottom, left, top-u*.12, cx+u*.10, top,
                             right, top, right, bottom, left, bottom], width=dp(2.0))
                Line(points=[cx+u*.10, top, cx+u*.10, top-u*.12, right, top-u*.12], width=dp(1.5))
                for yy in (cy+u*.10, cy-u*.10):
                    Line(points=[left+u*.12, yy, right-u*.10, yy], width=dp(1.5))
                Line(points=[cx, bottom+u*.08, cx, cy+u*.20], width=dp(1.5))
            else:
                # Generic outlined tile if a new menu item is added later.
                RoundedRectangle(pos=(left, bottom), size=(u*.68, u*.86), radius=[dp(5)])
                Line(rectangle=(left, bottom, u*.68, u*.86), width=dp(2.0))


class ArabicTextInput(TextInput):
    def __init__(self, **kwargs):
        super().__init__(**kwargs)
        self._raw = ''
        self._busy = False
    def _display(self, value): return ar(value)
    def insert_text(self, substring, from_undo=False):
        if self._busy: return super().insert_text(substring, from_undo)
        self._raw += substring
        self._busy = True
        try:
            self.text = self._display(self._raw)
            self.cursor = (len(self.text), 0)
        finally: self._busy = False
    def do_backspace(self, from_undo=False, mode='bkspc'):
        if self._busy: return super().do_backspace(from_undo, mode)
        if self._raw: self._raw = self._raw[:-1]
        self._busy = True
        try: self.text = self._display(self._raw)
        finally: self._busy = False
    def raw_text(self): return self._raw if self._raw else self.text
    def set_raw_text(self, value):
        self._raw=str(value or '')
        self._busy=True
        try: self.text=self._display(self._raw)
        finally: self._busy=False

class NumericTextInput(TextInput):
    """Accept English and Arabic-Indic digits only; store/display normalized ASCII digits."""
    _arabic_digits = str.maketrans('٠١٢٣٤٥٦٧٨٩', '0123456789')

    @classmethod
    def normalize(cls, value):
        value = str(value or '').translate(cls._arabic_digits).replace('٫', '.')
        # Do not silently accept Persian digits or unrelated characters.
        return ''.join(ch for ch in value if ch in '0123456789.')

    def insert_text(self, substring, from_undo=False):
        normalized = self.normalize(substring)
        if normalized:
            return super().insert_text(normalized, from_undo=from_undo)

class BoodesApp(App):
    def build(self):
        Window.clearcolor=LIGHT
        # Android: keep the focused input above the soft keyboard.
        Window.softinput_mode='below_target'
        os.makedirs(self.user_data_dir, exist_ok=True)
        # Independent database: old experimental data is deliberately not imported.
        self.dark_mode=False
        self.db_path=os.path.join(self.user_data_dir,'boodes_clean_v2.db')
        self.backup_dir='/storage/emulated/0/Download/AccountingBackups'
        self.export_dir='/storage/emulated/0/Download'
        self.init_db()
        self.root_box=BoxLayout(orientation='vertical', spacing=dp(6), padding=dp(8))
        self.set_bg(self.root_box,LIGHT)
        self._unlocked = False
        self._lock_on_resume = False
        self._bio_callback = None
        self._bio_action = None
        self._last_activity = time.monotonic()
        Window.bind(on_touch_down=self._record_activity)
        Clock.schedule_interval(self._check_idle_lock, 15)
        if self._password_is_set():
            self.show_lock_screen()
        else:
            self.show_password_setup()
        return self.root_box

    # -------------------- App protection --------------------
    def _setting(self, key, default=''):
        with self.db_session() as db:
            row = db.execute('SELECT value FROM settings WHERE key=?', (key,)).fetchone()
        return row[0] if row else default

    def _save_setting(self, key, value):
        with self.db_session() as db:
            db.execute('INSERT INTO settings(key,value) VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value',
                       (key, str(value)))

    def _password_is_set(self):
        return bool(self._setting('security_hash', '')) and bool(self._setting('security_salt', ''))

    @staticmethod
    def _password_digest(password, salt_hex):
        return hashlib.pbkdf2_hmac('sha256', password.encode('utf-8'),
                                   bytes.fromhex(salt_hex), 260000).hex()

    def _store_password(self, password):
        salt = secrets.token_bytes(16).hex()
        digest = self._password_digest(password, salt)
        self._save_setting('security_salt', salt)
        self._save_setting('security_hash', digest)
        self._save_setting('security_iterations', '260000')

    def _verify_password(self, password):
        salt = self._setting('security_salt', '')
        saved = self._setting('security_hash', '')
        if not salt or not saved:
            return False
        try:
            return hmac.compare_digest(self._password_digest(password, salt), saved)
        except (ValueError, TypeError):
            return False

    def _record_activity(self, *_):
        if getattr(self, '_unlocked', False):
            self._last_activity = time.monotonic()

    def _check_idle_lock(self, _dt):
        if getattr(self, '_unlocked', False) and self._password_is_set():
            if time.monotonic() - self._last_activity >= 300:
                self._unlocked = False
                self.show_lock_screen()

    def on_pause(self):
        if self._password_is_set() and getattr(self, '_unlocked', False):
            self._unlocked = False
            self._lock_on_resume = True
        return True

    def on_resume(self):
        if getattr(self, '_lock_on_resume', False) and self._password_is_set():
            self._lock_on_resume = False
            self.show_lock_screen()
        return True

    def _security_shell(self, title, subtitle):
        self.clear()
        self.root_box.add_widget(self.label('boodes', 29, NAVY, dp(54)))
        self.root_box.add_widget(self.label(title, 21, GOLD, dp(48)))
        self.root_box.add_widget(self.label(subtitle, 13, GRAY, dp(54)))

    def show_password_setup(self):
        self._unlocked = False
        self._security_shell('إنشاء كلمة مرور', 'أنشئ كلمة مرور لحماية بياناتك المحاسبية')
        first = self.field('كلمة المرور — 6 أحرف أو أرقام على الأقل')
        second = self.field('تأكيد كلمة المرور')
        first.password = True; second.password = True
        self.root_box.add_widget(first); self.root_box.add_widget(second)
        self.root_box.add_widget(self.label('ستُحفظ كلمة المرور مشفّرة ببصمة تحقق، ولن تُخزّن كنص ظاهر.', 12, GRAY, dp(50)))
        def save(*_):
            a, b = self.value(first), self.value(second)
            if len(a) < 6:
                self.msg('يجب أن تتكون كلمة المرور من 6 أحرف أو أرقام على الأقل'); return
            if a != b:
                self.msg('كلمتا المرور غير متطابقتين'); return
            self._store_password(a)
            self._save_setting('biometric_enabled', '0')
            self._unlocked = True; self._last_activity = time.monotonic()
            self.home()
            self.msg('تم إنشاء كلمة المرور. يمكنك تفعيل البصمة من صفحة الحماية.')
        self.root_box.add_widget(self.button('حفظ وفتح البرنامج', save, GREEN, WHITE, dp(54)))

    def show_lock_screen(self):
        self._unlocked = False
        self._security_shell('البرنامج محمي', 'أدخل كلمة المرور لفتح Boodes')
        password = self.field('كلمة المرور')
        password.password = True
        self.root_box.add_widget(password)
        def unlock(*_):
            if self._verify_password(self.value(password)):
                self._unlocked = True; self._last_activity = time.monotonic(); self.home()
            else:
                password.text = ''
                self.msg('كلمة المرور غير صحيحة')
        self.root_box.add_widget(self.button('فتح البرنامج', unlock, GREEN, WHITE, dp(54)))
        if self._setting('biometric_enabled', '0') == '1' and self._biometric_supported():
            self.root_box.add_widget(self.button('فتح بالبصمة', lambda *_: self._request_biometric('unlock'), GOLD, NAVY, dp(54)))
        self.root_box.add_widget(self.label('يمكنك دائماً استخدام كلمة المرور إذا تعذرت البصمة.', 12, GRAY, dp(42)))

    @staticmethod
    def _biometric_supported():
        try:
            from jnius import autoclass
            version = autoclass('android.os.Build$VERSION')
            return int(version.SDK_INT) >= 28
        except Exception:
            return False

    def _request_biometric(self, action):
        if not self._biometric_supported():
            self.msg('البصمة غير متاحة في هذا الإصدار من Android. استخدم كلمة المرور.'); return
        try:
            from jnius import autoclass, PythonJavaClass, java_method
            app = self
            class ResultCallback(PythonJavaClass):
                __javainterfaces__ = ['org/boodes/BiometricAuth$Callback']
                __javacontext__ = 'app'
                @java_method('()V')
                def onSuccess(self):
                    Clock.schedule_once(lambda _dt: app._biometric_success(), 0)
                @java_method('(ILjava/lang/String;)V')
                def onError(self, code, message):
                    Clock.schedule_once(lambda _dt: app._biometric_error(int(code), str(message)), 0)
                @java_method('()V')
                def onFailed(self):
                    Clock.schedule_once(lambda _dt: app.msg('لم يتم التعرف على البصمة، حاول مرة أخرى.'), 0)
            self._bio_action = action
            self._bio_callback = ResultCallback()
            activity = autoclass('org.kivy.android.PythonActivity').mActivity
            helper = autoclass('org.boodes.BiometricAuth')
            helper.authenticate(activity, self._bio_callback)
        except Exception as exc:
            self.msg('تعذر تشغيل نافذة البصمة. يمكنك فتح البرنامج بكلمة المرور. ' + str(exc))

    def _biometric_success(self):
        if self._bio_action == 'enable':
            self._save_setting('biometric_enabled', '1')
            self.msg('تم تفعيل فتح البرنامج بالبصمة.')
            self.security_page()
        elif self._bio_action == 'unlock':
            self._unlocked = True; self._last_activity = time.monotonic(); self.home()
        self._bio_callback = None

    def _biometric_error(self, code, message):
        # Android codes 10 and 13 are user cancellation / negative-button choice.
        if code not in (10, 13, 5):
            self.msg('تعذر التحقق بالبصمة. استخدم كلمة المرور. ' + message)
        self._bio_callback = None

    def security_page(self, *_):
        if not self._unlocked:
            self.show_lock_screen(); return
        self.page('الحماية وكلمة المرور')
        self.root_box.add_widget(self.label('قفل تلقائي بعد 5 دقائق من عدم الاستخدام، وكذلك عند مغادرة التطبيق.', 13, GRAY, dp(48)))
        current = self.field('كلمة المرور الحالية'); current.password = True
        new = self.field('كلمة المرور الجديدة — 6 أحرف أو أرقام على الأقل'); new.password = True
        confirm = self.field('تأكيد كلمة المرور الجديدة'); confirm.password = True
        for item in (current, new, confirm): self.root_box.add_widget(item)
        def change(*_):
            if not self._verify_password(self.value(current)):
                self.msg('كلمة المرور الحالية غير صحيحة'); return
            a, b = self.value(new), self.value(confirm)
            if len(a) < 6:
                self.msg('كلمة المرور الجديدة قصيرة؛ الحد الأدنى 6 أحرف أو أرقام'); return
            if a != b:
                self.msg('تأكيد كلمة المرور غير مطابق'); return
            self._store_password(a)
            current.text = ''; new.text = ''; confirm.text = ''
            self.msg('تم تغيير كلمة المرور بنجاح')
        self.root_box.add_widget(self.button('تغيير كلمة المرور', change, GREEN, WHITE))
        enabled = self._setting('biometric_enabled', '0') == '1'
        if enabled:
            self.root_box.add_widget(self.button('إيقاف فتح البرنامج بالبصمة', lambda *_: self._disable_biometric(), RED, WHITE))
        else:
            self.root_box.add_widget(self.button('تفعيل البصمة (سيطلب تأكيدها)', lambda *_: self._request_biometric('enable'), GOLD, NAVY))
        self.root_box.add_widget(self.label('إذا لم تتوفر بصمة مسجلة أو كان الجهاز لا يدعمها، استخدم كلمة المرور.', 12, GRAY, dp(48)))

    def _disable_biometric(self):
        self._save_setting('biometric_enabled', '0')
        self.security_page()
        self.msg('تم إيقاف فتح البرنامج بالبصمة. كلمة المرور ما زالت فعالة.')

    def connect(self):
        db=sqlite3.connect(self.db_path, timeout=20)
        db.execute('PRAGMA foreign_keys=ON'); db.execute('PRAGMA journal_mode=WAL')
        return db

    @contextmanager
    def db_session(self):
        db=self.connect()
        try:
            yield db
            db.commit()
        except Exception:
            db.rollback()
            raise
        finally:
            db.close()

    def init_db(self):
        db=self.connect(); c=db.cursor()
        c.executescript('''
        CREATE TABLE IF NOT EXISTS customers(id INTEGER PRIMARY KEY, name TEXT NOT NULL, phone TEXT DEFAULT '');
        CREATE TABLE IF NOT EXISTS entries(
          id INTEGER PRIMARY KEY, customer_id INTEGER NOT NULL REFERENCES customers(id),
          kind TEXT NOT NULL CHECK(kind IN ('قبض','دفع')),
          amount REAL NOT NULL CHECK(amount>0), currency TEXT NOT NULL CHECK(currency IN ('USD','EUR')),
          note TEXT DEFAULT '', created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS customer_transfers(
          id INTEGER PRIMARY KEY, sender_id INTEGER NOT NULL REFERENCES customers(id),
          receiver_id INTEGER NOT NULL REFERENCES customers(id), sender_amount REAL NOT NULL CHECK(sender_amount>0),
          sender_currency TEXT NOT NULL CHECK(sender_currency IN ('USD','EUR')),
          receiver_amount REAL NOT NULL CHECK(receiver_amount>0), receiver_currency TEXT NOT NULL CHECK(receiver_currency IN ('USD','EUR')),
          fee_sender REAL NOT NULL DEFAULT 0, fee_receiver REAL NOT NULL DEFAULT 0,
          fee_sender_direction TEXT NOT NULL DEFAULT 'عليه', fee_receiver_direction TEXT NOT NULL DEFAULT 'عليه',
          rate REAL NOT NULL CHECK(rate>0), profit_usd REAL NOT NULL, note TEXT DEFAULT '', created_at TEXT NOT NULL,
          CHECK(sender_id<>receiver_id));
        CREATE TABLE IF NOT EXISTS internal_transfers(
          id INTEGER PRIMARY KEY, sender_id INTEGER NOT NULL REFERENCES customers(id),
          sender_amount REAL NOT NULL CHECK(sender_amount>0), sender_currency TEXT NOT NULL CHECK(sender_currency IN ('USD','EUR')),
          delivery_amount REAL NOT NULL CHECK(delivery_amount>0), delivery_currency TEXT NOT NULL CHECK(delivery_currency IN ('USD','EUR')),
          fee REAL NOT NULL DEFAULT 0, beneficiary TEXT NOT NULL, rate REAL NOT NULL CHECK(rate>0),
          profit_usd REAL NOT NULL, status TEXT NOT NULL DEFAULT 'pending' CHECK(status IN ('pending','delivered','cancelled')),
          delivered_at TEXT, note TEXT DEFAULT '', created_at TEXT NOT NULL);
        CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT NOT NULL);
        INSERT OR IGNORE INTO settings(key,value) VALUES('eur_usd','1.10');
        CREATE INDEX IF NOT EXISTS idx_entries_customer ON entries(customer_id,currency);
        CREATE INDEX IF NOT EXISTS idx_internal_status ON internal_transfers(status);
        ''')
        # Permanently remove the old opening-balance feature and its records.
        # Rebuild legacy entries tables so only receipts and payments are allowed.
        schema = db.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name='entries'").fetchone()
        if schema and ('افتتاحي لنا' in (schema[0] or '') or 'افتتاحي علينا' in (schema[0] or '')):
            db.execute('DROP INDEX IF EXISTS idx_entries_customer')
            db.execute('ALTER TABLE entries RENAME TO entries_legacy_opening')
            db.execute("""CREATE TABLE entries(
              id INTEGER PRIMARY KEY, customer_id INTEGER NOT NULL REFERENCES customers(id),
              kind TEXT NOT NULL CHECK(kind IN ('قبض','دفع')),
              amount REAL NOT NULL CHECK(amount>0), currency TEXT NOT NULL CHECK(currency IN ('USD','EUR')),
              note TEXT DEFAULT '', created_at TEXT NOT NULL)""")
            db.execute("""INSERT INTO entries(id,customer_id,kind,amount,currency,note,created_at)
                         SELECT id,customer_id,kind,amount,currency,note,created_at
                         FROM entries_legacy_opening WHERE kind IN ('قبض','دفع')""")
            db.execute('DROP TABLE entries_legacy_opening')
            db.execute('CREATE INDEX idx_entries_customer ON entries(customer_id,currency)')
        db.commit(); db.close()

    def rate(self):
        with self.db_session() as db:
            row=db.execute("SELECT value FROM settings WHERE key='eur_usd'").fetchone()
        try: v=float(row[0]); return v if v>0 else 1.10
        except Exception: return 1.10

    @staticmethod
    def usd(amount,currency,rate): return float(amount) if currency=='USD' else float(amount)*float(rate)

    def set_bg(self,w,color):
        with w.canvas.before:
            Color(*color); rect=Rectangle(pos=w.pos,size=w.size)
        w.bind(pos=lambda o,v:setattr(rect,'pos',v), size=lambda o,v:setattr(rect,'size',v))

    def fk(self): return {'font_name':FONT} if FONT else {}
    def label(self,text,size=16,color=DARK,height=dp(40)):
        x=Label(text=ar(text),font_size=sp(size),color=color,size_hint_y=None,height=height,
                halign='center',valign='middle',**self.fk())
        x.bind(size=lambda o,v:setattr(o,'text_size',v)); return x
    def button(self,text,cb,color=SILVER,tc=NAVY,height=dp(52)):
        b=Button(text=ar(text),font_size=sp(16),color=tc,background_normal='',background_down='',
                 background_color=color,size_hint_y=None,height=height,**self.fk())
        b.bind(on_press=cb); return b
    def field(self,hint,number=False):
        if number:
            return NumericTextInput(hint_text=ar(hint),multiline=False,
                font_size=sp(17),size_hint_y=None,height=dp(48),foreground_color=DARK,
                background_normal='',background_active='',background_color=WHITE,cursor_color=NAVY,
                hint_text_color=GRAY,padding=[dp(10),dp(10)],halign='right',**self.fk())
        cls=ArabicTextInput if FONT else TextInput
        return cls(hint_text=ar(hint),multiline=False,
            font_size=sp(17),size_hint_y=None,height=dp(48),foreground_color=DARK,
            background_normal='',background_active='',background_color=WHITE,cursor_color=NAVY,
            hint_text_color=GRAY,padding=[dp(10),dp(10)],halign='right',**self.fk())
    @staticmethod
    def value(field):
        if isinstance(field, NumericTextInput):
            return field.normalize(field.text)
        return field.raw_text() if isinstance(field,ArabicTextInput) else field.text
    def spin(self,value='USD',values=CURRENCIES):
        return Spinner(text=value,values=values,option_cls=ArabicSpinnerOption,size_hint_y=None,
                       height=dp(44),font_size=sp(16),color=NAVY,**self.fk())
    def clear(self): self.root_box.clear_widgets()
    def header(self,title):
        bar=BoxLayout(size_hint_y=None,height=dp(54),spacing=dp(6),padding=dp(5)); self.set_bg(bar,NAVY)
        bar.add_widget(self.label(title,19,WHITE,dp(42)))
        bar.add_widget(self.button('الرئيسية',lambda *_:self.home(),SILVER,NAVY,dp(42)))
        self.root_box.add_widget(bar)
    def page(self,title): self.clear(); self.header(title)
    def scroll(self):
        s=ScrollView(do_scroll_x=False); g=GridLayout(cols=1,spacing=dp(5),padding=dp(3),size_hint_y=None)
        g.bind(minimum_height=g.setter('height')); s.add_widget(g); return s,g
    def popup(self,content,h=.88):
        # Make ordinary forms scrollable; nested form scroll areas keep their own
        # scrolling. Focused inputs are scrolled into view automatically.
        self.set_bg(content, WHITE)
        scrolls=[]
        def collect(widget):
            if isinstance(widget, ScrollView):
                scrolls.append(widget)
            for child in widget.children:
                collect(child)
        collect(content)
        if not any(isinstance(child, ScrollView) for child in content.children):
            content.size_hint_y=None
            content.bind(minimum_height=content.setter('height'))
            viewport=ScrollView(do_scroll_x=False, bar_width=dp(4),
                                scroll_type=['bars','content'])
            viewport.add_widget(content)
            popup_content=viewport
            scrolls.append(viewport)
        else:
            popup_content=content
        def bind_focus(widget):
            if isinstance(widget, TextInput):
                parent=widget.parent
                while parent is not None and not isinstance(parent, ScrollView):
                    parent=parent.parent
                if parent is not None:
                    widget.bind(focus=lambda field, focused, sv=parent:
                                Clock.schedule_once(lambda _dt: sv.scroll_to(field, padding=dp(12), animate=False), .12) if focused else None)
            for child in widget.children:
                bind_focus(child)
        bind_focus(content)
        p=Popup(title='',content=popup_content,size_hint=(.95,min(h,.88)),
                background='atlas://data/images/defaulttheme/modalview-background',
                background_color=WHITE,separator_color=GOLD,
                auto_dismiss=False)
        p.open()
        return p

    def msg(self,text):
        box=BoxLayout(orientation='vertical',padding=dp(12),spacing=dp(8))
        box.add_widget(self.label(text,17,DARK,dp(82)))
        popup_ref={'value':None}
        ok=self.button('حسناً',lambda *_:popup_ref['value'].dismiss(),GREEN,WHITE,dp(48))
        box.add_widget(ok)
        popup_ref['value']=self.popup(box,.36)

    def confirm(self,text,yes):
        box=BoxLayout(orientation='vertical',padding=dp(12),spacing=dp(10))
        box.add_widget(self.label(text,17,DARK,dp(78)))
        row=BoxLayout(spacing=dp(8),size_hint_y=None,height=dp(50))
        popup_ref={'value':None}
        def accept(*_):
            popup_ref['value'].dismiss()
            yes()
        row.add_widget(self.button('تأكيد',accept,RED,WHITE,dp(48)))
        row.add_widget(self.button('إلغاء',lambda *_:popup_ref['value'].dismiss(),SILVER,NAVY,dp(48)))
        box.add_widget(row)
        popup_ref['value']=self.popup(box,.40)
    def customers(self):
        with self.db_session() as db: return db.execute('SELECT id,name FROM customers ORDER BY name').fetchall()
    def balance(self,cid,cur,db=None):
        own=db is None; db=db or self.connect()
        r=db.execute('''SELECT
          COALESCE(SUM(CASE WHEN kind='دفع' THEN amount WHEN kind='قبض' THEN -amount ELSE 0 END),0)
          FROM entries WHERE customer_id=? AND currency=?''',(cid,cur)).fetchone()[0]
        sent=db.execute('SELECT COALESCE(SUM(sender_amount),0) FROM customer_transfers WHERE sender_id=? AND sender_currency=?',(cid,cur)).fetchone()[0]
        got=db.execute('SELECT COALESCE(SUM(receiver_amount),0) FROM customer_transfers WHERE receiver_id=? AND receiver_currency=?',(cid,cur)).fetchone()[0]
        fees1=db.execute('SELECT COALESCE(SUM(fee_sender * CASE fee_sender_direction WHEN \'عليه\' THEN 1 ELSE -1 END),0) FROM customer_transfers WHERE sender_id=? AND sender_currency=?',(cid,cur)).fetchone()[0]
        fees2=db.execute('SELECT COALESCE(SUM(fee_receiver * CASE fee_receiver_direction WHEN \'عليه\' THEN 1 ELSE -1 END),0) FROM customer_transfers WHERE receiver_id=? AND receiver_currency=?',(cid,cur)).fetchone()[0]
        internal=db.execute("SELECT COALESCE(SUM(sender_amount+fee),0) FROM internal_transfers WHERE sender_id=? AND sender_currency=? AND status<>'cancelled'",(cid,cur)).fetchone()[0]
        result=float(r or 0)+float(sent or 0)-float(got or 0)+float(fees1 or 0)+float(fees2 or 0)+float(internal or 0)
        if own: db.close()
        return result
    def cash(self,cur,db=None):
        own=db is None; db=db or self.connect()
        entries=db.execute("SELECT COALESCE(SUM(CASE WHEN kind='قبض' THEN amount WHEN kind='دفع' THEN -amount ELSE 0 END),0) FROM entries WHERE currency=?",(cur,)).fetchone()[0]
        delivered=db.execute("SELECT COALESCE(SUM(delivery_amount),0) FROM internal_transfers WHERE delivery_currency=? AND status='delivered'",(cur,)).fetchone()[0]
        value=float(entries or 0)-float(delivered or 0)
        if own: db.close()
        return value

    def customer_balance_without_internal(self,cid,cur,db):
        'Customer-to-customer ledger balance; excludes external/internal remittances.'
        entries=db.execute('''SELECT COALESCE(SUM(
            CASE WHEN kind='دفع' THEN amount WHEN kind='قبض' THEN -amount ELSE 0 END),0)
            FROM entries WHERE customer_id=? AND currency=?''',(cid,cur)).fetchone()[0]
        sent=db.execute('SELECT COALESCE(SUM(sender_amount),0) FROM customer_transfers WHERE sender_id=? AND sender_currency=?',(cid,cur)).fetchone()[0]
        got=db.execute('SELECT COALESCE(SUM(receiver_amount),0) FROM customer_transfers WHERE receiver_id=? AND receiver_currency=?',(cid,cur)).fetchone()[0]
        fees1=db.execute('''SELECT COALESCE(SUM(fee_sender *
            CASE fee_sender_direction WHEN 'عليه' THEN 1 ELSE -1 END),0)
            FROM customer_transfers WHERE sender_id=? AND sender_currency=?''',(cid,cur)).fetchone()[0]
        fees2=db.execute('''SELECT COALESCE(SUM(fee_receiver *
            CASE fee_receiver_direction WHEN 'عليه' THEN 1 ELSE -1 END),0)
            FROM customer_transfers WHERE receiver_id=? AND receiver_currency=?''',(cid,cur)).fetchone()[0]
        return float(entries or 0)+float(sent or 0)-float(got or 0)+float(fees1 or 0)+float(fees2 or 0)

    def base_totals(self):
        'Aggregate receivables/payables strictly between registered customers.'
        totals={'USD':{'receivable':0.0,'payable':0.0},
                'EUR':{'receivable':0.0,'payable':0.0}}
        with self.db_session() as db:
            ids=[r[0] for r in db.execute('SELECT id FROM customers').fetchall()]
            for cid in ids:
                for cur in CURRENCIES:
                    amount=self.customer_balance_without_internal(cid,cur,db)
                    if amount>0:
                        totals[cur]['receivable']+=amount
                    elif amount<0:
                        totals[cur]['payable']+=-amount
        rate=self.rate()
        receivable_usd=totals['USD']['receivable']+totals['EUR']['receivable']*rate
        payable_usd=totals['USD']['payable']+totals['EUR']['payable']*rate
        return totals,rate,receivable_usd,payable_usd,receivable_usd-payable_usd

    def base_cashbox_page(self,*_):
        self.page('صندوق الأساس')
        totals,rate,receivable,payable,net=self.base_totals()
        self.root_box.add_widget(self.label('أرصدة العملاء فقط — دون الصندوق المحلي والحوالات الداخلية',12,GRAY,dp(42)))
        self.root_box.add_widget(self.label('ما لنا عند العملاء',18,GREEN,dp(38)))
        self.root_box.add_widget(self.label(f"USD: {totals['USD']['receivable']:,.2f}",17,GREEN,dp(42)))
        self.root_box.add_widget(self.label(f"EUR: {totals['EUR']['receivable']:,.2f}",17,GREEN,dp(42)))
        self.root_box.add_widget(self.label('ما علينا للعملاء',18,RED,dp(38)))
        self.root_box.add_widget(self.label(f"USD: {totals['USD']['payable']:,.2f}",17,RED,dp(42)))
        self.root_box.add_widget(self.label(f"EUR: {totals['EUR']['payable']:,.2f}",17,RED,dp(42)))
        self.root_box.add_widget(self.label(f'سعر اليورو المنشور: 1 EUR = {rate:,.6f} USD',14,NAVY,dp(40)))
        self.root_box.add_widget(self.label(f'إجمالي ما لنا بعد التقويم: {receivable:,.2f} USD',15,GREEN,dp(46)))
        self.root_box.add_widget(self.label(f'إجمالي ما علينا بعد التقويم: {payable:,.2f} USD',15,RED,dp(46)))
        self.root_box.add_widget(self.label(f'صافي صندوق الأساس: {net:,.2f} USD',21,NAVY,dp(62)))

    def home_item(self,title,icon_name,callback):
        card=BoxLayout(orientation='vertical',spacing=dp(2),padding=dp(2),
                       size_hint_y=None,height=dp(112))
        # Every dashboard item receives its own Kivy vector icon.
        # No emoji fonts or external PNG files are required.
        if icon_name == 'cashbox':
            icon_widget = CashboxIcon(size_hint=(1, None), height=dp(61))
        else:
            icon_widget = HomeMenuIcon(
                icon_name, size_hint=(1, None), height=dp(61)
            )
        card.add_widget(icon_widget)
        card.add_widget(self.button(title,callback,SILVER,NAVY,dp(47)))
        return card

    def toggle_theme(self,*_):
        global NAVY,GREEN,GOLD,LIGHT,WHITE,DARK,SILVER,RED,GRAY
        self.dark_mode=not self.dark_mode
        if self.dark_mode:
            NAVY=(.78,.82,.72,1); GREEN=(.28,.48,.32,1); GOLD=(.78,.62,.30,1)
            LIGHT=(.07,.09,.07,1); WHITE=(.14,.17,.14,1); DARK=(.93,.91,.84,1)
            SILVER=(.20,.24,.19,1); RED=(.82,.34,.29,1); GRAY=(.68,.70,.62,1)
        else:
            NAVY=(.10,.16,.11,1); GREEN=(.18,.39,.25,1); GOLD=(.72,.56,.24,1)
            LIGHT=(.97,.95,.88,1); WHITE=(1,.99,.94,1); DARK=(.16,.18,.13,1)
            SILVER=(.91,.88,.78,1); RED=(.66,.22,.18,1); GRAY=(.43,.45,.38,1)
        Window.clearcolor=LIGHT
        self.set_bg(self.root_box,LIGHT)
        self.home()

    def home(self,*_):
        self.clear(); top=BoxLayout(orientation='horizontal',size_hint_y=None,height=dp(88),padding=dp(5),spacing=dp(5)); self.set_bg(top,NAVY)
        brand=BoxLayout(orientation='vertical')
        brand.add_widget(self.label('boodes',25,WHITE,dp(45))); brand.add_widget(self.label('نظام محاسبة — النسخة النظيفة',13,SILVER,dp(25)))
        top.add_widget(brand); top.add_widget(self.button('الوضع الداكن' if not self.dark_mode else 'الوضع الفاتح',self.toggle_theme,SILVER,NAVY,dp(44)))
        self.root_box.add_widget(top); self.root_box.add_widget(self.label('لوحة التحكم',18,NAVY,dp(32)))
        s=ScrollView(do_scroll_x=False)
        grid=GridLayout(cols=2,spacing=dp(7),padding=dp(3),size_hint_y=None)
        grid.bind(minimum_height=grid.setter('height'))
        items=[('الصندوق المحلي','cashbox',self.cash_page),('صندوق الأساس','base',self.base_cashbox_page),('سجل العملاء','customers',self.customers_page),
          ('سند قبض','receipt',lambda *_:self.entry_form('قبض')),
          ('سند دفع','payment',lambda *_:self.entry_form('دفع')),('سجل سندات القبض والدفع','transfer_history',self.entry_history),
          ('تحويل بين العملاء','customer_transfer',self.transfer_form),('سجل التحويلات','transfer_history',self.transfer_list),
          ('حوالة داخلية','internal_transfer',self.internal_form),('الحوالات المعلقة','pending_transfers',self.pending_page),
          ('أسعار العملات','rates',self.rates_page),('الأرباح والخسائر','reports',self.reports),
          ('نسخ احتياطي','backup',self.backup),('تصدير Excel','excel_export',self.export_excel),
          ('الحماية وكلمة المرور','security',self.security_page)]
        for title,icon,fn in items: grid.add_widget(self.home_item(title,icon,fn))
        s.add_widget(grid); self.root_box.add_widget(s)

    def cash_page(self,*_):
        self.page('الصندوق المحلي')
        for cur in CURRENCIES: self.root_box.add_widget(self.label(f'{cur}: {self.cash(cur):,.2f}',21,GREEN,dp(48)))
        self.root_box.add_widget(self.label('الرصيد ناتج عن سندات القبض والدفع والحوالات التي تم تسليمها فقط.',12,GRAY,dp(50)))

    def customers_page(self,*_):
        self.page('سجل العملاء'); self.root_box.add_widget(self.button('إضافة عميل',self.customer_form,GREEN,WHITE))
        s,g=self.scroll()
        for cid,name in self.customers():
            card=BoxLayout(orientation='vertical',size_hint_y=None,height=dp(104),spacing=dp(2),padding=dp(3))
            card.add_widget(self.button(name,lambda _b,c=cid:self.customer_details(c),SILVER,NAVY,dp(42)))
            balances=BoxLayout(size_hint_y=None,height=dp(38),spacing=dp(4))
            for cur in CURRENCIES:
                amount=self.balance(cid,cur)
                # Positive = لنا (red); negative = علينا (green).
                status='لنا' if amount>0 else ('علينا' if amount<0 else 'متوازن')
                color=RED if amount>0 else (GREEN if amount<0 else GRAY)
                balances.add_widget(self.label(f'{cur}: {abs(amount):,.2f} {status}',12,color,dp(36)))
            card.add_widget(balances); g.add_widget(card)
        self.root_box.add_widget(s)
    def customer_form(self,*_,cid=None):
        name=self.field('اسم العميل'); phone=self.field('رقم الهاتف (اختياري)')
        if cid:
            with self.db_session() as db: r=db.execute('SELECT name,phone FROM customers WHERE id=?',(cid,)).fetchone()
            if r:
                name.set_raw_text(r[0]) if isinstance(name,ArabicTextInput) else setattr(name,'text',r[0])
                phone.set_raw_text(r[1] or '') if isinstance(phone,ArabicTextInput) else setattr(phone,'text',r[1] or '')
        box=BoxLayout(orientation='vertical',padding=dp(10),spacing=dp(7)); box.add_widget(name); box.add_widget(phone)
        p=self.popup(box,.48)
        def save(*_):
            n=self.value(name).strip()
            if not n: self.msg('أدخل اسم العميل'); return
            with self.db_session() as db:
                if cid: db.execute('UPDATE customers SET name=?,phone=? WHERE id=?',(n,self.value(phone).strip(),cid))
                else: db.execute('INSERT INTO customers(name,phone) VALUES(?,?)',(n,self.value(phone).strip()))
            p.dismiss(); self.customers_page()
        box.add_widget(self.button('حفظ',save,GREEN,WHITE))
    def customer_details(self,cid):
        with self.db_session() as db:
            r=db.execute('SELECT name,phone FROM customers WHERE id=?',(cid,)).fetchone()
        if not r: self.msg('العميل غير موجود'); return
        self.page('بيانات العميل'); self.root_box.add_widget(self.label(r[0],22,NAVY,dp(44)))
        if r[1]: self.root_box.add_widget(self.label(r[1],13,GRAY,dp(30)))
        for cur in CURRENCIES:
            amount=self.balance(cid,cur)
            status='لنا' if amount>0 else ('علينا' if amount<0 else 'متوازن')
            color=RED if amount>0 else (GREEN if amount<0 else GRAY)
            self.root_box.add_widget(self.label(f'رصيد {cur}: {abs(amount):,.2f} {status}',17,color,dp(40)))
        self.root_box.add_widget(self.button('تعديل بيانات العميل',lambda *_:self.customer_form(cid=cid)))
        self.root_box.add_widget(self.label('سجل حركات العميل',16,NAVY,dp(36)))
        s,g=self.scroll(); ledger=[]
        with self.db_session() as db:
            entries=db.execute("SELECT id,kind,amount,currency,note,created_at FROM entries WHERE customer_id=? ORDER BY id DESC",(cid,)).fetchall()
            transfers=db.execute("SELECT t.id,a.name,b.name,t.sender_id,t.sender_amount,t.sender_currency,t.receiver_amount,t.receiver_currency,t.profit_usd,t.created_at FROM customer_transfers t JOIN customers a ON a.id=t.sender_id JOIN customers b ON b.id=t.receiver_id WHERE t.sender_id=? OR t.receiver_id=? ORDER BY t.id DESC",(cid,cid)).fetchall()
            internals=db.execute("SELECT id,sender_amount,sender_currency,delivery_amount,delivery_currency,status,beneficiary,created_at FROM internal_transfers WHERE sender_id=? ORDER BY id DESC",(cid,)).fetchall()
        for x in entries:
            ledger.append((x[5], 'entry', x[0], f'سند {x[1]}: {x[2]:g} {x[3]}'+(f' | {x[4]}' if x[4] else ''), GREEN if x[1]=='قبض' else RED))
        for x in transfers:
            role='مرسل' if x[3]==cid else 'مستفيد'
            ledger.append((x[9], 'transfer', x[0], f'تحويل بين العملاء ({role}): {x[1]} → {x[2]} | {x[4]:g} {x[5]} إلى {x[6]:g} {x[7]} | الربح {x[8]:.2f} USD', DARK))
        for x in internals:
            ledger.append((x[7], 'internal', x[0], f'حوالة إلى {x[6]}: {x[1]:g} {x[2]} | تسليم {x[3]:g} {x[4]} | {x[5]}', DARK))
        ledger.sort(key=lambda item:item[0],reverse=True)
        if not ledger: g.add_widget(self.label('لا توجد حركات مسجلة لهذا العميل',13,GRAY,dp(42)))
        for when,kind,record_id,description,color in ledger:
            item=BoxLayout(orientation='vertical',size_hint_y=None,height=dp(88),spacing=dp(2),padding=dp(2))
            item.add_widget(self.label(description,12,color,dp(34)))
            item.add_widget(self.label(when,10,GRAY,dp(18)))
            actions=BoxLayout(size_hint_y=None,height=dp(32),spacing=dp(5))
            if kind=='entry':
                actions.add_widget(self.button('تعديل',lambda *_ ,i=record_id,k=description:self.entry_form(self._entry_kind(i),edit_id=i),height=dp(31)))
                actions.add_widget(self.button('حذف',lambda *_ ,i=record_id:self.delete_entry_from_customer(i,cid),RED,WHITE,dp(31)))
            elif kind=='transfer':
                actions.add_widget(self.button('تعديل',lambda *_ ,i=record_id:self.transfer_form(edit_id=i),height=dp(31)))
                actions.add_widget(self.button('حذف',lambda *_ ,i=record_id:self.delete_transfer_from_customer(i,cid),RED,WHITE,dp(31)))
            else:
                with self.db_session() as db:
                    state=db.execute('SELECT status FROM internal_transfers WHERE id=?',(record_id,)).fetchone()
                if state and state[0]!='cancelled':
                    actions.add_widget(self.button('تعديل',lambda *_ ,i=record_id:self.internal_form(edit_id=i),height=dp(31)))
                actions.add_widget(self.button('حذف',lambda *_ ,i=record_id:self.delete_internal_from_customer(i,cid),RED,WHITE,dp(31)))
            item.add_widget(actions); g.add_widget(item)
        self.root_box.add_widget(s)

    def _entry_kind(self,entry_id):
        with self.db_session() as db:
            row=db.execute('SELECT kind FROM entries WHERE id=?',(entry_id,)).fetchone()
        return row[0] if row else 'قبض'

    def delete_entry_from_customer(self,entry_id,cid):
        def done():
            with self.db_session() as db: db.execute("DELETE FROM entries WHERE id=? AND kind IN ('قبض','دفع')",(entry_id,))
            self.customer_details(cid); self.msg('تم حذف السند وعكس أثره على رصيد العميل والصندوق')
        self.confirm('حذف هذا السند؟ سيتم عكس أثره المحاسبي.',done)

    def delete_transfer_from_customer(self,transfer_id,cid):
        def done():
            with self.db_session() as db: db.execute('DELETE FROM customer_transfers WHERE id=?',(transfer_id,))
            self.customer_details(cid); self.msg('تم حذف التحويل وعكس أثره على أرصدة العميلين')
        self.confirm('حذف هذا التحويل؟ سيتم عكس أثره على أرصدة العميلين.',done)

    def delete_internal_from_customer(self,transfer_id,cid):
        def done():
            with self.db_session() as db: db.execute('DELETE FROM internal_transfers WHERE id=?',(transfer_id,))
            self.customer_details(cid); self.msg('تم حذف الحوالة وعكس أثرها على رصيد العميل والصندوق المحلي إن كانت مسلّمة')
        self.confirm('حذف هذه الحوالة؟ إذا كانت مسلّمة سيُعكس خصم الصندوق المحلي أيضاً.',done)

    def customer_spinner(self,selected=None):
        rows=self.customers()
        # Use the exact rendered option as the lookup key; never infer an ID from its visual order.
        labels=[]; mp={}
        for cid,name in rows:
            shown=ar(f'{name}  (#{cid})')
            labels.append(shown); mp[shown]=cid
        spn=self.spin(labels[0] if labels else '',labels); spn.disabled=not labels
        if selected is not None:
            chosen=next((k for k,v in mp.items() if v==selected),None)
            if chosen is not None: spn.text=chosen
        return spn,mp

    def entry_form(self,kind,edit_id=None):
        rows=self.customers()
        if not rows: self.msg('أضف عميلاً أولاً'); return
        if edit_id is not None:
            with self.db_session() as db:
                old=db.execute("SELECT customer_id,kind,amount,currency,note FROM entries WHERE id=?",(edit_id,)).fetchone()
            if not old or old[1] not in ('قبض','دفع'):
                self.msg('السند غير موجود أو لا يمكن تعديله'); return
            kind=old[1]
        else: old=None
        who,mp=self.customer_spinner(old[0] if old else None)
        amount=self.field('المبلغ',True); cur=self.spin(); note=self.field('ملاحظات')
        if old:
            amount.text=str(old[2]); cur.text=old[3]
            note.set_raw_text(old[4] or '') if isinstance(note,ArabicTextInput) else setattr(note,'text',old[4] or '')
        box=BoxLayout(orientation='vertical',padding=dp(9),spacing=dp(5))
        for w in (self.label('تعديل سند '+kind if edit_id else 'سند '+kind,18,NAVY,dp(32)),who,amount,cur,note): box.add_widget(w)
        p=self.popup(box,.64)
        def save(*_):
            try:
                cid=mp[who.text]; a=float(amount.text)
                if a<=0 or cur.text not in CURRENCIES: raise ValueError
            except Exception: self.msg('تحقق من العميل والمبلغ'); return
            with self.db_session() as db:
                if edit_id:
                    db.execute("UPDATE entries SET customer_id=?,amount=?,currency=?,note=? WHERE id=? AND kind IN ('قبض','دفع')",
                               (cid,a,cur.text,self.value(note).strip(),edit_id))
                else:
                    db.execute('INSERT INTO entries(customer_id,kind,amount,currency,note,created_at) VALUES(?,?,?,?,?,?)',
                               (cid,kind,a,cur.text,self.value(note).strip(),stamp()))
            p.dismiss(); self.entry_history(); self.msg('تم تعديل السند' if edit_id else 'تم حفظ السند')
        box.add_widget(self.button('حفظ التعديلات' if edit_id else 'حفظ السند',save,GREEN,WHITE))

    def entry_history(self,*_):
        self.page('سجل سندات القبض والدفع'); s,g=self.scroll()
        with self.db_session() as db:
            rows=db.execute("SELECT e.id,c.name,e.kind,e.amount,e.currency,e.note,e.created_at FROM entries e JOIN customers c ON c.id=e.customer_id WHERE e.kind IN ('قبض','دفع') ORDER BY e.id DESC").fetchall()
        if not rows: g.add_widget(self.label('لا توجد سندات قبض أو دفع بعد',14,GRAY,dp(45)))
        for r in rows:
            box=BoxLayout(orientation='vertical',size_hint_y=None,height=dp(100),spacing=dp(2))
            box.add_widget(self.label(f'العميل: {r[1]} | النوع: {r[2]}',14,NAVY,dp(28)))
            box.add_widget(self.label(f'المبلغ: {r[3]:g} {r[4]} | {r[6]}',12,DARK,dp(25)))
            if r[5]: box.add_widget(self.label(f'ملاحظات: {r[5]}',11,GRAY,dp(22)))
            row=BoxLayout(size_hint_y=None,height=dp(36),spacing=dp(5))
            row.add_widget(self.button('تعديل',lambda *_ ,i=r[0],k=r[2]:self.entry_form(k,edit_id=i),height=dp(34)))
            row.add_widget(self.button('حذف',lambda *_ ,i=r[0]:self.delete_entry(i),RED,WHITE,dp(34)))
            box.add_widget(row); g.add_widget(box)
        self.root_box.add_widget(s)

    def delete_entry(self,entry_id):
        def remove():
            with self.db_session() as db:
                cur=db.execute("DELETE FROM entries WHERE id=? AND kind IN ('قبض','دفع')",(entry_id,))
                if cur.rowcount!=1: raise ValueError('السند غير موجود')
            self.entry_history(); self.msg('تم حذف السند وعكس أثره على رصيد العميل والصندوق المحلي')
        self.confirm('هل تريد حذف هذا السند؟ سيتم عكس أثره المحاسبي.',remove)

    def rates_page(self,*_):
        self.page('أسعار العملات'); f=self.field('1 EUR = ? USD',True); f.text=str(self.rate())
        self.root_box.add_widget(self.label('السعر الجديد يُستخدم للعمليات القادمة فقط.',13,GRAY,dp(36))); self.root_box.add_widget(f)
        def save(*_):
            try: v=float(f.text); assert v>0
            except Exception: self.msg('أدخل سعراً أكبر من صفر'); return
            with self.db_session() as db: db.execute("INSERT INTO settings(key,value) VALUES('eur_usd',?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",(str(v),))
            self.msg('تم حفظ السعر')
        self.root_box.add_widget(self.button('حفظ السعر',save,GREEN,WHITE))

    def transfer_form(self,*_,edit_id=None):
        rows=self.customers()
        if len(rows)<2: self.msg('يلزم وجود عميلين على الأقل'); return
        s1,m1=self.customer_spinner(); s2,m2=self.customer_spinner()
        a1=self.field('المبلغ على المرسل',True); c1=self.spin(); a2=self.field('المبلغ للمستفيد',True); c2=self.spin()
        f1=self.field('أجور المرسل (اختياري)',True); d1=self.spin(ar('عليه'),(ar('عليه'),ar('له')))
        f2=self.field('أجور المستفيد (اختياري)',True); d2=self.spin(ar('عليه'),(ar('عليه'),ar('له')))
        rate=self.field('سعر EUR/USD لهذه العملية',True); rate.text=str(self.rate()); note=self.field('ملاحظات')
        if edit_id:
            with self.db_session() as db: old=db.execute('SELECT sender_id,receiver_id,sender_amount,sender_currency,receiver_amount,receiver_currency,fee_sender,fee_sender_direction,fee_receiver,fee_receiver_direction,rate,note FROM customer_transfers WHERE id=?',(edit_id,)).fetchone()
            if not old: self.msg('العملية غير موجودة'); return
            for spn,mp,cid in ((s1,m1,old[0]),(s2,m2,old[1])):
                spn.text=next((k for k,v in mp.items() if v==cid),spn.text)
            a1.text=str(old[2]); c1.text=old[3]; a2.text=str(old[4]); c2.text=old[5]; f1.text=str(old[6]); d1.text=ar(old[7]); f2.text=str(old[8]); d2.text=ar(old[9]); rate.text=str(old[10]); note.set_raw_text(old[11] or '') if isinstance(note,ArabicTextInput) else setattr(note,'text',old[11] or '')
        box=BoxLayout(orientation='vertical',padding=dp(8),spacing=dp(4)); scroll,items=self.scroll()
        for w in (self.label('المرسل',13),s1,self.label('مبلغ المرسل',13),a1,c1,self.label('المستفيد',13),s2,self.label('مبلغ المستفيد',13),a2,c2,f1,d1,f2,d2,rate,note): items.add_widget(w)
        box.add_widget(scroll); p=self.popup(box,.96)
        def save(*_):
            try:
                id1=m1[s1.text]; id2=m2[s2.text]; x=float(a1.text); y=float(a2.text); z=float(f1.text or 0); q=float(f2.text or 0); rr=float(rate.text)
                if id1==id2 or min(x,y,rr)<=0 or min(z,q)<0: raise ValueError
            except Exception: self.msg('تحقق من البيانات واختر عميلين مختلفين'); return
            profit=self.usd(x,c1.text,rr)-self.usd(y,c2.text,rr)+self.usd(z,c1.text,rr)*(1 if d1.text==ar('عليه') else -1)+self.usd(q,c2.text,rr)*(1 if d2.text==ar('عليه') else -1)
            vals=(id1,id2,x,c1.text,y,c2.text,z,q,('عليه' if d1.text==ar('عليه') else 'له'),('عليه' if d2.text==ar('عليه') else 'له'),rr,profit,self.value(note).strip())
            with self.db_session() as db:
                if edit_id: db.execute('UPDATE customer_transfers SET sender_id=?,receiver_id=?,sender_amount=?,sender_currency=?,receiver_amount=?,receiver_currency=?,fee_sender=?,fee_receiver=?,fee_sender_direction=?,fee_receiver_direction=?,rate=?,profit_usd=?,note=? WHERE id=?',vals+(edit_id,))
                else: db.execute('INSERT INTO customer_transfers(sender_id,receiver_id,sender_amount,sender_currency,receiver_amount,receiver_currency,fee_sender,fee_receiver,fee_sender_direction,fee_receiver_direction,rate,profit_usd,note,created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?)',vals+(stamp(),))
            p.dismiss(); self.transfer_list()
        box.add_widget(self.button('حفظ التحويل',save,GREEN,WHITE))

    def transfer_list(self,*_):
        self.page('سجل التحويلات'); s,g=self.scroll()
        with self.db_session() as db: rows=db.execute('SELECT t.id,a.name,b.name,t.sender_amount,t.sender_currency,t.receiver_amount,t.receiver_currency,t.profit_usd,t.created_at FROM customer_transfers t JOIN customers a ON a.id=t.sender_id JOIN customers b ON b.id=t.receiver_id ORDER BY t.id DESC').fetchall()
        for r in rows:
            box=BoxLayout(orientation='vertical',size_hint_y=None,height=dp(88),spacing=dp(2))
            box.add_widget(self.label(f'المرسل: {r[1]}  |  المستفيد: {r[2]}',14,NAVY,dp(27)))
            box.add_widget(self.label(f'{r[3]:g} {r[4]} → {r[5]:g} {r[6]} | الربح: {r[7]:.2f} USD',12,DARK,dp(25)))
            row=BoxLayout(size_hint_y=None,height=dp(35)); row.add_widget(self.button('تعديل',lambda *_ ,i=r[0]:self.transfer_form(edit_id=i),height=dp(34))); row.add_widget(self.button('حذف',lambda *_ ,i=r[0]:self.delete_transfer(i),RED,WHITE,dp(34))); box.add_widget(row); g.add_widget(box)
        self.root_box.add_widget(s)
    def delete_transfer(self,i):
        self.confirm('حذف التحويل وإلغاء أثره على أرصدة العملاء؟',lambda:self._delete_transfer(i))
    def _delete_transfer(self,i):
        with self.db_session() as db: db.execute('DELETE FROM customer_transfers WHERE id=?',(i,))
        self.transfer_list()

    def internal_form(self,*_,edit_id=None):
        rows=self.customers()
        if not rows: self.msg('أضف عميلاً أولاً'); return
        sender,mp=self.customer_spinner(); ben=self.field('اسم المستفيد'); a=self.field('المبلغ على المرسل',True); c=self.spin(); da=self.field('مبلغ التسليم الفعلي',True); dc=self.spin(); fee=self.field('أجور الحوالة',True); rate=self.field('سعر EUR/USD لهذه العملية',True); rate.text=str(self.rate()); note=self.field('ملاحظات')
        if edit_id:
            with self.db_session() as db: old=db.execute("SELECT sender_id,beneficiary,sender_amount,sender_currency,delivery_amount,delivery_currency,fee,rate,note,status FROM internal_transfers WHERE id=?",(edit_id,)).fetchone()
            if not old or old[9]=='cancelled': self.msg('لا يمكن تعديل حوالة ملغاة'); return
            sender.text=next((k for k,v in mp.items() if v==old[0]),sender.text); ben.set_raw_text(old[1]) if isinstance(ben,ArabicTextInput) else setattr(ben,'text',old[1]); a.text=str(old[2]); c.text=old[3]; da.text=str(old[4]); dc.text=old[5]; fee.text=str(old[6]); rate.text=str(old[7]); note.set_raw_text(old[8] or '') if isinstance(note,ArabicTextInput) else setattr(note,'text',old[8] or '')
        box=BoxLayout(orientation='vertical',padding=dp(8),spacing=dp(4)); scroll,items=self.scroll()
        for w in (sender,ben,a,c,da,dc,fee,rate,note): items.add_widget(w)
        box.add_widget(scroll); box.add_widget(self.label('لا يُخصم مبلغ التسليم من الصندوق إلا عند تأكيد التسليم.',12,GOLD,dp(28))); p=self.popup(box,.95)
        def save(*_):
            try:
                sid=mp[sender.text]; x=float(a.text); y=float(da.text); f=float(fee.text or 0); rr=float(rate.text)
                if not self.value(ben).strip() or min(x,y,rr)<=0 or f<0: raise ValueError
            except Exception: self.msg('تحقق من بيانات الحوالة'); return
            profit=self.usd(x+f,c.text,rr)-self.usd(y,dc.text,rr)
            vals=(sid,x,c.text,y,dc.text,f,self.value(ben).strip(),rr,profit,self.value(note).strip())
            with self.db_session() as db:
                if edit_id: db.execute("UPDATE internal_transfers SET sender_id=?,sender_amount=?,sender_currency=?,delivery_amount=?,delivery_currency=?,fee=?,beneficiary=?,rate=?,profit_usd=?,note=? WHERE id=? AND status<>'cancelled'",(sid,x,c.text,y,dc.text,f,self.value(ben).strip(),rr,profit,self.value(note).strip(),edit_id))
                else: db.execute("INSERT INTO internal_transfers(sender_id,sender_amount,sender_currency,delivery_amount,delivery_currency,fee,beneficiary,rate,profit_usd,note,created_at) VALUES(?,?,?,?,?,?,?,?,?,?,?)",vals+(stamp(),))
            p.dismiss(); self.pending_page()
        box.add_widget(self.button('حفظ الحوالة',save,GREEN,WHITE))
    def pending_page(self,*_):
        self.page('الحوالات الداخلية'); s,g=self.scroll()
        with self.db_session() as db: rows=db.execute("SELECT i.id,c.name,i.beneficiary,i.sender_amount,i.sender_currency,i.delivery_amount,i.delivery_currency,i.fee,i.status,i.profit_usd FROM internal_transfers i JOIN customers c ON c.id=i.sender_id WHERE i.status<>'cancelled' ORDER BY i.id DESC").fetchall()
        for r in rows:
            box=BoxLayout(orientation='vertical',size_hint_y=None,height=dp(116),spacing=dp(2))
            box.add_widget(self.label(f'المرسل: {r[1]}  |  المستفيد: {r[2]}  |  الحالة: {r[8]}',14,NAVY,dp(26)))
            box.add_widget(self.label(f'على المرسل: {r[3]:g} {r[4]} + أجور {r[7]:g} | التسليم: {r[5]:g} {r[6]}',12,DARK,dp(25)))
            row=BoxLayout(size_hint_y=None,height=dp(36),spacing=dp(3))
            if r[8]=='pending':
                row.add_widget(self.button('تسليم',lambda *_ ,i=r[0]:self.deliver(i),GREEN,WHITE,dp(34)))
                row.add_widget(self.button('تعديل',lambda *_ ,i=r[0]:self.internal_form(edit_id=i),height=dp(34)))
                row.add_widget(self.button('إلغاء',lambda *_ ,i=r[0]:self.cancel_internal(i),RED,WHITE,dp(34)))
            else:
                row.add_widget(self.button('إلغاء التسليم',lambda *_ ,i=r[0]:self.reverse_delivery(i),RED,WHITE,dp(34)))
            box.add_widget(row); g.add_widget(box)
        self.root_box.add_widget(s)
    def deliver(self,i):
        def go():
            with self.db_session() as db:
                cur=db.execute("UPDATE internal_transfers SET status='delivered',delivered_at=? WHERE id=? AND status='pending'",(stamp(),i))
                if cur.rowcount!=1: raise ValueError('status')
            self.pending_page(); self.msg('تم تأكيد التسليم وخصم المبلغ من الصندوق المحلي مرة واحدة')
        try: self.confirm('تأكيد تسليم الحوالة؟ سيُخصم مبلغ التسليم من الصندوق المحلي.',go)
        except Exception: self.msg('تعذر التسليم')
    def reverse_delivery(self,i):
        def go():
            with self.db_session() as db:
                cur=db.execute("UPDATE internal_transfers SET status='pending',delivered_at=NULL WHERE id=? AND status='delivered'",(i,))
                if cur.rowcount!=1: return
            self.pending_page(); self.msg('تم عكس خصم الصندوق وإعادة الحوالة إلى معلقة')
        self.confirm('إلغاء تأكيد التسليم؟ سيُعاد مبلغ التسليم إلى الصندوق.',go)
    def cancel_internal(self,i):
        def go():
            with self.db_session() as db: db.execute("UPDATE internal_transfers SET status='cancelled' WHERE id=? AND status='pending'",(i,))
            self.pending_page()
        self.confirm('إلغاء الحوالة المعلقة؟',go)

    def reports(self,*_):
        self.page('الأرباح والخسائر')
        with self.db_session() as db:
            t=db.execute('SELECT COALESCE(SUM(profit_usd),0) FROM customer_transfers').fetchone()[0]
            i=db.execute("SELECT COALESCE(SUM(profit_usd),0) FROM internal_transfers WHERE status='delivered'").fetchone()[0]
            count=db.execute("SELECT COUNT(*) FROM internal_transfers WHERE status='pending'").fetchone()[0]
        self.root_box.add_widget(self.label(f'ربح/خسارة التحويل بين العملاء: {t:,.2f} USD',17,GREEN if t>=0 else RED,dp(55)))
        self.root_box.add_widget(self.label(f'ربح/خسارة الحوالات المسلّمة: {i:,.2f} USD',17,GREEN if i>=0 else RED,dp(55)))
        self.root_box.add_widget(self.label(f'الإجمالي المحقق: {t+i:,.2f} USD',21,NAVY,dp(60)))
        self.root_box.add_widget(self.label(f'الحوالات المعلقة غير محتسبة: {count}',13,GRAY,dp(38)))
        self.root_box.add_widget(self.label('القبض والدفع تسوية أرصدة وليسا ربحاً. لا توجد إعادة تقييم أو عمليات صرافة في هذه النسخة.',12,GRAY,dp(58)))

    def backup(self,*_):
        try:
            os.makedirs(self.backup_dir,exist_ok=True); path=os.path.join(self.backup_dir,'boodes_clean_'+datetime.now().strftime('%Y%m%d_%H%M%S')+'.db')
            with self.db_session() as db:
                dest=sqlite3.connect(path); db.backup(dest); dest.close()
            self.msg('تم إنشاء النسخة الاحتياطية:\n'+path)
        except Exception as e: self.msg('تعذر إنشاء النسخة: '+str(e))
    def export_excel(self,*_):
        if Workbook is None: self.msg('مكتبة openpyxl غير مثبتة'); return
        try:
            os.makedirs(self.export_dir,exist_ok=True); path=os.path.join(self.export_dir,'Boodes_Report_'+datetime.now().strftime('%Y%m%d_%H%M%S')+'.xlsx')
            wb=Workbook(); ws=wb.active; ws.title='العملاء'; ws.append(['ID','اسم العميل','USD','EUR'])
            for cid,name in self.customers(): ws.append([cid,name,self.balance(cid,'USD'),self.balance(cid,'EUR')])
            ws2=wb.create_sheet('الأرباح'); ws2.append(['النوع','الربح USD'])
            with self.db_session() as db:
                ws2.append(['تحويل بين العملاء',db.execute('SELECT COALESCE(SUM(profit_usd),0) FROM customer_transfers').fetchone()[0]])
                ws2.append(['حوالات مسلّمة',db.execute("SELECT COALESCE(SUM(profit_usd),0) FROM internal_transfers WHERE status='delivered'").fetchone()[0]])
            wb.save(path); self.msg('تم تصدير التقرير:\n'+path)
        except Exception as e: self.msg('تعذر التصدير: '+str(e))

if __name__=='__main__': BoodesApp().run()
