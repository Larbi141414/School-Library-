# -*- coding: utf-8 -*-
"""
School Library Android V1
Android companion port for the School Library V4 desktop application.
Database tables and identifiers are kept compatible with the desktop edition.
License: MIT
"""
import os
import sqlite3
from datetime import date, datetime, timedelta

from kivy.app import App
from kivy.metrics import dp
from kivy.core.window import Window
from kivy.utils import get_color_from_hex
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.gridlayout import GridLayout
from kivy.uix.scrollview import ScrollView
from kivy.uix.label import Label
from kivy.uix.button import Button
from kivy.uix.textinput import TextInput
from kivy.uix.spinner import Spinner
from kivy.uix.popup import Popup

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
except Exception:
    Workbook = None

BG = get_color_from_hex("#F3F6FB")
NAVY = get_color_from_hex("#102E52")
BLUE = get_color_from_hex("#1769AA")
TEAL = get_color_from_hex("#07866F")
WHITE = get_color_from_hex("#FFFFFF")
TEXT = get_color_from_hex("#243247")
MUTED = get_color_from_hex("#718096")
RED = get_color_from_hex("#C94343")
PALE = get_color_from_hex("#E8F0F8")
DARK = get_color_from_hex("#0B1F36")


class Store:
    """SQLite layer intentionally mirrors the desktop V4 schema."""
    def __init__(self, path):
        os.makedirs(os.path.dirname(path), exist_ok=True)
        self.db = sqlite3.connect(path)
        self.db.row_factory = sqlite3.Row
        self.db.execute("PRAGMA foreign_keys=ON")
        self.init_db()

    def init_db(self):
        self.db.executescript("""
        CREATE TABLE IF NOT EXISTS books(
          code TEXT PRIMARY KEY, category TEXT NOT NULL, title_no INTEGER NOT NULL,
          copy_no INTEGER NOT NULL, title TEXT NOT NULL, author TEXT NOT NULL DEFAULT '',
          created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
        );
        CREATE INDEX IF NOT EXISTS idx_books_title ON books(title);
        CREATE TABLE IF NOT EXISTS scouts(
          id INTEGER PRIMARY KEY AUTOINCREMENT, scout_no TEXT NOT NULL UNIQUE,
          full_name TEXT NOT NULL, school_year TEXT NOT NULL, academic_year TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS loans(
          id INTEGER PRIMARY KEY AUTOINCREMENT, book_code TEXT NOT NULL,
          scout_id INTEGER NOT NULL, loan_date TEXT NOT NULL, due_date TEXT NOT NULL,
          return_date TEXT, FOREIGN KEY(book_code) REFERENCES books(code),
          FOREIGN KEY(scout_id) REFERENCES scouts(id)
        );
        CREATE INDEX IF NOT EXISTS idx_loans_return ON loans(return_date);
        CREATE TABLE IF NOT EXISTS settings(key TEXT PRIMARY KEY, value TEXT NOT NULL);
        """)
        self.db.execute("INSERT OR IGNORE INTO settings VALUES('language','ar')")
        self.db.execute("INSERT OR IGNORE INTO settings VALUES('loan_days','15')")
        self.db.commit()

    def setting(self, key, default=""):
        r = self.db.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return r["value"] if r else default

    def set_setting(self, key, value):
        self.db.execute(
            "INSERT INTO settings VALUES(?,?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
            (key, str(value)))
        self.db.commit()

    def add_book(self, category, title_no, title, author, copies):
        category = category.strip().upper()
        if len(category) != 2 or not category.isalpha():
            raise ValueError("رمز التصنيف يجب أن يتكون من حرفين، مثل MA")
        if int(title_no) < 1 or int(copies) < 1 or not title.strip():
            raise ValueError("أدخل رقم عنوان وعدد نسخ واسم كتاب صحيحاً")
        for n in range(1, int(copies) + 1):
            code = f"{category}-{int(title_no):05d}-{n:03d}"
            self.db.execute(
                "INSERT INTO books(code,category,title_no,copy_no,title,author) VALUES(?,?,?,?,?,?)",
                (code, category, int(title_no), n, title.strip(), author.strip()))
        self.db.commit()

    def add_scout(self, scout_no, name, level, year):
        if not scout_no.strip() or not name.strip():
            raise ValueError("رقم الشبل والاسم مطلوبان")
        self.db.execute(
            "INSERT INTO scouts(scout_no,full_name,school_year,academic_year) VALUES(?,?,?,?)",
            (str(scout_no).zfill(3), name.strip(), level, year.strip()))
        self.db.commit()

    def available(self, code):
        r = self.db.execute(
            "SELECT COUNT(*) n FROM loans WHERE book_code=? AND return_date IS NULL",
            (code,)).fetchone()
        return r["n"] == 0

    def books(self, q=""):
        q = f"%{q.strip()}%"
        return self.db.execute("""SELECT b.*,
          CASE WHEN EXISTS(SELECT 1 FROM loans l WHERE l.book_code=b.code AND l.return_date IS NULL)
          THEN 0 ELSE 1 END available
          FROM books b WHERE b.code LIKE ? OR b.title LIKE ? OR b.author LIKE ?
          ORDER BY b.category,b.title_no,b.copy_no""", (q, q, q)).fetchall()

    def scouts(self, q=""):
        q = f"%{q.strip()}%"
        return self.db.execute("""SELECT * FROM scouts
          WHERE scout_no LIKE ? OR full_name LIKE ?
          ORDER BY CAST(scout_no AS INTEGER),full_name""", (q, q)).fetchall()

    def loans(self, only_open=False):
        sql = """SELECT l.*,b.title,b.author,b.code,s.scout_no,s.full_name,
                 s.school_year,s.academic_year
                 FROM loans l JOIN books b ON b.code=l.book_code
                 JOIN scouts s ON s.id=l.scout_id"""
        if only_open:
            sql += " WHERE l.return_date IS NULL"
        return self.db.execute(sql + " ORDER BY l.loan_date DESC,l.id DESC").fetchall()

    def close(self):
        self.db.close()


class SchoolLibraryApp(App):
    title = "مدرسة أشبال الأمة"
    def build(self):
        self.store = Store(os.path.join(self.user_data_dir, "library.db"))
        Window.clearcolor = BG
        self.page = "home"
        self.root_box = BoxLayout(orientation="vertical", spacing=dp(7), padding=dp(10))
        self.build_shell()
        self.show_page("home")
        return self.root_box

    def build_shell(self):
        header = BoxLayout(size_hint_y=None, height=dp(58), padding=[dp(12), 0],
                           spacing=dp(8))
        header.canvas.before.clear()
        from kivy.graphics import Color, Rectangle
        with header.canvas.before:
            Color(*NAVY)
            self.header_rect = Rectangle(pos=header.pos, size=header.size)
        header.bind(pos=lambda w, p: setattr(self.header_rect, "pos", p),
                    size=lambda w, s: setattr(self.header_rect, "size", s))
        header.add_widget(Label(text="📚  المكتبة المدرسية", bold=True,
                                color=WHITE, font_size="19sp", halign="right"))
        self.root_box.add_widget(header)

        self.nav = GridLayout(cols=3, size_hint_y=None, height=dp(92),
                              spacing=dp(5))
        for key, title in [
            ("home", "الرئيسية"), ("books", "الكتب"), ("scouts", "التلاميذ"),
            ("lend", "الإعارة"), ("returns", "الإرجاع"), ("reports", "التقارير"),
            ("settings", "الإعدادات")
        ]:
            b = self.make_button(title, BLUE, lambda k=key: self.show_page(k), height=42)
            self.nav.add_widget(b)
        self.root_box.add_widget(self.nav)
        self.content = BoxLayout(orientation="vertical", spacing=dp(8))
        self.root_box.add_widget(self.content)

    def make_button(self, title, color=BLUE, callback=None, height=48):
        b = Button(text=title, size_hint_y=None, height=dp(height),
                   background_normal="", background_down="",
                   background_color=color, color=WHITE, bold=True,
                   font_size="15sp")
        if callback:
            b.bind(on_release=lambda *_: callback())
        return b

    def label(self, text, size=15, color=TEXT, height=34, bold=False):
        return Label(text=text, size_hint_y=None, height=dp(height),
                     color=color, font_size=f"{size}sp", bold=bold,
                     halign="right", valign="middle",
                     text_size=(Window.width - dp(40), None))

    def field(self, hint, value="", multiline=False):
        return TextInput(text=value, hint_text=hint, multiline=multiline,
                         size_hint_y=None, height=dp(48 if not multiline else 90),
                         padding=[dp(12), dp(12)], font_size="16sp",
                         foreground_color=TEXT, cursor_color=BLUE,
                         background_normal="", background_active="",
                         background_color=WHITE, halign="right")

    def scroll_list(self):
        scroll = ScrollView(do_scroll_x=False)
        self.listing = GridLayout(cols=1, spacing=dp(7), size_hint_y=None,
                                  padding=[0, dp(3), 0, dp(12)])
        self.listing.bind(minimum_height=self.listing.setter("height"))
        scroll.add_widget(self.listing)
        self.content.add_widget(scroll)

    def card(self, title, subtitle="", action=None):
        b = Button(text=(title + ("\n" + subtitle if subtitle else "")),
                   size_hint_y=None, height=dp(72), halign="right",
                   valign="middle", text_size=(Window.width-dp(55), None),
                   background_normal="", background_down="",
                   background_color=WHITE, color=TEXT, font_size="15sp")
        if action:
            b.bind(on_release=lambda *_: action())
        self.listing.add_widget(b)

    def show_page(self, page):
        self.page = page
        self.content.clear_widgets()
        titles = {
            "home": "لوحة التحكم", "books": "إدارة الكتب",
            "scouts": "إدارة التلاميذ", "lend": "إعارة كتاب",
            "returns": "إرجاع الكتب", "reports": "التقارير",
            "settings": "الإعدادات"
        }
        self.content.add_widget(self.label(titles[page], 21, NAVY, 46, True))
        if page == "home":
            self.home_page()
        elif page == "books":
            self.books_page()
        elif page == "scouts":
            self.scouts_page()
        elif page == "lend":
            self.lend_page()
        elif page == "returns":
            self.returns_page()
        elif page == "reports":
            self.reports_page()
        elif page == "settings":
            self.settings_page()

    def home_page(self):
        books = self.store.db.execute("SELECT COUNT(*) n FROM books").fetchone()["n"]
        scouts = self.store.db.execute("SELECT COUNT(*) n FROM scouts").fetchone()["n"]
        open_loans = self.store.db.execute(
            "SELECT COUNT(*) n FROM loans WHERE return_date IS NULL").fetchone()["n"]
        for title, value in [("إجمالي نسخ الكتب", books),
                             ("عدد التلاميذ", scouts),
                             ("الإعارات غير المرجعة", open_loans)]:
            self.content.add_widget(self.label(f"{title} :  {value}", 18, BLUE, 58, True))
        self.content.add_widget(self.label(
            "نظام إدارة المكتبة المدرسية يعمل دون إنترنت ويحفظ البيانات على الجهاز.",
            14, MUTED, 70))

    def books_page(self):
        top = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(6))
        search = self.field("ابحث بالعنوان أو الرمز أو المؤلف")
        search.size_hint_y = 1
        top.add_widget(search)
        top.add_widget(self.make_button("بحث", BLUE, lambda: self.load_books(search.text), 48))
        self.content.add_widget(top)
        self.content.add_widget(self.make_button("+ إضافة كتاب", TEAL, self.add_book_popup))
        self.scroll_list()
        self.load_books("")

    def load_books(self, q):
        self.listing.clear_widgets()
        for r in self.store.books(q):
            status = "متاح" if r["available"] else "معار"
            self.card(f'{r["title"]}  •  {r["code"]}',
                      f'{r["author"]}    |    {status}')

    def scouts_page(self):
        top = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(6))
        search = self.field("ابحث برقم التلميذ أو الاسم")
        search.size_hint_y = 1
        top.add_widget(search)
        top.add_widget(self.make_button("بحث", BLUE, lambda: self.load_scouts(search.text), 48))
        self.content.add_widget(top)
        self.content.add_widget(self.make_button("+ إضافة تلميذ", TEAL, self.add_scout_popup))
        self.scroll_list()
        self.load_scouts("")

    def load_scouts(self, q):
        self.listing.clear_widgets()
        for r in self.store.scouts(q):
            self.card(f'{r["scout_no"]}  •  {r["full_name"]}',
                      f'{r["school_year"]}  |  {r["academic_year"]}')

    def add_book_popup(self):
        fields = [self.field("رمز التصنيف (حرفان مثل MA)", "MA"),
                  self.field("رقم العنوان", "1"),
                  self.field("عنوان الكتاب"),
                  self.field("المؤلف"),
                  self.field("عدد النسخ", "1")]
        self.form_popup("إضافة كتاب", fields, lambda: self.save_book(fields))

    def save_book(self, f):
        try:
            self.store.add_book(f[0].text, int(f[1].text), f[2].text, f[3].text, int(f[4].text))
            self.show_page("books")
            self.notice("تمت إضافة الكتاب ونسخه بنجاح")
        except Exception as e:
            self.notice(str(e))

    def add_scout_popup(self):
        fields = [self.field("رقم التلميذ"), self.field("الاسم واللقب"),
                  self.field("السنة الدراسية", "2026-2027")]
        level = Spinner(text="الأولى ثانوي",
                        values=("الأولى ثانوي", "الثانية ثانوي", "الثالثة ثانوي"),
                        size_hint_y=None, height=dp(48))
        self.form_popup("إضافة تلميذ", fields,
                        lambda: self.save_scout(fields, level.text), extra=level)

    def save_scout(self, f, level):
        try:
            self.store.add_scout(f[0].text, f[1].text, level, f[2].text)
            self.show_page("scouts")
            self.notice("تمت إضافة التلميذ")
        except Exception as e:
            self.notice(str(e))

    def form_popup(self, title, fields, callback, extra=None):
        box = BoxLayout(orientation="vertical", spacing=dp(8), padding=dp(12))
        scroll = ScrollView()
        inner = GridLayout(cols=1, spacing=dp(8), size_hint_y=None)
        inner.bind(minimum_height=inner.setter("height"))
        for f in fields:
            inner.add_widget(f)
        if extra:
            inner.add_widget(extra)
        scroll.add_widget(inner)
        box.add_widget(scroll)
        buttons = BoxLayout(size_hint_y=None, height=dp(48), spacing=dp(8))
        popup = Popup(title=title, content=box, size_hint=(.94, .82))
        save = self.make_button("حفظ", TEAL, lambda: (callback(), popup.dismiss()), 46)
        cancel = self.make_button("إلغاء", MUTED, popup.dismiss, 46)
        buttons.add_widget(save); buttons.add_widget(cancel)
        box.add_widget(buttons)
        popup.open()

    def lend_page(self):
        books = [r for r in self.store.books() if r["available"]]
        scouts = self.store.scouts()
        book_values = [f'{r["code"]} | {r["title"]}' for r in books]
        scout_values = [f'{r["scout_no"]} | {r["full_name"]}' for r in scouts]
        book = Spinner(text="اختر نسخة كتاب متاحة", values=book_values,
                       size_hint_y=None, height=dp(50))
        scout = Spinner(text="اختر التلميذ", values=scout_values,
                        size_hint_y=None, height=dp(50))
        ld = self.field("تاريخ الإعارة YYYY-MM-DD", date.today().isoformat())
        due = self.field("تاريخ الاستحقاق YYYY-MM-DD",
                         (date.today()+timedelta(days=int(self.store.setting("loan_days","15")))).isoformat())
        for w in (book, scout, ld, due):
            self.content.add_widget(w)
        self.content.add_widget(self.make_button("تأكيد الإعارة", TEAL,
            lambda: self.do_lend(book.text, scout.text, ld.text, due.text)))
        if not books:
            self.content.add_widget(self.label("لا توجد نسخ متاحة للإعارة.", 14, RED, 40))
        if not scouts:
            self.content.add_widget(self.label("أضف تلميذاً أولاً.", 14, RED, 40))

    def do_lend(self, book_value, scout_value, ld, due):
        try:
            if "|" not in book_value or "|" not in scout_value:
                raise ValueError("اختر الكتاب والتلميذ أولاً")
            code = book_value.split("|", 1)[0].strip()
            scout_no = scout_value.split("|", 1)[0].strip()
            loan_date = date.fromisoformat(ld)
            due_date = date.fromisoformat(due)
            if due_date < loan_date:
                raise ValueError("تاريخ الاستحقاق يسبق تاريخ الإعارة")
            if not self.store.available(code):
                raise ValueError("هذه النسخة غير متاحة")
            scout = self.store.db.execute("SELECT id FROM scouts WHERE scout_no=?", (scout_no,)).fetchone()
            if not scout:
                raise ValueError("التلميذ غير موجود")
            self.store.db.execute(
                "INSERT INTO loans(book_code,scout_id,loan_date,due_date) VALUES(?,?,?,?)",
                (code, scout["id"], loan_date.isoformat(), due_date.isoformat()))
            self.store.db.commit()
            self.notice("تم تسجيل الإعارة بنجاح")
            self.show_page("lend")
        except Exception as e:
            self.notice(str(e))

    def returns_page(self):
        self.scroll_list()
        rows = self.store.loans(only_open=True)
        if not rows:
            self.card("لا توجد إعارات مفتوحة", "كل الكتب مسجلة كمرجعة")
        for r in rows:
            self.card(f'{r["title"]} • {r["full_name"]}',
                      f'تاريخ الإعارة: {r["loan_date"]}  |  الاستحقاق: {r["due_date"]}')
            self.listing.add_widget(self.make_button(
                f'تسجيل إرجاع: {r["code"]}',
                TEAL, lambda loan_id=r["id"]: self.return_loan(loan_id), 42))

    def return_loan(self, loan_id):
        self.store.db.execute("UPDATE loans SET return_date=? WHERE id=? AND return_date IS NULL",
                              (date.today().isoformat(), loan_id))
        self.store.db.commit()
        self.show_page("returns")
        self.notice("تم تسجيل إرجاع الكتاب")

    def reports_page(self):
        start = self.field("من تاريخ YYYY-MM-DD", date.today().replace(month=1, day=1).isoformat())
        end = self.field("إلى تاريخ YYYY-MM-DD", date.today().isoformat())
        self.content.add_widget(start)
        self.content.add_widget(end)
        self.content.add_widget(self.make_button("عرض التقرير", BLUE,
                                                  lambda: self.show_report(start.text, end.text)))
        self.content.add_widget(self.make_button("تصدير تقرير Excel", TEAL,
                                                  lambda: self.export_report(start.text, end.text)))
        self.scroll_list()

    def report_rows(self, start, end):
        d1, d2 = date.fromisoformat(start), date.fromisoformat(end)
        if d2 < d1:
            raise ValueError("نطاق التاريخ غير صحيح")
        return self.store.db.execute("""SELECT l.*,b.title,b.code,s.scout_no,s.full_name,s.school_year
          FROM loans l JOIN books b ON b.code=l.book_code
          JOIN scouts s ON s.id=l.scout_id
          WHERE l.loan_date BETWEEN ? AND ?
          ORDER BY s.scout_no,l.loan_date,l.id""",
          (d1.isoformat(), d2.isoformat())).fetchall()

    def show_report(self, start, end):
        try:
            rows = self.report_rows(start, end)
            self.listing.clear_widgets()
            self.card(f"عدد السجلات: {len(rows)}", f"الفترة: {start} إلى {end}")
            for i, r in enumerate(rows, 1):
                self.card(f'{i}. {r["full_name"]} • {r["title"]}',
                          f'{r["loan_date"]} | {r["return_date"] or "غير مرجع"} | {r["code"]}')
        except Exception as e:
            self.notice(str(e))

    def export_report(self, start, end):
        if Workbook is None:
            self.notice("مكتبة openpyxl غير متوفرة")
            return
        try:
            rows = self.report_rows(start, end)
            wb = Workbook()
            ws = wb.active
            ws.title = "تقرير المكتبة"
            headers = ["الرقم", "اسم ولقب التلميذ", "عنوان الكتاب",
                       "تاريخ الإعارة", "تاريخ الإرجاع", "رقم الكتاب"]
            ws.append(headers)
            for i, r in enumerate(rows, 1):
                ws.append([i, r["full_name"], r["title"], r["loan_date"],
                           r["return_date"] or "", r["code"]])
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="102E52")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    cell.alignment = Alignment(horizontal="center", vertical="center")
            # Keep the desktop V4 report layout: merge serial and scout-name cells
            # vertically for consecutive rows belonging to the same scout.
            first = 2
            while first <= ws.max_row:
                scout = ws.cell(first, 2).value
                last = first
                while last + 1 <= ws.max_row and ws.cell(last + 1, 2).value == scout:
                    last += 1
                if last > first:
                    ws.merge_cells(start_row=first, start_column=1, end_row=last, end_column=1)
                    ws.merge_cells(start_row=first, start_column=2, end_row=last, end_column=2)
                first = last + 1
            for col, width in {"A":10, "B":25, "C":32, "D":18, "E":18, "F":22}.items():
                ws.column_dimensions[col].width = width
            ws.freeze_panes = "A2"
            out_dir = os.path.join(self.user_data_dir, "exports")
            os.makedirs(out_dir, exist_ok=True)
            path = os.path.join(out_dir, "School_Library_Report.xlsx")
            wb.save(path)
            self.notice("تم إنشاء التقرير داخل مجلد التطبيق:\n" + path)
        except Exception as e:
            self.notice("تعذر إنشاء التقرير: " + str(e))

    def settings_page(self):
        days = self.field("مدة الإعارة بالأيام", self.store.setting("loan_days", "15"))
        self.content.add_widget(days)
        self.content.add_widget(self.make_button("حفظ الإعدادات", TEAL,
                                                  lambda: self.save_settings(days.text)))
        self.content.add_widget(self.label(
            "قاعدة البيانات محفوظة محلياً على هذا الهاتف. لن تتم مزامنتها تلقائياً مع الحاسوب.",
            13, MUTED, 80))
        self.content.add_widget(self.make_button("حول التطبيق", BLUE,
            lambda: self.notice("School Library Android V1 • Python / Kivy"), 46))

    def save_settings(self, days):
        try:
            n = int(days)
            if n < 1 or n > 365:
                raise ValueError("مدة الإعارة يجب أن تكون بين 1 و365 يوماً")
            self.store.set_setting("loan_days", n)
            self.notice("تم حفظ الإعدادات")
        except Exception as e:
            self.notice(str(e))

    def notice(self, message):
        box = BoxLayout(orientation="vertical", padding=dp(12), spacing=dp(10))
        box.add_widget(Label(text=message, color=TEXT, halign="center"))
        close = self.make_button("حسناً", BLUE, height=44)
        box.add_widget(close)
        pop = Popup(title="المكتبة المدرسية", content=box, size_hint=(.9, .42))
        close.bind(on_release=pop.dismiss)
        pop.open()

    def on_stop(self):
        try:
            self.store.close()
        except Exception:
            pass


if __name__ == "__main__":
    SchoolLibraryApp().run()
