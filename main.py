# -*- coding: utf-8 -*-
"""
SMSReminder - ICD School uchun oylik tolov eslatma tizimi.
Offline Android ilova: Kivy + SQLite + pyjnius. Hammasi bitta main.py faylda.
Qoida: 1 oy = 12 dars (haftasiga 3 marta).

buildozer.spec uchun:
    requirements = python3,kivy==2.3.0,sqlite3,pyjnius,openpyxl,et_xmlfile
    android.permissions = SEND_SMS
Python 3.11 / 3.12. KV matnida apostrof va emoji ishlatilmagan.
"""
import datetime
import json
import os
import re
import sqlite3
from contextlib import closing

from kivy.app import App
from kivy.clock import Clock
from kivy.core.window import Window
from kivy.lang import Builder
from kivy.metrics import dp
from kivy.properties import (BooleanProperty, ListProperty, NumericProperty,
                             StringProperty)
from kivy.uix.boxlayout import BoxLayout
from kivy.uix.button import Button
from kivy.uix.filechooser import FileChooserListView
from kivy.uix.label import Label
from kivy.uix.popup import Popup
from kivy.uix.recycleboxlayout import RecycleBoxLayout  # noqa: F401 (KV uchun)
from kivy.uix.recycleview import RecycleView  # noqa: F401 (KV uchun)
from kivy.uix.screenmanager import Screen
from kivy.uix.textinput import TextInput
from kivy.utils import get_color_from_hex, platform

# ======================================================================
#  SOZLAMALAR
# ======================================================================
CENTER = "ICD School"        # oquv markaz nomi (SMS oxirida chiqadi)
LESSONS_PER_MONTH = 12       # 1 oy = 12 dars
DEFAULT_FEE = 150            # standart oylik tolov
DB_PATH = "smsreminder.db"   # build() ichida user_data_dir ga almashtiriladi

# Tema ranglari: App ning c_xxx xossalariga yoziladi, KV da app.c_xxx bolib ishlatiladi
THEMES = {
    "dark": {"c_bg": "#0F1722", "c_card": "#192434", "c_text": "#E8EEF6",
             "c_sub": "#93A3B8", "c_inp": "#223148", "c_ok": "#4CC38A",
             "c_bad": "#FF7B7B"},
    "light": {"c_bg": "#EDF1F6", "c_card": "#FFFFFF", "c_text": "#172033",
              "c_sub": "#5B6B80", "c_inp": "#E2E8F0", "c_ok": "#1E8E4E",
              "c_bad": "#C93030"},
}


# ======================================================================
#  YORDAMCHI FUNKSIYALAR
# ======================================================================
def today_str():
    return datetime.date.today().strftime("%Y-%m-%d")


def now_str():
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def cur_month():
    """Joriy oy, YYYY-MM formatida."""
    return datetime.date.today().strftime("%Y-%m")


def money(x):
    """150 -> 150, 1500000 -> 1 500 000"""
    x = float(x or 0)
    if x == int(x):
        return "{:,}".format(int(x)).replace(",", " ")
    return "{:,.2f}".format(x).replace(",", " ")


def norm_phone(raw):
    """Telefonni tozalaydi: 90 123 45 67 -> +998901234567"""
    raw = (raw or "").strip()
    digits = re.sub(r"\D", "", raw)
    if len(digits) == 9:
        return "+998" + digits
    if raw.startswith("+") or len(digits) >= 11:
        return "+" + digits
    return digits


def parse_fee(text):
    """Summani songa aylantiradi, xato bolsa standart summa."""
    try:
        v = float((text or "").replace(" ", "").replace(",", "."))
    except ValueError:
        return float(DEFAULT_FEE)
    return v if v > 0 else float(DEFAULT_FEE)


def status_text(row):
    return "Tolangan" if row["is_paid"] else "Tolanmagan"


def filter_rows(rows, search):
    """Ism/familiya boyicha qidiruv (harf registriga bogliq emas, kirill ham ishlaydi)."""
    words = (search or "").casefold().split()
    if not words:
        return rows
    out = []
    for r in rows:
        full = ("%s %s" % (r["first_name"], r["last_name"])).casefold()
        if all(w in full for w in words):
            out.append(r)
    return out


# ======================================================================
#  MA LUMOTLAR BAZASI (SQLite, offline)
# ======================================================================
SCHEMA = """
CREATE TABLE IF NOT EXISTS students (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    first_name TEXT NOT NULL,
    last_name TEXT NOT NULL,
    phone TEXT NOT NULL,
    group_name TEXT DEFAULT '',
    level TEXT DEFAULT '',
    monthly_fee REAL DEFAULT 150,
    is_active INTEGER DEFAULT 1
);
CREATE TABLE IF NOT EXISTS payments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    student_id INTEGER NOT NULL,
    month TEXT NOT NULL,
    amount REAL DEFAULT 0,
    is_paid INTEGER DEFAULT 0,
    paid_date TEXT,
    reminder_sent INTEGER DEFAULT 0,
    UNIQUE(student_id, month)
);
CREATE TABLE IF NOT EXISTS sms_log (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    phone TEXT,
    message TEXT,
    type TEXT,
    sent_at TEXT
);
CREATE TABLE IF NOT EXISTS study_groups (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT UNIQUE NOT NULL
);
CREATE TABLE IF NOT EXISTS settings (
    k TEXT PRIMARY KEY,
    v TEXT
);
CREATE INDEX IF NOT EXISTS ix_payments_month ON payments(month);
"""

# Backup/Restore uchun jadvallar va ustunlar
TABLE_COLS = {
    "students": ["id", "first_name", "last_name", "phone", "group_name",
                 "level", "monthly_fee", "is_active"],
    "payments": ["id", "student_id", "month", "amount", "is_paid",
                 "paid_date", "reminder_sent"],
    "sms_log": ["id", "phone", "message", "type", "sent_at"],
    "study_groups": ["id", "name"],
}


def set_db_path(path):
    global DB_PATH
    DB_PATH = path


def q_all(sql, args=()):
    """SELECT: qatorlar royxatini qaytaradi. Har chaqiruvda yangi ulanish (xavfsiz)."""
    with closing(sqlite3.connect(DB_PATH)) as con:
        con.row_factory = sqlite3.Row
        return con.execute(sql, args).fetchall()


def q_run(sql, args=()):
    """INSERT/UPDATE/DELETE: bajaradi, commit qiladi, ozgargan qatorlar sonini qaytaradi."""
    with closing(sqlite3.connect(DB_PATH)) as con:
        with con:
            return con.execute(sql, args).rowcount


def init_db():
    """Dastur ishga tushganda jadvallarni avtomatik yaratadi."""
    with closing(sqlite3.connect(DB_PATH)) as con:
        with con:
            con.executescript(SCHEMA)


def get_setting(key, default=""):
    r = q_all("SELECT v FROM settings WHERE k=?", (key,))
    return r[0]["v"] if r else default


def set_setting(key, value):
    q_run("INSERT OR REPLACE INTO settings(k, v) VALUES (?, ?)", (key, str(value)))


# ======================================================================
#  SMS YUBORISH
# ======================================================================
def msg_reminder(r):
    """Eslatma matni (faqat lotin harflari: SMS qisqa va arzon boladi)."""
    return ("Hurmatli ota-ona! %s %s uchun %s oyi (%d dars) oquv tolovi - %s - hali "
            "tolanmagan. Iltimos, tolovni amalga oshiring. %s"
            % (r["first_name"], r["last_name"], r["month"], LESSONS_PER_MONTH,
               money(r["amount"]), CENTER))


def msg_thanks(r):
    """Rahmat matni."""
    return ("Rahmat! %s %s uchun %s oyi tolovi (%s) qabul qilindi. %s"
            % (r["first_name"], r["last_name"], r["month"], money(r["amount"]), CENTER))


def send_sms(phone, text, kind):
    """Android: pyjnius orqali SMS yuboradi. Desktop: xatosiz, faqat print qiladi.
    Muvaffaqiyatli bolsa sms_log ga yozadi va True qaytaradi."""
    try:
        if platform == "android":
            from jnius import autoclass
            manager = autoclass("android.telephony.SmsManager").getDefault()
            parts = manager.divideMessage(text)          # uzun SMS ni bolaklarga bolish
            manager.sendMultipartTextMessage(phone, None, parts, None, None)
        else:
            print("[SMS-SIMULATSIYA] %s -> %s" % (phone, text))
    except Exception as e:      # ruxsat yoq, SIM yoq, jnius yoq va h.k.
        print("[SMS XATO] %s: %s" % (phone, e))
        return False
    q_run("INSERT INTO sms_log(phone, message, type, sent_at) VALUES (?,?,?,?)",
          (phone, text, kind, now_str()))
    return True


# ======================================================================
#  ASOSIY MANTIQ
# ======================================================================
def prepare_monthly_payments(month=None):
    """Yangi oy boshida barcha faol oquvchilar uchun tolov yozuvi yaratadi
    (is_paid=0, reminder_sent=0). Mavjud yozuvlarga tegmaydi.
    Yangi yaratilgan yozuvlar sonini qaytaradi."""
    month = month or cur_month()
    return q_run(
        "INSERT INTO payments(student_id, month, amount, is_paid, paid_date, reminder_sent) "
        "SELECT id, ?, monthly_fee, 0, NULL, 0 FROM students "
        "WHERE is_active=1 AND id NOT IN (SELECT student_id FROM payments WHERE month=?)",
        (month, month))


def check_and_send_reminders():
    """Joriy oy uchun is_paid=0 va reminder_sent=0 oquvchilarga eslatma SMS yuboradi,
    keyin reminder_sent=1 qiladi (spam bolmasligi uchun).
    (yuborildi, xato) juftligini qaytaradi. Xato bolsa reminder_sent=0 qoladi."""
    month = cur_month()
    prepare_monthly_payments(month)
    rows = q_all(
        "SELECT p.id AS pid, p.month, p.amount, s.first_name, s.last_name, s.phone "
        "FROM payments p JOIN students s ON s.id = p.student_id "
        "WHERE p.month=? AND p.is_paid=0 AND p.reminder_sent=0 AND s.is_active=1",
        (month,))
    sent = failed = 0
    for r in rows:
        if send_sms(r["phone"], msg_reminder(r), "reminder"):
            q_run("UPDATE payments SET reminder_sent=1 WHERE id=?", (r["pid"],))
            sent += 1
        else:
            failed += 1
    return sent, failed


def confirm_payment(student_id):
    """Tolandi bosilganda: is_paid=1, paid_date yoziladi, ota-onaga Rahmat SMS ketadi.
    Qaytaradi: None (yozuv yoq yoki allaqachon tolangan), aks holda SMS holati True/False."""
    month = cur_month()
    prepare_monthly_payments(month)
    rows = q_all(
        "SELECT p.id AS pid, p.month, p.amount, p.is_paid, "
        "s.first_name, s.last_name, s.phone "
        "FROM payments p JOIN students s ON s.id = p.student_id "
        "WHERE p.student_id=? AND p.month=?", (student_id, month))
    if not rows or rows[0]["is_paid"]:
        return None
    r = rows[0]
    q_run("UPDATE payments SET is_paid=1, paid_date=? WHERE id=?", (today_str(), r["pid"]))
    return send_sms(r["phone"], msg_thanks(r), "confirmation")


# ======================================================================
#  OQUVCHI, GURUH, TOLOV SOROVLARI
# ======================================================================
def add_student(first, last, phone, group, level, fee):
    q_run("INSERT INTO students(first_name, last_name, phone, group_name, level, "
          "monthly_fee, is_active) VALUES (?,?,?,?,?,?,1)",
          (first, last, phone, group, level, fee))
    prepare_monthly_payments()          # yangi oquvchi joriy oy royxatida chiqsin


def delete_student(sid):
    """Ochirish: is_active=0 (tolov tarixi saqlanib qoladi)."""
    q_run("UPDATE students SET is_active=0 WHERE id=?", (sid,))


def set_student_group(sid, group):
    q_run("UPDATE students SET group_name=? WHERE id=?", (group, sid))


def list_students():
    return q_all("SELECT * FROM students WHERE is_active=1 "
                 "ORDER BY first_name COLLATE NOCASE, last_name COLLATE NOCASE")


def list_groups():
    rows = q_all("SELECT name FROM study_groups "
                 "UNION SELECT DISTINCT group_name FROM students WHERE group_name <> '' "
                 "ORDER BY 1")
    return [r["name"] for r in rows]


def add_group(name):
    q_run("INSERT OR IGNORE INTO study_groups(name) VALUES (?)", (name,))


def list_month_payments(month=None):
    """Joriy oy: tolamaganlar birinchi, keyin tolaganlar."""
    month = month or cur_month()
    return q_all(
        "SELECT p.student_id, p.amount, p.is_paid, p.paid_date, "
        "s.first_name, s.last_name, s.phone, s.group_name, s.level "
        "FROM payments p JOIN students s ON s.id = p.student_id "
        "WHERE p.month=? AND s.is_active=1 "
        "ORDER BY p.is_paid, s.first_name COLLATE NOCASE, s.last_name COLLATE NOCASE",
        (month,))


def list_history():
    """Tolov tarixi: barcha oylar, eng yangi oy birinchi."""
    return q_all(
        "SELECT p.month, p.amount, p.is_paid, p.paid_date, s.first_name, s.last_name, "
        "s.group_name, s.is_active "
        "FROM payments p JOIN students s ON s.id = p.student_id "
        "ORDER BY p.month DESC, s.first_name COLLATE NOCASE, s.last_name COLLATE NOCASE")


def get_stats():
    """(jami faol oquvchi, tolagan, tolamagan) - joriy oy uchun."""
    total = q_all("SELECT COUNT(*) AS c FROM students WHERE is_active=1")[0]["c"]
    r = q_all(
        "SELECT COALESCE(SUM(p.is_paid=1), 0) AS paid, "
        "COALESCE(SUM(p.is_paid=0), 0) AS unpaid "
        "FROM payments p JOIN students s ON s.id = p.student_id "
        "WHERE p.month=? AND s.is_active=1", (cur_month(),))[0]
    return total, r["paid"], r["unpaid"]


# ======================================================================
#  BACKUP / RESTORE (JSON)
# ======================================================================
def backup_json(path):
    data = {"app": "SMSReminder", "version": 1, "created": now_str(), "tables": {}}
    for table in TABLE_COLS:
        data["tables"][table] = [dict(r) for r in q_all("SELECT * FROM %s" % table)]
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)


def restore_json(path):
    """Joriy malumotlarni backup fayldagi malumotlarga almashtiradi (bitta tranzaksiya:
    xato bolsa hech narsa ozgarmaydi)."""
    with open(path, "r", encoding="utf-8") as f:
        data = json.load(f)
    tables = data.get("tables") if isinstance(data, dict) else None
    if not isinstance(tables, dict) or "students" not in tables:
        raise ValueError("Bu SMSReminder backup fayli emas")
    with closing(sqlite3.connect(DB_PATH)) as con:
        with con:
            for table, cols in TABLE_COLS.items():
                con.execute("DELETE FROM %s" % table)
                sql = "INSERT INTO %s(%s) VALUES (%s)" % (
                    table, ",".join(cols), ",".join("?" * len(cols)))
                for row in tables.get(table, []):
                    con.execute(sql, [row.get(c) for c in cols])


# ======================================================================
#  EKSPORT: Excel (openpyxl) va PDF (kutubxonasiz)
# ======================================================================
def export_excel(path):
    """Excel hisobot: 1-varaq joriy oy, 2-varaq barcha oylar tarixi."""
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    ws.title = "Joriy oy"
    ws.append(["N", "Ism", "Familiya", "Telefon", "Guruh", "Level", "Summa",
               "Holat", "Tolangan sana"])
    for i, r in enumerate(list_month_payments(), 1):
        ws.append([i, r["first_name"], r["last_name"], r["phone"], r["group_name"],
                   r["level"], r["amount"], status_text(r), r["paid_date"] or ""])
    ws2 = wb.create_sheet("Tarix")
    ws2.append(["Oy", "Ism", "Familiya", "Guruh", "Summa", "Holat", "Tolangan sana"])
    for r in list_history():
        ws2.append([r["month"], r["first_name"], r["last_name"], r["group_name"],
                    r["amount"], status_text(r), r["paid_date"] or ""])
    for sheet in (ws, ws2):
        for cell in sheet[1]:
            cell.font = Font(bold=True)
        for col in sheet.columns:
            width = max(len(str(c.value if c.value is not None else "")) for c in col)
            sheet.column_dimensions[col[0].column_letter].width = min(40, width + 3)
    wb.save(path)


def pdf_escape(s):
    return s.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")


def make_pdf(path, lines):
    """Kutubxonasiz oddiy PDF (A4, Courier). openpyxl PDF yarata olmaydi, shuning uchun
    shu yerda ozimiz yozamiz. Faqat lotin harflari toliq chiqadi (boshqalari ? bolib qoladi)."""
    per_page = 60
    pages = [lines[i:i + per_page] for i in range(0, len(lines), per_page)] or [[]]
    kids = " ".join("%d 0 R" % (4 + 2 * i) for i in range(len(pages)))
    objs = [
        b"<< /Type /Catalog /Pages 2 0 R >>",
        ("<< /Type /Pages /Kids [%s] /Count %d >>" % (kids, len(pages))).encode(),
        b"<< /Type /Font /Subtype /Type1 /BaseFont /Courier /Encoding /WinAnsiEncoding >>",
    ]
    for i, page in enumerate(pages):
        ops = ["BT", "/F1 9 Tf", "12 TL", "40 805 Td"]
        ops += ["(%s) Tj T*" % pdf_escape(ln) for ln in page]
        ops.append("ET")
        stream = "\n".join(ops).encode("latin-1", "replace")
        objs.append(("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] "
                     "/Resources << /Font << /F1 3 0 R >> >> /Contents %d 0 R >>"
                     % (5 + 2 * i)).encode())
        objs.append(b"<< /Length %d >>\nstream\n" % len(stream) + stream + b"\nendstream")
    out = bytearray(b"%PDF-1.4\n")
    offsets = []
    for n, body in enumerate(objs, 1):
        offsets.append(len(out))
        out += b"%d 0 obj\n" % n + body + b"\nendobj\n"
    xref = len(out)
    out += b"xref\n0 %d\n0000000000 65535 f \n" % (len(objs) + 1)
    for off in offsets:
        out += b"%010d 00000 n \n" % off
    out += (b"trailer\n<< /Size %d /Root 1 0 R >>\nstartxref\n%d\n%%%%EOF\n"
            % (len(objs) + 1, xref))
    with open(path, "wb") as f:
        f.write(out)


def export_pdf(path):
    """PDF hisobot: joriy oy boyicha barcha oquvchilar va tolov holati."""
    rows = list_month_payments()
    paid = sum(1 for r in rows if r["is_paid"])
    lines = ["%s - oylik tolov hisoboti: %s" % (CENTER, cur_month()),
             "Jami: %d   Tolagan: %d   Tolamagan: %d" % (len(rows), paid, len(rows) - paid),
             "",
             "%-4s%-26s%-15s%-10s%-8s%s" % ("N", "Oquvchi", "Telefon", "Guruh", "Summa", "Holat"),
             "-" * 74]
    for i, r in enumerate(rows, 1):
        name = ("%s %s" % (r["first_name"], r["last_name"]))[:25]
        lines.append("%-4d%-26s%-15s%-10s%-8s%s" % (
            i, name, r["phone"][:14], (r["group_name"] or "-")[:9],
            money(r["amount"])[:7], "Tolandi" if r["is_paid"] else "TOLAMAGAN"))
    make_pdf(path, lines)


def export_dir():
    """Hisobot va backup fayllari saqlanadigan papka."""
    folder = None
    if platform == "android":
        try:
            from jnius import autoclass
            activity = autoclass("org.kivy.android.PythonActivity").mActivity
            ext = activity.getExternalFilesDir(None)
            if ext is not None:
                folder = ext.getAbsolutePath()
        except Exception as e:
            print("[PAPKA XATO]", e)
    if not folder:
        folder = os.path.join(App.get_running_app().user_data_dir, "exports")
    os.makedirs(folder, exist_ok=True)
    return folder


def publish_to_downloads(src):
    """Android 10+: faylni umumiy Download/SMSReminder papkasiga nusxalaydi (MediaStore),
    shunda uni fayl menejeridan topish oson. Xato bolsa None qaytaradi (ilova ishlayveradi)."""
    if platform != "android":
        return None
    try:
        from jnius import autoclass
        activity = autoclass("org.kivy.android.PythonActivity").mActivity
        values = autoclass("android.content.ContentValues")()
        values.put("_display_name", os.path.basename(src))
        values.put("relative_path", "Download/SMSReminder")
        resolver = activity.getContentResolver()
        table = autoclass("android.provider.MediaStore$Downloads").EXTERNAL_CONTENT_URI
        uri = resolver.insert(table, values)
        stream = resolver.openOutputStream(uri)
        with open(src, "rb") as f:
            stream.write(bytearray(f.read()))
        stream.close()
        return "Download/SMSReminder/" + os.path.basename(src)
    except Exception as e:
        print("[DOWNLOAD XATO]", e)
        return None


# ======================================================================
#  KV (interfeys). DIQQAT: bu matn ichida apostrof va emoji yoq!
# ======================================================================
KV = """
#:import dp kivy.metrics.dp
#:import sp kivy.metrics.sp
#:import NoTransition kivy.uix.screenmanager.NoTransition

# Tugmalar: asosiy (kok), tasdiqlash (yashil), ochirish (qizil)
<Btn@Button>:
    background_normal: ""
    background_down: ""
    background_color: app.c_btn_dn if self.state == "down" else app.c_btn
    color: 1, 1, 1, 1
    bold: True
    font_size: sp(14)

<OkBtn@Button>:
    background_normal: ""
    background_down: ""
    background_color: app.c_okb_dn if self.state == "down" else app.c_okb
    color: 1, 1, 1, 1
    bold: True
    font_size: sp(14)

<BadBtn@Button>:
    background_normal: ""
    background_down: ""
    background_color: app.c_badb_dn if self.state == "down" else app.c_badb
    color: 1, 1, 1, 1
    bold: True
    font_size: sp(14)

# Kiritish maydoni va ochiluvchi royxat (dropdown)
<Inp@TextInput>:
    multiline: False
    write_tab: False
    size_hint_y: None
    height: dp(44)
    font_size: sp(15)
    padding: dp(10), dp(12)
    background_normal: ""
    background_active: ""
    background_color: app.c_inp
    foreground_color: app.c_text
    hint_text_color: app.c_sub
    cursor_color: app.c_text

<Spin@Spinner>:
    size_hint_y: None
    height: dp(44)
    font_size: sp(14)
    background_normal: ""
    background_down: ""
    background_color: app.c_inp
    color: app.c_text

# Matn: tone = text / sub / ok / bad (rangni tema belgilaydi)
<Lbl>:
    color: {"text": app.c_text, "sub": app.c_sub, "ok": app.c_ok, "bad": app.c_bad}[self.tone]
    text_size: self.size
    halign: "left"
    valign: "middle"
    shorten: True
    shorten_from: "right"

# Uzun izoh matni (satrlarga bolinadi)
<Note@Label>:
    color: app.c_sub
    font_size: sp(13)
    text_size: self.width, None
    size_hint_y: None
    height: self.texture_size[1] + dp(8)
    halign: "left"

# Yuqori panel: Orqaga tugmasi va sarlavha
<TopBar>:
    size_hint_y: None
    height: dp(52)
    padding: dp(6)
    spacing: dp(6)
    canvas.before:
        Color:
            rgba: app.c_card
        Rectangle:
            pos: self.pos
            size: self.size
    Btn:
        text: "< Orqaga"
        size_hint_x: None
        width: dp(96)
        on_release: app.go("dash")
    Lbl:
        text: root.title
        bold: True
        font_size: sp(18)

# Statistika kartochkasi
<StatCard>:
    orientation: "vertical"
    padding: dp(8)
    canvas.before:
        Color:
            rgba: app.c_card
        RoundedRectangle:
            pos: self.pos
            size: self.size
            radius: [dp(10)]
    Label:
        text: root.value
        font_size: sp(32)
        bold: True
        color: root.tint
    Label:
        text: root.title
        font_size: sp(13)
        color: app.c_sub

# Royxat qatorlari (umumiy fon)
<Row>:
    spacing: dp(6)
    padding: dp(10), dp(4)
    canvas.before:
        Color:
            rgba: app.c_card
        RoundedRectangle:
            pos: self.x + dp(4), self.y + dp(2)
            size: self.width - dp(8), self.height - dp(4)
            radius: [dp(8)]

<StudentRow>:
    BoxLayout:
        orientation: "vertical"
        Lbl:
            text: root.title
            bold: True
            font_size: sp(14)
        Lbl:
            text: root.sub
            tone: "sub"
            font_size: sp(12)
    Spin:
        size_hint: None, None
        width: dp(88)
        height: dp(40)
        pos_hint: {"center_y": 0.5}
        text: root.grp
        values: app.group_names
        on_text: app.group_picked(root, self.text)
    BadBtn:
        text: "Ochirish"
        size_hint: None, None
        width: dp(84)
        height: dp(40)
        pos_hint: {"center_y": 0.5}
        on_release: app.ask_delete(root.sid, root.title)

<PayRow>:
    BoxLayout:
        orientation: "vertical"
        Lbl:
            text: root.title
            bold: True
            font_size: sp(14)
        Lbl:
            text: root.sub
            tone: "ok" if root.paid else "bad"
            font_size: sp(12)
    OkBtn:
        text: "Tolandi"
        size_hint: None, None
        width: 0 if root.paid else dp(100)
        height: dp(40)
        opacity: 0 if root.paid else 1
        disabled: root.paid
        pos_hint: {"center_y": 0.5}
        on_release: app.pay_clicked(root.sid)

<InfoRow>:
    BoxLayout:
        orientation: "vertical"
        Lbl:
            text: root.title
            bold: True
            font_size: sp(14)
        Lbl:
            text: root.sub
            tone: root.tone
            font_size: sp(12)

# Samarali royxat (RecycleView): qator balandligi 66dp
<ListRV@RecycleView>:
    bar_width: dp(4)
    scroll_type: ["bars", "content"]
    RecycleBoxLayout:
        default_size: None, dp(66)
        default_size_hint: 1, None
        size_hint_y: None
        height: self.minimum_height
        orientation: "vertical"

# Barcha ekranlar uchun umumiy fon
<BaseScreen>:
    canvas.before:
        Color:
            rgba: app.c_bg
        Rectangle:
            pos: self.pos
            size: self.size

# 1. Bosh ekran (Dashboard)
<DashScreen>:
    ScrollView:
        do_scroll_x: False
        BoxLayout:
            orientation: "vertical"
            size_hint_y: None
            height: self.minimum_height
            padding: dp(12)
            spacing: dp(10)
            Lbl:
                text: "SMSReminder"
                bold: True
                font_size: sp(26)
                size_hint_y: None
                height: dp(40)
            Lbl:
                text: "ICD School  |  Joriy oy: " + app.month + "  |  1 oy = 12 dars"
                tone: "sub"
                font_size: sp(13)
                size_hint_y: None
                height: dp(22)
            BoxLayout:
                size_hint_y: None
                height: dp(96)
                spacing: dp(8)
                StatCard:
                    title: "Jami oquvchi"
                    value: str(app.n_total)
                    tint: app.c_text
                StatCard:
                    title: "Tolagan"
                    value: str(app.n_paid)
                    tint: app.c_ok
                StatCard:
                    title: "Tolamagan"
                    value: str(app.n_unpaid)
                    tint: app.c_bad
            Btn:
                text: "Oylik tekshiruv"
                size_hint_y: None
                height: dp(58)
                font_size: sp(17)
                on_release: app.monthly_check()
            GridLayout:
                cols: 2
                size_hint_y: None
                height: self.minimum_height
                row_default_height: dp(50)
                row_force_default: True
                spacing: dp(8)
                Btn:
                    text: "Oquvchilar"
                    on_release: app.go("stud")
                Btn:
                    text: "Tolovlar"
                    on_release: app.go("pay")
                Btn:
                    text: "Tolov tarixi"
                    on_release: app.go("hist")
                Btn:
                    text: "Tema: " + ("Dark" if app.dark else "Light")
                    on_release: app.toggle_theme()
                Btn:
                    text: "Excel hisobot"
                    on_release: app.export_report("xlsx")
                Btn:
                    text: "PDF hisobot"
                    on_release: app.export_report("pdf")
                Btn:
                    text: "Backup (JSON)"
                    on_release: app.backup()
                Btn:
                    text: "Restore (JSON)"
                    on_release: app.restore_popup()
                Btn:
                    text: "Avto SMS: " + ("ON" if app.auto_sms else "OFF")
                    on_release: app.toggle_auto()
            Note:
                text: app.status

# 2. Oquvchilar ekrani: yuqorida kiritish formasi, pastda royxat
<StudScreen>:
    BoxLayout:
        orientation: "vertical"
        TopBar:
            title: "Oquvchilar"
        BoxLayout:
            orientation: "vertical"
            size_hint_y: None
            height: self.minimum_height
            padding: dp(8)
            spacing: dp(6)
            BoxLayout:
                size_hint_y: None
                height: dp(44)
                spacing: dp(6)
                Inp:
                    id: f_first
                    hint_text: "Ism"
                Inp:
                    id: f_last
                    hint_text: "Familiya"
            BoxLayout:
                size_hint_y: None
                height: dp(44)
                spacing: dp(6)
                Inp:
                    id: f_phone
                    hint_text: "Telefon"
                    input_type: "tel"
                Inp:
                    id: f_level
                    hint_text: "Level"
                    size_hint_x: None
                    width: dp(72)
                Inp:
                    id: f_fee
                    hint_text: "Summa"
                    text: "150"
                    input_filter: "float"
                    size_hint_x: None
                    width: dp(72)
            BoxLayout:
                size_hint_y: None
                height: dp(44)
                spacing: dp(6)
                Spin:
                    id: f_group
                    text: "-"
                    values: app.group_names
                Btn:
                    text: "+ Guruh"
                    size_hint_x: None
                    width: dp(84)
                    on_release: app.new_group_popup()
                Btn:
                    text: "Qoshish"
                    size_hint_x: None
                    width: dp(100)
                    on_release: root.add()
        BoxLayout:
            size_hint_y: None
            height: dp(52)
            padding: dp(8), dp(4)
            Inp:
                id: f_search
                hint_text: "Qidiruv: ism yoki familiya"
                on_text: root.refresh()
        ListRV:
            id: rv
            viewclass: "StudentRow"

# 3. Tolovlar ekrani (joriy oy)
<PayScreen>:
    BoxLayout:
        orientation: "vertical"
        TopBar:
            title: "Tolovlar: " + app.month
        BoxLayout:
            size_hint_y: None
            height: dp(52)
            padding: dp(8), dp(4)
            Inp:
                id: f_search
                hint_text: "Qidiruv: ism yoki familiya"
                on_text: root.refresh()
        BoxLayout:
            size_hint_y: None
            height: dp(26)
            padding: dp(12), 0
            Lbl:
                id: summary
                tone: "sub"
                font_size: sp(13)
        ListRV:
            id: rv
            viewclass: "PayRow"

# 4. Tolov tarixi (barcha oylar)
<HistScreen>:
    BoxLayout:
        orientation: "vertical"
        TopBar:
            title: "Tolov tarixi"
        BoxLayout:
            size_hint_y: None
            height: dp(52)
            padding: dp(8), dp(4)
            Inp:
                id: f_search
                hint_text: "Qidiruv: ism yoki familiya"
                on_text: root.refresh()
        ListRV:
            id: rv
            viewclass: "InfoRow"

# Ildiz vidjet
ScreenManager:
    transition: NoTransition()
    DashScreen:
        name: "dash"
    StudScreen:
        name: "stud"
    PayScreen:
        name: "pay"
    HistScreen:
        name: "hist"
"""


# ======================================================================
#  INTERFEYS SINFLARI (KV dagi qoidalar shularga ulanadi)
# ======================================================================
class Lbl(Label):
    tone = StringProperty("text")       # text / sub / ok / bad


class TopBar(BoxLayout):
    title = StringProperty("")


class StatCard(BoxLayout):
    title = StringProperty("")
    value = StringProperty("0")
    tint = ListProperty([1, 1, 1, 1])


class Row(BoxLayout):
    """Royxat qatorining umumiy asosi (fon KV da chiziladi)."""


class StudentRow(Row):
    sid = NumericProperty(0)
    title = StringProperty("")
    sub = StringProperty("")
    grp = StringProperty("-")


class PayRow(Row):
    sid = NumericProperty(0)
    title = StringProperty("")
    sub = StringProperty("")
    paid = BooleanProperty(False)


class InfoRow(Row):
    title = StringProperty("")
    sub = StringProperty("")
    tone = StringProperty("sub")


class BaseScreen(Screen):
    def on_pre_enter(self, *args):
        self.refresh()          # ekranga kirishda malumot yangilanadi

    def refresh(self):
        pass


class DashScreen(BaseScreen):
    def refresh(self):
        App.get_running_app().refresh_stats()


class StudScreen(BaseScreen):
    def refresh(self):
        App.get_running_app().load_groups()
        rows = filter_rows(list_students(), self.ids.f_search.text)
        self.ids.rv.data = [{
            "sid": r["id"],
            "title": "%s %s" % (r["first_name"], r["last_name"]),
            "sub": "%s | %s | %s" % (r["phone"], r["level"] or "-", money(r["monthly_fee"])),
            "grp": r["group_name"] or "-",
        } for r in rows]

    def add(self):
        """Qoshish tugmasi: tekshiradi, bazaga yozadi, royxatni yangilaydi."""
        app = App.get_running_app()
        ids = self.ids
        first, last = ids.f_first.text.strip(), ids.f_last.text.strip()
        phone = norm_phone(ids.f_phone.text)
        if not first or not last:
            app.info("Xato", "Ism va familiyani kiriting")
            return
        if len(re.sub(r"\D", "", phone)) < 9:
            app.info("Xato", "Telefon raqami notogri.\nMasalan: 90 123 45 67")
            return
        group = "" if ids.f_group.text == "-" else ids.f_group.text
        add_student(first, last, phone, group, ids.f_level.text.strip(),
                    parse_fee(ids.f_fee.text))
        for name in ("f_first", "f_last", "f_phone", "f_level"):
            ids[name].text = ""
        ids.f_fee.text = str(DEFAULT_FEE)
        app.status = "Qoshildi: %s %s" % (first, last)
        app.refresh_stats()
        self.refresh()


class PayScreen(BaseScreen):
    def refresh(self):
        rows = filter_rows(list_month_payments(), self.ids.f_search.text)
        paid = sum(1 for r in rows if r["is_paid"])
        self.ids.summary.text = "Tolagan: %d     Tolamagan: %d" % (paid, len(rows) - paid)
        data = []
        for r in rows:
            state = ("Tolangan " + (r["paid_date"] or "")) if r["is_paid"] else "Tolanmagan"
            data.append({
                "sid": r["student_id"],
                "title": "%s %s" % (r["first_name"], r["last_name"]),
                "sub": "%s | %s | %s" % (r["group_name"] or "-", money(r["amount"]), state),
                "paid": bool(r["is_paid"]),
            })
        self.ids.rv.data = data


class HistScreen(BaseScreen):
    def refresh(self):
        data = []
        for r in filter_rows(list_history(), self.ids.f_search.text):
            state = ("Tolangan " + (r["paid_date"] or "")) if r["is_paid"] else "Tolanmagan"
            inactive = "" if r["is_active"] else "  (nofaol)"
            data.append({
                "title": "%s   %s %s%s" % (r["month"], r["first_name"], r["last_name"], inactive),
                "sub": "%s | %s | %s" % (r["group_name"] or "-", money(r["amount"]), state),
                "tone": "ok" if r["is_paid"] else "bad",
            })
        self.ids.rv.data = data


# ======================================================================
#  ILOVA
# ======================================================================
class SMSReminderApp(App):
    # Tema ranglari (KV da app.c_xxx). Qiymatlari apply_theme() da qoyiladi.
    c_bg = ListProperty([0.06, 0.09, 0.13, 1])
    c_card = ListProperty([0.10, 0.14, 0.20, 1])
    c_text = ListProperty([0.90, 0.93, 0.96, 1])
    c_sub = ListProperty([0.58, 0.64, 0.72, 1])
    c_inp = ListProperty([0.13, 0.19, 0.28, 1])
    c_ok = ListProperty([0.30, 0.76, 0.54, 1])
    c_bad = ListProperty([1.00, 0.48, 0.48, 1])
    # Tugma ranglari (ikkala temada bir xil)
    c_btn = ListProperty(get_color_from_hex("#2F6FEB"))
    c_btn_dn = ListProperty(get_color_from_hex("#2459C4"))
    c_okb = ListProperty(get_color_from_hex("#2E9E5B"))
    c_okb_dn = ListProperty(get_color_from_hex("#247C47"))
    c_badb = ListProperty(get_color_from_hex("#D64545"))
    c_badb_dn = ListProperty(get_color_from_hex("#A93636"))

    dark = BooleanProperty(True)
    auto_sms = BooleanProperty(False)
    month = StringProperty("")
    status = StringProperty("Tayyor")
    n_total = NumericProperty(0)
    n_paid = NumericProperty(0)
    n_unpaid = NumericProperty(0)
    group_names = ListProperty(["-"])

    # ------------------------------------------------------------ hayot sikli
    def build(self):
        self.title = "SMSReminder"
        set_db_path(os.path.join(self.user_data_dir, "smsreminder.db"))
        init_db()
        self.dark = get_setting("theme", "dark") == "dark"
        self.auto_sms = get_setting("auto_sms", "0") == "1"
        self.apply_theme()
        if platform in ("win", "linux", "macosx"):
            Window.size = (400, 760)            # desktopda telefon razmeri
        Window.softinput_mode = "below_target"  # klaviatura maydonni yopib qoymasin
        Window.bind(on_keyboard=self.on_key)
        return Builder.load_string(KV)

    def on_start(self):
        self.month = cur_month()
        created = prepare_monthly_payments()    # yangi oy yozuvlari avtomatik yaratiladi
        self.load_groups()
        self.refresh_stats()
        if created:
            self.status = "Yangi oy: %d ta tolov yozuvi yaratildi" % created
        if platform == "android":
            try:
                from android.permissions import request_permissions
                request_permissions(["android.permission.SEND_SMS"], self.on_permission)
            except Exception as e:
                print("[RUXSAT XATO]", e)
        else:
            Clock.schedule_once(lambda dt: self.auto_check(), 1)

    def on_permission(self, permissions, grants):
        """SMS ruxsati berilgach avtomatik eslatma ishga tushadi."""
        if grants and all(grants):
            Clock.schedule_once(lambda dt: self.auto_check(), 0.5)

    def on_pause(self):
        return True                             # Android: ilova fonga otganda toxtamasin

    def on_resume(self):
        if cur_month() != self.month:           # ilova ochiq turganda yangi oy boshlandi
            Clock.schedule_once(lambda dt: self.auto_check(), 0.5)
        else:
            self.refresh_stats()

    def on_key(self, window, key, *args):
        """Android Orqaga tugmasi: ichki ekrandan Bosh ekranga qaytaradi."""
        if key == 27 and self.root is not None and self.root.current != "dash":
            self.go("dash")
            return True
        return False

    def auto_check(self):
        """Avtomatik: yangi oy yozuvlari, Avto SMS yoniq bolsa eslatmalar (har biri oyiga 1 marta)."""
        self.month = cur_month()
        prepare_monthly_payments()
        if self.auto_sms:
            sent, failed = check_and_send_reminders()
            if sent or failed:
                self.status = "Avto eslatma: yuborildi %d, xato %d" % (sent, failed)
        self.refresh_stats()

    # ------------------------------------------------------------ tema, navigatsiya
    def apply_theme(self):
        for key, value in THEMES["dark" if self.dark else "light"].items():
            setattr(self, key, get_color_from_hex(value))
        Window.clearcolor = list(self.c_bg)

    def toggle_theme(self):
        self.dark = not self.dark
        set_setting("theme", "dark" if self.dark else "light")
        self.apply_theme()

    def toggle_auto(self):
        self.auto_sms = not self.auto_sms
        set_setting("auto_sms", "1" if self.auto_sms else "0")

    def go(self, name):
        self.root.current = name

    def load_groups(self):
        names = ["-"] + list_groups()
        if names != list(self.group_names):
            self.group_names = names

    def refresh_stats(self):
        self.n_total, self.n_paid, self.n_unpaid = get_stats()

    # ------------------------------------------------------------ oynalar
    def _label(self, text):
        lbl = Label(text=text, halign="center", valign="middle")
        lbl.bind(size=lambda w, s: setattr(w, "text_size", s))
        return lbl

    def info(self, title, text):
        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(10))
        button = Button(text="OK", size_hint_y=None, height=dp(46))
        box.add_widget(self._label(text))
        box.add_widget(button)
        pop = Popup(title=title, content=box, size_hint=(0.9, 0.5))
        button.bind(on_release=pop.dismiss)
        pop.open()
        return pop

    def confirm(self, title, text, on_yes):
        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(10))
        row = BoxLayout(size_hint_y=None, height=dp(46), spacing=dp(10))
        b_no, b_yes = Button(text="Yoq"), Button(text="Ha")
        row.add_widget(b_no)
        row.add_widget(b_yes)
        box.add_widget(self._label(text))
        box.add_widget(row)
        pop = Popup(title=title, content=box, size_hint=(0.9, 0.4))
        b_no.bind(on_release=pop.dismiss)
        b_yes.bind(on_release=lambda *a: (pop.dismiss(), on_yes()))
        pop.open()

    # ------------------------------------------------------------ amallar
    def monthly_check(self):
        """Oylik tekshiruv: yangi oy yozuvlari + tolamaganlarga eslatma SMS."""
        pop = Popup(title="Oylik tekshiruv", content=self._label("SMS yuborilmoqda..."),
                    size_hint=(0.8, 0.3), auto_dismiss=False)
        pop.open()

        def work(dt):
            try:
                created = prepare_monthly_payments()
                sent, failed = check_and_send_reminders()
                text = ("Yangi tolov yozuvlari: %d\nEslatma yuborildi: %d\nXato: %d"
                        % (created, sent, failed))
                if failed and platform == "android":
                    text += "\n\nSMS ruxsatini tekshiring (Sozlamalar > Ilovalar)"
                self.status = "Tekshiruv: yuborildi %d, xato %d" % (sent, failed)
            except Exception as e:
                text = "Xatolik: %s" % e
            pop.dismiss()
            self.month = cur_month()
            self.refresh_stats()
            self.info("Natija", text)

        Clock.schedule_once(work, 0.3)          # avval oyna chizilsin, keyin yuborilsin

    def pay_clicked(self, sid):
        """Tolandi tugmasi: tolovni qabul qiladi va ota-onaga Rahmat SMS yuboradi."""
        sms_ok = confirm_payment(sid)
        if sms_ok is None:
            self.status = "Bu tolov allaqachon qabul qilingan"
        else:
            self.status = "Tolov qabul qilindi. Rahmat SMS: %s" % (
                "yuborildi" if sms_ok else "XATO")
        self.root.get_screen("pay").refresh()
        self.refresh_stats()

    def ask_delete(self, sid, title):
        def do():
            delete_student(sid)
            self.status = "Ochirildi: %s" % title
            self.root.get_screen("stud").refresh()
            self.refresh_stats()
        self.confirm("Ochirish", "%s royxatdan ochirilsinmi?" % title, do)

    def group_picked(self, row, text):
        """Qatordagi dropdown dan guruh tanlanganda. Dastur ozi qoygan matnni etiborsiz qoldiradi."""
        if not text or text == row.grp:
            return
        set_student_group(row.sid, "" if text == "-" else text)
        row.grp = text
        self.root.get_screen("stud").refresh()

    def new_group_popup(self):
        box = BoxLayout(orientation="vertical", padding=dp(10), spacing=dp(10))
        field = TextInput(hint_text="Guruh nomi", multiline=False,
                          size_hint_y=None, height=dp(44))
        button = Button(text="Qoshish", size_hint_y=None, height=dp(46))
        box.add_widget(field)
        box.add_widget(button)
        pop = Popup(title="Yangi guruh", content=box, size_hint=(0.9, 0.35))

        def save(*args):
            name = field.text.strip()
            if not name:
                return
            add_group(name)
            self.load_groups()
            self.root.get_screen("stud").ids.f_group.text = name    # formada tanlab qoyiladi
            pop.dismiss()

        button.bind(on_release=save)
        field.bind(on_text_validate=save)
        pop.open()
        Clock.schedule_once(lambda dt: setattr(field, "focus", True), 0.2)

    # ------------------------------------------------------------ eksport, backup
    def saved_popup(self, path):
        public = publish_to_downloads(path)
        text = "Fayl saqlandi:\n%s" % path
        if public:
            text += "\n\nNusxa (Yuklamalar): %s" % public
        self.status = "Saqlandi: %s" % os.path.basename(path)
        self.info("Tayyor", text)

    def export_report(self, kind):
        """kind = xlsx (Excel, openpyxl) yoki pdf."""
        try:
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            path = os.path.join(export_dir(), "hisobot_%s_%s.%s" % (cur_month(), stamp, kind))
            if kind == "xlsx":
                export_excel(path)
            else:
                export_pdf(path)
            self.saved_popup(path)
        except ImportError:
            self.info("Xato", "openpyxl topilmadi.\nbuildozer.spec requirements ga\n"
                              "openpyxl,et_xmlfile qoshing")
        except Exception as e:
            self.info("Xato", str(e))

    def backup(self):
        try:
            stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            path = os.path.join(export_dir(), "backup_%s.json" % stamp)
            backup_json(path)
            self.saved_popup(path)
        except Exception as e:
            self.info("Xato", str(e))

    def restore_popup(self):
        """Backup (JSON) faylni tanlab, malumotlarni tiklaydi."""
        try:
            start = export_dir()
        except Exception:
            start = os.path.expanduser("~")
        chooser = FileChooserListView(path=start, filters=["*.json"])
        row = BoxLayout(size_hint_y=None, height=dp(46), spacing=dp(8))
        b_no, b_ok = Button(text="Bekor"), Button(text="Tiklash")
        row.add_widget(b_no)
        row.add_widget(b_ok)
        box = BoxLayout(orientation="vertical", spacing=dp(8), padding=dp(8))
        box.add_widget(chooser)
        box.add_widget(row)
        pop = Popup(title="Backup faylni tanlang", content=box, size_hint=(0.95, 0.9))

        def start_restore(*args):
            if not chooser.selection:
                return
            path = chooser.selection[0]

            def do():
                try:
                    restore_json(path)
                    prepare_monthly_payments()
                    self.month = cur_month()
                    self.load_groups()
                    self.refresh_stats()
                    pop.dismiss()
                    self.status = "Malumotlar tiklandi"
                    self.info("Tayyor", "Malumotlar tiklandi")
                except Exception as e:
                    self.info("Xato", "Tiklab bolmadi: %s" % e)

            self.confirm("Tiklash", "Joriy malumotlar ochiriladi.\nDavom etilsinmi?", do)

        b_no.bind(on_release=pop.dismiss)
        b_ok.bind(on_release=start_restore)
        pop.open()


if __name__ == "__main__":
    SMSReminderApp().run()
