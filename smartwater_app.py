import sqlite3
from openpyxl import Workbook
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from datetime import datetime
from pywebio import start_server
from pywebio.output import *
from pywebio.input import *
from pywebio.session import hold

DB_NAME = "smartwater.db"

# إنشاء قاعدة البيانات
def init_db():
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()
    c.execute('''CREATE TABLE IF NOT EXISTS members (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT,
        phone TEXT,
        address TEXT
    )''')
    c.execute('''CREATE TABLE IF NOT EXISTS billing (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        member_name TEXT,
        amount REAL,
        status TEXT
    )''')
    c.execute('''CREATE TABLE IF NOT EXISTS maintenance (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        title TEXT,
        description TEXT,
        date TEXT
    )''')
    conn.commit()
    conn.close()

# تنفيذ استعلام
def query_db(query, params=(), fetch=False):
    conn = sqlite3.connect(DB_NAME)
    c = conn.cursor()
    c.execute(query, params)
    data = c.fetchall() if fetch else None
    conn.commit()
    conn.close()
    return data

# تصميم الصفحة
def page_header(title):
    put_html(f"""
    <div style='background:linear-gradient(90deg,#0077b6,#00b4d8);
                color:white;padding:15px;text-align:center;
                font-size:24px;font-weight:bold;border-radius:8px;margin-bottom:15px;'>
        💧 {title} 💧
    </div>
    """)

def footer():
    put_html("""
    <hr>
    <div style='text-align:center;color:#555;font-size:13px;margin-top:10px;'>
        © 2025 جمعية تسيير بئر الخلالقة - SmartWater System
    </div>
    """)

# الصفحة الرئيسية
def main_page():
    clear()
    page_header("نظام SmartWater - الصفحة الرئيسية")

    # الإحصائيات
    members_count = query_db("SELECT COUNT(*) FROM members", fetch=True)[0][0]
    bills_count = query_db("SELECT COUNT(*) FROM billing", fetch=True)[0][0]
    unpaid_count = query_db("SELECT COUNT(*) FROM billing WHERE status='غير مدفوعة'", fetch=True)[0][0]
    maintenance_count = query_db("SELECT COUNT(*) FROM maintenance", fetch=True)[0][0]

    put_html(f"""
    <div style='display:grid;grid-template-columns:repeat(auto-fit,minmax(200px,1fr));
                gap:20px;text-align:center;margin:30px 0;'>
        <div style='background:#0077b6;color:white;padding:20px;border-radius:12px;box-shadow:0 2px 5px rgba(0,0,0,0.2);'>
            <h3>👥 المنخرطين</h3><h2>{members_count}</h2>
        </div>
        <div style='background:#00b4d8;color:white;padding:20px;border-radius:12px;box-shadow:0 2px 5px rgba(0,0,0,0.2);'>
            <h3>💵 الفواتير</h3><h2>{bills_count}</h2>
        </div>
        <div style='background:#ef476f;color:white;padding:20px;border-radius:12px;box-shadow:0 2px 5px rgba(0,0,0,0.2);'>
            <h3>❌ غير مدفوعة</h3><h2>{unpaid_count}</h2>
        </div>
        <div style='background:#06d6a0;color:white;padding:20px;border-radius:12px;box-shadow:0 2px 5px rgba(0,0,0,0.2);'>
            <h3>🔧 الصيانة</h3><h2>{maintenance_count}</h2>
        </div>
    </div>
    """)

    put_html("<div style='text-align:center;font-size:18px;color:#0077b6;'>👇 اختر القسم:</div><br>")
    put_buttons(
        ["👥 المنخرطين", "💵 الفواتير", "🔧 الصيانة", "⚙️ الإعدادات"],
        onclick=[lambda _: show_members(), lambda _: show_billing(), lambda _: show_maintenance(), lambda _: settings_page()],
        outline=True
    )

    footer()

# 👥 المنخرطين
def show_members():
    clear()
    page_header("👥 إدارة المنخرطين")
    data = query_db("SELECT * FROM members", fetch=True)
    if not data:
        put_warning("❌ لا يوجد أي منخرط بعد.")
    else:
        table = [["#", "الاسم", "الهاتف", "العنوان", "تحكم"]]
        for i, (id, name, phone, address) in enumerate(data, start=1):
            table.append([
                i, name, phone, address,
                put_buttons(
                    ["✏️ تعديل", "🗑️ حذف"],
                    onclick=[
                        lambda _, id=id, name=name, phone=phone, address=address: edit_member(id, name, phone, address),
                        lambda _, id=id: delete_member(id)
                    ],
                    small=True
                )
            ])
        put_table(table, header=True)
    put_buttons(["➕ إضافة منخرط", "🏠 رجوع"], onclick=[lambda _: add_member(), lambda _: main_page()])
    footer()

def add_member():
    clear()
    page_header("➕ إضافة منخرط جديد")
    data = input_group("معلومات المنخرط:", [
        input("الاسم الكامل", name="name", required=True),
        input("رقم الهاتف", name="phone", required=True),
        input("العنوان", name="address", required=True)
    ])
    query_db("INSERT INTO members (name, phone, address) VALUES (?, ?, ?)",
             (data["name"], data["phone"], data["address"]))
    toast("✅ تمت الإضافة بنجاح", color="success")
    show_members()

def edit_member(id, name, phone, address):
    clear()
    page_header(f"✏️ تعديل بيانات {name}")
    data = input_group("تحديث المعلومات:", [
        input("الاسم الكامل", name="name", value=name),
        input("رقم الهاتف", name="phone", value=phone),
        input("العنوان", name="address", value=address)
    ])
    query_db("UPDATE members SET name=?, phone=?, address=? WHERE id=?",
             (data["name"], data["phone"], data["address"], id))
    toast("✅ تم التعديل", color="info")
    show_members()

def delete_member(id):
    confirm = actions("هل تريد حذف هذا المنخرط؟", buttons=["نعم", "لا"])
    if confirm == "نعم":
        query_db("DELETE FROM members WHERE id=?", (id,))
        toast("🗑️ تم الحذف", color="warn")
    show_members()

# 💵 الفواتير
def show_billing():
    clear()
    page_header("💵 إدارة الفواتير")
    data = query_db("SELECT * FROM billing", fetch=True)
    if not data:
        put_info("لا توجد فواتير بعد.")
    else:
        table = [["#", "المنخرط", "المبلغ", "الحالة", "تحكم"]]
        for i, (id, member_name, amount, status) in enumerate(data, start=1):
            table.append([
                i, member_name, f"{amount:.2f} درهم",
                "✅ مدفوعة" if status == "مدفوعة" else "❌ غير مدفوعة",
                put_buttons(
                    ["✏️ تعديل", "🗑️ حذف"],
                    onclick=[
                        lambda _, id=id, member_name=member_name, amount=amount, status=status: edit_bill(id, member_name, amount, status),
                        lambda _, id=id: delete_bill(id)
                    ],
                    small=True
                )
            ])
        put_table(table, header=True)
    put_buttons(["➕ إضافة فاتورة", "🏠 رجوع"], onclick=[lambda _: add_bill(), lambda _: main_page()])
    footer()

def add_bill():
    clear()
    page_header("➕ إضافة فاتورة جديدة")
    members = query_db("SELECT name FROM members", fetch=True)
    if not members:
        put_error("لا يوجد أي منخرطين. أضف منخرطين أولاً.")
        put_buttons(["🏠 رجوع"], onclick=[lambda _: main_page()])
        return
    member_names = [m[0] for m in members]
    data = input_group("معلومات الفاتورة:", [
        select("المنخرط", member_names, name="member_name", required=True),
        input("المبلغ (درهم)", name="amount", type=FLOAT, required=True),
        select("الحالة", ["مدفوعة", "غير مدفوعة"], name="status", required=True)
    ])
    query_db("INSERT INTO billing (member_name, amount, status) VALUES (?, ?, ?)",
             (data["member_name"], data["amount"], data["status"]))
    toast("✅ تمت إضافة الفاتورة", color="success")
    show_billing()

def edit_bill(id, member_name, amount, status):
    clear()
    page_header(f"✏️ تعديل فاتورة {member_name}")
    members = query_db("SELECT name FROM members", fetch=True)
    member_names = [m[0] for m in members]
    data = input_group("تحديث الفاتورة:", [
        select("المنخرط", member_names, value=member_name, name="member_name"),
        input("المبلغ (درهم)", value=str(amount), name="amount", type=FLOAT),
        select("الحالة", ["مدفوعة", "غير مدفوعة"], value=status, name="status")
    ])
    query_db("UPDATE billing SET member_name=?, amount=?, status=? WHERE id=?",
             (data["member_name"], data["amount"], data["status"], id))
    toast("✅ تم التعديل", color="info")
    show_billing()

def delete_bill(id):
    confirm = actions("هل تريد حذف هذه الفاتورة؟", buttons=["نعم", "لا"])
    if confirm == "نعم":
        query_db("DELETE FROM billing WHERE id=?", (id,))
        toast("🗑️ تم الحذف", color="warn")
    show_billing()

# 🔧 الصيانة
def show_maintenance():
    clear()
    page_header("🔧 إدارة الصيانة")
    data = query_db("SELECT * FROM maintenance", fetch=True)
    if not data:
        put_info("لا توجد مهام صيانة بعد.")
    else:
        table = [["#", "العنوان", "الوصف", "التاريخ", "تحكم"]]
        for i, (id, title, description, date) in enumerate(data, start=1):
            table.append([
                i, title, description, date,
                put_buttons(
                    ["✏️ تعديل", "🗑️ حذف"],
                    onclick=[
                        lambda _, id=id, title=title, description=description, date=date: edit_maintenance(id, title, description, date),
                        lambda _, id=id: delete_maintenance(id)
                    ],
                    small=True
                )
            ])
        put_table(table, header=True)
    put_buttons(["➕ إضافة مهمة", "🏠 رجوع"], onclick=[lambda _: add_maintenance(), lambda _: main_page()])
    footer()

def add_maintenance():
    clear()
    page_header("➕ إضافة مهمة صيانة")
    data = input_group("معلومات المهمة:", [
        input("العنوان", name="title", required=True),
        textarea("الوصف", name="description", required=True),
        input("التاريخ", name="date", type=DATE, required=True)
    ])
    query_db("INSERT INTO maintenance (title, description, date) VALUES (?, ?, ?)",
             (data["title"], data["description"], data["date"]))
    toast("✅ تمت الإضافة", color="success")
    show_maintenance()

def edit_maintenance(id, title, description, date):
    clear()
    page_header(f"✏️ تعديل مهمة {title}")
    data = input_group("تحديث المهمة:", [
        input("العنوان", value=title, name="title"),
        textarea("الوصف", value=description, name="description"),
        input("التاريخ", value=date, name="date", type=DATE)
    ])
    query_db("UPDATE maintenance SET title=?, description=?, date=? WHERE id=?",
             (data["title"], data["description"], data["date"], id))
    toast("✅ تم التعديل", color="info")
    show_maintenance()

def delete_maintenance(id):
    confirm = actions("هل تريد حذف هذه المهمة؟", buttons=["نعم", "لا"])
    if confirm == "نعم":
        query_db("DELETE FROM maintenance WHERE id=?", (id,))
        toast("🗑️ تم الحذف", color="warn")
    show_maintenance()

# ⚙️ الإعدادات
def settings_page():
    clear()
    page_header("⚙️ الإعدادات")
    put_buttons([
        "📊 تصدير البيانات إلى Excel",
        "📄 تصدير البيانات إلى PDF",
        "🗑️ حذف جميع البيانات",
        "🏠 رجوع"
    ], onclick=[
        lambda _: export_excel(),
        lambda _: export_pdf(),
        lambda _: clear_all_data(),
        lambda _: main_page()
    ])
    footer()

def export_excel():
    wb = Workbook()
    ws_members = wb.active
    ws_members.title = "المنخرطين"
    ws_members.append(["الاسم", "الهاتف", "العنوان"])
    members = query_db("SELECT name, phone, address FROM members", fetch=True)
    for m in members:
        ws_members.append(m)

    ws_billing = wb.create_sheet("الفواتير")
    ws_billing.append(["المنخرط", "المبلغ", "الحالة"])
    bills = query_db("SELECT member_name, amount, status FROM billing", fetch=True)
    for b in bills:
        ws_billing.append(b)

    ws_maintenance = wb.create_sheet("الصيانة")
    ws_maintenance.append(["العنوان", "الوصف", "التاريخ"])
    maint = query_db("SELECT title, description, date FROM maintenance", fetch=True)
    for m in maint:
        ws_maintenance.append(m)

    wb.save("smartwater_data.xlsx")
    toast("✅ تم التصدير إلى Excel", color="success")

def export_pdf():
    c = canvas.Canvas("smartwater_report.pdf", pagesize=A4)
    c.setFont("Helvetica-Bold", 16)
    c.drawString(200, 800, "تقرير نظام SmartWater")
    c.setFont("Helvetica", 12)
    c.drawString(50, 750, f"تاريخ التقرير: {datetime.now().strftime('%Y-%m-%d %H:%M')}")

    y = 700
    members = query_db("SELECT name, phone, address FROM members", fetch=True)
    c.drawString(50, y, "المنخرطين:")
    y -= 20
    for m in members:
        c.drawString(50, y, f"{m[0]} - {m[1]} - {m[2]}")
        y -= 15

    y -= 30
    bills = query_db("SELECT member_name, amount, status FROM billing", fetch=True)
    c.drawString(50, y, "الفواتير:")
    y -= 20
    for b in bills:
        c.drawString(50, y, f"{b[0]} - {b[1]} درهم - {b[2]}")
        y -= 15

    c.save()
    toast("✅ تم التصدير إلى PDF", color="success")

def clear_all_data():
    confirm = actions("هل تريد حذف جميع البيانات؟ هذا الإجراء لا يمكن التراجع عنه!", buttons=["نعم", "لا"])
    if confirm == "نعم":
        query_db("DELETE FROM members")
        query_db("DELETE FROM billing")
        query_db("DELETE FROM maintenance")
        toast("🗑️ تم حذف جميع البيانات", color="warn")
    settings_page()

# تشغيل التطبيق
if __name__ == "__main__":
    init_db()
    start_server(main_page, port=8080, debug=True)
    hold()
