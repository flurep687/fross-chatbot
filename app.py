"""
FROSS LINE Chatbot — บันทึกรายรับ-รายจ่ายผ่าน LINE
Deploy บน Render.com | เชื่อม Google Sheets อัตโนมัติ
"""

import os
import re
import json
import datetime
import gspread
from flask import Flask, request, abort
from linebot.v3 import WebhookHandler
from linebot.v3.exceptions import InvalidSignatureError
from linebot.v3.messaging import (
    Configuration, ApiClient, MessagingApi,
    ReplyMessageRequest, TextMessage
)
from linebot.v3.webhooks import MessageEvent, TextMessageContent
from google.oauth2.service_account import Credentials

# ──────────────────────────────────────────────
# ตั้งค่าจาก Environment Variables (ใส่ใน Render)
# ──────────────────────────────────────────────
LINE_CHANNEL_SECRET      = os.environ.get("LINE_CHANNEL_SECRET", "")
LINE_CHANNEL_ACCESS_TOKEN = os.environ.get("LINE_CHANNEL_ACCESS_TOKEN", "")
GOOGLE_SHEET_ID          = os.environ.get("GOOGLE_SHEET_ID", "")
GOOGLE_CREDENTIALS_JSON  = os.environ.get("GOOGLE_CREDENTIALS_JSON", "")

app = Flask(__name__)
handler = WebhookHandler(LINE_CHANNEL_SECRET)
configuration = Configuration(access_token=LINE_CHANNEL_ACCESS_TOKEN)

# ──────────────────────────────────────────────
# เชื่อมต่อ Google Sheets
# ──────────────────────────────────────────────
def get_sheet():
    """เปิด Google Sheet แท็บ Transactions"""
    creds_dict = json.loads(GOOGLE_CREDENTIALS_JSON)
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
    client = gspread.authorize(creds)
    spreadsheet = client.open_by_key(GOOGLE_SHEET_ID)
    return spreadsheet.worksheet("Transactions")

# ──────────────────────────────────────────────
# หมวดหมู่อัตโนมัติ (keyword matching)
# ──────────────────────────────────────────────
INCOME_KEYWORDS = {
    "กาแฟ": "ขายสินค้า (ม.40(8))",
    "ไอศกรีม": "ขายสินค้า (ม.40(8))",
    "เครื่องดื่ม": "ขายสินค้า (ม.40(8))",
    "ขาย": "ขายสินค้า (ม.40(8))",
    "grab": "ขายสินค้า (ม.40(8))",
    "lineman": "ขายสินค้า (ม.40(8))",
    "line man": "ขายสินค้า (ม.40(8))",
    "บริการ": "รายได้บริการ (ม.40(2))",
    "เช่า": "ค่าเช่า (ม.40(5))",
}

COGS_KEYWORDS = {
    "วัตถุดิบ": "ซื้อสินค้า/วัตถุดิบ",
    "สินค้า": "ซื้อสินค้า/วัตถุดิบ",
    "นม": "ซื้อสินค้า/วัตถุดิบ",
    "กาแฟ": "ซื้อสินค้า/วัตถุดิบ",
    "บรรจุภัณฑ์": "ค่าบรรจุภัณฑ์",
    "แก้ว": "ค่าบรรจุภัณฑ์",
    "ถุง": "ค่าบรรจุภัณฑ์",
    "ซื้อ": "ซื้อสินค้า/วัตถุดิบ",
}

OTHER_EXPENSE_KEYWORDS = {
    "เช่า": "ค่าเช่าร้าน/สำนักงาน",
    "ไฟ": "ค่าน้ำ-ค่าไฟ",
    "น้ำ": "ค่าน้ำ-ค่าไฟ",
    "ไฟฟ้า": "ค่าน้ำ-ค่าไฟ",
    "โทรศัพท์": "ค่าโทรศัพท์/อินเทอร์เน็ต",
    "เน็ต": "ค่าโทรศัพท์/อินเทอร์เน็ต",
    "internet": "ค่าโทรศัพท์/อินเทอร์เน็ต",
    "โฆษณา": "ค่าโฆษณา/การตลาด",
    "แอด": "ค่าโฆษณา/การตลาด",
    "น้ำมัน": "ค่าพาหนะ/น้ำมัน",
    "รถ": "ค่าพาหนะ/น้ำมัน",
    "เงินเดือน": "ค่าแรงพนักงาน",
    "ค่าแรง": "ค่าแรงพนักงาน",
    "พนักงาน": "ค่าแรงพนักงาน",
    "ซ่อม": "ค่าซ่อมแซม/บำรุงรักษา",
    "ประกัน": "ค่าประกันภัย",
}


def guess_category(text, entry_type, sub_type=None):
    """เดาหมวดหมู่จากคีย์เวิร์ดในข้อความ"""
    text_lower = text.lower()
    if entry_type == "รายรับ":
        for kw, cat in INCOME_KEYWORDS.items():
            if kw in text_lower:
                return cat
        return "ขายสินค้า (ม.40(8))"
    elif sub_type == "ซื้อสินค้า":
        for kw, cat in COGS_KEYWORDS.items():
            if kw in text_lower:
                return cat
        return "ซื้อสินค้า/วัตถุดิบ"
    else:
        for kw, cat in OTHER_EXPENSE_KEYWORDS.items():
            if kw in text_lower:
                return cat
        return "รายจ่ายอื่นๆ (ระบุในหมายเหตุ)"


# ──────────────────────────────────────────────
# บันทึกลง Google Sheets
# ──────────────────────────────────────────────
def append_transaction(entry_type, sub_type, amount, description, category, account="เงินสด"):
    """เพิ่มแถวใหม่ใน Sheet Transactions"""
    sheet = get_sheet()

    # หาแถวว่างแถวแรก (เริ่มที่แถว 6)
    col_a = sheet.col_values(1)  # คอลัมน์ A (วันที่)
    next_row = max(6, len(col_a) + 1)

    # วันที่ไทย
    today = datetime.date.today()
    thai_year = today.year + 543
    date_str = f"{today.day:02d}/{today.month:02d}/{thai_year}"

    # เตรียมข้อมูลแต่ละคอลัมน์
    income  = amount if entry_type == "รายรับ" else ""
    cogs    = amount if sub_type == "ซื้อสินค้า" else ""
    other   = amount if sub_type == "รายจ่ายอื่น" else ""

    row_data = [
        date_str,        # A: วันที่
        entry_type,      # B: ประเภท
        category,        # C: หมวดหมู่
        description,     # D: รายการ
        income,          # E: รายรับ
        cogs,            # F: รายจ่าย ซื้อสินค้า
        other,           # G: รายจ่าย อื่นๆ
        account,         # H: บัญชี
        "",              # I: ยอดคงเหลือ (สูตรอัตโนมัติ)
        "",              # J: เลขใบเสร็จ
        "",              # K: หมายเหตุ
    ]
    sheet.insert_row(row_data, next_row)

    # ใส่สูตร Running Balance
    if next_row == 6:
        balance_formula = f"=IFERROR(IF(A{next_row}=\"\",\"\",E{next_row}-F{next_row}-G{next_row}),\"\")"
    else:
        balance_formula = f"=IFERROR(IF(A{next_row}=\"\",\"\",I{next_row-1}+E{next_row}-F{next_row}-G{next_row}),\"\")"
    sheet.update_cell(next_row, 9, balance_formula)

    return date_str


def get_balance():
    """ดึงยอดคงเหลือล่าสุด"""
    sheet = get_sheet()
    col_i = sheet.col_values(9)  # คอลัมน์ I (ยอดคงเหลือ)
    values = [v for v in col_i[5:] if v not in ("", "ยอดคงเหลือสะสม\n(บาท)")]
    if not values:
        return 0
    try:
        return float(str(values[-1]).replace(",", ""))
    except:
        return 0


def get_monthly_summary():
    """สรุปรายเดือนนี้"""
    sheet = get_sheet()
    records = sheet.get_all_values()

    this_month = datetime.date.today().month
    this_year_th = datetime.date.today().year + 543

    total_income = 0
    total_cogs = 0
    total_other = 0
    count = 0

    for row in records[5:]:  # เริ่มที่แถว 6 (index 5)
        if len(row) < 7 or not row[0]:
            continue
        try:
            parts = row[0].split("/")
            if len(parts) == 3 and int(parts[1]) == this_month and int(parts[2]) == this_year_th:
                income = float(str(row[4]).replace(",", "") or 0) if row[4] else 0
                cogs   = float(str(row[5]).replace(",", "") or 0) if row[5] else 0
                other  = float(str(row[6]).replace(",", "") or 0) if row[6] else 0
                total_income += income
                total_cogs   += cogs
                total_other  += other
                count += 1
        except:
            continue

    net = total_income - total_cogs - total_other
    return total_income, total_cogs, total_other, net, count


# ──────────────────────────────────────────────
# แปลงข้อความ LINE → คำสั่ง
# ──────────────────────────────────────────────
def parse_message(text):
    """
    รูปแบบที่รองรับ:
      รับ 1500 ขายกาแฟ
      จ่าย 800 ซื้อวัตถุดิบ
      จ่ายอื่น 500 ค่าไฟ
      จ่าย 1200 ค่าเช่า [ธนาคาร]
      ยอด
      สรุป
      ? หรือ ช่วย
    """
    t = text.strip()

    # ──── ดูยอดคงเหลือ ────
    if t in ["ยอด", "balance", "เงิน", "คงเหลือ"]:
        return ("balance", None, None, None, None)

    # ──── สรุปเดือน ────
    if t in ["สรุป", "summary", "รายเดือน", "เดือนนี้"]:
        return ("summary", None, None, None, None)

    # ──── ช่วยเหลือ ────
    if t in ["?", "ช่วย", "help", "คำสั่ง", "วิธีใช้"]:
        return ("help", None, None, None, None)

    # ──── รายรับ: รับ [จำนวน] [รายการ] ────
    m = re.match(r"^รับ\s+([\d,]+(?:\.\d+)?)\s+(.+)$", t, re.IGNORECASE)
    if m:
        amount = float(m.group(1).replace(",", ""))
        desc   = m.group(2).strip()
        return ("income", amount, desc, None, None)

    # ──── รายจ่ายซื้อสินค้า: จ่าย [จำนวน] [รายการ] ────
    m = re.match(r"^จ่าย\s+([\d,]+(?:\.\d+)?)\s+(.+)$", t, re.IGNORECASE)
    if m:
        amount = float(m.group(1).replace(",", ""))
        desc   = m.group(2).strip()
        # แยก account ถ้ามี [xxx] ท้าย
        acc_match = re.search(r"\[(.+?)\]$", desc)
        account = acc_match.group(1) if acc_match else "เงินสด"
        desc = re.sub(r"\s*\[.+?\]$", "", desc).strip()
        return ("expense_cogs", amount, desc, None, account)

    # ──── รายจ่ายอื่นๆ: จ่ายอื่น [จำนวน] [รายการ] ────
    m = re.match(r"^จ่ายอื่น\s+([\d,]+(?:\.\d+)?)\s+(.+)$", t, re.IGNORECASE)
    if m:
        amount = float(m.group(1).replace(",", ""))
        desc   = m.group(2).strip()
        acc_match = re.search(r"\[(.+?)\]$", desc)
        account = acc_match.group(1) if acc_match else "เงินสด"
        desc = re.sub(r"\s*\[.+?\]$", "", desc).strip()
        return ("expense_other", amount, desc, None, account)

    return ("unknown", None, None, None, None)


def format_thb(amount):
    return f"฿{amount:,.2f}"


# ──────────────────────────────────────────────
# สร้างข้อความตอบกลับ
# ──────────────────────────────────────────────
def build_reply(text):
    cmd, amount, desc, _, account = parse_message(text)

    try:
        if cmd == "income":
            category = guess_category(desc, "รายรับ")
            date_str = append_transaction("รายรับ", None, amount, desc, category, account or "เงินสด")
            balance  = get_balance()
            return (
                f"✅ บันทึกรายรับแล้ว!\n"
                f"─────────────────\n"
                f"📅 วันที่: {date_str}\n"
                f"💰 รายรับ: {format_thb(amount)}\n"
                f"📂 หมวด: {category}\n"
                f"📝 รายการ: {desc}\n"
                f"─────────────────\n"
                f"💵 ยอดคงเหลือ: {format_thb(balance)}"
            )

        elif cmd == "expense_cogs":
            category = guess_category(desc, "รายจ่าย", "ซื้อสินค้า")
            date_str = append_transaction("รายจ่าย", "ซื้อสินค้า", amount, desc, category, account)
            balance  = get_balance()
            return (
                f"✅ บันทึกรายจ่ายแล้ว!\n"
                f"─────────────────\n"
                f"📅 วันที่: {date_str}\n"
                f"🛒 ซื้อสินค้า: {format_thb(amount)}\n"
                f"📂 หมวด: {category}\n"
                f"📝 รายการ: {desc}\n"
                f"🏦 บัญชี: {account}\n"
                f"─────────────────\n"
                f"💵 ยอดคงเหลือ: {format_thb(balance)}"
            )

        elif cmd == "expense_other":
            category = guess_category(desc, "รายจ่าย", "รายจ่ายอื่น")
            date_str = append_transaction("รายจ่าย", "รายจ่ายอื่น", amount, desc, category, account)
            balance  = get_balance()
            return (
                f"✅ บันทึกรายจ่ายแล้ว!\n"
                f"─────────────────\n"
                f"📅 วันที่: {date_str}\n"
                f"💸 ค่าใช้จ่ายอื่น: {format_thb(amount)}\n"
                f"📂 หมวด: {category}\n"
                f"📝 รายการ: {desc}\n"
                f"🏦 บัญชี: {account}\n"
                f"─────────────────\n"
                f"💵 ยอดคงเหลือ: {format_thb(balance)}"
            )

        elif cmd == "balance":
            balance = get_balance()
            return (
                f"💵 ยอดคงเหลือล่าสุด\n"
                f"─────────────────\n"
                f"{format_thb(balance)}"
            )

        elif cmd == "summary":
            inc, cogs, other, net, count = get_monthly_summary()
            month_th = ["","ม.ค.","ก.พ.","มี.ค.","เม.ย.","พ.ค.","มิ.ย.",
                        "ก.ค.","ส.ค.","ก.ย.","ต.ค.","พ.ย.","ธ.ค."][datetime.date.today().month]
            emoji = "📈" if net >= 0 else "📉"
            return (
                f"📊 สรุปประจำเดือน {month_th}\n"
                f"─────────────────\n"
                f"💰 รายรับรวม:       {format_thb(inc)}\n"
                f"🛒 ซื้อสินค้า:      {format_thb(cogs)}\n"
                f"💸 ค่าใช้จ่ายอื่น:  {format_thb(other)}\n"
                f"─────────────────\n"
                f"{emoji} กำไรสุทธิ:     {format_thb(net)}\n"
                f"📋 รายการทั้งหมด: {count} รายการ"
            )

        elif cmd == "help":
            return (
                "📱 FROSS คำสั่งบันทึกบัญชี\n"
                "═══════════════════\n"
                "💰 บันทึกรายรับ:\n"
                "  รับ 1500 ขายกาแฟ\n"
                "  รับ 3500 GrabFood\n\n"
                "🛒 บันทึกซื้อสินค้า:\n"
                "  จ่าย 800 ซื้อวัตถุดิบ\n"
                "  จ่าย 500 ซื้อนม [KBank]\n\n"
                "💸 บันทึกค่าใช้จ่ายอื่น:\n"
                "  จ่ายอื่น 5000 ค่าเช่า\n"
                "  จ่ายอื่น 1200 ค่าไฟ\n\n"
                "📊 ดูข้อมูล:\n"
                "  ยอด → ยอดคงเหลือ\n"
                "  สรุป → สรุปเดือนนี้\n"
                "═══════════════════\n"
                "💡 ระบุบัญชีด้วย [บัญชี]\n"
                "เช่น: จ่าย 800 วัตถุดิบ [KBank]"
            )

        else:
            return (
                "❓ ไม่เข้าใจคำสั่ง\n"
                "พิมพ์ ? เพื่อดูคำสั่งทั้งหมด\n\n"
                "ตัวอย่าง:\n"
                "  รับ 1500 ขายกาแฟ\n"
                "  จ่าย 800 ซื้อวัตถุดิบ\n"
                "  จ่ายอื่น 500 ค่าไฟ"
            )

    except Exception as e:
        return f"⚠️ เกิดข้อผิดพลาด: {str(e)}\nกรุณาลองใหม่อีกครั้ง"


# ──────────────────────────────────────────────
# LINE Webhook
# ──────────────────────────────────────────────
@app.route("/webhook", methods=["POST"])
def webhook():
    signature = request.headers.get("X-Line-Signature", "")
    body = request.get_data(as_text=True)
    try:
        handler.handle(body, signature)
    except InvalidSignatureError:
        abort(400)
    return "OK"


@handler.add(MessageEvent, message=TextMessageContent)
def handle_message(event):
    user_text = event.message.text
    reply_text = build_reply(user_text)

    with ApiClient(configuration) as api_client:
        line_bot_api = MessagingApi(api_client)
        line_bot_api.reply_message_with_http_info(
            ReplyMessageRequest(
                reply_token=event.reply_token,
                messages=[TextMessage(text=reply_text)],
            )
        )


@app.route("/", methods=["GET"])
def index():
    return "🟢 FROSS Chatbot กำลังทำงาน!", 200


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8080))
    app.run(host="0.0.0.0", port=port)
