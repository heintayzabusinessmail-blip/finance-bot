import json, os, requests
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from telegram import Update
from telegram.ext import ApplicationBuilder, MessageHandler, CommandHandler, filters, ContextTypes

# ══════════════════════════════════════════════════════════════════════════════
BOT_TOKEN  = "8951589082:AAG3ZLW-t4rby9YNO7pgPUV45-UKHb8eZwc"
GEMINI_KEY = "AIzaSyA3rKrS9wKYW1kzFcxYDzy_0r1FdfNLwVE"
# ══════════════════════════════════════════════════════════════════════════════

EXCEL_FILE = "finances.xlsx"

HEADER_FILL  = PatternFill("solid", start_color="1F4E79")
INCOME_FILL  = PatternFill("solid", start_color="E2EFDA")
EXPENSE_FILL = PatternFill("solid", start_color="FCE4D6")
HEADER_FONT  = Font(bold=True, color="FFFFFF", name="Arial", size=11)
DATA_FONT    = Font(name="Arial", size=10)
THIN         = Side(style="thin")
BORDER       = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

def init_excel():
    if os.path.exists(EXCEL_FILE):
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Transactions"
    headers = ["Date", "Time", "Type", "Category", "Amount (Rp)", "Note"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font      = HEADER_FONT
        cell.fill      = HEADER_FILL
        cell.border    = BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 10
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 18
    ws.column_dimensions["F"].width = 32
    ws.row_dimensions[1].height = 22
    ws2 = wb.create_sheet("Summary")
    ws2["A1"] = "Finance Summary"
    ws2["A1"].font = Font(bold=True, size=14, color="1F4E79", name="Arial")
    ws2["A3"] = "Total Income (Rp)"
    ws2["A4"] = "Total Expenses (Rp)"
    ws2["A5"] = "Net Balance (Rp)"
    ws2["B3"] = '=SUMIF(Transactions!C:C,"income",Transactions!E:E)'
    ws2["B4"] = '=SUMIF(Transactions!C:C,"expense",Transactions!E:E)'
    ws2["B5"] = "=B3-B4"
    for row in range(3, 6):
        ws2[f"A{row}"].font = Font(bold=True, name="Arial", size=11)
        ws2[f"B{row}"].number_format = "#,##0"
    ws2.column_dimensions["A"].width = 22
    ws2.column_dimensions["B"].width = 20
    wb.save(EXCEL_FILE)
    print(f"Created {EXCEL_FILE}")

def save_to_excel(data: dict):
    wb  = openpyxl.load_workbook(EXCEL_FILE)
    ws  = wb["Transactions"]
    now = datetime.now()
    row_data = [
        now.strftime("%Y-%m-%d"),
        now.strftime("%H:%M"),
        data.get("type", "").lower(),
        data.get("category", "").title(),
        float(data.get("amount", 0)),
        data.get("note", ""),
    ]
    ws.append(row_data)
    r    = ws.max_row
    fill = INCOME_FILL if row_data[2] == "income" else EXPENSE_FILL
    for col in range(1, 7):
        cell = ws.cell(row=r, column=col)
        cell.font   = DATA_FONT
        cell.border = BORDER
        cell.fill   = fill
        if col == 5:
            cell.number_format = "#,##0"
            cell.alignment     = Alignment(horizontal="right")
        elif col in (1, 2, 3):
            cell.alignment = Alignment(horizontal="center")
    wb.save(EXCEL_FILE)

def extract_with_gemini(text: str) -> dict:
    url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key={GEMINI_KEY}"
    prompt = (
        "Extract financial info from this message. "
        "Return ONLY a valid JSON object with these keys: "
        "type (must be income or expense), "
        "category (e.g. food, transport, salary), "
        "amount (number only, no symbols), "
        "note (short description). "
        "No markdown, no code fences, just pure JSON.\n\n"
        f"Message: {text}"
    )
    body = {"contents": [{"parts": [{"text": prompt}]}]}
    resp = requests.post(url, json=body, timeout=15)
    resp.raise_for_status()
    raw = resp.json()["candidates"][0]["content"]["parts"][0]["text"].strip()
    if raw.startswith("```"):
        raw = raw.split("```")[1]
        if raw.startswith("json"):
            raw = raw[4:]
        raw = raw.strip()
    return json.loads(raw)

def get_summary() -> str:
    wb      = openpyxl.load_workbook(EXCEL_FILE)
    ws      = wb["Transactions"]
    income  = 0.0
    expense = 0.0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[2] and row[4]:
            t = str(row[2]).lower()
            if t == "income":
                income  += float(row[4])
            elif t == "expense":
                expense += float(row[4])
    balance = income - expense
    emoji   = "✅" if balance >= 0 else "⚠️"
    return (
        f"📊 *Finance Summary*\n\n"
        f"💚 Total Income  : Rp {income:,.0f}\n"
        f"🔴 Total Expenses: Rp {expense:,.0f}\n"
        f"──────────────────────────────\n"
        f"{emoji} Net Balance   : Rp {balance:,.0f}"
    )

async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Hi! I'm your *Finance Bot*!\n\n"
        "Send me your expenses or income:\n"
        "• _Spent 50000 on lunch_\n"
        "• _Received salary 5000000_\n"
        "• _Paid 20000 for bus_\n\n"
        "Commands:\n"
        "/summary - see your totals\n"
        "/help - show this message",
        parse_mode="Markdown"
    )

async def cmd_summary(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(get_summary(), parse_mode="Markdown")

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text
    await update.message.reply_text("Recording...")
    try:
        data = extract_with_gemini(text)
        if not data.get("amount"):
            raise ValueError("No amount")
        save_to_excel(data)
        icon  = "💚" if data["type"] == "income" else "🔴"
        reply = (
            f"✅ *Recorded!*\n\n"
            f"{icon} Type     : {data['type'].capitalize()}\n"
            f"🏷 Category : {data['category'].title()}\n"
            f"💰 Amount   : Rp {float(data['amount']):,.0f}\n"
            f"📝 Note     : {data['note']}"
        )
    except Exception as e:
        reply = (
            f"❌ Error: {str(e)[:100]}\n\n"
            "Try: _Spent 50000 on groceries_"
        )
    await update.message.reply_text(reply, parse_mode="Markdown")

if __name__ == "__main__":
    init_excel()
    print("✅ Finance Bot is running! Open Telegram and test it!")
    app = ApplicationBuilder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start",   cmd_start))
    app.add_handler(CommandHandler("help",    cmd_start))
    app.add_handler(CommandHandler("summary", cmd_summary))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))
    app.run_polling(stop_signals=None)
