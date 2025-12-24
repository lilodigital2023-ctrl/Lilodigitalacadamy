import os
import re
from datetime import datetime

import gspread
import pandas as pd
from oauth2client.service_account import ServiceAccountCredentials
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from telegram import Update, ReplyKeyboardMarkup
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    ContextTypes,
    ConversationHandler,
    MessageHandler,
    filters
)

# ---------------- CONFIG ----------------
ADMIN_ID = 6450840733
TOKEN = os.environ.get("BOT_TOKEN")

if not TOKEN:
    raise RuntimeError("BOT_TOKEN environment variable not set")

# ---------------- GOOGLE SHEET ----------------
scope = [
    "https://spreadsheets.google.com/feeds",
    "https://www.googleapis.com/auth/drive"
]
creds = ServiceAccountCredentials.from_json_keyfile_name(
    "credentials.json", scope
)
client = gspread.authorize(creds)
sheet = client.open("Finance Tracker").sheet1

# ---------------- STATES ----------------
AMOUNT, PAYMENT_TYPE, REASON, CLEAR_CONFIRM = range(4)

# ---------------- MAIN MENU ----------------
MAIN_MENU = [
    ["💵 Add Income", "📉 Add Expense"],
    ["🏦 Record Loan", "💸 Record Loan Payment"],
    ["📊 Show Balance", "📑 Generate Report"],
    ["🗑 Clear Data"]
]

def main_menu_keyboard():
    return ReplyKeyboardMarkup(MAIN_MENU, resize_keyboard=True)

# ---------------- HELPERS ----------------
def admin_only(update: Update):
    return update.message.from_user.id == ADMIN_ID

def validate_and_parse_amount(text: str):
    text = text.strip()

    # allow only digits, comma and dot
    if not re.fullmatch(r"[0-9.,]+", text):
        return None

    cleaned = text.replace(",", "")
    try:
        value = float(cleaned)
        if value <= 0:
            return None
        return value
    except ValueError:
        return None

def calculate_balance():
    records = sheet.get_all_records()
    income = expense = loan = loan_paid = 0

    for r in records:
        t = str(r.get("Type", "")).lower()
        a = float(r.get("Amount", 0) or 0)

        if t == "income":
            income += a
        elif t == "expense":
            expense += a
        elif t == "loan":
            loan += a
        elif t == "loanpaid":
            loan_paid += a

    loan_left = loan - loan_paid
    balance = income + loan_left - expense
    return balance, income, expense, loan, loan_paid, loan_left

# ---------------- REPORT ----------------
def generate_excel(filename="Financial_Report.xlsx"):
    records = sheet.get_all_records()
    if not records:
        return None

    df = pd.DataFrame(records)

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        for t in ["Income", "Expense", "Loan", "LoanPaid"]:
            part = df[df["Type"].str.lower() == t.lower()]
            if not part.empty:
                part.to_excel(writer, sheet_name=t, index=False)
                ws = writer.sheets[t]
                for cell in ws[1]:
                    cell.font = Font(bold=True)
                for col in ws.columns:
                    ws.column_dimensions[
                        get_column_letter(col[0].column)
                    ].width = max(len(str(c.value)) if c.value else 0 for c in col) + 2

        bal, inc, exp, loan, loan_paid, loan_left = calculate_balance()
        summary = pd.DataFrame({
            "Total Income": [inc],
            "Total Expense": [exp],
            "Loans Received": [loan],
            "Loans Paid": [loan_paid],
            "Loans Left": [loan_left],
            "Current Balance": [bal]
        })
        summary.to_excel(writer, sheet_name="Summary", index=False)

    return filename

def clear_data():
    rows = len(sheet.get_all_records())
    if rows > 0:
        sheet.delete_rows(2, rows + 1)
        return True
    return False

# ---------------- START ----------------
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not admin_only(update):
        await update.message.reply_text("❌ Unauthorized")
        return

    await update.message.reply_text(
        "✅ Lilo Digital Finance Tracker\n\nChoose an option:",
        reply_markup=main_menu_keyboard()
    )

# ---------------- RECORD FLOW ----------------
async def record_start(update, context, record_type):
    if not admin_only(update):
        return ConversationHandler.END

    context.user_data.clear()
    context.user_data["type"] = record_type
    await update.message.reply_text("Enter amount (numbers only):")
    return AMOUNT

async def record_amount(update, context):
    amount = validate_and_parse_amount(update.message.text)

    if amount is None:
        await update.message.reply_text(
            "❌ Invalid amount.\n"
            "Use numbers only (example: 1000 or 1,000.50):"
        )
        return AMOUNT

    context.user_data["amount"] = amount
    await update.message.reply_text(
        "Select payment type:",
        reply_markup=ReplyKeyboardMarkup(
            [["Cash", "Transfer"]],
            resize_keyboard=True
        )
    )
    return PAYMENT_TYPE

async def record_payment_type(update, context):
    payment = update.message.text.strip()

    if payment not in ["Cash", "Transfer"]:
        await update.message.reply_text("❌ Choose Cash or Transfer.")
        return PAYMENT_TYPE

    context.user_data["payment"] = payment
    await update.message.reply_text("Enter reason / description:")
    return REASON

async def record_reason(update, context):
    sheet.append_row([
        datetime.now().strftime("%Y-%m-%d"),
        context.user_data["type"].capitalize(),
        context.user_data["amount"],
        context.user_data["payment"],
        update.message.text.strip()
    ])

    bal, inc, exp, loan, loan_paid, loan_left = calculate_balance()

    await update.message.reply_text(
        f"✅ Saved Successfully\n\n"
        f"💵 Income: {inc}\n"
        f"📉 Expense: {exp}\n"
        f"🏦 Loan: {loan}\n"
        f"💸 Loan Paid: {loan_paid}\n"
        f"🕒 Loan Left: {loan_left}\n\n"
        f"💰 Balance: {bal}",
        reply_markup=main_menu_keyboard()
    )

    context.user_data.clear()
    return ConversationHandler.END

# ---------------- ACTIONS ----------------
async def show_balance(update, context):
    bal, inc, exp, loan, loan_paid, loan_left = calculate_balance()
    await update.message.reply_text(
        f"📊 Financial Summary\n\n"
        f"💵 Income: {inc}\n"
        f"📉 Expense: {exp}\n"
        f"🏦 Loan: {loan}\n"
        f"💸 Loan Paid: {loan_paid}\n"
        f"🕒 Loan Left: {loan_left}\n\n"
        f"💰 Balance: {bal}",
        reply_markup=main_menu_keyboard()
    )

async def generate_report(update, context):
    file = generate_excel()
    if file:
        await update.message.reply_document(open(file, "rb"))
    else:
        await update.message.reply_text(
            "⚠️ No data available.",
            reply_markup=main_menu_keyboard()
        )

async def clear_data_command(update, context):
    await update.message.reply_text(
        "⚠️ Clear ALL records?",
        reply_markup=ReplyKeyboardMarkup(
            [["✅ Yes", "❌ No"]],
            resize_keyboard=True
        )
    )
    return CLEAR_CONFIRM

async def clear_data_confirm(update, context):
    if update.message.text == "✅ Yes":
        msg = "✅ Data cleared." if clear_data() else "⚠️ No data found."
    else:
        msg = "❌ Cancelled."

    await update.message.reply_text(msg, reply_markup=main_menu_keyboard())
    context.user_data.clear()
    return ConversationHandler.END

# ---------------- APP ----------------
app = ApplicationBuilder().token(TOKEN).build()

conv_states = {
    AMOUNT: [MessageHandler(filters.TEXT & ~filters.COMMAND, record_amount)],
    PAYMENT_TYPE: [MessageHandler(filters.Regex("^(Cash|Transfer)$"), record_payment_type)],
    REASON: [MessageHandler(filters.TEXT & ~filters.COMMAND, record_reason)]
}

app.add_handler(CommandHandler("start", start))

app.add_handler(ConversationHandler(
    entry_points=[MessageHandler(filters.Regex("^💵 Add Income$"),
        lambda u, c: record_start(u, c, "income"))],
    states=conv_states,
    fallbacks=[]
))

app.add_handler(ConversationHandler(
    entry_points=[MessageHandler(filters.Regex("^📉 Add Expense$"),
        lambda u, c: record_start(u, c, "expense"))],
    states=conv_states,
    fallbacks=[]
))

app.add_handler(ConversationHandler(
    entry_points=[MessageHandler(filters.Regex("^🏦 Record Loan$"),
        lambda u, c: record_start(u, c, "loan"))],
    states=conv_states,
    fallbacks=[]
))

app.add_handler(ConversationHandler(
    entry_points=[MessageHandler(filters.Regex("^💸 Record Loan Payment$"),
        lambda u, c: record_start(u, c, "loanpaid"))],
    states=conv_states,
    fallbacks=[]
))

app.add_handler(ConversationHandler(
    entry_points=[MessageHandler(filters.Regex("^🗑 Clear Data$"), clear_data_command)],
    states={CLEAR_CONFIRM: [MessageHandler(filters.TEXT & ~filters.COMMAND, clear_data_confirm)]},
    fallbacks=[]
))

app.add_handler(MessageHandler(filters.Regex("^📊 Show Balance$"), show_balance))
app.add_handler(MessageHandler(filters.Regex("^📑 Generate Report$"), generate_report))

# ---------------- RUN ----------------
print("✅ Bot running...")
app.run_polling()
