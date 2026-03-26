import os
import re
from datetime import datetime
from dotenv import load_dotenv
import pandas as pd
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    ApplicationBuilder, CommandHandler, MessageHandler,
    CallbackQueryHandler, ConversationHandler, filters, ContextTypes
)
from parser import detect_and_parse

load_dotenv()
TOKEN      = os.getenv("BOT_TOKEN")
MANAGER_ID = os.getenv("MANAGER_ID")
BOT_DIR    = os.path.dirname(os.path.abspath(__file__))

WAIT_ANSWERS = 1
WAIT_CONFIRM = 2

ACCOUNT_NAMES = {
    "kaspi gold":  "Kaspi gold Мийрибек",
    "kaspi pay":   "Kaspi pay UMMA T.A.",
    "халык":       "Халык юр-счет (KZ85...5831)",
    "фридом":      "Fridom Мийрибек",
    "freedom":     "Fridom Мийрибек",
    "наличка":     "Наличка компаний",
    "виртуальный": "Виртуальный счет",
}


def get_account_name(source):
    sl = source.lower()
    for key, name in ACCOUNT_NAMES.items():
        if key in sl:
            return name
    return source


def fix_date(date_str):
    date_str = str(date_str).strip().split(" ")[0]
    parts    = date_str.split(".")
    if len(parts) == 3:
        day, month, year = parts
        if len(year) == 2:
            year = "20" + year
        return f"{day.zfill(2)}.{month.zfill(2)}.{year}"
    return date_str


# ─────────────────────────────────────────
# СПРАВОЧНИК — локальный CSV
# ─────────────────────────────────────────

DIRECTORY_FILE = os.path.join(BOT_DIR, "directory.csv")


def load_directory():
    if not os.path.exists(DIRECTORY_FILE):
        return {}
    df = pd.read_csv(DIRECTORY_FILE)
    result = {}
    for _, row in df.iterrows():
        name = str(row.get("Контрагент", "")).strip()
        typ  = str(row.get("Тип", "")).strip()
        if name:
            result[name.lower()] = {"name": name, "biz_type": typ}
    return result


def save_to_directory(name, biz_type):
    if os.path.exists(DIRECTORY_FILE):
        df = pd.read_csv(DIRECTORY_FILE)
    else:
        df = pd.DataFrame(columns=["Контрагент", "Тип"])
    new_row = pd.DataFrame([{"Контрагент": name, "Тип": biz_type}])
    df = pd.concat([df, new_row], ignore_index=True)
    df.to_csv(DIRECTORY_FILE, index=False)


def save_new_contractors(context):
    for row in context.user_data.get("unknown_rows", []):
        if not row.get("ask_only_comment"):
            save_to_directory(row["name"], row.get("biz_type", "Бизнес"))


# ─────────────────────────────────────────
# СОЗДАНИЕ EXCEL
# ─────────────────────────────────────────

def create_excel(all_rows, source):
    from openpyxl.styles import Font, PatternFill, Alignment

    records = []
    for row in all_rows:
        direction  = row.get("direction", "")
        amount     = row["amount"]
        op_type    = row.get("type", "")
        contractor = row["name"]
        if op_type and op_type not in contractor:
            contractor = f"{contractor}{op_type}"

        biz_type = row.get("biz_type", "")
        comment  = row.get("comment", "")

        if "депозит" in comment.lower() or "депозит" in biz_type.lower():
            subcat = "Депозит Л."
            cat    = "Депозит личный"
        elif biz_type == "Перемещения":
            subcat = comment
            cat    = "Перемещения"
        elif biz_type == "Личное":
            subcat = ""
            cat    = "Личный Мийрибек"
        else:
            subcat = ""
            cat    = ""

        records.append({
            "Дата":         fix_date(row["date"]),
            "Счет":         get_account_name(row["source"]),
            "Приход":       amount if direction == "Приход" else "",
            "Расход":       amount if direction == "Расход" else "",
            "Контрагент":   contractor,
            "Подкатегория": subcat,
            "Категория":    cat,
            "Комментарий":  comment,
        })

    df = pd.DataFrame(records)

    date_str  = datetime.now().strftime("%d.%m.%Y")
    account   = get_account_name(source).replace(" ", "_").replace(".", "")
    file_name = f"ДДС_{account}_{date_str}.xlsx"
    file_path = os.path.join(BOT_DIR, file_name)

    with pd.ExcelWriter(file_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Журнал")
        ws = writer.sheets["Журнал"]

        col_widths = {
            "A": 14, "B": 28, "C": 16,
            "D": 16, "E": 40, "F": 22,
            "G": 22, "H": 30
        }
        for col, width in col_widths.items():
            ws.column_dimensions[col].width = width

        header_fill = PatternFill("solid", fgColor="1F4E79")
        header_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
        for cell in ws[1]:
            cell.fill      = header_fill
            cell.font      = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")

        data_font = Font(name="Arial", size=10)
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                cell.font      = data_font
                cell.alignment = Alignment(vertical="center")

    return file_path, file_name


# ─────────────────────────────────────────
# КЛАССИФИКАЦИЯ
# ─────────────────────────────────────────

def classify_row(row, all_rows, directory):
    name_l = row["name"].lower().strip()
    amount = row["amount"]

    if "kaspi депозит" in name_l or "с kaspi депозита" in name_l:
        row.update({"biz_type": "Личное", "comment": "С Kaspi Депозита", "auto": True})
        return row

    if "kaspi pay" in name_l and row.get("direction") == "Приход":
        row.update({"biz_type": "Перемещения", "comment": "Пополнение с Kaspi Pay", "auto": True})
        return row

    deposit_amounts = {
        r["amount"] for r in all_rows
        if "kaspi депозит" in r["name"].lower() and r.get("direction") == "Приход"
    }
    if amount in deposit_amounts and row.get("direction") == "Расход":
        row.update({"biz_type": "Личное", "auto": False, "ask_only_comment": True})
        return row

    for key, val in directory.items():
        if key in name_l or name_l in key:
            row.update({
                "biz_type": val["biz_type"],
                "comment":  row.get("comment", ""),
                "auto":     True
            })
            return row

    row.update({"auto": False, "ask_only_comment": False})
    return row


# ─────────────────────────────────────────
# ПАРСИНГ ОТВЕТА
# ─────────────────────────────────────────

def parse_answers(text, count):
    results = {}
    pattern = r'(\d+)\s*([БбLlЛл])\s*(.*?)(?=\s+\d+\s*[БбLlЛл]|$)'
    matches = re.findall(pattern, text, re.DOTALL)
    for m in matches:
        idx      = int(m[0]) - 1
        biz_raw  = m[1].upper()
        comment  = m[2].strip()
        biz_type = "Бизнес" if biz_raw in ("Б", "B") else "Личное"
        if 0 <= idx < count:
            results[idx] = {"biz_type": biz_type, "comment": comment}
    return results


# ─────────────────────────────────────────
# ОТПРАВИТЬ EXCEL
# ─────────────────────────────────────────

async def send_excel(update, context):
    auto_rows    = context.user_data.get("auto_rows", [])
    unknown_rows = context.user_data.get("unknown_rows", [])
    all_rows     = auto_rows + unknown_rows
    source       = context.user_data.get("source", "")

    save_new_contractors(context)

    file_path, file_name = create_excel(all_rows, source)

    # Отправляем финансовому менеджеру
    if MANAGER_ID:
        await context.bot.send_document(
            chat_id=int(MANAGER_ID),
            document=open(file_path, "rb"),
            filename=file_name,
            caption=(
                f"Новая выписка\n"
                f"Счёт: {get_account_name(source)}\n"
                f"Операций: {len(all_rows)}\n"
                f"Дата: {datetime.now().strftime('%d.%m.%Y %H:%M')}"
            )
        )

    # Подтверждение Мейрбеку
    await context.bot.send_message(
        chat_id=update.effective_chat.id,
        text=(
            f"Готово! {len(all_rows)} операций обработано.\n"
            f"Файл отправлен финансовому менеджеру."
        )
    )

    try:
        os.remove(file_path)
    except:
        pass

    return ConversationHandler.END


# ─────────────────────────────────────────
# ОБРАБОТЧИК ФАЙЛА
# ─────────────────────────────────────────

async def handle_file(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.message.document:
        file_name = update.message.document.file_name
        tg_file   = await context.bot.get_file(update.message.document.file_id)
    else:
        file_name = "freedom_screenshot.jpg"
        tg_file   = await context.bot.get_file(update.message.photo[-1].file_id)

    local_path = os.path.join(BOT_DIR, file_name)
    await tg_file.download_to_drive(local_path)
    await update.message.reply_text(f"Читаю: {file_name}...")

    rows = detect_and_parse(local_path, file_name)

    if rows is None:
        await update.message.reply_text(
            "Не понял банк.\n"
            "Назовите файл kaspi_pay.xlsx или halyk.xlsx"
        )
        return ConversationHandler.END

    if not rows:
        await update.message.reply_text("Не нашёл операций в файле.")
        return ConversationHandler.END

    directory    = load_directory()
    auto_rows    = []
    unknown_rows = []

    for row in rows:
        row = classify_row(row, rows, directory)
        if row.get("auto"):
            auto_rows.append(row)
        else:
            unknown_rows.append(row)

    context.user_data["auto_rows"]    = auto_rows
    context.user_data["unknown_rows"] = unknown_rows
    context.user_data["source"]       = rows[0].get("source", "") if rows else ""

    if not unknown_rows:
        await update.message.reply_text(
            f"Все {len(auto_rows)} операций определены автоматически.\n"
            f"Создаю Excel файл..."
        )
        return await send_excel(update, context)

    auto_text = f"Автоматически: {len(auto_rows)} операций\n\n" if auto_rows else ""

    lines = []
    for i, row in enumerate(unknown_rows, 1):
        sign    = "+" if row.get("direction") == "Приход" else "-"
        op_type = row.get("type", "")
        if row.get("ask_only_comment"):
            lines.append(
                f"{i}. {row['name']} | {sign}{row['amount']:,.0f} ₸ | {op_type}\n"
                f"   Тип: Личное — напишите зачем"
            )
        else:
            lines.append(
                f"{i}. {row['name']} | {sign}{row['amount']:,.0f} ₸ | {op_type}\n"
                f"   Б=Бизнес / Л=Личное + комментарий"
            )

    question = (
        f"{auto_text}"
        f"Нужно уточнить {len(unknown_rows)} операций:\n\n"
        + "\n\n".join(lines)
        + "\n\nОтвечайте одним сообщением:\n"
        "1Б зарплата Атабек\n"
        "2Л кино с женой\n"
        "3Б дизайн сайта\n\n"
        "(номер + Б или Л + комментарий)"
    )

    await update.message.reply_text(question)
    return WAIT_ANSWERS


# ─────────────────────────────────────────
# ОТВЕТЫ МЕЙРБЕКА
# ─────────────────────────────────────────

async def handle_answers(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text         = update.message.text.strip()
    unknown_rows = context.user_data["unknown_rows"]
    answers      = parse_answers(text, len(unknown_rows))

    unfilled = []
    for i, row in enumerate(unknown_rows):
        if i in answers:
            row["biz_type"] = answers[i]["biz_type"]
            row["comment"]  = answers[i]["comment"]
        else:
            unfilled.append(i + 1)

    if unfilled:
        await update.message.reply_text(
            f"Не получил ответ по строкам: {', '.join(map(str, unfilled))}\n"
            f"Повторите, например:\n"
            + "\n".join(f"{n}Б комментарий" for n in unfilled)
        )
        return WAIT_ANSWERS

    context.user_data["unknown_rows"] = unknown_rows

    auto_rows = context.user_data["auto_rows"]
    all_rows  = auto_rows + unknown_rows

    lines = []
    for row in all_rows:
        sign    = "+" if row.get("direction") == "Приход" else "-"
        comment = row.get("comment", "") or "—"
        biz     = row.get("biz_type", "")
        lines.append(
            f"{fix_date(row['date'])} | {get_account_name(row['source'])}\n"
            f"  {sign}{row['amount']:,.0f} ₸ | {biz} | {row['name']} | {comment}"
        )

    preview = "Проверьте все записи:\n\n" + "\n\n".join(lines)
    if len(preview) > 3800:
        preview = preview[:3800] + "\n\n...и ещё операции"

    keyboard = InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ Подтвердить", callback_data="confirm_all"),
        InlineKeyboardButton("❌ Отмена",      callback_data="cancel_all"),
    ]])

    await update.message.reply_text(preview, reply_markup=keyboard)
    await update.message.reply_text("Если кнопка не работает — напишите да или нет")
    return WAIT_CONFIRM


# ─────────────────────────────────────────
# ПОДТВЕРЖДЕНИЕ — КНОПКА
# ─────────────────────────────────────────

async def handle_confirm_all(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query  = update.callback_query
    await query.answer()

    if query.data == "confirm_all":
        await query.edit_message_text("Создаю Excel файл...")
        return await send_excel(update, context)

    elif query.data == "cancel_all":
        await query.edit_message_text("Отменено.")
        return ConversationHandler.END


# ─────────────────────────────────────────
# ПОДТВЕРЖДЕНИЕ — ТЕКСТ
# ─────────────────────────────────────────

async def handle_confirm_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip().lower()

    if text in ("да", "yes", "+", "ок", "ok", "д"):
        await update.message.reply_text("Создаю Excel файл...")
        return await send_excel(update, context)

    elif text in ("нет", "no", "-", "отмена", "н"):
        await update.message.reply_text("Отменено.")
        return ConversationHandler.END

    else:
        await update.message.reply_text("Напишите да или нет")
        return WAIT_CONFIRM


# ─────────────────────────────────────────
# /start — показывает Telegram ID
# ─────────────────────────────────────────

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    await update.message.reply_text(
        f"Ваш Telegram ID: {user_id}\n\n"
        "Umma Finance Bot\n\n"
        "Отправьте файл выписки:\n"
        "PDF — Kaspi Gold\n"
        "Excel — Kaspi Pay / Халык\n"
        "Фото — Фридом\n\n"
        "Получите готовый Excel файл для журнала ДДС."
    )


# ─────────────────────────────────────────
# ЗАПУСК
# ─────────────────────────────────────────

if __name__ == "__main__":
    app = ApplicationBuilder().token(TOKEN).build()

    conv = ConversationHandler(
        entry_points=[
            MessageHandler(filters.Document.ALL, handle_file),
            MessageHandler(filters.PHOTO,        handle_file),
        ],
        states={
            WAIT_ANSWERS: [
                MessageHandler(filters.TEXT & ~filters.COMMAND, handle_answers),
            ],
            WAIT_CONFIRM: [
                CallbackQueryHandler(handle_confirm_all,  pattern="^(confirm_all|cancel_all)$"),
                MessageHandler(filters.TEXT & ~filters.COMMAND, handle_confirm_text),
            ],
        },
        fallbacks=[CommandHandler("start", start)],
        per_message=False,
        per_chat=True,
    )

    app.add_handler(CommandHandler("start", start))
    app.add_handler(conv)

    print("Бот запущен...")
    app.run_polling()