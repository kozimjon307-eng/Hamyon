"""
Telegram-бот для учёта личных финансов (расходы + доходы).

Возможности:
  /start                — приветствие и краткая инструкция
  /add <сумма> <категория> [комментарий]    — добавить расход
  /income <сумма> <категория> [комментарий] — добавить доход
  /today                — расходы/доходы/баланс за сегодня
  /week                 — расходы/доходы/баланс за 7 дней
  /month                — расходы/доходы/баланс за текущий месяц
  /stats [week|month|all] — подробная статистика по расходам с разбивкой
                            по категориям и долей каждой категории (по умолчанию — месяц)
  /last                 — последние 10 записей (с их ID)
  /delete <id>          — удалить запись по ID
  /categories           — список категорий, которые вы использовали
  /export               — выгрузить все записи в Excel-файл (.xlsx)
  /help                 — список команд

Хранилище: SQLite (файл expenses.db создаётся автоматически рядом со скриптом).
У каждого пользователя (по его Telegram user_id) — своя история.
"""

import logging
import os
import sqlite3
from datetime import datetime, timedelta
from io import BytesIO

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter
from telegram import Update
from telegram.ext import (
    Application,
    CommandHandler,
    ContextTypes,
)

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "expenses.db")


def db_connect():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    conn = db_connect()
    conn.execute(
        """
        CREATE TABLE IF NOT EXISTS expenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            type TEXT NOT NULL DEFAULT 'expense',   -- 'expense' или 'income'
            amount REAL NOT NULL,
            category TEXT NOT NULL,
            comment TEXT,
            created_at TEXT NOT NULL
        )
        """
    )
    conn.commit()
    conn.close()


# ---------- Вспомогательное ----------

def _parse_add_args(args):
    """Возвращает (amount, category, comment) либо None при ошибке."""
    if len(args) < 2:
        return None
    try:
        amount = float(args[0].replace(",", "."))
    except ValueError:
        return None
    category = args[1].lower()
    comment = " ".join(args[2:]) if len(args) > 2 else ""
    return amount, category, comment


def _insert(user_id: int, tx_type: str, amount: float, category: str, comment: str):
    conn = db_connect()
    conn.execute(
        "INSERT INTO expenses (user_id, type, amount, category, comment, created_at) "
        "VALUES (?, ?, ?, ?, ?, ?)",
        (user_id, tx_type, amount, category, comment, datetime.now().isoformat()),
    )
    conn.commit()
    conn.close()


def _rows_since(user_id: int, since: datetime):
    conn = db_connect()
    rows = conn.execute(
        "SELECT * FROM expenses WHERE user_id = ? AND created_at >= ? ORDER BY created_at",
        (user_id, since.isoformat()),
    ).fetchall()
    conn.close()
    return rows


def _period_summary_text(user_id: int, since: datetime, label: str) -> str:
    rows = _rows_since(user_id, since)
    expenses = sum(r["amount"] for r in rows if r["type"] == "expense")
    income = sum(r["amount"] for r in rows if r["type"] == "income")
    balance = income - expenses
    sign = "+" if balance >= 0 else ""
    return (
        f"{label}:\n"
        f"  Доходы: {income:.2f}\n"
        f"  Расходы: {expenses:.2f}\n"
        f"  Баланс: {sign}{balance:.2f}"
    )


# ---------- Команды ----------

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = (
        "Привет! Я помогу тебе учитывать расходы и доходы.\n\n"
        "Добавить трату:\n"
        "  /add 350 еда обед в кафе\n\n"
        "Добавить доход:\n"
        "  /income 50000 зарплата\n\n"
        "Статистика:\n"
        "  /today, /week, /month — доходы/расходы/баланс за период\n"
        "  /stats — подробная разбивка расходов по категориям (за месяц)\n"
        "  /stats week или /stats all — за неделю / за всё время\n"
        "  /last — последние 10 записей\n\n"
        "Экспорт:\n"
        "  /export — выгрузить всё в Excel\n\n"
        "Удалить запись:\n"
        "  /delete 12  (ID берётся из /last)\n\n"
        "Все команды: /help"
    )
    await update.message.reply_text(text)


async def help_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await start(update, context)


async def add_expense(update: Update, context: ContextTypes.DEFAULT_TYPE):
    parsed = _parse_add_args(context.args)
    if not parsed:
        await update.message.reply_text(
            "Формат: /add <сумма> <категория> [комментарий]\nПример: /add 350 еда обед в кафе"
        )
        return
    amount, category, comment = parsed
    _insert(update.effective_user.id, "expense", amount, category, comment)
    await update.message.reply_text(
        f"Расход добавлен: {amount:.2f} — {category}" + (f" ({comment})" if comment else "")
    )


async def add_income(update: Update, context: ContextTypes.DEFAULT_TYPE):
    parsed = _parse_add_args(context.args)
    if not parsed:
        await update.message.reply_text(
            "Формат: /income <сумма> <категория> [комментарий]\nПример: /income 50000 зарплата"
        )
        return
    amount, category, comment = parsed
    _insert(update.effective_user.id, "income", amount, category, comment)
    await update.message.reply_text(
        f"Доход добавлен: {amount:.2f} — {category}" + (f" ({comment})" if comment else "")
    )


async def today(update: Update, context: ContextTypes.DEFAULT_TYPE):
    since = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
    await update.message.reply_text(_period_summary_text(update.effective_user.id, since, "Сегодня"))


async def week(update: Update, context: ContextTypes.DEFAULT_TYPE):
    since = datetime.now() - timedelta(days=7)
    await update.message.reply_text(_period_summary_text(update.effective_user.id, since, "За последние 7 дней"))


async def month(update: Update, context: ContextTypes.DEFAULT_TYPE):
    since = datetime.now().replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    label = f"За {datetime.now().strftime('%B %Y')}"
    await update.message.reply_text(_period_summary_text(update.effective_user.id, since, label))


async def stats(update: Update, context: ContextTypes.DEFAULT_TYPE):
    period = context.args[0].lower() if context.args else "month"
    now = datetime.now()

    if period == "week":
        since = now - timedelta(days=7)
        label = "за последние 7 дней"
    elif period == "all":
        since = datetime.min
        label = "за всё время"
    else:
        since = now.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
        label = f"за {now.strftime('%B %Y')}"

    rows = _rows_since(update.effective_user.id, since)
    expense_rows = [r for r in rows if r["type"] == "expense"]

    if not expense_rows:
        await update.message.reply_text(f"Расходов {label} пока нет.")
        return

    by_category = {}
    total = 0.0
    for r in expense_rows:
        by_category[r["category"]] = by_category.get(r["category"], 0.0) + r["amount"]
        total += r["amount"]

    lines = [f"Статистика расходов {label}:\n"]
    for cat, amt in sorted(by_category.items(), key=lambda x: -x[1]):
        share = (amt / total * 100) if total else 0
        bar = "█" * max(1, round(share / 5))
        lines.append(f"  {cat}: {amt:.2f} ({share:.0f}%) {bar}")

    lines.append(f"\nВсего трат: {len(expense_rows)}")
    lines.append(f"Сумма: {total:.2f}")
    lines.append(f"Средний чек: {total / len(expense_rows):.2f}")

    await update.message.reply_text("\n".join(lines))


async def last(update: Update, context: ContextTypes.DEFAULT_TYPE):
    conn = db_connect()
    rows = conn.execute(
        "SELECT id, type, amount, category, comment, created_at FROM expenses "
        "WHERE user_id = ? ORDER BY id DESC LIMIT 10",
        (update.effective_user.id,),
    ).fetchall()
    conn.close()

    if not rows:
        await update.message.reply_text("Пока нет ни одной записи.")
        return

    lines = ["Последние записи:"]
    for r in rows:
        dt = datetime.fromisoformat(r["created_at"]).strftime("%d.%m %H:%M")
        comment = f" — {r['comment']}" if r["comment"] else ""
        sign = "+" if r["type"] == "income" else "-"
        lines.append(f"  #{r['id']}  {dt}  {sign}{r['amount']:.2f}  {r['category']}{comment}")
    await update.message.reply_text("\n".join(lines))


async def delete_expense(update: Update, context: ContextTypes.DEFAULT_TYPE):
    args = context.args
    if len(args) != 1 or not args[0].isdigit():
        await update.message.reply_text("Формат: /delete <id>. ID можно узнать через /last")
        return

    expense_id = int(args[0])
    conn = db_connect()
    cur = conn.execute(
        "DELETE FROM expenses WHERE id = ? AND user_id = ?",
        (expense_id, update.effective_user.id),
    )
    conn.commit()
    conn.close()

    if cur.rowcount:
        await update.message.reply_text(f"Запись #{expense_id} удалена.")
    else:
        await update.message.reply_text("Запись с таким ID не найдена.")


async def categories(update: Update, context: ContextTypes.DEFAULT_TYPE):
    conn = db_connect()
    rows = conn.execute(
        "SELECT DISTINCT category FROM expenses WHERE user_id = ? ORDER BY category",
        (update.effective_user.id,),
    ).fetchall()
    conn.close()

    if not rows:
        await update.message.reply_text("Категорий пока нет.")
        return

    await update.message.reply_text("Категории: " + ", ".join(r["category"] for r in rows))


async def export_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    conn = db_connect()
    rows = conn.execute(
        "SELECT type, amount, category, comment, created_at FROM expenses "
        "WHERE user_id = ? ORDER BY created_at",
        (update.effective_user.id,),
    ).fetchall()
    conn.close()

    if not rows:
        await update.message.reply_text("Пока нечего экспортировать.")
        return

    wb = Workbook()

    # Лист с полным списком операций
    ws = wb.active
    ws.title = "Операции"
    headers = ["Дата", "Тип", "Сумма", "Категория", "Комментарий"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    total_expense = 0.0
    total_income = 0.0
    for r in rows:
        dt = datetime.fromisoformat(r["created_at"]).strftime("%Y-%m-%d %H:%M")
        type_ru = "Доход" if r["type"] == "income" else "Расход"
        ws.append([dt, type_ru, r["amount"], r["category"], r["comment"] or ""])
        if r["type"] == "income":
            total_income += r["amount"]
        else:
            total_expense += r["amount"]

    for i, header in enumerate(headers, start=1):
        ws.column_dimensions[get_column_letter(i)].width = max(14, len(header) + 4)

    # Лист сводки по категориям расходов
    ws2 = wb.create_sheet("Сводка по категориям")
    ws2.append(["Категория", "Сумма расходов"])
    for cell in ws2[1]:
        cell.font = Font(bold=True)

    by_category = {}
    for r in rows:
        if r["type"] == "expense":
            by_category[r["category"]] = by_category.get(r["category"], 0.0) + r["amount"]
    for cat, amt in sorted(by_category.items(), key=lambda x: -x[1]):
        ws2.append([cat, amt])
    ws2.column_dimensions["A"].width = 20
    ws2.column_dimensions["B"].width = 16

    # Лист общего баланса
    ws3 = wb.create_sheet("Баланс")
    ws3.append(["Доходы", total_income])
    ws3.append(["Расходы", total_expense])
    ws3.append(["Баланс", total_income - total_expense])
    ws3.column_dimensions["A"].width = 14
    ws3.column_dimensions["B"].width = 16

    buffer = BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    filename = f"expenses_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
    await update.message.reply_document(document=buffer, filename=filename)


def main():
    token = os.environ.get("TELEGRAM_BOT_TOKEN")
    if not token:
        raise SystemExit(
            "Не задан токен бота. Установите переменную окружения TELEGRAM_BOT_TOKEN.\n"
            "Токен можно получить у @BotFather в Telegram."
        )

    init_db()

    app = Application.builder().token(token).build()

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_cmd))
    app.add_handler(CommandHandler("add", add_expense))
    app.add_handler(CommandHandler("income", add_income))
    app.add_handler(CommandHandler("today", today))
    app.add_handler(CommandHandler("week", week))
    app.add_handler(CommandHandler("month", month))
    app.add_handler(CommandHandler("stats", stats))
    app.add_handler(CommandHandler("last", last))
    app.add_handler(CommandHandler("delete", delete_expense))
    app.add_handler(CommandHandler("categories", categories))
    app.add_handler(CommandHandler("export", export_excel))

    logger.info("Бот запущен")
    app.run_polling()


if __name__ == "__main__":
    main()
