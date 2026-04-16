#!/usr/bin/env python3
"""
Telegram Expense Tracker Bot — сімейний трекер витрат
Груповий чат, Google Sheets (окремий лист на місяць), Gemini AI
"""

import os
import re
import json
import logging
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo

from dotenv import load_dotenv
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup, BotCommand
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters,
)
import gspread
from google.oauth2.service_account import Credentials
from google import genai

load_dotenv()

# ── Logging ────────────────────────────────────────────────────────────────────
_log_formatter = logging.Formatter("%(asctime)s - %(levelname)s - %(message)s")
_file_handler = logging.FileHandler("bot.log", encoding="utf-8")
_file_handler.setFormatter(_log_formatter)
_stream_handler = logging.StreamHandler()
_stream_handler.setFormatter(_log_formatter)

logging.basicConfig(level=logging.INFO, handlers=[_file_handler, _stream_handler])
logger = logging.getLogger(__name__)

# ── Config ─────────────────────────────────────────────────────────────────────
TELEGRAM_TOKEN   = os.getenv("TELEGRAM_BOT_TOKEN", "")
GEMINI_API_KEY   = os.getenv("GEMINI_API_KEY", "")
SHEET_ID         = os.getenv("GOOGLE_SHEET_ID", "")
CREDENTIALS_FILE = os.getenv("GOOGLE_CREDENTIALS_FILE", "credentials.json")
ROMAN_NAME       = os.getenv("ROMAN_NAME", "Роман")
WIFE_NAME        = os.getenv("WIFE_NAME", "Світлана")
KNOWN_NAMES      = [ROMAN_NAME, WIFE_NAME]
TZ               = ZoneInfo("Europe/Kyiv")

# ── Gemini usage counter ───────────────────────────────────────────────────────
_GEMINI_DAILY_LIMIT = 500  # gemini-2.5-flash free tier (10 RPM, 500 RPD)
_USAGE_FILE = "usage.json"
_usage: dict[str, int] = {"date": "", "text": 0, "photo": 0}


def _load_usage() -> None:
    today = datetime.now(TZ).strftime("%Y-%m-%d")
    if not os.path.exists(_USAGE_FILE):
        return
    try:
        with open(_USAGE_FILE, encoding="utf-8") as f:
            data = json.load(f)
        if today in data:
            _usage["date"] = today
            _usage["text"] = data[today].get("text", 0)
            _usage["photo"] = data[today].get("photo", 0)
    except Exception as e:
        logger.warning(f"Could not load usage.json: {e}")


def _save_usage() -> None:
    today = datetime.now(TZ).strftime("%Y-%m-%d")
    try:
        data: dict = {}
        if os.path.exists(_USAGE_FILE):
            with open(_USAGE_FILE, encoding="utf-8") as f:
                data = json.load(f)
        data[today] = {"text": _usage["text"], "photo": _usage["photo"]}
        with open(_USAGE_FILE, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        logger.warning(f"Could not save usage.json: {e}")


def _increment_usage(kind: str) -> None:
    today = datetime.now(TZ).strftime("%Y-%m-%d")
    if _usage["date"] != today:
        _usage["date"] = today
        _usage["text"] = 0
        _usage["photo"] = 0
    _usage[kind] = _usage.get(kind, 0) + 1
    _save_usage()


def _usage_total() -> int:
    return _usage["text"] + _usage["photo"]

# ── Categories ─────────────────────────────────────────────────────────────────
_DEFAULT_CATEGORIES = [
    "🛒 Продукти", "💡 Комуналка", "🍬 Смаколики", "👶 Пиріжок", "🐾 Тварини",
    "🧻 Серветки", "☕ Кава", "🪥 Побутова хімія", "⛽ Заправка", "💊 Здоров'я",
    "💧 Краплі", "👨‍👩‍👧 Сім'я", "🎬 Кіно, театр", "👴 Батьки", "👗 Одяг і взуття",
    "🎲 Спонтанно", "📱 Підписки", "🧖 Лазня", "🚗 Авто", "🍻 П'ятниця",
    "🎁 Подарунки", "💅 Краса і догляд", "🔌 Побутова техніка", "🍽️ Кафе, ресторани",
    "🏋️ Тренування", "🔧 Ремонт", "🍷 Алкоголь", "💄 Косметика", "🧸 Іграшки",
    "🏠 Для дому різне", "🚌 Проїзд", "💰 Заощадження", "💼 Робота", "🍕 Піца",
    "🥡 Напівфабрикати", "🎉 Свята", "❓ Інше",
]
_CATEGORIES_FILE = "categories.json"


def _load_categories() -> list[str]:
    if os.path.exists(_CATEGORIES_FILE):
        with open(_CATEGORIES_FILE, encoding="utf-8") as f:
            return json.load(f)
    return list(_DEFAULT_CATEGORIES)


def _save_categories(cats: list[str]) -> None:
    with open(_CATEGORIES_FILE, "w", encoding="utf-8") as f:
        json.dump(cats, f, ensure_ascii=False, indent=2)


CATEGORIES: list[str] = _load_categories()

SHEET_HEADERS = ["Дата і час", "Категорія", "Рахунок", "Сума", "Валюта", "Коментар", "Хто"]

MONTH_NAMES_UA = {
    1: "Січень", 2: "Лютий", 3: "Березень", 4: "Квітень",
    5: "Травень", 6: "Червень", 7: "Липень", 8: "Серпень",
    9: "Вересень", 10: "Жовтень", 11: "Листопад", 12: "Грудень",
}

# ── Google Sheets ──────────────────────────────────────────────────────────────
def _get_spreadsheet() -> gspread.Spreadsheet:
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds_json = os.getenv("GOOGLE_CREDENTIALS_JSON")
    if creds_json:
        creds = Credentials.from_service_account_info(json.loads(creds_json), scopes=scopes)
    else:
        creds = Credentials.from_service_account_file(CREDENTIALS_FILE, scopes=scopes)
    client = gspread.authorize(creds)
    return client.open_by_key(SHEET_ID)


def get_month_sheet(dt: date | None = None) -> gspread.Worksheet:
    """Повертає лист для місяця dt (або поточного). Створює якщо не існує."""
    if dt is None:
        dt = datetime.now(TZ).date()
    sheet_name = f"{MONTH_NAMES_UA[dt.month]} {dt.year}"
    spreadsheet = _get_spreadsheet()
    try:
        ws = spreadsheet.worksheet(sheet_name)
    except gspread.WorksheetNotFound:
        ws = spreadsheet.add_worksheet(title=sheet_name, rows=1000, cols=10)
        ws.append_row(SHEET_HEADERS)
    return ws


def save_to_sheet(expense: dict) -> bool:
    try:
        ws = get_month_sheet()
        ws.append_row([
            expense["datetime"],
            expense["category"],
            expense["account"],
            expense["amount"],
            "UAH",
            expense["comment"],
            expense["who"],
        ])
        return True
    except Exception as e:
        logger.error(f"Sheets error: {e}")
        return False


def get_stats(dt: date | None = None) -> dict:
    """Повертає статистику по місяцю."""
    if dt is None:
        dt = datetime.now(TZ).date()
    try:
        ws = get_month_sheet(dt)
        rows = ws.get_all_values()[1:]  # skip header
    except Exception:
        rows = []

    total = 0.0
    by_person: dict[str, float] = {}
    by_cat: dict[str, float] = {}

    for row in rows:
        if len(row) < 7:
            continue
        try:
            amt = float(row[3])
        except ValueError:
            continue
        total += amt
        who = row[6]
        cat = row[1]
        by_person[who] = by_person.get(who, 0) + amt
        by_cat[cat] = by_cat.get(cat, 0) + amt

    return {
        "total": total,
        "by_person": by_person,
        "by_cat": by_cat,
        "sheet_name": f"{MONTH_NAMES_UA[dt.month]} {dt.year}",
    }

# ── Gemini AI ──────────────────────────────────────────────────────────────────
def _gemini_client() -> genai.Client:
    return genai.Client(api_key=GEMINI_API_KEY)


_GEMINI_TEXT_PROMPT = (
    "Ти асистент для трекінгу витрат. Розпізнай витрату з тексту.\n\n"
    "Категорії (вибери найбільш підходящу з цього списку):\n"
    "{categories}\n\n"
    "Відомі імена людей: {names}\n\n"
    "Правила:\n"
    "- amount: числова сума з тексту (або null)\n"
    "- category: СПОЧАТКУ перевір чи є в тексті точна назва категорії зі списку вище (регістр не важливий, емоджі ігноруй). "
    "Якщо є — обов'язково використай її. Якщо немає — вгадай за змістом.\n"
    "- confident: false якщо товар/опис явно не відповідає категорії (напр. 'банани' → Косметика, 'молоко' → Авто). "
    "Якщо впевнений у категорії — true.\n"
    "- account: якщо в тексті є слово 'карта', 'картка', 'картою' — поверни 'Карта'. "
    "Якщо є 'готівка', 'нал', 'кеш', 'готівкою' — поверни 'Готівка'. Інакше — null.\n"
    "- comment: весь описовий текст КРІМ суми, імені людини, назви категорії і слова рахунку (карта/готівка)\n"
    "- who: якщо в тексті є ім'я з списку людей — вкажи його. Інакше null.\n"
    "Приклади:\n"
    '"продукти кава карта 200" → {{"amount":200,"category":"Продукти","account":"Карта","comment":"кава","who":null,"confident":true}}\n'
    '"продукти: кава, молоко 200" → {{"amount":200,"category":"Продукти","account":null,"comment":"кава, молоко","who":null,"confident":true}}\n'
    '"Світлана кава 55 готівка" → {{"amount":55,"category":"Кава","account":"Готівка","comment":"кава","who":"Світлана","confident":true}}\n'
    '"заправився 800 карта" → {{"amount":800,"category":"Заправка","account":"Карта","comment":"заправився","who":null,"confident":true}}\n'
    '"кіно, театр: 2 квитки 340" → {{"amount":340,"category":"Кіно, театр","account":null,"comment":"2 квитки","who":null,"confident":true}}\n\n'
    "Поверни ТІЛЬКИ JSON без markdown:\n"
    '{{"amount":<число або null>,"category":"<категорія>","account":<"Карта"/"Готівка"/null>,"comment":"<опис>","who":<"ім\'я"/null>,"confident":<true/false>}}\n\n'
    "Текст: {text}"
)

_GEMINI_PHOTO_PROMPT = (
    "Проаналізуй цей чек або скрін витрати з мобільного банку.\n\n"
    "Категорії (вибери найбільш підходящу):\n"
    "{categories}\n\n"
    "Правила:\n"
    "- amount: загальна сума чеку. Якщо є рядок 'Разом' або 'Total' — бери його. "
    "Якщо є кілька позицій без підсумку — просумуй всі ціни.\n"
    "- category: вибери з списку за типом товарів або магазину\n"
    "- comment: назва магазину + повний перелік усіх позицій з чеку через кому\n"
    "- confident: false якщо не впевнений у сумі або категорії, або якщо товари явно не відповідають категорії\n\n"
    "Поверни ТІЛЬКИ JSON без markdown:\n"
    '{{"amount":<число або null>,"category":"<категорія або null>","comment":"<опис>","who":null,"confident":<true/false>}}'
)


def _parse_gemini_json(text: str) -> dict | None:
    text = text.strip().strip("`")
    if text.lower().startswith("json"):
        text = text[4:].strip()
    try:
        return json.loads(text)
    except Exception:
        return None


_GEMINI_ERR_QUOTA       = "quota"
_GEMINI_ERR_UNAVAILABLE = "unavailable"
_GEMINI_ERR_PARSE       = "parse"

_GEMINI_USER_ERRORS = {
    _GEMINI_ERR_QUOTA: (
        "⛔ *Ліміт Gemini вичерпано на сьогодні.*\n"
        "Спробуй ввести витрату вручну або зачекай до завтра.\n"
        "Перевір: /usage"
    ),
    _GEMINI_ERR_UNAVAILABLE: (
        "🌐 *Gemini тимчасово перевантажений.*\n"
        "Зазвичай проходить за 10-30 секунд — спробуй ще раз."
    ),
    _GEMINI_ERR_PARSE: (
        "🤔 *Gemini відповів некоректно.*\n"
        "Спробуй ще раз або введи у форматі: `категорія сума`"
    ),
}

def _gemini_error_type(e: Exception) -> str:
    msg = str(e)
    if "429" in msg or "RESOURCE_EXHAUSTED" in msg:
        return _GEMINI_ERR_QUOTA
    return _GEMINI_ERR_UNAVAILABLE


async def _gemini_generate(contents) -> str:
    """Виклик Gemini з одним автоматичним retry при 503."""
    import asyncio
    client = _gemini_client()
    for attempt in range(2):
        try:
            response = client.models.generate_content(
                model="gemini-2.5-flash", contents=contents
            )
            return response.text
        except Exception as e:
            msg = str(e)
            if ("503" in msg or "UNAVAILABLE" in msg) and attempt == 0:
                logger.warning("Gemini 503, retry in 4s...")
                await asyncio.sleep(4)
                continue
            raise


async def gemini_parse_text(text: str) -> dict:
    try:
        cats = ", ".join(CATEGORIES)
        names = ", ".join(KNOWN_NAMES)
        prompt = _GEMINI_TEXT_PROMPT.format(categories=cats, names=names, text=text)
        raw = await _gemini_generate(prompt)
        _increment_usage("text")
        parsed = _parse_gemini_json(raw)
        return parsed if parsed is not None else {"_error": _GEMINI_ERR_PARSE}
    except Exception as e:
        logger.error(f"Gemini text error: {e}")
        return {"_error": _gemini_error_type(e)}


async def gemini_parse_photo(image_bytes: bytes) -> dict:
    try:
        cats = ", ".join(CATEGORIES)
        prompt = _GEMINI_PHOTO_PROMPT.format(categories=cats)

        if image_bytes[:8] == b'\x89PNG\r\n\x1a\n':
            mime_type = "image/png"
        elif image_bytes[:2] == b'\xff\xd8':
            mime_type = "image/jpeg"
        elif image_bytes[:4] == b'RIFF' and image_bytes[8:12] == b'WEBP':
            mime_type = "image/webp"
        else:
            mime_type = "image/jpeg"

        from google.genai import types as gt
        image_part = gt.Part.from_bytes(data=image_bytes, mime_type=mime_type)
        logger.info(f"Sending photo to Gemini: {len(image_bytes)} bytes, {mime_type}")
        raw = await _gemini_generate([prompt, image_part])
        logger.info(f"Gemini photo response: {raw[:200]}")
        _increment_usage("photo")
        parsed = _parse_gemini_json(raw)
        return parsed if parsed is not None else {"_error": _GEMINI_ERR_PARSE}
    except Exception as e:
        logger.error(f"Gemini photo error: {e}")
        return {"_error": _gemini_error_type(e)}

# ── Quick amount-only fallback ─────────────────────────────────────────────────
def try_parse_amount(text: str) -> float | None:
    """Витягує першу числову суму з тексту (fallback коли Gemini недоступний)."""
    match = re.search(r"\b(\d+(?:[.,]\d{1,2})?)\b", text.strip())
    if match:
        return float(match.group(1).replace(",", "."))
    return None

# ── UI helpers ─────────────────────────────────────────────────────────────────
def make_category_keyboard(selected: str | None = None) -> InlineKeyboardMarkup:
    keyboard: list[list[InlineKeyboardButton]] = []
    row: list[InlineKeyboardButton] = []
    for cat in CATEGORIES:
        label = f"✅ {cat}" if cat == selected else cat
        row.append(InlineKeyboardButton(label, callback_data=f"cat:{cat}"))
        if len(row) == 3:
            keyboard.append(row)
            row = []
    if row:
        keyboard.append(row)
    return InlineKeyboardMarkup(keyboard)


def make_account_keyboard(show_change_cat: bool = False) -> InlineKeyboardMarkup:
    rows = [[
        InlineKeyboardButton("💳 Карта", callback_data="acc:Карта"),
        InlineKeyboardButton("💵 Готівка", callback_data="acc:Готівка"),
    ]]
    if show_change_cat:
        rows.append([
            InlineKeyboardButton("🔀 Інша категорія", callback_data="change_cat"),
            InlineKeyboardButton("❌ Скасувати", callback_data="cancel"),
        ])
    return InlineKeyboardMarkup(rows)


def make_confirm_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("✅ Зберегти", callback_data="save"),
            InlineKeyboardButton("❌ Скасувати", callback_data="cancel"),
        ],
        [InlineKeyboardButton("✏️ Змінити категорію", callback_data="change_cat")],
    ])


def format_pending(expense: dict) -> str:
    acc = expense.get("account", "—")
    comment = expense.get("comment") or "—"
    return (
        f"💰 Сума: *{expense['amount']} грн*\n"
        f"📂 Категорія: *{expense['category']}*\n"
        f"🏦 Рахунок: {acc}\n"
        f"📝 Коментар: {comment}\n"
        f"👤 {expense['who']}"
    )


def format_stats(s: dict) -> str:
    cats_sorted = sorted(s["by_cat"].items(), key=lambda x: x[1], reverse=True)
    cats_text = "\n".join(f"  {c}: {a:.0f} грн" for c, a in cats_sorted) or "  —"
    persons = "\n".join(f"  {p}: {a:.0f} грн" for p, a in s["by_person"].items()) or "  —"
    return (
        f"📊 *{s['sheet_name']}*\n\n"
        f"💰 Всього: *{s['total']:.0f} грн*\n\n"
        f"*По людях:*\n{persons}\n\n"
        f"*По категоріях:*\n{cats_text}"
    )

# ── Conversation state helpers ─────────────────────────────────────────────────
# context.user_data["pending"] — dict витрати в процесі заповнення
# context.user_data["step"]    — поточний крок: "account" | "confirm" | "category"

def now_str() -> str:
    return datetime.now(TZ).strftime("%d.%m.%Y %H:%M")

# ── Handlers ───────────────────────────────────────────────────────────────────
async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    name = update.effective_user.first_name
    await update.message.reply_text(
        f"Привіт, {name}! 👋\n\n"
        "Я трекаю витрати сім'ї і зберігаю в Google Sheets.\n\n"
        "Надішли витрату текстом або фото чеку — решту зроблю сам.\n\n"
        "/help — список команд",
        parse_mode="Markdown",
    )


async def cmd_help(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        "*Як вводити витрати:*\n\n"
        "Головне — вказати *суму*. Решта опціонально.\n\n"
        "🟢 *Мінімум:*\n"
        "`320` — просто сума, бот запитає категорію\n\n"
        "🟡 *Зручно:*\n"
        "`кава 45` — бот вгадає категорію сам\n"
        "`продукти 200` — назва категорії + сума\n"
        "`заправився карта 800` — з типом оплати\n\n"
        "🔵 *Повністю:*\n"
        "`продукти: яйця, хліб, молоко 320 карта`\n"
        "`кафе, ресторани: піца 2шт 340 готівка`\n"
        "`Світлана продукти карта 150`\n\n"
        "💡 *Правила розпізнавання:*\n"
        "• Категорія — назва зі списку /cats або ключове слово\n"
        "• Рахунок — `карта` / `картка` або `готівка` / `нал`\n"
        "• Ім'я — Роман або Світлана (витрата від імені іншого)\n"
        "• Решта тексту → коментар\n\n"
        "📸 *Фото чеку* — надішли фото або скрін, Gemini розпізнає сам\n\n"
        "*Команди:*\n"
        "/stats — статистика за поточний місяць\n"
        "/usage — використання Gemini API сьогодні\n"
        "/cats — список категорій\n"
        "/addcat Назва — додати категорію\n"
        "/delcat Назва — видалити категорію\n"
        "/myid — твій Telegram ID\n"
        "/setup — увімкнути авто-зведенки (один раз у групі)\n\n"
        "*Авто-зведенки* (після /setup):\n"
        "• Щонеділі о 20:00 — тижнева по категоріях\n"
        "• 1-го числа о 9:00 — місячна за попередній місяць",
        parse_mode="Markdown",
    )


async def cmd_cats(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    cats = "\n".join(f"{i+1}. {c}" for i, c in enumerate(CATEGORIES))
    await update.message.reply_text(
        f"📂 *Категорії ({len(CATEGORIES)}):*\n\n{cats}",
        parse_mode="Markdown",
    )


async def cmd_addcat(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    name = " ".join(context.args).strip() if context.args else ""
    if not name:
        await update.message.reply_text("Використання: `/addcat Назва категорії`", parse_mode="Markdown")
        return
    if name in CATEGORIES:
        await update.message.reply_text(f'Категорія *{name}* вже існує.', parse_mode="Markdown")
        return
    # Вставляємо перед "Інше" якщо є, інакше в кінець
    if "Інше" in CATEGORIES:
        CATEGORIES.insert(CATEGORIES.index("Інше"), name)
    else:
        CATEGORIES.append(name)
    _save_categories(CATEGORIES)
    await update.message.reply_text(f'✅ Категорію *{name}* додано.', parse_mode="Markdown")


async def cmd_delcat(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    name = " ".join(context.args).strip() if context.args else ""
    if not name:
        await update.message.reply_text("Використання: `/delcat Назва категорії`", parse_mode="Markdown")
        return
    if name not in CATEGORIES:
        await update.message.reply_text(
            f'Категорія *{name}* не знайдена.\nДивись /cats',
            parse_mode="Markdown",
        )
        return
    CATEGORIES.remove(name)
    _save_categories(CATEGORIES)
    await update.message.reply_text(f'🗑 Категорію *{name}* видалено.', parse_mode="Markdown")


async def cmd_myid(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    uid = update.effective_user.id
    name = update.effective_user.full_name
    await update.message.reply_text(
        f"👤 {name}\n🆔 `{uid}`",
        parse_mode="Markdown",
    )


async def cmd_stats(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    try:
        s = get_stats()
        await update.message.reply_text(format_stats(s), parse_mode="Markdown")
    except Exception as e:
        logger.error(f"Stats error: {e}")
        await update.message.reply_text("❌ Помилка. Перевір налаштування Google Sheets.")


async def cmd_usage(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    total = _usage_total()
    remaining = _GEMINI_DAILY_LIMIT - total
    bar_filled = int(total / _GEMINI_DAILY_LIMIT * 10)
    bar = "█" * bar_filled + "░" * (10 - bar_filled)
    warning = "\n⚠️ Менше 100 запитів залишилось!" if remaining < 100 else ""
    await update.message.reply_text(
        f"📊 *Gemini API сьогодні* ({_usage['date'] or 'ще не використовувався'}):\n\n"
        f"✍️ Текст: {_usage['text']}\n"
        f"📸 Фото: {_usage['photo']}\n"
        f"Всього: {total} / {_GEMINI_DAILY_LIMIT}\n\n"
        f"`{bar}` {total//_GEMINI_DAILY_LIMIT*100}%{warning}",
        parse_mode="Markdown",
    )


def _find_category(name: str) -> str:
    """Знаходить категорію зі списку навіть якщо Gemini повернув без емоджі."""
    name = (name or "").strip()
    if name in CATEGORIES:
        return name
    # Порівнюємо тільки текстову частину (без емоджі на початку)
    def text_only(s: str) -> str:
        return re.sub(r"^[^\w']+", "", s).strip().lower()
    name_t = text_only(name)
    for cat in CATEGORIES:
        if text_only(cat) == name_t:
            return cat
    return name or "❓ Інше"


def _parse_single(data: dict | None, raw_line: str, who: str) -> dict | None:
    """Будує об'єкт витрати з відповіді Gemini або fallback."""
    if not data or not data.get("amount"):
        amount = try_parse_amount(raw_line)
        if not amount:
            return None
        comment = re.sub(r"\b\d+(?:[.,]\d{1,2})?\b", "", raw_line).strip()
        data = {"amount": amount, "category": None, "comment": comment, "confident": False, "who": None, "account": None}
    return {
        "amount": float(data["amount"]),
        "category": _find_category(data.get("category") or "❓ Інше"),
        "comment": data.get("comment") or "",
        "who": data.get("who") or who,
        "datetime": now_str(),
        "account": data.get("account"),
        "confident": data.get("confident", True) and bool(data.get("category")),
    }


def _format_multi_summary(expenses: list[dict]) -> str:
    lines = []
    for i, e in enumerate(expenses, 1):
        acc = f" · {e['account']}" if e.get("account") else ""
        lines.append(f"{i}. *{e['amount']:.0f} грн* · {e['category']}{acc}\n   _{e['comment'] or '—'}_")
    return "\n".join(lines)


async def text_handler(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    raw = update.message.text.strip()
    who = update.effective_user.first_name

    # ── Мульти-рядковий режим ──────────────────────────────────────────────────
    lines = [l.strip() for l in raw.splitlines() if l.strip()]
    if len(lines) > 1:
        status = await update.message.reply_text(f"⏳ Аналізую {len(lines)} рядки...")
        import asyncio
        results = await asyncio.gather(*[gemini_parse_text(l) for l in lines])

        # Перевіряємо чи є помилка Gemini (беремо першу)
        for res in results:
            if res.get("_error"):
                await status.edit_text(
                    _GEMINI_USER_ERRORS.get(res["_error"], "❌ Невідома помилка Gemini."),
                    parse_mode="Markdown",
                )
                return

        expenses = []
        skipped = 0
        for line, data in zip(lines, results):
            exp = _parse_single(data, line, who)
            if exp:
                expenses.append(exp)
            else:
                skipped += 1

        if not expenses:
            await status.edit_text("Не знайшов жодної суми. Перевір формат.")
            return

        context.user_data["pending_multi"] = expenses
        context.user_data["step"] = "multi_account"

        # Перевіримо чи всі рядки вже мають рахунок
        all_have_account = all(e.get("account") for e in expenses)
        summary = _format_multi_summary(expenses)
        skip_note = f"\n\n⚠️ Пропущено рядків (без суми): {skipped}" if skipped else ""

        if all_have_account:
            context.user_data["step"] = "multi_confirm"
            await status.edit_text(
                f"📋 *Перевір {len(expenses)} витрати:*\n\n{summary}{skip_note}",
                reply_markup=InlineKeyboardMarkup([[
                    InlineKeyboardButton("✅ Зберегти всі", callback_data="multi_save"),
                    InlineKeyboardButton("❌ Скасувати", callback_data="cancel"),
                ]]),
                parse_mode="Markdown",
            )
        else:
            await status.edit_text(
                f"📋 *Розпізнав {len(expenses)} витрати:*\n\n{summary}{skip_note}\n\n🏦 Який рахунок для всіх?",
                reply_markup=make_account_keyboard(),
                parse_mode="Markdown",
            )
        return

    # ── Одиночний рядок ───────────────────────────────────────────────────────
    text = raw
    status = await update.message.reply_text("⏳ Аналізую...")
    data = await gemini_parse_text(text)

    if data.get("_error"):
        await status.edit_text(
            _GEMINI_USER_ERRORS.get(data["_error"], "❌ Невідома помилка Gemini."),
            parse_mode="Markdown",
        )
        return

    expense = _parse_single(data, text, who)
    if not expense:
        await status.edit_text(
            "Не знайшов суму. Спробуй: `кава 85` або просто `320`",
            parse_mode="Markdown",
        )
        return

    context.user_data["pending"] = expense
    confident = expense["confident"]
    account = expense["account"]

    if not confident:
        context.user_data["step"] = "category"
        await status.edit_text(
            f"💰 Сума: *{expense['amount']} грн*\n📝 {expense['comment'] or text}\n\n"
            "Не впевнений у категорії — вибери:",
            reply_markup=make_category_keyboard(expense["category"]),
            parse_mode="Markdown",
        )
    elif account:
        context.user_data["step"] = "confirm"
        await status.edit_text(
            f"📋 Перевір витрату:\n\n{format_pending(expense)}",
            reply_markup=make_confirm_keyboard(),
            parse_mode="Markdown",
        )
    else:
        context.user_data["step"] = "account"
        await status.edit_text(
            f"Розпізнав:\n\n{format_pending(expense)}\n\n🏦 Який рахунок?",
            reply_markup=make_account_keyboard(show_change_cat=True),
            parse_mode="Markdown",
        )


async def photo_handler(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    who = update.effective_user.first_name
    status = await update.message.reply_text("📸 Аналізую чек...")

    if update.message.photo:
        file_obj = await context.bot.get_file(update.message.photo[-1].file_id)
    else:
        doc = update.message.document
        if not doc.mime_type or not doc.mime_type.startswith("image/"):
            await status.edit_text("⚠️ Надішли зображення чеку.")
            return
        file_obj = await context.bot.get_file(doc.file_id)

    image_bytes = bytes(await file_obj.download_as_bytearray())
    data = await gemini_parse_photo(image_bytes)

    if data.get("_error"):
        await status.edit_text(
            _GEMINI_USER_ERRORS.get(data["_error"], "❌ Невідома помилка Gemini."),
            parse_mode="Markdown",
        )
        return

    if not data.get("amount"):
        await status.edit_text(
            "😕 *Не вдалось розпізнати суму на фото.*\n"
            "Спробуй чіткіше фото або введи текстом: `категорія сума`",
            parse_mode="Markdown",
        )
        return

    expense = {
        "amount": float(data["amount"]),
        "category": data.get("category") or "Інше",
        "comment": data.get("comment") or "",
        "who": who,
        "datetime": now_str(),
        "account": None,
    }
    context.user_data["pending"] = expense
    confident = data.get("confident", True) and data.get("category")

    if confident:
        context.user_data["step"] = "account"
        await status.edit_text(
            f"🤖 Gemini розпізнав:\n\n{format_pending(expense)}\n\n🏦 Який рахунок?",
            reply_markup=make_account_keyboard(show_change_cat=True),
            parse_mode="Markdown",
        )
    else:
        context.user_data["step"] = "category"
        await status.edit_text(
            f"🤖 Сума: *{expense['amount']} грн*\n📝 {expense['comment']}\n\n"
            "Не впевнений у категорії — вибери:",
            reply_markup=make_category_keyboard(expense["category"]),
            parse_mode="Markdown",
        )


async def callback_handler(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    query = update.callback_query
    await query.answer()

    data = query.data

    # ── Мульти: вибір рахунку для всіх ───────────────────────────────────────
    if data.startswith("acc:") and context.user_data.get("step") == "multi_account":
        account = data[4:]
        expenses = context.user_data.get("pending_multi", [])
        for e in expenses:
            if not e.get("account"):
                e["account"] = account
        context.user_data["pending_multi"] = expenses
        context.user_data["step"] = "multi_confirm"
        summary = _format_multi_summary(expenses)
        await query.edit_message_text(
            f"📋 *Перевір {len(expenses)} витрати:*\n\n{summary}",
            reply_markup=InlineKeyboardMarkup([[
                InlineKeyboardButton("✅ Зберегти всі", callback_data="multi_save"),
                InlineKeyboardButton("❌ Скасувати", callback_data="cancel"),
            ]]),
            parse_mode="Markdown",
        )
        return

    # ── Мульти: зберегти всі ─────────────────────────────────────────────────
    if data == "multi_save":
        expenses = context.user_data.get("pending_multi", [])
        saved = sum(1 for e in expenses if save_to_sheet(e))
        context.user_data.pop("pending_multi", None)
        context.user_data.pop("step", None)
        await query.edit_message_text(
            f"✅ *Збережено {saved} з {len(expenses)} витрат!*\n\n" +
            _format_multi_summary(expenses),
            parse_mode="Markdown",
        )
        return

    expense = context.user_data.get("pending")

    if not expense:
        await query.edit_message_text("⚠️ Сесія закінчилась. Надішли витрату знову.")
        return

    # ── Вибір категорії ────────────────────────────────────────────────────────
    if data.startswith("cat:"):
        expense["category"] = data[4:]
        context.user_data["pending"] = expense
        context.user_data["step"] = "account"
        await query.edit_message_text(
            f"Категорія: *{expense['category']}*\n\n🏦 Який рахунок?",
            reply_markup=make_account_keyboard(),
            parse_mode="Markdown",
        )

    # ── Вибір рахунку ──────────────────────────────────────────────────────────
    elif data.startswith("acc:"):
        expense["account"] = data[4:]
        context.user_data["pending"] = expense
        context.user_data["step"] = "confirm"
        await query.edit_message_text(
            f"📋 Перевір витрату:\n\n{format_pending(expense)}",
            reply_markup=make_confirm_keyboard(),
            parse_mode="Markdown",
        )

    # ── Змінити категорію (з екрану підтвердження) ─────────────────────────────
    elif data == "change_cat":
        context.user_data["step"] = "category"
        acc_display = f" · {expense['account']}" if expense.get("account") else ""
        await query.edit_message_text(
            f"💰 *{expense['amount']} грн*{acc_display}\n\nВибери категорію:",
            reply_markup=make_category_keyboard(expense["category"]),
            parse_mode="Markdown",
        )

    # ── Зберегти ───────────────────────────────────────────────────────────────
    elif data == "save":
        ok = save_to_sheet(expense)
        if ok:
            await query.edit_message_text(
                f"✅ *Збережено!*\n\n"
                f"💰 {expense['amount']} грн · {expense['category']}\n"
                f"🏦 {expense['account']} · 👤 {expense['who']}",
                parse_mode="Markdown",
            )
        else:
            await query.edit_message_text("❌ Помилка збереження. Перевір налаштування Google Sheets.")
        context.user_data.pop("pending", None)
        context.user_data.pop("step", None)

    # ── Скасувати ──────────────────────────────────────────────────────────────
    elif data == "cancel":
        await query.edit_message_text("❌ Скасовано.")
        context.user_data.pop("pending", None)
        context.user_data.pop("step", None)


# ── Auto summaries ─────────────────────────────────────────────────────────────
async def send_weekly_summary(context: ContextTypes.DEFAULT_TYPE) -> None:
    chat_id = context.job.chat_id
    try:
        s = get_stats()
        await context.bot.send_message(
            chat_id=chat_id,
            text=f"📅 *Тижнева зведенка*\n\n{format_stats(s)}",
            parse_mode="Markdown",
        )
    except Exception as e:
        logger.error(f"Weekly summary error: {e}")


async def send_monthly_summary(context: ContextTypes.DEFAULT_TYPE) -> None:
    chat_id = context.job.chat_id
    now = datetime.now(TZ)
    # Минулий місяць
    if now.month == 1:
        prev = date(now.year - 1, 12, 1)
    else:
        prev = date(now.year, now.month - 1, 1)
    try:
        s = get_stats(prev)
        await context.bot.send_message(
            chat_id=chat_id,
            text=f"📆 *Місячна зведенка*\n\n{format_stats(s)}",
            parse_mode="Markdown",
        )
    except Exception as e:
        logger.error(f"Monthly summary error: {e}")


async def cmd_setup_jobs(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Реєструє авто-зведенки для цього чату. Викликати один раз."""
    chat_id = update.effective_chat.id
    jq = context.job_queue

    # Щонеділі о 20:00 за Києвом
    jq.run_repeating(
        send_weekly_summary,
        interval=60 * 60 * 24 * 7,
        first=_next_weekday(6, 20, 0),  # 6 = неділя
        chat_id=chat_id,
        name=f"weekly_{chat_id}",
    )

    # Щомісяця 1-го о 9:00
    jq.run_repeating(
        send_monthly_summary,
        interval=60 * 60 * 24 * 28,  # оновлюється щомісяця
        first=_next_first_of_month(9, 0),
        chat_id=chat_id,
        name=f"monthly_{chat_id}",
    )

    await update.message.reply_text(
        "✅ Авто-зведенки налаштовано:\n"
        "• Щонеділі о 20:00\n"
        "• 1-го числа кожного місяця о 9:00"
    )


def _next_weekday(weekday: int, hour: int, minute: int):
    """Повертає datetime наступного weekday (0=пн, 6=нд) о заданій годині."""
    now = datetime.now(TZ)
    days_ahead = weekday - now.weekday()
    if days_ahead <= 0:
        days_ahead += 7
    target = now.replace(hour=hour, minute=minute, second=0, microsecond=0)
    target += timedelta(days=days_ahead)
    return target


def _next_first_of_month(hour: int, minute: int):
    """Повертає datetime наступного 1-го числа о заданій годині."""
    now = datetime.now(TZ)
    if now.month == 12:
        target = datetime(now.year + 1, 1, 1, hour, minute, tzinfo=TZ)
    else:
        target = datetime(now.year, now.month + 1, 1, hour, minute, tzinfo=TZ)
    return target


# ── Main ───────────────────────────────────────────────────────────────────────
async def _post_init(app) -> None:
    await app.bot.set_my_commands([
        BotCommand("help",   "Як користуватися ботом"),
        BotCommand("stats",  "Статистика за місяць"),
        BotCommand("cats",   "Список категорій"),
        BotCommand("usage",  "Використання Gemini API"),
        BotCommand("addcat", "Додати категорію"),
        BotCommand("delcat", "Видалити категорію"),
        BotCommand("myid",   "Мій Telegram ID"),
        BotCommand("setup",  "Увімкнути авто-зведенки"),
    ])


def main() -> None:
    _load_usage()
    if not TELEGRAM_TOKEN:
        raise SystemExit("ERROR: Встанови TELEGRAM_BOT_TOKEN у файлі .env")
    if not GEMINI_API_KEY:
        raise SystemExit("ERROR: Встанови GEMINI_API_KEY у файлі .env")

    app = Application.builder().token(TELEGRAM_TOKEN).post_init(_post_init).build()

    app.add_handler(CommandHandler("start", cmd_start))
    app.add_handler(CommandHandler("help", cmd_help))
    app.add_handler(CommandHandler("myid", cmd_myid))
    app.add_handler(CommandHandler("stats", cmd_stats))
    app.add_handler(CommandHandler("usage", cmd_usage))
    app.add_handler(CommandHandler("setup", cmd_setup_jobs))
    app.add_handler(CommandHandler("cats", cmd_cats))
    app.add_handler(CommandHandler("addcat", cmd_addcat))
    app.add_handler(CommandHandler("delcat", cmd_delcat))
    app.add_handler(MessageHandler(filters.PHOTO | filters.Document.IMAGE, photo_handler))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, text_handler))
    app.add_handler(CallbackQueryHandler(callback_handler))

    logger.info("Bot is running... Press Ctrl+C to stop.")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
