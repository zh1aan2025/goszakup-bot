"""
Telegram Bot — Госзакуп тендер іздеуші v5.0
✅ Токенсіз — нақты HTML парсинг
✅ Excel / CSV экспорт
✅ Күн сайынғы автоматты іздеу
✅ Подписка жүйесі
"""

import os
import io
import re
import csv
import json
import asyncio
import logging
import aiohttp
from datetime import datetime
from urllib.parse import urlencode, quote

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from bs4 import BeautifulSoup

from apscheduler.schedulers.asyncio import AsyncIOScheduler
from apscheduler.triggers.cron import CronTrigger

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup, InputFile
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ConversationHandler, ContextTypes, filters
)

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO
)
logger = logging.getLogger(__name__)

# ─── ТОКЕН ────────────────────────────────────────────────────────
TELEGRAM_TOKEN = "8781746493:AAGRR4DX5L7iuIYpTSjOrAbumoD2i3Wq6HI"

BASE_URL           = "https://goszakup.gov.kz"
SEARCH_LOTS_URL    = f"{BASE_URL}/ru/search/lots"
SUBSCRIPTIONS_FILE = "subscriptions.json"

KEYWORD, PRICE_MIN, PRICE_MAX, REGION, SUB_TIME = range(5)

REGIONS = {
    "Шымкент":             "751000000",
    "Алматы қ.":           "750000000",
    "Астана қ.":           "710000000",
    "Түркістан облысы":    "793000000",
    "Алматы облысы":       "191000000",
    "Ақмола облысы":       "111000000",
    "Ақтөбе облысы":       "151000000",
    "Атырау облысы":       "231000000",
    "Шығыс Қазақстан":     "631000000",
    "Жамбыл облысы":       "311000000",
    "Батыс Қазақстан":     "271000000",
    "Қарағанды облысы":    "351000000",
    "Қостанай облысы":     "391000000",
    "Қызылорда облысы":    "431000000",
    "Маңғыстау облысы":    "471000000",
    "Павлодар облысы":     "551000000",
    "Солтүстік Қазақстан": "591000000",
    "Жетісу облысы":       "195000000",
    "Ұлытау облысы":       "355000000",
    "Абай облысы":         "635000000",
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0.0.0 Safari/537.36"
    ),
    "Accept-Language": "ru-RU,ru;q=0.9",
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
}


# ══════════════════════════════════════════════════════════════════
# ПАРСИНГ
# ══════════════════════════════════════════════════════════════════

async def parse_lots(keyword: str, price_min: int, price_max: int,
                     region_code: str, max_pages: int = 3) -> list:
    all_lots = []

    async with aiohttp.ClientSession(headers=HEADERS) as session:
        for page in range(1, max_pages + 1):
            # URL параметрлері
            params = {"filter[name]": keyword, "page": page}
            if price_min > 0:
                params["filter[budget_from]"] = price_min
            if price_max > 0:
                params["filter[budget_to]"] = price_max
            if region_code and region_code != "all":
                params["filter[ref_region]"] = region_code

            url = f"{SEARCH_LOTS_URL}?{urlencode(params)}"
            logger.info(f"Парсинг: {url}")

            try:
                async with session.get(
                    url, timeout=aiohttp.ClientTimeout(total=20)
                ) as resp:
                    if resp.status != 200:
                        logger.error(f"HTTP {resp.status}")
                        break
                    html = await resp.text()
            except Exception as e:
                logger.error(f"Парсинг қателігі: {e}")
                break

            soup  = BeautifulSoup(html, "lxml")
            lots  = _parse_table(soup, price_min, price_max)

            logger.info(f"Бет {page}: {len(lots)} лот")

            if not lots:
                break

            all_lots.extend(lots)

            # Келесі бет бар ма?
            next_btn = soup.select_one("a[rel='next'], .pagination .next:not(.disabled)")
            if not next_btn:
                break

            await asyncio.sleep(0.7)

    return all_lots


def _parse_table(soup: BeautifulSoup, price_min: int, price_max: int) -> list:
    """
    Кесте 2 форматы:
    № лота | Наименование объявления | Наименование и описание лота | Кол-во | Сумма | Способ закупки | Статус
    """
    lots = []

    # Барлық кестелерді қара — 2-ші кесте лоттар
    tables = soup.find_all("table")
    target_table = None

    for table in tables:
        headers_row = table.find("tr")
        if headers_row:
            text = headers_row.get_text()
            if "лота" in text or "Наименование" in text or "Сумма" in text:
                target_table = table
                break

    if not target_table:
        logger.warning("Кесте табылмады")
        return []

    rows = target_table.find_all("tr")[1:]  # тақырып жолын өткізіп жіберу

    for row in rows:
        cells = row.find_all("td")
        if len(cells) < 4:
            continue

        try:
            # 1-баған: № лота
            lot_num = cells[0].get_text(strip=True) if len(cells) > 0 else ""

            # 2-баған: Наименование объявления + тапсырысшы
            announce_cell = cells[1] if len(cells) > 1 else None
            announce_link = announce_cell.find("a") if announce_cell else None
            announce_num  = announce_link.get_text(strip=True) if announce_link else ""
            announce_href = announce_link.get("href", "") if announce_link else ""
            full_link     = f"{BASE_URL}{announce_href}" if announce_href.startswith("/") else announce_href

            # Тапсырысшы атауы
            customer = ""
            if announce_cell:
                cell_text = announce_cell.get_text(separator="\n", strip=True)
                lines = [l.strip() for l in cell_text.split("\n") if l.strip()]
                # Тапсырысшы әдетте 2-3 жолда
                for line in lines:
                    if len(line) > 15 and line != announce_num:
                        customer = line
                        break

            # 3-баған: Наименование лота
            name_cell = cells[2] if len(cells) > 2 else None
            name      = ""
            if name_cell:
                # Бірінші мәтін — лот атауы
                name_text = name_cell.get_text(separator="\n", strip=True)
                name_lines = [l.strip() for l in name_text.split("\n") if l.strip()]
                # "Заказчик:" дейін
                for line in name_lines:
                    if "Заказчик" in line or "История" in line:
                        break
                    if len(line) > 2:
                        name = line
                        break
                if not name and name_lines:
                    name = name_lines[0]

            # 4-баған: Кол-во
            count = cells[3].get_text(strip=True) if len(cells) > 3 else ""

            # 5-баған: Сумма
            budget = 0.0
            if len(cells) > 4:
                budget_text = cells[4].get_text(strip=True)
                budget = _parse_number(budget_text)

            # 6-баған: Способ закупки
            method = cells[5].get_text(strip=True) if len(cells) > 5 else ""

            # 7-баған: Статус
            status = cells[6].get_text(strip=True) if len(cells) > 6 else ""

            # Сома фильтрі
            if price_min > 0 and budget < price_min:
                continue
            if price_max > 0 and budget > price_max:
                continue

            if name or announce_num:
                lots.append({
                    "nameRu":         name or announce_num,
                    "budget":         budget,
                    "count":          count,
                    "customerNameRu": customer,
                    "numberAnno":     lot_num,
                    "announceNum":    announce_num,
                    "method":         method,
                    "statusRu":       status,
                    "link":           full_link,
                })

        except Exception as e:
            logger.warning(f"Жол қателігі: {e}")
            continue

    return lots


def _parse_number(text: str) -> float:
    if not text:
        return 0.0
    cleaned = re.sub(r"[^\d.,]", "", text.replace(" ", "").replace("\xa0", ""))
    cleaned = cleaned.replace(",", ".")
    # Егер екі нүкте болса — соңғысын қалдыр
    parts = cleaned.split(".")
    if len(parts) > 2:
        cleaned = "".join(parts[:-1]) + "." + parts[-1]
    try:
        return float(cleaned)
    except ValueError:
        return 0.0


# ══════════════════════════════════════════════════════════════════
# ПОДПИСКА
# ══════════════════════════════════════════════════════════════════

def load_subscriptions() -> dict:
    if os.path.exists(SUBSCRIPTIONS_FILE):
        with open(SUBSCRIPTIONS_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    return {}

def save_subscriptions(data: dict):
    with open(SUBSCRIPTIONS_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def add_subscription(chat_id: str, params: dict):
    subs = load_subscriptions()
    subs[str(chat_id)] = params
    save_subscriptions(subs)

def remove_subscription(chat_id: str):
    subs = load_subscriptions()
    subs.pop(str(chat_id), None)
    save_subscriptions(subs)


# ══════════════════════════════════════════════════════════════════
# EXCEL
# ══════════════════════════════════════════════════════════════════

def lots_to_excel(lots: list, search_params: dict) -> io.BytesIO:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Тендерлер"

    hdr_fill = PatternFill("solid", fgColor="1A3A5C")
    hdr_font = Font(bold=True, color="FFFFFF", size=11)
    ttl_font = Font(bold=True, size=13, color="1A3A5C")
    alt_fill = PatternFill("solid", fgColor="EAF2FB")
    bd       = Side(style="thin", color="CCCCCC")
    bord     = Border(left=bd, right=bd, top=bd, bottom=bd)
    ctr      = Alignment(horizontal="center", vertical="center", wrap_text=True)
    lft      = Alignment(horizontal="left",   vertical="center", wrap_text=True)

    ws.merge_cells("A1:I1")
    ws["A1"] = f"ГОСЗАКУП ТЕНДЕРЛЕР ЕСЕБІ — {datetime.now().strftime('%d.%m.%Y %H:%M')}"
    ws["A1"].font = ttl_font; ws["A1"].alignment = ctr

    ws.merge_cells("A2:I2")
    ws["A2"] = (
        f"Іздеу: «{search_params.get('keyword','—')}» | "
        f"Сома: {search_params.get('price_min',0):,} — {search_params.get('price_max',0):,} ₸ | "
        f"Регион: {search_params.get('region_name','Барлық регион')}"
    )
    ws["A2"].alignment = ctr
    ws["A2"].font = Font(italic=True, color="555555", size=10)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 20

    col_headers = [
        "№", "Лот атауы", "Бюджет (₸)", "Саны",
        "Тапсырысшы", "Лот №", "Хабарл. №",
        "Тәсіл", "Күй", "Сілтеме"
    ]
    for ci, h in enumerate(col_headers, 1):
        cell = ws.cell(row=4, column=ci, value=h)
        cell.fill = hdr_fill; cell.font = hdr_font
        cell.alignment = ctr; cell.border = bord
    ws.row_dimensions[4].height = 22

    for ri, lot in enumerate(lots, 5):
        fill = alt_fill if ri % 2 == 0 else None
        vals = [
            ri - 4,
            lot.get("nameRu",         ""),
            lot.get("budget",          0),
            lot.get("count",           ""),
            lot.get("customerNameRu", ""),
            lot.get("numberAnno",     ""),
            lot.get("announceNum",    ""),
            lot.get("method",         ""),
            lot.get("statusRu",       ""),
            lot.get("link",           ""),
        ]
        for ci, val in enumerate(vals, 1):
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.border = bord
            cell.alignment = ctr if ci in (1, 3, 4) else lft
            if fill: cell.fill = fill

        ws.cell(row=ri, column=3).number_format = '#,##0.00 [$₸]'
        link = lot.get("link", "")
        if link:
            c = ws.cell(row=ri, column=10)
            c.hyperlink = link; c.value = "🔗 Ашу"
            c.font = Font(color="1155CC", underline="single")
        ws.row_dimensions[ri].height = 18

    widths = [5, 45, 18, 8, 35, 14, 14, 18, 15, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    total_row = len(lots) + 5
    ws.cell(row=total_row, column=1, value="БАРЛЫҒЫ:").font = Font(bold=True)
    total = sum(lot.get("budget", 0) for lot in lots)
    tc = ws.cell(row=total_row, column=3, value=total)
    tc.number_format = '#,##0.00 [$₸]'
    tc.font = Font(bold=True, color="1A3A5C")

    buf = io.BytesIO()
    wb.save(buf); buf.seek(0)
    return buf


# ══════════════════════════════════════════════════════════════════
# CSV
# ══════════════════════════════════════════════════════════════════

def lots_to_csv(lots: list) -> io.BytesIO:
    buf = io.StringIO()
    buf.write("\ufeff")
    w = csv.writer(buf, delimiter=";")
    w.writerow(["№", "Лот атауы", "Бюджет (₸)", "Саны", "Тапсырысшы",
                "Лот №", "Хабарл. №", "Тәсіл", "Күй", "Сілтеме"])
    for i, lot in enumerate(lots, 1):
        w.writerow([
            i,
            lot.get("nameRu",         ""),
            lot.get("budget",          0),
            lot.get("count",           ""),
            lot.get("customerNameRu", ""),
            lot.get("numberAnno",     ""),
            lot.get("announceNum",    ""),
            lot.get("method",         ""),
            lot.get("statusRu",       ""),
            lot.get("link",           ""),
        ])
    return io.BytesIO(buf.getvalue().encode("utf-8-sig"))


# ══════════════════════════════════════════════════════════════════
# ХЕЛПЕРЛЕР
# ══════════════════════════════════════════════════════════════════

def region_keyboard() -> InlineKeyboardMarkup:
    keyboard, row = [], []
    for region in REGIONS:
        row.append(InlineKeyboardButton(region, callback_data=f"reg_{region}"))
        if len(row) == 2:
            keyboard.append(row); row = []
    if row:
        keyboard.append(row)
    keyboard.append([InlineKeyboardButton("🌍 Барлық регион", callback_data="reg_all")])
    return InlineKeyboardMarkup(keyboard)


async def send_lots_preview(target, lots: list, chat_id: int = None):
    for i, lot in enumerate(lots[:10], 1):
        name   = lot.get("nameRu", "—") or "—"
        budget = lot.get("budget", 0)
        cust   = lot.get("customerNameRu", "—") or "—"
        lot_n  = lot.get("numberAnno",  "—") or "—"
        ann_n  = lot.get("announceNum", "—") or "—"
        method = lot.get("method",      "—") or "—"
        status = lot.get("statusRu",    "—") or "—"
        link   = lot.get("link", "")

        msg = (
            f"*{i}. {name[:80]}*\n"
            f"💰 `{budget:,.0f} ₸`\n"
            f"🏢 {cust[:60]}\n"
            f"📋 Лот №{lot_n} | Хабарл.: {ann_n}\n"
            f"🔧 {method} | 📌 {status}"
            + (f"\n🔗 [Ашу]({link})" if link else "")
            + f"\n{'─'*28}"
        )
        if chat_id:
            await target.send_message(
                chat_id=chat_id, text=msg,
                parse_mode="Markdown", disable_web_page_preview=True
            )
        else:
            await target.reply_text(
                msg, parse_mode="Markdown", disable_web_page_preview=True
            )
        await asyncio.sleep(0.2)


async def send_files(target, lots: list, params: dict, chat_id: int = None):
    date_str = datetime.now().strftime("%Y%m%d_%H%M")
    kw_safe  = params.get("keyword", "tender").replace(" ", "_")[:20]

    excel_buf = lots_to_excel(lots, params)
    csv_buf   = lots_to_csv(lots)

    if chat_id:
        await target.send_document(
            chat_id=chat_id,
            document=InputFile(excel_buf, filename=f"goszakup_{kw_safe}_{date_str}.xlsx"),
            caption=f"📊 Excel есебі — {len(lots)} тендер"
        )
        await asyncio.sleep(0.5)
        await target.send_document(
            chat_id=chat_id,
            document=InputFile(csv_buf, filename=f"goszakup_{kw_safe}_{date_str}.csv"),
            caption=f"📄 CSV есебі — {len(lots)} тендер"
        )
    else:
        await target.reply_document(
            document=InputFile(excel_buf, filename=f"goszakup_{kw_safe}_{date_str}.xlsx"),
            caption=f"📊 Excel есебі — {len(lots)} тендер"
        )
        await asyncio.sleep(0.5)
        await target.reply_document(
            document=InputFile(csv_buf, filename=f"goszakup_{kw_safe}_{date_str}.csv"),
            caption=f"📄 CSV есебі — {len(lots)} тендер"
        )


# ══════════════════════════════════════════════════════════════════
# CONVERSATION
# ══════════════════════════════════════════════════════════════════

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("🔍 Бір рет іздеу",  callback_data="mode_once"),
        InlineKeyboardButton("🔔 Күн сайын іздеу", callback_data="mode_sub"),
    ]])
    await update.message.reply_text(
        "👋 *Сәлем! Госзакуп тендер іздеуші бот.*\n\nНе жасайсың?",
        reply_markup=kb, parse_mode="Markdown"
    )
    return KEYWORD


async def mode_select(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    q = update.callback_query
    await q.answer()
    context.user_data["mode"] = "sub" if q.data == "mode_sub" else "once"
    await q.edit_message_text(
        "📦 *Тауар немесе қызмет атауын жаз:*\n_(мысалы: бетон, компьютер, жөндеу)_",
        parse_mode="Markdown"
    )
    return KEYWORD


async def get_keyword(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data["keyword"] = update.message.text.strip()
    await update.message.reply_text(
        "💰 *Минималды сома (₸)?*\n_(барлығы үшін 0 жаз)_",
        parse_mode="Markdown"
    )
    return PRICE_MIN


async def get_price_min(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    txt = update.message.text.strip().replace(" ", "").replace(",", "")
    if not txt.isdigit():
        await update.message.reply_text("⚠️ Тек сан жаз, мысалы: 1000000")
        return PRICE_MIN
    context.user_data["price_min"] = int(txt)
    await update.message.reply_text("💰 *Максималды сома (₸)?*", parse_mode="Markdown")
    return PRICE_MAX


async def get_price_max(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    txt = update.message.text.strip().replace(" ", "").replace(",", "")
    if not txt.isdigit():
        await update.message.reply_text("⚠️ Тек сан жаз, мысалы: 10000000")
        return PRICE_MAX
    context.user_data["price_max"] = int(txt)
    await update.message.reply_text(
        "📍 *Регионды таңда:*",
        reply_markup=region_keyboard(), parse_mode="Markdown"
    )
    return REGION


async def get_region(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    q = update.callback_query
    await q.answer()

    selected = q.data.replace("reg_", "")
    context.user_data["region_name"] = "Барлық регион" if selected == "all" else selected
    context.user_data["region_code"] = "all" if selected == "all" else REGIONS.get(selected, "all")

    if context.user_data.get("mode") == "sub":
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton("07:00", callback_data="time_7"),
             InlineKeyboardButton("08:00", callback_data="time_8"),
             InlineKeyboardButton("09:00", callback_data="time_9")],
            [InlineKeyboardButton("10:00", callback_data="time_10"),
             InlineKeyboardButton("12:00", callback_data="time_12"),
             InlineKeyboardButton("18:00", callback_data="time_18")],
        ])
        await q.edit_message_text(
            "⏰ *Күн сайын қай уақытта хабарлама алғың келеді?*\n_(Алматы уақыты, UTC+5)_",
            reply_markup=kb, parse_mode="Markdown"
        )
        return SUB_TIME

    await q.edit_message_text(
        f"🔍 Іздеу жүргізілуде...\n\n"
        f"📦 *{context.user_data['keyword']}*\n"
        f"💰 {context.user_data['price_min']:,} — {context.user_data['price_max']:,} ₸\n"
        f"📍 {context.user_data['region_name']}",
        parse_mode="Markdown"
    )
    await _run_once_search(q.message, context)
    return ConversationHandler.END


async def _run_once_search(message, context: ContextTypes.DEFAULT_TYPE):
    p    = context.user_data
    lots = await parse_lots(
        p["keyword"], p["price_min"], p["price_max"], p["region_code"]
    )

    if not lots:
        await message.reply_text(
            "😔 *Тендер табылмады.*\n\n"
            "Кеңестер:\n"
            "• Кілт сөзді қысқарт _(бетон, жол, мектеп)_\n"
            "• Соманы үлкейт немесе *0* қой\n"
            "• Регионды *«Барлық регион»* деп таңда\n\n"
            "/start — қайта іздеу",
            parse_mode="Markdown"
        )
        return

    context.user_data["last_lots"] = lots
    await message.reply_text(
        f"✅ *{len(lots)} тендер табылды!*\n"
        f"_(алғашқы 10-ы төменде, толығы файлда)_\n{'─'*28}",
        parse_mode="Markdown"
    )
    await send_lots_preview(message, lots)

    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("📊 Excel",    callback_data="export_excel"),
        InlineKeyboardButton("📄 CSV",      callback_data="export_csv"),
        InlineKeyboardButton("📦 Екеуі де", callback_data="export_both"),
    ]])
    await message.reply_text("⬇️ *Экспорт форматын таңда:*",
                              reply_markup=kb, parse_mode="Markdown")


async def export_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer("Файл дайындалуда...")

    lots   = context.user_data.get("last_lots", [])
    params = context.user_data
    action = q.data

    if not lots:
        await q.message.reply_text("❌ Деректер жоқ. /start арқылы қайта іздеңіз.")
        return

    await q.edit_message_text("⏳ Файл жасалуда...")

    date_str = datetime.now().strftime("%Y%m%d_%H%M")
    kw_safe  = params.get("keyword", "tender").replace(" ", "_")[:20]

    if action in ("export_excel", "export_both"):
        buf = lots_to_excel(lots, params)
        await q.message.reply_document(
            document=InputFile(buf, filename=f"goszakup_{kw_safe}_{date_str}.xlsx"),
            caption=f"📊 Excel есебі — {len(lots)} тендер"
        )
    if action in ("export_csv", "export_both"):
        buf = lots_to_csv(lots)
        await q.message.reply_document(
            document=InputFile(buf, filename=f"goszakup_{kw_safe}_{date_str}.csv"),
            caption=f"📄 CSV есебі — {len(lots)} тендер"
        )

    await q.message.reply_text("✅ Дайын!\n\n/start — жаңа іздеу")


async def sub_time_select(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    q = update.callback_query
    await q.answer()

    hour    = int(q.data.replace("time_", ""))
    chat_id = str(q.message.chat_id)
    p       = context.user_data

    params = {
        "keyword":     p["keyword"],
        "price_min":   p["price_min"],
        "price_max":   p["price_max"],
        "region_code": p["region_code"],
        "region_name": p["region_name"],
        "hour":        hour,
    }
    add_subscription(chat_id, params)

    scheduler: AsyncIOScheduler = context.application.bot_data.get("scheduler")
    if scheduler:
        job_id = f"sub_{chat_id}"
        if scheduler.get_job(job_id):
            scheduler.remove_job(job_id)
        scheduler.add_job(
            scheduled_search,
            trigger=CronTrigger(hour=hour, minute=0, timezone="Asia/Almaty"),
            args=[context.application, int(chat_id), params],
            id=job_id, replace_existing=True,
        )

    await q.edit_message_text(
        f"🔔 *Подписка белсендірілді!*\n\n"
        f"📦 *{params['keyword']}*\n"
        f"💰 {params['price_min']:,} — {params['price_max']:,} ₸\n"
        f"📍 {params['region_name']}\n"
        f"⏰ Күн сайын *{hour:02d}:00* (Алматы)\n\n"
        f"/unsub — тоқтату | /now — қазір іске қос",
        parse_mode="Markdown"
    )
    return ConversationHandler.END


# ══════════════════════════════════════════════════════════════════
# SCHEDULER
# ══════════════════════════════════════════════════════════════════

async def scheduled_search(app: Application, chat_id: int, params: dict):
    logger.info(f"Scheduled: chat={chat_id} kw={params['keyword']}")
    lots = await parse_lots(
        params["keyword"], params["price_min"],
        params["price_max"], params["region_code"],
        max_pages=5
    )
    date_str = datetime.now().strftime("%d.%m.%Y")

    if not lots:
        await app.bot.send_message(
            chat_id=chat_id,
            text=f"🔔 *Күнделікті есеп — {date_str}*\n\n😔 «{params['keyword']}» бойынша тендер табылмады.",
            parse_mode="Markdown"
        )
        return

    await app.bot.send_message(
        chat_id=chat_id,
        text=(
            f"🔔 *Күнделікті есеп — {date_str}*\n"
            f"📦 «{params['keyword']}» | 📍 {params['region_name']}\n"
            f"✅ *{len(lots)} тендер табылды!*\n{'─'*28}"
        ),
        parse_mode="Markdown"
    )
    await send_lots_preview(app.bot, lots, chat_id=chat_id)
    await send_files(app.bot, lots, params, chat_id=chat_id)


def restore_subscriptions(app: Application, scheduler: AsyncIOScheduler):
    subs = load_subscriptions()
    for cid, params in subs.items():
        hour   = params.get("hour", 8)
        job_id = f"sub_{cid}"
        if not scheduler.get_job(job_id):
            scheduler.add_job(
                scheduled_search,
                trigger=CronTrigger(hour=hour, minute=0, timezone="Asia/Almaty"),
                args=[app, int(cid), params],
                id=job_id, replace_existing=True,
            )
    logger.info(f"Restored {len(subs)} subscription(s).")


# ══════════════════════════════════════════════════════════════════
# КОМАНДАЛАР
# ══════════════════════════════════════════════════════════════════

async def subscribe_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    context.user_data["mode"] = "sub"
    await update.message.reply_text(
        "🔔 *Күн сайынғы автоіздеу*\n\n📦 Тауар атауын жаз:",
        parse_mode="Markdown"
    )
    return KEYWORD


async def mysub_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = str(update.effective_chat.id)
    subs    = load_subscriptions()
    if chat_id not in subs:
        await update.message.reply_text("❌ Белсенді подпискаң жоқ.\n/subscribe — орнату")
        return
    p = subs[chat_id]
    await update.message.reply_text(
        f"🔔 *Белсенді подпискаң:*\n\n"
        f"📦 *{p.get('keyword')}*\n"
        f"💰 {p.get('price_min',0):,} — {p.get('price_max',0):,} ₸\n"
        f"📍 {p.get('region_name','—')}\n"
        f"⏰ Күн сайын *{p.get('hour',8):02d}:00*\n\n"
        f"/unsub — тоқтату | /now — қазір іске қос",
        parse_mode="Markdown"
    )


async def unsub_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = str(update.effective_chat.id)
    remove_subscription(chat_id)
    scheduler: AsyncIOScheduler = context.application.bot_data.get("scheduler")
    if scheduler:
        job_id = f"sub_{chat_id}"
        if scheduler.get_job(job_id):
            scheduler.remove_job(job_id)
    await update.message.reply_text("✅ Подписка жойылды.\n/subscribe — қайта орнату")


async def now_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = str(update.effective_chat.id)
    subs    = load_subscriptions()
    if chat_id not in subs:
        await update.message.reply_text("❌ Подпискаң жоқ. /subscribe")
        return
    await update.message.reply_text("🔍 Іздеу жүргізілуде...")
    await scheduled_search(context.application, int(chat_id), subs[chat_id])


async def help_cmd(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "📖 *Командалар:*\n\n"
        "/start — іздеу\n"
        "/subscribe — күн сайынғы автоіздеу\n"
        "/mysub — подпискаңды көру\n"
        "/unsub — подписканы жою\n"
        "/now — қазір іске қосу\n"
        "/cancel — тоқтату\n\n"
        "📊 Нәтиже: Excel + CSV файлдары\n"
        "⚡️ Токенсіз жұмыс істейді!",
        parse_mode="Markdown"
    )


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE) -> int:
    await update.message.reply_text("❌ Тоқтатылды. /start — жаңа іздеу.")
    return ConversationHandler.END


# ══════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════

def main() -> None:
    app = Application.builder().token(TELEGRAM_TOKEN).build()

    scheduler = AsyncIOScheduler(timezone="Asia/Almaty")
    app.bot_data["scheduler"] = scheduler

    conv = ConversationHandler(
        entry_points=[
            CommandHandler("start",     start),
            CommandHandler("subscribe", subscribe_cmd),
        ],
        states={
            KEYWORD: [
                CallbackQueryHandler(mode_select, pattern="^mode_"),
                MessageHandler(filters.TEXT & ~filters.COMMAND, get_keyword),
            ],
            PRICE_MIN: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_price_min)],
            PRICE_MAX: [MessageHandler(filters.TEXT & ~filters.COMMAND, get_price_max)],
            REGION:   [CallbackQueryHandler(get_region,      pattern="^reg_")],
            SUB_TIME: [CallbackQueryHandler(sub_time_select, pattern="^time_")],
        },
        fallbacks=[CommandHandler("cancel", cancel)],
    )

    app.add_handler(conv)
    app.add_handler(CallbackQueryHandler(export_callback, pattern="^export_"))
    app.add_handler(CommandHandler("mysub",  mysub_cmd))
    app.add_handler(CommandHandler("unsub",  unsub_cmd))
    app.add_handler(CommandHandler("now",    now_cmd))
    app.add_handler(CommandHandler("help",   help_cmd))

    async def post_init(application: Application):
        restore_subscriptions(application, scheduler)
        scheduler.start()
        logger.info("✅ Scheduler started.")

    app.post_init = post_init

    logger.info("🤖 Бот іске қосылды (v5.0 — токенсіз)...")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
