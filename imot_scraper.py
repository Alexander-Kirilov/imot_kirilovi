import pandas as pd
import re
import hashlib
import logging
import time
import random
import smtplib
import requests
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from openpyxl import load_workbook
from openpyxl.styles import Font
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeoutError
from bs4 import BeautifulSoup
from datetime import datetime, timedelta
import os
import io
import subprocess
import atexit
from pathlib import Path

SCRIPT_START = time.time()

import agencies  # ERA, Home2U, Явлена — отделни табове в dashboard-а
import duplicates  # един апартамент в няколко обяви — по снимките
import secure_store  # репото е публично → данните, логът и dashboard-ът са криптирани

LOG_FILE = 'imot_scraper.log'

# Без парола не продължаваме — иначе данните ще се запишат некриптирани
secure_store.require_password()
# Логът се пази в репото само криптиран: разкриптираме го в началото,
# а при излизане (вкл. exit()) записваме обратно криптирано копие
secure_store.restore_file(LOG_FILE)
atexit.register(secure_store.seal_file, LOG_FILE)


# ================= LOGGING SETUP =================
logger = logging.getLogger(__name__)
logger.setLevel(logging.INFO)
formatter = logging.Formatter('%(asctime)s | %(levelname)-7s | %(message)s')
file_handler = logging.FileHandler(LOG_FILE, encoding='utf-8')
file_handler.setLevel(logging.INFO)
file_handler.setFormatter(formatter)
logger.addHandler(file_handler)
console_handler = logging.StreamHandler()
# Логовете на GitHub Actions в публично репо се виждат от всеки → там конзолата
# мълчи; пълният лог е в imot_scraper.log.enc (python secure_store.py imot_scraper.log.enc)
console_handler.setLevel(logging.CRITICAL + 1 if os.environ.get("GITHUB_ACTIONS") == "true"
                         else logging.INFO)
console_handler.setFormatter(formatter)
logger.addHandler(console_handler)
# agencies.py и duplicates.py пишат в същия лог
for _module_logger in (agencies.logger, duplicates.logger):
    _module_logger.setLevel(logging.INFO)
    _module_logger.addHandler(file_handler)
    _module_logger.addHandler(console_handler)


def cleanup_log(log_path: str, keep_days: int = 20) -> None:
    """Трие редове от лог файла по-стари от `keep_days` дни."""
    p = Path(log_path)
    if not p.exists():
        return
    cutoff = (datetime.now() - timedelta(days=keep_days)).strftime("%Y-%m-%d")
    try:
        lines = p.read_text(encoding='utf-8', errors='replace').splitlines(keepends=True)
        kept = []
        for line in lines:
            # Форматът е "YYYY-MM-DD HH:MM:SS,mmm | ..." — ако редът започва с дата
            m = re.match(r'(\d{4}-\d{2}-\d{2})', line)
            if m:
                if m.group(1) >= cutoff:
                    kept.append(line)
                # иначе → ред е по-стар, изхвърляме
            else:
                # ред без дата (continuation/traceback) → включваме само ако нещо вече е в kept
                if kept:
                    kept.append(line)
        p.write_text("".join(kept), encoding='utf-8')
        removed = len(lines) - len(kept)
        if removed:
            logger.info(f"Log cleanup: removed {removed} old lines (kept {keep_days} days)")
    except Exception as _log_err:
        logger.warning(f"Log cleanup failed: {_log_err}")


def progress(msg):
    """Етап/бройки — без адреси и цени, затова се показва и в публичния лог на GitHub Actions."""
    logger.info(msg)
    if os.environ.get("GITHUB_ACTIONS") == "true":
        print(f"[прогрес] {datetime.now():%H:%M:%S} {msg}", flush=True)


cleanup_log(LOG_FILE, keep_days=20)

logger.info("=== Starting imot.bg scraper ===")
progress("Старт на обновяването")

# ================= PATHS & CONFIG =================
HISTORY_FILE = "all_listings_history.parquet"
HTML_OUTPUT = Path("docs/index.html")  # GitHub Pages serves from /docs
IMAGES_DIR = Path("docs/images")  # Downloaded listing images
HTML_OUTPUT.parent.mkdir(exist_ok=True)
IMAGES_DIR.mkdir(parents=True, exist_ok=True)

TODAY = datetime.now().strftime("%Y-%m-%d")
NOW_STR = datetime.now().strftime("%d.%m.%Y %H:%M")
timestamp = datetime.now().strftime("%Y%m%d_%H%M")
excel_file = f"imot_bg_scraping_{timestamp}.xlsx"

# ── Email ─────────────────────────────────────────────────────────────────────
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
SENDER_EMAIL = os.environ.get("SENDER_EMAIL")
SENDER_PASSWORD = os.environ.get("GMAIL_APP_PASSWORD")
if not SENDER_PASSWORD:
    logger.error("GMAIL_APP_PASSWORD secret is not set!")

# Списък с получатели от променлива на средата (разделени със запетая)
RECEIVERS_RAW = os.environ.get("RECEIVERS")
RECEIVERS = [r.strip() for r in RECEIVERS_RAW.split(",") if r.strip()]

# ── Search URL ────────────────────────────────────────────────────────────────
# Един или няколко адреса (по един на ред): imot.bg позволява само един квартал и
# един вид в адреса, напр. …/grad-sofiya/mladost-1/tristaen → 5 квартала × 3 вида = 15
base_url = os.environ.get(
    "BASE_URL",
)
BASE_URLS = [u for u in re.split(r'\s+', base_url or "") if u.startswith("http")]

listings = []
LIST_IMAGES = {}  # линк → снимките от списъка с резултати (пълен размер)

# ── Column constants ──────────────────────────────────────────────────────────
COL_LINK = 'Link'
COL_PRICE = 'Price_EUR'
COL_SIZE = 'Size_sqm'
COL_PRICE_PER_SQM = 'Price_EUR_per_sqm'
COL_LOCATION = 'Location'
COL_FLOOR = 'Floor'
COL_TOTAL_FLOORS = 'Total_floors'
COL_YEAR = 'Year_built'
COL_INFO = 'Info'
COL_TITLE = 'Title'
COL_SCRAPED_DATE = 'Scraped_Date'
COL_FIRST_SEEN = 'First_Seen_Date'
COL_PRICE_HISTORY = 'Price_History'
COL_SOLD = 'Sold'
COL_SITE_PRICE_HISTORY = 'Свалена_ценова_история'
COL_IMAGES = 'Image_Paths'  # comma-separated relative paths
COL_LAST_PRICE_CHANGE_DATE = 'Last_Price_Change_Date'
COL_BULK_IMPORT = 'Bulk_Import'  # True ако имотът е добавен при bulk run (>5 нови наведнъж)
COL_SITE_DATE = 'Site_Ad_Date'  # Датата от самата обява (div.adPrice > div.info)
COL_SITE_DATE_KIND = 'Site_Ad_Date_Kind'  # "Коригирана" / "Публикувана" / …
COL_FIRST_SCRAPED = 'First_Scraped_Date'  # Кога скраперът е видял обявата за пръв път
COL_AGE_DAYS = 'Age_Days'  # На колко дни е обявата спрямо COL_FIRST_SEEN
COL_CONSTRUCTION = 'Construction_Type'  # Вид строителство: Тухла / Панел / ЕПК / …
COL_SOURCE = agencies.COL_SOURCE  # Сайт: imot.bg / ERA / Home2U / Явлена
COL_DETAILS_DATE = 'Details_Date'  # кога за последно са теглени детайлите (ценова история, снимки…)
COL_SOURCE_KEY = agencies.COL_SOURCE_KEY  # Ключ на сайта за филтъра: imot / era / …

IMOT_SOURCE, IMOT_KEY = "imot.bg", "imot"
# Само за показване: една "История на цената" от двете истории (виж merged_history)
COL_HISTORY_VIEW = 'History_View'
# Само за показване: "Етаж" като "4 / 11" (етаж / общо етажи)
COL_FLOOR_VIEW = 'Floor_View'
# Само за показване: истинската дата на публикуване (imot.bg — от номера на обявата)
COL_AD_CREATED = 'Ad_Created_Date'

# Текстови колони, които се пазят като низ (без NaN) при запис в parquet/Excel
TEXT_COLS = (
    COL_SITE_DATE, COL_SITE_DATE_KIND, COL_FIRST_SCRAPED,
    COL_FIRST_SEEN, COL_CONSTRUCTION, duplicates.COL_IMAGE_HASHES, COL_DETAILS_DATE,
)

# Праг — ако в един run се добавят повече от толкова нови, се смятат за bulk import
BULK_IMPORT_THRESHOLD = 5

# Лимити срещу увисване (GitHub прекъсва стъпката след 80 мин)
PAGE_LOAD_TIMEOUT_SEC = 45   # една страница в Chrome (Selenium) — по подразбиране е 5 мин
DETAIL_BUDGET_MIN = 55       # детайлите на imot.bg общо; след това — с каквото има
ROTATE_PER_RUN = 40          # обяви "на смени" за освежаване на ценовата история от сайта
IMPORT_EMAIL_THRESHOLD = 30  # повече нови наведнъж = първоначално зареждане → не в имейла
LIST_IMAGES_BUDGET_MIN = 15  # снимки от списъка за обяви без снимки (след първото зареждане са малко)
RUN_BUDGET_MIN = 100         # целият скрипт (GitHub спира стъпката на 110-ата минута)
AGENCIES_DEADLINE_MIN = 45   # другите сайтове приключват до тази минута от старта

# Колко дни назад обхваща табът "Нови" в dashboard-а
RECENT_DAYS = 10


# ================= HELPERS =================

def clean_price(raw):
    if not raw:
        return None
    m = re.search(r'([\d\s.,]+)\s*€', raw)
    if not m:
        return None
    cleaned = m.group(1).replace(' ', '').replace(',', '.')
    try:
        return float(cleaned)
    except ValueError:
        logger.warning(f"Failed to parse price: {raw}")
        return None


def normalize_location(loc):
    if not loc:
        return loc
    rules = {
        r'Младост\s*IV-ти': 'Младост 4',
        r'Младост\s*IV': 'Младост 4',
        r'Младост\s*V': 'Младост 5',
        r'Младост\s*III': 'Младост 3',
        r'Младост\s*II': 'Младост 2',
        r'Младост\s*I\b': 'Младост 1',
    }
    orig = loc
    for pat, repl in rules.items():
        loc = re.sub(pat, repl, loc, flags=re.IGNORECASE)
    if orig != loc:
        logger.debug(f"Normalized location: {orig} → {loc}")
    return loc


BG_MONTHS = {
    'януари': 1, 'февруари': 2, 'март': 3, 'април': 4, 'май': 5, 'юни': 6,
    'юли': 7, 'август': 8, 'септември': 9, 'октомври': 10, 'ноември': 11, 'декември': 12,
}

# "Коригирана в 16:01 на 17 септември, 2026 год." / "Публикувана на 3 март, 2026 год."
AD_DATE_RE = re.compile(
    r'(Коригирана|Публикувана|Обновена|Актуализирана|Добавена)\s*'
    r'(?:в\s*\d{1,2}:\d{2}\s*)?на\s*(\d{1,2})\s+([А-Яа-я]+)\s*,?\s*(\d{4})',
    re.IGNORECASE,
)

# Където imot.bg държи реда с датата на обявата
AD_DATE_SELECTORS = ('div.adPrice div.info', 'div.adPrice', 'div.adv', 'div.advHeader')


def parse_ad_date_from_html(raw_html):
    """Вади датата на обявата от самата страница в imot.bg.

    Връща ('YYYY-MM-DD', вид) напр. ('2026-09-17', 'Коригирана'), или ('', '').
    """
    if not raw_html:
        return "", ""

    text = ""
    try:
        soup = BeautifulSoup(raw_html, 'html.parser')
        for sel in AD_DATE_SELECTORS:
            el = soup.select_one(sel)
            if el:
                candidate = el.get_text(" ", strip=True)
                if AD_DATE_RE.search(candidate):
                    text = candidate
                    break
        if not text:
            # Последен опит — целият текст на страницата
            text = soup.get_text(" ", strip=True)
    except Exception as soup_err:
        logger.debug(f"parse_ad_date: BeautifulSoup гръмна ({soup_err}) → суров HTML")
        text = str(raw_html)

    m = AD_DATE_RE.search(text.replace("\xa0", " "))
    if not m:
        return "", ""

    month = BG_MONTHS.get(m.group(3).lower())
    if not month:
        logger.debug(f"parse_ad_date: непознат месец '{m.group(3)}'")
        return "", ""
    try:
        parsed = datetime(int(m.group(4)), month, int(m.group(2)))
    except ValueError:
        logger.warning(f"parse_ad_date: невалидна дата в '{m.group(0)}'")
        return "", ""

    return parsed.strftime("%Y-%m-%d"), m.group(1).capitalize()


# Вид строителство, както го изписва imot.bg (за разпознаване в свободен текст)
CONSTRUCTION_TYPES = (
    'Метална конструкция', 'Монолитна', 'Монолит', 'Сглобяема',
    'Гредоред', 'Тухла', 'Панел', 'ЕПК', 'ПК',
)


def _clean_construction(raw):
    """'Тухла, ' → 'Тухла'. Връща '' ако вместо вид е попаднала годината."""
    txt = str(raw or "").replace("\xa0", " ").strip().strip(",").strip()
    if not txt:
        return ""
    # Когато обявата няма вид строителство, първият <strong> е годината
    if re.search(r'\d{4}', txt) or 'експлоатация' in txt.lower():
        return ""
    return txt


def _construction_from_text(text):
    """Търси вид строителство по речник — за текста от списъчната страница."""
    s = str(text or "")
    for name in CONSTRUCTION_TYPES:
        if re.search(rf'(?<![А-Яа-яA-Za-z]){re.escape(name)}(?![А-Яа-яA-Za-z])',
                     s, re.IGNORECASE):
            return name
    return ""


def parse_construction_from_html(raw_html):
    """Вид строителство от страницата на обявата.

    Структурата в imot.bg е:
        <div class="adParams">
          …
          <div>Строителство:<br><strong>Тухла, </strong>
               Въведен в експлоатация <strong>2023 г.</strong></div>
        </div>
    Връща напр. 'Тухла', или '' ако обявата не посочва вид.
    """
    if not raw_html:
        return ""
    try:
        soup = BeautifulSoup(raw_html, 'html.parser')
    except Exception as soup_err:
        logger.debug(f"parse_construction: BeautifulSoup гръмна ({soup_err})")
        return ""

    params = soup.select_one('div.adParams')
    if not params:
        return ""

    for block in params.find_all('div'):
        block_text = block.get_text(" ", strip=True)
        if not block_text.startswith('Строителство'):
            continue
        strong = block.find('strong')
        value = _clean_construction(strong.get_text(" ", strip=True) if strong else "")
        # Ако първият <strong> е годината → пробваме по речник в целия блок
        return value or _construction_from_text(block_text)

    return ""


def days_since(date_str):
    """Колко дни са минали от 'YYYY-MM-DD'. None ако липсва/е невалидна дата."""
    s = str(date_str or "").strip()[:10]
    if not s:
        return None
    try:
        d = datetime.strptime(s, "%Y-%m-%d").date()
    except ValueError:
        return None
    delta = (datetime.now().date() - d).days
    return delta if delta >= 0 else 0


def fmt_age(days):
    """'днес' / '1 ден' / '17 дни' / '—'."""
    if days is None:
        return "—"
    if days == 0:
        return "днес"
    if days == 1:
        return "1 ден"
    return f"{days} дни"


def parse_total_ads(page_content):
    soup = BeautifulSoup(page_content, 'html.parser')
    text = soup.get_text(separator=' ', strip=True)
    m = re.search(r'(?:от\s*общо\s*|от\s*)(\d+)\s*обяв[иа]', text, re.IGNORECASE)
    if m:
        return int(m.group(1))
    m2 = re.search(r'(\d+)\s*[-–]\s*\d+\s*от\s*общо\s*(\d+)', text)
    if m2:
        return int(m2.group(2))
    return None


def parse_page(page_content, pg_num=None):
    soup = BeautifulSoup(page_content, 'html.parser')
    items = soup.find_all('div', class_='item')
    if not items:
        logger.warning(f"No items found on page {pg_num or 1}")
        return 0

    page_count = 0
    for item in items:
        try:
            title_a = item.find('a', class_='title')
            if not title_a:
                continue

            title = title_a.get_text(separator=' ', strip=True)
            href = title_a['href'].strip()
            if 'fakti.bg' in href.lower() or not href.startswith(('https://www.imot.bg', '//', '/')):
                continue
            if href.startswith('//'):
                href = 'https:' + href
            elif href.startswith('/'):
                href = 'https://www.imot.bg' + href
            elif not href.startswith('http'):
                href = 'https://www.imot.bg/' + href

            # Първите две снимки — същите като в обявата (малки; пълният размер — при тегленето)
            pics = [img.get('src') or '' for img in item.find_all('img')]
            pics = ['https:' + u if u.startswith('//') else u for u in pics if 'photosimotbg' in u]
            if pics:
                LIST_IMAGES[href] = pics[:2]

            price_div = item.find('div', class_='price')
            price_raw = price_div.get_text(strip=True) if price_div else ''
            price_eur = clean_price(price_raw)

            info_div = item.find('div', class_='info')
            info_text = info_div.get_text(strip=True) if info_div else ''

            size = None
            m = re.search(r'(\d{2,3})\s*кв\.?\s*м', info_text)
            if m:
                size = int(m.group(1))

            floor = total_floors = None
            m_floor = re.search(r'(\d+)\s*[-–]\s*(?:ти|ри)?', info_text)
            if m_floor:
                floor = int(m_floor.group(1))
            m_total = re.search(r'(?:от\s*|/\s*)(\d+)', info_text)
            if m_total:
                total_floors = int(m_total.group(1))

            year = None
            m_year = re.search(r'(19\d{2}|20\d{2})(?:\s*[-–]\s*(19\d{2}|20\d{2}))?', info_text)
            if m_year:
                year = m_year.group(0).strip()

            location = None
            if 'град София,' in title:
                location = title.split('град София,')[-1].strip()
                location = normalize_location(location)

            price_m2 = round(price_eur / size, 2) if price_eur and size and size > 0 else None

            listings.append({
                COL_TITLE: title,
                COL_LOCATION: location,
                COL_PRICE: price_eur,
                COL_SIZE: size,
                COL_PRICE_PER_SQM: price_m2,
                COL_FLOOR: floor,
                COL_TOTAL_FLOORS: total_floors,
                COL_YEAR: year,
                COL_INFO: info_text,
                # Първо предположение от списъка; детайлната страница го уточнява
                COL_CONSTRUCTION: _construction_from_text(info_text),
                COL_LINK: href,
                COL_SCRAPED_DATE: TODAY,
                COL_FIRST_SEEN: TODAY,
                COL_PRICE_HISTORY: "",
                COL_SITE_PRICE_HISTORY: "",
                COL_IMAGES: "",
            })
            page_count += 1
        except Exception as parse_err:
            logger.warning(f"Error parsing item on page {pg_num or 1}: {parse_err}")

    logger.info(f"Scraped {page_count} listings from page {pg_num or 1}")
    return page_count


def format_price_history_entry(price, date_str):
    if pd.isna(price) or price is None or pd.isna(date_str):
        return ""
    try:
        price_int = int(round(float(price)))
        return f"{price_int:,} € ({date_str})"
    except (ValueError, TypeError):
        return ""


def append_current_if_needed(hist, price, date):
    if pd.isna(price) or pd.isna(date):
        return hist if isinstance(hist, str) else ""
    curr = format_price_history_entry(price, date)
    if not isinstance(hist, str):
        hist = ""
    if curr and curr not in hist:
        return f"{hist} → {curr}" if hist.strip() else curr
    return hist


def deduplicate_history(df, link_col, price_history_col):
    def merge_history(series):
        vals = [v.strip() for v in series if isinstance(v, str) and v.strip()]
        seen = set()
        result = []
        for v in vals:
            if v not in seen:
                seen.add(v)
                result.append(v)
        return " → ".join(result) if result else ""

    df[price_history_col] = df[price_history_col].fillna("").astype(str)
    agg = {}
    for col_key in df.columns:
        agg[col_key] = merge_history if col_key == price_history_col else 'last'
    return df.groupby(link_col, as_index=False).agg(agg)


def combine_price_histories(histories):
    """Няколко истории "220,000 € (2026-10-07) → …" → една, по дата, без повторена цена."""
    entries = []
    for hist in histories:
        for m in re.finditer(r'([\d,]+)\s*€\s*\((\d{4}-\d{2}-\d{2})\)', str(hist or "")):
            entries.append((m.group(2), int(m.group(1).replace(",", ""))))
    result = []
    for date_str, price in sorted(entries):
        if not result or result[-1][1] != price:
            result.append((date_str, price))
    return " → ".join(format_price_history_entry(p, d) for d, p in result)


def merge_same_ad(df):
    """Записи с един и същ номер на обява (различен адрес) → един запис с актуалния адрес."""
    if df.empty:
        return df
    numbers = df[COL_LINK].map(duplicates.ad_number)
    dup_mask = numbers.ne("") & numbers.duplicated(keep=False)
    if not dup_mask.any():
        return df
    merged = []
    for _, grp in df[dup_mask].groupby(numbers[dup_mask]):
        grp = grp.sort_values(COL_SCRAPED_DATE)
        rec = grp.iloc[-1].to_dict()  # най-новият запис — с актуалния адрес и статус
        rec[COL_PRICE_HISTORY] = combine_price_histories(grp[COL_PRICE_HISTORY])
        for col in (COL_FIRST_SEEN, COL_FIRST_SCRAPED):
            dates = [d for d in grp[col].fillna("").astype(str).str.strip() if d and d != "nan"]
            if dates:
                rec[col] = min(dates)
        site_hists = [h for h in grp[COL_SITE_PRICE_HISTORY].fillna("").astype(str) if h.strip()]
        if site_hists:
            rec[COL_SITE_PRICE_HISTORY] = max(site_hists, key=len)
        if not _text(rec.get(COL_IMAGES)):
            rec[COL_IMAGES] = next((_text(p) for p in grp[COL_IMAGES] if _text(p)), "")
        scraper_hist = rec[COL_PRICE_HISTORY] if " → " in rec[COL_PRICE_HISTORY] else ""
        last_change = extract_last_price_change_date(scraper_hist, rec.get(COL_SITE_PRICE_HISTORY, ""))
        existing = rec.get(COL_LAST_PRICE_CHANGE_DATE)
        existing = "" if existing is None or pd.isna(existing) else str(existing)
        if last_change and last_change > existing:
            rec[COL_LAST_PRICE_CHANGE_DATE] = last_change
        merged.append(rec)
    logger.info(f"Сляти записи със сменен адрес (същия номер на обява): {int(dup_mask.sum())} → {len(merged)}")
    return pd.concat([df[~dup_mask], pd.DataFrame(merged)], ignore_index=True)


def download_list_images(df_new):
    """Снимки направо от списъка с резултати за обяви, които още нямат свалени снимки.

    Така обявите имат снимки веднага, без да чакат детайлите (~17 с на обява, а при
    стотици нови — няколко обновявания). Детайлите после ползват вече свалените файлове.
    """
    todo = []
    for link in df_new[COL_LINK]:
        lid = get_listing_id_from_url(link)
        if lid and LIST_IMAGES.get(link) and not any((IMAGES_DIR / lid).glob("*.jpg")):
            todo.append(link)
    start, saved = time.time(), {}
    for link in todo:
        if (time.time() - start) / 60 > LIST_IMAGES_BUDGET_MIN \
                or (time.time() - SCRIPT_START) / 60 > RUN_BUDGET_MIN - 5:
            logger.warning(f"Снимки от списъка: лимитът изтече на {len(saved)}/{len(todo)}")
            break
        # Пълният размер е в /big1/ или /big/ (според обявата); малката не се взима —
        # ако и двете липсват, снимките идват с детайлите
        for size_dir in ("big1", "big"):
            urls = [re.sub(r'/([^/]+\.jpg)$', rf'//{size_dir}/\1', u) for u in LIST_IMAGES[link]]
            paths = download_images_from_urls(link, urls)
            if isinstance(paths, tuple) and paths[0]:
                saved[link] = paths[0]
                break
        time.sleep(0.2)
    if todo:
        progress(f"[imot.bg] снимки от списъка: {len(saved)} от {len(todo)} обяви без снимки")
    return saved


def heal_image_paths(df):
    """Обяви без записани снимки, чиито снимки вече са свалени в docs/images/<номер>/."""
    if df.empty or COL_IMAGES not in df.columns:
        return df
    healed = 0
    for i in df.index:
        if _text(df.at[i, COL_IMAGES]):
            continue
        lid = get_listing_id_from_url(str(df.at[i, COL_LINK] or ""))
        files = sorted((IMAGES_DIR / lid).glob("*.jpg")) if lid else []
        if files:
            df.at[i, COL_IMAGES] = ",".join(f"images/{lid}/{f.name}" for f in files)
            if duplicates.COL_IMAGE_HASHES in df.columns:
                df.at[i, duplicates.COL_IMAGE_HASHES] = ""  # отпечатъците — наново
            healed += 1
    if healed:
        progress(f"[imot.bg] снимки, върнати от вече свалените файлове: {healed}")
    return df


def repair_from_git_versions(df):
    """Еднократно: връща изгубеното заради бъга в сливането от старите версии на данните в git.

    До 09.10.2026 след първата нова обява в списъка всички следващи (вече познати) се
    записваха като нови → губеха се ценовата история, снимките, датата от сайта, видът
    строителство. Пуска се ръчно: Actions → Imot.bg Scraper → Run workflow → repair.
    Само допълва празни полета и обединява историите — нищо не трие.
    """
    enc = secure_store.enc_path(HISTORY_FILE).as_posix()
    try:
        shas = subprocess.run(["git", "log", "--format=%H", "--", enc],
                              capture_output=True, text=True, check=True).stdout.split()
    except Exception as e:
        logger.warning(f"Възстановяване: няма достъп до git ({e})")
        return df
    versions, skipped = [], 0
    for sha in reversed(shas):  # от най-старата към най-новата
        try:
            blob = subprocess.run(["git", "show", f"{sha}:{enc}"], capture_output=True, check=True).stdout
            versions.append(pd.read_parquet(io.BytesIO(secure_store.decrypt_bytes(blob))))
        except (Exception, SystemExit) as e:  # друга парола / повреден файл → пропуска се
            skipped += 1
            logger.warning(f"Възстановяване: версия {sha[:7]} е пропусната ({e})")

    def key(link):
        return duplicates.ad_number(link) or str(link)

    past = {}  # номер на обявата → записите ѝ във всички версии, от най-стария
    for version in versions:
        for rec in version.to_dict("records"):
            past.setdefault(key(rec.get(COL_LINK)), []).append(rec)

    def first_value(recs, col):  # последната непразна стойност
        return next((_text(r.get(col)) for r in reversed(recs) if _text(r.get(col))), "")

    fixed = {"ценова история": 0, "снимки": 0, "история от сайта": 0, "дата от сайта": 0,
             "строителство": 0, "видяна за пръв път": 0, "масово добавена": 0}
    for i in df.index:
        recs = past.get(key(df.at[i, COL_LINK]))
        if not recs:
            continue
        cur = df.loc[i].to_dict()

        # Ценовата история, засечена от скрапера: обединение на всички версии
        hist_now = combine_price_histories([cur.get(COL_PRICE_HISTORY)])
        hist = combine_price_histories([r.get(COL_PRICE_HISTORY) for r in recs] + [cur.get(COL_PRICE_HISTORY)])
        if hist != hist_now:
            df.at[i, COL_PRICE_HISTORY] = hist
            fixed["ценова история"] += 1

        # Ценовата история от imot.bg — най-пълната
        site_now = _text(cur.get(COL_SITE_PRICE_HISTORY))
        site = max([_text(r.get(COL_SITE_PRICE_HISTORY)) for r in recs] + [site_now], key=len)
        if len(site) > len(site_now):
            df.at[i, COL_SITE_PRICE_HISTORY] = site
            fixed["история от сайта"] += 1

        # Полета, които само се допълват, ако сега са празни
        for col, label in ((COL_IMAGES, "снимки"), (COL_SITE_DATE, "дата от сайта"),
                           (COL_SITE_DATE_KIND, None), (COL_CONSTRUCTION, "строителство")):
            if col in df.columns and not _text(cur.get(col)):
                val = first_value(recs, col)
                if val:
                    df.at[i, col] = val
                    if label:
                        fixed[label] += 1
                    if col == COL_IMAGES and duplicates.COL_IMAGE_HASHES in df.columns:
                        df.at[i, duplicates.COL_IMAGE_HASHES] = ""  # отпечатъците — наново

        # Кога е видяна за пръв път — най-ранната дата
        for col in (COL_FIRST_SCRAPED, COL_FIRST_SEEN):
            dates = [d for d in (_text(r.get(col)) for r in recs + [cur]) if d]
            if dates and min(dates) != _text(cur.get(col)):
                df.at[i, col] = min(dates)
                if col == COL_FIRST_SCRAPED:
                    fixed["видяна за пръв път"] += 1

        # "Масово добавена" — както при първото ѝ добавяне
        first_bulk = recs[0].get(COL_BULK_IMPORT)
        if first_bulk is not None and not pd.isna(first_bulk) \
                and bool(first_bulk) != bool(cur.get(COL_BULK_IMPORT)):
            df.at[i, COL_BULK_IMPORT] = bool(first_bulk)
            fixed["масово добавена"] += 1

        # Последна промяна на цената — по обединените истории
        changes = [_text(r.get(COL_LAST_PRICE_CHANGE_DATE)) for r in recs + [cur]]
        changes.append(extract_last_price_change_date(hist if " → " in hist else "",
                                                      site if " → " in site else ""))
        changes = [d for d in changes if d]
        if changes and max(changes) != _text(cur.get(COL_LAST_PRICE_CHANGE_DATE)):
            df.at[i, COL_LAST_PRICE_CHANGE_DATE] = max(changes)

        # Кога са теглени детайлите — за да не се теглят всички наново
        if COL_DETAILS_DATE in df.columns and not _text(cur.get(COL_DETAILS_DATE)):
            done = next((d for d in (details_date_of(r) for r in reversed(recs)) if d), "")
            if done:
                df.at[i, COL_DETAILS_DATE] = done

    progress(f"[възстановяване] версии: {len(versions)}" + (f" (пропуснати {skipped})" if skipped else "")
             + " · " + " · ".join(f"{k}: {v}" for k, v in fixed.items()))
    return df


def details_date_of(rec):
    """Кога са теглени детайлите. За стари записи без колоната — по това дали ги има."""
    done = rec.get(COL_DETAILS_DATE)
    if done is not None and not pd.isna(done) and str(done).strip():
        return str(done).strip()
    has_details = any(str(rec.get(col) or "").strip() not in ("", "nan", "None")
                      for col in (COL_IMAGES, COL_SITE_DATE, COL_SITE_PRICE_HISTORY))
    scraped = rec.get(COL_SCRAPED_DATE)
    return str(scraped).strip() if has_details and scraped is not None and not pd.isna(scraped) else ""


def pick_detail_links(df_new):
    """Кои обяви да се отворят за детайли (~17 с на обява) — не всички при всяко обновяване.

    1) нови; 2) с променена цена в списъка; 3) без изтеглени детайли досега;
    4) ROTATE_PER_RUN "на смени" — най-отдавна обновените, за да се освежава ценовата
       история от сайта. Детайлите имат и общ лимит на времето (DETAIL_BUDGET_MIN).
    """
    links = df_new[COL_LINK].tolist()
    hist = secure_store.read_parquet(HISTORY_FILE) if secure_store.exists(HISTORY_FILE) else pd.DataFrame()
    if hist.empty:
        return links
    known = {duplicates.ad_number(r.get(COL_LINK)) or r.get(COL_LINK): r for r in hist.to_dict("records")}
    new, changed, missing, rest = [], [], [], []
    for _, row in df_new.iterrows():
        link = row[COL_LINK]
        rec = known.get(duplicates.ad_number(link) or link)
        if rec is None:
            new.append(link)
            continue
        price, old_price = row.get(COL_PRICE), rec.get(COL_PRICE)
        if pd.notna(price) and pd.notna(old_price) and round(float(price)) != round(float(old_price)):
            changed.append(link)
        elif not details_date_of(rec):
            missing.append(link)
        else:
            rest.append((details_date_of(rec), link))
    rotation = [link for _, link in sorted(rest)[:ROTATE_PER_RUN]]
    progress(f"[imot.bg] детайли за: нови {len(new)} · нова цена {len(changed)} · "
             f"без детайли {len(missing)} · на смени {len(rotation)} (от {len(links)})")
    return new + changed + missing + rotation


def relink_changed_urls(df, new_links):
    """Обява с нов адрес, но познат номер → записът в историята поема новия адрес."""
    if df.empty:
        return df
    by_number = {duplicates.ad_number(link): link for link in new_links if duplicates.ad_number(link)}

    def current(link):
        new = by_number.get(duplicates.ad_number(link))
        return new if new and new != link else link

    updated = df[COL_LINK].map(current)
    changed = int((updated != df[COL_LINK]).sum())
    if changed:
        logger.info(f"Обяви със сменен адрес в imot.bg (същия номер): {changed}")
    df[COL_LINK] = updated
    return df


def extract_last_price_change_date(price_history: str, site_price_history: str) -> str:
    """Връща най-скорошната дата от двата вида история, или '' ако няма."""
    dates = []
    for m in re.finditer(r'\((\d{4}-\d{2}-\d{2})\)', str(price_history or "")):
        dates.append(m.group(1))
    for m in re.finditer(r'(\d{2})\.(\d{2})\.(\d{4})', str(site_price_history or "")):
        dates.append(f"{m.group(3)}-{m.group(2)}-{m.group(1)}")
    for m in re.finditer(r'(\d{4}-\d{2}-\d{2})', str(site_price_history or "")):
        dates.append(m.group(1))
    return max(dates) if dates else ""


def has_price_change_in_period(price_history: str, site_price_history: str, days: int = 30) -> bool:
    """Вярно ако има промяна в някоя от двете истории И е в рамките на `days` дни."""
								  
    cutoff = (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d")
    has_scraper_change = " → " in str(price_history or "")
    has_site_change = " → " in str(site_price_history or "")
    if not (has_scraper_change or has_site_change):
        return False
    last_date = extract_last_price_change_date(price_history, site_price_history)
    return last_date >= cutoff if last_date else False


def merged_history(row):
    """Една "История на цената" за показване → (текст, от_imot_bg, дата_на_последна_промяна).

    imot.bg дава собствена история (по-пълна — и отпреди скрапера), затова е с предимство;
    иначе — засечената от скрапера, но само ако има реална промяна (а не една цена).
    Данните остават в двете колони — табът "Промени" и имейлът ползват и двете.
    """
    site_hist = str(row.get(COL_SITE_PRICE_HISTORY, "") or "").strip()
    scraper_hist = str(row.get(COL_PRICE_HISTORY, "") or "").strip()
    if site_hist.lower() in ("nan", "none", "—"):
        site_hist = ""
    if site_hist:
        return site_hist, True, extract_last_price_change_date(scraper_hist, site_hist)
    if " → " in scraper_hist:
        return scraper_hist, False, extract_last_price_change_date(scraper_hist, "")
    return "", False, ""


def parse_site_price_history_html(raw_html):
    if not raw_html or len(raw_html) < 100:
        return ""

    soup = BeautifulSoup(raw_html, 'html.parser')

    # Търсим контейнера по различни начини
    container = soup.find('div', id='priceHistory2')
    if not container:
        return ""

    statistiki = container.find('statistiki')
    if not statistiki:
        statistiki = soup.find('statistiki')
    if not statistiki:
        return ""

    divs = statistiki.find_all('div', recursive=False)
    if len(divs) < 10:
        logger.debug(f"Недостатъчно div-ове в price history: {len(divs)}")
        return ""

    def clean(el):
        if not el:
            return ""
        return el.get_text(separator=" ", strip=True).replace("\xa0", " ").strip()

    parts = []
    # Пропускаме header-а (обикновено първите 4 div-а)
    data_divs = divs[4:]

    for i in range(0, len(data_divs), 4):
        if i + 2 >= len(data_divs):
            break
        date_txt = clean(data_divs[i])
        change_txt = clean(data_divs[i + 1])
        price_txt = clean(data_divs[i + 2])

        if not price_txt or "€" not in price_txt:
            continue

        if any(x in date_txt.lower() for x in ["начало", "начална"]):
            parts.append(f"Начална: {price_txt}")
        else:
            span_class = ""
            if "-" in change_txt:
                span_class = ' class="price-down"'
            elif "+" in change_txt:
                span_class = ' class="price-up"'

            change_part = f' <span{span_class}>{change_txt}</span>' if change_txt and change_txt not in ["",
                                                                                                         "—"] else ""
            parts.append(f"{date_txt}{change_part} → {price_txt}")

    result = " | ".join(parts)
    if result:
        logger.info(f"Успешно извлечена история: {result[:120]}...")
    else:
        logger.warning("Не успях да извлека ценова история от страницата")

    return result


# ================= IMAGE DOWNLOAD =================

def get_listing_id_from_url(url):
    """Извлича ID-то на обявата от URL-а (напр. 1c176432069391545)"""
    match = re.search(r'obiava-([a-z0-9]+)-', url)
    return match.group(1) if match else None


def extract_images(page, listing_url, max_images=2):
    urls = []
    listing_id = get_listing_id_from_url(listing_url)

    if not listing_id:
        logger.warning("Could not extract listing ID from URL")
        return []

    try:
        page.wait_for_timeout(1500)

        for _ in range(5):
            page.mouse.wheel(0, 1000)
            page.wait_for_timeout(500)

        images = page.query_selector_all("img.carouselimg")

        candidates_with_id = []
        candidates_fallback = []
        for img in images:
            try:
                data_src_gallery = img.get_attribute("data-src-gallery")
                data_src = img.get_attribute("data-src")
                src = img.get_attribute("src")
                alt = img.get_attribute("alt") or ""

                candidate = data_src_gallery or data_src or src

                if candidate and ("imotstatic" in candidate or "cdn" in candidate or "focus.bg" in candidate):
                    m = re.search(r'изображение\s+(\d+)', alt, re.IGNORECASE)
                    order = int(m.group(1)) if m else 9999

                    if listing_id in candidate:
                        candidates_with_id.append((order, candidate))
                    else:
                        candidates_fallback.append((order, candidate))
            except:
                continue

        # Ако точните съвпадения има – ползваме тях, иначе – fallback без ID
        candidates = candidates_with_id if candidates_with_id else candidates_fallback
        if candidates_fallback and not candidates_with_id:
            logger.info(f"  ℹ listing_id not in CDN URLs, using fallback images for {listing_id}")

        # Сортираме по номер → изображение 1 първо, изображение 2 второ и т.н.
        candidates.sort(key=lambda x: x[0])
        urls = [url for _, url in candidates]

        # Премахваме дубликати и лимитираме
        unique_urls = list(dict.fromkeys(urls))
        logger.debug(
            f"Found {len(unique_urls)} images for listing {listing_id}, "
            f"order: {[o for o, _ in candidates[:max_images]]}"
        )

        return unique_urls[:max_images]

    except Exception as extract_img_error:
        logger.warning(f"extract_images error: {extract_img_error}")
        return urls


def download_images_from_urls(listing_url, image_urls, max_images=2):
    if not image_urls:
        logger.warning(f"No valid images found for {listing_url}")
        return ""

    lid = get_listing_id_from_url(listing_url)
    img_dir = IMAGES_DIR / lid
    img_dir.mkdir(parents=True, exist_ok=True)

    existing_hashes = set()
    for existing in img_dir.glob("*.jpg"):
        try:
            existing_hashes.add(hashlib.md5(existing.read_bytes()).hexdigest())
        except Exception:
            pass

    saved = []
    headers = {'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36'}

    new_count = 0
    for i, src in enumerate(image_urls[:max_images], start=1):
        try:
            path = img_dir / f"{i}.jpg"
            if path.exists():
                saved.append(f"images/{lid}/{i}.jpg")
                logger.debug(f"✓ Already exists, skipping image {i} for {lid}")
                continue

            r = requests.get(src, timeout=20, headers=headers)
            if r.status_code == 200 and len(r.content) > 10000:
                img_hash = hashlib.md5(r.content).hexdigest()
                if img_hash in existing_hashes:
                    logger.debug(f"⟳ Duplicate image (hash match), skipping {i} for {lid}")
                    continue
                path.write_bytes(r.content)
                existing_hashes.add(img_hash)
                saved.append(f"images/{lid}/{i}.jpg")
                new_count += 1
                logger.debug(f"✓ Downloaded image {i} for {lid}")
        except Exception as ex:
            logger.debug(f"Download failed: {ex}")

    return ",".join(saved) if saved else "", new_count


# ================= SELENIUM + PLAYWRIGHT: PRICE HISTORY + IMAGES =================

def scrape_site_price_histories_selenium(links):
    if not links:
        return {}

    total = len(links)
    result = {
        url: {"price_history": "", "images": "", "site_date": "",
              "site_date_kind": "", "construction": "", "done": False}
        for url in links
    }

    logger.info(f"Processing {total} listings...")

    # Selenium за price history
    driver = None
    try:
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC

        options = Options()
        options.add_argument("--headless")
        options.add_argument("--no-sandbox")
        options.add_argument("--disable-dev-shm-usage")
        options.add_argument("--window-size=1920,1080")
        options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36")

        driver = webdriver.Chrome(options=options)
        driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT_SEC)
        wait = WebDriverWait(driver, 10)
    except Exception as selenium_err:
        logger.error(f"Selenium failed: {selenium_err}")

    # Playwright за снимки
    pw_browser = None
    try:
        from playwright.sync_api import sync_playwright
        pw = sync_playwright().start()
        pw_browser = pw.chromium.launch(headless=True)
    except Exception as pw_init_err:
        logger.warning(f"Playwright init failed: {pw_init_err}")

    good_listings = 0

    started = time.time()
    for idx, url in enumerate(links, start=1):
        elapsed_min = (time.time() - started) / 60
        run_min = (time.time() - SCRIPT_START) / 60
        if elapsed_min > DETAIL_BUDGET_MIN or run_min > RUN_BUDGET_MIN - 5:
            # Останалите обяви запазват предишните си данни (история, снимки, дата)
            logger.warning(f"Лимитът за детайлите ({DETAIL_BUDGET_MIN} мин) изтече на {idx - 1}/{total}")
            progress(f"[imot.bg] детайли: лимитът от {DETAIL_BUDGET_MIN} мин изтече на {idx - 1}/{total}")
            break
        if idx % 10 == 1 or idx == total:
            progress(f"[imot.bg] детайли {idx}/{total} · {elapsed_min:.0f} мин")
        logger.info(f"[{idx}/{total}] {url}")
        result[url]["done"] = True

        # ================= PRICE HISTORY =================
        price_hist = ""

        if driver:
            try:
                driver.get(url)

                price_history_elem = wait.until(
                    EC.presence_of_element_located((By.ID, "priceHistory2"))
                )

                try:
                    title_span = price_history_elem.find_element(
                        By.CSS_SELECTOR,
                        'div.title span[onclick*="showpricechange"]',
                    )

                    onclick_attr = title_span.get_attribute("onclick") or ""

                    start = onclick_attr.find("(") + 1
                    end = onclick_attr.rfind(");")

                    params_str = onclick_attr[start:end]
                    params = [p.strip().strip("'") for p in params_str.split(",")]

                    if len(params) >= 5:
                        js_code = (
                            f"showpricechange('{params[0]}','{params[1]}',"
                            f"'{params[2]}','{params[3]}','{params[4]}');"
                        )

                        driver.execute_script(js_code)

                        try:
                            wait.until(
                                EC.presence_of_element_located(
                                    (By.TAG_NAME, "statistiki")
                                )
                            )
                        except Exception as price_hist_err:
                            logger.warning(f"... {price_hist_err}")

                        time.sleep(1)

                except Exception as js_err:
                    logger.debug(f"showpricechange failed: {js_err}")

                page_html = driver.page_source

                # ── Дата на обявата (Коригирана/Публикувана) ──
                site_date, site_date_kind = parse_ad_date_from_html(page_html)
                if site_date:
                    result[url]["site_date"] = site_date
                    result[url]["site_date_kind"] = site_date_kind
                    logger.info(
                        f"  📅 {site_date_kind}: {site_date} ({fmt_age(days_since(site_date))})"
                    )
                else:
                    logger.debug(f"  ⚠ Няма дата на обявата в страницата за {url}")

                # ── Вид строителство ──
                construction = parse_construction_from_html(page_html)
                if construction:
                    result[url]["construction"] = construction
                    logger.info(f"  🧱 Строителство: {construction}")
                else:
                    logger.debug(f"  ⚠ Няма вид строителство в страницата за {url}")

                price_hist = parse_site_price_history_html(page_html)

                if price_hist:
                    logger.info(f"  ✔ История на цената: {price_hist[:150]}...")
                    result[url]["price_history"] = price_hist
                else:
                    logger.warning(f"  ⚠ Няма извлечена история за {url}")
                    result[url]["price_history"] = ""

            except Exception as hist_err:
                first_line = str(hist_err).splitlines()[0].strip() or "Chrome crash (empty message)"
                logger.warning(f"  ⚠ Ценова история неуспешна: {first_line}")
                logger.debug(f"  Full error for {url}:\n{hist_err}")  # пълният stacktrace само при DEBUG
                if "Message:" in str(hist_err) and str(hist_err).strip().startswith("Message:"):
                    logger.warning("  Chrome crash detected – restarting Selenium driver")
                    try:
                        driver.quit()
                    except Exception:
                        pass
                    try:
                        driver = webdriver.Chrome(options=options)
                        driver.set_page_load_timeout(PAGE_LOAD_TIMEOUT_SEC)
                        wait = WebDriverWait(driver, 10)
                        logger.info("  ✔ Selenium driver restarted")
                    except Exception as restart_err:
                        logger.error(f"  Could not restart driver: {restart_err}")
                        driver = None

        # ================= IMAGES (Playwright) =================
        img_paths = ""
        if pw_browser:
            try:
                p_page = pw_browser.new_page()
                p_page.set_extra_http_headers({
                    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
                })
                p_page.goto(url, wait_until="domcontentloaded", timeout=30000)

                # Fallback за датата и строителството, ако Selenium е пропаднал
                if not result[url]["site_date"] or not result[url]["construction"]:
                    pw_html = p_page.content()

                    if not result[url]["site_date"]:
                        site_date, site_date_kind = parse_ad_date_from_html(pw_html)
                        if site_date:
                            result[url]["site_date"] = site_date
                            result[url]["site_date_kind"] = site_date_kind
                            logger.info(
                                f"  📅 {site_date_kind}: {site_date} "
                                f"({fmt_age(days_since(site_date))}) [Playwright]"
                            )

                    if not result[url]["construction"]:
                        construction = parse_construction_from_html(pw_html)
                        if construction:
                            result[url]["construction"] = construction
                            logger.info(f"  🧱 Строителство: {construction} [Playwright]")

                image_urls = extract_images(p_page, url, max_images=2)
                if image_urls:
                    img_paths, new_count = download_images_from_urls(url, image_urls, max_images=2)
                    if img_paths:
                        total_imgs = len(img_paths.split(','))
                        if new_count > 0:
                            logger.info(f"  → {new_count} нови снимки свалени ({total_imgs} общо)")
                        else:
                            logger.debug(f"  → {total_imgs} снимки вече съществуват, пропускам")
                    else:
                        logger.warning(f"  → Не успях да сваля снимките")
                else:
                    logger.warning(f"  → Няма намерени снимки за обявата")

                p_page.close()

            except Exception as pw_err:
                logger.warning(f"Playwright error for {url}: {pw_err}")

        result[url]["images"] = img_paths

        time.sleep(2 + random.uniform(0, 1))

    # Cleanup
    if driver:
        driver.quit()
    if pw_browser:
        pw_browser.close()

    logger.info(f"Finished. Good listings with images: {good_listings}/{total}")
    return result


# ================= HTML GENERATOR =================

def _fmt_price(x):
    return f"{int(round(x)):,} €".replace(",", "\u202f") if pd.notna(x) and x else "—"


def _fmt_size(x):
    return f"{int(x)} m²" if pd.notna(x) and x else "—"


def _fmt_floor(x):
    try:
        return str(int(float(x))) if pd.notna(x) and x != "" else "—"
    except (ValueError, TypeError):
        return "—"


def _fmt_pm2(x):
    return f"{int(round(x))} €/m²" if pd.notna(x) and x else "—"


def _link_cell(href):
    if not href or pd.isna(href):
        return "—"
    return f'<a href="{href}" target="_blank" rel="noopener">🔗 Виж</a>'


def _img_cell(paths_str):
    """Показва до 2 thumbnail-а от запазените снимки."""
    if not paths_str or pd.isna(paths_str) or str(paths_str).strip() == "":
        return "—"
    html_parts = []
    for img_path in str(paths_str).split(",")[:2]:
        img_path = img_path.strip()
        if img_path:
            # снимките на агенциите са директни линкове към техните сайтове
            html_parts.append(
                f'<img src="{img_path}" loading="lazy" referrerpolicy="no-referrer" '
                f'style="width:72px;height:54px;object-fit:cover;'
                f'border-radius:4px;margin-right:4px;cursor:pointer" '
                f'onclick="window.open(this.src)" '
                f'onerror="this.style.display=\'none\'">'
            )
    return "".join(html_parts) if html_parts else "—"


def _attr(value):
    """Екранира стойност за HTML атрибут (data-loc, data-constr…)."""
    return (str(value or "")
            .replace("&", "&amp;").replace('"', "&quot;")
            .replace("<", "&lt;").replace(">", "&gt;"))


def _age_of(row):
    """Възраст в дни — от готовата колона, иначе пресметната от 'Добавена'."""
    days = row.get(COL_AGE_DAYS)
    try:
        if pd.notna(days) and days != "":
            return int(days)
    except (TypeError, ValueError):
        pass
    return days_since(row.get(COL_FIRST_SEEN, ""))


def _text(value):
    """Стойност → чист низ ('' за NaN/None)."""
    s = str(value if value is not None else "").strip()
    return "" if s.lower() in ("nan", "none", "nat", "<na>") else s


def _added_cell(row):
    """Клетка 'Добавена': дата от сайта + на колко дни е обявата."""
    date_txt = _text(row.get(COL_FIRST_SEEN, ""))
    if not date_txt:
        return "—"
    source = _text(row.get(COL_SOURCE, "")) or IMOT_SOURCE
    kind = _text(row.get(COL_SITE_DATE_KIND, ""))
    site_date = _text(row.get(COL_SITE_DATE, ""))
    created = _text(row.get(COL_AD_CREATED, ""))
    if created and source == IMOT_SOURCE:
        edited = f"; {kind.lower()} на {site_date}" if kind and site_date and site_date != created else ""
        title = f' title="Публикувана на {created} — по номера на обявата в imot.bg{edited}"'
    elif kind and site_date:
        title = f' title="{kind} на {site_date} — по данни от {source}"'
    else:
        title = f' title="Дата на първо засичане от скрапера ({source} не даде дата)"'
    return (f'<span{title}>{date_txt}'
            f'<br><small class="age">{fmt_age(_age_of(row))}</small></span>')


def _sort_num(value):
    """Число за data-sort ('' ако няма) — за коректно сортиране по колоните."""
    try:
        f = float(value)
        return "" if pd.isna(f) else f"{f:g}"
    except (TypeError, ValueError):
        return ""


def _fmt_year(value):
    """1984.0 → '1984'; '1984-1990' остава както е."""
    s = _text(value)
    return s[:-2] if s.endswith(".0") else (s or "—")


def _build_rows(df, cols):
    rows_html = []
    for _, row in df.iterrows():
        loc_val = _text(row.get(COL_LOCATION, ""))
        price_val = row.get(COL_PRICE, "")
        floor_val = row.get(COL_FLOOR, "")
        try:
            price_num = int(round(float(price_val))) if pd.notna(price_val) and price_val != "" else ""
        except:
            price_num = ""
        try:
            floor_num = int(float(floor_val)) if pd.notna(floor_val) and floor_val != "" else ""
        except:
            floor_num = ""
        constr_val = _text(row.get(COL_CONSTRUCTION, ""))
        src_key = _text(row.get(COL_SOURCE_KEY, "")) or IMOT_KEY
        dup_tags = [tag for tag, on in (
            ("repost", bool(row.get(duplicates.COL_DUP_REPOSTED, False) == True)),
            ("also", bool(_text(row.get(duplicates.COL_DUP_ALSO, "")))),
            ("down", bool(row.get(duplicates.COL_DUP_PREV_LOWER, False) == True)),
            ("prev", bool(_text(row.get(duplicates.COL_DUP_PREV, "")))),
            ("still", bool(_text(row.get(duplicates.COL_DUP_STILL, "")))),
        ) if on]
        tr_attrs = (f'data-dup="{" ".join(dup_tags)}" '
                    f'data-src="{_attr(src_key)}" '
                    f'data-loc="{_attr(loc_val)}" data-price="{price_num}" '
                    f'data-floor="{floor_num}" data-constr="{_attr(constr_val)}"')

        cells = []
        for col_key in cols:
            val = row.get(col_key, "")

            if col_key == COL_LINK:
                cells.append(f'<td class="nowrap">{_link_cell(val)}</td>')

            elif col_key == COL_LOCATION:
                # В) бележки от сравнението на снимките: качена наново / също в друга обява
                badges = []
                if bool(row.get(duplicates.COL_DUP_REPOSTED, False) == True):
                    badges.append('<span class="dup dup-repost" title="Апартаментът е бил свален '
                                  'и качен наново като нова обява">⟳ качена наново</span>')
                for dup_col in (duplicates.COL_DUP_ALSO, duplicates.COL_DUP_STILL):
                    if _text(row.get(dup_col, "")):
                        badges.append(_text(row.get(dup_col, "")))
                extra = f'<div class="dup-badges">{"".join(badges)}</div>' if badges else ""
                cells.append(f'<td data-sort="{_attr(loc_val)}">{loc_val or "—"}{extra}</td>')

            elif col_key == COL_SOURCE:
                name = _text(val) or IMOT_SOURCE
                cells.append(f'<td class="col-src"><span class="src src-{_attr(src_key)}">{name}</span></td>')

            elif col_key == COL_PRICE:
                cells.append(f'<td class="nowrap" data-sort="{_sort_num(val)}">{_fmt_price(val)}</td>')

            elif col_key == COL_SIZE:
                cells.append(f'<td class="nowrap" data-sort="{_sort_num(val)}">{_fmt_size(val)}</td>')

            elif col_key == COL_PRICE_PER_SQM:
                cells.append(f'<td class="nowrap" data-sort="{_sort_num(val)}">{_fmt_pm2(val)}</td>')

            elif col_key in (COL_FLOOR, COL_TOTAL_FLOORS):
                cells.append(f'<td data-sort="{_sort_num(val)}">{_fmt_floor(val)}</td>')

            elif col_key == COL_YEAR:
                m_year = re.search(r'\d{4}', _text(val))
                cells.append(f'<td class="nowrap" data-sort="{m_year.group() if m_year else ""}">{_fmt_year(val)}</td>')

            elif col_key == COL_SCRAPED_DATE:
                d = _text(val)[:10]
                cells.append(f'<td class="nowrap" data-sort="{d}">{d or "—"}</td>')

            elif col_key == COL_IMAGES:
                cells.append(f"<td>{_img_cell(val)}</td>")

            elif col_key == COL_CONSTRUCTION:
                text = str(val).strip() if pd.notna(val) else ""
                if text and text.lower() not in ("nan", "none"):
                    cells.append(f'<td><span class="constr">{text}</span></td>')
                else:
                    cells.append('<td>—</td>')

            elif col_key == COL_FIRST_SEEN:
                d = _text(row.get(COL_FIRST_SEEN, ""))[:10]
                cells.append(f'<td class="nowrap" data-sort="{d}">{_added_cell(row)}</td>')

            elif col_key == COL_AGE_DAYS:
                cells.append(f'<td class="age">{fmt_age(_age_of(row))}</td>')

            elif col_key == COL_FLOOR_VIEW:
                floor_txt = _fmt_floor(row.get(COL_FLOOR, ""))
                total_txt = _fmt_floor(row.get(COL_TOTAL_FLOORS, ""))
                if floor_txt == "0":
                    floor_txt = "партер"
                text = f"{floor_txt} / {total_txt}" if total_txt != "—" else floor_txt
                # сортира се по етажа; филтърът ползва data-floor на реда
                cells.append(f'<td class="nowrap" data-sort="{_sort_num(row.get(COL_FLOOR, ""))}">{text}</td>')

            elif col_key == COL_HISTORY_VIEW:
                text, from_site, last_change = merged_history(row)
                # В) цената в предишната (свалена) обява за същия апартамент
                prev = _text(row.get(duplicates.COL_DUP_PREV, ""))
                last_change = max(last_change, _text(row.get(duplicates.COL_DUP_CHANGE_DATE, "")))
                if text:
                    cls = "history site-history" if from_site else "history"
                    src = "по данни от imot.bg" if from_site else "засечена от скрапера"
                    cells.append(f'<td class="col-hist" data-sort="{last_change}">{prev}<div class="{cls}" '
                                 f'title="История на цената — {src}">{text}</div></td>')
                elif prev:
                    cells.append(f'<td class="col-hist" data-sort="{last_change}">{prev}</td>')
                else:
                    cells.append('<td class="col-hist" data-sort="">—</td>')

            elif col_key == COL_SITE_PRICE_HISTORY:
                text = str(val).strip() if pd.notna(val) else ""
                if text and text != "—":
                    cells.append(f'<td><div class="history site-history">{text}</div></td>')
                else:
                    cells.append('<td>—</td>')

            elif col_key == COL_PRICE_HISTORY:
                text = str(val).strip() if pd.notna(val) else ""
                if text and text != "—":
                    cells.append(f'<td><span class="history">{text}</span></td>')
                else:
                    cells.append('<td>—</td>')

            else:
                cells.append(f"<td>{val if pd.notna(val) and val != '' else '—'}</td>")

        rows_html.append(f"<tr {tr_attrs}>" + "".join(cells) + "</tr>")
    return "\n".join(rows_html)


def _table(df, cols, headers, css_id="", extra_class=""):
    if df.empty:
        return '<p class="empty-note">Няма данни.</p>'
    head_class = {COL_SOURCE: "col-src", COL_HISTORY_VIEW: "col-hist"}
    thead = "<tr>" + "".join(
        f'<th class="{head_class[col]}">{h}</th>' if col in head_class else f"<th>{h}</th>"
        for col, h in zip(cols, headers)
    ) + "</tr>"
    tbody = _build_rows(df, cols)
    id_attr = f' id="{css_id}"' if css_id else ""
    cls = f'data-table {extra_class}'.strip()
    return f'<table{id_attr} class="{cls}"><thead>{thead}</thead><tbody>{tbody}</tbody></table>'


def _combine_sites(df_imot, agency_results):
    """imot.bg + агенциите в една таблица; колоната 'Сайт' казва откъде е обявата."""
    frames = []
    if not df_imot.empty:
        frames.append(df_imot.assign(**{COL_SOURCE: IMOT_SOURCE, COL_SOURCE_KEY: IMOT_KEY}))
    frames += [res["df"] for res in agency_results or [] if not res["df"].empty]
    if not frames:
        return pd.DataFrame()
    df = pd.concat(frames, ignore_index=True, sort=False)
    for flag in (COL_SOLD, COL_BULK_IMPORT):
        df[flag] = df[flag].fillna(False).astype(bool) if flag in df.columns else False
    # Колони, които някой сайт няма (напр. свалената от imot.bg ценова история)
    for col in (COL_LOCATION, COL_CONSTRUCTION, COL_FIRST_SEEN, COL_SCRAPED_DATE, COL_SITE_DATE,
                COL_PRICE_HISTORY, COL_SITE_PRICE_HISTORY, COL_LAST_PRICE_CHANGE_DATE):
        df[col] = df[col].fillna("").astype(str) if col in df.columns else ""

    # Б) "Добавена" = истинската дата на публикуване: при imot.bg първите 10 цифри от
    # номера на обявата са моментът на създаване; при агенциите — датата в обявата
    is_imot = df[COL_SOURCE_KEY] == IMOT_KEY
    df[COL_AD_CREATED] = df[COL_LINK].map(duplicates.imot_created_date).where(is_imot, df[COL_SITE_DATE])
    df.loc[is_imot & (df[COL_AD_CREATED] != ""), COL_FIRST_SEEN] = df[COL_AD_CREATED]
    # Първо зареждане на сайт без дата в обявата → не е "добавена днес": празно и най-отдолу
    df.loc[df[COL_BULK_IMPORT] & (df[COL_AD_CREATED].fillna("") == ""), COL_FIRST_SEEN] = ""
    df[COL_AGE_DAYS] = pd.array([days_since(v) for v in df[COL_FIRST_SEEN]], dtype="Int64")

    # В) един апартамент в няколко обяви (по снимките): качена наново / също в друга обява
    return duplicates.annotate(df, COL_AD_CREATED)


# Визия на dashboard-а: само CSS слой върху стила в generate_html. Не сменя HTML-а и JS-а,
# затова табовете, филтрите, търсенето и сортирането работят както преди. На телефон
# редовете стават карти (без плъзгане настрани), а акцентът поема цвета на избрания сайт.
LOOK_V2_CSS = """<link href="https://fonts.googleapis.com/css2?family=Onest:wght@400;500;600;700&display=swap" rel="stylesheet">
<style id="look-v2">
  /* ── Визия v2: само CSS. HTML и JS не са пипани → табове, филтри, сортиране работят както преди ── */
  :root {
    --bg:      #12151f;   /* нощно небе над Младост */
    --surface: #1a1f2d;
    --raised:  #232a3b;
    --border:  #2d3447;
    --text:    #ece8e0;   /* топло бяло, не синкаво */
    --muted:   #9ba1b6;
    --lamp:    #f2b45a;   /* улична лампа: акцент за „Всички“ */
    --accent:  var(--lamp);
    --green:   #5fd39a;
    --orange:  #f2b45a;
    --red:     #ff7d7d;
    --sans:    'Onest', system-ui, sans-serif;
    --mono:    'Onest', system-ui, sans-serif;
  }
  /* Целият интерфейс поема цвета на избрания сайт */
  body:has(.site-btn-imot.active)     { --accent: #6aa8ff; }
  body:has(.site-btn-era.active)      { --accent: #fb7185; }
  body:has(.site-btn-home2u.active)   { --accent: #5fd39a; }
  body:has(.site-btn-yavlena.active)  { --accent: #f2b45a; }
  body:has(.site-btn-homes.active)    { --accent: #b49bff; }
  body:has(.site-btn-imotinet.active) { --accent: #4fd8ee; }
  body:has(.site-btn-irida.active)    { --accent: #f58cc4; }

  body { font-family: var(--sans); font-variant-numeric: tabular-nums; background: var(--bg); color: var(--text); }
  :focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }

  /* ── Заглавие ── */
  header { padding: 26px 32px 18px; border-bottom: none; }
  header h1 { font-size: 26px; font-weight: 700; letter-spacing: -.02em; }
  header h1 span { color: var(--text); font-weight: 500; opacity: .75; }
  .updated { font-family: var(--sans); font-size: 13px; }

  /* ── Числата горе: компактни, с цветна черта отдолу вместо цветни цифри ── */
  .stats { gap: 12px; background: transparent; border: none; padding: 0 32px 20px; }
  .stat { background: var(--surface); border-radius: 12px; text-align: left; padding: 14px 18px;
          border-bottom: 3px solid var(--border); }
  .stat:nth-child(2) { border-bottom-color: var(--green); }
  .stat:nth-child(3) { border-bottom-color: var(--orange); }
  .stat:nth-child(4) { border-bottom-color: var(--red); }
  .stat-num, .stat-num.green, .stat-num.orange, .stat-num.red { color: var(--text); font-family: var(--sans); font-size: 30px; font-weight: 700; }
  .stat-label { text-transform: none; letter-spacing: 0; font-size: 13px; margin-top: 6px; }

  /* ── Сайтове ── */
  nav.site-nav { background: transparent; border: none; padding: 0 32px 14px; }
  .site-nav-label { text-transform: none; letter-spacing: 0; font-size: 13px; font-weight: 500; }
  nav.site-nav a.site-btn { background: var(--surface); border-color: transparent; border-radius: 99px; padding: 7px 16px; font-weight: 600; }
  nav.site-nav a.site-btn-all { --site: var(--lamp); }
  nav.site-nav a.site-btn-imot { --site: #6aa8ff; }
  nav.site-nav a.site-btn.active { box-shadow: none; background: color-mix(in srgb, var(--site) 18%, var(--surface)); }
  nav .badge { font-family: var(--sans); background: rgba(255,255,255,.07); }

  /* ── Табове „Всички активни / Нови / Промени / Продадени“: сегментиран бутон ── */
  nav.view-nav { margin: 0 32px; padding: 4px; gap: 4px; border: none; background: var(--surface);
                 border-radius: 12px; width: fit-content; max-width: calc(100% - 64px); }
  nav.view-nav a { border: none; border-radius: 9px; padding: 9px 18px; font-size: 14px; color: var(--muted); }
  nav.view-nav a:hover { color: var(--text); background: var(--raised); }
  nav.view-nav a.active { color: var(--bg); background: var(--accent); }
  nav.view-nav a.active .badge { color: var(--bg); background: rgba(0,0,0,.14); }

  .site-info { border: none; padding: 12px 32px 0; font-size: 13px; }

  /* ── Филтри ── */
  .filter-bar { margin: 14px 32px 0; border: none; border-radius: 12px; padding: 12px 16px; gap: 12px 18px; }
  .filter-label { text-transform: none; letter-spacing: 0; font-size: 13px; font-weight: 500; }
  .filter-bar select, .filter-bar input[type=number], .ms summary, .search-wrap input {
    background: var(--bg); border-color: var(--border); border-radius: 8px; font-family: var(--sans); font-size: 14px; }
  .ms-panel { background: var(--raised); border-radius: 10px; }
  .ms-panel label:hover { background: var(--surface); }
  .filter-reset { border-radius: 8px; font-family: var(--sans); }
  .filter-active-count { font-family: var(--sans); font-size: 13px; font-weight: 600; }

  /* ── Секции ── */
  main { padding: 0 32px 48px; }
  section { padding-top: 28px; }
  section h2 { font-size: 20px; font-weight: 700; letter-spacing: -.01em; }
  section h2 .badge { font-family: var(--sans); font-size: 13px; background: var(--surface); }
  .section-desc { font-size: 13px; max-width: 72ch; }

  /* ── Таблица (компютър) ── */
  .table-wrap { border: none; border-radius: 12px; background: var(--surface); }
  table.data-table { font-size: 14px; }
  table.data-table th { background: var(--surface); text-transform: none; letter-spacing: 0; font-size: 13px; font-weight: 500; padding: 12px 14px; }
  table.data-table th.sorted-asc, table.data-table th.sorted-desc { color: var(--accent); }
  table.data-table td { border-bottom-color: var(--border); padding: 12px 14px; }
  table.data-table tr:hover td { background: var(--raised); }
  /* цветна черта отляво = от кой сайт е обявата */
  table.data-table tbody tr td:first-child { box-shadow: inset 4px 0 0 var(--row-site, #6aa8ff); }
  tr[data-src="era"]     { --row-site: #fb7185; }
  tr[data-src="home2u"]  { --row-site: #5fd39a; }
  tr[data-src="yavlena"] { --row-site: #f2b45a; }
  tr[data-src="homes"]   { --row-site: #b49bff; }
  tr[data-src="imotinet"]{ --row-site: #4fd8ee; }
  tr[data-src="irida"]   { --row-site: #f58cc4; }
  /* цената е най-важното в реда */
  table.data-table td:nth-child(4) { font-size: 16px; font-weight: 700; color: var(--text); }
  table.data-table td:nth-child(3) { font-weight: 600; white-space: nowrap; }
  /* снимките: по-големи, една до друга */
  table.data-table td:first-child { white-space: nowrap; }
  table.data-table td img { width: 96px !important; height: 72px !important; border-radius: 8px !important; border: none; }
  .history { font-family: var(--sans); font-size: 12px; color: #b9bdd0; line-height: 1.5; }
  .site-history { color: #8fd0f5; }
  .constr { background: rgba(255,255,255,.07); color: var(--text); font-size: 12px; }
  .src { font-size: 12px; }
  table.data-table a { color: var(--accent); }
  footer { border: none; }

  /* ── Телефон: всеки ред става карта; нищо не се плъзга настрани ── */
  @media (max-width: 640px) {
    header { padding: 18px 16px 12px; }
    header h1 { font-size: 21px; }
    .stats { padding: 0 16px 14px; gap: 8px; }
    .stat { padding: 10px 12px; flex: 1 1 calc(50% - 8px); }
    .stat-num, .stat-num.green, .stat-num.orange, .stat-num.red { font-size: 22px; }
    nav.site-nav { padding: 0 16px 10px; }
    /* четирите таба се побират на един ред, без плъзгане настрани */
    nav.view-nav { margin: 0 16px; max-width: none; width: auto; display: grid; grid-template-columns: repeat(4, 1fr); overflow: visible; }
    nav.view-nav a { padding: 7px 2px; font-size: 12px; text-align: center; white-space: normal; line-height: 1.3; }
    nav.view-nav a .badge { display: block; width: fit-content; margin: 3px auto 0; }
    .site-info { padding: 10px 16px 0; }
    .filter-bar { margin: 12px 16px 0; }
    main { padding: 0 16px 32px; }

    .table-wrap { overflow: visible; background: transparent; }
    table.data-table, table.data-table tbody { display: block; }
    /* заглавията стават бутони за сортиране */
    table.data-table thead { display: block; position: static; margin-bottom: 10px; }
    table.data-table thead tr { display: flex; flex-wrap: wrap; gap: 6px; }
    table.data-table thead tr::before { content: 'Подреди по:'; color: var(--muted); font-size: 13px; align-self: center; margin-right: 2px; }
    table.data-table th { background: var(--surface); border: none; border-radius: 99px; padding: 5px 12px; font-size: 12px; }
    table.data-table th:first-child, table.data-table th:last-child { display: none; }
    main.one-site table.data-table th.col-src { display: none; }

    table.data-table tbody tr { display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px 10px;
      background: var(--surface); border-radius: 14px; padding: 12px; margin-bottom: 12px;
      border-left: 4px solid var(--row-site, #6aa8ff); }
    table.data-table tbody tr:hover td { background: transparent; }
    table.data-table td { display: block; padding: 0; border: none; max-width: none; text-align: left; box-shadow: none !important; }
    table.data-table td:first-child { grid-column: 1 / -1; display: flex; gap: 6px; overflow: hidden; }
    table.data-table td img { flex: 1 1 0; min-width: 0; width: 100% !important; height: 120px !important; margin: 0 !important; }
    table.data-table td:nth-child(2) { grid-column: 3; grid-row: 2; text-align: right; }
    table.data-table td:nth-child(3) { grid-column: 1 / 3; grid-row: 2; font-size: 16px; }
    table.data-table td:nth-child(4) { grid-column: 1 / -1; font-size: 22px; }
    main.one-site table.data-table td:nth-child(3) { grid-column: 1 / -1; }
    .dup-badges { align-items: flex-start; }
    /* малки надписи над стойностите */
    table.data-table td:nth-child(n+5)::before { display: block; font-size: 11px; color: var(--muted); font-weight: 500; }
    #all-table td:nth-child(5)::before, #recent-table td:nth-child(5)::before, #changed-table td:nth-child(5)::before, #sold-table td:nth-child(5)::before { content: 'Площ'; }
    #all-table td:nth-child(6)::before, #recent-table td:nth-child(6)::before, #changed-table td:nth-child(6)::before, #sold-table td:nth-child(6)::before { content: '€/m²'; }
    #all-table td:nth-child(7)::before, #recent-table td:nth-child(7)::before, #changed-table td:nth-child(7)::before { content: 'Етаж'; }
    #all-table td:nth-child(8)::before, #recent-table td:nth-child(8)::before, #changed-table td:nth-child(8)::before { content: 'Година'; }
    #all-table td:nth-child(9)::before, #recent-table td:nth-child(9)::before, #changed-table td:nth-child(9)::before, #sold-table td:nth-child(7)::before { content: 'Строителство'; }
    #all-table td:nth-child(10)::before, #recent-table td:nth-child(10)::before, #changed-table td:nth-child(10)::before { content: 'Добавена'; }
    #sold-table td:nth-child(8)::before { content: 'Последно виждана'; }
    table.data-table td.col-hist { grid-column: 1 / -1; }
    table.data-table td.col-hist::before { content: 'История на цената'; }
    table.data-table td:last-child { grid-column: 1 / -1; }
    table.data-table td:last-child::before { content: none !important; }
    table.data-table td:last-child a { display: block; text-align: center; padding: 9px; border-radius: 10px; background: var(--raised); }
    table.data-table td:nth-child(10) br { display: none; }
    table.data-table td:nth-child(10) .age { margin-left: 4px; }
  }
  @media (prefers-reduced-motion: reduce) { * { transition: none !important; } }
</style>
"""


def generate_html(df_input: pd.DataFrame, now_str: str, agency_results=None):
    # Всички сайтове в едни и същи таблици; табовете по сайт филтрират редовете
    df_input = _combine_sites(df_input, agency_results)

    # ── Derive sections ───────────────────────────────────────────────────────
    df_active = df_input[~df_input[COL_SOLD].fillna(False)].copy() if not df_input.empty else pd.DataFrame()
    df_new_all = df_active.copy()

    if not df_active.empty and COL_PRICE_HISTORY in df_active.columns:
									  
        cutoff_30 = (datetime.now() - timedelta(days=30)).strftime("%Y-%m-%d")

        def _in_last_30(row):
            # Качена наново с друга цена (по снимките) — също е промяна в цената
            repost_chg = str(row.get(duplicates.COL_DUP_CHANGE_DATE, "") or "").strip()
            if repost_chg and repost_chg >= cutoff_30:
                return True
            last_chg = str(row.get(COL_LAST_PRICE_CHANGE_DATE, "") or "").strip()
            price_hist = str(row.get(COL_PRICE_HISTORY, "") or "")
            site_hist = str(row.get(COL_SITE_PRICE_HISTORY, "") or "")
            # Реална промяна = наличие на " → " в някоя от историите
            # (имот с единична начална цена няма → и не трябва да е в Промени)
            has_actual_change = (" → " in price_hist) or (" → " in site_hist)
            if not has_actual_change:
                return False
            if last_chg and last_chg >= cutoff_30:
                return True
            return has_price_change_in_period(price_hist, site_hist, days=30)

        mask_changed = df_active.apply(_in_last_30, axis=1)
        df_changed_all = df_active[mask_changed].copy()

        def _last_chg_sort(row):
            d = str(row.get(COL_LAST_PRICE_CHANGE_DATE, "") or "").strip() or extract_last_price_change_date(
                row.get(COL_PRICE_HISTORY, ""),
                row.get(COL_SITE_PRICE_HISTORY, ""),
            )
            return max(d, str(row.get(duplicates.COL_DUP_CHANGE_DATE, "") or ""))
        if not df_changed_all.empty:
            df_changed_all["_sort_date"] = df_changed_all.apply(_last_chg_sort, axis=1)
            df_changed_all = df_changed_all.sort_values("_sort_date", ascending=False).drop(columns=["_sort_date"])
    else:
        df_changed_all = pd.DataFrame()

    df_sold = df_input[df_input[COL_SOLD].fillna(False)].copy() if not df_input.empty else pd.DataFrame()
    if not df_sold.empty:
        df_sold = df_sold.sort_values(COL_SCRAPED_DATE, ascending=False)

    # ── Нови — добавени за първи път през последните RECENT_DAYS дни, БЕЗ bulk import ──
    cutoff_date = (datetime.now() - timedelta(days=RECENT_DAYS)).strftime("%Y-%m-%d")
    if not df_active.empty and COL_FIRST_SEEN in df_active.columns:
        mask_recent = df_active[COL_FIRST_SEEN].fillna("") >= cutoff_date
        # Изключваме имоти добавени при bulk run (скраперът ги е видял за пръв път
        # в рун, където са добавени >5 наведнъж — т.е. не са реално нови обяви)
        if COL_BULK_IMPORT in df_active.columns:
            is_bulk = df_active[COL_BULK_IMPORT].fillna(False).astype(bool)
        else:
            is_bulk = pd.Series(False, index=df_active.index)
        # …но когато имаме реална дата от imot.bg, тя е меродавна и bulk флагът не важи
        if COL_SITE_DATE in df_active.columns:
            has_site_date = (
                df_active[COL_SITE_DATE].fillna("").astype(str).str.strip() != ""
            )
        else:
            has_site_date = pd.Series(False, index=df_active.index)
        if COL_AD_CREATED in df_active.columns:
            has_site_date = has_site_date | (df_active[COL_AD_CREATED].fillna("").astype(str) != "")
        mask_not_bulk = (~is_bulk) | has_site_date
        df_recent = df_active[mask_recent & mask_not_bulk].copy()
        df_recent = df_recent.sort_values(COL_FIRST_SEEN, ascending=False)
    else:
        df_recent = pd.DataFrame()

    n_total = len(df_active)
    n_recent = len(df_recent)
    n_changed = len(df_changed_all)
    n_sold = len(df_sold)

    # ── Сортиране: Младост 2 първо; и двете групи — по "Добавена" (първо най-новите) ──
    if not df_active.empty:
        df_active = df_active.sort_values([COL_FIRST_SEEN, COL_SCRAPED_DATE], ascending=False)
        is_m2 = df_active[COL_LOCATION].str.contains(r"Младост\s*2\b", case=False, regex=True)
        df_active = pd.concat([df_active[is_m2], df_active[~is_m2]], ignore_index=True)
    if not df_new_all.empty:
        df_new_all = df_new_all.sort_values(
            COL_FIRST_SEEN if COL_FIRST_SEEN in df_new_all.columns else COL_SCRAPED_DATE,
            ascending=False)
    # df_changed_all е вече сортиран по _sort_date по-горе — не презаписваме!
																					  

    # ── Build tables ─────────────────────────────────────────────────────
    recent_table = _table(
        df_recent,
        [COL_IMAGES, COL_SOURCE, COL_LOCATION, COL_PRICE, COL_SIZE, COL_PRICE_PER_SQM,
         COL_FLOOR_VIEW, COL_YEAR, COL_CONSTRUCTION, COL_FIRST_SEEN,
         COL_HISTORY_VIEW, COL_LINK],
        ["Снимки", "Сайт", "Локация", "Цена", "Площ", "€/m²", "Етаж", "Год.",
         "Строителство", "Добавена", "История на цената", ""],
        css_id="recent-table",
    )

    changed_table = _table(
        df_changed_all,
        [COL_IMAGES, COL_SOURCE, COL_LOCATION, COL_PRICE, COL_SIZE, COL_PRICE_PER_SQM,
         COL_FLOOR_VIEW, COL_YEAR, COL_CONSTRUCTION, COL_FIRST_SEEN,
         COL_HISTORY_VIEW, COL_LINK],
        ["Снимки", "Сайт", "Локация", "Цена", "Площ", "€/m²", "Етаж", "Год.",
         "Строителство", "Добавена", "История на цената", ""],
        css_id="changed-table",
    )

    all_table = _table(
        df_active,
        [COL_IMAGES, COL_SOURCE, COL_LOCATION, COL_PRICE, COL_SIZE, COL_PRICE_PER_SQM,
         COL_FLOOR_VIEW, COL_YEAR, COL_CONSTRUCTION, COL_FIRST_SEEN,
         COL_HISTORY_VIEW, COL_LINK],
        ["Снимки", "Сайт", "Локация", "Цена", "Площ", "€/m²", "Етаж", "Год.",
         "Строителство", "Добавена", "История на цената", ""],
        css_id="all-table",
    )

    sold_table = _table(
        df_sold,
        [COL_IMAGES, COL_SOURCE, COL_LOCATION, COL_PRICE, COL_SIZE, COL_PRICE_PER_SQM,
         COL_CONSTRUCTION, COL_SCRAPED_DATE, COL_HISTORY_VIEW, COL_LINK],
        ["Снимки", "Сайт", "Локация", "Последна цена", "Площ", "€/m²", "Строителство",
         "Последно виждана", "История на цената", ""],
        css_id="sold-table",
        extra_class="sold-table",
    )

    # ── Уникални локации за dropdown ─────────────────────────────────────────
    import json as _json
    all_locs = sorted(
        {str(v).strip() for v in df_input[COL_LOCATION].dropna() if str(v).strip()},
        key=lambda x: x.lower()
    )
    locations_json = _json.dumps(all_locs, ensure_ascii=False)

    # ── Уникални видове строителство за dropdown ─────────────────────────────
    if COL_CONSTRUCTION in df_input.columns:
        constr_vals = {
            str(v).strip() for v in df_input[COL_CONSTRUCTION].dropna()
            if str(v).strip() and str(v).strip().lower() not in ("nan", "none")
        }
        # Има ли изобщо обяви без посочен вид → добавяме опция за тях
        has_unknown = bool(
            (df_input[COL_CONSTRUCTION].fillna("").astype(str).str.strip() == "").any()
        )
    else:
        constr_vals, has_unknown = set(), False
    all_constr = sorted(constr_vals, key=lambda x: x.lower())
    constructions_json = _json.dumps(all_constr, ensure_ascii=False)
    has_unknown_constr_json = _json.dumps(has_unknown)

    # ── Табове по сайт (горният ред) + ред с информация за избрания сайт ──────
    sites = [("all", "Всички"), (IMOT_KEY, IMOT_SOURCE)]
    sites += [(res["key"], res["name"]) for res in agency_results or []]
    active_by_site = df_active[COL_SOURCE_KEY].value_counts().to_dict() if not df_active.empty else {}
    site_nav = '  <span class="site-nav-label">Сайт</span>\n' + "\n".join(
        f'  <a data-site="{key}" class="site-btn site-btn-{key}">{name} '
        f'<span class="badge">{n_total if key == "all" else active_by_site.get(key, 0)}</span></a>'
        for key, name in sites
    )
    site_info = [
        '<div class="site-info" data-site-info="all">Всички сайтове заедно — колоната '
        '„Сайт“ показва откъде е обявата.</div>',
        f'<div class="site-info" data-site-info="{IMOT_KEY}" hidden>Обяви от imot.bg.</div>',
    ]
    for res in agency_results or []:
        if res["error"]:
            status = (f'<span class="site-warn">⚠ Последното теглене е неуспешно '
                      f'({_attr(res["error"])}) — показани са данните от предишния път.</span>')
        else:
            status = f'изтеглени при последното обновяване: {res["fetched"]}'
        site_info.append(
            f'<div class="site-info" data-site-info="{res["key"]}" hidden>'
            f'<a href="{_attr(res["url"])}" target="_blank" rel="noopener">Търсенето в {res["site"]}</a>'
            f' · {status}</div>'
        )
    site_info_html = "\n".join(site_info)

    # ── Full HTML ─────────────────────────────────────────────────────────────
    dashboard_html = f"""<!DOCTYPE html>
<html lang="bg">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Имоти сем. Кирилови</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="icon" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><text y='.9em' font-size='90'>🏠</text></svg>">
<style>
  :root {{
    --bg:        #0f1117;
    --surface:   #1a1d27;
    --border:    #2a2d3a;
    --text:      #e2e4f0;
    --muted:     #7a7d9a;
    --accent:    #4f9cf9;
    --green:     #3ecf8e;
    --orange:    #f59e0b;
    --red:       #f43f5e;
    --mono:      'IBM Plex Mono', monospace;
    --sans:      'IBM Plex Sans', sans-serif;
  }}

  * {{ box-sizing: border-box; margin: 0; padding: 0; }}

  body {{
    font-family: var(--sans);
    background: var(--bg);
    color: var(--text);
    font-size: 14px;
    line-height: 1.6;
  }}

  /* ── Header ── */
  header {{
    padding: 28px 32px 20px;
    border-bottom: 1px solid var(--border);
    display: flex;
    align-items: baseline;
    gap: 24px;
    flex-wrap: wrap;
  }}
  header h1 {{
    font-size: 22px;
    font-weight: 600;
    letter-spacing: -0.5px;
    color: var(--text);
  }}
  header h1 span {{ color: var(--accent); }}
  .updated {{
    font-family: var(--mono);
    font-size: 12px;
    color: var(--muted);
    margin-left: auto;
  }}

  /* ── Stats bar ── */
  .stats {{
    display: flex;
    gap: 1px;
    background: var(--border);
    border-bottom: 1px solid var(--border);
  }}
  .stat {{
    flex: 1;
    padding: 18px 24px;
    background: var(--surface);
    text-align: center;
  }}
  .stat-num {{
    font-family: var(--mono);
    font-size: 28px;
    font-weight: 600;
    line-height: 1;
    color: var(--accent);
  }}
  .stat-num.green  {{ color: var(--green); }}
  .stat-num.orange {{ color: var(--orange); }}
  .stat-num.red    {{ color: var(--red); }}
  .stat-label {{
    font-size: 11px;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    color: var(--muted);
    margin-top: 4px;
  }}

  /* ── Nav tabs ── */
  nav {{
    padding: 0 32px;
    border-bottom: 1px solid var(--border);
    display: flex;
    gap: 0;
    overflow-x: auto;
  }}
  nav a {{
    display: inline-block;
    padding: 14px 20px;
    font-size: 13px;
    font-weight: 600;
    color: var(--muted);
    text-decoration: none;
    border-bottom: 2px solid transparent;
    white-space: nowrap;
    transition: color 0.15s, border-color 0.15s;
  }}
  nav a:hover  {{ color: var(--text); border-color: var(--border); }}
  nav a.active {{ color: var(--accent); border-color: var(--accent); }}
  nav a {{ cursor: pointer; }}
  nav .badge {{
    font-family: var(--mono);
    font-size: 11px;
    padding: 1px 7px;
    margin-left: 4px;
    border-radius: 99px;
    background: var(--border);
    color: var(--muted);
  }}
  nav a.active .badge {{ color: var(--accent); }}

  /* ── Горен ред: сайтове — отделна лента с бутони ── */
  nav.site-nav {{
    background: var(--surface);
    padding: 14px 32px;
    gap: 8px;
    align-items: center;
    flex-wrap: wrap;
    border-bottom: 2px solid var(--border);
  }}
  .site-nav-label {{
    font-size: 11px;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: .08em;
    color: var(--muted);
    margin-right: 6px;
  }}
  nav.site-nav a.site-btn {{
    --site: var(--accent);
    padding: 8px 16px;
    font-size: 14px;
    color: var(--text);
    background: var(--bg);
    border: 1px solid var(--border);
    border-radius: 8px;
    transition: border-color 0.15s, background 0.15s;
  }}
  nav.site-nav a.site-btn-era     {{ --site: #fb7185; }}
  nav.site-nav a.site-btn-home2u  {{ --site: var(--green); }}
  nav.site-nav a.site-btn-yavlena {{ --site: var(--orange); }}
  nav.site-nav a.site-btn-homes     {{ --site: #a78bfa; }}
  nav.site-nav a.site-btn-imotinet  {{ --site: #22d3ee; }}
  nav.site-nav a.site-btn-irida     {{ --site: #f472b6; }}
  nav.site-nav a.site-btn:hover {{ border-color: var(--site); }}
  nav.site-nav a.site-btn.active {{
    color: var(--site);
    border-color: var(--site);
    background: color-mix(in srgb, var(--site) 14%, var(--bg));
    box-shadow: inset 0 0 0 1px var(--site);
  }}
  nav.site-nav a.site-btn.active .badge {{ color: var(--site); }}
  nav.view-nav a {{ padding: 11px 18px; font-size: 12px; }}
  .site-info {{
    padding: 10px 32px;
    font-size: 12px;
    color: var(--muted);
    border-bottom: 1px solid var(--border);
  }}
  .site-info a {{ color: var(--accent); text-decoration: none; }}
  .site-warn {{ color: var(--orange); font-weight: 600; }}

  /* етикет на сайта в таблиците */
  .src {{
    display: inline-block;
    padding: 1px 8px;
    border-radius: 99px;
    font-size: 11px;
    font-weight: 600;
    white-space: nowrap;
    background: rgba(79, 156, 249, .14);
    color: var(--accent);
  }}
  .src-era     {{ background: rgba(244, 63, 94, .14);  color: #fb7185; }}
  .src-home2u  {{ background: rgba(62, 207, 142, .14); color: var(--green); }}
  .src-yavlena {{ background: rgba(245, 158, 11, .14); color: var(--orange); }}
  .src-homes     {{ background: rgba(167, 139, 250, .16); color: #a78bfa; }}
  .src-imotinet  {{ background: rgba(34, 211, 238, .14);  color: #22d3ee; }}
  .src-irida     {{ background: rgba(244, 114, 182, .14); color: #f472b6; }}
  /* когато е избран един сайт, колоната "Сайт" е излишна */
  main.one-site .col-src {{ display: none; }}

  /* ── Filter bar ── */
  .filter-bar {{
    display: flex;
    flex-wrap: wrap;
    align-items: center;
    gap: 10px;
    padding: 14px 32px;
    background: var(--surface);
    border-bottom: 1px solid var(--border);
  }}
  .filter-group {{
    display: flex;
    align-items: center;
    gap: 6px;
  }}
  .filter-label {{
    font-size: 11px;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: .06em;
    color: var(--muted);
    white-space: nowrap;
  }}
  .filter-bar select,
  .filter-bar input[type=number] {{
    padding: 6px 10px;
    background: var(--bg);
    border: 1px solid var(--border);
    border-radius: 6px;
    color: var(--text);
    font-family: var(--sans);
    font-size: 13px;
    outline: none;
    transition: border-color 0.15s;
  }}
  .filter-bar select {{ min-width: 160px; max-width: 220px; cursor: pointer; }}
  .filter-bar input[type=number] {{ width: 88px; -moz-appearance: textfield; }}
  .filter-bar input[type=number]::-webkit-outer-spin-button,
  .filter-bar input[type=number]::-webkit-inner-spin-button {{ -webkit-appearance: none; }}
  .filter-bar select:focus,
  .filter-bar input:focus {{ border-color: var(--accent); }}
  .filter-sep {{ color: var(--border); font-size: 16px; }}
  /* падащо меню с отметки ("Бележки") — изглежда като останалите менюта */
  .ms {{ position: relative; }}
  .ms summary {{
    list-style: none;
    position: relative;
    min-width: 190px;
    max-width: 260px;
    padding: 6px 30px 6px 10px;
    background: var(--bg);
    border: 1px solid var(--border);
    border-radius: 6px;
    color: var(--text);
    font-size: 13px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    cursor: pointer;
  }}
  .ms summary::-webkit-details-marker {{ display: none; }}
  .ms summary::after {{ content: '▾'; position: absolute; right: 10px; color: var(--muted); }}
  .ms[open] summary {{ border-color: var(--accent); }}
  .ms-panel {{
    position: absolute;
    z-index: 20;
    top: calc(100% + 4px);
    left: 0;
    min-width: 290px;
    padding: 6px;
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 8px;
    box-shadow: 0 8px 24px rgba(0, 0, 0, .45);
    display: flex;
    flex-direction: column;
  }}
  .ms-panel label {{
    display: flex;
    align-items: center;
    gap: 8px;
    padding: 6px 8px;
    border-radius: 6px;
    font-size: 13px;
    color: var(--text);
    white-space: nowrap;
    cursor: pointer;
  }}
  .ms-panel label:hover {{ background: var(--bg); }}
  .ms-panel label.ms-zero {{ opacity: .45; }}
  /* надписът ("Район", "Бележки") остава до бутона и при отворено меню */
  .filter-group:has(> .ms) > .filter-label {{ align-self: flex-start; margin-top: 8px; }}
  .ms-options {{ display: flex; flex-direction: column; max-height: 320px; overflow-y: auto; }}
  .ms-mode {{
    margin-top: 4px;
    padding: 6px 8px 2px;
    border-top: 1px solid var(--border);
    font-size: 11px;
    color: var(--muted);
  }}
  .ms-mode label {{ padding: 4px 0; font-size: 12px; color: var(--muted); }}
  @media (max-width: 640px) {{
    .ms-panel {{ position: static; min-width: 0; margin-top: 6px; }}
  }}
  .filter-reset {{
    padding: 6px 14px;
    background: transparent;
    border: 1px solid var(--border);
    border-radius: 6px;
    color: var(--muted);
    font-family: var(--sans);
    font-size: 12px;
    font-weight: 600;
    cursor: pointer;
    transition: all 0.15s;
    margin-left: auto;
  }}
  .filter-reset:hover {{ border-color: var(--red); color: var(--red); }}
  .filter-active-count {{
    font-family: var(--mono);
    font-size: 11px;
    color: var(--accent);
    white-space: nowrap;
    display: none;
  }}
  .filter-active-count.visible {{ display: inline; }}

  @media (max-width: 640px) {{
    .filter-bar {{ padding: 12px 16px; }}
    .filter-bar select {{ min-width: 120px; }}
    .filter-bar input[type=number] {{ width: 70px; }}
    .filter-reset {{ margin-left: 0; }}
  }}

  /* ── Sections ── */
  main {{ padding: 0 32px 48px; }}
  section {{ padding-top: 36px; display: none; }}
  section.active-section {{ display: block; }}
  section h2 {{
    font-size: 15px;
    font-weight: 600;
    color: var(--text);
    margin-bottom: 4px;
    display: flex;
    align-items: center;
    gap: 10px;
  }}
  section h2 .badge {{
    font-family: var(--mono);
    font-size: 11px;
    padding: 1px 8px;
    border-radius: 99px;
    background: var(--border);
    color: var(--muted);
  }}
  .section-desc {{
    font-size: 12px;
    color: var(--muted);
    margin-bottom: 16px;
  }}

  /* ── Search bar ── */
  .search-wrap {{
    margin-bottom: 12px;
  }}
  .search-wrap input {{
    width: 320px;
    max-width: 100%;
    padding: 8px 14px;
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 6px;
    color: var(--text);
    font-family: var(--sans);
    font-size: 13px;
    outline: none;
    transition: border-color 0.15s;
  }}
  .search-wrap input:focus {{ border-color: var(--accent); }}
  .search-wrap input::placeholder {{ color: var(--muted); }}

  /* ── Tables ── */
  .table-wrap {{
    overflow-x: auto;
    border: 1px solid var(--border);
    border-radius: 8px;
  }}
  table.data-table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 13px;
  }}
  table.data-table thead {{
    position: sticky;
    top: 0;
    z-index: 1;
  }}
  table.data-table th {{
    background: var(--surface);
    color: var(--muted);
    font-weight: 600;
    font-size: 11px;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    padding: 10px 14px;
    border-bottom: 1px solid var(--border);
    white-space: nowrap;
    cursor: pointer;
    user-select: none;
    text-align: center;
  }}
  table.data-table th:hover {{ color: var(--text); }}
  table.data-table th.sorted-asc::after  {{ content: ' ↑'; }}
  table.data-table th.sorted-desc::after {{ content: ' ↓'; }}

  table.data-table td {{
    padding: 10px 14px;
    border-bottom: 1px solid var(--border);
    vertical-align: middle;
    max-width: 280px;
    word-break: break-word;
    text-align: center;  /* стойностите — точно под заглавията */
  }}
  table.data-table td.nowrap {{ white-space: nowrap; }}
  /* историята е многоредов текст — чете се по-лесно подравнена вляво */
  table.data-table th.col-hist,
  table.data-table td.col-hist {{ text-align: left; }}
  table.data-table tr:last-child td {{ border-bottom: none; }}
  table.data-table tr:hover td {{ background: #1e2130; }}

  table.data-table td.old-price {{
    color: var(--muted);
    text-decoration: line-through;
  }}

  table.sold-table td {{ color: var(--muted); }}
  table.sold-table td a {{ color: var(--muted); }}
  table.sold-table img {{ opacity: 0.5; }}

  table.data-table a {{
    color: var(--accent);
    text-decoration: none;
    font-weight: 600;
  }}
  table.data-table a:hover {{ text-decoration: underline; }}

  /* price history cell — smaller mono */
  table.data-table td:has(.history) {{ font-size: 11px; }}
.history {{
    font-family: var(--mono);
    font-size: 11px;
    line-height: 1.35;
    color: #a0a3c0;
  }}
  .site-history {{
    color: #7dd3fc;
  }}
  /* вид строителство */
  .constr {{
    display: inline-block;
    padding: 1px 7px;
    border-radius: 99px;
    background: rgba(125, 211, 252, .12);
    color: #7dd3fc;
    font-size: 11px;
    white-space: nowrap;
  }}
  /* възраст на обявата под датата "Добавена" */
  .age {{
    color: var(--muted);
    font-size: 10px;
    white-space: nowrap;
  }}
  .price-down {{ color: var(--green) !important; font-weight: 600; }}
  /* В) бележки от сравнението на снимките */
  .dup-badges {{ margin-top: 5px; display: flex; flex-direction: column; align-items: center; gap: 3px; }}
  .dup {{
    display: inline-block;
    padding: 1px 8px;
    border-radius: 99px;
    font-size: 10px;
    font-weight: 600;
    white-space: nowrap;
  }}
  .dup-repost {{ background: rgba(245, 158, 11, .15); color: var(--orange); }}
  table.data-table a.dup-also,
  table.data-table a.dup-still {{ background: rgba(79, 156, 249, .12); color: var(--accent); font-size: 10px; }}
  .dup-prev {{
    font-family: var(--mono);
    font-size: 11px;
    color: var(--muted);
    margin-bottom: 4px;
  }}
  .price-up {{ color: var(--red) !important; font-weight: 600; }}

  /* thumbnail images */
  table.data-table td img {{
    border: 1px solid var(--border);
    border-radius: 4px;
    transition: transform 0.15s;
  }}
  table.data-table td img:hover {{
    transform: scale(1.06);
  }}

  .empty-note {{
    color: var(--muted);
    font-size: 13px;
    padding: 20px 0;
  }}

  /* ── Footer ── */
  footer {{
    text-align: center;
    padding: 24px;
    font-size: 12px;
    color: var(--muted);
    border-top: 1px solid var(--border);
  }}

  @media (max-width: 640px) {{
    header {{ padding: 16px; }}
    main   {{ padding: 0 16px 32px; }}
    nav    {{ padding: 0 16px; }}
    nav.site-nav {{ padding: 12px 16px; gap: 6px; }}
    nav.site-nav a.site-btn {{ padding: 6px 10px; font-size: 13px; }}
    .site-nav-label {{ width: 100%; }}
    .site-info {{ padding: 10px 16px; }}
    .stats {{ flex-wrap: wrap; }}
    .stat  {{ flex: 1 1 50%; }}
    .stat-num {{ font-size: 22px; }}
  }}
</style>
{LOOK_V2_CSS}
</head>
<body>

<header>
  <h1>🏠 Имоти · <span>сем. Кирилови</span></h1>
  <span class="updated">Обновено: {now_str}</span>
</header>

<!-- Числата са за избрания сайт — JS ги преброява при смяна на таба -->
<div class="stats">
  <div class="stat">
    <div class="stat-num" data-count="all">{n_total}</div>
    <div class="stat-label">Активни обяви</div>
  </div>
  <div class="stat">
    <div class="stat-num green" data-count="recent">{n_recent}</div>
    <div class="stat-label">Нови ({RECENT_DAYS} дни)</div>
  </div>
  <div class="stat">
    <div class="stat-num orange" data-count="changed">{n_changed}</div>
    <div class="stat-label">Промени в цена</div>
  </div>
  <div class="stat">
    <div class="stat-num red" data-count="sold">{n_sold}</div>
    <div class="stat-label">Продадени / свалени</div>
  </div>
</div>

<nav class="site-nav">
{site_nav}
</nav>

<nav class="view-nav">
  <a data-tab="all"     class="active">Всички активни <span class="badge" data-count="all">{n_total}</span></a>
  <a data-tab="recent">Нови <span class="badge" data-count="recent">{n_recent}</span></a>
  <a data-tab="changed">Промени <span class="badge" data-count="changed">{n_changed}</span></a>
  <a data-tab="sold">Продадени <span class="badge" data-count="sold">{n_sold}</span></a>
</nav>

{site_info_html}

<div class="filter-bar">
  <div class="filter-group">
    <span class="filter-label">Район</span>
    <details class="ms" id="f-loc">
      <summary>Всички</summary>
      <div class="ms-panel"><div class="ms-options"></div></div>
    </details>
  </div>
  <div class="filter-group">
    <span class="filter-label">Строителство</span>
    <details class="ms" id="f-constr">
      <summary>Всички</summary>
      <div class="ms-panel"><div class="ms-options"></div></div>
    </details>
  </div>
  <div class="filter-group">
    <span class="filter-label">Бележки</span>
    <details class="ms" id="f-dup">
      <summary id="f-dup-summary">Всички</summary>
      <div class="ms-panel">
        <label><input type="checkbox" value="repost"> <span data-label="⟳ Качени наново">⟳ Качени наново</span></label>
        <label><input type="checkbox" value="also"> <span data-label="Също в друга обява">Също в друга обява</span></label>
        <label><input type="checkbox" value="down"> <span data-label="↓ По-евтини от предишната обява">↓ По-евтини от предишната обява</span></label>
        <label><input type="checkbox" value="still"> <span data-label="Свалени, но още се продават">Свалени, но още се продават</span></label>
        <div class="ms-mode">
          <span>Комбинирай:</span>
          <label><input type="radio" name="f-dup-mode" value="all" checked> всички избрани</label>
          <label><input type="radio" name="f-dup-mode" value="any"> която и да е</label>
        </div>
      </div>
    </details>
  </div>
  <div class="filter-group">
    <span class="filter-label">Цена</span>
    <input type="number" id="f-price-min" placeholder="от €" min="0" step="1000">
    <span class="filter-sep">–</span>
    <input type="number" id="f-price-max" placeholder="до €" min="0" step="1000">
  </div>
  <div class="filter-group">
    <span class="filter-label">Етаж</span>
    <input type="number" id="f-floor-min" placeholder="от" min="0" step="1">
    <span class="filter-sep">–</span>
    <input type="number" id="f-floor-max" placeholder="до" min="0" step="1">
  </div>
  <span class="filter-active-count" id="f-count"></span>
  <button class="filter-reset" id="f-reset">✕ Изчисти</button>
</div>

<main>

  <section id="all" class="active-section">
    <h2>Всички активни обяви <span class="badge" data-count="all">{n_total}</span></h2>
    <p class="section-desc">Пълен списък на текущо активните обяви. Младост 2 е показана първа; подредени са по „Добавена“ (първо най-новите).</p>
    <div class="search-wrap">
      <input type="text" id="all-search" placeholder="Търси по локация, цена, площ…" oninput="applyFilters()">
    </div>
    <div class="table-wrap">{all_table}</div>
    <p class="empty-note filtered-empty" hidden>Няма обяви за избрания сайт / филтър.</p>
  </section>

  <section id="recent">
    <h2>Нови обяви <span class="badge" data-count="recent">{n_recent}</span></h2>
    <p class="section-desc">Обяви, публикувани през последните {RECENT_DAYS} дни (imot.bg — по номера на обявата); ако сайтът не дава дата — по първото засичане.</p>
    <div class="search-wrap">
      <input type="text" id="recent-search" placeholder="Търси…" oninput="applyFilters()">
    </div>
    <div class="table-wrap">{recent_table}</div>
    <p class="empty-note filtered-empty" hidden>Няма обяви за избрания сайт / филтър.</p>
  </section>

  <section id="changed">
    <h2>Промени в цената <span class="badge" data-count="changed">{n_changed}</span></h2>
    <p class="section-desc">Активни обяви с реална промяна в цената </p>
    <div class="search-wrap">
      <input type="text" id="changed-search" placeholder="Търси…" oninput="applyFilters()">
    </div>
    <div class="table-wrap">{changed_table}</div>
    <p class="empty-note filtered-empty" hidden>Няма обяви за избрания сайт / филтър.</p>
  </section>

  <section id="sold">
    <h2>Продадени / свалени <span class="badge" data-count="sold">{n_sold}</span></h2>
    <p class="section-desc">Обяви, изчезнали от сайта (вероятно продадени или свалени).</p>
    <div class="search-wrap">
      <input type="text" id="sold-search" placeholder="Търси…" oninput="applyFilters()">
    </div>
    <div class="table-wrap">{sold_table}</div>
    <p class="empty-note filtered-empty" hidden>Няма обяви за избрания сайт / филтър.</p>
  </section>

</main>

<footer>
  Последно обновен: {now_str}
</footer>

<script>
// ── Location data (injected from Python) ─────────────────────────────────────
const ALL_LOCATIONS = {locations_json};
const ALL_CONSTRUCTIONS = {constructions_json};
const HAS_UNKNOWN_CONSTR = {has_unknown_constr_json};
// Стойност-маркер за "обяви без посочен вид строителство"
const CONSTR_NONE = '__none__';

// ── Менюта с отметки: Район, Строителство, Бележки ────────────────────────────
function msBoxes(id) {{
  return Array.from(document.querySelectorAll(`#${{id}} input[type=checkbox]`));
}}
function msValues(id) {{
  return msBoxes(id).filter(b => b.checked).map(b => b.value);
}}
function msAddOption(id, value, label) {{
  const row = document.createElement('label');
  const box = document.createElement('input');
  box.type = 'checkbox';
  box.value = value;
  const text = document.createElement('span');
  text.dataset.label = label;
  text.textContent = label;
  row.append(box, ' ', text);
  document.querySelector(`#${{id}} .ms-options`).appendChild(row);
}}
// Надпис на затвореното меню: "Всички" / избраната опция / "3 избрани"
function msSummary(id) {{
  const sel = msBoxes(id).filter(b => b.checked);
  const summary = document.querySelector(`#${{id}} summary`);
  if (!sel.length) {{
    summary.textContent = 'Всички';
  }} else if (sel.length === 1) {{
    summary.textContent = sel[0].parentElement.querySelector('[data-label]').dataset.label;
  }} else if (id === 'f-dup') {{
    summary.textContent = `${{sel.length}} бележки (${{dupMode() === 'any' ? 'която и да е' : 'всички'}})`;
  }} else {{
    summary.textContent = `${{sel.length}} избрани`;
  }}
}}
// Бройка до всяка опция (за избрания сайт и таб); опциите с 0 са приглушени
function msCounts(id, rows, matches) {{
  document.querySelectorAll(`#${{id}} [data-label]`).forEach(text => {{
    const value = text.parentElement.querySelector('input').value;
    const n = rows.filter(r => matches(r, value)).length;
    text.textContent = `${{text.dataset.label}} (${{n}})`;
    text.parentElement.classList.toggle('ms-zero', n === 0);
  }});
}}

ALL_LOCATIONS.forEach(loc => msAddOption('f-loc', loc, loc));
ALL_CONSTRUCTIONS.forEach(c => msAddOption('f-constr', c, c));
if (HAS_UNKNOWN_CONSTR) msAddOption('f-constr', CONSTR_NONE, 'Без посочен вид');

// Съвпада ли редът със стойност от менюто (CONSTR_NONE = сайтът не дава вид строителство)
const locMatches = (row, v) => (row.dataset.loc || '').toLowerCase() === v.toLowerCase();
const constrMatches = (row, v) => v === CONSTR_NONE
  ? !(row.dataset.constr || '')
  : (row.dataset.constr || '').toLowerCase() === v.toLowerCase();

// ── Табове: сайт (горен ред) × изглед (Всички активни / Нови / Промени / Продадени) ──
let activeSite = 'all';
let activeTab  = 'all';

const siteLinks = document.querySelectorAll('nav.site-nav a[data-site]');
const viewLinks = document.querySelectorAll('nav.view-nav a[data-tab]');
const sections  = document.querySelectorAll('main section[id]');

function siteOk(row) {{
  return activeSite === 'all' || row.dataset.src === activeSite;
}}

// Броячите (статистика, табове, заглавия) са за избрания сайт, без останалите филтри
function updateCounts() {{
  sections.forEach(section => {{
    const n = Array.from(section.querySelectorAll('table.data-table tbody tr')).filter(siteOk).length;
    document.querySelectorAll(`[data-count="${{section.id}}"]`).forEach(el => el.textContent = n);
  }});
  // Бройки в менютата с отметки — за избрания сайт и таб
  const current = document.getElementById(activeTab);
  const rows = current ? Array.from(current.querySelectorAll('table.data-table tbody tr')).filter(siteOk) : [];
  msCounts('f-loc', rows, locMatches);
  msCounts('f-constr', rows, constrMatches);
  msCounts('f-dup', rows, (r, v) => rowTags(r).includes(v));
}}

// ── Бележки: няколко отметки; "всички избрани" (И) или "която и да е" (ИЛИ) ──
// Етикетите на реда (data-dup): repost / also / down / prev / still
const dupModes = Array.from(document.querySelectorAll('input[name="f-dup-mode"]'));

function rowTags(row) {{
  return (row.dataset.dup || '').split(' ').filter(Boolean);
}}
function dupMode() {{
  const checked = dupModes.find(r => r.checked);
  return checked ? checked.value : 'all';
}}
function dupOkFor(row, wanted, mode) {{
  if (!wanted.length) return true;
  const tags = rowTags(row);
  return mode === 'any' ? wanted.some(t => tags.includes(t)) : wanted.every(t => tags.includes(t));
}}

function activate(site, tab) {{
  activeSite = site;
  activeTab  = tab;
  siteLinks.forEach(a => a.classList.toggle('active', a.dataset.site === site));
  viewLinks.forEach(a => a.classList.toggle('active', a.dataset.tab === tab));
  sections.forEach(s => s.classList.toggle('active-section', s.id === tab));
  document.querySelectorAll('[data-site-info]').forEach(el => el.hidden = el.dataset.siteInfo !== site);
  document.querySelector('main').classList.toggle('one-site', site !== 'all');
  history.replaceState(null, '', '#' + site + '/' + tab);
  updateCounts();
  applyFilters();
}}

siteLinks.forEach(a => a.addEventListener('click', e => {{
  e.preventDefault();
  activate(a.dataset.site, activeTab);
}}));
viewLinks.forEach(a => a.addEventListener('click', e => {{
  e.preventDefault();
  activate(activeSite, a.dataset.tab);
}}));

// ── Unified filter + search ───────────────────────────────────────────────────
function applyFilters() {{
  const locSel    = msValues('f-loc');
  const constrSel = msValues('f-constr');
  const dupSel   = msValues('f-dup');
  const dupHow   = dupMode();
  const priceMin = parseFloat(document.getElementById('f-price-min').value) || null;
  const priceMax = parseFloat(document.getElementById('f-price-max').value) || null;
  const floorMin = parseFloat(document.getElementById('f-floor-min').value) || null;
  const floorMax = parseFloat(document.getElementById('f-floor-max').value) || null;

  // Текстово търсене само за активния таб
  const activeSection = document.getElementById(activeTab);
  const searchInput = activeSection ? activeSection.querySelector('.search-wrap input') : null;
  const q = searchInput ? searchInput.value.trim().toLowerCase() : '';

  // Проверяваме дали има активен филтър
  const hasFilter = locSel.length || constrSel.length || dupSel.length || priceMin !== null || priceMax !== null ||
                    floorMin !== null || floorMax !== null;

  let totalVisible = 0;

  // Прилагаме филтрите върху ВСИЧКИ таблици (за да са готови при превключване)
  sections.forEach(section => {{
    const isActive = section.id === activeTab;
    let visibleInTab = 0;

    section.querySelectorAll('table.data-table tbody tr').forEach(row => {{
      const rowPrice  = parseFloat(row.dataset.price) || null;
      const rowFloor  = parseFloat(row.dataset.floor);

      // Няколко отметнати квартала / вида строителство → която и да е от тях
      const locOk    = !locSel.length || locSel.some(v => locMatches(row, v));
      const constrOk = !constrSel.length || constrSel.some(v => constrMatches(row, v));
      const pMinOk  = priceMin === null || (rowPrice !== null && rowPrice >= priceMin);
      const pMaxOk  = priceMax === null || (rowPrice !== null && rowPrice <= priceMax);
      // партер = етаж 0, затова проверяваме за NaN, а не за 0
      const fMinOk  = floorMin === null || (!isNaN(rowFloor) && rowFloor >= floorMin);
      const fMaxOk  = floorMax === null || (!isNaN(rowFloor) && rowFloor <= floorMax);
      // Текстово търсене само за активния таб
      const textOk  = !isActive || !q || row.textContent.toLowerCase().includes(q);

      const dupOk   = dupOkFor(row, dupSel, dupHow);

      const show = siteOk(row) && locOk && constrOk && dupOk && pMinOk && pMaxOk && fMinOk && fMaxOk && textOk;
      row.style.display = show ? '' : 'none';
      if (show) visibleInTab++;
    }});

    // "Няма обяви" вместо празна таблица
    const emptyNote = section.querySelector('.filtered-empty');
    if (emptyNote) {{
      emptyNote.hidden = visibleInTab > 0 || !section.querySelector('table.data-table');
    }}
    if (isActive) totalVisible = visibleInTab;
  }});

  // Брояч с видими резултати
  const countEl = document.getElementById('f-count');
  if (hasFilter || q) {{
    countEl.textContent = `${{totalVisible}} резултата`;
    countEl.classList.add('visible');
  }} else {{
    countEl.classList.remove('visible');
  }}
}}

// ── Filter inputs ─────────────────────────────────────────────────────────────
['f-price-min', 'f-price-max', 'f-floor-min', 'f-floor-max'].forEach(id => {{
  document.getElementById(id).addEventListener('input', applyFilters);
}});
['f-loc', 'f-constr', 'f-dup'].forEach(id => {{
  document.querySelectorAll(`#${{id}} input`).forEach(el => el.addEventListener('change', () => {{
    msSummary(id);
    applyFilters();
  }}));
}});
// Менютата с отметки се затварят при щракване извън тях
document.addEventListener('click', e => {{
  document.querySelectorAll('details.ms[open]').forEach(menu => {{
    if (!menu.contains(e.target)) menu.open = false;
  }});
}});

document.getElementById('f-reset').addEventListener('click', () => {{
  ['f-price-min', 'f-price-max', 'f-floor-min', 'f-floor-max'].forEach(id => {{
    document.getElementById(id).value = '';
  }});
  dupModes.forEach(r => r.checked = r.value === 'all');
  ['f-loc', 'f-constr', 'f-dup'].forEach(id => {{
    msBoxes(id).forEach(b => b.checked = false);
    msSummary(id);
  }});
  // Изчистваме и текстовото търсене на активния таб
  const activeSection = document.getElementById(activeTab);
  const searchInput = activeSection ? activeSection.querySelector('.search-wrap input') : null;
  if (searchInput) searchInput.value = '';
  applyFilters();
}});

// ── Sortable columns ──────────────────────────────────────────────────────────
// Клетките с числа/дати носят data-sort, за да не се сортира по форматирания текст
function sortValue(td) {{
  if (!td) return '';
  return (td.dataset.sort !== undefined ? td.dataset.sort : td.textContent).trim();
}}

document.querySelectorAll('table.data-table th').forEach(th => {{
  th.addEventListener('click', () => {{
    const table  = th.closest('table');
    const tbody  = table.querySelector('tbody');
    const rows   = Array.from(tbody.querySelectorAll('tr'));
    const asc    = th.classList.contains('sorted-asc');
    const colIdx = th.cellIndex;

    table.querySelectorAll('th').forEach(t => t.classList.remove('sorted-asc','sorted-desc'));
    th.classList.add(asc ? 'sorted-desc' : 'sorted-asc');

    rows.sort((a, b) => {{
      const va = sortValue(a.children[colIdx]);
      const vb = sortValue(b.children[colIdx]);
      // празните ("—") винаги най-отдолу, независимо от посоката
      const ea = va === '' || va === '—';
      const eb = vb === '' || vb === '—';
      if (ea || eb) return ea === eb ? 0 : (ea ? 1 : -1);
      const na = Number(va);
      const nb = Number(vb);
      const cmp = !isNaN(na) && !isNaN(nb)
        ? na - nb
        : va.localeCompare(vb, 'bg', {{ numeric: true }});
      return asc ? -cmp : cmp;
    }});
    rows.forEach(r => tbody.appendChild(r));
  }});
}});

// ── Таб от адреса: #<сайт>/<изглед>, напр. #era/recent (старите #recent също работят) ──
function activateFromHash() {{
  const [first, second] = location.hash.replace('#', '').split('/');
  const siteIds = Array.from(siteLinks).map(a => a.dataset.site);
  const tabIds  = Array.from(sections).map(s => s.id);
  if (second === undefined && tabIds.includes(first)) {{
    activate('all', first);
  }} else {{
    activate(siteIds.includes(first) ? first : 'all', tabIds.includes(second) ? second : 'all');
  }}
}}
window.addEventListener('hashchange', activateFromHash);
activateFromHash();
</script>

</body>
</html>"""

    # Публичният сайт съдържа само криптирания dashboard + поле за парола
    HTML_OUTPUT.write_text(secure_store.encrypt_page(dashboard_html), encoding="utf-8")
    logger.info(f"HTML dashboard written to {HTML_OUTPUT}")


# ================= SCRAPING =================
# Ако някое търсене пропадне, липсващите обяви НЕ се маркират като продадени
search_failed = False
with sync_playwright() as p:
    logger.info("Opening browser (headless)…")
    browser = p.chromium.launch(
        headless=True,
        args=["--no-sandbox", "--disable-dev-shm-usage"]
    )
    page = browser.new_page()
    page.set_extra_http_headers({
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
    })
    items_per_page = 40

    try:
        for search_no, base_url in enumerate(BASE_URLS, start=1):
            total_ads = None
            try:
                logger.info(f"Search {search_no}/{len(BASE_URLS)} — loading first page: {base_url}")
                page.goto(base_url, wait_until='domcontentloaded', timeout=60000)
                try:
                    page.wait_for_selector('div.item', timeout=25000)
                except PlaywrightTimeoutError:
                    if "Няма намерени обяви" in page.content():
                        logger.info(f"Search {search_no}: няма обяви")
                        continue
                    raise

                html_content = page.content()
                total_ads = parse_total_ads(html_content)
                if total_ads:
                    logger.info(f"Total listings: {total_ads}")
                else:
                    logger.warning("Could not extract total listings count")

                parse_page(html_content, pg_num=1)

                max_pages = (
                    (total_ads // items_per_page) + (1 if total_ads % items_per_page else 0)
                    if total_ads else 5
                )
                logger.info(f"Planning to scrape up to {max_pages} pages")

                pg = 2
                while pg <= max_pages:
                    try:
                        url = (
                            base_url.replace('?', f'/p-{pg}?')
                            if '?' in base_url else f"{base_url}/p-{pg}"
                        )
                        logger.info(f"Loading page {pg}: {url}")
                        page.goto(url, wait_until='domcontentloaded', timeout=45000)
                        scraped = 0
                        try:
                            page.wait_for_selector('div.item', timeout=12000)
                            scraped = parse_page(page.content(), pg_num=pg)
                        except PlaywrightTimeoutError:
                            pass
                        if scraped == 0:
                            if "Няма намерени обяви" in page.content():
                                logger.info(f"No more listings on page {pg}")
                                break
                            # Не е край на списъка, а незаредена страница: иначе
                            # обявите в нея биха излезли като продадени
                            raise RuntimeError(f"страница {pg} от {max_pages} не се зареди")
                        time.sleep(2.8 + random.uniform(0, 1.8))
                    except Exception as scrape_err:
                        logger.error(f"Error on page {pg}: {scrape_err}")
                        search_failed = True
                        break
                    pg += 1
                time.sleep(2 + random.uniform(0, 1.5))
            except Exception as search_err:
                logger.error(f"Search {search_no} failed: {search_err}")
                search_failed = True

    except Exception as e:
        logger.critical(f"Critical scraping error: {e}")
        search_failed = True
    finally:
        browser.close()
        logger.info("Browser closed")

# ================= ДРУГИ АГЕНЦИИ (ERA, Home2U, Явлена) =================
# Не хвърля грешка: ако някой сайт пропадне, табът му показва предишните данни
progress(f"[imot.bg] списък: {len(listings)} обяви от {len(BASE_URLS)} търсения"
         + (" ⚠ някое търсене пропадна — без маркиране на продадени" if search_failed else ""))
agency_results = agencies.run_all(TODAY, deadline=SCRIPT_START + AGENCIES_DEADLINE_MIN * 60)
def short_reason(error):
    """Кратка причина за публичния лог — без адреси (в тях е търсенето)."""
    err = str(error or "")
    m = re.match(r"(\d{3}) (?:Client|Server) Error", err)
    if m:
        return f"HTTP {m.group(1)}"
    for marker, text in (("timed out", "timeout"), ("Connection", "няма връзка"),
                         ("времето", "времето изтече"), ("не са намерени", "0 обяви"),
                         ("не е зададен", "няма адрес за търсене")):
        if marker in err:
            return text
    return "грешка"


progress("[агенции] " + " · ".join(
    f"{r['name']}: {r['fetched']}" + (f" ⚠ {short_reason(r['error'])}" if r["error"] else "")
    for r in agency_results))

# ================= PROCESSING =================
if not listings:
    logger.warning("No listings scraped from imot.bg → обновявам само табовете на агенциите")
    try:
        if secure_store.exists(HISTORY_FILE):
            generate_html(secure_store.read_parquet(HISTORY_FILE), NOW_STR, agency_results)
    except Exception as html_err:
        logger.error(f"HTML generation failed: {html_err}")
    exit()

df_new = pd.DataFrame(listings).drop_duplicates(subset=[COL_LINK]).reset_index(drop=True)
df_sold_now = pd.DataFrame()

list_images = download_list_images(df_new)
selenium_results = scrape_site_price_histories_selenium(pick_detail_links(df_new))
progress("[imot.bg] детайлите са готови")
df_new[COL_SITE_PRICE_HISTORY] = df_new[COL_LINK].map(
    lambda u: selenium_results.get(u, {}).get("price_history", "")
)
# === DEBUG: проверка дали има данни ===
num_with_history = df_new[COL_SITE_PRICE_HISTORY].str.strip().astype(bool).sum()
logger.info(f"Извлечени ценови истории: {num_with_history} от {len(df_new)} обяви")

df_new[COL_IMAGES] = df_new[COL_LINK].map(
    lambda u: selenium_results.get(u, {}).get("images", "") or list_images.get(u, "")
)

# ── Дата на обявата, свалена от самата страница в imot.bg ─────────────────────
df_new[COL_SITE_DATE] = df_new[COL_LINK].map(
    lambda u: selenium_results.get(u, {}).get("site_date", "")
)
df_new[COL_SITE_DATE_KIND] = df_new[COL_LINK].map(
    lambda u: selenium_results.get(u, {}).get("site_date_kind", "")
)
num_with_date = df_new[COL_SITE_DATE].str.strip().astype(bool).sum()
logger.info(f"Извлечени дати на обявите: {num_with_date} от {len(df_new)} обяви")

# ── Вид строителство: детайлната страница е меродавна, списъкът е резервен ────
site_construction = df_new[COL_LINK].map(
    lambda u: selenium_results.get(u, {}).get("construction", "")
)
df_new[COL_CONSTRUCTION] = site_construction.where(
    site_construction.astype(str).str.strip() != "",
    df_new[COL_CONSTRUCTION].fillna("") if COL_CONSTRUCTION in df_new.columns else "",
).fillna("").astype(str)
num_with_constr = df_new[COL_CONSTRUCTION].str.strip().astype(bool).sum()
logger.info(f"Разпознат вид строителство: {num_with_constr} от {len(df_new)} обяви")

# "Добавена" = датата от сайта; ако липсва → днешната дата (за съвсем нови обяви;
# за вече познати обяви по-долу се пази старата стойност)
df_new[COL_FIRST_SEEN] = df_new[COL_SITE_DATE].where(
    df_new[COL_SITE_DATE].astype(str).str.strip() != "", TODAY
)

df_history = pd.DataFrame()
if secure_store.exists(HISTORY_FILE):
    try:
        df_history = secure_store.read_parquet(HISTORY_FILE)
        logger.info(f"Loaded history: {len(df_history)} rows")
    except Exception as e:
        logger.error(f"Error reading parquet: {e}")

if not df_history.empty:
    df_history = deduplicate_history(df_history, COL_LINK, COL_PRICE_HISTORY)
    df_history[COL_PRICE_HISTORY] = df_history[COL_PRICE_HISTORY].fillna("")
    for col, default in [
        (COL_SITE_PRICE_HISTORY, ""),
        (COL_SOLD, False),
        (COL_FIRST_SEEN, ""),
        (COL_IMAGES, ""),
        (COL_LAST_PRICE_CHANGE_DATE, ""),
        (COL_BULK_IMPORT, False),
        (COL_SITE_DATE, ""),
        (COL_SITE_DATE_KIND, ""),
        (COL_FIRST_SCRAPED, ""),
        (COL_CONSTRUCTION, ""),
    ]:
        if col not in df_history.columns:
            logger.info(f"Историята няма колона '{col}' → добавям я с празна стойност")
            df_history[col] = default
    df_history[COL_SOLD] = df_history[COL_SOLD].fillna(False)

    # Миграция: досегашният First_Seen означаваше "кога скраперът я видя за пръв път"
    # → преместваме го в отделна колона, за да освободим First_Seen за датата от сайта.
    df_history[COL_FIRST_SCRAPED] = df_history.apply(
        lambda r: str(r.get(COL_FIRST_SCRAPED) or "").strip()
                  or str(r.get(COL_FIRST_SEEN) or "").strip()
                  or str(r.get(COL_SCRAPED_DATE) or "").strip(),
        axis=1,
    )

    # Една обява = един номер: imot.bg понякога сменя адреса ѝ (маха улицата,
    # сменя вида тристаен → четиристаен), а номерът остава. Иначе излиза
    # "продадена" + "нова" и историята на цената се губи.
    if os.environ.get("REPAIR_HISTORY") == "1":
        df_history = repair_from_git_versions(df_history)

    df_history = merge_same_ad(df_history)
    df_history = relink_changed_urls(df_history, df_new[COL_LINK])

df_all = df_history.copy()
if not df_all.empty:
    df_all = df_all.set_index(COL_LINK, drop=False)
    for col, default in [
        (COL_SOLD, False),
        (COL_SITE_PRICE_HISTORY, ""),
        (COL_FIRST_SEEN, ""),
        (COL_IMAGES, ""),
        (COL_LAST_PRICE_CHANGE_DATE, ""),
        (COL_BULK_IMPORT, False),
        (COL_SITE_DATE, ""),
        (COL_SITE_DATE_KIND, ""),
        (COL_FIRST_SCRAPED, ""),
        (COL_CONSTRUCTION, ""),
    ]:
        if col not in df_all.columns:
            df_all[col] = default

# New listings
df_new_only = (
    df_new[~df_new[COL_LINK].isin(df_all[COL_LINK])]
    if not df_all.empty else df_new.copy()
)

# Changed prices
df_changed = pd.DataFrame()
if not df_history.empty:
    merged = df_new.merge(
        df_history[[COL_LINK, COL_PRICE, COL_LOCATION, COL_SIZE, COL_PRICE_HISTORY]],
        on=COL_LINK,
        how='inner',
        suffixes=('_new', '_old')
    )
    # Само истинска смяна на цената: "При запитване" (без цена) не е промяна — иначе
    # NaN != NaN и такива обяви излизат като "промяна" при всяко обновяване
    price_new = pd.to_numeric(merged[f'{COL_PRICE}_new'], errors='coerce')
    price_old = pd.to_numeric(merged[f'{COL_PRICE}_old'], errors='coerce')
    changed_mask = price_new.notna() & price_old.notna() & (price_new.round() != price_old.round())
    changed = merged[changed_mask].copy()

    if not changed.empty:
        def update_history(hist_row):
            # Историята до момента + новата цена с днешна дата (както се записва и в историята)
            hist = str(hist_row[f'{COL_PRICE_HISTORY}_old'] or "").strip()
            if not hist:
                hist = format_price_history_entry(hist_row[f'{COL_PRICE}_old'], "преди")
            new_entry = format_price_history_entry(hist_row[f'{COL_PRICE}_new'], TODAY)
            return f"{hist} → {new_entry}" if hist else new_entry


        changed[f'{COL_PRICE_HISTORY}_updated'] = changed.apply(update_history, axis=1)
        changed[f'{COL_PRICE_PER_SQM}_new'] = (
            round(changed[f'{COL_PRICE}_new'] / changed[f'{COL_SIZE}_new'], 2)
            if f'{COL_SIZE}_new' in changed.columns else None
        )
        df_changed = changed[[
            f'{COL_LOCATION}_old',
            f'{COL_PRICE}_old',
            f'{COL_PRICE}_new',
            f'{COL_SIZE}_new',
            f'{COL_PRICE_PER_SQM}_new',
            COL_LINK,
            COL_SITE_PRICE_HISTORY,
            COL_CONSTRUCTION,
            f'{COL_PRICE_HISTORY}_updated',
        ]].rename(columns={
            f'{COL_LOCATION}_old': COL_LOCATION,
            f'{COL_PRICE}_new': COL_PRICE,  # имейлът показва "Нова цена" от COL_PRICE
            f'{COL_SIZE}_new': COL_SIZE,
            f'{COL_PRICE_HISTORY}_updated': COL_PRICE_HISTORY,
        })
        logger.info(f"Found {len(df_changed)} price changes")

# Новите обяви се добавят чак след цикъла: concat(..., ignore_index=True) нулира индекса
# по линк и всички следващи вече познати обяви се записваха като нови (губеха история,
# снимки, дата от сайта…)
new_rows = []
for _, row in df_new.iterrows():
    link = row[COL_LINK]
    row_dict = row.to_dict()

    if link in df_all.index:
        old_price = df_all.at[link, COL_PRICE]
        old_scraped_date = df_all.at[link, COL_SCRAPED_DATE]
        new_price = row_dict.get(COL_PRICE)
        new_scraped_date = TODAY
        # ── Кога скраперът е видял обявата за пръв път (отделно от датата на сайта) ──
        old_first_scraped = str(
            df_all.at[link, COL_FIRST_SCRAPED] if COL_FIRST_SCRAPED in df_all.columns else ""
        ).strip()
        if not old_first_scraped:
            old_first_scraped = str(df_all.at[link, COL_FIRST_SEEN] or old_scraped_date or "").strip()
        row_dict[COL_FIRST_SCRAPED] = old_first_scraped

        # ── "Добавена" = датата от самата обява в imot.bg ──
        site_date = str(row_dict.get(COL_SITE_DATE) or "").strip()
        if not site_date and COL_SITE_DATE in df_all.columns:
            # Тази обиколка не успя да прочете датата → пазим предишно свалената
            site_date = str(df_all.at[link, COL_SITE_DATE] or "").strip()
            if site_date:
                row_dict[COL_SITE_DATE] = site_date
                if not str(row_dict.get(COL_SITE_DATE_KIND) or "").strip():
                    row_dict[COL_SITE_DATE_KIND] = str(
                        df_all.at[link, COL_SITE_DATE_KIND]
                        if COL_SITE_DATE_KIND in df_all.columns else ""
                    )
        row_dict[COL_FIRST_SEEN] = (
            site_date
            or str(df_all.at[link, COL_FIRST_SEEN] or "").strip()
            or old_first_scraped
        )

        # ── Вид строителство: не трием вече познат вид с празна стойност ──
        if not str(row_dict.get(COL_CONSTRUCTION) or "").strip() \
                and COL_CONSTRUCTION in df_all.columns:
            prev_constr = str(df_all.at[link, COL_CONSTRUCTION] or "").strip()
            if prev_constr:
                row_dict[COL_CONSTRUCTION] = prev_constr

        existing_images = _text(df_all.at[link, COL_IMAGES]) if COL_IMAGES in df_all.columns else ""

        if existing_images and not _text(row_dict.get(COL_IMAGES)):
            row_dict[COL_IMAGES] = existing_images
        elif _text(row_dict.get(COL_IMAGES)) != existing_images \
                and duplicates.COL_IMAGE_HASHES in df_all.columns:
            df_all.at[link, duplicates.COL_IMAGE_HASHES] = ""  # нови снимки → отпечатъците наново

        # Свалената от сайта история се сравнява със старата по-долу — не се презаписва тук
        for col in df_all.columns:
            if col in row_dict and col not in (COL_PRICE_HISTORY, COL_FIRST_SEEN, COL_SITE_PRICE_HISTORY):
                df_all.at[link, col] = row_dict[col]
        # First_Seen вече идва от обявата, затова го записваме изрично
        df_all.at[link, COL_FIRST_SEEN] = row_dict[COL_FIRST_SEEN]
        df_all.at[link, COL_SOLD] = False  # щом е в списъка, пак се продава
        if COL_SITE_PRICE_HISTORY in row_dict:
            old_site_hist = _text(df_all.at[link, COL_SITE_PRICE_HISTORY]) if COL_SITE_PRICE_HISTORY in df_all.columns else ""
            new_site_hist = str(row_dict[COL_SITE_PRICE_HISTORY] or "").strip()
            # Пазим старата история ако новата е празна или по-кратка (Selenium може да е пропуснал)
            if new_site_hist and len(new_site_hist) >= len(old_site_hist):
                df_all.at[link, COL_SITE_PRICE_HISTORY] = new_site_hist
            else:
                # Новата е празна/по-кратка → запазваме старата
                new_site_hist = old_site_hist
            if new_site_hist and new_site_hist != old_site_hist and " → " in new_site_hist:
                site_last_date = extract_last_price_change_date("", new_site_hist)
                if site_last_date:
                    existing_chg = df_all.at[link, COL_LAST_PRICE_CHANGE_DATE] if COL_LAST_PRICE_CHANGE_DATE in df_all.columns else ""
                    if not existing_chg or site_last_date > str(existing_chg):
                        df_all.at[link, COL_LAST_PRICE_CHANGE_DATE] = site_last_date

        if pd.notna(new_price) and pd.notna(old_price) and old_price != new_price:
            current_hist = df_all.at[link, COL_PRICE_HISTORY] or ""
            old_entry = format_price_history_entry(old_price, old_scraped_date)
            if old_entry and old_entry not in current_hist:
                current_hist = f"{current_hist} → {old_entry}" if current_hist.strip() else old_entry
            new_entry = format_price_history_entry(new_price, new_scraped_date)
            if new_entry and new_entry not in current_hist:
                current_hist = f"{current_hist} → {new_entry}" if current_hist.strip() else new_entry
            df_all.at[link, COL_PRICE_HISTORY] = current_hist
            df_all.at[link, COL_LAST_PRICE_CHANGE_DATE] = TODAY
    else:
        if pd.notna(row_dict.get(COL_PRICE)):
            row_dict[COL_PRICE_HISTORY] = format_price_history_entry(row_dict[COL_PRICE], TODAY)
        row_dict[COL_SOLD] = False
        row_dict[COL_FIRST_SCRAPED] = TODAY
        # "Добавена" = датата от обявата; ако сайтът не я дава → днес
        row_dict[COL_FIRST_SEEN] = str(row_dict.get(COL_SITE_DATE) or "").strip() or TODAY
        row_dict[COL_BULK_IMPORT] = len(df_new_only) > BULK_IMPORT_THRESHOLD
        new_rows.append(row_dict)
if new_rows:
    df_all = pd.concat([df_all, pd.DataFrame(new_rows)], ignore_index=True)

if search_failed:
    logger.warning("Някое търсене пропадна → в това обновяване не маркирам продадени")
if not df_history.empty and not search_failed:
    base_unsold = df_history[~df_history[COL_SOLD].fillna(False)]
    if not base_unsold.empty:
        sold_links = set(base_unsold[COL_LINK]) - set(df_new[COL_LINK])
        if sold_links:
            df_sold_now = base_unsold[base_unsold[COL_LINK].isin(sold_links)].copy()
            if COL_SOLD not in df_all.columns:
                df_all[COL_SOLD] = False
            df_all.loc[df_all[COL_LINK].isin(sold_links), COL_SOLD] = True

df_all = df_all.drop_duplicates(subset=[COL_LINK], keep='last').reset_index(drop=True)

# Кога са теглени детайлите на всяка обява — за избора "на смени" (pick_detail_links)
if COL_DETAILS_DATE not in df_all.columns:
    df_all[COL_DETAILS_DATE] = [details_date_of(r) for r in df_all.to_dict("records")]  # миграция
detailed_links = {u for u, v in selenium_results.items() if v.get("done")}
df_all.loc[df_all[COL_LINK].isin(detailed_links), COL_DETAILS_DATE] = TODAY

# ── На колко дни е всяка обява спрямо "Добавена" (преизчислява се всеки run) ──
df_all[COL_AGE_DAYS] = pd.array(
    [days_since(v) for v in df_all[COL_FIRST_SEEN]], dtype="Int64"
)

# ── Нормализация преди запис ──────────────────────────────────────────────────
# Нови колони върху стари редове идват като NaN (от concat/reindex). За parquet
# това прави object колона със смесени типове, а в Excel се показва като "nan".
# Затова текстовите колони се привеждат до чист низ.
for _text_col in TEXT_COLS:
    if _text_col in df_all.columns:
        df_all[_text_col] = (
            df_all[_text_col].fillna("").astype(str).replace({"nan": "", "None": ""})
        )

logger.info(
    f"New: {len(df_new_only)}  |  Changed: {len(df_changed)}  |  "
    f"Sold: {len(df_sold_now)}  |  Total unique: {len(df_all)}"
)

# Снимки, които са свалени, но не са записани при обявата
df_all = heal_image_paths(df_all)
# Отпечатъци на снимките (веднъж за обява) — за откриване на дублирани/качени наново обяви
df_all = duplicates.fill_image_hashes(df_all, COL_IMAGES, duplicates.local_reader(HTML_OUTPUT.parent))
secure_store.write_parquet(df_all, HISTORY_FILE)
df_all.to_csv("all_listings_history.csv", index=False, encoding='utf-8-sig')

# ================= GENERATE HTML DASHBOARD =================
progress("Обработката е готова — генерирам сайта")
generate_html(df_all, NOW_STR, agency_results)

# ================= EXCEL EXPORT =================
df_export = df_all.copy()
df_export['Current Price'] = df_export[COL_PRICE].apply(lambda x: f"{int(round(x)):,} €" if pd.notna(x) else "")
df_export['Price per m²'] = df_export[COL_PRICE_PER_SQM].apply(
    lambda x: f"{int(round(x)):,} €/m²" if pd.notna(x) else "")
df_export['Size'] = df_export[COL_SIZE].apply(lambda x: f"{int(x)} m²" if pd.notna(x) else "")
df_export[COL_PRICE_HISTORY] = df_export.apply(
    lambda r: append_current_if_needed(r[COL_PRICE_HISTORY], r[COL_PRICE], r[COL_SCRAPED_DATE]), axis=1
)
df_export = df_export.rename(columns={
    COL_PRICE_HISTORY: 'Price History',
    COL_SITE_PRICE_HISTORY: 'Site price history',
    COL_PRICE: 'Current Price (numeric)',
    COL_PRICE_PER_SQM: 'Price per m² (numeric)',
    COL_SIZE: 'Size (numeric)',
    COL_SCRAPED_DATE: 'Scraped Date',
    COL_FIRST_SEEN: 'Added Date (imot.bg)',
    COL_SITE_DATE: 'Ad Date (imot.bg)',
    COL_SITE_DATE_KIND: 'Ad Date Type',
    COL_FIRST_SCRAPED: 'First Scraped Date',
    COL_AGE_DAYS: 'Age (days)',
    COL_CONSTRUCTION: 'Construction Type',
    COL_LOCATION: 'Location',
    COL_TITLE: 'Title',
    COL_FLOOR: 'Floor',
    COL_TOTAL_FLOORS: 'Total Floors',
    COL_YEAR: 'Year Built',
    COL_IMAGES: 'Image Paths',
})
df_export.to_excel(excel_file, index=False, engine='openpyxl', sheet_name='imot.bg')

# ── Агенциите — всяка на отделен лист ─────────────────────────────────────────
AGENCY_EXCEL_COLS = {
    COL_LOCATION: 'Location', COL_PRICE: 'Current Price (numeric)', COL_SIZE: 'Size (numeric)',
    COL_PRICE_PER_SQM: 'Price per m² (numeric)', COL_FLOOR: 'Floor', COL_TOTAL_FLOORS: 'Total Floors',
    COL_YEAR: 'Year Built', COL_CONSTRUCTION: 'Construction Type', COL_FIRST_SEEN: 'Added Date',
    COL_SCRAPED_DATE: 'Scraped Date', COL_PRICE_HISTORY: 'Price History', COL_SOLD: COL_SOLD,
    COL_LINK: 'Link', COL_TITLE: 'Title',
}
try:
    with pd.ExcelWriter(excel_file, engine='openpyxl', mode='a') as xw:
        for res in agency_results:
            df_ag = res["df"]
            if not df_ag.empty:
                cols = [c for c in AGENCY_EXCEL_COLS if c in df_ag.columns]
                df_ag[cols].rename(columns=AGENCY_EXCEL_COLS).to_excel(
                    xw, sheet_name=res["name"][:31], index=False)
except Exception as e:
    logger.error(f"Excel agency sheets error: {e}")

try:
    wb = load_workbook(excel_file)
    for ws in wb.worksheets:
        sold_col_idx = None
        for col_idx in range(1, ws.max_column + 1):
            if ws.cell(row=1, column=col_idx).value == COL_SOLD:
                sold_col_idx = col_idx
                break
        if sold_col_idx:
            for row_idx in range(2, ws.max_row + 1):
                if ws.cell(row=row_idx, column=sold_col_idx).value:
                    for col_idx in range(1, ws.max_column + 1):
                        c = ws.cell(row=row_idx, column=col_idx)
                        c.font = Font(strikethrough=True, color="FF777777")
    wb.save(excel_file)
except Exception as e:
    logger.error(f"Excel formatting error: {e}")

logger.info(f"Excel saved: {excel_file}")
progress("Сайтът и Excel са готови")

# Първоначално зареждане (напр. разширено търсене): стотици "нови" наведнъж не са нови обяви
if len(df_new_only) > IMPORT_EMAIL_THRESHOLD:
    logger.info(f"{len(df_new_only)} нови наведнъж (първоначално зареждане) → не се пращат по имейла")
    df_new_only = df_new_only.iloc[0:0]

# ================= EMAIL =================
if len(df_new_only) > 0 or len(df_changed) > 0 or len(df_sold_now) > 0 \
        or agencies.has_events(agency_results):

    def fmt_p(x):
        try:
            return f"{float(x):,.0f} €" if pd.notna(x) and x != "" else "—"
        except (ValueError, TypeError):
            return str(x) if x else "—"

    def fmt_s(x):
        try:
            return f"{int(float(x))} m²" if pd.notna(x) and x != "" else "—"
        except (ValueError, TypeError):
            return str(x) if x else "—"

    def fmt_m(x):
        try:
            return f"{int(round(float(x)))} €/m²" if pd.notna(x) and x != "" else "—"
        except (ValueError, TypeError):
            return str(x) if x else "—"


    CSS = """<style>
body{font-family:Arial,sans-serif;line-height:1.6;color:#333;background:#f9f9f9}
.wrap{max-width:900px;margin:0 auto;background:#fff;border-radius:8px;border:1px solid #e0e0e0}
.hdr{background:#1a1d27;color:#fff;padding:20px 28px;border-radius:8px 8px 0 0}
.hdr h1{font-size:18px;margin:0}
.hdr p{font-size:12px;color:#7a7d9a;margin:4px 0 0}
.body{padding:24px 28px}
h3{color:#444;font-size:14px;margin:24px 0 8px;border-bottom:2px solid #f0f0f0;padding-bottom:6px}
a{color:#4f9cf9;text-decoration:none}
.pill{display:inline-block;padding:2px 10px;border-radius:99px;font-size:12px;font-weight:600}
.pill.new{background:#dcfce7;color:#166534}
.pill.chg{background:#fef3c7;color:#92400e}
.pill.sld{background:#fee2e2;color:#991b1b}
.ftr{background:#f5f5f5;padding:12px 28px;font-size:12px;color:#999;text-align:center;border-radius:0 0 8px 8px}
@media screen and (max-width:600px){
  .body{padding:16px}
}
</style>"""


    def _num(x):
        try:
            f = float(x)
            return f if pd.notna(f) else None
        except (ValueError, TypeError):
            return None

    def _txt(x):
        return str(x).strip() if pd.notna(x) and str(x).strip() not in ("", "nan") else ""

    def to_html_cards(df_in, kind="changed"):
        """Обявите като карти в една колона: на телефона не се плъзга настрани
        (жестът "назад" на Android) и нищо не се скрива. kind: changed / new / sold.
        Всичко е с inline стилове заради Gmail."""
        def pill(text, bg, fg):
            return (f"&nbsp;<span style='background:{bg};color:{fg};border-radius:99px;"
                    f"padding:1px 8px;font-size:12px;font-weight:700;white-space:nowrap'>{text}</span>")
        cards = []
        for _, r in df_in.iterrows():
            link = r.get(COL_LINK, "")
            link = link if isinstance(link, str) and link.startswith("http") else ""
            new_p = _num(r.get(COL_PRICE))
            # imot.bg: истинската дата на публикуване е в номера на обявата
            added = duplicates.imot_created_date(link) or _txt(r.get(COL_FIRST_SEEN, ""))[:10]
            age = days_since(added)
            accent, loc_color, card_bg, badge, old_html, note = "#2563eb", "#2563eb", "#fff", "", "", ""
            price_html = f"<strong style='font-size:16px;color:#222'>{fmt_p(new_p)}</strong>"
            if kind == "changed":
                old_p = _num(r.get('Price_EUR_old'))
                accent = "#d97706"
                if old_p and new_p:
                    pct = (new_p - old_p) / old_p * 100
                    down = pct < 0
                    accent = "#16a34a" if down else "#dc2626"
                    badge = pill(f"{'↓' if down else '↑'} {pct:+.1f}%",
                                 *(("#dcfce7", "#166534") if down else ("#fee2e2", "#991b1b")))
                if old_p:
                    old_html = (f"<span style='text-decoration:line-through;color:#999'>{fmt_p(old_p)}</span>"
                                f"&nbsp;→&nbsp;")
            elif kind == "new":
                when = "" if age is None else (" · днес" if age == 0 else f" · преди {fmt_age(age)}")
                badge = pill(f"нова{when}", "#dcfce7", "#166534")
                note = f"Добавена: {added}" if added else ""
            elif kind == "sold":
                accent, loc_color, card_bg = "#d1d5db", "#6b7280", "#fafafa"
                price_html = f"<span style='font-size:15px;color:#888;text-decoration:line-through'>{fmt_p(new_p)}</span>"
                badge = pill("свалена", "#fee2e2", "#991b1b")
                note = f"Беше обявена {fmt_age(age)}" if age is not None else ""
            size = r.get(COL_SIZE, "")
            pm2 = r.get(COL_PRICE_PER_SQM, "")
            if _num(pm2) is None and new_p and _num(size):
                pm2 = new_p / _num(size)
            details = " · ".join(t for t in (
                fmt_s(size) if _num(size) else "",
                fmt_m(pm2) if _num(pm2) else "",
                _txt(r.get(COL_CONSTRUCTION, "")),
            ) if t)
            # История само ако има реална промяна (единична цена не е история)
            hist = _txt(r.get(COL_PRICE_HISTORY, ""))
            hist = hist if " → " in hist else ""
            site_hist = _txt(r.get(COL_SITE_PRICE_HISTORY, ""))
            site_hist = "" if site_hist == "—" else site_hist
            small = "font-size:11px;color:#999;margin-top:3px"
            body = (
                f"<div style='font-weight:700;color:{loc_color};text-decoration:underline;font-size:14px'>"
                f"{_txt(r.get(COL_LOCATION, '')) or '—'}</div>"
                f"<div style='margin-top:4px;font-size:13px'>{old_html}{price_html}{badge}</div>"
                + (f"<div style='font-size:12px;color:#666;margin-top:4px'>{details}</div>" if details else "")
                + (f"<div style='{small}'>{note}</div>" if note else "")
                + (f"<div style='{small}'>История: {hist}</div>" if hist else "")
                + (f"<div style='{small}'>История (сайт): {site_hist}</div>" if site_hist else "")
            )
            box = (f"background:{card_bg};border:1px solid #eee;border-left:4px solid {accent};border-radius:8px;"
                   f"padding:10px 12px;margin-bottom:10px;color:#333;text-decoration:none;display:block")
            cards.append(f"<a href='{link}' target='_blank' style='{box}'>{body}</a>" if link
                         else f"<div style='{box}'>{body}</div>")
        return "".join(cards)


    new_section = changed_section = sold_section = ""

    if not df_new_only.empty:
        tbl = to_html_cards(df_new_only, "new")
        new_section = f"""<h3><span class="pill new">НОВИ</span> &nbsp;{len(df_new_only)} обяви &mdash; {TODAY}</h3>{tbl}"""

    if not df_changed.empty:
        df_ch = df_changed.copy()
        if COL_PRICE_PER_SQM not in df_ch.columns and f'{COL_PRICE_PER_SQM}_new' in df_ch.columns:
            df_ch = df_ch.rename(columns={f'{COL_PRICE_PER_SQM}_new': COL_PRICE_PER_SQM})
        if COL_PRICE in df_ch.columns and COL_SIZE in df_ch.columns and COL_PRICE_PER_SQM not in df_ch.columns:
            df_ch[COL_PRICE_PER_SQM] = (df_ch[COL_PRICE] / df_ch[COL_SIZE]).round(2)
        tbl = to_html_cards(df_ch)
        changed_section = f"""<h3><span class="pill chg">ПРОМЯНА В ЦЕНА</span> &nbsp;{len(df_changed)} обяви &mdash; {TODAY}</h3>{tbl}"""

    if not df_sold_now.empty:
        tbl = to_html_cards(df_sold_now, "sold")
        sold_section = f"""<h3><span class="pill sld">ПРОДАДЕНИ</span> &nbsp;{len(df_sold_now)} обяви &mdash; {TODAY}</h3>{tbl}"""

    subject_parts = []
    if not df_new_only.empty:
        subject_parts.append(f"{len(df_new_only)} НОВИ")
    if not df_changed.empty:
        subject_parts.append(f"{len(df_changed)} ПРОМЯНА")
    if not df_sold_now.empty:
        subject_parts.append(f"{len(df_sold_now)} ПРОДАДЕНИ")

    # ── Агенциите (ERA, Home2U, Явлена) — същите секции с името на сайта ──
    agency_sections = ""
    for res in agency_results:
        name = res["name"]
        # Първоначалното зареждане (първи run / сменен филтър) не е "нови обяви"
        if not res["new"].empty and not res["bulk"]:
            tbl = to_html_cards(res["new"], "new")
            agency_sections += f"""<h3><span class="pill new">НОВИ · {name}</span> &nbsp;{len(res["new"])} обяви &mdash; {TODAY}</h3>{tbl}"""
            subject_parts.append(f"{len(res['new'])} НОВИ ({name})")
        if not res["changed"].empty:
            tbl = to_html_cards(res["changed"])
            agency_sections += f"""<h3><span class="pill chg">ПРОМЯНА В ЦЕНА · {name}</span> &nbsp;{len(res["changed"])} обяви &mdash; {TODAY}</h3>{tbl}"""
            subject_parts.append(f"{len(res['changed'])} ПРОМЯНА ({name})")
        if not res["sold"].empty:
            tbl = to_html_cards(res["sold"], "sold")
            agency_sections += f"""<h3><span class="pill sld">ПРОДАДЕНИ · {name}</span> &nbsp;{len(res["sold"])} обяви &mdash; {TODAY}</h3>{tbl}"""
            subject_parts.append(f"{len(res['sold'])} ПРОДАДЕНИ ({name})")

    subject = f"Имоти – {' · '.join(subject_parts)} – {TODAY}"

    email_html = f"""<html><head><meta charset="utf-8">{CSS}</head><body>
<div class="wrap">
  <div class="hdr">
    <h1>🏠 Имоти · сем. Кирилови</h1>
    <p>Автоматичен отчет · {NOW_STR}</p>
  </div>
  <div class="body">
    {new_section}{changed_section}{sold_section}{agency_sections}
    <p style="margin-top:8px;font-size:12px;color:#999">👆 Цъкни върху карта, за да отвориш обявата.</p>
    <p style="margin-top:24px;font-size:13px;color:#666">
      Общо уникални обяви в базата: <strong>{len(df_all)}</strong><br>
      Пълният списък е прикачен като Excel.
    </p>
  </div>
  <div class="ftr">Тук може да е вашият следващ ДОМ! 🏡</div>
</div>
</body></html>"""

    msg = MIMEMultipart()
    msg['From'] = SENDER_EMAIL
    msg['To'] = ", ".join(RECEIVERS)
    msg['Subject'] = subject
    msg.attach(MIMEText(email_html, "html", _charset="utf-8"))

    try:
        with open(excel_file, 'rb') as f:
            part = MIMEApplication(f.read(), Name=excel_file)
            part['Content-Disposition'] = f'attachment; filename="{excel_file}"'
            msg.attach(part)
    except Exception as attach_err:
        logger.error(f"Failed to attach Excel: {attach_err}")

    try:
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
        server.starttls()
        server.login(SENDER_EMAIL, SENDER_PASSWORD)
        server.send_message(msg)
        server.quit()
        logger.info("✔ Email sent")
    except Exception as smtp_err:
        logger.error(f"❌ Email error: {smtp_err}")
else:
    logger.info("No changes → email not sent")

logger.info("=== Script finished ===")
progress("Край")
