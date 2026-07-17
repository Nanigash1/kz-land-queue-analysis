#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Парсер лотов земельных участков с государственной площадки аукционов
sauda.e-qazyna.kz (Министерство финансов РК).

Это ДРУГАЯ система, чем реестр очередников на map.gov4c.kz/egkn:
  - egkn (соседняя папка egkn_queue_scraper) — бесплатная "живая очередь"
    на землю (ЛПХ/ИЖС), FIFO, без конкурса.
  - sauda.e-qazyna.kz — государственные ПЛАТНЫЕ аукционы/конкурсы по продаже
    или аренде земельных участков (и другого госимущества). Участок можно
    получить сразу, но за деньги и в конкурентной борьбе с другими
    участниками торгов.

Сайт server-rendered (обычные HTML-страницы со списком лотов и пагинацией),
отдельного JSON API у него нет, поэтому здесь используется разбор HTML
(BeautifulSoup), а не JSON REST, как в egkn-скрипте.

ВАЖНОЕ ОГРАНИЧЕНИЕ (проверено вручную перед написанием скрипта):
  площадь участка НЕ публикуется в структурированном виде ни в списке
  лотов, ни на странице лота. Характеристики лота (включая площадь)
  обычно лежат внутри прикреплённого PDF-документа (приказ/паспорт лота),
  который нужно было бы скачивать и распознавать отдельно — это НЕ делает
  этот скрипт. Соответственно, скрипт выгружает всё, что реально доступно
  структурированно: номер лота, полное описание/адрес (из которого обычно
  понятен район/город/квартал), регион, дата торгов, цена, статус и ссылка
  на лот — но НЕ площадь и не итоговую доступную площадь по региону.

Скрипт работает в 2 фазы:
  1) scrape — обходит все страницы списка лотов (категория "Земельный
     участок", статусы "принимаются заявки / ожидание начала / идут торги")
     и сохраняет найденные лоты в CSV (можно прерывать и продолжать).
  2) export — собирает итоговый Excel: список всех лотов + сводка по
     регионам (сколько сейчас открытых лотов земли в каждой области).

Подробности — см. README.md рядом со скриптом.
"""

import argparse
import csv
import os
import sys
import time
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed
from urllib.parse import urljoin

try:
    import truststore
    truststore.inject_into_ssl()
except ImportError:
    pass

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from bs4 import BeautifulSoup

# --------------------------------------------------------------------------
# Конфигурация
# --------------------------------------------------------------------------

BASE_URL = "https://sauda.e-qazyna.kz"
LIST_PATH = "/ru/list"

# Категории объекта (поле "objectType" в фильтре сайта). По умолчанию —
# только "Земельный участок". Можно добавить "LandAgricultural"
# (земли сельхозназначения), "HuntingLand" (охотугодья) и т.д.
OBJECT_TYPES = ["Land"]

# Статусы торгов, которые считаем "актуальными сейчас". Полный список см. в
# README. По умолчанию — всё, что ещё можно застать: приём заявок, ожидание
# начала, идут торги. Уже прошедшие/несостоявшиеся/отменённые НЕ включены,
# чтобы не тащить историю за все годы (её там на порядок больше).
STATUSES = ["ApplicationsAccept", "Pending", "Running"]

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
LOTS_CSV = os.path.join(SCRIPT_DIR, "sauda_land_lots.csv")
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "sauda_land_report.xlsx")

DEFAULT_WORKERS = 4
REQUEST_TIMEOUT = 30
MAX_RETRIES = 4
RETRY_BACKOFF = 1.5

# --------------------------------------------------------------------------
# HTTP-сессия
# --------------------------------------------------------------------------

_thread_local = threading.local()


def get_session():
    if not hasattr(_thread_local, "session"):
        s = requests.Session()
        retry = Retry(
            total=MAX_RETRIES,
            backoff_factor=RETRY_BACKOFF,
            status_forcelist=[429, 500, 502, 503, 504],
            allowed_methods=["GET"],
        )
        adapter = HTTPAdapter(max_retries=retry, pool_maxsize=20)
        s.mount("https://", adapter)
        s.mount("http://", adapter)
        s.headers.update({
            "User-Agent": "sauda-land-research-script/1.0 (personal data export)",
        })
        _thread_local.session = s
    return _thread_local.session


def build_list_params(page):
    params = []
    for ot in OBJECT_TYPES:
        params.append(("objectType", ot))
    for st in STATUSES:
        params.append(("searchStatus", st))
    params.append(("p", page))
    return params


def fetch_list_page(page):
    r = get_session().get(
        urljoin(BASE_URL, LIST_PATH),
        params=build_list_params(page),
        timeout=REQUEST_TIMEOUT,
    )
    r.raise_for_status()
    return r.text


def parse_last_page(html):
    soup = BeautifulSoup(html, "lxml")
    max_page = 1
    for a in soup.select("ul.sw-pagination a.page-link"):
        href = a.get("href", "")
        if "p=" in href:
            try:
                p = int(href.split("p=")[-1].split("&")[0])
                max_page = max(max_page, p)
            except ValueError:
                pass
    return max_page


def parse_lots(html):
    """Разбирает страницу списка, возвращает список словарей по одному лоту."""
    soup = BeautifulSoup(html, "lxml")
    lots = []
    for card in soup.select("div.d-none.d-sm-block > div.row"):
        a = card.select_one('a[href^="/ru/list/"]')
        if not a:
            continue
        href = a["href"]
        lot_num_el = card.select_one("span.badge-light")
        title_el = card.select_one(".name-trade-card a")
        date_el = card.select_one(".uil-stopwatch")
        region_el = card.select_one(".mdi-map-marker-outline")
        price_el = card.select_one(".din-500")
        status_el = card.select_one(".text-primary")

        lots.append({
            "lot_number": lot_num_el.get_text(strip=True) if lot_num_el else "",
            "title": title_el.get_text(strip=True) if title_el else "",
            "date": date_el.parent.get_text(strip=True) if date_el else "",
            "region": region_el.parent.get_text(strip=True) if region_el else "",
            "price": price_el.get_text(" ", strip=True) if price_el else "",
            "status": status_el.get_text(strip=True) if status_el else "",
            "url": urljoin(BASE_URL, href),
        })
    return lots


# --------------------------------------------------------------------------
# Фаза 1: scrape
# --------------------------------------------------------------------------

LOT_FIELDS = ["lot_number", "title", "date", "region", "price", "status", "url"]


def load_existing_urls():
    urls = set()
    if os.path.exists(LOTS_CSV):
        with open(LOTS_CSV, "r", encoding="utf-8-sig", newline="") as f:
            for row in csv.DictReader(f):
                urls.add(row["url"])
    return urls


def scrape(workers=DEFAULT_WORKERS):
    print("=== Фаза 1: сбор лотов земли с sauda.e-qazyna.kz ===")
    print(f"Категории: {OBJECT_TYPES}, статусы: {STATUSES}")

    first_html = fetch_list_page(1)
    last_page = parse_last_page(first_html)
    print(f"Всего страниц списка: {last_page}")

    existing_urls = load_existing_urls()
    print(f"Уже сохранено лотов ранее: {len(existing_urls)}")

    file_exists = os.path.exists(LOTS_CSV)
    out_f = open(LOTS_CSV, "a", encoding="utf-8-sig", newline="")
    writer = csv.DictWriter(out_f, fieldnames=LOT_FIELDS)
    if not file_exists:
        writer.writeheader()
    write_lock = threading.Lock()

    new_count = 0

    def handle_page(page, html=None):
        nonlocal new_count
        try:
            page_html = html if html is not None else fetch_list_page(page)
        except Exception as e:
            print(f"  [ошибка] страница {page}: {e}", file=sys.stderr)
            return 0
        lots = parse_lots(page_html)
        added = 0
        with write_lock:
            for lot in lots:
                if lot["url"] in existing_urls:
                    continue
                existing_urls.add(lot["url"])
                writer.writerow(lot)
                added += 1
            out_f.flush()
        return added

    new_count += handle_page(1, first_html)

    pages = list(range(2, last_page + 1))
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(handle_page, p): p for p in pages}
        done_n = 0
        for fut in as_completed(futures):
            new_count += fut.result()
            done_n += 1
            if done_n % 10 == 0 or done_n == len(pages):
                print(f"  ... {done_n}/{len(pages)} страниц обработано, новых лотов: {new_count}")

    out_f.close()
    print(f"Сбор завершён. Новых лотов добавлено: {new_count}, всего в файле: {len(existing_urls)}")


# --------------------------------------------------------------------------
# Фаза 2: export
# --------------------------------------------------------------------------

def export_excel():
    print("=== Фаза 2: сборка Excel-файла ===")
    try:
        import pandas as pd
    except ImportError:
        print("Требуется пакет pandas и openpyxl: pip install pandas openpyxl", file=sys.stderr)
        sys.exit(1)

    if not os.path.exists(LOTS_CSV):
        print("Нет данных — сначала выполните --phase scrape.", file=sys.stderr)
        sys.exit(1)

    df = pd.read_csv(LOTS_CSV, encoding="utf-8-sig", dtype=str)

    # цена: "₸ 135 040,00" -> 135040.00
    def parse_price(s):
        if not isinstance(s, str):
            return None
        digits = s.replace("₸", "").replace(" ", "").replace("\xa0", "").replace(",", ".")
        digits = "".join(ch for ch in digits if ch.isdigit() or ch == ".")
        try:
            return float(digits) if digits else None
        except ValueError:
            return None

    df["price_tenge"] = df["price"].map(parse_price)

    df = df.rename(columns={
        "lot_number": "Номер лота",
        "title": "Название / адрес лота",
        "date": "Дата и время торгов",
        "region": "Регион (область)",
        "price": "Цена (как на сайте)",
        "price_tenge": "Цена, тенге (число)",
        "status": "Статус",
        "url": "Ссылка на лот",
    })

    summary = (
        df.groupby("Регион (область)", dropna=False)
        .size()
        .reset_index(name="Количество лотов земли")
        .sort_values(by="Количество лотов земли", ascending=False)
        .reset_index(drop=True)
    )

    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Все лоты", index=False)
        summary.to_excel(writer, sheet_name="Сводка по регионам", index=False)

        for sheet_name, frame in (("Все лоты", df), ("Сводка по регионам", summary)):
            ws = writer.sheets[sheet_name]
            for i, col in enumerate(frame.columns, start=1):
                max_len = max([len(str(col))] + [len(str(v)) for v in frame[col].astype(str).values[:2000]])
                ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(max_len + 2, 60)
            ws.freeze_panes = "A2"

    print(f"Готово! Файл сохранён: {OUTPUT_XLSX}")
    print(f"Всего лотов: {len(df)}")


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Парсер лотов земли с аукционной площадки sauda.e-qazyna.kz"
    )
    parser.add_argument(
        "--phase", choices=["all", "scrape", "export"], default="all",
        help="Какую фазу выполнить (по умолчанию: all)",
    )
    parser.add_argument(
        "--workers", type=int, default=DEFAULT_WORKERS,
        help=f"Число параллельных запросов (по умолчанию {DEFAULT_WORKERS})",
    )
    args = parser.parse_args()

    started = time.time()

    if args.phase in ("all", "scrape"):
        scrape(workers=args.workers)
    if args.phase in ("all", "export"):
        export_excel()

    print(f"\nВремя выполнения: {time.time() - started:.1f} сек.")


if __name__ == "__main__":
    main()
