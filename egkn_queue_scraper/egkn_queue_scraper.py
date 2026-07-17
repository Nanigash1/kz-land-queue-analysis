#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Парсер реестра очередников на получение земельных участков с публичной
кадастровой карты Казахстана (map.gov4c.kz/egkn).

Сайт использует открытый (без авторизации) REST API:
  GET /egkn/rest/cabinet/regions?lang=ru&kato=<код_родителя>
      -> список дочерних административно-территориальных единиц (АТЕ)
         по классификатору КАТО (область -> район/город -> сельский округ/
         город -> село).
  GET /egkn/rest/cabinet/queue?lang=ru&pageNum=1&pageSize=1&kato=<код>&statusId=<id>
      -> {"count": N, "items": [...]}  — количество очередников,
         зарегистрированных ИМЕННО за этой АТЕ (без учёта детей).
  GET /egkn/rest/cabinet/queue-status?lang=ru
      -> справочник статусов очереди.

Скрипт работает в 3 последовательных, независимо возобновляемых фазы:
  1) build-tree   — обход всего дерева КАТО от Республики Казахстан вниз
                     до самого нижнего уровня (село / сельский округ / город).
  2) fetch-counts — для каждого узла дерева — запрос числа очередников СРАЗУ
                     по двум статусам: "В очереди" (ждут) и "Предоставлен ЗУ
                     в РК" (уже выдано, за всю историю системы).
  3) export       — сборка итогового Excel-файла с сохранением иерархии
                     (каждый уровень — отдельная колонка) и накопительных
                     сумм по под-уровням для обоих статусов.

Есть также отдельный режим --phase snapshot — полный повторный обход всех
узлов с записью результата (с сегодняшней датой) в queue_counts_history.csv.
Он не резюмируемый и не резюмируется — предназначен для периодического
запуска (например, раз в месяц), чтобы со временем накопить историю и
увидеть, как быстро в реальности движется очередь по каждому региону.

Все промежуточные результаты сохраняются в CSV, поэтому скрипт можно
прерывать (Ctrl+C) и запускать заново — он продолжит с того места,
где остановился, не отправляя повторные запросы за уже обработанные узлы.

Подробности использования — см. README.md рядом со скриптом.
"""

import argparse
import csv
import os
import sys
import time
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed

try:
    # На некоторых компьютерах (корпоративный антивирус/прокси с подменой
    # SSL-сертификатов) стандартный бандл сертификатов Python не содержит
    # локальный корневой сертификат, из-за чего requests падает с
    # CERTIFICATE_VERIFY_FAILED, хотя сам Windows и браузер сайту доверяют.
    # truststore заставляет Python проверять TLS через системное хранилище
    # сертификатов Windows (то же самое, которому доверяет ОС), исправляя
    # это без отключения проверки сертификатов.
    import truststore
    truststore.inject_into_ssl()
except ImportError:
    pass

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

# --------------------------------------------------------------------------
# Конфигурация
# --------------------------------------------------------------------------

BASE_URL = "https://map.gov4c.kz/egkn/rest/cabinet"
LANG = "ru"                 # "ru" или "kz"
ROOT_KATO = "000000000"     # корень дерева — Республика Казахстан

# Статусы очереди. Полный список: /cabinet/queue-status
#   1 - В очереди (активные, ждут своей очереди)
#   2 - Предоставлен ЗУ в РК (участок уже выдан)
#   3 - Снят с учета
#   4 - первоначальная загрузка
#   5 - Требуется уточнение
# Скрипт по каждой АТЕ считает сразу два числа: сколько СЕЙЧАС ждут (статус 1)
# и сколько было выдано за всю историю системы (статус 2). Дата самой выдачи
# система не хранит, поэтому "выдано" — это накопленный итог, а не число за
# конкретный год; соотношение выдано/(выдано+ждут) можно использовать как
# грубый индикатор того, где очередь исторически двигалась быстрее.
STATUS_WAITING = "1"
STATUS_GRANTED = "2"

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
TREE_CSV = os.path.join(SCRIPT_DIR, "ate_tree.csv")
TREE_EXPANDED_FILE = os.path.join(SCRIPT_DIR, "ate_tree_expanded.txt")
COUNTS_CSV = os.path.join(SCRIPT_DIR, "queue_counts.csv")
HISTORY_CSV = os.path.join(SCRIPT_DIR, "queue_counts_history.csv")
OUTPUT_XLSX = os.path.join(SCRIPT_DIR, "egkn_queue_report.xlsx")

DEFAULT_WORKERS = 6
REQUEST_TIMEOUT = 25
MAX_RETRIES = 4
RETRY_BACKOFF = 1.5

# --------------------------------------------------------------------------
# HTTP-сессия с повторными попытками
# --------------------------------------------------------------------------

_thread_local = threading.local()


def get_session():
    """Каждый рабочий поток получает свою requests.Session (переиспользование
    TCP-соединений + потокобезопасность)."""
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
            "User-Agent": "egkn-queue-research-script/1.0 (personal data export)",
            "Accept": "application/json",
        })
        _thread_local.session = s
    return _thread_local.session


def fetch_children(kato):
    """Возвращает список дочерних АТЕ для данного kato-кода."""
    url = f"{BASE_URL}/regions"
    params = {"lang": LANG, "kato": kato}
    r = get_session().get(url, params=params, timeout=REQUEST_TIMEOUT)
    r.raise_for_status()
    return r.json()


def fetch_queue_count(kato, status_id):
    """Возвращает количество очередников заданного статуса, зарегистрированных
    именно за этим kato (без учёта детей)."""
    url = f"{BASE_URL}/queue"
    params = {
        "lang": LANG,
        "pageNum": 1,
        "pageSize": 1,
        "kato": kato,
        "nameAndInitials": "",
        "statusId": status_id,
        "queueNum": "",
    }
    r = get_session().get(url, params=params, timeout=REQUEST_TIMEOUT)
    r.raise_for_status()
    data = r.json()
    return data.get("count", 0)


def fetch_queue_counts_both(kato):
    """Одновременно возвращает (сколько ждут, сколько уже выдано) для kato."""
    waiting = fetch_queue_count(kato, STATUS_WAITING)
    granted = fetch_queue_count(kato, STATUS_GRANTED)
    return waiting, granted


# --------------------------------------------------------------------------
# Фаза 1: построение дерева КАТО
# --------------------------------------------------------------------------

TREE_FIELDS = ["kato", "name", "parent_kato", "level", "is_leaf"]


def load_existing_tree():
    """Читает уже накопленное дерево (для возобновления)."""
    nodes = {}  # kato -> row dict
    if os.path.exists(TREE_CSV):
        with open(TREE_CSV, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                nodes[row["kato"]] = row
    return nodes


def load_expanded_set():
    if os.path.exists(TREE_EXPANDED_FILE):
        with open(TREE_EXPANDED_FILE, "r", encoding="utf-8") as f:
            return set(line.strip() for line in f if line.strip())
    return set()


def build_tree(workers=DEFAULT_WORKERS, rebuild=False):
    print("=== Фаза 1: построение дерева административно-территориальных единиц (КАТО) ===")

    if rebuild:
        for path in (TREE_CSV, TREE_EXPANDED_FILE):
            if os.path.exists(path):
                os.remove(path)

    nodes = load_existing_tree()
    expanded = load_expanded_set()

    tree_file_exists = os.path.exists(TREE_CSV)
    tree_f = open(TREE_CSV, "a", encoding="utf-8-sig", newline="")
    tree_writer = csv.DictWriter(tree_f, fieldnames=TREE_FIELDS)
    if not tree_file_exists:
        tree_writer.writeheader()

    expanded_f = open(TREE_EXPANDED_FILE, "a", encoding="utf-8")

    write_lock = threading.Lock()

    def add_node(kato, name, parent_kato, level, is_leaf):
        if kato in nodes:
            return
        row = {
            "kato": kato,
            "name": name,
            "parent_kato": parent_kato or "",
            "level": level,
            "is_leaf": "1" if is_leaf else "0",
        }
        nodes[kato] = row
        with write_lock:
            tree_writer.writerow(row)
            tree_f.flush()

    def mark_expanded(kato):
        expanded.add(kato)
        with write_lock:
            expanded_f.write(kato + "\n")
            expanded_f.flush()

    # начальный корень
    if ROOT_KATO not in nodes:
        add_node(ROOT_KATO, "Республика Казахстан", None, 0, False)

    # обход в ширину: на каждом уровне параллельно раскрываем все ещё
    # не раскрытые нелистовые узлы этого уровня
    processed_count = len(nodes)
    print(f"Уже в дереве узлов: {processed_count}")

    while True:
        # узлы, которые нужно раскрыть (не листья и ещё не раскрыты)
        to_expand = [
            kato for kato, row in nodes.items()
            if row.get("is_leaf") in ("0", False, 0) and kato not in expanded
        ]
        # корень тоже требует раскрытия при первом проходе
        if not to_expand:
            break

        print(f"Раскрываем {len(to_expand)} узлов...")

        def worker(kato):
            try:
                children = fetch_children(kato)
            except Exception as e:
                print(f"  [ошибка] regions(kato={kato}): {e}", file=sys.stderr)
                return kato, None
            return kato, children

        with ThreadPoolExecutor(max_workers=workers) as pool:
            futures = {pool.submit(worker, kato): kato for kato in to_expand}
            done_n = 0
            for fut in as_completed(futures):
                kato, children = fut.result()
                done_n += 1
                if children is None:
                    # не раскрываем при ошибке — попробуем в следующем запуске скрипта
                    continue
                parent_level = int(nodes[kato]["level"])
                for child in children:
                    add_node(
                        child["kato"],
                        child["name"],
                        kato,
                        parent_level + 1,
                        child.get("isLeaf", False),
                    )
                mark_expanded(kato)
                if done_n % 50 == 0 or done_n == len(to_expand):
                    print(f"  ... {done_n}/{len(to_expand)} раскрыто, всего узлов в дереве: {len(nodes)}")

    tree_f.close()
    expanded_f.close()
    print(f"Дерево построено. Всего узлов: {len(nodes)}")
    return nodes


# --------------------------------------------------------------------------
# Фаза 2: подсчёт очередников по каждому узлу
# --------------------------------------------------------------------------

COUNTS_FIELDS = ["kato", "queue_count_waiting", "queue_count_granted"]


def _migrate_old_counts_file_if_needed():
    """Более ранняя версия скрипта писала queue_counts.csv с одной колонкой
    queue_count (только статус "В очереди"). Если находим такой файл —
    откладываем его в сторону и начинаем заново с новой схемой (двух статусов),
    а не пытаемся молча угадывать недостающую колонку."""
    if not os.path.exists(COUNTS_CSV):
        return
    with open(COUNTS_CSV, "r", encoding="utf-8-sig", newline="") as f:
        header = next(csv.reader(f), [])
    if header != COUNTS_FIELDS:
        backup_path = COUNTS_CSV + ".v1_backup.csv"
        print(f"Обнаружен queue_counts.csv старого формата — переношу в {backup_path} "
              f"и пересчитываю с нуля (нужно добавить колонку 'уже выдано').")
        os.replace(COUNTS_CSV, backup_path)


def load_existing_counts():
    done = {}
    if os.path.exists(COUNTS_CSV):
        with open(COUNTS_CSV, "r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            for row in reader:
                done[row["kato"]] = row
    return done


def fetch_counts(workers=DEFAULT_WORKERS):
    print("=== Фаза 2: подсчёт очередников по каждой АТЕ (ждут + уже выдано) ===")
    if not os.path.exists(TREE_CSV):
        print("Сначала нужно построить дерево (--phase build-tree или без аргументов).", file=sys.stderr)
        sys.exit(1)

    _migrate_old_counts_file_if_needed()

    with open(TREE_CSV, "r", encoding="utf-8-sig", newline="") as f:
        all_nodes = list(csv.DictReader(f))

    done = load_existing_counts()
    todo = [row for row in all_nodes if row["kato"] not in done]

    print(f"Всего узлов: {len(all_nodes)}, уже посчитано: {len(done)}, осталось: {len(todo)}")
    if not todo:
        return

    counts_file_exists = os.path.exists(COUNTS_CSV)
    counts_f = open(COUNTS_CSV, "a", encoding="utf-8-sig", newline="")
    counts_writer = csv.DictWriter(counts_f, fieldnames=COUNTS_FIELDS)
    if not counts_file_exists:
        counts_writer.writeheader()
    write_lock = threading.Lock()

    def worker(row):
        kato = row["kato"]
        try:
            waiting, granted = fetch_queue_counts_both(kato)
        except Exception as e:
            print(f"  [ошибка] queue(kato={kato}): {e}", file=sys.stderr)
            return None
        return kato, waiting, granted

    processed = 0
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(worker, row): row for row in todo}
        for fut in as_completed(futures):
            result = fut.result()
            processed += 1
            if result is None:
                continue
            kato, waiting, granted = result
            with write_lock:
                counts_writer.writerow({
                    "kato": kato,
                    "queue_count_waiting": waiting,
                    "queue_count_granted": granted,
                })
                counts_f.flush()
            if processed % 100 == 0 or processed == len(todo):
                print(f"  ... {processed}/{len(todo)} узлов обработано")

    counts_f.close()
    print("Подсчёт очередников завершён.")


# --------------------------------------------------------------------------
# Фаза "snapshot": периодический замер для мониторинга динамики во времени
# --------------------------------------------------------------------------

HISTORY_FIELDS = ["snapshot_date", "kato", "queue_count_waiting", "queue_count_granted"]


def snapshot(workers=DEFAULT_WORKERS):
    """Полный (не резюмируемый) повторный обход всех узлов дерева и запись
    результата с сегодняшней датой в queue_counts_history.csv. Предназначено
    для периодического запуска (например, раз в месяц через Планировщик
    заданий Windows) — так со временем накапливается история изменений
    очереди по каждой АТЕ, по которой уже можно судить о реальной скорости
    её движения."""
    print("=== Снимок для мониторинга: полный повторный подсчёт по всем узлам ===")
    if not os.path.exists(TREE_CSV):
        print("Сначала нужно построить дерево (--phase build-tree).", file=sys.stderr)
        sys.exit(1)

    with open(TREE_CSV, "r", encoding="utf-8-sig", newline="") as f:
        all_nodes = list(csv.DictReader(f))

    snapshot_date = time.strftime("%Y-%m-%d")

    history_file_exists = os.path.exists(HISTORY_CSV)
    history_f = open(HISTORY_CSV, "a", encoding="utf-8-sig", newline="")
    history_writer = csv.DictWriter(history_f, fieldnames=HISTORY_FIELDS)
    if not history_file_exists:
        history_writer.writeheader()
    write_lock = threading.Lock()

    def worker(row):
        kato = row["kato"]
        try:
            waiting, granted = fetch_queue_counts_both(kato)
        except Exception as e:
            print(f"  [ошибка] queue(kato={kato}): {e}", file=sys.stderr)
            return None
        return kato, waiting, granted

    processed = 0
    with ThreadPoolExecutor(max_workers=workers) as pool:
        futures = {pool.submit(worker, row): row for row in all_nodes}
        for fut in as_completed(futures):
            result = fut.result()
            processed += 1
            if result is None:
                continue
            kato, waiting, granted = result
            with write_lock:
                history_writer.writerow({
                    "snapshot_date": snapshot_date,
                    "kato": kato,
                    "queue_count_waiting": waiting,
                    "queue_count_granted": granted,
                })
                history_f.flush()
            if processed % 200 == 0 or processed == len(all_nodes):
                print(f"  ... {processed}/{len(all_nodes)} узлов обработано")

    history_f.close()
    print(f"Снимок за {snapshot_date} записан в {HISTORY_CSV}")


# --------------------------------------------------------------------------
# Фаза 3: экспорт в Excel
# --------------------------------------------------------------------------

def export_excel():
    print("=== Фаза 3: сборка итогового Excel-файла ===")
    try:
        import pandas as pd
    except ImportError:
        print("Требуется пакет pandas и openpyxl: pip install pandas openpyxl", file=sys.stderr)
        sys.exit(1)

    if not os.path.exists(TREE_CSV) or not os.path.exists(COUNTS_CSV):
        print("Нет данных для экспорта — сначала выполните build-tree и fetch-counts.", file=sys.stderr)
        sys.exit(1)

    tree_df = pd.read_csv(TREE_CSV, encoding="utf-8-sig", dtype=str)
    counts_df = pd.read_csv(COUNTS_CSV, encoding="utf-8-sig", dtype=str)
    for col in ("queue_count_waiting", "queue_count_granted"):
        counts_df[col] = pd.to_numeric(counts_df[col], errors="coerce").fillna(0).astype(int)

    df = tree_df.merge(counts_df, on="kato", how="left")
    for col in ("queue_count_waiting", "queue_count_granted"):
        df[col] = df[col].fillna(0).astype(int)
    df["level"] = df["level"].astype(int)

    # --- строим структуры в памяти для накопительных сумм по под-дереву ---
    nodes_by_kato = {row.kato: row for row in df.itertuples()}
    children_map = {}
    for row in df.itertuples():
        parent = row.parent_kato if isinstance(row.parent_kato, str) and row.parent_kato else None
        if parent:
            children_map.setdefault(parent, []).append(row.kato)

    def make_cumulative(field):
        cumulative = {}

        def compute(kato):
            if kato in cumulative:
                return cumulative[kato]
            total = getattr(nodes_by_kato[kato], field)
            for child_kato in children_map.get(kato, []):
                total += compute(child_kato)
            cumulative[kato] = total
            return total

        for kato in df["kato"]:
            compute(kato)
        return cumulative

    sys.setrecursionlimit(10000)
    df["queue_count_waiting_cumulative"] = df["kato"].map(make_cumulative("queue_count_waiting"))
    df["queue_count_granted_cumulative"] = df["kato"].map(make_cumulative("queue_count_granted"))
    denom = (df["queue_count_waiting_cumulative"] + df["queue_count_granted_cumulative"]).astype(float)
    denom = denom.replace(0, float("nan"))
    df["granted_ratio_cumulative"] = (df["queue_count_granted_cumulative"].astype(float) / denom * 100).round(1)

    # --- разворачиваем иерархию имён по уровням в отдельные колонки ---
    name_by_kato = dict(zip(df["kato"], df["name"]))
    parent_by_kato = dict(zip(df["kato"], df["parent_kato"]))

    max_level = int(df["level"].max())

    def ancestor_names(kato):
        path = [None] * (max_level + 1)
        cur = kato
        while cur and cur in name_by_kato:
            lvl = int(nodes_by_kato[cur].level)
            path[lvl] = name_by_kato[cur]
            parent = parent_by_kato.get(cur)
            if not parent or parent == cur:
                break
            cur = parent
        return path

    level_cols = [f"Уровень {i}" for i in range(1, max_level + 1)]
    path_rows = []
    for kato in df["kato"]:
        path = ancestor_names(kato)
        path_rows.append(path[1:max_level + 1])  # пропускаем уровень 0 (Республика Казахстан)

    path_df = pd.DataFrame(path_rows, columns=level_cols, index=df.index)
    result = pd.concat([path_df, df[[
        "name", "level", "kato", "parent_kato", "is_leaf",
        "queue_count_waiting", "queue_count_waiting_cumulative",
        "queue_count_granted", "queue_count_granted_cumulative",
        "granted_ratio_cumulative",
    ]]], axis=1)

    result = result.rename(columns={
        "name": "Название узла",
        "level": "Уровень (номер)",
        "kato": "Код КАТО",
        "parent_kato": "Код КАТО родителя",
        "is_leaf": "Конечный узел (без потомков)",
        "queue_count_waiting": "Ждут (только этот пункт)",
        "queue_count_waiting_cumulative": "Ждут (этот пункт + все под-уровни)",
        "queue_count_granted": "Уже выдано (только этот пункт, вся история)",
        "queue_count_granted_cumulative": "Уже выдано (этот пункт + все под-уровни, вся история)",
        "granted_ratio_cumulative": "% выдано от (выдано+ждут), этот пункт+под-уровни",
    })
    result["Конечный узел (без потомков)"] = result["Конечный узел (без потомков)"].map(
        {"1": "Да", "0": "Нет", 1: "Да", 0: "Нет"}
    )

    result = result[result["Уровень (номер)"] > 0].reset_index(drop=True)

    leaf_df = result[result["Конечный узел (без потомков)"] == "Да"].copy()
    leaf_df = leaf_df.sort_values(by="Ждут (только этот пункт)", ascending=True)

    with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
        result.to_excel(writer, sheet_name="Все уровни", index=False)
        leaf_df.to_excel(writer, sheet_name="Нас. пункты (сорт. по очереди)", index=False)

        for sheet_name, frame in (
            ("Все уровни", result),
            ("Нас. пункты (сорт. по очереди)", leaf_df),
        ):
            ws = writer.sheets[sheet_name]
            for i, col in enumerate(frame.columns, start=1):
                max_len = max([len(str(col))] + [len(str(v)) for v in frame[col].astype(str).values[:2000]])
                ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(max_len + 2, 45)
            ws.freeze_panes = "A2"

    print(f"Готово! Файл сохранён: {OUTPUT_XLSX}")
    print(f"Всего строк (АТЕ всех уровней): {len(result)}")
    print(f"Из них конечных населённых пунктов: {len(leaf_df)}")


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Парсер реестра очередников на землю с map.gov4c.kz/egkn"
    )
    parser.add_argument(
        "--phase",
        choices=["all", "build-tree", "fetch-counts", "export", "snapshot"],
        default="all",
        help="Какую фазу выполнить (по умолчанию: all — build-tree + fetch-counts + export). "
             "'snapshot' — отдельный режим для периодического мониторинга, см. README.",
    )
    parser.add_argument(
        "--workers", type=int, default=DEFAULT_WORKERS,
        help=f"Число параллельных запросов (по умолчанию {DEFAULT_WORKERS}). "
             "Не ставьте слишком много — это публичный госсервер.",
    )
    parser.add_argument(
        "--rebuild-tree", action="store_true",
        help="Стереть и заново построить дерево КАТО (обычно не нужно)",
    )
    args = parser.parse_args()

    started = time.time()

    if args.phase in ("all", "build-tree"):
        build_tree(workers=args.workers, rebuild=args.rebuild_tree)
    if args.phase in ("all", "fetch-counts"):
        fetch_counts(workers=args.workers)
    if args.phase in ("all", "export"):
        export_excel()
    if args.phase == "snapshot":
        snapshot(workers=args.workers)

    print(f"\nВремя выполнения: {time.time() - started:.1f} сек.")


if __name__ == "__main__":
    main()
