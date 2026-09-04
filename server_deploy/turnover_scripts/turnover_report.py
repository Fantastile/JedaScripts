import requests
import pandas as pd
import os
import re
import time
from dotenv import load_dotenv
from datetime import datetime, timezone, timedelta

# ==========================================
# 1. ИНИЦИАЛИЗАЦИЯ И НАСТРОЙКИ
# ==========================================
print("=" * 60)
print("[СТАРТ] Отчет по оборачиваемости")
print("=" * 60)

# Абсолютный путь к корню репозитория (на уровень выше папки со скриптом),
# чтобы keys.env и папка с отчетом находились независимо от рабочей директории запуска
REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

print("[1/10] Загрузка настроек и ключей из keys.env...")
load_dotenv(os.path.join(REPO_ROOT, 'keys.env'))
CLIENT_ID = os.getenv("CLIENT_ID")
API_KEY = os.getenv("API_KEY")
LOGIN = os.getenv("LOGIN")
PASSWORD = os.getenv("PASSWORD")
print(f"[1/10] Ключи загружены (CLIENT_ID: {'есть' if CLIENT_ID else 'ОТСУТСТВУЕТ'}, "
      f"API_KEY: {'есть' if API_KEY else 'ОТСУТСТВУЕТ'}, "
      f"LOGIN: {'есть' if LOGIN else 'ОТСУТСТВУЕТ'})")

OZON_BASE_URL = "https://api-seller.ozon.ru"
URL_PRODUCT_LIST = '/v3/product/list'
URL_PRODUCT_INFO_LIST = '/v3/product/info/list'
URL_STOCK_ON_WAREHOUSES = '/v2/analytics/stock_on_warehouses'
URL_INFO_FBO = '/v3/posting/fbo/list'


def ozon_post(client_id: str, api_key: str, path: str, payload: dict, max_retries: int = 5) -> dict:
    headers = {
        "Client-Id": client_id,
        "Api-Key": api_key,
        "Content-Type": "application/json",
    }
    url = f"{OZON_BASE_URL}{path}"
    for attempt in range(1, max_retries + 1):
        resp = requests.post(url, headers=headers, json=payload)
        if resp.status_code == 429 and attempt < max_retries:
            wait_seconds = attempt * 2  # 2, 4, 6, 8 c — Ozon отдает лимит "запросов в секунду"
            print(f"    [!] 429 Too Many Requests на {path}, жду {wait_seconds} с и пробую снова "
                  f"(попытка {attempt}/{max_retries})...")
            time.sleep(wait_seconds)
            continue
        if not resp.ok:
            print(f"\n[!!!] Ошибка Ozon API на пути {path}")
            print(f"Статус-код: {resp.status_code}")
            print(f"Ответ сервера: {resp.text}")
            print("-" * 40)
        resp.raise_for_status()
        return resp.json()


def post_1C(login: str, password: str):
    headers = {
        "Content-Type": "application/json",
    }
    url = "http://ts.jedatools.ru:8080/UT11_Jeda/hs/service/get_stock/"
    print(f"[API >>] GET {url}")
    resp = requests.get(url, headers=headers, auth=(login, password))
    resp.raise_for_status()
    print(f"[API <<] 1C -> статус {resp.status_code}")
    return resp.json()


def clean_offer_id(raw_id: str) -> str:
    """Схлопывает размерные/вариантные суффиксы артикула в один базовый артикул
    (например AB-123-42, AB-123-XL -> AB-123) — та же логика, что в
    grouped_scripts/weeks_groups_report.py, чтобы отчет об оборачиваемости
    группировал разные размеры одного товара в одну строку."""
    if not raw_id:
        return ""
    pattern = r'-(\d+[A-Za-z]+|[A-Za-z]+|\d{2})$'
    return re.sub(pattern, '', raw_id)


def read_manual_report_columns(path, usecols, header_markers, column_names, sheet_name=0, header_search_rows=10):
    """Читает несколько колонок вручную скачанного Ozon-отчета по буквам столбцов.

    Устойчиво к двум проблемам, реально встреченным в файлах из личного кабинета Ozon:
      1) engine="calamine" вместо openpyxl по умолчанию — не валидирует строго по схеме
         OOXML, поэтому переживает файлы с невалидными атрибутами (например numFmtID
         вместо numFmtId, border style="none"), которые Excel открывает нормально,
         а openpyxl — падает с "could not read stylesheet".
      2) Количество строк шапки над данными у Ozon плавает (то 1 строка, то 3-4 —
         с доп. пояснениями), поэтому строка начала данных ищется по факту наличия
         ожидаемого текста заголовка (header_markers) в каждой колонке, а не по
         фиксированному номеру строки.

    Если в файле в принципе меньше колонок, чем нужные буквы (например, скачали не
    тот вариант отчета на странице Ozon) — падаем с понятным сообщением, а не сырым
    pandas ParserError."""
    try:
        raw = pd.read_excel(path, sheet_name=sheet_name, usecols=usecols, engine="calamine", header=None)
    except Exception as exc:
        print(f"\n[!!!] Не удалось прочитать колонки '{usecols}' из файла {os.path.basename(path)}.")
        print("      Похоже, это не тот отчет/вкладка на странице Ozon (структура файла не совпадает "
              "с ожидаемой) — перескачайте отчет заново по тем же шагам, что и раньше.")
        print(f"      Техническая причина: {exc}")
        raise SystemExit(1)

    data_start_row = 0
    for col_idx, marker in enumerate(header_markers):
        for row_idx in range(min(header_search_rows, len(raw))):
            cell_value = raw.iat[row_idx, col_idx]
            if isinstance(cell_value, str) and marker in cell_value:
                data_start_row = max(data_start_row, row_idx + 1)
                break

    df = raw.iloc[data_start_row:].reset_index(drop=True)
    df.columns = column_names
    return df


# ==========================================
# 2. СПИСОК АРТИКУЛОВ ИЗ OZON
# ==========================================
print("[2/10] Запрос списка товаров из Ozon (постранично)...")
offer_ids = []
payload = {"filter": {"visibility": "ALL"}, "last_id": "", "limit": 1000}
page = 0
while True:
    page += 1
    result = ozon_post(CLIENT_ID, API_KEY, URL_PRODUCT_LIST, payload)
    items = result.get('result', {}).get('items', [])
    offer_ids += [item['offer_id'] for item in items if item.get('offer_id')]
    print(f"  [Ozon] Страница {page}: получено {len(items)} товаров (всего: {len(offer_ids)})")

    last_id = result.get('result', {}).get('last_id', '')
    if last_id and len(items) == payload['limit']:
        payload['last_id'] = last_id
    else:
        break

print(f"[2/10] Итого артикулов из Ozon: {len(offer_ids)}")

# ==========================================
# 3. НАЗВАНИЯ ТОВАРОВ ИЗ OZON
# ==========================================
print("[3/10] Запрос названий карточек товаров из Ozon (пачками)...")
ozon_names_map = {}
BATCH_SIZE = 500
for i in range(0, len(offer_ids), BATCH_SIZE):
    batch = offer_ids[i:i + BATCH_SIZE]
    result = ozon_post(CLIENT_ID, API_KEY, URL_PRODUCT_INFO_LIST, {"offer_id": batch})
    items = result.get('items', [])
    for item in items:
        offer_id = item.get('offer_id')
        if offer_id:
            ozon_names_map[offer_id] = item.get('name', '')
    print(f"  [Ozon] Пачка {i // BATCH_SIZE + 1}: получено {len(items)} названий (всего: {len(ozon_names_map)})")

print(f"[3/10] Получено названий: {len(ozon_names_map)} из {len(offer_ids)} артикулов.")

# ==========================================
# 4. ТЕКУЩИЙ ОСТАТОК НА СКЛАДАХ FBO
# ==========================================
# Метод /v4/product/info/stocks отдает остатки только по FBS/rFBS схеме,
# для FBO официальная документация Ozon указывает отдельный отчет по складам:
# /v2/analytics/stock_on_warehouses (строка на каждый склад, суммируем по артикулу).
print("[4/10] Запрос текущих остатков FBO по складам (постранично)...")
stock_fbo_map = {}
offset = 0
limit = 1000
page = 0
while True:
    page += 1
    result = ozon_post(CLIENT_ID, API_KEY, URL_STOCK_ON_WAREHOUSES,
                        {"limit": limit, "offset": offset, "warehouse_type": "ALL"})
    warehouse_rows = result.get('result', {}).get('rows', [])
    for wr in warehouse_rows:
        item_code = wr.get('item_code')
        if not item_code:
            continue
        on_hand = wr.get('free_to_sell_amount', 0) + wr.get('reserved_amount', 0)
        stock_fbo_map[item_code] = stock_fbo_map.get(item_code, 0) + on_hand
    print(f"  [Ozon] Страница {page}: получено {len(warehouse_rows)} строк по складам")

    if len(warehouse_rows) < limit:
        break
    offset += limit

print(f"[4/10] Текущий остаток FBO получен для {len(stock_fbo_map)} артикулов.")

# ==========================================
# 5. ПЕРИОД ОТЧЕТА (7 ДНЕЙ) И ЗАКАЗЫ FBO ЗА 28 ДНЕЙ
# ==========================================
# Сам отчет по-прежнему привязан к последней неделе (period_start_msk/period_end_msk
# — от них берутся даты в названиях колонок "Цена Озон"/"На какое кол-во дней
# хватит" и имя файла). А вот заказы FBO собираем отдельным, более широким окном —
# 28 дней, а не 7: это важно для формулы "На какое кол-во дней хватит товара"
# (Остаток / (Заказы / 28)), которая делит именно на 28, так что окно заказов
# должно быть 28-дневным, иначе результат искажается в разы.
print("[5/10] Расчет границ последней недели и последних 28 дней (МСК)...")
tz_moscow = timezone(timedelta(hours=3))

# ВРЕМЕННО НА ПЕРИОД РАЗРАБОТКИ: фиксированный период 22.07-30.07, чтобы совпадать
# с датой примера отчета о платном хранении (см. раздел 6). Убрать после отладки
# и вернуть расчет недели, заканчивающейся сегодняшним днем (днем запуска скрипта).
DEV_FIXED_PERIOD = False
if DEV_FIXED_PERIOD:
    period_start_msk = datetime(2026, 7, 22, tzinfo=tz_moscow)
    period_end_msk = datetime(2026, 7, 30, tzinfo=tz_moscow)
else:
    now_msk = datetime.now(tz_moscow)
    # Неделя заканчивается сегодняшним днем (когда запущен скрипт), а не вчерашним —
    # т.е. включает сегодня как последний, пусть и еще не полностью прошедший, день.
    period_end_msk = now_msk.replace(hour=0, minute=0, second=0, microsecond=0)
    period_start_msk = period_end_msk - timedelta(days=6)

orders_period_start_msk = period_end_msk - timedelta(days=27)
orders_since = orders_period_start_msk.strftime('%Y-%m-%dT00:00:00+03:00')
orders_to = period_end_msk.strftime('%Y-%m-%dT23:59:59+03:00')
print(f"[5/10] Период отчета (неделя): {period_start_msk.date()} .. {period_end_msk.date()}")
print(f"[5/10] Окно заказов FBO (28 дней): {orders_since} .. {orders_to}")

orders_last_period_map = {}


def collect_period_orders(path: str, label: str):
    orders_payload = {"filter": {"since": orders_since, "to": orders_to}, "limit": 100}
    page = 0
    while True:
        page += 1
        result = ozon_post(CLIENT_ID, API_KEY, path, orders_payload)
        postings = result.get('postings', [])
        for posting in postings:
            for product in posting.get('products', []):
                offer_id = product.get('offer_id')
                if not offer_id:
                    continue
                orders_last_period_map[offer_id] = orders_last_period_map.get(offer_id, 0) + product.get('quantity', 0)
        print(f"  [{label}] Страница {page}: получено {len(postings)} отправлений")

        has_next = result.get('has_next', False)
        cursor = result.get('cursor', '')
        if has_next and cursor:
            orders_payload['cursor'] = cursor
        else:
            break


print("[5/10] Запрос отправлений FBO за последние 28 дней...")
collect_period_orders(URL_INFO_FBO, "FBO")

print(f"[5/10] Заказы за последние 28 дней (FBO) посчитаны для {len(orders_last_period_map)} артикулов.")

# ==========================================
# 6. СТОИМОСТЬ РАЗМЕЩЕНИЯ (РУЧНАЯ ВЫГРУЗКА ИЗ OZON)
# ==========================================
# Ozon не отдает данные о платном хранении через публичный Seller API (проверено:
# ни /v4/product/info/stocks, ни /v1/analytics/stocks, ни /v1/analytics/manage/stocks
# такого поля не содержат/не существуют). Поэтому отчет "Стоимость размещения по
# товарам на складе Ozon" скачивается вручную из личного кабинета Ozon и кладется
# в reports_turnover_input/ перед запуском скрипта. Берем из него колонки
# D (Артикул, ключ сопоставления), H, R, T и U.
#
# ВНИМАНИЕ: 25.08.2026 Ozon поменял структуру этого отчета — раньше "штуки"/"дни"
# были в колонках P/R с заголовками "Платно, шт"/"Дней до первой платности", теперь
# это колонки R/T с заголовками "Вынужденное размещение, шт"/"Дней до начала
# вынужденного размещения" (наши собственные названия колонок в итоговом отчете не
# меняем — "Платное хранение"/"Дней до платного хранения" остаются как были).
# Если Ozon снова поменяет раскладку — искать по этому же принципу заново.
# Колонка U ("Дата начала вынужденного размещения") используется только для
# помесячного прогноза платности на втором листе отчета (см. раздел 9.5) — точная
# календарная дата удобнее для распределения по месяцам, чем "Дней до...".
print("[6/10] Поиск отчета о стоимости размещения (ручная выгрузка из Ozon)...")
manual_reports_dir = os.path.join(REPO_ROOT, "reports_turnover_input")
os.makedirs(manual_reports_dir, exist_ok=True)

storage_report_candidates = sorted(
    (f for f in os.listdir(manual_reports_dir)
     if "Стоимость размещения" in f and f.endswith(".xlsx") and not f.startswith("~$")),
    key=lambda f: os.path.getmtime(os.path.join(manual_reports_dir, f)),
)

storage_map = {}
if not storage_report_candidates:
    print(f"[!!!] Не найден отчет 'Стоимость размещения по товарам на складе Ozon' в папке {manual_reports_dir}.")
    print("      Скачайте отчет из личного кабинета Ozon и положите файл в эту папку, затем запустите скрипт снова.")
    print("      Колонки платного хранения будут заполнены нулями.")
else:
    storage_report_filename = storage_report_candidates[-1]
    storage_report_path = os.path.join(manual_reports_dir, storage_report_filename)
    print(f"[6/10] Использую файл: {storage_report_filename}")

    storage_df = read_manual_report_columns(
        storage_report_path,
        usecols="D,H,R,T,U",
        header_markers=["Артикул", "Прогноз стоимости размещения", "Вынужденное размещение, шт",
                         "Дней до начала вынужденного размещения", "Дата начала вынужденного размещения"],
        column_names=["Артикул", "Прогноз размещения до конца месяца", "Платное хранение",
                      "Дней до платного хранения", "Дата начала платного хранения"],
    )
    storage_df[["Прогноз размещения до конца месяца", "Платное хранение", "Дней до платного хранения"]] = (
        storage_df[["Прогноз размещения до конца месяца", "Платное хранение", "Дней до платного хранения"]].fillna(0)
    )
    for _, storage_row in storage_df.iterrows():
        storage_map[str(storage_row["Артикул"])] = {
            "Прогноз размещения до конца месяца": storage_row["Прогноз размещения до конца месяца"],
            "Платное хранение": storage_row["Платное хранение"],
            "Дней до платного хранения": storage_row["Дней до платного хранения"],
            "Дата начала платного хранения": storage_row["Дата начала платного хранения"],
        }
    print(f"[6/10] Загружено {len(storage_map)} позиций из отчета о размещении.")

# ==========================================
# 7. ЦЕНЫ OZON (РУЧНАЯ ВЫГРУЗКА ШАБЛОНА ДЛЯ ОБНОВЛЕНИЯ ЦЕН)
# ==========================================
# Аналогично отчету о размещении: файл "Шаблон для обновления цен_ДД.ММ.ГГ.xlsx"
# скачивается вручную из личного кабинета Ozon и кладется в reports_turnover_input/.
# Берем колонку A (Артикул, ключ сопоставления) и S (Цена с учетом акции или
# стратегии, руб. — фактическая цена на Ozon).
price_start_col = f"Цена Озон {period_start_msk.strftime('%d.%m')}"
price_end_col = f"Цена Озон {period_end_msk.strftime('%d.%m')}"
days_left_start_col = f"На какое кол-во дней хватит товара {period_start_msk.strftime('%d.%m')}"
days_left_end_col = f"На какое кол-во дней хватит товара {period_end_msk.strftime('%d.%m')}"

print("[7/10] Поиск шаблона цен (ручная выгрузка из Ozon)...")
price_report_candidates = sorted(
    (f for f in os.listdir(manual_reports_dir)
     if "Шаблон для обновления цен" in f and f.endswith(".xlsx") and not f.startswith("~$")),
    key=lambda f: os.path.getmtime(os.path.join(manual_reports_dir, f)),
)

price_map = {}
if not price_report_candidates:
    print(f"[!!!] Не найден файл 'Шаблон для обновления цен' в папке {manual_reports_dir}.")
    print(f"      Скачайте актуальный шаблон цен из личного кабинета Ozon и положите файл в эту папку.")
    print(f"      Колонка '{price_end_col}' будет заполнена нулями.")
else:
    price_report_filename = price_report_candidates[-1]
    price_report_path = os.path.join(manual_reports_dir, price_report_filename)
    print(f"[7/10] Использую файл: {price_report_filename}")

    price_df = read_manual_report_columns(
        price_report_path,
        usecols="A,S",
        header_markers=["Артикул", "Цена с учетом акции"],
        column_names=["Артикул", "Цена"],
        sheet_name="Товары и цены",
    )
    price_df["Цена"] = price_df["Цена"].fillna(0)
    for _, price_row in price_df.iterrows():
        price_map[str(price_row["Артикул"])] = price_row["Цена"]
    print(f"[7/10] Загружено {len(price_map)} цен из шаблона.")

# ==========================================
# 8. ОТЧЕТ ЗА ПРОШЛУЮ НЕДЕЛЮ (НЕОБЯЗАТЕЛЬНО) — ДЛЯ КОЛОНОК НАЧАЛА ПЕРИОДА
# ==========================================
# Необязательная ручная загрузка: свой же Отчет_Оборачиваемость_*.xlsx за прошлую
# неделю (тот, что этот скрипт сгенерировал в прошлый раз). Берем из него цену и
# "На какое кол-во дней хватит товара" на конец ТОГО периода — это и есть начало
# текущего периода. Если файла нет — колонки начала периода остаются нулевыми,
# как и раньше (ничего не ломается, это чисто дополнительная функциональность).
print("[8/10] Поиск отчета за прошлую неделю (необязательно)...")
previous_report_candidates = sorted(
    (f for f in os.listdir(manual_reports_dir)
     if "Отчет_Оборачиваемость" in f and f.endswith(".xlsx") and not f.startswith("~$")),
    key=lambda f: os.path.getmtime(os.path.join(manual_reports_dir, f)),
)

previous_period_map = {}
if not previous_report_candidates:
    print("[8/10] Отчет за прошлую неделю не загружен — колонки начала периода останутся нулевыми.")
else:
    previous_report_filename = previous_report_candidates[-1]
    previous_report_path = os.path.join(manual_reports_dir, previous_report_filename)
    print(f"[8/10] Использую файл: {previous_report_filename}")

    previous_df = pd.read_excel(previous_report_path)
    price_cols = [c for c in previous_df.columns if isinstance(c, str) and c.startswith("Цена Озон ")]
    days_left_cols = [c for c in previous_df.columns
                       if isinstance(c, str) and c.startswith("На какое кол-во дней хватит товара ")]

    if not price_cols or not days_left_cols or "Артикул" not in previous_df.columns:
        print("[!!!] В файле прошлого отчета не нашлись ожидаемые колонки — пропускаю, "
              "колонки начала периода останутся нулевыми.")
    else:
        # Оба списка колонок в файле идут в порядке "начало периода, конец периода" —
        # берем последнюю (конец ТОГО периода = начало текущего).
        prev_price_col = price_cols[-1]
        prev_days_left_col = days_left_cols[-1]
        for _, prev_row in previous_df.iterrows():
            # Строки-категории/подытоги старого отчета не имеют собственного
            # артикула — пропускаем, ищем совпадения только по реальным артикулам.
            if pd.isna(prev_row["Артикул"]):
                continue
            previous_period_map[str(prev_row["Артикул"])] = {
                "price": prev_row[prev_price_col],
                "days_left": prev_row[prev_days_left_col],
            }
        print(f"[8/10] Загружено {len(previous_period_map)} позиций из прошлого отчета.")

# ==========================================
# 9. ЗАГРУЗКА КАТАЛОГА ИЗ 1С И ПОСТРОЕНИЕ ИЕРАРХИИ
# ==========================================
# Иерархия отчета: Категория -> базовый артикул (без размера) -> артикул с
# размером. Размеры одного товара НЕ схлопываются в одну строку — они вложены
# под свой базовый артикул как сворачиваемые строки (см. clean_offer_id), точно
# так же, как grouped_scripts группирует Brand -> Group -> Subgroup -> артикул.
print("[9/10] Запрос каталога из 1C...")
request_result_1C = post_1C(LOGIN, PASSWORD)
items_info_from_1C = request_result_1C[0]['Stocks']
print(f"[9/10] Получено {len(items_info_from_1C)} позиций из 1C.")

stocks_1C_map = {}
for stock_item in items_info_from_1C:
    raw_articul = stock_item.get('Articul')
    if raw_articul:
        # 1C хранит остатки/себестоимость на уровне базового товара, без размера —
        # чистим артикул так же, как артикулы Ozon, чтобы они сошлись.
        articul = clean_offer_id(str(raw_articul))
        stocks_1C_map[articul] = stock_item

leaf_items = []
skipped_count = 0
empty_count = 0
for offer_id in offer_ids:
    base_id = clean_offer_id(offer_id)
    stock_1C = stocks_1C_map.get(base_id)
    if not stock_1C:
        skipped_count += 1
        continue

    fbo_stock = stock_fbo_map.get(offer_id, 0)
    fbo_orders = orders_last_period_map.get(offer_id, 0)
    if fbo_stock == 0 and fbo_orders == 0:
        empty_count += 1
        continue

    storage_info = storage_map.get(offer_id, {})
    cost_price_raw = stock_1C.get('CenaSeb', '')
    cost_price = float(cost_price_raw.replace(',', '.')) if cost_price_raw else 0
    rrc_raw = stock_1C.get('CenaRRC', '')
    rrc = float(rrc_raw.replace(',', '.')) if rrc_raw else 0
    new_price = price_map.get(offer_id, 0)

    if fbo_stock == 0:
        days_left_end = "нулевой остаток FBO"
    elif fbo_orders == 0:
        days_left_end = "нет продаж"
    else:
        days_left_end = fbo_stock / (fbo_orders / 28)

    leaf_items.append({
        "offer_id": offer_id,
        "base_id": base_id,
        "category": stock_1C.get('Subgroup', ''),
        "name": ozon_names_map.get(offer_id, ''),
        "fbo_stock": fbo_stock,
        "fbo_orders": fbo_orders,
        "paid_storage_qty": storage_info.get("Платное хранение", 0),
        "days_to_paid_storage": storage_info.get("Дней до платного хранения", 0),
        "placement_forecast": storage_info.get("Прогноз размещения до конца месяца", 0),
        "forced_placement_date": storage_info.get("Дата начала платного хранения", None),
        "new_price": new_price,
        "days_left_end": days_left_end,
        "cost_price": cost_price,
        "rrc": rrc,
        "sold_cost_value": cost_price * fbo_orders,
        "stock_cost_value": cost_price * fbo_stock,
    })

print(f"[9/10] Артикулов после фильтрации: {len(leaf_items)} из {len(offer_ids)} "
      f"(исключено как отсутствующие в 1C: {skipped_count}, "
      f"исключено с нулевым остатком и заказами: {empty_count}).")

# Категория -> базовый артикул -> [артикулы с размерами]
categories_tree = {}
for item in leaf_items:
    categories_tree.setdefault(item["category"], {}).setdefault(item["base_id"], []).append(item)


def days_left_from_totals(stock, orders):
    if stock == 0:
        return "нулевой остаток FBO"
    if orders == 0:
        return "нет продаж"
    return stock / (orders / 28)


def min_days_to_paid_storage(items_list):
    values = [it["days_to_paid_storage"] for it in items_list if it["days_to_paid_storage"] not in (0, None)]
    return min(values) if values else 0


columns_data = []
row_levels = []  # 1 = Категория, 2 = Базовый артикул, 3 = Артикул (размер, лист)

for category in sorted(categories_tree.keys()):
    base_articles_tree = categories_tree[category]
    category_items = [it for members in base_articles_tree.values() for it in members]

    cat_fbo_stock = sum(it["fbo_stock"] for it in category_items)
    cat_fbo_orders = sum(it["fbo_orders"] for it in category_items)

    category_row = {
        "Артикул": None,
        "Название": None,
        "Категория": category,
        "Остаток FBO": cat_fbo_stock,
        "Количество заказов FBO за 28 дней": cat_fbo_orders,
        "Платное хранение": sum(it["paid_storage_qty"] for it in category_items),
        "Дней до платного хранения": min_days_to_paid_storage(category_items),
        "Прогноз размещения до конца месяца": sum(it["placement_forecast"] for it in category_items),
        price_start_col: 0,
        price_end_col: 0,
        "Изменение цены": 0,
        "Изменение цены в %": 0,
        days_left_start_col: 0,
        days_left_end_col: days_left_from_totals(cat_fbo_stock, cat_fbo_orders),
        "Себестоимость": 0,
        "Себестоимость проданных": sum(it["sold_cost_value"] for it in category_items),
        "Остаток по себестоимости": sum(it["stock_cost_value"] for it in category_items),
        "РРЦ": 0,
    }
    columns_data.append(category_row)
    row_levels.append(1)

    for base_id in sorted(base_articles_tree.keys()):
        base_items = sorted(base_articles_tree[base_id], key=lambda it: it["offer_id"])

        base_fbo_stock = sum(it["fbo_stock"] for it in base_items)
        base_fbo_orders = sum(it["fbo_orders"] for it in base_items)

        # Цена — обычно одинаковая у всех размеров одного товара, но на случай
        # расхождений берем среднюю по тем размерам, для которых она известна.
        member_prices = [it["new_price"] for it in base_items if it["new_price"]]
        base_new_price = (sum(member_prices) / len(member_prices)) if member_prices else 0

        previous_period_info = previous_period_map.get(base_id, {})
        base_old_price = previous_period_info.get("price", 0)
        if pd.isna(base_old_price):
            base_old_price = 0
        base_days_left_start = previous_period_info.get("days_left", 0)
        if isinstance(base_days_left_start, float) and pd.isna(base_days_left_start):
            base_days_left_start = 0

        base_price_diff = base_new_price - base_old_price
        base_price_pct = ((base_new_price - base_old_price) / base_old_price * 100) if base_old_price else 0

        # Себестоимость/РРЦ в 1C привязаны к базовому товару — у всех его размеров
        # одно и то же значение, берем от любого (все указывают на один товар в 1C).
        base_cost_price = base_items[0]["cost_price"]
        base_rrc = base_items[0]["rrc"]

        base_row = {
            "Артикул": base_id,
            "Название": None,
            "Категория": None,
            "Остаток FBO": base_fbo_stock,
            "Количество заказов FBO за 28 дней": base_fbo_orders,
            "Платное хранение": sum(it["paid_storage_qty"] for it in base_items),
            "Дней до платного хранения": min_days_to_paid_storage(base_items),
            "Прогноз размещения до конца месяца": sum(it["placement_forecast"] for it in base_items),
            price_start_col: base_old_price,
            price_end_col: base_new_price,
            "Изменение цены": base_price_diff,
            "Изменение цены в %": base_price_pct,
            days_left_start_col: base_days_left_start,
            days_left_end_col: days_left_from_totals(base_fbo_stock, base_fbo_orders),
            "Себестоимость": base_cost_price,
            "Себестоимость проданных": sum(it["sold_cost_value"] for it in base_items),
            "Остаток по себестоимости": sum(it["stock_cost_value"] for it in base_items),
            "РРЦ": base_rrc,
        }
        columns_data.append(base_row)
        row_levels.append(2)

        for it in base_items:
            leaf_row = {
                "Артикул": it["offer_id"],
                "Название": it["name"],
                "Категория": None,
                "Остаток FBO": it["fbo_stock"],
                "Количество заказов FBO за 28 дней": it["fbo_orders"],
                "Платное хранение": it["paid_storage_qty"],
                "Дней до платного хранения": it["days_to_paid_storage"],
                "Прогноз размещения до конца месяца": it["placement_forecast"],
                price_start_col: 0,
                price_end_col: it["new_price"],
                "Изменение цены": 0,
                "Изменение цены в %": 0,
                days_left_start_col: 0,
                days_left_end_col: it["days_left_end"],
                "Себестоимость": it["cost_price"],
                "Себестоимость проданных": it["sold_cost_value"],
                "Остаток по себестоимости": it["stock_cost_value"],
                "РРЦ": it["rrc"],
            }
            columns_data.append(leaf_row)
            row_levels.append(3)

print(f"[9/10] Иерархия построена: {len(categories_tree)} категорий, "
      f"{sum(len(v) for v in categories_tree.values())} базовых артикулов, "
      f"{len(leaf_items)} артикулов с размером.")

# ==========================================
# 9.5 ПРОГНОЗ ПЛАТНОГО ХРАНЕНИЯ ПО МЕСЯЦАМ (2-Й ЛИСТ ОТЧЕТА)
# ==========================================
# Для каждого артикула — сколько товара станет платным в ближайшие 6 месяцев
# (текущий + 5 следующих). Ozon не дает готовой помесячной раскладки, поэтому
# строится приближение по договоренности с пользователем (27.08.2026, уточнено
# 04.09.2026):
#   - Текущий месяц = то, что уже платно сейчас ("Платное хранение", колонка R).
#   - Месяц, на который приходится "Дата начала платного хранения" (колонка U,
#     если она есть и попадает в ближайшие 6 месяцев) — туда добавляется остаток
#     FBO этого артикула НА МОМЕНТ той даты, а не текущий остаток целиком: часть
#     товара за это время успеет продаться, поэтому текущий остаток уменьшается
#     на прогнозные продажи за каждый месяц до даты платности. Скорость продаж
#     берется из "Количество заказов FBO за 28 дней" (тот же показатель, что и
#     в основном листе отчета) и считается постоянной месяц к месяцу — если
#     реальный темп продаж изменится, прогноз разойдется с фактом, точнее без
#     более развернутой аналитики продаж не построить.
# На практике эти два случая не пересекаются — если у артикула уже что-то
# платно сейчас (R > 0), дата начала (U) у него, как правило, пустая (и
# наоборот) — таково поведение самого отчета Ozon.
print("[9.5/10] Расчет прогноза платного хранения по месяцам...")

MONTH_NAMES_RU = ["", "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
                   "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"]

months_window = []
for m in range(6):
    total_month_idx = (period_end_msk.month - 1) + m
    year = period_end_msk.year + total_month_idx // 12
    month = total_month_idx % 12 + 1
    months_window.append((year, month))

monthly_forecast_rows = []
for item in leaf_items:
    buckets = [0] * 6
    buckets[0] = item["paid_storage_qty"]

    forced_date = item.get("forced_placement_date")
    if forced_date is not None and not pd.isna(forced_date):
        forced_date = pd.Timestamp(forced_date)
        month_idx = (forced_date.year - period_end_msk.year) * 12 + (forced_date.month - period_end_msk.month)
        if 0 <= month_idx <= 5:
            projected_stock = max(0, item["fbo_stock"] - item["fbo_orders"] * month_idx)
            buckets[month_idx] += projected_stock

    if sum(buckets) > 0:
        monthly_forecast_rows.append({
            "Артикул": item["offer_id"],
            "Название": item["name"],
            **{f"{MONTH_NAMES_RU[month]} {year}": qty for (year, month), qty in zip(months_window, buckets)},
        })

print(f"[9.5/10] Артикулов с прогнозом платности в ближайшие 6 месяцев: {len(monthly_forecast_rows)}.")

# ==========================================
# 10. ГЕНЕРАЦИЯ EXCEL-ОТЧЕТА
# ==========================================
print("[10/10] Формирование Excel-отчета...")
df = pd.DataFrame(columns_data, columns=[
    "Категория", "Артикул", "Название", "Остаток FBO", "Количество заказов FBO за 28 дней",
    "Платное хранение", "Дней до платного хранения", "Прогноз размещения до конца месяца",
    price_start_col, price_end_col, "Изменение цены", "Изменение цены в %",
    days_left_start_col, days_left_end_col,
    "Себестоимость", "Себестоимость проданных", "Остаток по себестоимости", "РРЦ",
])
print(f"[10/10] DataFrame собран: {len(df)} строк, {len(df.columns)} колонок.")

# Округление перед записью в Excel — исходные значения приходят с длинными хвостами
# после запятой (деление/умножение float'ов из API и 1С). Строковые "сентинелы"
# ("нулевой остаток FBO", "нет продаж" в колонках "На какое кол-во дней хватит
# товара") трогать нельзя — round() на них упадет, поэтому применяется только
# к числовым значениям, строки остаются как есть.
MONEY_COLUMNS = ["Себестоимость", "Себестоимость проданных", "Остаток по себестоимости", "РРЦ",
                 price_start_col, price_end_col, "Изменение цены", "Прогноз размещения до конца месяца"]
PERCENT_COLUMNS = ["Изменение цены в %"]
WHOLE_NUMBER_COLUMNS = ["Остаток FBO", "Количество заказов FBO за 28 дней", "Платное хранение",
                        "Дней до платного хранения", days_left_start_col, days_left_end_col]

for col in MONEY_COLUMNS:
    df[col] = df[col].apply(lambda v: round(v, 2) if isinstance(v, (int, float)) else v)
for col in PERCENT_COLUMNS:
    df[col] = df[col].apply(lambda v: round(v, 1) if isinstance(v, (int, float)) else v)
for col in WHOLE_NUMBER_COLUMNS:
    df[col] = df[col].apply(lambda v: round(v) if isinstance(v, (int, float)) else v)

reports_dir = os.path.join(REPO_ROOT, "reports_turnover")
os.makedirs(reports_dir, exist_ok=True)
# period_start_msk в имени не участвует — он всегда равен period_end_msk минус
# 6 дней, отдельной информации не несет, только дублирует уже понятную по
# period_end_msk (дате запуска) неделю.
output_filename = os.path.join(reports_dir, f"Отчет_Оборачиваемость_{period_end_msk.strftime('%d.%m')}.xlsx")

try:
    print(f"[10/10] Запись данных в файл: {output_filename}...")
    df.to_excel(output_filename, index=False)

    print("[10/10] Оформление шапки, иерархии и стилей Excel...")
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    from openpyxl.worksheet.properties import Outline

    wb = openpyxl.load_workbook(output_filename)
    ws = wb.active

    font_bold = Font(name="Calibri", size=11, bold=True)
    font_regular = Font(name="Calibri", size=11, bold=False)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    thin_side = Side(border_style="thin", color="D3D3D3")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    numeric_columns = {
        "Остаток FBO", "Количество заказов FBO за 28 дней",
        "Платное хранение", "Дней до платного хранения", "Прогноз размещения до конца месяца",
        price_start_col, price_end_col, "Изменение цены", "Изменение цены в %",
        days_left_start_col, days_left_end_col,
        "Себестоимость", "Себестоимость проданных", "Остаток по себестоимости", "РРЦ",
    }
    numeric_col_idxs = {col_idx for col_idx, cell in enumerate(ws[1], start=1) if cell.value in numeric_columns}

    # Заливки подытогов по уровням группировки (Категория/Базовый артикул) —
    # как в grouped_scripts, визуально отличаем от строк-артикулов с размером.
    subtotal_fills = {
        1: PatternFill(start_color="E7E6E6", end_color="E7E6E6", fill_type="solid"),
        2: PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid"),
    }

    for cell in ws[1]:
        cell.font = font_bold
        cell.alignment = align_left
        cell.border = grid_border

    for row_idx in range(2, ws.max_row + 1):
        row_level = row_levels[row_idx - 2]
        is_subtotal = row_level < 3
        subtotal_fill = subtotal_fills.get(row_level)

        for cell in ws[row_idx]:
            cell.font = font_bold if is_subtotal else font_regular
            if is_subtotal:
                cell.fill = subtotal_fill
            cell.alignment = align_right if cell.column in numeric_col_idxs else align_left
            cell.border = grid_border

        # Группировка строк Excel (сворачиваемые +/- уровни), как в grouped_scripts
        ws.row_dimensions[row_idx].outlineLevel = row_level
        ws.row_dimensions[row_idx].collapsed = (row_level == 3)

    ws.sheet_properties.outlinePr = Outline(summaryBelow=True, summaryRight=True)

    for col in ws.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(max_len + 3, 13)

    print("[10/10] Формирование 2-го листа (прогноз платности по месяцам)...")
    month_cols = [f"{MONTH_NAMES_RU[month]} {year}" for (year, month) in months_window]
    forecast_df = pd.DataFrame(monthly_forecast_rows, columns=["Артикул", "Название"] + month_cols)

    ws2 = wb.create_sheet("Прогноз платности по месяцам")
    ws2.append(["Артикул", "Название"] + month_cols)
    # Строка 2 — сумма по каждому месяцу по всем артикулам ниже.
    totals_row = ["", "Итого"] + [forecast_df[col].sum() for col in month_cols]
    ws2.append(totals_row)
    for row in forecast_df.itertuples(index=False):
        ws2.append(list(row))

    forecast_numeric_col_idxs = set(range(3, 3 + len(month_cols)))
    for cell in ws2[1]:
        cell.font = font_bold
        cell.alignment = align_left
        cell.border = grid_border
    for cell in ws2[2]:
        cell.font = font_bold
        cell.alignment = align_right if cell.column in forecast_numeric_col_idxs else align_left
        cell.border = grid_border
    for row_idx in range(3, ws2.max_row + 1):
        for cell in ws2[row_idx]:
            cell.font = font_regular
            cell.alignment = align_right if cell.column in forecast_numeric_col_idxs else align_left
            cell.border = grid_border
    for col in ws2.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws2.column_dimensions[col_letter].width = max(max_len + 3, 13)

    wb.save(output_filename)
    print(f"\n[ОК] Отчет успешно сгенерирован и оформлен: {output_filename}")

except PermissionError:
    print(f"\n[!!!] Ошибка: Не удалось сохранить отчет. Закройте файл {output_filename} в Excel и запустите скрипт заново.")

print(f"Всего строк (с учетом подытогов категорий и базовых артикулов): {len(df)}, "
      f"из них артикулов с размером: {len(leaf_items)}")
print("=" * 60)
print("[ФИНИШ] Работа скрипта завершена.")
print("=" * 60)
