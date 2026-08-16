import os
import re
import time

import requests
import pandas as pd
from dotenv import load_dotenv

# ==========================================
# 1. ИНИЦИАЛИЗАЦИЯ И НАСТРОЙКИ
# ==========================================
print("=" * 60)
print("[СТАРТ] Отчет по расчетной цене продажи")
print("=" * 60)

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

print("[1/7] Загрузка настроек и ключей из keys.env...")
load_dotenv(os.path.join(REPO_ROOT, 'keys.env'))
CLIENT_ID = os.getenv("CLIENT_ID")
API_KEY = os.getenv("API_KEY")
LOGIN = os.getenv("LOGIN")
PASSWORD = os.getenv("PASSWORD")
print(f"[1/7] Ключи загружены (CLIENT_ID: {'есть' if CLIENT_ID else 'ОТСУТСТВУЕТ'}, "
      f"API_KEY: {'есть' if API_KEY else 'ОТСУТСТВУЕТ'}, "
      f"LOGIN: {'есть' if LOGIN else 'ОТСУТСТВУЕТ'})")

OZON_BASE_URL = "https://api-seller.ozon.ru"
URL_PRODUCT_LIST = '/v3/product/list'
URL_PRODUCT_INFO_LIST = '/v3/product/info/list'
URL_PRODUCT_STOCKS = '/v4/product/info/stocks'
URL_PRODUCT_PRICES = '/v5/product/info/prices'
BATCH_SIZE = 500

# Проценты, которые пока не берутся из API (нет источника/фиксированы бизнесом) —
# см. обсуждение в чате с пользователем перед созданием этого скрипта.
ACQUIRING_PERCENT = 1.5
ADVERTISING_PERCENT = 5.0
TARGET_MARGIN_PERCENT = 25.0


def ozon_post(path: str, payload: dict, max_retries: int = 5) -> dict:
    headers = {
        "Client-Id": CLIENT_ID,
        "Api-Key": API_KEY,
        "Content-Type": "application/json",
    }
    url = f"{OZON_BASE_URL}{path}"
    for attempt in range(1, max_retries + 1):
        resp = requests.post(url, headers=headers, json=payload)
        if resp.status_code == 429 and attempt < max_retries:
            wait_seconds = attempt * 2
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
    headers = {"Content-Type": "application/json"}
    url = "http://ts.jedatools.ru:8080/UT11_Jeda/hs/service/get_stock/"
    print(f"[API >>] GET {url}")
    resp = requests.get(url, headers=headers, auth=(login, password))
    resp.raise_for_status()
    print(f"[API <<] 1C -> статус {resp.status_code}")
    return resp.json()


def clean_offer_id(raw_id: str) -> str:
    """Схлопывает размерные/вариантные суффиксы артикула в один базовый артикул
    (например AB-123-42, AB-123-XL -> AB-123) — та же логика, что в
    grouped_scripts/weeks_groups_report.py и turnover_scripts/turnover_report.py,
    нужна тут по той же причине: 1С хранит закупочную цену на уровне базового
    товара, без размера."""
    if not raw_id:
        return ""
    pattern = r'-(\d+[A-Za-z]+|[A-Za-z]+|\d{2})$'
    return re.sub(pattern, '', raw_id)


def avg(*values):
    return sum(values) / len(values)


# ==========================================
# 2. СПИСОК АРТИКУЛОВ ИЗ OZON
# ==========================================
print("[2/7] Запрос списка товаров из Ozon (постранично)...")
offer_ids = []
payload = {"filter": {"visibility": "ALL"}, "last_id": "", "limit": 1000}
page = 0
while True:
    page += 1
    result = ozon_post(URL_PRODUCT_LIST, payload)
    items = result.get('result', {}).get('items', [])
    offer_ids += [item['offer_id'] for item in items if item.get('offer_id')]
    print(f"  [Ozon] Страница {page}: получено {len(items)} товаров (всего: {len(offer_ids)})")

    last_id = result.get('result', {}).get('last_id', '')
    if last_id and len(items) == payload['limit']:
        payload['last_id'] = last_id
    else:
        break

print(f"[2/7] Итого артикулов из Ozon: {len(offer_ids)}")

# ==========================================
# 3. НАЗВАНИЯ ТОВАРОВ ИЗ OZON
# ==========================================
print("[3/7] Запрос названий карточек товаров из Ozon (пачками)...")
ozon_names_map = {}
for i in range(0, len(offer_ids), BATCH_SIZE):
    batch = offer_ids[i:i + BATCH_SIZE]
    result = ozon_post(URL_PRODUCT_INFO_LIST, {"offer_id": batch})
    items = result.get('items', [])
    for item in items:
        offer_id = item.get('offer_id')
        if offer_id:
            ozon_names_map[offer_id] = item.get('name', '')
    print(f"  [Ozon] Пачка {i // BATCH_SIZE + 1}: получено {len(items)} названий (всего: {len(ozon_names_map)})")

print(f"[3/7] Получено названий: {len(ozon_names_map)} из {len(offer_ids)} артикулов.")

# ==========================================
# 4. ОСТАТКИ FBO/FBS
# ==========================================
# /v4/product/info/stocks отдает остатки сразу по обеим схемам (type: fbo/fbs,
# present/reserved) — проверено вживую перед написанием скрипта. Для
# оборачиваемости (turnover_report.py) отдельно используется /v2/analytics/
# stock_on_warehouses для FBO — это устоявшийся, уже проверенный источник для
# того отчета, трогать его не нужно; здесь же нужны сразу оба канала одним
# запросом, так удобнее.
print("[4/7] Запрос остатков FBO/FBS (постранично)...")
stock_fbo_map = {}
stock_fbs_map = {}
for i in range(0, len(offer_ids), BATCH_SIZE):
    batch = offer_ids[i:i + BATCH_SIZE]
    cursor = ""
    while True:
        result = ozon_post(URL_PRODUCT_STOCKS,
                            {"filter": {"offer_id": batch, "visibility": "ALL"}, "limit": BATCH_SIZE, "cursor": cursor})
        items = result.get('items', [])
        for item in items:
            offer_id = item.get('offer_id')
            if not offer_id:
                continue
            for stock_row in item.get('stocks', []):
                on_hand = stock_row.get('present', 0) + stock_row.get('reserved', 0)
                if stock_row.get('type') == 'fbo':
                    stock_fbo_map[offer_id] = stock_fbo_map.get(offer_id, 0) + on_hand
                elif stock_row.get('type') == 'fbs':
                    stock_fbs_map[offer_id] = stock_fbs_map.get(offer_id, 0) + on_hand
        cursor = result.get('cursor', '')
        if not cursor or len(items) < BATCH_SIZE:
            break
    print(f"  [Ozon] Пачка {i // BATCH_SIZE + 1}: остатки получены (всего FBO: {len(stock_fbo_map)}, FBS: {len(stock_fbs_map)})")

print(f"[4/7] Остатки получены для {len(set(stock_fbo_map) | set(stock_fbs_map))} артикулов.")

# ==========================================
# 5. ЦЕНЫ, КОМИССИЯ И ЛОГИСТИКА
# ==========================================
# /v5/product/info/prices отдает per-SKU комиссию Ozon (commissions.sales_percent_fbo/
# _fbs) и разбивку логистических затрат в рублях отдельно по FBO и FBS —
# fbo_direct_flow_trans_min/max_amount (доставка до склада Ozon), fbo_deliv_to_
# customer_amount (последняя миля), и аналоги fbs_*. Часть значений — диапазон
# (min/max), единого числа Ozon не дает.
#
# ВНИМАНИЕ: по договоренности с пользователем на 16.08.2026 диапазон min/max
# усредняется в одно число, а итоговая логистика/комиссия — это среднее между
# FBO- и FBS-вариантом (не выбор одного канала). Это осознанное упрощение —
# если в будущем захочется точности (например, считать по каналу, где реально
# лежит остаток), эту логику нужно будет пересмотреть.
print("[5/7] Запрос цен/комиссии/логистики (постранично)...")
price_info_map = {}
for i in range(0, len(offer_ids), BATCH_SIZE):
    batch = offer_ids[i:i + BATCH_SIZE]
    cursor = ""
    while True:
        result = ozon_post(URL_PRODUCT_PRICES,
                            {"filter": {"offer_id": batch}, "limit": BATCH_SIZE, "cursor": cursor})
        items = result.get('items', [])
        for item in items:
            offer_id = item.get('offer_id')
            if offer_id:
                price_info_map[offer_id] = item
        cursor = result.get('cursor', '')
        if not cursor or len(items) < BATCH_SIZE:
            break
    print(f"  [Ozon] Пачка {i // BATCH_SIZE + 1}: цены получены (всего: {len(price_info_map)})")

print(f"[5/7] Цены/комиссия получены для {len(price_info_map)} из {len(offer_ids)} артикулов.")


def calc_logistics_rub(price_info):
    c = price_info.get("commissions", {})
    fbo_trans = avg(c.get("fbo_direct_flow_trans_min_amount", 0), c.get("fbo_direct_flow_trans_max_amount", 0))
    fbo_total = fbo_trans + c.get("fbo_deliv_to_customer_amount", 0)
    fbs_trans = avg(c.get("fbs_direct_flow_trans_min_amount", 0), c.get("fbs_direct_flow_trans_max_amount", 0))
    fbs_first_mile = avg(c.get("fbs_first_mile_min_amount", 0), c.get("fbs_first_mile_max_amount", 0))
    fbs_total = fbs_trans + c.get("fbs_deliv_to_customer_amount", 0) + fbs_first_mile
    return avg(fbo_total, fbs_total)


def calc_commission_percent(price_info):
    c = price_info.get("commissions", {})
    return avg(c.get("sales_percent_fbo", 0), c.get("sales_percent_fbs", 0))


# ==========================================
# 6. ЗАКУПОЧНАЯ ЦЕНА ИЗ 1С
# ==========================================
print("[6/7] Запрос каталога из 1C...")
request_result_1C = post_1C(LOGIN, PASSWORD)
items_info_from_1C = request_result_1C[0]['Stocks']
print(f"[6/7] Получено {len(items_info_from_1C)} позиций из 1C.")

stocks_1C_map = {}
for stock_item in items_info_from_1C:
    raw_articul = stock_item.get('Articul')
    if raw_articul:
        articul = clean_offer_id(str(raw_articul))
        stocks_1C_map[articul] = stock_item

# ==========================================
# 7. СБОРКА СТРОК И РАСЧЕТ ЦЕНЫ
# ==========================================
print("[7/7] Сборка строк и расчет цены...")
rows = []
skipped_no_1c = 0
skipped_no_denominator = 0
for offer_id in offer_ids:
    base_id = clean_offer_id(offer_id)
    stock_1C = stocks_1C_map.get(base_id)
    if not stock_1C:
        skipped_no_1c += 1
        continue

    cost_price_raw = stock_1C.get('CenaSeb', '')
    cost_price = float(cost_price_raw.replace(',', '.')) if cost_price_raw else 0

    price_info = price_info_map.get(offer_id, {})
    logistics_rub = round(calc_logistics_rub(price_info), 2) if price_info else 0
    commission_percent = round(calc_commission_percent(price_info), 2) if price_info else 0

    total_percent = commission_percent + ACQUIRING_PERCENT + ADVERTISING_PERCENT + TARGET_MARGIN_PERCENT
    denominator = 1 - total_percent / 100
    if denominator <= 0:
        skipped_no_denominator += 1
        calculated_price = None
    else:
        calculated_price = round((cost_price + logistics_rub) / denominator)

    rows.append({
        "Артикул": offer_id,
        "Наименование товара": ozon_names_map.get(offer_id, ''),
        "Закупочная цена": cost_price,
        "Остаток FBO": stock_fbo_map.get(offer_id, 0),
        "Остаток FBS": stock_fbs_map.get(offer_id, 0),
        "Логистика, ₽": logistics_rub,
        "Вознаграждение Ozon, %": commission_percent,
        "Эквайринг, %": ACQUIRING_PERCENT,
        "Реклама, %": ADVERTISING_PERCENT,
        "Целевая маржа, %": TARGET_MARGIN_PERCENT,
        "Расчётная цена продажи": calculated_price,
    })

print(f"[7/7] Строк собрано: {len(rows)}. Пропущено без совпадения в 1С: {skipped_no_1c}.")
if skipped_no_denominator:
    print(f"[7/7] [!] У {skipped_no_denominator} товаров сумма процентов (комиссия+эквайринг+реклама+маржа) >= 100% — "
          f"цену по формуле посчитать нельзя, оставлено пустым.")

df = pd.DataFrame(rows, columns=[
    "Артикул", "Наименование товара", "Закупочная цена", "Остаток FBO", "Остаток FBS",
    "Логистика, ₽", "Вознаграждение Ozon, %", "Эквайринг, %", "Реклама, %",
    "Целевая маржа, %", "Расчётная цена продажи",
])

reports_dir = os.path.join(REPO_ROOT, "reports_pricing")
os.makedirs(reports_dir, exist_ok=True)
output_filename = os.path.join(reports_dir, "Отчет_Расчет_Цены.xlsx")

try:
    print(f"[7/7] Запись данных в файл: {output_filename}...")
    df.to_excel(output_filename, index=False)

    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side

    wb = openpyxl.load_workbook(output_filename)
    ws = wb.active

    font_bold = Font(name="Calibri", size=11, bold=True)
    font_regular = Font(name="Calibri", size=11, bold=False)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    thin_side = Side(border_style="thin", color="D3D3D3")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    numeric_columns = {
        "Закупочная цена", "Остаток FBO", "Остаток FBS", "Логистика, ₽",
        "Вознаграждение Ozon, %", "Эквайринг, %", "Реклама, %", "Целевая маржа, %",
        "Расчётная цена продажи",
    }
    numeric_col_idxs = {col_idx for col_idx, cell in enumerate(ws[1], start=1) if cell.value in numeric_columns}

    for cell in ws[1]:
        cell.font = font_bold
        cell.alignment = align_left
        cell.border = grid_border

    for row_idx in range(2, ws.max_row + 1):
        for cell in ws[row_idx]:
            cell.font = font_regular
            cell.alignment = align_right if cell.column in numeric_col_idxs else align_left
            cell.border = grid_border

    for col in ws.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(max_len + 3, 13)

    wb.save(output_filename)
    print(f"\n[ОК] Отчет успешно сгенерирован: {output_filename}")

except PermissionError:
    print(f"\n[!!!] Ошибка: Не удалось сохранить отчет. Закройте файл {output_filename} в Excel и запустите скрипт заново.")

print(f"Всего строк с товарами: {len(rows)}")
print("=" * 60)
print("[ФИНИШ] Работа скрипта завершена.")
print("=" * 60)
