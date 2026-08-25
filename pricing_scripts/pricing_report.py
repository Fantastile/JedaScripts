import os
import re
import time
from datetime import datetime, timezone, timedelta

import requests
import pandas as pd
from dotenv import load_dotenv

MSK = timezone(timedelta(hours=3))

# ==========================================
# 1. ИНИЦИАЛИЗАЦИЯ И НАСТРОЙКИ
# ==========================================
print("=" * 60)
print("[СТАРТ] Отчет по расчетной цене продажи")
print("=" * 60)

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

print("[1/6] Загрузка настроек и ключей из keys.env...")
load_dotenv(os.path.join(REPO_ROOT, 'keys.env'))
CLIENT_ID = os.getenv("CLIENT_ID")
API_KEY = os.getenv("API_KEY")
LOGIN = os.getenv("LOGIN")
PASSWORD = os.getenv("PASSWORD")
print(f"[1/6] Ключи загружены (CLIENT_ID: {'есть' if CLIENT_ID else 'ОТСУТСТВУЕТ'}, "
      f"API_KEY: {'есть' if API_KEY else 'ОТСУТСТВУЕТ'}, "
      f"LOGIN: {'есть' if LOGIN else 'ОТСУТСТВУЕТ'})")

OZON_BASE_URL = "https://api-seller.ozon.ru"
URL_PRODUCT_ATTRIBUTES = '/v4/product/info/attributes'
URL_PRODUCT_STOCKS = '/v4/product/info/stocks'
URL_PRODUCT_PRICES = '/v5/product/info/prices'
BATCH_SIZE = 500

# Проценты/суммы, фиксированные бизнесом (пока нет источника в API/1С) —
# см. переписку с Дмитрием Павшенко от 17.08.2026.
DELIVERY_TO_PICKUP_RUB = 25.0     # "Доставка до места выдачи"
OTHER_DEDUCTIONS_PERCENT = 3.0    # "Другие удержания" (включает эквайринг)
STORAGE_PERCENT = 0.5             # "Хранение"
ADVERTISING_PERCENT = 5.0         # "Реклама"
TARGET_MARGIN_PERCENT = 25.0      # "Маржа" — основная расчетная цена
MIN_MARGIN_PERCENT = 5.0          # "Мин маржа" — минимальная цена продажи

# Таблица логистики по объему товара (лист "логистика" в примере от Дмитрия,
# 17.08.2026) — Ozon не отдает готовую сумму логистики per-SKU, только сырые
# компоненты по FBO/FBS с разбросом min/max (см. предыдущую версию скрипта в
# git-истории). Дмитрий вместо этого считает логистику по объему товара через
# отдельную тарифную сетку — таблица зашита ниже как список
# (нижняя_граница_литры, стоимость_руб), отсортирована по возрастанию границы.
LOGISTICS_TIERS = [
    (0.01, 82.3225806451613),
    (0.201, 91.0),
    (0.401, 96.87096774193549),
    (0.601, 96.87096774193549),
    (0.801, 99.09677419354838),
    (1.001, 105.74193548387096),
    (1.251, 116.25806451612904),
    (1.501, 116.25806451612904),
    (1.751, 116.25806451612904),
    (2.001, 118.0),
    (3.001, 138.19354838709677),
    (4.001, 164.06451612903226),
    (5.001, 164.6451612903226),
    (6.001, 185.48387096774192),
    (7.001, 190.4516129032258),
    (8.001, 194.48387096774192),
    (9.001, 194.61290322580646),
    (10.001, 200.61290322580646),
    (11.001, 200.61290322580646),
    (12.001, 205.09677419354838),
    (13.001, 215.29032258064515),
    (14.001, 234.1290322580645),
    (15.001, 252.67741935483872),
    (17.001, 281.8709677419355),
    (20.001, 326.0967741935484),
    (25.001, 380.83870967741933),
    (30.001, 434.35483870967744),
    (35.001, 487.1290322580645),
    (40.001, 543.7096774193549),
    (45.001, 596.3870967741935),
    (50.001, 636.7096774193549),
    (60.001, 738.8064516129032),
    (70.001, 849.0967741935484),
    (80.001, 960.7741935483871),
    (90.001, 1077.9032258064517),
    (100.001, 1229.1290322580646),
    (125.001, 1452.774193548387),
    (150.001, 1684.774193548387),
    (175.001, 1959.483870967742),
    (200.001, 2977.4193548387098),
    (400.001, 4415.290322580645),
    (600.001, 5890.419354838709),
    (800.001, 7188.8387096774195),
]


def logistics_by_volume(volume_liters):
    """Стоимость логистики по объему товара — берем тариф последней границы
    из LOGISTICS_TIERS, не превышающей volume_liters. Товары меньше самой
    маленькой границы (0.01 л, обычно значит объем не заполнен в карточке)
    все равно получают тариф первой строки — так дешевле ошибиться, чем
    оставить логистику нулевой."""
    tier_cost = LOGISTICS_TIERS[0][1]
    for lower_bound, cost in LOGISTICS_TIERS:
        if volume_liters >= lower_bound:
            tier_cost = cost
        else:
            break
    return tier_cost


def ozon_post(path: str, payload: dict, max_retries: int = 5) -> dict:
    headers = {
        "Client-Id": CLIENT_ID,
        "Api-Key": API_KEY,
        "Content-Type": "application/json",
    }
    url = f"{OZON_BASE_URL}{path}"
    for attempt in range(1, max_retries + 1):
        try:
            resp = requests.post(url, headers=headers, json=payload, timeout=60)
        except requests.exceptions.RequestException as exc:
            if attempt < max_retries:
                wait_seconds = attempt * 2
                print(f"    [!] Сетевая ошибка на {path} ({exc}), жду {wait_seconds} с и пробую снова "
                      f"(попытка {attempt}/{max_retries})...")
                time.sleep(wait_seconds)
                continue
            raise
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
    resp = requests.get(url, headers=headers, auth=(login, password), timeout=60)
    resp.raise_for_status()
    print(f"[API <<] 1C -> статус {resp.status_code}")
    return resp.json()


def clean_offer_id(raw_id: str) -> str:
    """Схлопывает размерные/вариантные суффиксы артикула в один базовый артикул
    (например AB-123-42, AB-123-XL -> AB-123) — та же логика, что в
    grouped_scripts/weeks_groups_report.py и turnover_scripts/turnover_report.py,
    нужна тут по той же причине: 1С хранит закупочную цену и Brand/Group/Subgroup
    на уровне базового товара, без размера."""
    if not raw_id:
        return ""
    pattern = r'-(\d+[A-Za-z]+|[A-Za-z]+|\d{2})$'
    return re.sub(pattern, '', raw_id)


def calculated_price(cost_price, logistics_rub, commission_percent, margin_percent):
    """Цена = (Закупка + Логистика + Доставка до места выдачи) /
    (1 - (Комиссия + Реклама + Другие удержания + Хранение + Маржа)).
    Возвращает None, если сумма процентов в знаменателе >= 100% — формула
    физически не решается (см. отдельное предупреждение в консоли).
    Округляется до целого рубля (без копеек) — по просьбе пользователя от 18.08.2026."""
    total_percent = commission_percent + ADVERTISING_PERCENT + OTHER_DEDUCTIONS_PERCENT + STORAGE_PERCENT + margin_percent
    denominator = 1 - total_percent / 100
    if denominator <= 0:
        return None
    return round((cost_price + logistics_rub + DELIVERY_TO_PICKUP_RUB) / denominator)


def format_percent(value):
    """Дописывает '%' к числу для вывода в Excel — иначе в таблице непонятно,
    например, 25 в колонке 'Маржа' (проценты) от 25 в 'Доставка до места
    выдачи' (рубли). Только для отображения — в саму формулу расчета цены
    (calculated_price) идут исходные float-проценты, не эта строка."""
    if value == int(value):
        return f"{int(value)}%"
    return f"{value}%"


# ==========================================
# 2. КАРТОЧКИ ТОВАРОВ ИЗ OZON (АРТИКУЛ, SKU, ГАБАРИТЫ И Т.Д.)
# ==========================================
# /v4/product/info/attributes без фильтра по offer_id отдает сразу весь каталог
# постранично (last_id, как /v3/product/list) — не нужен отдельный вызов
# /v3/product/list, этот эндпоинт и так возвращает offer_id/id/sku/название/
# штрихкод/габариты одним запросом на карточку.
print("[2/6] Запрос карточек товаров из Ozon (постранично)...")
product_info_map = {}
payload = {"filter": {"visibility": "ALL"}, "limit": 1000, "last_id": ""}
page = 0
while True:
    page += 1
    result = ozon_post(URL_PRODUCT_ATTRIBUTES, payload)
    items = result.get('result', [])
    for item in items:
        offer_id = item.get('offer_id')
        if offer_id:
            product_info_map[offer_id] = item
    print(f"  [Ozon] Страница {page}: получено {len(items)} карточек (всего: {len(product_info_map)})")

    last_id = result.get('last_id', '')
    if last_id and len(items) == payload['limit']:
        payload['last_id'] = last_id
    else:
        break

offer_ids = list(product_info_map.keys())
print(f"[2/6] Итого артикулов из Ozon: {len(offer_ids)}")


def volume_liters(item):
    """Объем товара в литрах = произведение габаритов упаковки (мм) / 1_000_000
    (1 л = 1_000_000 мм³). dimension_unit у Ozon почти всегда 'mm' — если
    вдруг встретится другая единица, объем не считаем (0) и товар получит
    минимальный тариф логистики, а не ошибочно завышенный/заниженный."""
    if item.get('dimension_unit') != 'mm':
        return 0
    height = item.get('height', 0) or 0
    depth = item.get('depth', 0) or 0
    width = item.get('width', 0) or 0
    return height * depth * width / 1_000_000


# ==========================================
# 3. ОСТАТКИ, ДОСТУПНЫЕ К ПРОДАЖЕ (FBO/FBS)
# ==========================================
# "Доступно к продаже" — это present МИНУС reserved (reserved уже разобран по
# текущим заказам/отгрузкам и не может быть продан повторно), в отличие от
# turnover_report.py, где "Остаток" — это present + reserved (весь физический
# остаток на складе, включая уже зарезервированный под заказы).
print("[3/6] Запрос остатков, доступных к продаже FBO/FBS (постранично)...")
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
                available = max(0, stock_row.get('present', 0) - stock_row.get('reserved', 0))
                if stock_row.get('type') == 'fbo':
                    stock_fbo_map[offer_id] = stock_fbo_map.get(offer_id, 0) + available
                elif stock_row.get('type') == 'fbs':
                    stock_fbs_map[offer_id] = stock_fbs_map.get(offer_id, 0) + available
        cursor = result.get('cursor', '')
        if not cursor or len(items) < BATCH_SIZE:
            break
    print(f"  [Ozon] Пачка {i // BATCH_SIZE + 1}: остатки получены (всего FBO: {len(stock_fbo_map)}, FBS: {len(stock_fbs_map)})")

print(f"[3/6] Остатки получены для {len(set(stock_fbo_map) | set(stock_fbs_map))} артикулов.")

# ==========================================
# 4. ЦЕНЫ И КОМИССИЯ (FBO/FBS ОТДЕЛЬНО)
# ==========================================
print("[4/6] Запрос цен/комиссии (постранично)...")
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

print(f"[4/6] Цены/комиссия получены для {len(price_info_map)} из {len(offer_ids)} артикулов.")

# ==========================================
# 5. ЗАКУПОЧНАЯ ЦЕНА, РРЦ, БРЕНД/КАТЕГОРИЯ ИЗ 1С
# ==========================================
# Бренд/Категория/Тип берутся из 1С (Brand/Group/Subgroup) — тот же источник,
# что уже используется в grouped_scripts и turnover_report.py, а не из
# собственной категорийной сетки Ozon (description_category_id/type_id) —
# так проще и не требует отдельного похода за деревом категорий Ozon.
print("[5/6] Запрос каталога из 1C...")
request_result_1C = post_1C(LOGIN, PASSWORD)
items_info_from_1C = request_result_1C[0]['Stocks']
print(f"[5/6] Получено {len(items_info_from_1C)} позиций из 1C.")

stocks_1C_map = {}
for stock_item in items_info_from_1C:
    raw_articul = stock_item.get('Articul')
    if raw_articul:
        articul = clean_offer_id(str(raw_articul))
        stocks_1C_map[articul] = stock_item


def parse_1c_number(raw):
    return float(raw.replace(',', '.')) if raw else 0


# ==========================================
# 6. СБОРКА СТРОК И РАСЧЕТ ЦЕН
# ==========================================
print("[6/6] Сборка строк и расчет цен...")
rows = []
skipped_no_1c = 0
denominator_issues = 0
for offer_id in offer_ids:
    base_id = clean_offer_id(offer_id)
    stock_1C = stocks_1C_map.get(base_id)
    if not stock_1C:
        skipped_no_1c += 1
        continue

    cost_price = parse_1c_number(stock_1C.get('CenaSeb', ''))
    rrc = parse_1c_number(stock_1C.get('CenaRRC', ''))

    product_info = product_info_map.get(offer_id, {})
    price_info = price_info_map.get(offer_id, {})
    commissions = price_info.get("commissions", {})
    price_block = price_info.get("price", {})

    volume = volume_liters(product_info)
    logistics_rub = round(logistics_by_volume(volume), 2)
    fbo_percent = commissions.get("sales_percent_fbo", 0)
    fbs_percent = commissions.get("sales_percent_fbs", 0)

    price_fbo = calculated_price(cost_price, logistics_rub, fbo_percent, TARGET_MARGIN_PERCENT)
    price_fbs = calculated_price(cost_price, logistics_rub, fbs_percent, TARGET_MARGIN_PERCENT)
    min_price_fbo = calculated_price(cost_price, logistics_rub, fbo_percent, MIN_MARGIN_PERCENT)
    min_price_fbs = calculated_price(cost_price, logistics_rub, fbs_percent, MIN_MARGIN_PERCENT)
    if price_fbo is None or price_fbs is None or min_price_fbo is None or min_price_fbs is None:
        denominator_issues += 1

    rows.append({
        "Артикул": offer_id,
        "Ozon Product ID": product_info.get('id', ''),
        "SKU": product_info.get('sku', ''),
        "Штрихкод (Серийный номер / EAN)": product_info.get('barcode', ''),
        "Название товара": product_info.get('name', ''),
        "Бренд": stock_1C.get('Brand', ''),
        "Категория": stock_1C.get('Group', ''),
        "Тип": stock_1C.get('Subgroup', ''),
        "Объем товара, л": round(volume, 2),
        "Объемный вес, кг": round(price_info.get('volume_weight', 0), 2),
        "Доступно к продаже по схеме FBO, шт.": stock_fbo_map.get(offer_id, 0),
        "Доступно к продаже по схеме FBS, шт.": stock_fbs_map.get(offer_id, 0),
        "Текущая цена с учетом скидки, ₽": round(price_block.get('price', 0), 2),
        "Цена акционная": round(price_block.get('marketing_seller_price', 0), 2),
        "Закупка": round(cost_price, 2),
        "FBO, %": format_percent(fbo_percent),
        "FBS, %": format_percent(fbs_percent),
        "Доставка до места выдачи": DELIVERY_TO_PICKUP_RUB,
        "Логистика": logistics_rub,
        "Другие удержания": format_percent(OTHER_DEDUCTIONS_PERCENT),
        "Хранение": format_percent(STORAGE_PERCENT),
        "Реклама": format_percent(ADVERTISING_PERCENT),
        "Маржа": format_percent(TARGET_MARGIN_PERCENT),
        "Цена ФБО": price_fbo,
        "Цена ФБС": price_fbs,
        "Выгружаем": round(price_fbo) if price_fbo is not None else None,
        "РРЦ": round(rrc, 2),
        "Мин маржа": format_percent(MIN_MARGIN_PERCENT),
        "Мин. цена ФБО": min_price_fbo,
        "Мин. цена ФБС": min_price_fbs,
    })

print(f"[6/6] Строк собрано: {len(rows)}. Пропущено без совпадения в 1С: {skipped_no_1c}.")
if denominator_issues:
    print(f"[6/6] [!] У {denominator_issues} товаров сумма процентов в знаменателе (комиссия+реклама+удержания+"
          f"хранение+маржа) >= 100% — хотя бы одну из цен по формуле посчитать нельзя, оставлено пустым.")

COLUMNS = [
    "Артикул", "Ozon Product ID", "SKU", "Штрихкод (Серийный номер / EAN)", "Название товара",
    "Бренд", "Категория", "Тип", "Объем товара, л", "Объемный вес, кг",
    "Доступно к продаже по схеме FBO, шт.", "Доступно к продаже по схеме FBS, шт.",
    "Текущая цена с учетом скидки, ₽", "Цена акционная", "Закупка", "FBO, %", "FBS, %",
    "Доставка до места выдачи", "Логистика", "Другие удержания", "Хранение", "Реклама", "Маржа",
    "Цена ФБО", "Цена ФБС", "Выгружаем", "РРЦ", "Мин маржа", "Мин. цена ФБО", "Мин. цена ФБС",
]
df = pd.DataFrame(rows, columns=COLUMNS)

reports_dir = os.path.join(REPO_ROOT, "reports_pricing")
os.makedirs(reports_dir, exist_ok=True)
generated_at = datetime.now(MSK).strftime('%d.%m.%Y')
output_filename = os.path.join(reports_dir, f"Отчет_Расчет_Цены_{generated_at}.xlsx")

try:
    print(f"[6/6] Запись данных в файл: {output_filename}...")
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

    text_columns = {"Артикул", "Штрихкод (Серийный номер / EAN)", "Название товара", "Бренд", "Категория", "Тип"}
    numeric_col_idxs = {col_idx for col_idx, cell in enumerate(ws[1], start=1) if cell.value not in text_columns}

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
