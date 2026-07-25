import requests
import pandas as pd
import os
from dotenv import load_dotenv
from datetime import datetime, timezone, timedelta
import re

# year modifications


# ==========================================
# 1. ИНИЦИАЛИЗАЦИЯ И НАСТРОЙКИ
# ==========================================
print("=" * 60)
print("[СТАРТ] Отчет по месяцам (сгруппированные артикулы)")
print("=" * 60)

print("[1/7] Загрузка настроек и ключей из keys.env...")
load_dotenv('keys.env')
CLIENT_ID = os.getenv("CLIENT_ID")
API_KEY = os.getenv("API_KEY")
LOGIN = os.getenv("LOGIN")
PASSWORD = os.getenv("PASSWORD")
print(f"[1/7] Ключи загружены (CLIENT_ID: {'есть' if CLIENT_ID else 'ОТСУТСТВУЕТ'}, "
      f"API_KEY: {'есть' if API_KEY else 'ОТСУТСТВУЕТ'}, "
      f"LOGIN: {'есть' if LOGIN else 'ОТСУТСТВУЕТ'})")

OZON_BASE_URL = "https://api-seller.ozon.ru"
URL_PRODUCT_LIST = '/v3/product/list'
URL_INFO_ATTRIBUTES = '/v4/product/info/attributes'
URL_INFO_FBS = '/v4/posting/fbs/list'
URL_INFO_FBO = '/v3/posting/fbo/list'
URL_DESCRIPTION_CATEGORY_TREE = '/v1/description-category/tree'
URL_ANALYTICS_STOCKS = '/v1/analytics/stocks'
URL_RETURNS_LIST = '/v1/returns/list'
URL_ANALYTICS_MANAGE_STOCKS = '/v1/analytics/manage/stocks'


WEEKS_COUNT = 3
# ==========================================
# 2. ОПРЕДЕЛЕНИЕ ФУНКЦИЙ РАБОТЫ С API
# ==========================================
def clean_offer_id(raw_id: str) -> str:
    if not raw_id:
        return ""
    pattern = r'-(\d+[A-Za-z]+|[A-Za-z]+|\d{2})$'
    return re.sub(pattern, '', raw_id)



def ozon_post(client_id: str, api_key: str, path: str, payload: dict) -> dict:
    headers = {
        "Client-Id": client_id,
        "Api-Key": api_key,
        "Content-Type": "application/json",
    }
    url = f"{OZON_BASE_URL}{path}"
    cursor_info = payload.get('cursor') or payload.get('last_id')
    print(f"    [API >>] POST {path} (cursor/last_id={cursor_info})")
    resp = requests.post(url, headers=headers, json=payload)
    if not resp.ok:
        print(f"\n[!!!] Ошибка Ozon API на пути {path}")
        print(f"Статус-код: {resp.status_code}")
        print(f"Ответ сервера: {resp.text}")
        print("-" * 40)

    resp.raise_for_status()
    print(f"    [API <<] {path} -> статус {resp.status_code}")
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

# ==========================================
# 3. РАСЧЕТ ВРЕМЕННЫХ ИНТЕРВАЛОВ (МЕСЯЦЫ МСК)
# ==========================================
print("[2/7] Расчет временных интервалов по месяцам (МСК)...")
# Устанавливаем часовой пояс Москвы (UTC+3)
tz_moscow = timezone(timedelta(hours=3))
now_msk = datetime.now(tz_moscow)

# Глобальный словарь для агрегации всех товаров за все периоды
all_time_grouped_products = {}
weeks_intervals = [] # Оставляем старое имя переменной

# Определяем первый день текущего месяца (точка отсчета)
first_day_current_month = now_msk.replace(day=1, hour=0, minute=0, second=0, microsecond=0)

# Генерируем интервалы для прошлых завершенных месяцев
for w in range(WEEKS_COUNT):
    # Вычисляем последний день целевого прошлого месяца (отнимаем 1 секунду)
    last_day_target_month = first_day_current_month - timedelta(seconds=1)
    # Определяем первый день целевого прошлого месяца
    first_day_target_month = last_day_target_month.replace(day=1, hour=0, minute=0, second=0, microsecond=0)
    
    since_date = first_day_target_month.strftime('%Y-%m-%dT00:00:00+03:00')
    to_date = last_day_target_month.strftime('%Y-%m-%dT23:59:59+03:00')
    
    # Метка для Excel в формате "ГГГГ-ММ" (например, "2026-06")
    week_label = first_day_target_month.strftime('%Y-%m')
    
    weeks_intervals.append({
        "since": since_date,
        "to": to_date,
        "label": week_label
    })
    
    # Сдвигаем точку отсчета назад для следующей итерации цикла
    first_day_current_month = first_day_target_month

for m in weeks_intervals:
    print(f"    - Месяц {m['label']}: {m['since']} .. {m['to']}")

# ==========================================
# 4. СБОР И ГРУППИРОВКА ДАННЫХ ИЗ OZON
# ==========================================
print(f"[3/7] Сбор данных из Ozon API за {len(weeks_intervals)} месяца(ев)...")
for week_idx, week_data in enumerate(weeks_intervals, start=1):
    print(f"\n  -- Месяц {week_idx}/{len(weeks_intervals)}: {week_data['label']} --")
    fbo_orders = []
    fbs_orders = []

    ozon_payload_fbo = {"filter": {"since": week_data["since"], "to": week_data["to"]}, "limit": 100}
    ozon_payload_fbs = {"filter": {"since": week_data["since"], "to": week_data["to"]}, "limit": 100}

    # Сбор FBO по курсору
    print("  [FBO] Запрос отправлений (постранично)...")
    fbo_page = 0
    while True:
        fbo_page += 1
        ozon_fbo_request_result = ozon_post(CLIENT_ID, API_KEY, URL_INFO_FBO, ozon_payload_fbo)
        current_postings = ozon_fbo_request_result.get('postings', [])
        fbo_orders += current_postings
        print(f"  [FBO] Страница {fbo_page}: получено {len(current_postings)} отправлений (всего: {len(fbo_orders)})")
        has_next = ozon_fbo_request_result.get('has_next', False)
        cursor = ozon_fbo_request_result.get('cursor', '')
        if has_next and cursor:
            ozon_payload_fbo['cursor'] = cursor
        else:
            break
    print(f"  [FBO] Итого за месяц: {len(fbo_orders)} отправлений")

    # Сбор FBS по курсору
    print("  [FBS] Запрос отправлений (постранично)...")
    fbs_page = 0
    while True:
        fbs_page += 1
        ozon_fbs_request_result = ozon_post(CLIENT_ID, API_KEY, URL_INFO_FBS, ozon_payload_fbs)
        current_postings = ozon_fbs_request_result.get('postings', [])
        fbs_orders += current_postings
        print(f"  [FBS] Страница {fbs_page}: получено {len(current_postings)} отправлений (всего: {len(fbs_orders)})")
        has_next = ozon_fbs_request_result.get('has_next', False)
        cursor = ozon_fbs_request_result.get('cursor', '')
        if has_next and cursor:
            ozon_payload_fbs['cursor'] = cursor
        else:
            break
    print(f"  [FBS] Итого за месяц: {len(fbs_orders)} отправлений")

    all_week_returns = []
    payload_returns = {
        "filter": {
            "logistic_return_date": {
                "time_from": week_data["since"],
                "time_to": week_data["to"]
            }
        },
        "last_id": 0,
        "limit": 500
    }
    
    print("  [RETURNS] Запрос возвратов (постранично)...")
    returns_page = 0
    while True:
        returns_page += 1
        res_returns = ozon_post(CLIENT_ID, API_KEY, URL_RETURNS_LIST, payload_returns)
        current_returns = res_returns.get('returns', [])
        all_week_returns += current_returns
        print(f"  [RETURNS] Страница {returns_page}: получено {len(current_returns)} возвратов (всего: {len(all_week_returns)})")

        has_next = res_returns.get('has_next', False)
        if has_next and current_returns:
            payload_returns['last_id'] = current_returns[-1].get('id', 0)
        else:
            break
    print(f"  [RETURNS] Итого за месяц: {len(all_week_returns)} возвратов")

    # === ПОДСЧЕТ КОЛИЧЕСТВА И СУММЫ ВОЗВРАТОВ С ОЧИСТКОЙ АРТИКУЛОВ ===
    week_returns_map = {}
    for ret in all_week_returns:
        product_ret = ret.get('product', {})
        if product_ret:
            raw_off_id = product_ret.get('offer_id')
            if raw_off_id:
                # --- МОДИФИКАЦИЯ ---
                off_id = clean_offer_id(raw_off_id)
                
                qty = product_ret.get('quantity', 0)
                price_str = product_ret.get('price', {}).get('price', 0)
                price_val = float(price_str) if price_str else 0.0
                total_return_amount = price_val * qty
                
                if off_id not in week_returns_map:
                    week_returns_map[off_id] = {"quantity": 0, "amount": 0.0}
                    
                week_returns_map[off_id]["quantity"] += qty
                week_returns_map[off_id]["amount"] += total_return_amount

    
    # Группируем продажи внутри текущей недели с модификацией артикулов
    current_week_postings = fbo_orders + fbs_orders
    week_products_map = {}
    
    for posting in current_week_postings:
        is_delivered = posting.get('status') in ['delivered', 'last_mile']
        
        for product in posting.get('products', []):
            raw_offer_id = product.get('offer_id')
            if not raw_offer_id:
                continue
            
            # --- МОДИФИКАЦИЯ: Схлопываем размеры в один базовый артикул ---
            offer_id = clean_offer_id(raw_offer_id)
            
            # Название берем без указания конкретного размера (для сгруппированного товара)
            name = product.get('name', 'Без названия')
            quantity = product.get('quantity', 0)
            price_per_item = float(product.get('price', {}).get('amount', 0))
            total_amount = price_per_item * quantity
            
            clean_qty = quantity if is_delivered else 0
            clean_amount = total_amount if is_delivered else 0.0
            
            if offer_id in week_products_map:
                week_products_map[offer_id]['quantity'] += quantity
                week_products_map[offer_id]['amount'] += total_amount
                week_products_map[offer_id]['clean_qty'] += clean_qty
                week_products_map[offer_id]['clean_amount'] += clean_amount
            else:
                week_products_map[offer_id] = {
                    "name": name,
                    "quantity": quantity,
                    "amount": total_amount,
                    "clean_qty": clean_qty,
                    "clean_amount": clean_amount
                }

                
    # === РАСЧЕТ ИТОГОВЫХ МЕТРИК И СРЕДНЕЙ ЦЕНЫ НЕДЕЛИ ===
    for offer_id, stats in week_products_map.items():
        clean_qty = stats['clean_qty']
        clean_amount = stats['clean_amount']
        
        # [НОВАЯ ЛОГИКА]: Средняя цена = сумма выкупов / количество выкупов
        if clean_qty > 0:
            avg_price = clean_amount / clean_qty
        else:
            avg_price = 0.0
            
        week_metrics = {
            "week_period": week_data["label"],
            "quantity": stats['quantity'],
            "amount": stats['amount'],
            "avg_price": avg_price,  # Записываем чистую среднюю цену выкупов
            "clean_qty": clean_qty,
            "clean_amount": clean_amount,
            "returns_quantity": week_returns_map.get(offer_id, {}).get('quantity', 0),
            "returns_amount": week_returns_map.get(offer_id, {}).get('amount', 0.0)
        }
        
        if offer_id not in all_time_grouped_products:
            all_time_grouped_products[offer_id] = {
                "offer_id": offer_id,
                "name": stats['name'],
                "weeks": []
            }
        
        all_time_grouped_products[offer_id]["weeks"].append(week_metrics)

    print(f"  [ГРУППИРОВКА] Уникальных артикулов после месяца {week_data['label']}: {len(all_time_grouped_products)}")

# Превращаем в плоский список
final_products_list = list(all_time_grouped_products.values())
print(f"\n[4/7] Сбор данных завершен. Всего уникальных сгруппированных артикулов: {len(final_products_list)}")

# ==========================================
# 5. ЗАПОЛНЕНИЕ ПРОПУЩЕННЫХ НЕДЕЛЬ
# ==========================================
print("[5/7] Заполнение пропущенных месяцев нулевыми значениями...")
for item in final_products_list:
    filled_weeks = []
    for week_data in weeks_intervals:
        existing_week = next((w for w in item["weeks"] if w["week_period"] == week_data["label"]), None)
        
        if existing_week:
            filled_weeks.append(existing_week)
        else:
            filled_weeks.append({
                "week_period": week_data["label"],
                "quantity": 0,
                "amount": 0.0,
                "avg_price": 0.0,
                "clean_qty": 0,
                "clean_amount": 0.0,
                "returns_quantity": 0,
                "returns_amount": 0.0
            })

    item["weeks"] = filled_weeks
print(f"[5/7] Заполнение месяцев завершено для {len(final_products_list)} артикулов.")

# ==========================================
# 6. СВЯЗЫВАНИЕ С ДАННЫМИ ИЗ 1С
# ==========================================
print("[6/7] Запрос остатков/каталога из 1C и связывание Brand/Group/Subgroup...")
request_result_1C = post_1C(LOGIN, PASSWORD)
items_info_from_1C = request_result_1C[0]['Stocks']
print(f"[6/7] Получено {len(items_info_from_1C)} позиций из 1C.")

stocks_1C_map = {}
for stock_item in items_info_from_1C:
    raw_articul = stock_item.get('Articul')
    if raw_articul:
        # ИСПРАВЛЕНИЕ: Очищаем артикул из 1С от размеров для правильного сопоставления
        articul = clean_offer_id(str(raw_articul))
        stocks_1C_map[articul] = stock_item

matched_count = 0
for item in final_products_list:
    offer_id = item['offer_id']
    stock_1C = stocks_1C_map.get(offer_id)
    
    if stock_1C:
        matched_count += 1
        brand = stock_1C.get('Brand', '')
        group = stock_1C.get('Group', '')
        subgroup = stock_1C.get('Subgroup', '')

        if not group or group == '':
            group = subgroup

        item['Brand'] = brand
        item['Group'] = group
        item['Subgroup'] = subgroup
    else:
        item['Brand'] = ''
        item['Group'] = ''
        item['Subgroup'] = ''

print(f"[6/7] Сопоставлено с 1C: {matched_count} из {len(final_products_list)} артикулов "
      f"(без сопоставления: {len(final_products_list) - matched_count}).")

# ==========================================
# 7. ГЕНЕРАЦИЯ ФИНАЛЬНОГО EXCEL-ОТЧЕТА
# ==========================================
print("[7/7] Формирование Excel-отчета...")
columns_data = []

for item in final_products_list:
    row_base = {
        ("Товар", "Артикул"): item.get('offer_id'),
        ("Товар", "Наименование"): item.get('name'),
        ("Товар", "Бренд"): item.get('Brand'),
        ("Товар", "Группа"): item.get('Group'),
        ("Товар", "Подгруппа"): item.get('Subgroup'),
    }

    
    # Оставляем недели в исходном порядке убывания (от свежей к старой)
    descending_weeks = item.get('weeks', [])
    
    for idx, w in enumerate(descending_weeks):
        w_label = f"МЕСЯЦ {w['week_period']}"

        
        # -----------------------------------------------------------
        # ИСПРАВЛЕНИЕ (УДАЛЯЕМ ВЫЧИТАНИЕ И ЗАМЕНЯЕМ НА ЭТИ ДВЕ СТРОКИ):
        clean_qty = w.get('clean_qty', 0)
        clean_amount = w.get('clean_amount', 0.0)
        # -----------------------------------------------------------
        
        pct_amount = 0.0
        pct_qty = 0.0
        
        # Ниже идёт блок расчёта процентов, его тоже обновляем под новые ключи:
        if idx < len(descending_weeks) - 1:
            older_w = descending_weeks[idx + 1]
            
            # ИСПРАВЛЕНИЕ: здесь тоже заменяем старые формулы на чистые ключи
            prev_clean_qty = older_w.get('clean_qty', 0)
            prev_clean_amount = older_w.get('clean_amount', 0.0)
            
            if prev_clean_amount > 0:
                pct_amount = ((clean_amount - prev_clean_amount) / prev_clean_amount) * 100
            if prev_clean_qty > 0:
                pct_qty = ((clean_qty - prev_clean_qty) / prev_clean_qty) * 100
                
        row_base[(w_label, "Сумма заказов")] = w['amount']
        row_base[(w_label, "Количество заказов")] = w['quantity']
        row_base[(w_label, "Выкупы кол-во")] = clean_qty
        row_base[(w_label, "Выкупы сумма")] = clean_amount
        row_base[(w_label, "Средняя цена месяца")] = w['avg_price'] # Вместо "Средняя цена недели"
        row_base[(w_label, "% сумма")] = f"{pct_amount:+.1f}%" if pct_amount != 0 else "0.0%"
        row_base[(w_label, "% выкупы")] = f"{pct_qty:+.1f}%" if pct_qty != 0 else "0.0%"
        
    columns_data.append(row_base)

# Создаем DataFrame
df = pd.DataFrame(columns_data)
print(f"[7/7] DataFrame собран: {len(df)} строк, {len(df.columns)} колонок.")

os.makedirs("reports", exist_ok=True)
output_filename = os.path.join("reports", "Отчет_Продаж_Месяцы.xlsx")

try:
    # 1. Записываем чистые данные без шапки и без индексов напрямую со 3-й строки
    print(f"[7/7] Запись данных в файл: {output_filename}...")
    df.to_excel(output_filename, header=False, index=False, startrow=2)

    # 2. С помощью openpyxl дорисовываем красивую двухэтажную шапку сверху
    print("[7/7] Оформление шапки и стилей Excel...")
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
    
    wb = openpyxl.load_workbook(output_filename)
    ws = wb.active
    
    # Списки уникальных верхних категорий для объединения
    headers_tuples = list(df.columns)
    
    # Записываем второй ряд названий колонок (Строка 2)
    for col_idx, (top, sub) in enumerate(headers_tuples, start=1):
        ws.cell(row=2, column=col_idx, value=sub)
        
    # Записываем и объединяем первый ряд (Строка 1)
    current_top = None
    start_col = 1
    
    for col_idx, (top, sub) in enumerate(headers_tuples, start=1):
        ws.cell(row=1, column=col_idx, value=top)
        
        if current_top is None:
            current_top = top
            start_col = col_idx
        elif top != current_top or col_idx == len(headers_tuples):
            end_col = col_idx - 1 if top != current_top else col_idx
            if end_col > start_col:
                ws.merge_cells(start_row=1, start_column=start_col, end_row=1, end_column=end_col)
            
            current_top = top
            start_col = col_idx
            if col_idx == len(headers_tuples) and top != headers_tuples[col_idx-2]:
                pass 
                
    # === ФИНАЛЬНОЕ СТИЛИСТИЧЕСКОЕ ОФОРМЛЕНИЕ ТАБЛИЦЫ ===
    font_bold = Font(name="Calibri", size=11, bold=True)
    font_regular = Font(name="Calibri", size=11, bold=False)
    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    
    # Тонкая серая граница для сетки таблицы
    thin_side = Side(border_style="thin", color="D3D3D3")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    
    # Цветные заливки для колонок с процентами
    green_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid") # Мягкий зеленый
    red_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")   # Мягкий красный
    
    # Форматирование двухэтажной шапки (Строки 1 и 2)
    for row in [1, 2]:
        for cell in ws[row]:
            cell.font = font_bold
            cell.alignment = align_center
            cell.border = grid_border
            
    # Форматирование данных, округление и подсветка процентов (Начиная с 3 строки)
    for row_idx in range(3, ws.max_row + 1):
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = font_regular
            cell.border = grid_border
            
            # Забираем название подколонки из второй строки шапки
            sub_header = ws.cell(row=2, column=col_idx).value
            
            # Текстовые колонки товара (Артикул, Название, Бренд и т.д.)
            if col_idx <= 5:
                cell.alignment = align_left
                continue
                
            # Обработка числовых колонок и процентов
            val = cell.value
            if val is not None:
                # Если это колонка с процентами (данные пришли в виде строки "+15.3%")
                if sub_header in ["% сумма", "% выкупы"] and isinstance(val, str):
                    cell.alignment = align_center
                    # Выделяем цветом в зависимости от знака
                    if val.startswith("+") and val != "+0.0%":
                        cell.fill = green_fill
                    elif val.startswith("-") and val != "-0.0%":
                        cell.fill = red_fill
                
                # Если это финансовые колонки — округляем до копеек и выравниваем по правому краю
                elif sub_header in ["Сумма заказов", "Выкупы сумма", "Средняя цена месяца"]:
                    try:
                        cell.value = round(float(val), 2)
                        cell.number_format = '#,##0.00'  # Красивый денежный формат в Excel
                        cell.alignment = align_right
                    except ValueError:
                        pass
                
                # Колонки с количеством штук
                elif sub_header in ["Количество заказов", "Выкупы кол-во", "returns_quantity"]:
                    cell.alignment = align_right

    # 4. Автоматический подбор ширины колонок
        # 4. Автоматический подбор ширины колонок
    for col in ws.columns:
        max_len = 0
        # ИСПРАВЛЕНИЕ: берем номер колонки у первой ячейки в столбце (col[0])
        col_idx = col[0].column
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(max_len + 3, 13)
        
    wb.save(output_filename)
    print(f"\n[ОК] Отчет успешно сгенерирован и оформлен: {output_filename}")

except PermissionError:
    print(f"\n[!!!] Ошибка: Не удалось сохранить отчет. Закройте файл {output_filename} в Excel и запустите скрипт заново.")

print(f"Всего внесено строк с товарами: {len(df)}")
print("=" * 60)
print("[ФИНИШ] Работа скрипта завершена.")
print("=" * 60)
