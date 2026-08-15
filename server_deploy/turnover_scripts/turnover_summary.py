import os
import re
from datetime import datetime

import pandas as pd

# ==========================================
# СВОДНЫЙ ОТЧЕТ ПО ОБОРАЧИВАЕМОСТИ (НЕДЕЛЯ К НЕДЕЛЕ)
# ==========================================
# Не ходит в Ozon/1C вообще — читает уже готовые снимки turnover_report.py
# из архива (reports_turnover_archive/, см. web_dashboard/app.py) и строит
# по одной строке на снимок с суммарными показателями по всему аккаунту.
#
# Архив содержит копию КАЖДОГО рабочего запуска отчета по оборачиваемости —
# если его гоняли чаще раза в неделю (вручную, для проверки и т.п.), в сводку
# попадает только один снимок на каждые MIN_GAP_DAYS дней, чтобы не дублировать
# соседние недели и не искажать разницу "неделя к неделе".
#
# Если сводка уже существует, новые запуски ДОПИСЫВАЮТ в нее только те архивные
# снимки, что позже последней уже учтенной даты (с тем же фильтром MIN_GAP_DAYS) —
# старые строки не пересчитываются. Если сводки еще нет — она строится с нуля из
# всего архива. В обоих случаях это одна и та же кнопка "создать/обновить сводку".

print("=" * 60)
print("[СТАРТ] Сводный отчет по оборачиваемости (неделя к неделе)")
print("=" * 60)

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ARCHIVE_DIR = os.path.join(REPO_ROOT, "reports_turnover_archive")
OUTPUT_DIR = os.path.join(REPO_ROOT, "reports_turnover")
OUTPUT_PATH = os.path.join(OUTPUT_DIR, "Сводная_Оборачиваемость.xlsx")

MIN_GAP_DAYS = 5

ORDERS_COL = "Количество заказов FBO за 28 дней"
REQUIRED_COLUMNS = ["Название", "Остаток FBO", ORDERS_COL, "Остаток по себестоимости",
                    "Себестоимость проданных", "Прогноз размещения до конца месяца",
                    "Платное хранение, шт"]

# ==========================================
# 1. СУЩЕСТВУЮЩАЯ СВОДКА + НОВЫЕ СНИМКИ ИЗ АРХИВА
# ==========================================
print("[1/4] Проверка существующей сводки и поиск архивных отчетов...")
os.makedirs(ARCHIVE_DIR, exist_ok=True)

date_prefix_pattern = re.compile(r'^(\d{4}-\d{2}-\d{2})_')
candidates = []
for name in os.listdir(ARCHIVE_DIR):
    if not name.endswith(".xlsx") or name.startswith("~$"):
        continue
    match = date_prefix_pattern.match(name)
    if not match:
        print(f"  [!] Пропускаю файл без даты в имени: {name}")
        continue
    snapshot_date = datetime.strptime(match.group(1), "%Y-%m-%d").date()
    candidates.append((snapshot_date, name))

candidates.sort(key=lambda c: c[0])
print(f"[1/4] Найдено архивных файлов оборачиваемости: {len(candidates)}")

# Если сводка уже есть, читаем ее (кроме служебной строки "Разница в % ...") и
# дописываем только снимки позже последней уже учтенной даты — старые строки не
# трогаем и не пересчитываем.
existing_rows = []
last_included_date = None
if os.path.exists(OUTPUT_PATH):
    try:
        existing_df = pd.read_excel(OUTPUT_PATH)
        existing_df = existing_df[pd.to_datetime(existing_df["Дата"], errors="coerce").notna()]
        for _, r in existing_df.iterrows():
            row = r.to_dict()
            row["Дата"] = pd.to_datetime(row["Дата"]).date()
            existing_rows.append(row)
        if existing_rows:
            last_included_date = existing_rows[-1]["Дата"]
            print(f"  [=] Уже есть сводка: {len(existing_rows)} недель, последняя дата {last_included_date} — дописываю новые снимки после нее")
    except Exception as exc:
        print(f"  [!] Не удалось прочитать существующую сводку ({exc}) — пересобираю с нуля")
        existing_rows = []
        last_included_date = None

# Между соседними снимками, попадающими в сводку, должно быть не меньше
# MIN_GAP_DAYS дней — более частые повторные прогоны схлопываются в один.
selected = []
for snapshot_date, name in candidates:
    if last_included_date is not None and snapshot_date <= last_included_date:
        continue
    if last_included_date is None or (snapshot_date - last_included_date).days >= MIN_GAP_DAYS:
        selected.append((snapshot_date, name))
        last_included_date = snapshot_date
    else:
        print(f"  [-] Пропускаю {name} — меньше {MIN_GAP_DAYS} дней после предыдущего снимка")

print(f"[1/4] Новых снимков для добавления в сводку: {len(selected)}")

if not selected and not existing_rows:
    print("\n[!!!] Нет ни одного архивного отчета оборачиваемости — сводку строить не из чего.")
    print("      Сначала выполните хотя бы один рабочий (не тестовый) запуск отчета 'Оборачиваемость'.")
    raise SystemExit(1)

if not selected:
    print("[1/4] Новых снимков нет — сводка уже актуальна, обновляю только оформление файла.")

# ==========================================
# 2. АГРЕГАЦИЯ КАЖДОГО НОВОГО СНИМКА В ОДНУ СТРОКУ
# ==========================================
print("[2/4] Чтение и агрегация новых снимков...")
new_rows = []
for snapshot_date, name in selected:
    path = os.path.join(ARCHIVE_DIR, name)
    try:
        df = pd.read_excel(path)
    except Exception as exc:
        print(f"  [!] Не удалось прочитать {name}, пропускаю: {exc}")
        continue

    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        print(f"  [!] В {name} нет колонок {missing} (старый формат отчета?) — пропускаю")
        continue

    # Строки-листья (реальные артикулы с размером) — у них заполнено и "Артикул",
    # и "Название". Строки-подытоги (категория/базовый артикул без размера) в сумму
    # не берем, иначе задвоим числа — категория и так уже равна сумме своих детей.
    leaf = df[df["Название"].notna()].copy()
    leaf[ORDERS_COL] = leaf[ORDERS_COL].fillna(0)
    no_movement = leaf[leaf[ORDERS_COL] == 0]

    fbo_stock = leaf["Остаток FBO"].sum()
    orders_28d = leaf[ORDERS_COL].sum()
    stock_cost_value = leaf["Остаток по себестоимости"].sum()
    sold_cost_value = leaf["Себестоимость проданных"].sum()
    placement_forecast = leaf["Прогноз размещения до конца месяца"].sum()
    paid_storage_qty = leaf["Платное хранение, шт"].sum()
    paid_storage_sku = int((leaf["Платное хранение, шт"] > 0).sum())

    no_movement_sku = len(no_movement)
    no_movement_units = no_movement["Остаток FBO"].sum()
    no_movement_cost = no_movement["Остаток по себестоимости"].sum()

    # Оборачиваемость в днях, посчитанная в деньгах на уровне всего аккаунта
    # (а не по штукам на товар, как в самом отчете) — Days Inventory Outstanding:
    # (остаток по себестоимости / себестоимость проданного за период) * дней в периоде.
    turnover_overall = round(stock_cost_value / sold_cost_value * 28, 1) if sold_cost_value else 0

    new_rows.append({
        "Дата": snapshot_date,
        "Остаток FBO": round(fbo_stock),
        "Заказы FBO за 28 дней": round(orders_28d),
        "Остаток FBO в рублях по себестоимости": round(stock_cost_value, 2),
        "Кол-во SKU без движения": no_movement_sku,
        "Товары без движения кол-во": round(no_movement_units),
        "Оборачиваемость общая": turnover_overall,
        "Себестоимость проданного товара": round(sold_cost_value, 2),
        "Товары без движения в себестоимости": round(no_movement_cost, 2),
        "Прогноз платности до конца месяца": round(placement_forecast, 2),
        "Платно товаров кол-во": round(paid_storage_qty),
        "Платно товаров SKU": paid_storage_sku,
    })
    print(f"  [+] {snapshot_date}: остаток {round(fbo_stock)} шт, заказы(28д) {round(orders_28d)} шт")

print(f"[2/4] Новых строк собрано: {len(new_rows)}")

rows = existing_rows + new_rows

if not rows:
    print("\n[!!!] Ни один архивный файл не удалось агрегировать — сводку строить не из чего.")
    raise SystemExit(1)

# ==========================================
# 3. РАЗНИЦА НЕДЕЛЯ К НЕДЕЛЕ (ПОСЛЕДНИЕ ДВА СНИМКА)
# ==========================================
print("[3/4] Расчет разницы неделя к неделе (последние два снимка)...")
metric_cols = [c for c in rows[0].keys() if c != "Дата"]
diff_row = {"Дата": "Разница в % неделя к неделе"}
if len(rows) >= 2:
    prev_row, curr_row = rows[-2], rows[-1]
    for col in metric_cols:
        prev_val = prev_row[col]
        curr_val = curr_row[col]
        diff_row[col] = f"{((curr_val - prev_val) / prev_val * 100):+.1f}%" if prev_val else "0.0%"
else:
    for col in metric_cols:
        diff_row[col] = "0.0%"

# ==========================================
# 4. ГЕНЕРАЦИЯ EXCEL-ФАЙЛА
# ==========================================
print("[4/4] Формирование Excel-файла...")
os.makedirs(OUTPUT_DIR, exist_ok=True)
df_out = pd.DataFrame(rows + [diff_row], columns=["Дата"] + metric_cols)

try:
    df_out.to_excel(OUTPUT_PATH, index=False)

    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side

    wb = openpyxl.load_workbook(OUTPUT_PATH)
    ws = wb.active

    font_bold = Font(name="Calibri", size=11, bold=True)
    font_regular = Font(name="Calibri", size=11, bold=False)
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    thin_side = Side(border_style="thin", color="D3D3D3")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for cell in ws[1]:
        cell.font = font_bold
        cell.alignment = align_left
        cell.border = grid_border

    for row_idx in range(2, ws.max_row + 1):
        is_diff_row = (row_idx == ws.max_row)
        for cell in ws[row_idx]:
            cell.font = font_bold if is_diff_row else font_regular
            cell.alignment = align_left if cell.column == 1 else align_right
            cell.border = grid_border

    for col in ws.columns:
        max_len = 0
        col_letter = openpyxl.utils.get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(max_len + 3, 13)

    wb.save(OUTPUT_PATH)
    print(f"\n[ОК] Сводный отчет сохранен: {OUTPUT_PATH}")

except PermissionError:
    print(f"\n[!!!] Ошибка: Не удалось сохранить файл. Закройте {OUTPUT_PATH} в Excel и запустите скрипт заново.")

print(f"Недель в сводке: {len(rows)}")
print("=" * 60)
print("[ФИНИШ] Работа скрипта завершена.")
print("=" * 60)
