import json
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
# если его гоняли чаще раза в неделю (вручную, для проверки и т.п.), по
# умолчанию в сводку попадает только один снимок на каждые MIN_GAP_DAYS дней
# (чтобы не дублировать соседние недели и не искажать разницу "неделя к неделе").
# Этот автоматический выбор можно переопределить вручную галочками "В сводке"
# на странице /archive — переопределения хранятся в SELECTION_FILE
# (reports_turnover_archive/.summary_selection.json, ключ — имя файла, значение
# — true/false) и имеют приоритет над автоматическим выбором. ВНИМАНИЕ: та же
# логика (MIN_GAP_DAYS + чтение SELECTION_FILE) продублирована в
# web_dashboard/app.py (list_archive_groups/compute_turnover_summary_selection)
# для отображения галочек — при изменении MIN_GAP_DAYS или формата
# SELECTION_FILE нужно поправить оба места.
#
# Результат перезаписывается заново при каждом запуске (не дописывается) —
# это одновременно и "создать сводку", и "обновить сводку".

print("=" * 60)
print("[СТАРТ] Сводный отчет по оборачиваемости (неделя к неделе)")
print("=" * 60)

REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ARCHIVE_DIR = os.path.join(REPO_ROOT, "reports_turnover_archive")
OUTPUT_DIR = os.path.join(REPO_ROOT, "reports_turnover")
OUTPUT_PATH = os.path.join(OUTPUT_DIR, "Сводная_Оборачиваемость.xlsx")
SELECTION_FILE = os.path.join(ARCHIVE_DIR, ".summary_selection.json")

MIN_GAP_DAYS = 5

ORDERS_COL = "Количество заказов FBO за 28 дней"
PAID_STORAGE_COL = "Платное хранение"
REQUIRED_COLUMNS = ["Название", "Остаток FBO", ORDERS_COL, "Остаток по себестоимости",
                    "Себестоимость проданных", "Прогноз размещения до конца месяца",
                    PAID_STORAGE_COL]

# ==========================================
# 1. СПИСОК АРХИВНЫХ СНИМКОВ (АВТОВЫБОР + РУЧНЫЕ ПЕРЕОПРЕДЕЛЕНИЯ)
# ==========================================
print("[1/4] Поиск архивных отчетов оборачиваемости...")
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

# Автоматический выбор: между соседними снимками, попадающими в сводку,
# должно быть не меньше MIN_GAP_DAYS дней — более частые повторные прогоны
# схлопываются в один (по умолчанию остается более ранний в паре).
auto_selected = {}
last_included_date = None
for snapshot_date, name in candidates:
    if last_included_date is None or (snapshot_date - last_included_date).days >= MIN_GAP_DAYS:
        auto_selected[name] = True
        last_included_date = snapshot_date
    else:
        auto_selected[name] = False

# Ручные переопределения с /archive (галочки "В сводке") имеют приоритет над
# автоматическим выбором — снимаем нежелательный автовыбор (например, пятничный
# отчет, который не оставляет 5+ дней до нужного понедельничного) и добавляем
# те, что алгоритм пропустил.
try:
    with open(SELECTION_FILE, "r", encoding="utf-8") as f:
        overrides = json.load(f)
except (FileNotFoundError, json.JSONDecodeError):
    overrides = {}

selected = []
for snapshot_date, name in candidates:
    is_selected = overrides.get(name, auto_selected[name])
    if is_selected:
        selected.append((snapshot_date, name))
    else:
        print(f"  [-] Пропускаю {name} — не входит в сводку (авто или вручную)")

print(f"[1/4] Итого снимков для сводки: {len(selected)}")

if not selected:
    print("\n[!!!] Нет ни одного архивного отчета оборачиваемости, отмеченного для сводки — строить не из чего.")
    print("      Сначала выполните хотя бы один рабочий (не тестовый) запуск отчета 'Оборачиваемость',")
    print("      либо проверьте галочки 'В сводке' на странице /archive.")
    raise SystemExit(1)

# ==========================================
# 2. АГРЕГАЦИЯ КАЖДОГО СНИМКА В ОДНУ СТРОКУ
# ==========================================
print("[2/4] Чтение и агрегация каждого снимка...")
rows = []
for snapshot_date, name in selected:
    path = os.path.join(ARCHIVE_DIR, name)
    try:
        df = pd.read_excel(path)
    except Exception as exc:
        print(f"  [!] Не удалось прочитать {name}, пропускаю: {exc}")
        continue

    # Обратная совместимость со старыми архивными файлами (до 25.08.2026), где
    # эта колонка называлась "Платное хранение, шт" — переименовываем на лету,
    # чтобы старые недели не выпадали из сводки после переименования колонки
    # в turnover_report.py.
    if "Платное хранение, шт" in df.columns and PAID_STORAGE_COL not in df.columns:
        df = df.rename(columns={"Платное хранение, шт": PAID_STORAGE_COL})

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

    # "Платное хранение" должно быть целым количеством штук — если у большинства
    # ненулевых значений есть дробная часть, это признак того, что ручная выгрузка
    # Ozon "Стоимость размещения" на момент генерации ЭТОГО конкретного снимка
    # съехала по колонкам (Ozon периодически меняет раскладку столбцов, см. правку
    # от 25.08.2026 в turnover_report.py) и в колонку попали деньги, а не штуки.
    # В этом случае не тащим заведомо мусорные числа в сводку — оставляем эти два
    # показателя пустыми для недели, остальные метрики недели остаются в силе.
    paid_storage = leaf[PAID_STORAGE_COL].fillna(0)
    nonzero_paid_storage = paid_storage[paid_storage > 0]
    looks_broken = (
        len(nonzero_paid_storage) > 0
        and (abs(nonzero_paid_storage - nonzero_paid_storage.round()) > 0.01).mean() > 0.5
    )
    if looks_broken:
        print(f"  [!] В {name} колонка '{PAID_STORAGE_COL}' похожа на суммы в рублях, а не штуки "
              f"(дробные значения у {len(nonzero_paid_storage)} товаров) — вероятно, при выгрузке "
              f"этого отчета из Ozon съехали колонки. 'Платно товаров кол-во'/'Платно товаров SKU' "
              f"для этой недели оставлены пустыми, остальные метрики посчитаны как обычно.")
        paid_storage_qty = None
        paid_storage_sku = None
    else:
        paid_storage_qty = round(paid_storage.sum())
        paid_storage_sku = int((paid_storage > 0).sum())

    no_movement_sku = len(no_movement)
    no_movement_units = no_movement["Остаток FBO"].sum()
    no_movement_cost = no_movement["Остаток по себестоимости"].sum()

    # Оборачиваемость в днях, посчитанная в деньгах на уровне всего аккаунта
    # (а не по штукам на товар, как в самом отчете) — Days Inventory Outstanding:
    # (остаток по себестоимости / себестоимость проданного за период) * дней в периоде.
    turnover_overall = round(stock_cost_value / sold_cost_value * 28, 1) if sold_cost_value else 0

    rows.append({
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
        "Платно товаров кол-во": paid_storage_qty,
        "Платно товаров SKU": paid_storage_sku,
    })
    print(f"  [+] {snapshot_date}: остаток {round(fbo_stock)} шт, заказы(28д) {round(orders_28d)} шт")

print(f"[2/4] Строк собрано: {len(rows)}")

if not rows:
    print("\n[!!!] Ни один архивный файл не удалось агрегировать — сводку строить не из чего.")
    raise SystemExit(1)

# ==========================================
# 3. РАЗНИЦА НЕДЕЛЯ К НЕДЕЛЕ (ПОСЛЕДНИЕ ДВЕ ДОСТУПНЫЕ ТОЧКИ ПО КАЖДОЙ КОЛОНКЕ)
# ==========================================
# Считаем разницу по каждой колонке НЕЗАВИСИМО, беря последние два снимка, где
# именно эта колонка не пустая — а не слепо "последние две строки таблицы".
# Иначе если у одной недели конкретная метрика помечена как недоступная (см.
# защиту от битых данных платного хранения выше), "н/д" в этой колонке висело
# бы до следующего запуска — а так сравнение просто пропускает сломанную неделю
# и берет ближайшую валидную пару.
print("[3/4] Расчет разницы неделя к неделе (по каждой колонке отдельно)...")
metric_cols = [c for c in rows[0].keys() if c != "Дата"]
diff_row = {"Дата": "Разница в % неделя к неделе"}
for col in metric_cols:
    available = [r[col] for r in rows if r[col] is not None]
    if len(available) >= 2:
        prev_val, curr_val = available[-2], available[-1]
        diff_row[col] = f"{((curr_val - prev_val) / prev_val * 100):+.1f}%" if prev_val else "0.0%"
    else:
        diff_row[col] = "н/д"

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
