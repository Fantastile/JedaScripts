"""
Веб-интерфейс для запуска report-скриптов JedaScripts по кнопке в браузере
и скачивания готовых отчётов из reports_grouped/ и reports_flat/.

Полностью независим от Node/PM2-процесса jeda-seller, который может быть
запущен на этом же сервере — отдельный Python-процесс на своём порту.

Ожидаемая структура репозитория (уже такая в JedaScripts):
    JedaScripts/
    ├── grouped_scripts/    -> reports_grouped/
    ├── flat_scripts/       -> reports_flat/
    ├── keys.env            (Ozon/1C credentials, читают сами report-скрипты)
    └── web_dashboard/
        ├── app.py          <- этот файл
        ├── requirements.txt
        └── .env            (свои креды для basic auth + порт, см. .env.example)

BASE_DIR вычисляется на уровень выше этой папки — так же, как REPO_ROOT
в самих report-скриптах — чтобы app.py видел grouped_scripts/flat_scripts/
reports_grouped/reports_flat независимо от текущей рабочей директории запуска.
"""

import gzip
import json
import os
import re
import shutil
import subprocess
import sys
import threading
import time
from datetime import datetime, timedelta, timezone

MSK = timezone(timedelta(hours=3))


def today_msk():
    return datetime.now(MSK).date().isoformat()

from dotenv import load_dotenv
from flask import Flask, Response, request, render_template_string, send_from_directory

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Полный stdout/stderr каждого запуска пишется сюда отдельным файлом
# (создаётся при первом запуске, если ещё не существует)
LOGS_DIR = os.path.join(BASE_DIR, "logs")
os.makedirs(LOGS_DIR, exist_ok=True)

# Свои учётные данные (логин/пароль/порт) — отдельно от keys.env,
# который читают report-скрипты для доступа к Ozon/1C
load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"))

BASIC_AUTH_USER = os.environ.get("BASIC_AUTH_USER", "jeda")
BASIC_AUTH_PASSWORD = os.environ.get("BASIC_AUTH_PASSWORD", "change-me")
WEB_PORT = int(os.environ.get("WEB_PORT", "8090"))

# Явный whitelist "ключ -> (путь к скрипту, папка с результатом)".
# Путь к запускаемому скрипту НИКОГДА не собирается из пользовательского
# ввода напрямую — только через этот словарь, иначе возможен command injection.
SCRIPTS = {
    "grouped_weeks_articles":  ("grouped_scripts/weeks_report.py",         "reports_grouped"),
    "grouped_weeks_groups":    ("grouped_scripts/weeks_groups_report.py",  "reports_grouped"),
    "grouped_months_articles": ("grouped_scripts/months_report.py",        "reports_grouped"),
    "grouped_months_groups":   ("grouped_scripts/months_groups_report.py", "reports_grouped"),
    "flat_weeks_articles":     ("flat_scripts/weeks_report.py",            "reports_flat"),
    "flat_weeks_groups":       ("flat_scripts/weeks_groups_report.py",     "reports_flat"),
    "flat_months_articles":    ("flat_scripts/months_report.py",           "reports_flat"),
    "flat_months_groups":      ("flat_scripts/months_groups_report.py",    "reports_flat"),
    "turnover":                ("turnover_scripts/turnover_report.py",     "reports_turnover"),
    "turnover_summary":        ("turnover_scripts/turnover_summary.py",    "reports_turnover"),
    "pricing":                 ("pricing_scripts/pricing_report.py",       "reports_pricing"),
}

# Подписи для кнопок на странице
LABELS = {
    "grouped_weeks_articles":  "Недели · Артикулы",
    "grouped_weeks_groups":    "Недели · Группы",
    "grouped_months_articles": "Месяцы · Артикулы",
    "grouped_months_groups":   "Месяцы · Группы",
    "flat_weeks_articles":     "Недели · Артикулы",
    "flat_weeks_groups":       "Недели · Группы",
    "flat_months_articles":    "Месяцы · Артикулы",
    "flat_months_groups":      "Месяцы · Группы",
    "turnover":                "Оборачиваемость",
    "turnover_summary":        "Сводный отчёт (неделя к неделе)",
    "pricing":                 "Расчёт цены",
}

# Отчет об оборачиваемости берет часть колонок из отчетов Ozon, которые нельзя
# получить через API (см. комментарии в turnover_scripts/turnover_report.py) —
# их обязан вручную скачать и загрузить через дашборд человек перед запуском.
# ключ формы -> (подстрока для поиска в имени файла — та же самая, которую ищет
# сам turnover_report.py, человекочитаемая подпись, обязателен ли файл).
# Отчет за прошлую неделю необязателен — это собственный прошлый вывод скрипта
# (Отчет_Оборачиваемость_*.xlsx), которым заполняются колонки начала периода;
# без него turnover_report.py просто оставляет их нулевыми.
TURNOVER_UPLOADS = {
    "price_file":    ("Шаблон для обновления цен", "Шаблон для обновления цен", True),
    "storage_file":  ("Стоимость размещения", "Стоимость размещения по товарам на складе Ozon", True),
    "previous_file": ("Отчет_Оборачиваемость", "Отчет за прошлую неделю", False),
}
TURNOVER_INPUT_DIR = os.path.join(BASE_DIR, "reports_turnover_input")
os.makedirs(TURNOVER_INPUT_DIR, exist_ok=True)

# Какие снимки из reports_turnover_archive/ попадают в сводный отчет (кнопка
# "Сводный отчёт" выше) — отображается галочками "В сводке" в архиве и
# управляется отсюда же. По умолчанию используется автоматический выбор (не
# меньше SUMMARY_MIN_GAP_DAYS дней между соседними снимками, см. ниже), но его
# можно переопределить вручную — переопределения хранятся в SUMMARY_SELECTION_FILE
# (имя файла -> true/false) и имеют приоритет над автовыбором.
# ВНИМАНИЕ: turnover_scripts/turnover_summary.py (сам генератор сводки) читает
# тот же SUMMARY_SELECTION_FILE и содержит независимую копию этой же логики
# автовыбора — при изменении SUMMARY_MIN_GAP_DAYS или формата файла поправить
# нужно оба места.
SUMMARY_MIN_GAP_DAYS = 5
SUMMARY_SELECTION_FILE = os.path.join(BASE_DIR, "reports_turnover_archive", ".summary_selection.json")
SUMMARY_DATE_PREFIX_PATTERN = re.compile(r'^(\d{4}-\d{2}-\d{2})_')


def load_summary_overrides():
    if not os.path.exists(SUMMARY_SELECTION_FILE):
        return {}
    try:
        with open(SUMMARY_SELECTION_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, json.JSONDecodeError):
        return {}


def save_summary_overrides(overrides):
    os.makedirs(os.path.dirname(SUMMARY_SELECTION_FILE), exist_ok=True)
    with open(SUMMARY_SELECTION_FILE, "w", encoding="utf-8") as f:
        json.dump(overrides, f, ensure_ascii=False, indent=2)


def compute_turnover_summary_selection(archive_filenames):
    """Имя файла -> (дата снимка или None, входит ли в сводку). Файлы без даты
    в начале имени (не по нашему формату) получают дату None и всегда False —
    сам turnover_summary.py такие тоже пропускает."""
    candidates = []
    for name in archive_filenames:
        match = SUMMARY_DATE_PREFIX_PATTERN.match(name)
        if match:
            candidates.append((datetime.strptime(match.group(1), "%Y-%m-%d").date(), name))
    candidates.sort(key=lambda c: c[0])

    auto_selected = {}
    last_included_date = None
    for snapshot_date, name in candidates:
        if last_included_date is None or (snapshot_date - last_included_date).days >= SUMMARY_MIN_GAP_DAYS:
            auto_selected[name] = True
            last_included_date = snapshot_date
        else:
            auto_selected[name] = False

    overrides = load_summary_overrides()
    dates_by_name = {name: snapshot_date for snapshot_date, name in candidates}
    return {
        name: (dates_by_name.get(name), overrides.get(name, auto_selected.get(name, False)))
        for name in archive_filenames
    }

# "Тестовый запуск" (см. run_script_in_background) кладёт результат в
# "<папка>_test" рядом с обычной — те же 3 папки результатов, с суффиксом.
TEST_FOLDER_SUFFIX = "_test"
# Рабочий (не тестовый) запуск, наоборот, копирует результат ещё и в "<папка>_archive" —
# папка "быстрого доступа" (reports_grouped и т.п.) остаётся как есть (последний
# прогон), а в архиве копится вся история, файл за файлом, с датой в имени.
ARCHIVE_FOLDER_SUFFIX = "_archive"
REPORT_OUTPUT_FOLDERS = tuple(sorted(set(pair[1] for pair in SCRIPTS.values())))
ALLOWED_REPORT_FOLDERS = (
    REPORT_OUTPUT_FOLDERS
    + tuple(f + TEST_FOLDER_SUFFIX for f in REPORT_OUTPUT_FOLDERS)
    + tuple(f + ARCHIVE_FOLDER_SUFFIX for f in REPORT_OUTPUT_FOLDERS)
)

# Подписи состояний для пилюли статуса на странице
STATE_LABELS = {
    "idle": "не запускался сегодня",
    "running": "выполняется…",
    "done": "готово",
    "error": "ошибка",
}

# Статус последнего запуска каждого скрипта: idle / running / done / error.
# started_at (unix-время) заполняется при запуске — от него /status считает,
# сколько секунд уже идёт генерация, независимо от перезагрузок страницы в браузере.
# finished_date (дата по МСК) — на какой день пришлось завершение; index()
# показывает "готово"/"ошибка" только пока finished_date == сегодня, на следующий
# день статус на экране сам "сбрасывается" на "не запускался сегодня" (см. index()).
run_status = {
    key: {"state": "idle", "message": "", "started_at": None, "log_file": None, "finished_date": None}
    for key in SCRIPTS
}
run_lock = threading.Lock()

app = Flask(__name__)


@app.after_request
def compress_html(response):
    # У провайдера что-то виснет на крупных незашифрованных text/html-ответах
    # (проверено: тот же контент по /download отдаётся мгновенно, а HTML-страница
    # зависает после ~5.7 КБ) — сжимаем HTML через gzip, чтобы по сети шёл
    # уже не обычный текст, а gzip-поток.
    if (
        response.content_type
        and response.content_type.startswith("text/html")
        and "gzip" in request.headers.get("Accept-Encoding", "")
        and not response.direct_passthrough
    ):
        compressed = gzip.compress(response.get_data())
        response.set_data(compressed)
        response.headers["Content-Encoding"] = "gzip"
        response.headers["Content-Length"] = len(compressed)
    return response


def check_credentials(username, password):
    return username == BASIC_AUTH_USER and password == BASIC_AUTH_PASSWORD


@app.before_request
def require_basic_auth():
    auth = request.authorization
    if not auth or not check_credentials(auth.username, auth.password):
        return Response(
            "Требуется авторизация", 401,
            {"WWW-Authenticate": 'Basic realm="Jeda Reports"'},
        )


def write_log_file(key, periods, started_at, returncode, stdout, stderr, extra_note=""):
    """Пишет полный лог одного запуска в отдельный файл в LOGS_DIR.
    Лог появляется целиком по завершении запуска — построчного вывода
    в реальном времени (пока скрипт ещё выполняется) это не даёт."""
    timestamp = datetime.fromtimestamp(started_at).strftime("%Y%m%d_%H%M%S")
    log_filename = f"{key}_{timestamp}.log"
    log_path = os.path.join(LOGS_DIR, log_filename)
    duration = round(time.time() - started_at)
    with open(log_path, "w", encoding="utf-8") as f:
        f.write(f"Скрипт: {SCRIPTS[key][0]}\n")
        f.write(f"Периодов: {periods if periods is not None else 'не применимо (окно 7 дней зафиксировано в скрипте)'}\n")
        f.write(f"Начало: {datetime.fromtimestamp(started_at).strftime('%d.%m.%Y %H:%M:%S')}\n")
        f.write(f"Длительность: {duration} с\n")
        f.write(f"Код возврата: {returncode}\n")
        if extra_note:
            f.write(f"Примечание: {extra_note}\n")
        f.write("\n----- STDOUT -----\n")
        f.write(stdout or "")
        f.write("\n----- STDERR -----\n")
        f.write(stderr or "")
    return log_filename


def snapshot_folder(directory):
    """Имя файла -> mtime для всех файлов в папке (для diff'а до/после запуска).
    Папка может ещё не существовать (например reports_turnover при первом
    запуске) — тогда просто пустой снимок."""
    if not os.path.isdir(directory):
        return {}
    return {
        name: os.path.getmtime(os.path.join(directory, name))
        for name in os.listdir(directory)
        if os.path.isfile(os.path.join(directory, name))
    }


def find_changed_files(directory, before_snapshot):
    """Имена файлов, появившихся или изменившихся в directory за время запуска
    (сравнение снимков mtime до/после)."""
    after_snapshot = snapshot_folder(directory)
    return [
        name for name, mtime in after_snapshot.items()
        if name not in before_snapshot or mtime != before_snapshot[name]
    ]


def move_new_files_to_test_folder(directory, before_snapshot):
    """Переносит файлы, появившиеся или изменившиеся в directory за время
    запуска, в соседнюю папку "<folder>_test". Возвращает список имён."""
    changed = find_changed_files(directory, before_snapshot)
    if not changed:
        return []

    test_dir = directory.rstrip("/") + TEST_FOLDER_SUFFIX
    os.makedirs(test_dir, exist_ok=True)
    for name in changed:
        os.replace(os.path.join(directory, name), os.path.join(test_dir, name))
    return changed


def copy_new_files_to_archive_folder(directory, before_snapshot):
    """Копирует файлы, появившиеся или изменившиеся в directory за время
    запуска, в соседнюю папку "<folder>_archive" — файл остаётся и в исходной
    "быстрого доступа" папке (в отличие от тестового режима, тут не move,
    а copy). Имя в архиве получает префикс с датой запуска, потому что у
    grouped/flat-скриптов имя файла статическое и без даты каждую неделю
    затирало бы предыдущую версию в архиве. Возвращает список имён в архиве."""
    changed = find_changed_files(directory, before_snapshot)
    if not changed:
        return []

    archive_dir = directory.rstrip("/") + ARCHIVE_FOLDER_SUFFIX
    os.makedirs(archive_dir, exist_ok=True)
    date_prefix = today_msk()  # YYYY-MM-DD
    archived_names = []
    for name in changed:
        archived_name = f"{date_prefix}_{name}"
        shutil.copy2(os.path.join(directory, name), os.path.join(archive_dir, archived_name))
        archived_names.append(archived_name)
    return archived_names


def run_script_in_background(key, periods, is_test=False, archive=True):
    """Запускает report-скрипт отдельным процессом и обновляет run_status.

    periods передаётся скрипту первым аргументом командной строки —
    это количество последних недель/месяцев, за которые строится отчёт
    (сами скрипты используют значение по умолчанию 3, если аргумент не передан).
    Для turnover_report.py (нет понятия "периодов" — окно всегда последние
    7 дней) periods передаётся как None, и аргумент командной строки не добавляется.

    Снимаем список файлов в папке результата перед запуском в любом случае
    (нужно для обоих режимов ниже), после успешного завершения:
      - is_test=True: переносим всё новое/изменившееся в "<folder>_test";
      - is_test=False и archive=True (рабочий запуск): дополнительно КОПИРУЕМ
        то же самое в "<folder>_archive" с датой в имени — папка "быстрого
        доступа" (reports_grouped и т.п.) при этом не трогается, там как
        обычно остаётся последний прогон;
      - archive=False: ни то ни другое — для turnover_summary, который сам
        читает архив и не должен добавлять туда копии самого себя.
    Сами report-скрипты не знают ни про тестовый режим, ни про архив —
    ничего в них для этого менять не нужно."""
    script_rel_path, output_folder_name = SCRIPTS[key]
    script_abs_path = os.path.join(BASE_DIR, script_rel_path)
    output_dir = os.path.join(BASE_DIR, output_folder_name)
    started_at = run_status[key]["started_at"]

    cmd = [sys.executable, script_abs_path]
    if periods is not None:
        cmd.append(str(periods))

    before_snapshot = snapshot_folder(output_dir)

    try:
        result = subprocess.run(
            cmd,
            cwd=BASE_DIR,
            capture_output=True,
            text=True,
            timeout=900,  # 15 минут с запасом на постраничные запросы к Ozon API
        )
        extra_note = ""
        if result.returncode == 0:
            if is_test:
                moved = move_new_files_to_test_folder(output_dir, before_snapshot)
                extra_note = f"Тестовый запуск — перенесено в {output_folder_name}{TEST_FOLDER_SUFFIX}/: {', '.join(moved) or 'нет новых файлов'}"
            elif archive:
                archived = copy_new_files_to_archive_folder(output_dir, before_snapshot)
                extra_note = f"Скопировано в архив {output_folder_name}{ARCHIVE_FOLDER_SUFFIX}/: {', '.join(archived) or 'нет новых файлов'}"
        log_file = write_log_file(key, periods, started_at, result.returncode, result.stdout, result.stderr, extra_note=extra_note)
        if result.returncode == 0:
            run_status[key] = {"state": "done", "message": "", "started_at": None, "log_file": log_file, "finished_date": today_msk()}
        else:
            # В самом статусе — только хвост stderr, чтобы не раздувать ответ /status;
            # полный вывод всегда есть в log_file
            run_status[key] = {"state": "error", "message": result.stderr[-500:], "started_at": None, "log_file": log_file, "finished_date": today_msk()}
    except subprocess.TimeoutExpired as exc:
        log_file = write_log_file(
            key, periods, started_at, "TIMEOUT",
            exc.stdout or "", exc.stderr or "", extra_note="Превышен таймаут (15 мин)",
        )
        run_status[key] = {"state": "error", "message": "Превышен таймаут (15 мин)", "started_at": None, "log_file": log_file, "finished_date": today_msk()}
    except Exception as exc:
        log_file = write_log_file(key, periods, started_at, "EXCEPTION", "", str(exc))
        run_status[key] = {"state": "error", "message": str(exc), "started_at": None, "log_file": log_file, "finished_date": today_msk()}


@app.post("/run/<key>")
def run(key):
    if key not in SCRIPTS:
        return {"error": "неизвестный скрипт"}, 404

    body = request.get_json(silent=True) or {}
    try:
        periods = int(body.get("periods", 3))
        if periods < 1 or periods > 52:
            raise ValueError
    except (TypeError, ValueError):
        return {"error": "количество периодов должно быть целым числом от 1 до 52"}, 400
    is_test = bool(body.get("is_test", False))

    with run_lock:
        if run_status[key]["state"] == "running":
            return {"error": "уже выполняется"}, 409
        run_status[key] = {"state": "running", "message": "", "started_at": time.time(), "log_file": None, "finished_date": None}

    # Сама генерация отчёта идёт в отдельном потоке, чтобы не держать
    # HTTP-запрос открытым на всё время работы скрипта (может занимать минуты)
    thread = threading.Thread(target=run_script_in_background, args=(key, periods, is_test), daemon=True)
    thread.start()
    return {"ok": True}


def save_turnover_upload(field_name, match_substring, label, required):
    """Сохраняет один загруженный вручную файл в TURNOVER_INPUT_DIR — оттуда его
    читает turnover_report.py (ищет файл по той же подстроке в имени, см. разделы
    6/7/8 самого скрипта).

    Перед сохранением удаляет прежние файлы с той же подстрокой в имени, чтобы
    в папке всегда лежала ровно одна (последняя загруженная) версия и скрипт
    не мог случайно подхватить устаревший файл прошлой недели.

    Для необязательных полей (required=False) отсутствие файла — не ошибка:
    просто ничего не делаем и оставляем в папке то, что уже там было (например,
    отчет за прошлую неделю можно один раз загрузить и переиспользовать)."""
    file = request.files.get(field_name)
    if not file or not file.filename:
        if required:
            return None, f"Файл «{label}» не загружен"
        return None, None

    # os.path.basename режет любые ../ и разделители путей — без secure_filename,
    # чтобы не потерять кириллицу в названии (она нужна turnover_report.py для поиска)
    filename = os.path.basename(file.filename.replace("\\", "/"))
    if not filename.lower().endswith(".xlsx"):
        return None, f"Файл «{label}» должен быть в формате .xlsx"
    if match_substring not in filename:
        return None, f"Похоже, это не тот файл — в названии должно быть «{match_substring}»"

    for existing in os.listdir(TURNOVER_INPUT_DIR):
        if match_substring in existing:
            os.remove(os.path.join(TURNOVER_INPUT_DIR, existing))

    save_path = os.path.join(TURNOVER_INPUT_DIR, filename)
    file.save(save_path)
    return filename, None


@app.post("/run/turnover")
def run_turnover():
    with run_lock:
        if run_status["turnover"]["state"] == "running":
            return {"error": "уже выполняется"}, 409
        # Помечаем running сразу под локом, чтобы два параллельных клика/запроса
        # не загрузили файлы и не запустили скрипт дважды одновременно
        run_status["turnover"] = {"state": "running", "message": "", "started_at": time.time(), "log_file": None, "finished_date": None}

    for field_name, (match_substring, label, required) in TURNOVER_UPLOADS.items():
        _, error = save_turnover_upload(field_name, match_substring, label, required)
        if error:
            run_status["turnover"] = {"state": "idle", "message": "", "started_at": None, "log_file": None, "finished_date": None}
            return {"error": error}, 400

    is_test = request.form.get("is_test") == "true"
    thread = threading.Thread(target=run_script_in_background, args=("turnover", None, is_test), daemon=True)
    thread.start()
    return {"ok": True}


@app.post("/run/turnover_summary")
def run_turnover_summary():
    # Не ходит в Ozon/1C, не грузит файлы, не спрашивает тест/рабочий — просто
    # перечитывает архив оборачиваемости и перезаписывает сводку с нуля. Тот же
    # клик одновременно "создаёт" (если сводки ещё не было) и "обновляет" её.
    with run_lock:
        if run_status["turnover_summary"]["state"] == "running":
            return {"error": "уже выполняется"}, 409
        run_status["turnover_summary"] = {"state": "running", "message": "", "started_at": time.time(), "log_file": None, "finished_date": None}

    thread = threading.Thread(
        target=run_script_in_background, args=("turnover_summary", None, False, False), daemon=True,
    )
    thread.start()
    return {"ok": True}


@app.post("/run/pricing")
def run_pricing():
    # Как turnover: не берет "периодов" (нет CLI-аргумента у самого скрипта),
    # но, в отличие от turnover, не требует ручных загрузок файлов — все данные
    # идут из Ozon API и 1С. Поэтому тест/рабочий выбираем тем же модальным
    # окном, что и остальные кнопки, а архивируем как обычный рабочий отчет
    # (archive=True по умолчанию в run_script_in_background).
    with run_lock:
        if run_status["pricing"]["state"] == "running":
            return {"error": "уже выполняется"}, 409
        run_status["pricing"] = {"state": "running", "message": "", "started_at": time.time(), "log_file": None, "finished_date": None}

    body = request.get_json(silent=True) or {}
    is_test = bool(body.get("is_test", False))

    thread = threading.Thread(target=run_script_in_background, args=("pricing", None, is_test), daemon=True)
    thread.start()
    return {"ok": True}


@app.get("/status/<key>")
def status(key):
    if key not in SCRIPTS:
        return {"error": "неизвестный скрипт"}, 404
    entry = run_status[key]
    elapsed = round(time.time() - entry["started_at"]) if entry["started_at"] else None
    return {
        "state": entry["state"],
        "message": entry["message"],
        "elapsed": elapsed,
        "log_file": entry["log_file"],
    }


@app.get("/download/<folder>/<path:filename>")
def download(folder, filename):
    # send_from_directory сам защищает от path traversal (../../etc/passwd и т.п.)
    if folder not in ALLOWED_REPORT_FOLDERS:
        return "Not found", 404
    return send_from_directory(os.path.join(BASE_DIR, folder), filename, as_attachment=True)


@app.post("/delete/<folder>/<path:filename>")
def delete_report(folder, filename):
    if folder not in ALLOWED_REPORT_FOLDERS:
        return {"error": "неизвестная папка"}, 404

    directory = os.path.realpath(os.path.join(BASE_DIR, folder))
    target_path = os.path.realpath(os.path.join(directory, filename))
    # Явная защита от выхода за пределы папки отчетов через "../" в имени файла
    if os.path.commonpath([directory, target_path]) != directory:
        return {"error": "недопустимый путь"}, 400

    if not os.path.isfile(target_path):
        return {"error": "файл не найден"}, 404

    os.remove(target_path)

    if folder == "reports_turnover_archive":
        overrides = load_summary_overrides()
        if filename in overrides:
            del overrides[filename]
            save_summary_overrides(overrides)

    return {"ok": True}


@app.post("/archive/summary_selection/<path:filename>")
def set_summary_selection(filename):
    # Ручная галочка "В сводке" на странице /archive — переопределяет
    # автоматический выбор (см. compute_turnover_summary_selection) для одного
    # конкретного файла в reports_turnover_archive. Хранится отдельно от самих
    # отчетов (SUMMARY_SELECTION_FILE), не трогает содержимое xlsx.
    filename = os.path.basename(filename.replace("\\", "/"))
    archive_dir = os.path.join(BASE_DIR, "reports_turnover" + ARCHIVE_FOLDER_SUFFIX)
    if not os.path.isfile(os.path.join(archive_dir, filename)):
        return {"error": "файл не найден"}, 404

    body = request.get_json(silent=True) or {}
    if "selected" not in body:
        return {"error": "не передано значение selected"}, 400
    selected = bool(body["selected"])

    overrides = load_summary_overrides()
    overrides[filename] = selected
    save_summary_overrides(overrides)
    return {"ok": True}


def list_log_files():
    files = []
    for name in os.listdir(LOGS_DIR):
        full_path = os.path.join(LOGS_DIR, name)
        if not os.path.isfile(full_path) or not name.endswith(".log"):
            continue
        files.append({
            "name": name,
            "size_kb": round(os.path.getsize(full_path) / 1024, 1),
            "modified": datetime.fromtimestamp(os.path.getmtime(full_path)).strftime("%d.%m.%Y %H:%M:%S"),
        })
    files.sort(key=lambda f: f["modified"], reverse=True)
    return files


@app.get("/logs")
def logs_page():
    return render_template_string(LOGS_TEMPLATE, logs=list_log_files())


@app.get("/logs/<filename>")
def view_log(filename):
    # Обычный <filename> (без path:) — Flask сам не пропустит в нём "/",
    # так что выйти за пределы LOGS_DIR через ../ не получится
    if not filename.endswith(".log"):
        return "Not found", 404
    return send_from_directory(LOGS_DIR, filename, mimetype="text/plain")


# Заголовки те же, что и у секций с кнопками запуска выше на странице —
# один вид отчета -> одна строка/таблица в "Готовые файлы", а не общий список.
REPORT_GROUP_LABELS = {
    "reports_grouped": "С группировкой",
    "reports_flat": "Без группировки",
    "reports_turnover": "Оборачиваемость",
    "reports_pricing": "Расчёт цены",
}


def list_files_in_folder(folder):
    directory = os.path.join(BASE_DIR, folder)
    if not os.path.isdir(directory):
        return []
    files = []
    for name in os.listdir(directory):
        if name.startswith("."):
            continue  # служебные файлы вроде .summary_selection.json — не отчеты
        full_path = os.path.join(directory, name)
        if not os.path.isfile(full_path):
            continue
        files.append({
            "name": name,
            "folder": folder,
            "is_test": folder.endswith(TEST_FOLDER_SUFFIX),
            "size_kb": round(os.path.getsize(full_path) / 1024, 1),
            "modified": datetime.fromtimestamp(os.path.getmtime(full_path)).strftime("%d.%m.%Y %H:%M"),
        })
    return files


def list_report_groups():
    """Файлы отчетов, сгруппированные по виду (папке без суффикса _test) —
    рабочие и тестовые файлы одного вида вместе в одной таблице, отсортированы
    по дате изменения. Каждая группа выводится на странице отдельной таблицей."""
    groups = []
    for base_folder in REPORT_OUTPUT_FOLDERS:
        files = list_files_in_folder(base_folder) + list_files_in_folder(base_folder + TEST_FOLDER_SUFFIX)
        if not files:
            continue
        files.sort(key=lambda f: f["modified"], reverse=True)
        groups.append({"label": REPORT_GROUP_LABELS.get(base_folder, base_folder), "files": files})
    return groups


def list_archive_groups():
    """То же самое, что list_report_groups(), но только по архивным папкам
    ("<folder>_archive") — полная история рабочих запусков, отдельно от
    "быстрого доступа" на главной странице.

    В отличие от list_report_groups(), группа выводится всегда, даже без
    единого файла — иначе форму ручной загрузки (см. archive_page) было бы
    негде показать для вида отчета, который в архиве еще ни разу не появлялся."""
    groups = []
    for base_folder in REPORT_OUTPUT_FOLDERS:
        files = list_files_in_folder(base_folder + ARCHIVE_FOLDER_SUFFIX)
        if base_folder == "reports_turnover":
            # Для оборачиваемости сортируем по дате снимка (а не по времени
            # загрузки/генерации) — так соседние по дате отчеты идут рядом на
            # экране, галочки "В сводке" читаются как единая понятная лента.
            selection = compute_turnover_summary_selection([f["name"] for f in files])
            for f in files:
                snapshot_date, in_summary = selection[f["name"]]
                f["snapshot_date"] = snapshot_date.isoformat() if snapshot_date else None
                f["in_summary"] = in_summary
            files.sort(key=lambda f: f["snapshot_date"] or f["modified"], reverse=True)
        else:
            files.sort(key=lambda f: f["modified"], reverse=True)
        groups.append({
            "base_folder": base_folder,
            "label": REPORT_GROUP_LABELS.get(base_folder, base_folder),
            "files": files,
        })
    return groups


@app.get("/archive")
def archive_page():
    return render_template_string(
        ARCHIVE_TEMPLATE, archive_groups=list_archive_groups(), today=today_msk(),
    )


@app.post("/archive/upload/<base_folder>")
def upload_to_archive(base_folder):
    # Ручное добавление в архив — например, чтобы задним числом занести старые
    # отчеты, сделанные до появления автоархивации. base_folder — БЕЗ суффикса
    # _archive (тот же "reports_turnover" и т.п., что и в REPORT_OUTPUT_FOLDERS),
    # суффикс добавляется тут же, ниже.
    if base_folder not in REPORT_OUTPUT_FOLDERS:
        return {"error": "неизвестный вид отчёта"}, 404

    file = request.files.get("file")
    if not file or not file.filename:
        return {"error": "файл не выбран"}, 400

    filename = os.path.basename(file.filename.replace("\\", "/"))
    if not filename.lower().endswith(".xlsx"):
        return {"error": "должен быть файл .xlsx"}, 400

    date_str = request.form.get("date", "")
    try:
        parsed_date = datetime.strptime(date_str, "%Y-%m-%d").date()
    except ValueError:
        return {"error": "укажите корректную дату снимка"}, 400

    # Дата в имени нужна turnover_summary.py (и просто для сортировки в остальных
    # архивах) — не дублируем префикс, если в исходном имени уже есть эта же дата.
    date_prefix = parsed_date.isoformat()
    archived_name = filename if filename.startswith(date_prefix + "_") else f"{date_prefix}_{filename}"

    archive_dir = os.path.join(BASE_DIR, base_folder + ARCHIVE_FOLDER_SUFFIX)
    os.makedirs(archive_dir, exist_ok=True)
    file.save(os.path.join(archive_dir, archived_name))
    return {"ok": True, "name": archived_name}


@app.get("/")
def index():
    # "Готово"/"ошибка" видны весь день (по МСК), на следующий день при первом
    # заходе статус на экране сам "сбрасывается" на "не запускался сегодня" —
    # сам run_status при этом не трогаем, меняем только то, что показываем.
    # Полная история запусков и ошибок всегда доступна на /logs.
    today = today_msk()
    display_status = {
        key: entry if entry["state"] == "running" or entry["finished_date"] == today
        else {"state": "idle", "message": "", "started_at": None, "log_file": None, "finished_date": None}
        for key, entry in run_status.items()
    }
    return render_template_string(
        PAGE_TEMPLATE,
        scripts=SCRIPTS,
        labels=LABELS,
        report_groups=list_report_groups(),
        status=display_status,
        STATE_LABELS=STATE_LABELS,
        turnover_uploads=TURNOVER_UPLOADS,
    )


PAGE_TEMPLATE = """
<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>Jeda Отчеты</title>
<style>
  :root {
    --paper: #eaede7;
    --paper-raised: #f4f6f1;
    --ink: #1f2a24;
    --ink-soft: #4c5850;
    --line: #c7cdbf;
    --accent: #b85c2b;
    --accent-ink: #fff7ef;
    --good: #2f7d4f;
    --good-bg: #e2ecdf;
    --bad: #b23a32;
    --bad-bg: #f3dfdb;
  }
  @media (prefers-color-scheme: dark) {
    :root {
      --paper: #12160f;
      --paper-raised: #1a201a;
      --ink: #dfe6d8;
      --ink-soft: #98a393;
      --line: #313a2f;
      --accent: #e08a4d;
      --accent-ink: #241207;
      --good: #5cbb80;
      --good-bg: #17281d;
      --bad: #e07a71;
      --bad-bg: #2c1917;
    }
  }
  * { box-sizing: border-box; }
  body {
    font-family: ui-sans-serif, "Segoe UI", system-ui, sans-serif;
    max-width: 900px; margin: 40px auto; padding: 0 20px;
    background: var(--paper); color: var(--ink);
  }
  h1 { font-family: ui-serif, Georgia, "Times New Roman", serif; font-weight: 600; letter-spacing: -0.01em; }
  h2 {
    font-family: ui-serif, Georgia, serif; font-size: 18px; font-weight: 600;
    border-bottom: 1px solid var(--line); padding-bottom: 6px;
  }
  h3 {
    font-size: 13px; font-weight: 600; color: var(--ink-soft);
    text-transform: uppercase; letter-spacing: 0.05em;
    margin: 20px 0 4px;
  }
  a { color: var(--accent); }
  .grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 12px; }
  .card { background: var(--paper-raised); border: 1px solid var(--line); border-radius: 4px; padding: 14px 16px; }
  .card strong { font-size: 14.5px; }
  .card small {
    font-family: ui-monospace, "SF Mono", Menlo, Consolas, monospace;
    font-size: 11.5px; color: var(--ink-soft); display: block; margin: 4px 0 10px; word-break: break-all;
  }
  .card .row { display: flex; align-items: center; gap: 8px; margin-top: 8px; }
  .card input[type="number"] {
    width: 56px; background: var(--paper); color: var(--ink);
    border: 1px solid var(--line); border-radius: 3px; padding: 2px 6px;
  }
  .field-error { font-size: 11px; color: var(--bad); min-height: 14px; }
  button {
    cursor: pointer; font-family: inherit; font-size: 13px; font-weight: 600;
    border: 1px solid var(--accent); background: var(--accent); color: var(--accent-ink);
    padding: 6px 14px; border-radius: 3px;
  }
  button:disabled { cursor: progress; opacity: 0.6; }
  table {
    width: 100%; border-collapse: collapse; margin-top: 24px;
    background: var(--paper-raised); border: 1px solid var(--line); border-radius: 4px;
    overflow: hidden; font-size: 13px;
  }
  th, td { text-align: left; padding: 8px 10px; border-bottom: 1px solid var(--line); }
  th { font-size: 11px; letter-spacing: 0.06em; text-transform: uppercase; color: var(--ink-soft); }
  td:first-child { font-family: ui-monospace, "SF Mono", Menlo, Consolas, monospace; font-size: 12px; }

  .state {
    display: inline-flex; align-items: center; gap: 6px;
    font-size: 12.5px; padding: 3px 10px; border-radius: 999px;
    background: var(--paper); color: var(--ink-soft); white-space: nowrap;
    border: 1px solid var(--line);
  }
  .state .dot { width: 8px; height: 8px; border-radius: 50%; background: var(--ink-soft); flex: none; }
  .state.running { background: var(--paper-raised); color: var(--accent); border-color: var(--accent); }
  .state.running .dot { background: var(--accent); animation: state-pulse 1s ease-in-out infinite; }
  .state.done { background: var(--good-bg); color: var(--good); border-color: var(--good); }
  .state.done .dot { background: var(--good); }
  .state.error { background: var(--bad-bg); color: var(--bad); border-color: var(--bad); cursor: help; }
  .state.error .dot { background: var(--bad); }
  .delete-link { color: var(--bad); }
  .test-badge {
    font-size: 10.5px; text-transform: uppercase; letter-spacing: 0.04em;
    background: var(--paper); color: var(--ink-soft); border: 1px solid var(--line);
    border-radius: 3px; padding: 1px 5px;
  }
  .modal-overlay {
    display: none; position: fixed; inset: 0; background: rgba(0, 0, 0, 0.5);
    align-items: center; justify-content: center; z-index: 1000;
  }
  .modal-overlay.open { display: flex; }
  .modal-box {
    background: var(--paper-raised); border: 1px solid var(--line); border-radius: 6px;
    padding: 22px 26px; max-width: 360px; text-align: center;
  }
  .modal-box p { margin: 0 0 16px; font-size: 14px; }
  .modal-actions { display: flex; gap: 10px; justify-content: center; }
  .modal-btn-test, .modal-btn-prod {
    cursor: pointer; font-family: inherit; font-size: 13px; font-weight: 600;
    padding: 7px 14px; border-radius: 3px; border: 1px solid var(--line);
  }
  .modal-btn-test { background: var(--paper); color: var(--ink); }
  .modal-btn-prod { background: var(--accent); color: var(--accent-ink); border-color: var(--accent); }
  @keyframes state-pulse { 0%, 100% { opacity: 1; } 50% { opacity: 0.25; } }
  @media (prefers-reduced-motion: reduce) {
    .state.running .dot { animation: none; }
  }
</style>
</head>
<body>
  <h1>Jeda Отчеты</h1>
  <p><a href="/logs">Логи запусков →</a> · <a href="/archive">Архив отчётов →</a></p>

  <h2>С группировкой (Brand → Group → Subgroup)</h2>
  <div class="grid">
  {% for key, pair in scripts.items() if pair[1] == 'reports_grouped' %}
    <div class="card">
      <strong>{{ labels[key] }}</strong>
      <small>{{ pair[0] }}</small>
      <div class="row">
        <label>Кол-во {% if 'weeks' in key %}недель{% else %}месяцев{% endif %}:
          <input type="number" id="periods-{{ key }}" value="3" min="1" max="52">
        </label>
      </div>
      <div class="row">
        <button id="btn-{{ key }}" onclick="runScript('{{ key }}')" {% if status[key].state == 'running' %}disabled{% endif %}>Запустить</button>
        <span class="state {{ status[key].state }}" id="state-{{ key }}">
          <span class="dot"></span><span class="label">{{ STATE_LABELS[status[key].state] }}</span>
        </span>
      </div>
    </div>
  {% endfor %}
  </div>

  <h2>Без группировки</h2>
  <div class="grid">
  {% for key, pair in scripts.items() if pair[1] == 'reports_flat' %}
    <div class="card">
      <strong>{{ labels[key] }}</strong>
      <small>{{ pair[0] }}</small>
      <div class="row">
        <label>Кол-во {% if 'weeks' in key %}недель{% else %}месяцев{% endif %}:
          <input type="number" id="periods-{{ key }}" value="3" min="1" max="52">
        </label>
      </div>
      <div class="row">
        <button id="btn-{{ key }}" onclick="runScript('{{ key }}')" {% if status[key].state == 'running' %}disabled{% endif %}>Запустить</button>
        <span class="state {{ status[key].state }}" id="state-{{ key }}">
          <span class="dot"></span><span class="label">{{ STATE_LABELS[status[key].state] }}</span>
        </span>
      </div>
    </div>
  {% endfor %}
  </div>

  <h2>Оборачиваемость</h2>
  <div class="grid">
    <div class="card" style="grid-column: 1 / -1;">
      <strong>{{ labels['turnover'] }}</strong>
      <small>{{ scripts['turnover'][0] }}</small>
      <div class="row" id="turnover-uploads" style="gap: 20px; align-items: flex-start;">
        {% for field_name, (marker, label, required) in turnover_uploads.items() %}
        <label style="display: flex; flex-direction: column; gap: 4px; font-size: 12.5px; width: 200px;">
          <span style="min-height: 30px;">{{ label }} (.xlsx{% if not required %}, необязательно{% endif %})</span>
          <input type="file" id="turnover-{{ field_name }}" accept=".xlsx"
                 data-marker="{{ marker }}" data-required="{{ 'true' if required else 'false' }}">
          <span class="field-error" id="turnover-{{ field_name }}-error"></span>
        </label>
        {% endfor %}
      </div>
      <div class="row">
        <button id="btn-turnover" onclick="runTurnover()" disabled>Запустить</button>
        <span class="state {{ status['turnover'].state }}" id="state-turnover">
          <span class="dot"></span><span class="label">{{ STATE_LABELS[status['turnover'].state] }}</span>
        </span>
      </div>
      <div class="row" style="margin-top: 4px; border-top: 1px solid var(--line); padding-top: 10px;">
        <button id="btn-turnover_summary" onclick="runSimple('turnover_summary')">Сводный отчёт (неделя к неделе)</button>
        <span class="state {{ status['turnover_summary'].state }}" id="state-turnover_summary">
          <span class="dot"></span><span class="label">{{ STATE_LABELS[status['turnover_summary'].state] }}</span>
        </span>
      </div>
    </div>
  </div>

  <h2>Расчёт цены</h2>
  <div class="grid">
    <div class="card" style="grid-column: 1 / -1;">
      <strong>{{ labels['pricing'] }}</strong>
      <small>{{ scripts['pricing'][0] }}</small>
      <div class="row">
        <button id="btn-pricing" onclick="runPricing()">Запустить</button>
        <span class="state {{ status['pricing'].state }}" id="state-pricing">
          <span class="dot"></span><span class="label">{{ STATE_LABELS[status['pricing'].state] }}</span>
        </span>
      </div>
    </div>
  </div>

  <h2>Готовые файлы</h2>
  {% for group in report_groups %}
  <h3>{{ group.label }}</h3>
  <table>
    <tr><th>Файл</th><th>Папка</th><th>Обновлён</th><th>Размер</th><th></th><th></th></tr>
    {% for f in group.files %}
    <tr>
      <td>{{ f.name }} {% if f.is_test %}<span class="test-badge">тест</span>{% endif %}</td>
      <td>{{ f.folder }}</td>
      <td>{{ f.modified }}</td>
      <td>{{ f.size_kb }} КБ</td>
      <td><a href="/download/{{ f.folder }}/{{ f.name }}">Скачать</a></td>
      <td><a href="#" class="delete-link" data-folder="{{ f.folder }}" data-name="{{ f.name }}"
             onclick="deleteReport(this); return false;">Удалить</a></td>
    </tr>
    {% endfor %}
  </table>
  {% endfor %}

  <div id="test-modal-overlay" class="modal-overlay">
    <div class="modal-box">
      <p>Это тестовый или рабочий запуск?</p>
      <div class="modal-actions">
        <button type="button" class="modal-btn-test" id="modal-btn-test">Тестовый запуск</button>
        <button type="button" class="modal-btn-prod" id="modal-btn-prod">Рабочий запуск</button>
      </div>
    </div>
  </div>

<script>
function setState(key, cls, text, title) {
  const el = document.getElementById('state-' + key);
  el.className = 'state ' + cls;
  el.querySelector('.label').textContent = text;
  el.title = title || '';
}

function askIsTest() {
  // Свой модальный диалог вместо confirm() — у нативного диалога браузера нельзя
  // подписать кнопки иначе как "OK"/"Отмена". Возвращает Promise<boolean>.
  return new Promise(resolve => {
    const overlay = document.getElementById('test-modal-overlay');
    overlay.classList.add('open');

    function choose(isTest) {
      overlay.classList.remove('open');
      testBtn.removeEventListener('click', onTest);
      prodBtn.removeEventListener('click', onProd);
      resolve(isTest);
    }
    const testBtn = document.getElementById('modal-btn-test');
    const prodBtn = document.getElementById('modal-btn-prod');
    const onTest = () => choose(true);
    const onProd = () => choose(false);
    testBtn.addEventListener('click', onTest);
    prodBtn.addEventListener('click', onProd);
  });
}

async function runScript(key) {
  const isTest = await askIsTest();
  const periods = document.getElementById('periods-' + key).value;
  const btn = document.getElementById('btn-' + key);
  btn.disabled = true;
  setState(key, 'running', 'запускается…');

  fetch('/run/' + key, {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({periods: parseInt(periods, 10), is_test: isTest}),
  })
    .then(r => r.json())
    .then(d => {
      if (d.error) {
        btn.disabled = false;
        setState(key, 'error', 'ошибка', d.error);
        return;
      }
      poll(key);
    })
    .catch(() => {
      // Без этого кнопка застревала disabled навсегда, если сеть/сервер
      // отвалились прямо на этом запросе.
      btn.disabled = false;
      setState(key, 'error', 'ошибка сети', 'Не удалось связаться с сервером — попробуйте ещё раз');
    });
}

function runSimple(key) {
  // Для кнопок без файлов/периодов/выбора тест-или-рабочий — просто POST
  // без тела и опрос статуса (сейчас только "Сводный отчёт").
  const btn = document.getElementById('btn-' + key);
  btn.disabled = true;
  setState(key, 'running', 'запускается…');

  fetch('/run/' + key, { method: 'POST' })
    .then(r => r.json())
    .then(d => {
      if (d.error) {
        btn.disabled = false;
        setState(key, 'error', 'ошибка', d.error);
        return;
      }
      poll(key);
    })
    .catch(() => {
      btn.disabled = false;
      setState(key, 'error', 'ошибка сети', 'Не удалось связаться с сервером — попробуйте ещё раз');
    });
}

function poll(key) {
  fetch('/status/' + key).then(r => r.json()).then(d => {
    if (d.state === 'running') {
      const secs = d.elapsed != null ? d.elapsed : 0;
      setState(key, 'running', `выполняется… ${secs} с`);
      setTimeout(() => poll(key), 1500);
    } else {
      if (key === 'turnover') {
        // после запуска требуем заново выбрать обязательные файлы — не даём
        // случайно повторно отправить файлы прошлой недели. Необязательный файл
        // (отчет за прошлую неделю) тоже сбрасываем — если не выбрать заново,
        // скрипт просто переиспользует то, что уже лежит в reports_turnover_input/.
        document.querySelectorAll('#turnover-uploads input[type=file]').forEach(input => {
          input.value = '';
        });
        updateTurnoverButton();
      } else {
        document.getElementById('btn-' + key).disabled = false;
      }
      if (d.state === 'done') {
        setState(key, 'done', 'готово');
        setTimeout(() => location.reload(), 700);
      } else if (d.state === 'error') {
        setState(key, 'error', 'ошибка (наведите для деталей)', d.message);
      }
    }
  }).catch(() => {
    // Сеть моргнула во время опроса статуса — сам запуск на сервере мог всё
    // ещё идти, поэтому не сбрасываем кнопку, а просто пробуем снова чуть позже.
    setState(key, 'running', 'нет связи с сервером, пробую снова…');
    setTimeout(() => poll(key), 3000);
  });
}

function validateTurnoverFile(input) {
  // Проверяем название файла в момент выбора — та же логика, что и на сервере
  // (save_turnover_upload), но сразу, без ожидания клика по "Запустить" и без
  // похода на сервер. Возвращает true/false и пишет сообщение в соседний span.
  const errorEl = document.getElementById(input.id + '-error');
  const file = input.files[0];
  errorEl.textContent = '';

  if (!file) return true; // отсутствие необязательного файла - не ошибка на этом уровне

  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    errorEl.textContent = 'Должен быть файл .xlsx';
    return false;
  }
  const marker = input.dataset.marker;
  if (marker && !file.name.includes(marker)) {
    errorEl.textContent = `Похоже, не тот файл — в названии должно быть «${marker}»`;
    return false;
  }
  return true;
}

function updateTurnoverButton() {
  const btn = document.getElementById('btn-turnover');
  if (btn.dataset.running === '1') return; // не трогаем состояние, пока идёт запуск
  let allOk = true;
  document.querySelectorAll('#turnover-uploads input[type=file]').forEach(input => {
    const fileOk = validateTurnoverFile(input);
    const required = input.dataset.required === 'true';
    if (!fileOk || (required && !input.files[0])) allOk = false;
  });
  btn.disabled = !allOk;
}

async function runTurnover() {
  const isTest = await askIsTest();
  const btn = document.getElementById('btn-turnover');
  btn.disabled = true;
  btn.dataset.running = '1';
  setState('turnover', 'running', 'загрузка файлов…');

  const formData = new FormData();
  document.querySelectorAll('#turnover-uploads input[type=file]').forEach(input => {
    const file = input.files[0];
    if (file) {
      const fieldName = input.id.replace('turnover-', '');
      formData.append(fieldName, file);
    }
  });
  formData.append('is_test', isTest ? 'true' : 'false');

  fetch('/run/turnover', { method: 'POST', body: formData })
    .then(r => r.json())
    .then(d => {
      if (d.error) {
        btn.dataset.running = '0';
        setState('turnover', 'error', 'ошибка', d.error);
        updateTurnoverButton();
        return;
      }
      poll('turnover');
    })
    .catch(() => {
      // Сеть отвалилась/сервер не ответил — без этого кнопка застревала
      // в состоянии "выполняется" навсегда (dataset.running оставался '1',
      // и updateTurnoverButton() после этого ничего не проверяла).
      btn.dataset.running = '0';
      setState('turnover', 'error', 'ошибка сети', 'Не удалось связаться с сервером — попробуйте ещё раз');
      updateTurnoverButton();
    });
}

document.querySelectorAll('#turnover-uploads input[type=file]').forEach(input => {
  input.addEventListener('change', updateTurnoverButton);
});

async function runPricing() {
  const isTest = await askIsTest();
  const btn = document.getElementById('btn-pricing');
  btn.disabled = true;
  setState('pricing', 'running', 'запускается…');

  fetch('/run/pricing', {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({is_test: isTest}),
  })
    .then(r => r.json())
    .then(d => {
      if (d.error) {
        btn.disabled = false;
        setState('pricing', 'error', 'ошибка', d.error);
        return;
      }
      poll('pricing');
    })
    .catch(() => {
      btn.disabled = false;
      setState('pricing', 'error', 'ошибка сети', 'Не удалось связаться с сервером — попробуйте ещё раз');
    });
}

function deleteReport(link) {
  const folder = link.dataset.folder;
  const name = link.dataset.name;
  if (!confirm(`Удалить файл «${name}»? Это необратимо.`)) return;

  link.textContent = 'Удаление…';
  fetch('/delete/' + encodeURIComponent(folder) + '/' + encodeURIComponent(name), { method: 'POST' })
    .then(r => r.json())
    .then(d => {
      if (d.error) {
        alert('Не удалось удалить: ' + d.error);
        link.textContent = 'Удалить';
        return;
      }
      link.closest('tr').remove();
    })
    .catch(() => {
      alert('Не удалось удалить файл — ошибка сети.');
      link.textContent = 'Удалить';
    });
}

// Если на странице уже что-то в статусе "выполняется" (например, после
// перезагрузки браузера) — сразу подхватываем опрос и блокируем кнопку.
document.querySelectorAll('.state.running').forEach(el => {
  const key = el.id.replace('state-', '');
  const btn = document.getElementById('btn-' + key);
  btn.disabled = true;
  if (key === 'turnover') btn.dataset.running = '1';
  poll(key);
});
</script>
</body>
</html>
"""


LOGS_TEMPLATE = """
<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>Логи — Jeda Отчеты</title>
<style>
  :root {
    --paper: #eaede7; --paper-raised: #f4f6f1; --ink: #1f2a24; --ink-soft: #4c5850; --line: #c7cdbf; --accent: #b85c2b;
  }
  @media (prefers-color-scheme: dark) {
    :root { --paper: #12160f; --paper-raised: #1a201a; --ink: #dfe6d8; --ink-soft: #98a393; --line: #313a2f; --accent: #e08a4d; }
  }
  body {
    font-family: ui-sans-serif, "Segoe UI", system-ui, sans-serif;
    max-width: 900px; margin: 40px auto; padding: 0 20px;
    background: var(--paper); color: var(--ink);
  }
  h1 { font-family: ui-serif, Georgia, serif; font-weight: 600; }
  a { color: var(--accent); }
  table {
    width: 100%; border-collapse: collapse; margin-top: 16px;
    background: var(--paper-raised); border: 1px solid var(--line); border-radius: 4px; overflow: hidden;
  }
  th, td { text-align: left; padding: 8px 10px; border-bottom: 1px solid var(--line); }
  th { font-size: 11px; letter-spacing: 0.06em; text-transform: uppercase; color: var(--ink-soft); }
  td:first-child { font-family: ui-monospace, "SF Mono", Menlo, Consolas, monospace; font-size: 12px; }
</style>
</head>
<body>
  <p><a href="/">← Назад к отчётам</a></p>
  <h1>Логи запусков</h1>
  <table>
    <tr><th>Файл</th><th>Дата запуска</th><th>Размер</th><th></th></tr>
    {% for f in logs %}
    <tr>
      <td>{{ f.name }}</td>
      <td>{{ f.modified }}</td>
      <td>{{ f.size_kb }} КБ</td>
      <td><a href="/logs/{{ f.name }}" target="_blank">Открыть</a></td>
    </tr>
    {% endfor %}
  </table>
  {% if not logs %}<p>Пока ни один отчёт не запускался.</p>{% endif %}
</body>
</html>
"""


ARCHIVE_TEMPLATE = """
<!doctype html>
<html lang="ru">
<head>
<meta charset="utf-8">
<title>Архив — Jeda Отчеты</title>
<style>
  :root {
    --paper: #eaede7; --paper-raised: #f4f6f1; --ink: #1f2a24; --ink-soft: #4c5850; --line: #c7cdbf; --accent: #b85c2b;
  }
  @media (prefers-color-scheme: dark) {
    :root { --paper: #12160f; --paper-raised: #1a201a; --ink: #dfe6d8; --ink-soft: #98a393; --line: #313a2f; --accent: #e08a4d; }
  }
  body {
    font-family: ui-sans-serif, "Segoe UI", system-ui, sans-serif;
    max-width: 900px; margin: 40px auto; padding: 0 20px;
    background: var(--paper); color: var(--ink);
  }
  h1 { font-family: ui-serif, Georgia, serif; font-weight: 600; }
  h3 {
    font-size: 13px; font-weight: 600; color: var(--ink-soft);
    text-transform: uppercase; letter-spacing: 0.05em;
    margin: 20px 0 4px;
  }
  a { color: var(--accent); }
  table {
    width: 100%; border-collapse: collapse; margin-top: 8px;
    background: var(--paper-raised); border: 1px solid var(--line); border-radius: 4px; overflow: hidden;
  }
  th, td { text-align: left; padding: 8px 10px; border-bottom: 1px solid var(--line); }
  th { font-size: 11px; letter-spacing: 0.06em; text-transform: uppercase; color: var(--ink-soft); }
  td:first-child { font-family: ui-monospace, "SF Mono", Menlo, Consolas, monospace; font-size: 12px; }
  .delete-link { color: #b23a32; }
  @media (prefers-color-scheme: dark) { .delete-link { color: #e07a71; } }
  .upload-row { display: flex; align-items: center; gap: 8px; margin: 8px 0 4px; flex-wrap: wrap; }
  .upload-row input[type="date"] {
    background: var(--paper-raised); color: var(--ink);
    border: 1px solid var(--line); border-radius: 3px; padding: 3px 6px; font-size: 13px;
  }
  .upload-row button {
    cursor: pointer; font-family: inherit; font-size: 13px; font-weight: 600;
    border: 1px solid var(--accent); background: var(--accent); color: #fff7ef;
    padding: 5px 12px; border-radius: 3px;
  }
  .upload-error { font-size: 12px; color: #b23a32; }
  @media (prefers-color-scheme: dark) { .upload-error { color: #e07a71; } }
</style>
</head>
<body>
  <p><a href="/">← Назад к отчётам</a></p>
  <h1>Архив отчётов</h1>
  <p>Каждый рабочий (не тестовый) запуск дополнительно копируется сюда с датой в имени —
     папка "быстрого доступа" на главной странице при этом хранит только последний прогон.
     Файлы, сделанные до появления автоархивации, можно занести задним числом вручную —
     см. форму под таблицей каждого вида отчета.</p>
  {% for group in archive_groups %}
  <h3>{{ group.label }}</h3>
  {% if group.base_folder == 'reports_turnover' %}
  <p style="font-size: 12.5px; color: var(--ink-soft); margin: 0 0 4px;">
    "В сводке" — войдёт ли этот снимок в сводный отчёт (неделя к неделе). По умолчанию
    выбирается автоматически (не меньше 5 дней между соседними снимками), галочку можно
    поставить или снять вручную — выбор сохраняется и переживает перезагрузку страницы.
  </p>
  {% endif %}
  <table>
    <tr>
      <th>Файл</th>
      {% if group.base_folder == 'reports_turnover' %}<th>В сводке</th>{% endif %}
      <th>Обновлён</th><th>Размер</th><th></th><th></th>
    </tr>
    {% for f in group.files %}
    <tr>
      <td>{{ f.name }}</td>
      {% if group.base_folder == 'reports_turnover' %}
      <td>
        <input type="checkbox" class="summary-checkbox" data-name="{{ f.name }}"
               {% if f.in_summary %}checked{% endif %}
               onchange="toggleSummarySelection(this)">
      </td>
      {% endif %}
      <td>{{ f.modified }}</td>
      <td>{{ f.size_kb }} КБ</td>
      <td><a href="/download/{{ f.folder }}/{{ f.name }}">Скачать</a></td>
      <td><a href="#" class="delete-link" data-folder="{{ f.folder }}" data-name="{{ f.name }}"
             onclick="deleteArchiveFile(this); return false;">Удалить</a></td>
    </tr>
    {% endfor %}
    {% if not group.files %}
    <tr><td colspan="{% if group.base_folder == 'reports_turnover' %}6{% else %}5{% endif %}" style="color: var(--ink-soft);">Пока пусто</td></tr>
    {% endif %}
  </table>
  <div class="upload-row">
    <input type="date" id="archive-upload-date-{{ group.base_folder }}" value="{{ today }}">
    <input type="file" id="archive-upload-file-{{ group.base_folder }}" accept=".xlsx">
    <button type="button" onclick="uploadToArchive('{{ group.base_folder }}')">Добавить в архив вручную</button>
    <span class="upload-error" id="archive-upload-error-{{ group.base_folder }}"></span>
  </div>
  {% endfor %}
<script>
function uploadToArchive(baseFolder) {
  const fileInput = document.getElementById('archive-upload-file-' + baseFolder);
  const dateInput = document.getElementById('archive-upload-date-' + baseFolder);
  const errorEl = document.getElementById('archive-upload-error-' + baseFolder);
  errorEl.textContent = '';

  const file = fileInput.files[0];
  if (!file) {
    errorEl.textContent = 'Выберите файл';
    return;
  }
  if (!dateInput.value) {
    errorEl.textContent = 'Укажите дату снимка';
    return;
  }

  const formData = new FormData();
  formData.append('file', file);
  formData.append('date', dateInput.value);

  fetch('/archive/upload/' + encodeURIComponent(baseFolder), { method: 'POST', body: formData })
    .then(r => r.json())
    .then(d => {
      if (d.error) {
        errorEl.textContent = d.error;
        return;
      }
      location.reload();
    })
    .catch(() => {
      errorEl.textContent = 'Ошибка сети — попробуйте ещё раз';
    });
}
</script>
<script>
function toggleSummarySelection(checkbox) {
  const name = checkbox.dataset.name;
  const selected = checkbox.checked;
  checkbox.disabled = true;

  fetch('/archive/summary_selection/' + encodeURIComponent(name), {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify({selected: selected}),
  })
    .then(r => r.json())
    .then(d => {
      checkbox.disabled = false;
      if (d.error) {
        checkbox.checked = !selected;
        alert('Не удалось сохранить: ' + d.error);
      }
    })
    .catch(() => {
      checkbox.disabled = false;
      checkbox.checked = !selected;
      alert('Ошибка сети — попробуйте ещё раз');
    });
}
</script>
<script>
function deleteArchiveFile(link) {
  const folder = link.dataset.folder;
  const name = link.dataset.name;
  if (!confirm(`Удалить файл «${name}» из архива? Это необратимо.`)) return;

  link.textContent = 'Удаление…';
  fetch('/delete/' + encodeURIComponent(folder) + '/' + encodeURIComponent(name), { method: 'POST' })
    .then(r => r.json())
    .then(d => {
      if (d.error) {
        alert('Не удалось удалить: ' + d.error);
        link.textContent = 'Удалить';
        return;
      }
      link.closest('tr').remove();
    })
    .catch(() => {
      alert('Не удалось удалить файл — ошибка сети.');
      link.textContent = 'Удалить';
    });
}
</script>
</body>
</html>
"""


if __name__ == "__main__":
    # Для быстрой проверки локально/на сервере. Для боевого запуска через
    # systemd лучше использовать gunicorn (см. README-инструкцию по деплою).
    app.run(host="0.0.0.0", port=WEB_PORT)
