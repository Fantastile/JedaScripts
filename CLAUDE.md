# JedaScripts

Standalone Python scripts that generate sales-analytics Excel reports for a seller on Ozon marketplace, enriched with brand/group/cost data from an internal 1C (UT11) instance. Also includes a turnover (оборачиваемость) report, a pricing-recommendation report, and a Flask web dashboard to trigger all of it from a browser. See [`README.md`](./README.md) for a human-oriented overview — this file is denser, implementation-focused notes for whoever (human or AI) is editing the code.

## What's here

```
grouped_scripts/    — sales reports, grouped Brand→Group→Subgroup hierarchy
flat_scripts/       — sales reports, same data flat (no grouping)
turnover_scripts/   — turnover (оборачиваемость) report + weekly summary
pricing_scripts/    — recommended sale price report
server_deploy/       — deployment snapshot: copies of all of the above + web dashboard
```

There are two parallel sets of the same four sales-report scripts, one per folder, differing only in section 7 (Excel generation). Each script resolves `keys.env` and its `reports_grouped/`/`reports_flat/` output folder via `REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))` (one level above the script's own folder), so both paths always point at the repo root regardless of the current working directory the script is invoked from — `python3 grouped_scripts/weeks_report.py` from the repo root and `cd grouped_scripts && python3 weeks_report.py` both work identically. If a script is ever moved to a different folder depth, `REPO_ROOT` must be adjusted accordingly. `turnover_scripts/` and `pricing_scripts/` follow the same `REPO_ROOT` pattern.

- **`grouped_scripts/`** — rows are grouped into a Brand → Group → Subgroup → article hierarchy with a subtotal row at each level (sums, recomputed weighted avg price, recomputed period-over-period %), using Excel's native collapsible row outline (matches the visual style of Ozon's own `ozon_management_*.xlsx` management report, minus the region-cluster level, which isn't tracked here). Writes into `reports_grouped/`.
- **`flat_scripts/`** — flat one-row-per-article list, no Brand/Group/Subgroup subtotals, no outline/collapse. This is the original (pre-grouping) report layout, restored from git history (commit `37f1c0b`) as a separate variant rather than replacing the grouped one. Writes into `reports_flat/`.

Within each folder:
- `weeks_report.py` — last 3 completed calendar weeks (Mon–Sun, MSK), one row per raw `offer_id` (SKU), no size/variant grouping.
- `weeks_groups_report.py` — same weekly logic, but collapses size/variant suffixes (e.g. `-42`, `-XL`) into one base article via `clean_offer_id()`.
- `months_report.py` — same monthly bucketing as `months_groups_report.py`, one row per raw `offer_id` (SKU), no size/variant grouping.
- `months_groups_report.py` — same grouped-article logic as `weeks_groups_report.py` but bucketed into the last 3 completed calendar months.

Each pair (weeks/months) follows the same split: the plain script keeps raw `offer_id` rows, the `_groups` script collapses size/variant suffixes via `clean_offer_id()`.

Output filenames distinguish both axes (period, article grouping, and subtotal hierarchy) — `grouped_scripts` output ends in `_Группировка.xlsx`, `flat_scripts` output ends in `_Список.xlsx`. Each folder also writes to its own reports directory, so both variants can be generated without overwriting each other:

| Script | `grouped_scripts/` → `reports_grouped/` | `flat_scripts/` → `reports_flat/` |
|---|---|---|
| `weeks_report.py` | `Отчет_Продаж_Недели_Артикулы_Группировка.xlsx` | `Отчет_Продаж_Недели_Артикулы_Список.xlsx` |
| `weeks_groups_report.py` | `Отчет_Продаж_Недели_Группы_Группировка.xlsx` | `Отчет_Продаж_Недели_Группы_Список.xlsx` |
| `months_report.py` | `Отчет_Продаж_Месяцы_Артикулы_Группировка.xlsx` | `Отчет_Продаж_Месяцы_Артикулы_Список.xlsx` |
| `months_groups_report.py` | `Отчет_Продаж_Месяцы_Группы_Группировка.xlsx` | `Отчет_Продаж_Месяцы_Группы_Список.xlsx` |

Returns (`/v1/returns/list`) are intentionally not fetched or reported in any of the eight scripts — removed as dead functionality (data was aggregated but never surfaced in the Excel output). If this is needed again, don't reinvent it from scratch.

All eight are independent, run-to-completion scripts (no shared module) — expect duplicated logic between them, both across script "kind" (weeks/months × articles/groups) and across the two folders. When fixing a bug in one, check whether the same bug exists in the others — in both folders. This duplication is a deliberate tradeoff (each script stays simple and self-contained), not an oversight — don't try to deduplicate into a shared module without the user explicitly asking for that refactor.

## Data flow (per sales-report script)

1. Load credentials from `keys.env`.
2. Compute period boundaries in MSK (`timezone(timedelta(hours=3))`).
3. Page through Ozon Seller API for each period: FBO postings (`/v3/posting/fbo/list`) and FBS postings (`/v4/posting/fbs/list`), cursor-paginated.
4. Aggregate per `offer_id`: gross ordered qty/amount, "clean" (actually purchased — status `delivered`/`last_mile`) qty/amount, and average price (computed as `clean_amount / clean_qty`, i.e. average price of actual purchases — consistent across all three scripts).
5. Fill in any period with zero activity so every product has an entry per period.
6. Fetch stock/catalog data from the internal 1C endpoint and join in Brand/Group/Subgroup by article.
7. Build a two-row-header Excel file via pandas + openpyxl (merged top header per period, green/red fill for % change columns, currency formatting, autosized columns).

## Turnover report (`turnover_scripts/`)

- **`turnover_report.py`** — per-article FBO stock, 28-day order count, paid-storage forecast, and days-of-stock-remaining, joined against 1C for cost price/brand/category. Rows are nested Категория → base article (no size) → article-with-size, same collapsible-outline style as `grouped_scripts`. Writes `Отчет_Оборачиваемость_{ДД.ММ}.xlsx` into `reports_turnover/`, with **two sheets**:
  1. The main hierarchical report.
  2. `Прогноз платности по месяцам` — per article, projected quantity becoming subject to paid storage in each of the next 6 calendar months (current + 5), derived from the manual Ozon export's forced-placement date and discounted by projected sales (current 28-day order rate treated as a flat monthly rate) between now and that date; articles that would sell out before the date don't appear at all.
- **`turnover_summary.py`** — reads every archived snapshot in `reports_turnover_archive/` (see web dashboard section below) and builds one row per snapshot with account-wide totals plus a week-over-week %-diff row. Does **not** call Ozon/1C at all — pure local aggregation over past `turnover_report.py` outputs. Snapshots less than `MIN_GAP_DAYS` (5) apart auto-collapse to one; this auto-selection can be overridden per-file via `/archive` checkboxes (stored in `reports_turnover_archive/.summary_selection.json`).

Two pieces of turnover data can't come from the public Seller API and must be downloaded by hand from the Ozon seller UI and dropped into `reports_turnover_input/` before running (the web dashboard does this as a file-upload form instead):
- **"Шаблон для обновления цен"** — current per-SKU price.
- **"Стоимость размещения по товарам на складе Ozon"** (tab "По товарам") — paid-storage quantity/forecast/date. **Ozon has changed this report's column layout at least once** (last confirmed 25.08.2026 — moved from columns P/R to R/T, plus added column U with an exact forced-placement date). If the paid-storage numbers in a new report look wrong (e.g. fractional "штук", implausibly large totals), check `read_manual_report_columns()`'s `usecols`/`header_markers` against a fresh download of the actual file before assuming anything else is broken — `turnover_summary.py` also has a defensive check that treats non-integer paid-storage values as a sign of exactly this kind of column drift and blanks that snapshot's paid-storage metrics rather than propagating garbage numbers.

## Pricing report (`pricing_scripts/`)

- **`pricing_report.py`** — per article, computes a recommended sale price for both FBO and FBS separately: `(Закупка + Логистика + Доставка до места выдачи) / (1 − Комиссия − Реклама − Другие удержания − Хранение − Маржа)`. Commission and current/promo price come from Ozon's `/v5/product/info/prices`; logistics cost comes from a fixed volume-based tariff table (`LOGISTICS_TIERS`, hardcoded — Ozon doesn't expose a clean per-SKU logistics figure); volume is derived from package dimensions via `/v4/product/info/attributes`. Also computes a "minimum price" column using a lower margin. Some percentages (advertising, "other deductions", storage, margin) are business-fixed constants, not derived from any API — see the constants at the top of the file if these numbers need updating. Writes `Отчет_Расчет_Цены_{ДД.ММ.ГГГГ}.xlsx` into `reports_pricing/`.

## Credentials

- `keys.env` (gitignored, not committed) holds `CLIENT_ID`, `API_KEY` (Ozon Seller API), and `LOGIN`, `PASSWORD` (1C basic auth). Never print or log these values.
- The 1C endpoint is a fixed internal URL (`http://ts.jedatools.ru:8080/...`) reachable only from the appropriate network — API calls will fail outside it.
- Ozon's own API (`api-seller.ozon.ru`) and the deployment server (`bo.jedatools.ru`) both occasionally have transient connectivity gaps lasting minutes — if a script/deploy step fails with a connection error, retry once or twice before assuming something is actually broken.

## Server deployment (`server_deploy/`)

`server_deploy/` is a **deployment snapshot**, not a separate project — it holds a second copy of all eleven report scripts (`server_deploy/grouped_scripts/`, `server_deploy/flat_scripts/`, `server_deploy/turnover_scripts/`, `server_deploy/pricing_scripts/`) plus a Flask web dashboard (`server_deploy/web_dashboard/`) meant to be uploaded as-is to a server (e.g. `bo.jedatools.ru`) so reports can be triggered from a browser button instead of a local terminal.

The only difference from the root copies: each sales-report script's `WEEKS_COUNT` (still named that even in the months scripts) is overridable via an optional first CLI argument (`python3 weeks_report.py 5` → last 5 weeks instead of the default 3), so the dashboard can pass a user-chosen period count. `turnover_report.py`/`turnover_summary.py`/`pricing_report.py` don't take a periods argument (their windows are fixed). `REPO_ROOT` resolution, output folders, and everything else is unchanged and still resolves relative to `server_deploy/` as its own root (so `server_deploy/keys.env`, `server_deploy/reports_grouped/`, etc. are separate from the root ones).

**This duplicates every report script a second time on top of the existing grouped/flat duplication** — a bug fixed in `grouped_scripts/weeks_report.py` will NOT automatically be fixed in `server_deploy/grouped_scripts/weeks_report.py`, and vice versa. When touching report logic (not just the CLI-arg parametrization), check both the root and `server_deploy` copy. Standard workflow used throughout this project's history: edit the root copy, verify it, `cp` it over the `server_deploy` copy (`diff` to confirm byte-identical), then `scp` to the server and re-verify there before committing.

Deployment access pattern used throughout: `scp` to push files, `ssh` for everything else (`python3 -m py_compile` to syntax-check before reloading, `kill -HUP <gunicorn-master-pid>` or restarting the systemd unit to pick up changes, `curl`/Playwright to verify the live page). No passwordless `sudo` is available in this environment — any change requiring `sudo` (e.g. editing `/etc/systemd/system/jeda-reports-web.service`) has to be prepared and handed to a human to apply.

`server_deploy/web_dashboard/app.py` runs independently of whatever else is on the deployment server (e.g. an unrelated Node/PM2 process serving other things) — its own venv, own port, own systemd unit (`jeda-reports-web.service`).

## Web dashboard (`server_deploy/web_dashboard/`)

Single-file Flask app (`app.py`) behind HTTP Basic Auth. `SCRIPTS` is the whitelist mapping a button's key to `(script path, output folder)` — the path to the script that actually runs is **never** built from user input, only looked up in this dict, to avoid command injection.

- `POST /run/<key>` — generic sales-report runner (JSON body: `periods`, `is_test`). Report generation itself runs in a background thread (`run_script_in_background`) so the HTTP request returns immediately; `GET /status/<key>` is polled by the page's JS to show progress.
- `POST /run/turnover` — separate route because it also accepts the two/three manually-uploaded Ozon export files as multipart form data.
- `POST /run/turnover_summary`, `POST /run/pricing` — no periods, no file uploads.
- **Test vs. production runs**: every run button first asks (custom modal, not the native `confirm()`) whether this is a test or a real run. Test runs move their output to `<folder>_test/` instead of the real output folder. Production runs additionally get copied (not moved) into `<folder>_archive/` with a date prefix, building up history without disturbing the "latest" file in the main output folder.
- **Archive** (`/archive` page): per report type, shows the full `<folder>_archive/` history with download/delete links, plus a manual-upload form (for backfilling old reports that predate the archive feature). For turnover specifically, each archived file also gets a "in summary" checkbox — `turnover_summary.py`'s auto-selection (closest-5-days-apart snapshots) can be overridden per file; overrides live in `reports_turnover_archive/.summary_selection.json`.
- **Logs** (`/logs` page): every run writes a full stdout/stderr transcript to `logs/<key>_<timestamp>.log`, listed here.
- `run_status` (in-process dict, guarded by a `threading.Lock`) is why the systemd unit runs gunicorn with **exactly one process** (`-w 1`) — multiple separate processes would each have their own copy of `run_status`, and a status poll could land on a process that doesn't know a run finished. If more concurrency is ever needed, use threads within that one process (`--worker-class gthread --threads N`), not more processes.

**Known reliability issue**: gunicorn's default `sync` worker can only handle one request at a time; a single client that opens a connection and stalls (bad network, aborted download) blocks the entire dashboard until that request times out or the worker is killed. This has caused real multi-hour outages. Mitigation currently in place: `healthcheck.sh` + a cron entry (`*/5 * * * *`) that curls `127.0.0.1:<port>/`, and if it doesn't get a 200, kills the gunicorn processes (it can do this without `sudo` because they run as the same unprivileged user) and lets systemd's `Restart=always` bring the service back — so outages self-heal within ~5 minutes instead of lasting until someone notices. The real fix (`--worker-class gthread --threads 4`, prepared in `jeda-reports-web.service` in this repo) needs a `sudo systemctl daemon-reload && sudo systemctl restart jeda-reports-web` that hasn't been applied on the live server yet (no `sudo` access available when this was last worked on).

## Conventions

- Comments and prints are in Russian; keep new comments/output consistent with that.
- `*.xlsx` and `keys.env` are gitignored — never commit generated reports or credentials.
- No test suite. `requirements.txt` at the repo root lists the shared dependencies (`requests`, `pandas`, `python-dotenv`, `openpyxl`, `python-calamine`); `server_deploy/web_dashboard/requirements.txt` additionally lists `flask` and `gunicorn` for the dashboard's own venv.
- Ozon API pagination pattern used throughout: loop while `has_next` is true, feeding back `cursor` (postings); `/v3/product/list`-style endpoints instead loop on `last_id`.
- Before deploying any change to a report script or `app.py`, verify it end-to-end against real data (run the script, or load the dashboard page with Playwright and check for console/page errors) — this project has no automated tests, so manual verification before every deploy is the only safety net.
