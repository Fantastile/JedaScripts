# JedaScripts

Standalone Python scripts that generate sales-analytics Excel reports for a seller on Ozon marketplace, enriched with brand/group data from an internal 1C (UT11) instance.

## What's here

There are two parallel sets of the same four scripts, one per folder, differing only in section 7 (Excel generation). Each script resolves `keys.env` and its `reports_grouped/`/`reports_flat/` output folder via `REPO_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))` (one level above the script's own folder), so both paths always point at the repo root regardless of the current working directory the script is invoked from — `python3 grouped_scripts/weeks_report.py` from the repo root and `cd grouped_scripts && python3 weeks_report.py` both work identically. If a script is ever moved to a different folder depth, `REPO_ROOT` must be adjusted accordingly.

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

All eight are independent, run-to-completion scripts (no shared module) — expect duplicated logic between them, both across script "kind" (weeks/months × articles/groups) and across the two folders. When fixing a bug in one, check whether the same bug exists in the others — in both folders.

## Data flow (per script)

1. Load credentials from `keys.env`.
2. Compute period boundaries in MSK (`timezone(timedelta(hours=3))`).
3. Page through Ozon Seller API for each period: FBO postings (`/v3/posting/fbo/list`) and FBS postings (`/v4/posting/fbs/list`), cursor-paginated.
4. Aggregate per `offer_id`: gross ordered qty/amount, "clean" (actually purchased — status `delivered`/`last_mile`) qty/amount, and average price (computed as `clean_amount / clean_qty`, i.e. average price of actual purchases — consistent across all three scripts).
5. Fill in any period with zero activity so every product has an entry per period.
6. Fetch stock/catalog data from the internal 1C endpoint and join in Brand/Group/Subgroup by article.
7. Build a two-row-header Excel file via pandas + openpyxl (merged top header per period, green/red fill for % change columns, currency formatting, autosized columns).

## Credentials

- `keys.env` (gitignored, not committed) holds `CLIENT_ID`, `API_KEY` (Ozon Seller API), and `LOGIN`, `PASSWORD` (1C basic auth). Never print or log these values.
- The 1C endpoint is a fixed internal URL (`http://ts.jedatools.ru:8080/...`) reachable only from the appropriate network — API calls will fail outside it.

## Server deployment (`server_deploy/`)

`server_deploy/` is a **deployment snapshot**, not a separate project — it holds a second copy of the same eight report scripts (`server_deploy/grouped_scripts/`, `server_deploy/flat_scripts/`) plus a Flask web dashboard (`server_deploy/web_dashboard/`) meant to be uploaded as-is to a server (e.g. `bo.jedatools.ru`) so reports can be triggered from a browser button instead of a local terminal.

The only difference from the root `grouped_scripts/`/`flat_scripts/` copies: each script's `WEEKS_COUNT` (still named that even in the months scripts) is overridable via an optional first CLI argument (`python3 weeks_report.py 5` → last 5 weeks instead of the default 3), so the dashboard can pass a user-chosen period count. `REPO_ROOT` resolution, output folders, and everything else is unchanged and still resolves relative to `server_deploy/` as its own root (so `server_deploy/keys.env`, `server_deploy/reports_grouped/`, `server_deploy/reports_flat/` are separate from the root ones).

**This duplicates all eight scripts a second time on top of the existing grouped/flat duplication** — a bug fixed in `grouped_scripts/weeks_report.py` will NOT automatically be fixed in `server_deploy/grouped_scripts/weeks_report.py`, and vice versa. When touching report logic (not just the CLI-arg parametrization), check all four locations, not just two.

`server_deploy/web_dashboard/app.py` runs independently of whatever else is on the deployment server (e.g. an unrelated Node/PM2 process serving other things) — its own venv, own port, own systemd unit (`jeda-reports-web.service`, not committed to run anywhere by default).

## Conventions

- Comments and prints are in Russian; keep new comments/output consistent with that.
- `*.xlsx` and `keys.env` are gitignored — never commit generated reports or credentials.
- No test suite, no package management file (no requirements.txt/pyproject.toml) — dependencies (`requests`, `pandas`, `python-dotenv`, `openpyxl`) are assumed pre-installed in the environment.
- Ozon API pagination pattern used throughout: loop while `has_next` is true, feeding back `cursor` (postings).
