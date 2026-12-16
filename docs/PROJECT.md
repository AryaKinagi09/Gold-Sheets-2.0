# Gold Sheets 2.0 — Project Documentation

**Last updated:** November 2026  
**Repo:** [AryaKinagi09/Gold-Sheets-2.0](https://github.com/AryaKinagi09/Gold-Sheets-2.0)  
**Status:** Phase 2 (containerized app) — corporate PDF generation working; division PDFs generate with shared header fields; Salesforce DataAccess + cutover wiring ready (awaiting QA field API names + credentials).

This document records everything built so far: goals, architecture, data model, APIs, UI, PDF fill behavior, setup, known limits, and planned next steps.

---

## 1. Purpose

Gold Sheets are internal PDFs used to summarize a builder’s national and division-level picture (rank, closings, pricing, strategies, divisions, NAM, etc.).

**Goal:** cut manual assembly by filling the **Gold Sheet 2.0 (Internal)** fillable PDF from known sources, with a clear path:

1. Local Python script (P1)  
2. Containerized app + Mongo stand-ins (P2 — current)  
3. Salesforce-backed data via one swap point (later P2)  
4. AI-assisted content for non-lookup fields (P3)

Human QA remains part of the production process.

---

## 2. Phases

| Phase | Scope | Status |
|-------|--------|--------|
| **P1** | `fill_gold_sheet.py` — read SFXL + Prior GS Excel, fill PDF | Done (foundation; still usable standalone) |
| **P2** | Docker: FastAPI + static UI + Mongo; Corporate / Divisions modes | In progress — generate works |
| **P2 later** | Replace Mongo with Salesforce (`DATA_SOURCE=salesforce`) | Code ready — config/credentials pending |
| **P3** | AI for collection / summarization / inference | Planned |

---

## 3. What exists today (inventory)

```
Gold Sheets/
├── fill_gold_sheet.py          # P1 core: Excel load, field extract, PDF fill
├── docker-compose.yml          # mongo + api
├── requirements.txt            # host-side helpers (imports)
├── backend/
│   ├── Dockerfile
│   ├── requirements.txt
│   └── app/
│       ├── main.py             # FastAPI routes + static UI mount
│       ├── data_access.py      # DataAccess protocol + MongoDataAccess
│       └── generate.py         # Mongo → field map → corporate/division PDF
├── frontend/
│   ├── index.html
│   ├── app.js
│   └── styles.css
├── mongo/import/
│   ├── import_sfxl.py          # Builder Accounts SF report → sfxl_accounts
│   └── import_prior_gs.py      # GS - *.xlsx/xlsm → prior_gold_sheets
├── docs/
│   ├── PROJECT.md              # this file
│   └── data-access.md          # DataAccess swap contract
├── outputs/                    # generated PDFs (gitignored)
└── (local only, gitignored)
    ├── Gold sheet 2.0 template -Internal Version .pdf
    ├── Builder Accounts Salesforce Report.xlsx
    └── GS - *.xlsx / *.xlsm
```

**GitHub:** code is pushed to `main` on `Gold-Sheets-2.0`. PDFs, Excel, mapping JSON, and `outputs/` are **not** committed (see `.gitignore`).

---

## 4. Architecture

```
┌─────────────────┐     HTTP      ┌──────────────────────┐
│  Browser UI     │ ────────────► │  FastAPI (port 8000) │
│  frontend/*     │ ◄──────────── │  app/main.py         │
└─────────────────┘   PDF / ZIP   └──────────┬───────────┘
                                             │
                          DataAccess (mongo) │
                                             ▼
                                  ┌──────────────────────┐
                                  │  MongoDB (27018 host │
                                  │  / 27017 in Docker)  │
                                  │  sfxl_accounts       │
                                  │  prior_gold_sheets   │
                                  └──────────────────────┘
                                             │
                                             ▼
                                  fill_gold_sheet.fill_pdf()
                                  + 4-page Internal template
```

| Piece | Role |
|-------|------|
| Frontend | Corporate vs Divisions; builder picker; division checkboxes; download |
| API | Lists builders/regions; gates on prior sheet; builds fields; returns PDF/ZIP |
| MongoDB | Temporary stand-in for Salesforce report rows + prior Gold Sheet fields |
| `fill_gold_sheet.py` | Shared fill engine (script CLI + API both use it) |
| PDF template | Mounted read-only into the API container |

**Single swap point for Salesforce:** routes and generate code only talk to `DataAccess`. Today that is `MongoDataAccess`. A future `SalesforceDataAccess` should implement the same methods; switch with `DATA_SOURCE`.

---

## 5. Terminology (important)

| Term in the app | Meaning |
|-----------------|--------|
| **Builder** | Parent company identity (`builder_key`, e.g. `shea_homes`) |
| **Corporate sheet** | PDF pages **1–2** (template indices 0–1): national / corporate view; **all** operating divisions listed |
| **Division sheet** | PDF pages **3–4** (indices 2–3): per operating division; one PDF per selected division |
| **Division / region_label** | Operating unit under a builder (e.g. “Central Florida Active Adult”). In the UI this is labeled **Divisions**, not geography “region” |
| **Corporate / HQ account** | SFXL row that is the company HQ (filtered out of division lists) |

Do not confuse **division** (operating unit in this product) with a Salesforce geography “region” unless the business later aligns those names.

---

## 6. Data sources

### 6.1 SFXL — Builder Accounts Salesforce Report

- **File (local):** `Builder Accounts Salesforce Report.xlsx` (gitignored)  
- **Import:** `mongo/import/import_sfxl.py`  
- **Collection:** `sfxl_accounts`  

Each account row becomes a document with:

| Field | Purpose |
|-------|---------|
| `builder_key` | Parent builder slug from account name (`Shea Homes - …` → `shea_homes`) |
| `account_name` | Full SF account name |
| `is_corporate` | HQ / corporate naming heuristic |
| `region_label` | Division label stripped from account name (null for pure corporate) |
| `website`, `type`, `physical_state`, `last_modified_date` | Common columns |
| `raw` | Full Excel row dict so fill can use any column later |
| `source` | `sfxl_xlsx` |

**Key design:** `builder_key` is always the **parent** builder, not per-division. That lets one builder list many divisions.

**Live import size (as of late Oct 2026 setup):** ~698 accounts, ~130 builders, ~612 divisions (exact counts change with re-import).

### 6.2 Prior Gold Sheet (PGS)

- **Files (local):** `GS - *.xlsx` / `GS - *.xlsm` (gitignored)  
- **Import:** `mongo/import/import_prior_gs.py`  
- **Collection:** `prior_gold_sheets`  

One document per `(builder_key, year)` with extracted `fields`, including approximately:

- Account Name, Builder Rank, Annual Closings  
- National Average Selling Price, Spec Home %  
- Rebate Structure, Design Center Program  
- 2026 Pricing Action Status, National Pricing, Special Terms  
- Builder Strategy (up to 4)  
- National Account Manager, NAM Email  
- Operating Divisions (legacy text; live division list prefers SFXL)

**Generate gate:** API refuses PDF generation if there is no prior sheet for that `builder_key` + year. UI shows builders without a prior as `(no prior sheet)` and disables Generate.

**Imported priors in the first Mongo load:** Shea Homes and Brookfield (2 docs). More can be imported by dropping additional `GS - *.xlsx` files and re-running the import script.

### 6.3 PDF template

- **File:** `Gold sheet 2.0 template -Internal Version .pdf` (gitignored)  
- **Compose mount:** `./Gold sheet 2.0 template -Internal Version .pdf` → `/data/template.pdf`  
- **Layout:** 4 pages — corporate content on 1–2, division content on 3–4; some header field names are shared across pages.

---

## 7. Corporate vs division generation

| | Corporate | Division |
|-|-----------|----------|
| UI | Builder only | Builder → check one or more divisions |
| API `sheet_type` | `corporate` | `division` |
| `regions` body | Ignored (always all SFXL rows for roster) | Required (≥1 division label) |
| Output pages | 1–2 | 3–4 |
| Output file | `GS_{Builder}_{year}_corporate.pdf` | One PDF per division, or a ZIP if multiple |
| Division roster (`Divisions_*`) | All operating divisions from SFXL | Same roster computation (shared names); division-**body** fields still largely unmapped |
| Display name | Builder name | `{Builder} - {Division}` |

**Division body mapping (executives, fireplace use, etc.) is not done yet.** Division PDFs can show shared header values; most page 3–4–specific sections stay empty until those PDF fields are mapped.

---

## 8. PDF field mapping (corporate / shared)

Logical values built in `backend/app/generate.py` → `build_field_values_from_mongo`, then written by `fill_gold_sheet.fill_pdf` using `PDF_FIELD_CANDIDATES` name resolution.

| PDF logical | Typical source |
|-------------|----------------|
| Builder_Name | Prior “Account Name” (+ division suffix in division mode) |
| Headquarters | SFXL Physical State/Province (corporate row) |
| Website_URL | SFXL Website |
| Market_Facing_Position | SFXL Type |
| Date | Today (`MM/DD/YYYY`) |
| NAM_Name / NAM_Email | Prior GS |
| Builder_Rank | Prior GS |
| Annual_Closings | Prior GS (integer commas) |
| National_ASP | Prior GS (USD) |
| Spec_Percent | Prior GS (percent formatting) |
| Rebate_Structure | Prior GS (block extract + casing) |
| Model_Home_Design_Center_Program | Prior GS |
| Pricing_Actions | Prior GS “2026 Pricing Action Status” |
| National_Pricing / Special_Terms | Prior GS |
| GrowthStrat1–4_Text + Growth_Strat_1–4 labels | Prior “Builder Strategy” |
| Divisions_1–4 / Total_D | Built from SFXL operating division names |

Formatting helpers live in `fill_gold_sheet.py` (currency, percent, display casing, division bucketing, auto font sizing for Acrobat).

---

## 9. PDF fill pipeline (and the blank-PDF bug)

### Correct order

1. Load full 4-page template.  
2. Resolve field names; apply text styles / `/DA`.  
3. Write values and **regenerate appearances** on every page (`auto_regenerate=True`).  
4. If corporate or division mode: write to a buffer, then `PdfWriter.append(..., pages=page_indices)` so annotations/appearances stay with the kept pages.  
5. Keep `/NeedAppearances`.

### What went wrong earlier

- Filling **after** slicing pages, or dropping widget appearances when trimming, produced **blank** PDFs in Acrobat (AcroForm / appearance streams broken).  
- Fix: fill full template first; **keep** appearances when `page_indices` is set; use `append(..., pages=...)` rather than copying page objects alone.

Verified working for Shea corporate (pages 1–2) and division trim (pages 3–4) after rebuild.

---

## 10. API reference

Base URL (local Docker): `http://localhost:8000`

| Method | Path | Description |
|--------|------|-------------|
| GET | `/health` | Mongo ping + document counts |
| GET | `/builders` | All builders (`builder_key`, name, `region_count`, `has_prior_gold_sheet`, …) |
| GET | `/divisions` | Flat list of operating divisions across builders |
| GET | `/builders/{builder_key}/regions` | Divisions for one builder (404 if unknown key) |
| POST | `/generate` | Build PDF or ZIP (or JSON if `dry_run`) |
| GET | `/` | Static frontend |

### POST `/generate` body

```json
{
  "builder_key": "shea_homes",
  "sheet_type": "corporate",
  "regions": null,
  "year": 2026,
  "dry_run": false
}
```

Division example:

```json
{
  "builder_key": "shea_homes",
  "sheet_type": "division",
  "regions": ["Central Florida Active Adult"],
  "year": 2026,
  "dry_run": false
}
```

| Response | When |
|----------|------|
| `application/pdf` | Corporate, or single division |
| `application/zip` | Multiple divisions |
| JSON with `field_values` | `dry_run: true` |
| 404 | No prior sheet or no SFXL rows |
| 400 | Division mode with no `regions` |

Frontend is served by mounting `frontend/` as static files on `/` (same origin as API).

---

## 11. Frontend behavior

- **Sheet type toggle:** Corporate | Divisions  
- **Corporate:** searchable builder combobox → Generate (all divisions listed on the sheet automatically)  
- **Divisions:** same builder list (filtered to those with `region_count > 0`) → load `/builders/{key}/regions` → checkboxes + select all + search → Generate  
- Builders without `has_prior_gold_sheet` show `(no prior sheet)` and cannot generate  
- Download uses `Content-Disposition` filename when present  

Files: `frontend/index.html`, `app.js`, `styles.css`.

---

## 12. Docker & local operations

### Compose services

| Service | Image / build | Host port |
|---------|---------------|-----------|
| `mongo` | `mongo:7` | **27018** → 27017 |
| `api` | `backend/Dockerfile` (Python 3.12, uvicorn) | **8000** |

Credentials: set `MONGO_USERNAME`, `MONGO_PASSWORD`, `MONGO_URI`, and (for host tools) `MONGO_URI_HOST` in local `.env` (see `.env.example`). Never commit real passwords.

**Why 27018?** Host Mongo / Compass often already uses 27017; mapping to 27018 avoids auth conflicts. Inside the Compose network the API still uses `mongo:27017`.

### Start / rebuild

```powershell
cd "C:\Users\kinagia\Desktop\Gold Sheets"
copy .env.example .env   # fill MONGO_* (and SF_* if using Salesforce)
docker compose up -d --build
```

UI: http://localhost:8000  
Health: http://localhost:8000/health  

### Import data (host Python + pymongo)

Use **27018** when talking to Compose Mongo from the host (`MONGO_URI_HOST` in `.env`):

```powershell
# SFXL
python mongo/import/import_sfxl.py --mongo-uri $env:MONGO_URI_HOST

# Prior GS (all GS - *.xlsx/xlsm in project root, or pass --files)
python mongo/import/import_prior_gs.py --mongo-uri $env:MONGO_URI_HOST
```

Compass URI: same value as `MONGO_URI_HOST` in your local `.env`.

### P1 script (optional, without Docker)

```powershell
python fill_gold_sheet.py --help
```

Still useful for dry-runs / inspect against local Excel + template.

---

## 13. DataAccess contract (Salesforce readiness)

See also [data-access.md](./data-access.md).

Required methods:

- `list_builders()`  
- `list_divisions()`  
- `list_regions(builder_key)`  
- `get_prior_gold_sheet(builder_key, year)`  
- `get_sfxl_accounts(builder_key, region_labels | None)`  

Env: `DATA_SOURCE=mongo` (default) or `DATA_SOURCE=salesforce`.  
Salesforce implementation: `SalesforceDataAccess` + `backend/config/sf_field_map.json`.  
See [salesforce-integration.md](./salesforce-integration.md).

---

## 14. Problems solved along the way (changelog of decisions)

| Issue | Resolution |
|-------|------------|
| Mongo auth / port clash on 27017 | Host maps **27018**; docs/scripts use that URI |
| `builder_key` per region broke grouping | Parent-key from account name; re-import SFXL |
| Empty builder dropdown | Simplified `list_builders`; UI `ensureBuildersLoaded` + no-cache fetch |
| “Corporate” cluttering display names | Strip HQ/Corporate suffixes for UI labels |
| Blank generated PDFs | Fill full template → regenerate APs → trim with `append(..., pages=...)` keeping appearances |
| Corporate vs division product ask | Separate sheet types / page ranges; corporate lists all divisions |
| Pip SSL in Docker build | `--trusted-host` flags in Dockerfile |
| Git ownership warning on Windows | `git config --global --add safe.directory` for the project path |

---

## 15. Known limitations

1. **Division-only AcroForm fields** on pages 3–4 are mostly unmapped.  
2. **Prior GS coverage** is only as wide as imported workbooks (initially 2 builders). Generate is blocked without a prior.  
3. **Mongo is a stand-in** — not production Salesforce sync; no incremental refresh job.  
4. **Dev credentials** in compose are not for production.  
5. Template / Excel stay **local** (not in git) — teammates need copies mounted/imported.  
6. No auth on the API UI yet.  
7. Font / Acrobat quirks were tuned for corporate body fields; edge cases may still need QA.

---

## 16. Suggested next work

1. Map division page body fields (from business owners / template field dump).  
2. Import more prior Gold Sheets so more builders can generate.  
3. Salesforce path: ITSR / ARB / CAB / sandbox with stakeholders; implement `SalesforceDataAccess`.  
4. Harden for shared hosting (secrets, auth, backup of Mongo or cutover to SF).  
5. Optional: CI, automated dry-run smoke tests for Shea corporate + one division.

---

## 17. Governance / Salesforce path (notes from planning)

Not implemented in code — process context only:

- Prefer **sandbox** before production Salesforce access.  
- App should stay behind one **DataAccess** boundary for IT review.  
- Expect **ITSR / ARB / CAB** style review for production and SF integration; coordinate with marketing (SF data ownership) and IT (Pete / Sarah / teammates as applicable).  
- Order of operations discussed: align architecture and ARB needs with Salesforce access planning rather than hard-coding SF into the UI.

---

## 18. How to verify a healthy local stack

1. `docker compose up -d --build`  
2. Open http://localhost:8000/health — expect `status: ok` and non-zero counts after import  
3. UI → Corporate → Shea Homes → Generate → pages 1–2 filled in Acrobat  
4. UI → Divisions → Shea → one division → Generate → pages 3–4; header fields present  
5. Optional: POST `/generate` with `"dry_run": true` and inspect `field_values` JSON  

---

## 19. Related docs

| Doc | Content |
|-----|---------|
| [README.md](../README.md) | Short overview + quick start |
| [data-access.md](./data-access.md) | DataAccess protocol and Mongo vs future SF |
