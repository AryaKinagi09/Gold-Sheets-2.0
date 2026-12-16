# Gold Sheets 2.0

Internal tool to generate **Gold Sheet 2.0 (Internal)** PDFs from builder account data and prior Gold Sheet content.

**Full write-up of everything built so far:** [docs/PROJECT.md](docs/PROJECT.md)

## Goal

Reduce manual assembly of Gold Sheets by automating field fill from known sources:

**Local script (P1) → containerized app + Mongo (P2) → Salesforce via one DataAccess swap → AI-assisted content (P3).**

## Current status (P2)

| Capability | Status |
|------------|--------|
| Docker Compose (API + Mongo) | Working |
| Corporate PDF (pages 1–2) | Working |
| Division PDF (pages 3–4) | Working (shared header; body fields mostly unmapped) |
| Mongo stand-ins for SFXL + Prior GS | Working |
| Salesforce `DataAccess` + cutover wiring | Ready — flip `DATA_SOURCE=salesforce` after field map + QA auth |
| AI (P3) | Planned |

Salesforce cutover guide: [docs/salesforce-integration.md](docs/salesforce-integration.md)

## Quick start

```powershell
cd "C:\Users\kinagia\Desktop\Gold Sheets"
docker compose up -d --build
```

- App: http://localhost:8000  
- Health: http://localhost:8000/health  
- Mongo from host: `localhost:27018` (user `goldsheets` / pass `goldsheets_dev`)

Import Excel sources (files stay local; not in git):

```powershell
python mongo/import/import_sfxl.py --mongo-uri "mongodb://goldsheets:goldsheets_dev@localhost:27018/?authSource=admin"
python mongo/import/import_prior_gs.py --mongo-uri "mongodb://goldsheets:goldsheets_dev@localhost:27018/?authSource=admin"
```

## Architecture (short)

| Piece | Role |
|-------|------|
| `frontend/` | Corporate / Divisions UI |
| `backend/app/` | FastAPI + generate orchestration |
| `fill_gold_sheet.py` | Shared Excel extract + PDF fill |
| MongoDB | Temporary SFXL + Prior GS store |
| `DataAccess` | Only place to swap Mongo → Salesforce later |

Details: [docs/PROJECT.md](docs/PROJECT.md) · [docs/data-access.md](docs/data-access.md)

## Repo layout

```
fill_gold_sheet.py      # P1 fill engine
backend/                # FastAPI + Dockerfile
frontend/               # Static UI
mongo/import/           # SFXL + Prior GS importers
docs/                   # Project documentation
docker-compose.yml
```

PDFs, Excel workbooks, `shea_mapping.json`, and `outputs/` are gitignored.

## GitHub

https://github.com/AryaKinagi09/Gold-Sheets-2.0
