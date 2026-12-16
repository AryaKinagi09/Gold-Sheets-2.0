# Salesforce integration readiness

The app is wired for Salesforce cutover. Local Mongo remains the default until you flip `DATA_SOURCE`.

## What’s ready

| Piece | Status |
|-------|--------|
| `DataAccess` protocol | Done |
| `MongoDataAccess` | Done (default) |
| `SalesforceDataAccess` | Done |
| REST client (password / client credentials / session token) | Done |
| Configurable field map | `backend/config/sf_field_map.json` |
| `/integration/status` checklist | Done |
| `/health` reports `data_source` | Done |
| PDF fill path unchanged | Done — Date = generate day |

## Cutover steps (when Liz’s QA sandbox is ready)

1. **Get API names** for Gold Sheet Profile + Account fields from Liz.  
2. **Edit** `backend/config/sf_field_map.json` so every PDF logical field points at the real SF API name.  
3. **Copy** `.env.example` → `.env` and set auth (QA first: `SF_DOMAIN=test`).  
4. Set `DATA_SOURCE=salesforce`.  
5. Rebuild/restart:

```powershell
docker compose up -d --build
```

6. Check:

- http://localhost:8000/integration/status  
- http://localhost:8000/health  
- UI generate for a builder that has Profile data in QA  

## Auth options

Pick one:

1. **Username + password + security token** (`SF_USERNAME`, `SF_PASSWORD`, `SF_SECURITY_TOKEN`) — optional Connected App client id/secret for OAuth password grant; otherwise SOAP login is used.  
2. **Client credentials** (`SF_CLIENT_ID`, `SF_CLIENT_SECRET`, `SF_INSTANCE_URL`).  
3. **Session** (`SF_ACCESS_TOKEN`, `SF_INSTANCE_URL`).

## Data mapping

- **Gold Sheet Profile** → same shape as former `prior_gold_sheets` (`fields` dict used by PDF fill).  
- **Account** rows → same shape as former `sfxl_accounts` (division roster + header website/type/state).  
- UI flag `has_prior_gold_sheet` means “has a Gold Sheet Profile” when on Salesforce.

## Still out of scope for this cutover

- Division-only body fields on pages 3–4 (need business field map)  
- Dynamic region map images  
- Production Connected App hardening / ARB packaging  

## Rollback

Set `DATA_SOURCE=mongo` and restart — Mongo path is unchanged.
