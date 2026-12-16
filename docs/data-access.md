# DataAccess — single swap point for data

All API routes and generation code load builder data only through `DataAccess` (`backend/app/data_access.py`). Fill logic never talks to Mongo or Salesforce directly beyond what this layer returns.

## Why

When Salesforce replaces the Excel → Mongo stand-ins, only the data-access implementation and env config change. Routes (`main.py`) and field builders (`generate.py`) stay the same.

## Protocol

```python
class DataAccess(Protocol):
    def list_builders(self) -> list[dict]: ...
    def list_divisions(self) -> list[dict]: ...
    def list_regions(self, builder_key: str) -> list[dict]: ...
    def get_prior_gold_sheet(self, builder_key: str, year: int = 2026) -> dict | None: ...
    def get_sfxl_accounts(
        self, builder_key: str, region_labels: list[str] | None = None
    ) -> list[dict]: ...
```

`get_prior_gold_sheet` is the Gold Sheet content document (Mongo prior workbook **or** Salesforce Gold Sheet Profile). The method name is kept for compatibility.

## Implementations

| Env | Class |
|-----|--------|
| `DATA_SOURCE=mongo` (default) | `MongoDataAccess` |
| `DATA_SOURCE=salesforce` | `SalesforceDataAccess` |

### Mongo collections

- `sfxl_accounts`
- `prior_gold_sheets`

### Salesforce

- Objects/fields configured in `backend/config/sf_field_map.json`
- Auth via env vars (see `.env.example` and [salesforce-integration.md](./salesforce-integration.md))
- Account rows → division roster + header facts
- Gold Sheet Profile → `fields` used by PDF fill

## Switch

1. Align `sf_field_map.json` with Liz’s QA API names  
2. Set Salesforce credentials in `.env`  
3. `DATA_SOURCE=salesforce`  
4. `docker compose up -d --build`  
5. Hit `/integration/status` and `/health`
