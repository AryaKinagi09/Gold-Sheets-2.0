import os
from pathlib import Path
from typing import Any, Literal

from fastapi import FastAPI, HTTPException
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field
from pymongo import MongoClient
from pymongo.database import Database

from app.data_access import get_data_access
from app.generate import (
    build_field_values_from_mongo,
    generate_division_bundle,
    generate_pdf,
    safe_filename,
)

app = FastAPI(title="Gold Sheets API")


def data_source() -> str:
    return os.environ.get("DATA_SOURCE", "mongo").strip().lower()


def get_db() -> Database | None:
    if data_source() != "mongo":
        return None
    uri = os.environ.get("MONGO_URI")
    if not uri:
        raise RuntimeError("MONGO_URI is required when DATA_SOURCE=mongo")
    client = MongoClient(uri, serverSelectionTimeoutMS=3000)
    return client[os.environ.get("MONGO_DB", "gold_sheets")]


def dao():
    return get_data_access(get_db())


class GenerateRequest(BaseModel):
    builder_key: str
    sheet_type: Literal["corporate", "division"] = "corporate"
    regions: list[str] | None = Field(
        default=None,
        description=(
            "Division labels. Corporate ignores this and always uses all "
            "divisions. Division mode requires one or more labels."
        ),
    )
    year: int = 2026
    dry_run: bool = False


@app.get("/health")
def health():
    source = data_source()
    payload: dict[str, Any] = {
        "status": "ok",
        "data_source": source,
        "integration_ready": True,
    }
    if source == "mongo":
        db = get_db()
        assert db is not None
        db.client.admin.command("ping")
        payload["sfxl_accounts"] = db.sfxl_accounts.count_documents({})
        payload["prior_gold_sheets"] = db.prior_gold_sheets.count_documents({})
        return payload

    # Salesforce mode — report connectivity without requiring Mongo
    try:
        from app.salesforce_client import SalesforceClient
        from app.sf_config import load_field_map, load_salesforce_settings

        settings = load_salesforce_settings()
        settings.validate_auth()
        field_map = load_field_map(settings.field_map_path)
        client = SalesforceClient(settings)
        ping = client.ping()
        payload["salesforce"] = ping
        payload["profile_object"] = field_map.get("profile_object")
        payload["field_map_path"] = str(settings.field_map_path)
        if not ping.get("ok"):
            payload["status"] = "degraded"
        return payload
    except Exception as exc:
        raise HTTPException(status_code=503, detail=f"Salesforce unavailable: {exc}") from exc


@app.get("/integration/status")
def integration_status():
    """Checklist for Salesforce cutover readiness."""
    source = data_source()
    from app.sf_config import load_field_map, load_salesforce_settings

    settings = load_salesforce_settings()
    field_map_ok = False
    field_map_path = str(settings.field_map_path)
    profile_object = None
    mapped_fields = 0
    try:
        field_map = load_field_map(settings.field_map_path)
        field_map_ok = True
        profile_object = field_map.get("profile_object")
        mapped_fields = len((field_map.get("profile") or {}).get("fields") or {})
    except Exception as exc:
        field_map_error = str(exc)
    else:
        field_map_error = None

    auth_configured = (
        settings.uses_session
        or settings.uses_password_flow
        or settings.uses_client_credentials
    )
    sf_ping = None
    if source == "salesforce" and auth_configured:
        try:
            from app.salesforce_client import SalesforceClient

            sf_ping = SalesforceClient(settings).ping()
        except Exception as exc:
            sf_ping = {"ok": False, "error": str(exc)}

    return {
        "data_source": source,
        "app_ready": True,
        "salesforce_data_access": True,
        "auth_configured": auth_configured,
        "auth_modes_available": {
            "session_token": bool(settings.access_token and settings.instance_url),
            "username_password": settings.uses_password_flow,
            "client_credentials": settings.uses_client_credentials,
        },
        "field_map_ok": field_map_ok,
        "field_map_path": field_map_path,
        "field_map_error": field_map_error,
        "profile_object": profile_object,
        "mapped_profile_fields": mapped_fields,
        "salesforce_ping": sf_ping,
        "remaining_manual_steps": [
            "Confirm Gold Sheet Profile API names with Liz and update backend/config/sf_field_map.json",
            "Set Salesforce auth env vars (QA sandbox first)",
            "Set DATA_SOURCE=salesforce and rebuild/restart",
            "Verify National Accounts test data exists for at least one builder",
            "Division body fields and region-map images are still out of scope for this cutover",
        ],
    }


@app.get("/builders")
def builders():
    return dao().list_builders()


@app.get("/divisions")
def divisions():
    """Operating divisions only (no corporate accounts)."""
    return dao().list_divisions()


@app.get("/builders/{builder_key}/regions")
def regions(builder_key: str):
    data = dao()
    known = {item["builder_key"] for item in data.list_builders()}
    if builder_key not in known:
        raise HTTPException(status_code=404, detail="Builder not found")
    return data.list_regions(builder_key)


@app.post("/generate")
def generate(body: GenerateRequest):
    data = dao()
    prior = data.get_prior_gold_sheet(body.builder_key, body.year)
    if not prior:
        detail = (
            f"No Gold Sheet Profile for builder_key={body.builder_key}"
            if data_source() == "salesforce"
            else f"No prior Gold Sheet for builder_key={body.builder_key}"
        )
        raise HTTPException(status_code=404, detail=detail)

    # Corporate always loads every account row so Divisions_* lists all units.
    # Division mode still loads all rows for corporate header fields; the
    # selected labels only control which division PDF(s) are produced.
    sfxl_docs = data.get_sfxl_accounts(body.builder_key, None)
    if not sfxl_docs:
        raise HTTPException(
            status_code=404,
            detail=f"No account/division rows for builder_key={body.builder_key}",
        )

    if body.sheet_type == "division":
        if not body.regions:
            raise HTTPException(
                status_code=400,
                detail="Select at least one division for a division sheet.",
            )

    if body.dry_run:
        if body.sheet_type == "corporate":
            field_values = build_field_values_from_mongo(
                prior, sfxl_docs, sheet_type="corporate"
            )
            return {
                "builder_key": body.builder_key,
                "sheet_type": body.sheet_type,
                "regions": None,
                "pages": [1, 2],
                "data_source": data_source(),
                "field_values": field_values,
            }
        return {
            "builder_key": body.builder_key,
            "sheet_type": body.sheet_type,
            "regions": body.regions,
            "pages": [3, 4],
            "data_source": data_source(),
            "field_values": [
                build_field_values_from_mongo(
                    data.get_prior_gold_sheet(
                        body.builder_key, body.year, division_label=label
                    )
                    or prior,
                    sfxl_docs,
                    sheet_type="division",
                    division_label=label,
                )
                for label in (body.regions or [])
            ],
        }

    template = Path(os.environ.get("PDF_TEMPLATE", "/data/template.pdf"))
    if not template.exists():
        raise HTTPException(
            status_code=500,
            detail=f"PDF template not found at {template}",
        )

    out_dir = Path(os.environ.get("OUTPUT_DIR", "/data/outputs"))
    out_dir.mkdir(parents=True, exist_ok=True)
    # Prefer builder_key for filenames — display names can include odd punctuation
    # and Windows locks open PDFs (PermissionError) if Acrobat has them open.
    file_stem = safe_filename(body.builder_key) or safe_filename(
        prior.get("builder_name") or "builder"
    )

    if body.sheet_type == "corporate":
        out_name = f"GS_{file_stem}_{body.year}_corporate.pdf"
        out_path = out_dir / out_name
        try:
            generate_pdf(
                prior=prior,
                sfxl_docs=sfxl_docs,
                template_path=template,
                output_path=out_path,
                sheet_type="corporate",
            )
        except PermissionError as exc:
            raise HTTPException(
                status_code=409,
                detail=(
                    f"Cannot write {out_name}. Close the PDF if it is open in "
                    f"Acrobat/Preview, then try again. ({exc})"
                ),
            ) from exc
        return FileResponse(
            path=out_path,
            media_type="application/pdf",
            filename=out_name,
        )

    try:
        out_path = generate_division_bundle(
            prior=prior,
            sfxl_docs=sfxl_docs,
            division_labels=body.regions or [],
            template_path=template,
            output_dir=out_dir,
            year=body.year,
            prior_for_division=lambda label: data.get_prior_gold_sheet(
                body.builder_key, body.year, division_label=label
            ),
        )
    except PermissionError as exc:
        raise HTTPException(status_code=409, detail=str(exc)) from exc
    media = (
        "application/zip"
        if out_path.suffix.lower() == ".zip"
        else "application/pdf"
    )
    return FileResponse(
        path=out_path,
        media_type=media,
        filename=out_path.name,
    )


frontend_dir = Path(os.environ.get("FRONTEND_DIR", "/app/frontend"))
if frontend_dir.exists():
    app.mount("/", StaticFiles(directory=str(frontend_dir), html=True), name="frontend")
