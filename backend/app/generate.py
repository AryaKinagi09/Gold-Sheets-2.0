"""Build Gold Sheet field values from DataAccess docs and fill the PDF."""

from __future__ import annotations

import os
import re
import zipfile
from datetime import date
from pathlib import Path
from typing import Any, Callable, Literal

from fill_gold_sheet import (
    SfxlRow,
    _map_columns,
    build_divisions_from_sfxl,
    fill_pdf,
    format_currency_usd,
    format_integer_commas,
    format_spec_percent,
    is_corporate_account_name,
    normalize_display_casing,
    sfxl_get,
)
from fill_gold_sheet import builder_core_name

SheetType = Literal["corporate", "division"]

CORPORATE_PAGES = [0, 1]
DIVISION_PAGES = [2, 3]


def _mongo_docs_to_sfxl(
    docs: list[dict[str, Any]],
) -> tuple[list[str], list[SfxlRow], dict[str, int]]:
    rows: list[SfxlRow] = []
    headers: list[str] = []
    for doc in docs:
        raw = doc.get("raw") or {}
        if not raw:
            continue
        if not headers:
            headers = list(raw.keys())
        rows.append(SfxlRow(raw=raw))
    colmap = _map_columns(headers) if headers else {}
    return headers, rows, colmap


def _pick_corporate_row(
    rows: list[SfxlRow], headers: list[str], colmap: dict[str, int]
) -> SfxlRow | None:
    for row in rows:
        name = sfxl_get(row, "Account Name", colmap, headers)
        if is_corporate_account_name(name):
            return row
    return rows[0] if rows else None


def _f(fields: dict[str, Any], key: str) -> str:
    val = fields.get(key)
    if val is None:
        return ""
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def _sanitize_email(value: str) -> str:
    """Strip Salesforce sandbox `.invalid` suffix used to disable outbound mail."""
    email = (value or "").strip()
    if email.lower().endswith(".invalid"):
        email = email[: -len(".invalid")]
    return email


def _whole_number(fields: dict[str, Any], key: str) -> str:
    """Format ranks / counts that SF often returns as 22.0."""
    raw = _f(fields, key)
    if not raw:
        return ""
    try:
        num = float(raw.replace(",", "").strip())
    except ValueError:
        return raw
    if num.is_integer():
        return str(int(num))
    return f"{num:g}"


def _pct(fields: dict[str, Any], key: str) -> str:
    raw = _f(fields, key)
    if not raw:
        return ""
    try:
        num = float(raw.replace("%", "").replace(",", "").strip())
    except ValueError:
        return format_spec_percent(raw)
    if num > 1 or num == 0:
        if float(num).is_integer():
            return f"{int(num)}%"
        return f"{num:g}%"
    return format_spec_percent(raw)


def _money(fields: dict[str, Any], key: str) -> str:
    return format_currency_usd(_f(fields, key))


def _int(fields: dict[str, Any], key: str) -> str:
    return format_integer_commas(_f(fields, key))


def _text(fields: dict[str, Any], key: str) -> str:
    return normalize_display_casing(_f(fields, key))


def _national_builder_name(account_name: str) -> str:
    """Strip division suffix for header Builder Name on division sheets."""
    name = (account_name or "").strip()
    if " - " in name:
        left = name.split(" - ", 1)[0].strip()
        core = builder_core_name(left) or left
        return " ".join(part.capitalize() for part in core.split()) if core else left
    core = builder_core_name(name) or name
    return " ".join(part.capitalize() for part in core.split()) if core else name


def build_field_values_from_mongo(
    prior: dict[str, Any],
    sfxl_docs: list[dict[str, Any]],
    *,
    sheet_type: SheetType = "corporate",
    division_label: str | None = None,
) -> dict[str, str]:
    """Map Profile + Account data onto PDF AcroForm logical fields (Liz MVP mapping)."""
    fields = prior.get("fields") or {}
    account_name = (
        fields.get("Account Name")
        or prior.get("builder_name")
        or ""
    )

    headers, rows, colmap = _mongo_docs_to_sfxl(sfxl_docs)
    corp = _pick_corporate_row(rows, headers, colmap)

    def sf(logical: str) -> str:
        if not corp:
            return ""
        return sfxl_get(corp, logical, colmap, headers)

    strategies: list[str] = []
    strategy_labels: list[str] = []
    for i in range(1, 6):
        strategies.append(_text(fields, f"Growth Strategy {i} Description"))
        strategy_labels.append(_f(fields, f"Growth Strategy {i}"))
    if not any(strategies):
        legacy = fields.get("Builder Strategy") or []
        if isinstance(legacy, str):
            legacy = [legacy]
        legacy = [normalize_display_casing(s) for s in legacy[:5]]
        while len(legacy) < 5:
            legacy.append("")
        strategies = legacy

    div_buckets, total_d, _ = build_divisions_from_sfxl(
        rows, headers, colmap, account_name, max_buckets=4
    )

    if sheet_type == "division":
        builder_header = _national_builder_name(str(account_name))
        division_header = division_label or ""
        if not division_header and " - " in str(account_name):
            division_header = str(account_name).split(" - ", 1)[1].strip()
    else:
        builder_header = str(account_name)
        division_header = ""

    headquarters = _f(fields, "Headquarters") or sf("Physical State/Province") or ""
    # Profile Website__c, then Account.Website (relationship), then SFXL Account row
    website = (
        _f(fields, "Website")
        or _f(fields, "Account Website")
        or sf("Website")
        or ""
    )
    market_facing = _f(fields, "Market Facing Position") or sf("Type") or ""
    nam_name = _f(fields, "National Account Manager")
    # Guard against raw Salesforce Ids landing in the NAM text field
    if re.fullmatch(r"[a-zA-Z0-9]{15}|[a-zA-Z0-9]{18}", nam_name or ""):
        nam_name = ""
    nam_email = _sanitize_email(_f(fields, "NAM Email"))
    bdm_email = _sanitize_email(_f(fields, "Builder Development Manager Email"))
    partner_email = _sanitize_email(_f(fields, "HHT Business Partner Email"))

    # Division snapshot column is labeled "Annual Closings" on the PDF but the
    # AcroForm name is "AC Divisions". Fill closings from SF (blank if none) —
    # never the division name (that already lives in Builder Division).
    if sheet_type == "division":
        ac_divisions = _int(fields, "Annual Closings")
        regions_value = ""
    else:
        ac_divisions = _f(fields, "Operating Divisions")
        regions_value = _f(fields, "Operating Divisions")

    values: dict[str, str] = {
        "Builder_Name": builder_header,
        "Builder Name": builder_header,  # division-page AcroForm name
        "Builder_Division": division_header,
        "Headquarters": headquarters,
        "Website_URL": website,
        "Market_Facing_Position": market_facing,
        "Date": date.today().strftime("%m/%d/%Y"),
        "NAM_Name": nam_name,
        "NAM Name": nam_name,
        "NAM_Email": nam_email,
        "NAM Email": nam_email,
        "Account_SF": str(account_name),
        "Builder_Rank": _whole_number(fields, "Builder Rank"),
        "Annual_Closings": _int(fields, "Annual Closings"),
        "National_ASP": _money(fields, "National Average Selling Price"),
        "Spec_Percent": format_spec_percent(_f(fields, "Spec Home %")),
        "Rebate_Structure": _text(fields, "Rebate Structure"),
        "Model_Home_Design_Center_Program": _text(fields, "Design Center Program"),
        "Pricing_Actions": _text(fields, "2026 Pricing Action Status"),
        "National_Pricing": _text(fields, "National Pricing"),
        "Special_Terms": _text(fields, "Special Terms"),
        "Ownership_Structure": _f(fields, "Ownership Structure"),
        "Strategic_Tier": _f(fields, "Strategic Tier"),
        "Supplier_Status": _f(fields, "Supplier Status"),
        "Annual_HHT_Units": _int(fields, "Annual HHT Units"),
        "HHT_Revenue": _money(fields, "HHT Revenue"),
        "Regions": regions_value,
        "IR": _pct(fields, "IR"),
        "ASP_1": _money(fields, "Average Sales Price"),
        "Average_Sq_Footage": _int(fields, "Average Sq Footage"),
        "Average_Square_Footage1": _int(fields, "Average Sq Footage"),
        "Total_Communities": _int(fields, "Total Communities"),
        "Total_Communities1": _int(fields, "Total Communities"),
        "AC_Divisions": ac_divisions,
        "Talking_Points_Architecture": _text(fields, "Architecture and Design"),
        "Talking_Points_Builder_Executive": _text(fields, "Builder Executive"),
        "Talking_Points_Operations": _text(fields, "Operations and Purchasing"),
        "Talking_Points_Sales": _text(fields, "Sales and Marketing"),
        "BDM_Name": _f(fields, "Builder Development Manager"),
        "BDM_Email": bdm_email,
        "Business_Partner_Name": _f(fields, "HHT Business Partner"),
        "Business_Partner_Email": partner_email,
    }

    for i in range(1, 6):
        text = strategies[i - 1] if i - 1 < len(strategies) else ""
        label = strategy_labels[i - 1] if i - 1 < len(strategy_labels) else ""
        values[f"GrowthStrat{i}_Text"] = text
        values[f"Growth_Strat_{i}"] = label or (f"Growth Strat {i}" if text else "")

    values["Divisions_1"] = div_buckets[0]
    values["Divisions_2"] = div_buckets[1]
    values["Divisions_3"] = div_buckets[2]
    values["Divisions_4"] = div_buckets[3]
    values["Total_D"] = total_d

    # Corporate page 2 — Target consumer groups by home series
    for i in range(1, 5):
        values[f"Home_Series{i}"] = _f(fields, f"Home Series {i}")
        values[f"Home_Type{i}"] = _f(fields, f"Home Type {i}")
        values[f"Percent_of_Home_Sales{i}"] = _pct(
            fields, f"Percent of Home Sales {i}"
        )
        values[f"FP_{i}"] = _f(fields, f"Current FP Offering {i}")
        values[f"Recco_{i}"] = _f(fields, f"Recommended FP Offering {i}")
        values[f"Target_Audience_ProfileRow{i}"] = _text(
            fields, f"Target Audience Profile {i}"
        )
        values[f"Builders_Product_PositioningRow{i}"] = _text(
            fields, f"Builder Product Positioning {i}"
        )

    # Corporate Top Fireplaces Used table
    for i in range(1, 11):
        values[f"Product_SKURow{i}"] = _f(fields, f"Product SKU {i}")
        values[f"Product_SeriesRow{i}"] = _f(fields, f"Product Series {i}")
        values[f"Percent_of_MixRow{i}"] = _pct(fields, f"Percent of Mix {i}")

    # Division Home Series Portfolio (Product Type rows = Home Series)
    for i in range(1, 5):
        values[f"Product_TypeRow{i}"] = _f(fields, f"Home Series {i}")
        values[f"Estimate_Percentage_Type{i}"] = _pct(
            fields, f"Percent of Home Sales {i}"
        )

    # HHT Fireplaces - Current Use (fireplace models + % units sold)
    for i in range(1, 7):
        values[f"Fireplace_Model_{i}"] = _f(fields, f"Fireplace Model {i}")
        values[f"Percent_of_Units_Sold_{i}"] = _pct(
            fields, f"Percent of Units Sold {i}"
        )
        values[f"Known_Communities_{i}"] = _f(fields, f"Known Communities {i}")
        values[f"StandardRow{i}"] = _f(fields, f"Standard or Option {i}")

    for i in range(1, 6):
        values[f"Local_Action_PlanRow{i}"] = _f(fields, f"Local Action Plan {i}")
        values[f"Completed_YNRow{i}"] = _f(fields, f"Completed {i}")
        values[f"ToolsRow{i}"] = _f(fields, f"Tools {i}")
        values[f"Builder{i}"] = _f(fields, f"Builder Competitor {i}")
        values[f"Threat_Level_Builder{i}"] = _f(
            fields, f"Builder Competitor {i} Threat Level"
        )

    return {k: v for k, v in values.items() if v is not None}


def safe_filename(name: str) -> str:
    cleaned = re.sub(r"[^\w\-]+", "_", name.strip())
    return cleaned.strip("_") or "gold_sheet"


def _try_stamp_logo(
    prior: dict[str, Any],
    output_path: Path,
    *,
    sheet_type: SheetType = "corporate",
) -> None:
    """Download SF logo ContentDocument and stamp into PDF image widgets."""
    if os.environ.get("DATA_SOURCE", "mongo").strip().lower() != "salesforce":
        return
    fields = prior.get("fields") or {}
    # Liz MVP: corp uses Logo__c; division prefers Corporate_Logo__c.
    # Salesforce often stores an empty shepherd <img> stub in the unused
    # field — that string is truthy but has no ContentDocument Id, so we
    # must parse before falling back (not plain `or`).
    if sheet_type == "division":
        logo_keys = ("Corporate Logo", "Logo")
    else:
        logo_keys = ("Logo", "Corporate Logo")
    try:
        from app.pdf_images import content_document_id_from_logo_html, stamp_png_into_pdf
        from app.salesforce_client import SalesforceClient
        from app.sf_config import load_salesforce_settings

        doc_id = None
        for key in logo_keys:
            doc_id = content_document_id_from_logo_html(_f(fields, key))
            if doc_id:
                break
        if not doc_id:
            return
        client = SalesforceClient(load_salesforce_settings())
        raw = client.download_content_document(doc_id)
        if not raw:
            return
        stamp_png_into_pdf(output_path, raw, page_indices=None)
    except Exception:
        # Logo is best-effort; never fail the whole generate
        return


def generate_pdf(
    *,
    prior: dict[str, Any],
    sfxl_docs: list[dict[str, Any]],
    template_path: Path,
    output_path: Path,
    sheet_type: SheetType = "corporate",
    division_label: str | None = None,
) -> dict[str, str]:
    values = build_field_values_from_mongo(
        prior,
        sfxl_docs,
        sheet_type=sheet_type,
        division_label=division_label,
    )
    pages = CORPORATE_PAGES if sheet_type == "corporate" else DIVISION_PAGES
    fill_pdf(template_path, values, output_path, page_indices=pages)
    _try_stamp_logo(prior, output_path, sheet_type=sheet_type)
    return values


def generate_division_bundle(
    *,
    prior: dict[str, Any],
    sfxl_docs: list[dict[str, Any]],
    division_labels: list[str],
    template_path: Path,
    output_dir: Path,
    year: int,
    prior_for_division: Callable[[str], dict[str, Any] | None] | None = None,
) -> Path:
    builder = prior.get("builder_key") or prior.get("builder_name") or "builder"
    base = safe_filename(str(builder))
    pdf_paths: list[Path] = []

    for label in division_labels:
        out_name = f"GS_{base}_{safe_filename(label)}_{year}_division.pdf"
        out_path = output_dir / out_name
        div_prior = prior
        if prior_for_division is not None:
            div_prior = prior_for_division(label) or prior
        try:
            generate_pdf(
                prior=div_prior,
                sfxl_docs=sfxl_docs,
                template_path=template_path,
                output_path=out_path,
                sheet_type="division",
                division_label=label,
            )
        except PermissionError as exc:
            raise PermissionError(
                f"Cannot write {out_name}. Close it if open in Acrobat, then retry."
            ) from exc
        pdf_paths.append(out_path)

    if len(pdf_paths) == 1:
        return pdf_paths[0]

    zip_path = output_dir / f"GS_{base}_{year}_divisions.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for path in pdf_paths:
            zf.write(path, arcname=path.name)
    return zip_path
