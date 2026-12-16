"""Salesforce-backed DataAccess implementation.

Maps Gold Sheet Profile + Account records into the same shapes Mongo uses,
so generate.py / routes stay unchanged.
"""

from __future__ import annotations

import logging
import re
from typing import Any

from fill_gold_sheet import (
    builder_core_name,
    is_corporate_account_name,
    strip_builder_from_account_name,
)

from app.data_access import _display_builder_name, _is_hq_or_corporate_label
from app.salesforce_client import SalesforceClient
from app.sf_config import load_field_map, load_salesforce_settings

logger = logging.getLogger(__name__)


def _builder_key_from_name(account_name: str) -> str:
    if " - " in account_name:
        left = account_name.split(" - ", 1)[0].strip()
        core = builder_core_name(left) or left
    else:
        core = builder_core_name(account_name) or account_name
    return core.lower().replace(" ", "_")


def _sf_value(rec: dict[str, Any], path: str | None) -> Any:
    """Read a field or relationship path like National_Builder_Account__r.Name."""
    if not path:
        return None
    parts = str(path).split(".")
    cur: Any = rec
    for part in parts:
        if cur is None:
            return None
        if isinstance(cur, dict):
            cur = cur.get(part)
        else:
            return None
    return cur


def _soql_in(ids: list[str]) -> str:
    return "(" + ", ".join("'" + i.replace("'", "\\'") + "'" for i in ids) + ")"


def _region_label_from_account(account_name: str, corporate: bool) -> str | None:
    if corporate:
        return None
    parent = (
        account_name.split(" - ", 1)[0].strip()
        if " - " in account_name
        else builder_core_name(account_name) or account_name
    )
    label = strip_builder_from_account_name(account_name, parent)
    if not label and " - " in account_name:
        label = account_name.split(" - ", 1)[1].strip()
    return label or None


class SalesforceDataAccess:
    def __init__(self, client: SalesforceClient | None = None):
        self.settings = load_salesforce_settings()
        self.field_map = load_field_map(self.settings.field_map_path)
        self.client = client or SalesforceClient(self.settings)
        self._profile_cache: list[dict[str, Any]] | None = None
        # builder_key -> account docs (only accounts needed for profile builders)
        self._accounts_by_builder: dict[str, list[dict[str, Any]]] | None = None

    def _profile_cfg(self) -> dict[str, Any]:
        return self.field_map.get("profile") or {}

    def _account_cfg(self) -> dict[str, Any]:
        return self.field_map.get("account") or {}

    def _profile_object(self) -> str:
        return str(self.field_map.get("profile_object") or "Gold_Sheet_Profile__c")

    def _account_object(self) -> str:
        return str(self.field_map.get("account_object") or "Account")

    def _account_select_fields(self) -> list[str]:
        cfg = self._account_cfg()
        fields = [
            cfg.get("id_field") or "Id",
            cfg.get("name_field") or "Name",
            cfg.get("website_field") or "Website",
            cfg.get("type_field") or "Type",
            cfg.get("physical_state_field") or "BillingState",
            cfg.get("parent_id_field") or "ParentId",
        ]
        key_field = cfg.get("builder_key_field")
        if key_field:
            fields.append(str(key_field))
        seen: set[str] = set()
        out: list[str] = []
        for f in fields:
            if f and f not in seen:
                seen.add(f)
                out.append(f)
        return out

    def _normalize_account(
        self, rec: dict[str, Any], builder_key_hint: str | None = None
    ) -> dict[str, Any]:
        cfg = self._account_cfg()
        name = str(rec.get(cfg.get("name_field") or "Name") or "").strip()
        key_field = cfg.get("builder_key_field")
        builder_key = ""
        if key_field and rec.get(key_field):
            builder_key = str(rec.get(key_field)).strip().lower().replace(" ", "_")
        if not builder_key:
            builder_key = builder_key_hint or _builder_key_from_name(name)
        corporate = is_corporate_account_name(name) and " - " not in name
        if is_corporate_account_name(name) and not re.search(r"\s-\s", name):
            corporate = True
        region_label = _region_label_from_account(name, corporate)
        website = str(rec.get(cfg.get("website_field") or "Website") or "")
        acct_type = str(rec.get(cfg.get("type_field") or "Type") or "")
        state = str(rec.get(cfg.get("physical_state_field") or "BillingState") or "")
        raw = {
            "Account Name": name,
            "Website": website,
            "Type": acct_type,
            "Physical State/Province": state,
        }
        return {
            "builder_key": builder_key,
            "account_name": name,
            "is_corporate": corporate,
            "region_label": region_label,
            "website": website,
            "type": acct_type,
            "physical_state": state,
            "raw": raw,
            "source": "salesforce_account",
            "salesforce_id": rec.get(cfg.get("id_field") or "Id"),
            "parent_id": rec.get(cfg.get("parent_id_field") or "ParentId"),
        }

    def _load_profiles(self) -> list[dict[str, Any]]:
        if self._profile_cache is not None:
            return self._profile_cache
        cfg = self._profile_cfg()
        field_map: dict[str, str] = dict(cfg.get("fields") or {})
        strategy_fields = list(cfg.get("strategy_fields") or [])
        strategy_label_fields = list(cfg.get("strategy_label_fields") or [])
        select = [
            cfg.get("id_field") or "Id",
            cfg.get("name_field") or "Name",
        ]
        for optional in (
            cfg.get("builder_key_field"),
            cfg.get("year_field"),
            cfg.get("account_lookup_field"),
            cfg.get("account_name_relationship"),
            cfg.get("division_label_field"),
            cfg.get("sheet_type_field"),
        ):
            if optional:
                select.append(str(optional))
        select.extend(field_map.values())
        select.extend(strategy_fields)
        select.extend(strategy_label_fields)
        seen: set[str] = set()
        select_fields = []
        for f in select:
            if f and f not in seen:
                seen.add(f)
                select_fields.append(f)
        soql = f"SELECT {', '.join(select_fields)} FROM {self._profile_object()}"
        try:
            raw = self.client.query(soql)
        except Exception as exc:
            logger.error("Gold Sheet Profile query failed: %s", exc)
            raise RuntimeError(
                "Could not query Gold Sheet Profile from Salesforce. "
                "Confirm SF_FIELD_MAP object/field API names match the QA sandbox. "
                f"Detail: {exc}"
            ) from exc
        self._profile_cache = [self._normalize_profile(rec) for rec in raw]
        return self._profile_cache

    def _normalize_profile(self, rec: dict[str, Any]) -> dict[str, Any]:
        cfg = self._profile_cfg()
        field_map: dict[str, str] = dict(cfg.get("fields") or {})
        strategy_fields = list(cfg.get("strategy_fields") or [])
        key_field = cfg.get("builder_key_field")
        year_field = cfg.get("year_field")
        name_field = cfg.get("name_field") or "Name"
        account_lookup = cfg.get("account_lookup_field")
        account_name_path = (
            field_map.get("Account Name")
            or cfg.get("account_name_relationship")
        )

        builder_key = ""
        if key_field:
            builder_key = str(_sf_value(rec, str(key_field)) or "").strip().lower().replace(
                " ", "_"
            )
        builder_name = str(
            _sf_value(rec, account_name_path)
            or _sf_value(rec, name_field)
            or builder_key
            or ""
        ).strip()
        if not builder_key and builder_name:
            builder_key = _builder_key_from_name(builder_name)

        year = 2026
        if year_field:
            year_raw = _sf_value(rec, str(year_field))
            try:
                year = (
                    int(year_raw)
                    if year_raw is not None and str(year_raw).strip()
                    else 2026
                )
            except (TypeError, ValueError):
                year = 2026

        fields: dict[str, Any] = {}
        for logical, api in field_map.items():
            val = _sf_value(rec, api)
            fields[logical] = "" if val is None else str(val)

        if not fields.get("Account Name") and builder_name:
            fields["Account Name"] = builder_name

        # Lookup fields: prefer related Name; if only the Id came back as text,
        # clear the Id noise from the display logical.
        for name_key, id_key in (
            ("Builder Development Manager", "Builder Development Manager Id"),
            ("HHT Business Partner", "HHT Business Partner Id"),
        ):
            name_val = (fields.get(name_key) or "").strip()
            id_val = (fields.get(id_key) or "").strip()
            if not name_val and id_val and not re.fullmatch(r"[a-zA-Z0-9]{15,18}", id_val):
                # Text field (not a lookup) — Id slot actually holds the name
                fields[name_key] = id_val
            fields.pop(id_key, None)

        strategies = []
        for api in strategy_fields:
            val = _sf_value(rec, api)
            if val is not None and str(val).strip():
                strategies.append(str(val).strip())
        fields["Builder Strategy"] = strategies

        national_account_id = None
        if account_lookup:
            national_account_id = _sf_value(rec, str(account_lookup))
            if isinstance(national_account_id, dict):
                national_account_id = national_account_id.get("Id")

        return {
            "builder_key": builder_key,
            "builder_name": builder_name,
            "year": year,
            "fields": fields,
            "source": "salesforce_gold_sheet_profile",
            "salesforce_id": rec.get(cfg.get("id_field") or "Id"),
            "national_account_id": national_account_id,
            "division_label": _sf_value(rec, cfg.get("division_label_field")) or None,
            "sheet_type": _sf_value(rec, cfg.get("sheet_type_field")) or None,
        }

    def _profiles_by_builder(self) -> dict[str, dict[str, Any]]:
        """One profile per builder_key; prefer corporate-looking names, then higher year."""
        out: dict[str, dict[str, Any]] = {}
        for doc in self._load_profiles():
            key = doc.get("builder_key")
            if not key:
                continue
            existing = out.get(key)
            if not existing:
                out[key] = doc
                continue
            existing_name = str(existing.get("builder_name") or "")
            new_name = str(doc.get("builder_name") or "")
            existing_corp = is_corporate_account_name(existing_name)
            new_corp = is_corporate_account_name(new_name)
            if new_corp and not existing_corp:
                out[key] = doc
            elif new_corp == existing_corp and int(doc.get("year") or 0) >= int(
                existing.get("year") or 0
            ):
                # Prefer shorter / HQ-ish names when both corporate
                if " - " not in new_name and " - " in existing_name:
                    out[key] = doc
                elif int(doc.get("year") or 0) > int(existing.get("year") or 0):
                    out[key] = doc
        return out

    def _ensure_accounts_for_profiles(self) -> dict[str, list[dict[str, Any]]]:
        """Load only Accounts tied to Gold Sheet Profile builders (not the whole org)."""
        if self._accounts_by_builder is not None:
            return self._accounts_by_builder

        profiles = self._profiles_by_builder()
        by_builder: dict[str, list[dict[str, Any]]] = {key: [] for key in profiles}
        if not profiles:
            self._accounts_by_builder = by_builder
            return by_builder

        parent_ids = [
            str(p["national_account_id"])
            for p in profiles.values()
            if p.get("national_account_id")
        ]
        parent_ids = list(dict.fromkeys(parent_ids))
        id_to_builder = {
            str(p["national_account_id"]): key
            for key, p in profiles.items()
            if p.get("national_account_id")
        }

        select_fields = self._account_select_fields()
        raw: list[dict[str, Any]] = []
        if parent_ids:
            # Parent (national) + children (divisions)
            soql = (
                f"SELECT {', '.join(select_fields)} FROM {self._account_object()} "
                f"WHERE Id IN {_soql_in(parent_ids)} "
                f"OR ParentId IN {_soql_in(parent_ids)}"
            )
            try:
                raw = self.client.query(soql)
            except Exception as exc:
                logger.warning(
                    "Scoped Account query failed (%s); falling back to name match",
                    exc,
                )
                raw = []

        if not raw:
            # Fallback: name prefix match for each builder (still far smaller than all Accounts)
            name_field = self._account_cfg().get("name_field") or "Name"
            for key, prior in profiles.items():
                display = str(prior.get("builder_name") or key.replace("_", " ")).strip()
                core = builder_core_name(display) or display
                # Strip trailing division words for LIKE
                if " - " in core:
                    core = core.split(" - ", 1)[0].strip()
                core = re.sub(
                    r"\b(corporate|corp|headquarters|hq)\b",
                    "",
                    core,
                    flags=re.IGNORECASE,
                ).strip()
                if not core:
                    continue
                like = core.replace("'", "\\'") + "%"
                soql = (
                    f"SELECT {', '.join(select_fields)} FROM {self._account_object()} "
                    f"WHERE {name_field} LIKE '{like}' "
                    f"ORDER BY {name_field}"
                )
                try:
                    for rec in self.client.query(soql):
                        raw.append(rec)
                except Exception as exc:
                    logger.warning("Account name query failed for %s: %s", key, exc)

        for rec in raw:
            cfg = self._account_cfg()
            acct_id = str(rec.get(cfg.get("id_field") or "Id") or "")
            parent_id = str(rec.get(cfg.get("parent_id_field") or "ParentId") or "")
            builder_key = id_to_builder.get(acct_id) or id_to_builder.get(parent_id)
            if not builder_key:
                name = str(rec.get(cfg.get("name_field") or "Name") or "")
                builder_key = _builder_key_from_name(name)
            if builder_key not in by_builder:
                # Ignore accounts that don't map to a Profile builder
                continue
            by_builder[builder_key].append(
                self._normalize_account(rec, builder_key_hint=builder_key)
            )

        self._accounts_by_builder = by_builder
        return by_builder

    def _accounts_for(self, builder_key: str) -> list[dict[str, Any]]:
        return self._ensure_accounts_for_profiles().get(builder_key, [])

    # -------------------------------------------------------------- DataAccess
    def list_builders(self) -> list[dict[str, Any]]:
        """Only builders that have a Gold Sheet Profile in Salesforce."""
        profiles = self._profiles_by_builder()
        accounts_by_builder = self._ensure_accounts_for_profiles()

        builders = []
        for key in sorted(profiles.keys()):
            prior = profiles[key]
            docs = accounts_by_builder.get(key, [])
            region_count = 0
            has_corporate = False
            for doc in docs:
                account_name = str(doc.get("account_name") or "").strip()
                label = str(doc.get("region_label") or "").strip()
                if doc.get("is_corporate") and account_name:
                    has_corporate = True
                elif label and not _is_hq_or_corporate_label(label):
                    region_count += 1
            raw_name = prior.get("builder_name") or key.replace("_", " ")
            builders.append(
                {
                    "builder_key": key,
                    "builder_name": _display_builder_name(str(raw_name), key),
                    "region_count": region_count,
                    "has_corporate": has_corporate,
                    "has_prior_gold_sheet": True,
                }
            )
        return builders

    def list_divisions(self) -> list[dict[str, Any]]:
        builders = {b["builder_key"]: b for b in self.list_builders()}
        profiles = self._profiles_by_builder()
        divisions = []
        for key, docs in self._ensure_accounts_for_profiles().items():
            if key not in profiles:
                continue
            for row in docs:
                account_name = str(row.get("account_name") or "").strip()
                label = str(row.get("region_label") or "").strip()
                if not label or _is_hq_or_corporate_label(label):
                    continue
                if is_corporate_account_name(account_name) and " - " not in account_name:
                    continue
                builder = builders.get(key) or {}
                prior = profiles.get(key) or {}
                builder_name = _display_builder_name(
                    str(
                        prior.get("builder_name")
                        or builder.get("builder_name")
                        or account_name
                        or key.replace("_", " ")
                    ),
                    key,
                )
                divisions.append(
                    {
                        "builder_key": key,
                        "builder_name": builder_name,
                        "region_label": label,
                        "account_name": account_name,
                        "physical_state": row.get("physical_state") or "",
                        "display_name": f"{builder_name} - {label}",
                        "has_prior_gold_sheet": True,
                    }
                )
        divisions.sort(key=lambda d: (d["builder_key"], d["region_label"]))
        return divisions

    def list_regions(self, builder_key: str) -> list[dict[str, Any]]:
        cleaned = []
        for row in self._accounts_for(builder_key):
            account_name = str(row.get("account_name") or "").strip()
            label = str(row.get("region_label") or "").strip()
            if not label or _is_hq_or_corporate_label(label):
                continue
            if is_corporate_account_name(account_name) and " - " not in account_name:
                continue
            cleaned.append(
                {
                    "region_label": label,
                    "account_name": account_name,
                    "physical_state": row.get("physical_state") or "",
                }
            )
        cleaned.sort(key=lambda d: d["region_label"])
        return cleaned

    def get_prior_gold_sheet(
        self,
        builder_key: str,
        year: int = 2026,
        division_label: str | None = None,
    ) -> dict[str, Any] | None:
        matches = [
            doc
            for doc in self._load_profiles()
            if doc.get("builder_key") == builder_key
        ]
        if not matches:
            return None

        if division_label:
            needle = division_label.strip().lower()
            div_hits = [
                doc
                for doc in matches
                if needle
                and needle in str(doc.get("builder_name") or "").lower()
            ]
            if div_hits:
                matches = div_hits
            else:
                # No Profile for this division — use corporate/national, not
                # another division's Profile (e.g. Austin must not get Dallas).
                corp_hits = [
                    doc
                    for doc in matches
                    if is_corporate_account_name(str(doc.get("builder_name") or ""))
                    and " - " not in str(doc.get("builder_name") or "")
                ]
                if corp_hits:
                    matches = corp_hits

        def score(doc: dict[str, Any]) -> tuple[int, int, int]:
            name = str(doc.get("builder_name") or "")
            corp = 1 if is_corporate_account_name(name) and " - " not in name else 0
            return (corp, int(doc.get("year") or 0), -len(name))

        exact = [doc for doc in matches if int(doc.get("year") or 0) == int(year)]
        pool = exact or matches
        chosen = max(pool, key=score)
        return {
            "builder_key": chosen["builder_key"],
            "builder_name": chosen["builder_name"],
            "year": chosen["year"],
            "fields": chosen.get("fields") or {},
            "source": chosen.get("source"),
            "salesforce_id": chosen.get("salesforce_id"),
        }

    def get_sfxl_accounts(
        self,
        builder_key: str,
        region_labels: list[str] | None = None,
    ) -> list[dict[str, Any]]:
        docs = self._accounts_for(builder_key)
        if region_labels is None:
            return docs
        wanted = set(region_labels)
        return [
            doc
            for doc in docs
            if doc.get("is_corporate") or doc.get("region_label") in wanted
        ]
