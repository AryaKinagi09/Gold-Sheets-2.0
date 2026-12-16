"""Salesforce connection + field-map configuration."""

from __future__ import annotations

import json
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Any


def _default_field_map_path() -> Path:
    env = os.environ.get("SF_FIELD_MAP")
    if env:
        return Path(env)
    # Docker image: /app/config/... ; local: backend/config/...
    candidates = [
        Path("/app/config/sf_field_map.json"),
        Path(__file__).resolve().parents[1] / "config" / "sf_field_map.json",
        Path(__file__).resolve().parents[2] / "backend" / "config" / "sf_field_map.json",
    ]
    for path in candidates:
        if path.exists():
            return path
    return candidates[0]


@dataclass(frozen=True)
class SalesforceSettings:
    username: str
    password: str
    security_token: str
    domain: str  # "test" for sandbox, "login" for production
    client_id: str
    client_secret: str
    instance_url: str
    access_token: str
    api_version: str
    field_map_path: Path

    @property
    def uses_password_flow(self) -> bool:
        return bool(self.username and self.password)

    @property
    def uses_client_credentials(self) -> bool:
        return bool(self.client_id and self.client_secret and self.instance_url)

    @property
    def uses_session(self) -> bool:
        return bool(self.access_token and self.instance_url)

    def validate_auth(self) -> None:
        if self.uses_session or self.uses_password_flow or self.uses_client_credentials:
            return
        raise RuntimeError(
            "Salesforce auth is not configured. Set either "
            "SF_ACCESS_TOKEN+SF_INSTANCE_URL, or "
            "SF_USERNAME+SF_PASSWORD(+SF_SECURITY_TOKEN), or "
            "SF_CLIENT_ID+SF_CLIENT_SECRET+SF_INSTANCE_URL."
        )


def load_salesforce_settings() -> SalesforceSettings:
    return SalesforceSettings(
        username=os.environ.get("SF_USERNAME", "").strip(),
        password=os.environ.get("SF_PASSWORD", "").strip(),
        security_token=os.environ.get("SF_SECURITY_TOKEN", "").strip(),
        domain=os.environ.get("SF_DOMAIN", "test").strip() or "test",
        client_id=os.environ.get("SF_CLIENT_ID", "").strip(),
        client_secret=os.environ.get("SF_CLIENT_SECRET", "").strip(),
        instance_url=os.environ.get("SF_INSTANCE_URL", "").strip().rstrip("/"),
        access_token=os.environ.get("SF_ACCESS_TOKEN", "").strip(),
        api_version=os.environ.get("SF_API_VERSION", "59.0").strip() or "59.0",
        field_map_path=_default_field_map_path(),
    )


def load_field_map(path: Path | None = None) -> dict[str, Any]:
    map_path = path or load_salesforce_settings().field_map_path
    if not map_path.exists():
        raise FileNotFoundError(
            f"Salesforce field map not found at {map_path}. "
            "Copy backend/config/sf_field_map.json and set SF_FIELD_MAP if needed."
        )
    with open(map_path, encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, dict):
        raise ValueError("sf_field_map.json must be a JSON object")
    return data
