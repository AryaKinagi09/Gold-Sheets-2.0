"""Thin Salesforce REST client (password, session, or client-credentials)."""

from __future__ import annotations

import logging
from typing import Any
from urllib.parse import quote

import requests

from app.sf_config import SalesforceSettings

logger = logging.getLogger(__name__)


class SalesforceClient:
    def __init__(self, settings: SalesforceSettings):
        settings.validate_auth()
        self.settings = settings
        self.session = requests.Session()
        self.instance_url = ""
        self.access_token = ""
        self.api_version = settings.api_version
        self._authenticate()

    def _authenticate(self) -> None:
        if self.settings.uses_session:
            self.instance_url = self.settings.instance_url
            self.access_token = self.settings.access_token
            self._apply_auth_headers()
            return

        if self.settings.uses_client_credentials:
            self._auth_client_credentials()
            return

        self._auth_password()

    def _apply_auth_headers(self) -> None:
        self.session.headers.update(
            {
                "Authorization": f"Bearer {self.access_token}",
                "Content-Type": "application/json",
                "Accept": "application/json",
            }
        )

    def _auth_password(self) -> None:
        # Sandbox uses test.salesforce.com; production uses login.salesforce.com
        host = (
            "test.salesforce.com"
            if self.settings.domain.lower() in {"test", "sandbox"}
            else "login.salesforce.com"
        )
        token_url = f"https://{host}/services/oauth2/token"
        password = self.settings.password + self.settings.security_token
        payload = {
            "grant_type": "password",
            "username": self.settings.username,
            "password": password,
            "client_id": self.settings.client_id or "3MVG9placeholder",
            "client_secret": self.settings.client_secret or "placeholder",
        }
        # Prefer Connected App credentials when provided; otherwise fall back to
        # SOAP username-password via simple login endpoint pattern used by tools.
        if self.settings.client_id and self.settings.client_secret:
            resp = self.session.post(token_url, data=payload, timeout=30)
            if resp.status_code >= 400:
                raise RuntimeError(
                    f"Salesforce password OAuth failed ({resp.status_code}): {resp.text}"
                )
            data = resp.json()
            self.access_token = data["access_token"]
            self.instance_url = str(data["instance_url"]).rstrip("/")
            self._apply_auth_headers()
            return

        # Username + password + token without Connected App: SOAP login.
        self._auth_soap_password(host)

    def _auth_soap_password(self, host: str) -> None:
        password = self.settings.password + self.settings.security_token
        envelope = f"""<?xml version="1.0" encoding="utf-8" ?>
<env:Envelope xmlns:xsd="http://www.w3.org/2001/XMLSchema"
    xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
    xmlns:env="http://schemas.xmlsoap.org/soap/envelope/">
  <env:Body>
    <n1:login xmlns:n1="urn:partner.soap.sforce.com">
      <n1:username>{_xml_escape(self.settings.username)}</n1:username>
      <n1:password>{_xml_escape(password)}</n1:password>
    </n1:login>
  </env:Body>
</env:Envelope>"""
        url = f"https://{host}/services/Soap/u/{self.api_version}"
        resp = self.session.post(
            url,
            data=envelope.encode("utf-8"),
            headers={"Content-Type": "text/xml", "SOAPAction": "login"},
            timeout=30,
        )
        if resp.status_code >= 400:
            raise RuntimeError(
                f"Salesforce SOAP login failed ({resp.status_code}): {resp.text[:500]}"
            )
        text = resp.text
        session_id = _xml_tag(text, "sessionId")
        server_url = _xml_tag(text, "serverUrl")
        if not session_id or not server_url:
            raise RuntimeError(
                "Salesforce SOAP login did not return sessionId/serverUrl. "
                f"Body: {text[:500]}"
            )
        # serverUrl like https://xxx.my.salesforce.com/services/Soap/u/...
        self.instance_url = server_url.split("/services/")[0].rstrip("/")
        self.access_token = session_id
        self._apply_auth_headers()

    def _auth_client_credentials(self) -> None:
        token_url = f"{self.settings.instance_url}/services/oauth2/token"
        resp = self.session.post(
            token_url,
            data={
                "grant_type": "client_credentials",
                "client_id": self.settings.client_id,
                "client_secret": self.settings.client_secret,
            },
            timeout=30,
        )
        if resp.status_code >= 400:
            raise RuntimeError(
                f"Salesforce client_credentials failed ({resp.status_code}): {resp.text}"
            )
        data = resp.json()
        self.access_token = data["access_token"]
        self.instance_url = str(
            data.get("instance_url") or self.settings.instance_url
        ).rstrip("/")
        self._apply_auth_headers()

    def query(self, soql: str) -> list[dict[str, Any]]:
        records: list[dict[str, Any]] = []
        path = f"/services/data/v{self.api_version}/query"
        url = f"{self.instance_url}{path}?q={quote(soql)}"
        while url:
            resp = self.session.get(url, timeout=60)
            if resp.status_code >= 400:
                raise RuntimeError(
                    f"Salesforce SOQL failed ({resp.status_code}): {resp.text[:800]}"
                )
            payload = resp.json()
            records.extend(payload.get("records") or [])
            next_url = payload.get("nextRecordsUrl")
            url = f"{self.instance_url}{next_url}" if next_url else ""
        return records

    def ping(self) -> dict[str, Any]:
        url = f"{self.instance_url}/services/data/v{self.api_version}/limits"
        resp = self.session.get(url, timeout=20)
        ok = resp.status_code < 400
        return {
            "ok": ok,
            "status_code": resp.status_code,
            "instance_url": self.instance_url,
            "api_version": self.api_version,
        }

    def download_content_document(self, content_document_id: str) -> bytes | None:
        """Download latest ContentVersion binary for a ContentDocument Id."""
        doc_id = (content_document_id or "").strip()
        if not doc_id or len(doc_id) < 15:
            return None
        soql = (
            "SELECT Id, VersionData, Title, FileExtension "
            "FROM ContentVersion "
            f"WHERE ContentDocumentId = '{doc_id.replace(chr(39), chr(92)+chr(39))}' "
            "AND IsLatest = true "
            "LIMIT 1"
        )
        rows = self.query(soql)
        if not rows:
            return None
        version_id = rows[0].get("Id")
        if not version_id:
            return None
        url = (
            f"{self.instance_url}/services/data/v{self.api_version}/sobjects/"
            f"ContentVersion/{version_id}/VersionData"
        )
        resp = self.session.get(url, timeout=60)
        if resp.status_code >= 400:
            # Fallback: shepherd servlet (works for some orgs/sessions)
            shepherd = (
                f"{self.instance_url}/sfc/servlet.shepherd/document/download/{doc_id}"
            )
            resp = self.session.get(shepherd, timeout=60, allow_redirects=True)
            if resp.status_code >= 400:
                return None
        data = resp.content or b""
        return data if data else None


def _xml_escape(value: str) -> str:
    return (
        value.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def _xml_tag(xml: str, tag: str) -> str:
    open_tag = f"<{tag}>"
    close_tag = f"</{tag}>"
    start = xml.find(open_tag)
    if start < 0:
        # namespaced tags: <sessionId xmlns=...> or prefix:sessionId
        import re

        match = re.search(rf"<(?:\w+:)?{tag}[^>]*>(.*?)</(?:\w+:)?{tag}>", xml, re.DOTALL)
        return match.group(1).strip() if match else ""
    start += len(open_tag)
    end = xml.find(close_tag, start)
    if end < 0:
        return ""
    return xml[start:end].strip()
