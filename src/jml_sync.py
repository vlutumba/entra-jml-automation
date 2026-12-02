"""
Joiner-Mover-Leaver automation for Microsoft Entra ID.

The Python counterpart to scripts/Invoke-EntraJml.ps1. Same CSV schema, same
safety rules: dry run first, fail a row not the run, log everything.

Auth uses an app registration with the client credentials flow, so the
credentials sit in environment variables and never in the repo.

Required app permissions (application, admin consented):
    User.ReadWrite.All, Group.ReadWrite.All, Directory.ReadWrite.All
"""

from __future__ import annotations

import argparse
import csv
import logging
import os
import sys
import uuid
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path

import msal
import requests

GRAPH = "https://graph.microsoft.com/v1.0"
TTL_SECONDS = 3600


@dataclass
class Row:
    action: str
    upn: str
    display_name: str = ""
    department: str = ""
    job_title: str = ""
    manager_upn: str = ""
    add_groups: list[str] = field(default_factory=list)
    remove_groups: list[str] = field(default_factory=list)
    usage_location: str = "US"


def setup_logging(log_dir: Path) -> Path:
    log_dir.mkdir(parents=True, exist_ok=True)
    log_file = log_dir / f"jml-{datetime.now():%Y%m%d-%H%M%S}.log"
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[logging.FileHandler(log_file), logging.StreamHandler(sys.stdout)],
    )
    return log_file


class GraphClient:
    """Thin Graph wrapper. Holds resolved group ids so we do not re-query per row."""

    def __init__(self, dry_run: bool) -> None:
        self.dry_run = dry_run
        self._group_cache: dict[str, str] = {}
        self._token: str | None = None
        self._token_time: datetime | None = None

    def _auth(self) -> str:
        if not self.dry_run and self._token is not None and self._token_time:
            age = (datetime.now() - self._token_time).total_seconds()
            if age < TTL_SECONDS - 300:
                return self._token

        app = msal.ConfidentialClientApplication(
            client_id=os.environ["AZURE_CLIENT_ID"],
            client_credential=os.environ["AZURE_CLIENT_SECRET"],
            authority=f"https://login.microsoftonline.com/{os.environ['AZURE_TENANT_ID']}",
        )
        result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
        if "access_token" not in result:
            raise RuntimeError(f"Token request failed: {result.get('error_description')}")

        self._token = result["access_token"]
        self._token_time = datetime.now()
        return self._token

    def request(self, method: str, path: str, **kwargs) -> requests.Response:
        headers = kwargs.pop("headers", {})
        headers["Authorization"] = f"Bearer {self._auth()}"
        url = path if path.startswith("https://") else f"{GRAPH}{path}"
        response = requests.request(method, url, headers=headers, timeout=30, **kwargs)
        return response

    def get(self, path: str, **kwargs) -> dict:
        response = self.request("GET", path, **kwargs)
        if response.status_code == 404:
            return {}
        response.raise_for_status()
        return response.json()

    def user_id(self, upn: str) -> str | None:
        data = self.get(f"/users/{upn}", params={"$select": "id,userPrincipalName"})
        return data.get("id")

    def group_id(self, display_name: str) -> str:
        if display_name in self._group_cache:
            return self._group_cache[display_name]

        safe = display_name.replace("'", "''")
        data = self.get("/groups", params={"$filter": f"displayName eq '{safe}'", "$select": "id,displayName"})
        values = data.get("value", [])
        if not values:
            raise LookupError(f"Group '{display_name}' was not found in the tenant.")
        if len(values) > 1:
            raise LookupError(f"More than one group is named '{display_name}'.")

        self._group_cache[display_name] = values[0]["id"]
        return values[0]["id"]

    def is_member(self, user_id: str, group_id: str) -> bool:
        data = self.get(f"/users/{user_id}/memberOf", params={"$select": "id", "$top": "999"})
        return any(item.get("id") == group_id for item in data.get("value", []))


class JmlRunner:
    def __init__(self, client: GraphClient) -> None:
        self.client = client

    def log_change(self, message: str) -> None:
        if self.client.dry_run:
            logging.info("[DRY RUN] %s", message)
        else:
            logging.info(message)

    def create_user(self, row: Row) -> str | None:
        if self.client.dry_run:
            self.log_change(f"Would create user {row.upn}")
            return None

        temp_password = f"{uuid.uuid4().hex[:16]}!Aa1"
        body = {
            "accountEnabled": True,
            "displayName": row.display_name or row.upn.split("@")[0],
            "mailNickname": row.upn.split("@")[0],
            "userPrincipalName": row.upn,
            "usageLocation": row.usage_location,
            "passwordProfile": {
                "forceChangePasswordNextSignIn": True,
                "password": temp_password,
            },
        }
        if row.department:
            body["department"] = row.department
        if row.job_title:
            body["jobTitle"] = row.job_title

        response = self.client.request("POST", "/users", json=body)
        response.raise_for_status()
        logging.info("Created user %s", row.upn)
        return response.json()["id"]

    def update_attributes(self, user_id: str, row: Row) -> None:
        body = {}
        if row.department:
            body["department"] = row.department
        if row.job_title:
            body["jobTitle"] = row.job_title
        if not body:
            return

        if self.client.dry_run:
            self.log_change(f"Would update {row.upn} attributes: {', '.join(body)}")
            return

        response = self.client.request("PATCH", f"/users/{user_id}", json=body)
        response.raise_for_status()
        logging.info("Updated %s attributes: %s", row.upn, ", ".join(body))

    def set_manager(self, user_id: str, row: Row) -> None:
        if not row.manager_upn:
            return

        manager_id = self.client.user_id(row.manager_upn)
        if not manager_id:
            raise LookupError(f"Manager '{row.manager_upn}' was not found in the tenant.")

        if self.client.dry_run:
            self.log_change(f"Would set manager of {row.upn} to {row.manager_upn}")
            return

        response = self.client.request(
            "PUT",
            f"/users/{user_id}/manager/$ref",
            json={"@odata.id": f"{GRAPH}/users/{manager_id}"},
        )
        response.raise_for_status()
        logging.info("Set manager of %s to %s", row.upn, row.manager_upn)

    def add_to_group(self, user_id: str, row: Row, group_name: str) -> None:
        group_id = self.client.group_id(group_name)

        if self.client.is_member(user_id, group_id):
            logging.info("%s is already a member of %s, skipping", row.upn, group_name)
            return

        if self.client.dry_run:
            self.log_change(f"Would add {row.upn} to {group_name}")
            return

        response = self.client.request(
            "POST",
            f"/groups/{group_id}/members/$ref",
            json={"@odata.id": f"{GRAPH}/directoryObjects/{user_id}"},
        )
        response.raise_for_status()
        logging.info("Added %s to %s", row.upn, group_name)

    def remove_from_group(self, user_id: str, row: Row, group_name: str) -> None:
        group_id = self.client.group_id(group_name)

        if not self.client.is_member(user_id, group_id):
            logging.info("%s is not a member of %s, skipping", row.upn, group_name)
            return

        if self.client.dry_run:
            self.log_change(f"Would remove {row.upn} from {group_name}")
            return

        response = self.client.request("DELETE", f"/groups/{group_id}/members/{user_id}/$ref")
        response.raise_for_status()
        logging.info("Removed %s from %s", row.upn, group_name)

    def disable_user(self, user_id: str, row: Row) -> None:
        if self.client.dry_run:
            self.log_change(f"Would revoke sessions and disable {row.upn}")
            return

        revoke = self.client.request("POST", f"/users/{user_id}/revokeSignInSessions")
        revoke.raise_for_status()

        disable = self.client.request("PATCH", f"/users/{user_id}", json={"accountEnabled": False})
        disable.raise_for_status()
        logging.info("Revoked sessions and disabled %s", row.upn)

    def apply(self, row: Row) -> None:
        action = row.action.lower()
        user_id = self.client.user_id(row.upn)

        if action == "joiner":
            if user_id:
                logging.warning("%s already exists, treating as a mover", row.upn)
            else:
                user_id = self.create_user(row)

            if user_id:
                self.set_manager(user_id, row)
                for group in row.add_groups:
                    self.add_to_group(user_id, row, group)
            else:
                self.log_change(f"Would then assign manager and groups to {row.upn}")

        elif action == "mover":
            if not user_id:
                raise LookupError(f"Cannot move {row.upn}, the user does not exist.")
            self.update_attributes(user_id, row)
            self.set_manager(user_id, row)
            for group in row.remove_groups:
                self.remove_from_group(user_id, row, group)
            for group in row.add_groups:
                self.add_to_group(user_id, row, group)

        elif action == "leaver":
            if not user_id:
                raise LookupError(f"Cannot process leaver {row.upn}, the user does not exist.")
            self.disable_user(user_id, row)
            memberships = self.client.get(
                f"/users/{user_id}/memberOf",
                params={"$select": "id,displayName", "$top": "999"},
            )
            for group in memberships.get("value", []):
                if group.get("displayName"):
                    self.remove_from_group(user_id, row, group["displayName"])

        else:
            raise ValueError(f"Unknown Action '{row.action}'. Expected Joiner, Mover or Leaver.")


def split_list(value: str) -> list[str]:
    return [item.strip() for item in (value or "").split(";") if item.strip()]


def load_rows(csv_path: Path) -> list[Row]:
    rows: list[Row] = []
    with csv_path.open(newline="", encoding="utf-8-sig") as handle:
        for record in csv.DictReader(handle):
            rows.append(
                Row(
                    action=(record.get("Action") or "").strip(),
                    upn=(record.get("UserPrincipalName") or "").strip(),
                    display_name=(record.get("DisplayName") or "").strip(),
                    department=(record.get("Department") or "").strip(),
                    job_title=(record.get("JobTitle") or "").strip(),
                    manager_upn=(record.get("ManagerUpn") or "").strip(),
                    add_groups=split_list(record.get("AddGroups", "")),
                    remove_groups=split_list(record.get("RemoveGroups", "")),
                    usage_location=(record.get("UsageLocation") or "US").strip(),
                )
            )
    return rows


def main() -> int:
    parser = argparse.ArgumentParser(description="Apply Joiner-Mover-Leaver changes to Entra ID.")
    parser.add_argument("--csv", required=True, type=Path, help="Path to the change file")
    parser.add_argument("--dry-run", action="store_true", help="Preview only, write nothing")
    parser.add_argument("--log-dir", type=Path, default=Path("logs"), help="Where the log is written")
    args = parser.parse_args()

    log_file = setup_logging(args.log_dir)
    logging.info("Log file: %s", log_file)

    rows = load_rows(args.csv)
    logging.info("Loaded %d row(s) from %s", len(rows), args.csv)

    if args.dry_run:
        logging.warning("DRY RUN enabled. No changes will be written to Entra ID.")

    runner = JmlRunner(GraphClient(dry_run=args.dry_run))
    failures = 0

    for row in rows:
        logging.info("--- %s: %s", row.action, row.upn)
        try:
            runner.apply(row)
        except Exception as exc:  # noqa: BLE001 - one bad row must not stop the run
            failures += 1
            logging.error("%s: %s", row.upn, exc)

    succeeded = len(rows) - failures
    logging.info("Run complete. %d succeeded, %d failed.", succeeded, failures)
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main())
