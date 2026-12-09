"""Download the one Excel file assigned to the dashboard's Drive reader."""

import json
import os
import re
import sys
from pathlib import Path

from google.auth.transport.requests import AuthorizedSession
from google.oauth2.service_account import Credentials


file_id = os.environ["DRIVE_FILE_ID"]
if not re.fullmatch(r"[A-Za-z0-9_-]+", file_id):
    raise ValueError("Set DRIVE_FILE_ID to the workbook ID, not its full URL.")

credentials = Credentials.from_service_account_info(
    json.loads(os.environ["DRIVE_READER_CREDENTIALS"]),
    scopes=["https://www.googleapis.com/auth/drive.readonly"],
)
with AuthorizedSession(credentials) as session:
    response = session.get(
        f"https://www.googleapis.com/drive/v3/files/{file_id}",
        params={"alt": "media"},
        timeout=60,
    )
    if not response.ok:
        try:
            error = response.json().get("error", {})
        except ValueError:
            error = {}
        reason = next(
            (detail.get("reason") for detail in error.get("details", []) if detail.get("reason")),
            None,
        )
        if not reason:
            reason = next(
                (detail.get("reason") for detail in error.get("errors", []) if detail.get("reason")),
                error.get("status", "unknown"),
            )
        raise SystemExit(f"Google Drive download failed (HTTP {response.status_code}, {reason}).")
    if not response.content.startswith(b"PK\x03\x04"):
        raise ValueError("Drive did not return an Excel workbook.")
    Path(sys.argv[1]).write_bytes(response.content)

    if not response.content.startswith(b"PK\x03\x04"):
        raise ValueError("Drive did not return an Excel workbook.")
    Path(sys.argv[1]).write_bytes(response.content)
