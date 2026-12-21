#!/usr/bin/env python3
"""
Optional Google Drive sync helper for GitHub Actions (Python stdlib only).
Uses OAuth2 refresh token if configured via environment variables:
  - GDRIVE_CLIENT_ID
  - GDRIVE_CLIENT_SECRET
  - GDRIVE_REFRESH_TOKEN
If those secrets are not configured, exits 0 cleanly (non-blocking).
"""

from __future__ import annotations

import argparse
import json
import mimetypes
import os
import sys
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path

ROOT_DIR = Path(__file__).resolve().parent.parent

# Existing Google Drive file IDs in lokagh1688@gmail.com -> Antigravity/stock pro/data
KNOWN_UPDATE_TARGETS: dict[str, str] = {
    "data/ccl_dashboard_data.json": "1GftHUQ3pHFgVws_7c0rpFSivkJmqQg2-",
    "data/ccl_dashboard_data.js": "1TA72arV2UKMKf0Bmjla8jcA5e5RNscsx",
    "data/ccl_screener_latest.csv": "1P-2VzbojZQwc318xECEOK9ZYfw-qhrEw",
    "data/strong_sectors_latest.csv": "1WpJLchGwZehAISkV_0IgzgwwNeEP5kkT",
    "data/warrants_data.json": "1q5Ol9pZkiAJuXYUO56KVIlXEQJlqEp4D",
    "data/warrants_data.js": "168wgQqJGsyNa2ZJ_jj4HthK7LqPIVBn_",
    "data/warrants_top10_latest.csv": "1a53kGTxpZs5rBTO6cIlJ_KDPlvclYqTm",
    "data/whales_data.json": "1Cf9osUHMFfXxs2WOGnwA57g3igHQq3UQ",
    "data/whales_data.js": "1OfZhmHL1ZAcrv8tyO6GstYyLLoz5pCJW",
    "data/whales_top10_latest.csv": "1DFvcfMZa-Qj9w4PumlttdSnFXqXWbbq7",
}

DATA_FOLDER_ID = "1f6ZJpjOfluPx_pv6ZvQP_PFeKCCm4XSP"
REPORTS_FOLDER_ID = "1BJfE_2nr6B-IaD-73o0r-0MLgV1Pzukv"


def get_access_token() -> str | None:
    cid = os.environ.get("GDRIVE_CLIENT_ID", "").strip()
    csec = os.environ.get("GDRIVE_CLIENT_SECRET", "").strip()
    rtok = os.environ.get("GDRIVE_REFRESH_TOKEN", "").strip()
    if not (cid and csec and rtok):
        return None
    data = urllib.parse.urlencode(
        {
            "client_id": cid,
            "client_secret": csec,
            "refresh_token": rtok,
            "grant_type": "refresh_token",
        }
    ).encode("utf-8")
    req = urllib.request.Request("https://oauth2.googleapis.com/token", data=data, method="POST")
    with urllib.request.urlopen(req, timeout=30) as resp:
        return json.loads(resp.read().decode("utf-8"))["access_token"]


def find_file_in_folder(token: str, folder_id: str, name: str) -> str | None:
    q = f"'{folder_id}' in parents and name = '{name}' and trashed = false"
    url = "https://www.googleapis.com/drive/v3/files?" + urllib.parse.urlencode({"q": q, "fields": "files(id,name)"})
    req = urllib.request.Request(url, headers={"Authorization": f"Bearer {token}"})
    with urllib.request.urlopen(req, timeout=30) as resp:
        files = json.loads(resp.read().decode("utf-8")).get("files") or []
    return files[0]["id"] if files else None


def update_file(token: str, file_id: str, path: Path) -> None:
    mime = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
    url = f"https://www.googleapis.com/upload/drive/v3/files/{file_id}?uploadType=media"
    req = urllib.request.Request(
        url,
        data=path.read_bytes(),
        headers={"Authorization": f"Bearer {token}", "Content-Type": mime},
        method="PATCH",
    )
    with urllib.request.urlopen(req, timeout=60) as resp:
        resp.read()
    print(f"[OK] Updated Google Drive file {path.name} ({file_id})")


def upload_file(token: str, folder_id: str, path: Path) -> None:
    mime = mimetypes.guess_type(path.name)[0] or "application/octet-stream"
    boundary = "----StockProBoundary7MA4YWxkTrZu0gW"
    meta = json.dumps({"name": path.name, "parents": [folder_id]}).encode("utf-8")
    content = path.read_bytes()
    body = (
        f"--{boundary}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n".encode("utf-8")
        + meta
        + f"\r\n--{boundary}\r\nContent-Type: {mime}\r\n\r\n".encode("utf-8")
        + content
        + f"\r\n--{boundary}--\r\n".encode("utf-8")
    )
    url = "https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart"
    req = urllib.request.Request(
        url,
        data=body,
        headers={
            "Authorization": f"Bearer {token}",
            "Content-Type": f"multipart/related; boundary={boundary}",
        },
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=60) as resp:
        res = json.loads(resp.read().decode("utf-8"))
    print(f"[OK] Uploaded Google Drive file {path.name} ({res.get('id')})")


def main() -> int:
    parser = argparse.ArgumentParser(description="Sync StockPro outputs to Google Drive (optional)")
    parser.add_argument("files", nargs="+", help="Relative paths under repo root to sync")
    parser.add_argument("--folder", choices=["data", "reports"], default="data")
    args = parser.parse_args()

    token = get_access_token()
    if not token:
        print("[INFO] Google Drive OAuth secrets not configured — skipping Drive sync.")
        return 0

    folder_id = DATA_FOLDER_ID if args.folder == "data" else REPORTS_FOLDER_ID
    for rel in args.files:
        norm = rel.replace("\\", "/")
        p = ROOT_DIR / norm
        if not p.exists():
            print(f"[WARN] Missing file, skipping: {norm}")
            continue
        file_id = KNOWN_UPDATE_TARGETS.get(norm) or find_file_in_folder(token, folder_id, p.name)
        if file_id:
            update_file(token, file_id, p)
        else:
            upload_file(token, folder_id, p)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
