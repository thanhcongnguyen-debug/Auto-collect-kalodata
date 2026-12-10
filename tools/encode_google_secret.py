#!/usr/bin/env python3
"""
Convert a downloaded Google Service Account JSON (or OAuth client_secret.json)
into a single-line Base64 file ready to paste into GitHub Secrets.

Usage:
  1) Service Account (recommended):
     python tools/encode_google_secret.py service-account path/to/sa-key.json
     -> Creates out/GOOGLE_SERVICE_ACCOUNT_B64.txt

  2) OAuth Refresh Token fallback (only if NINA Shared Drive blocks external Service Accounts):
     python tools/encode_google_secret.py oauth path/to/client_secret.json
     -> Opens browser login once, creates out/GOOGLE_OAUTH_TOKEN_B64.txt
"""

from __future__ import annotations

import base64
import json
import sys
from pathlib import Path

OUT_DIR = Path(__file__).resolve().parent.parent / "out"
SCOPES = [
    "https://www.googleapis.com/auth/drive",
    "https://www.googleapis.com/auth/spreadsheets",
]


def main() -> int:
    if len(sys.argv) < 3 or sys.argv[1] not in ("service-account", "oauth"):
        print("Usage:")
        print("  python tools/encode_google_secret.py service-account <path_to_sa.json>")
        print("  python tools/encode_google_secret.py oauth <path_to_client_secret.json>")
        return 1

    mode = sys.argv[1]
    src = Path(sys.argv[2])
    if not src.exists():
        print(f"[ERROR] File not found: {src}")
        return 1

    OUT_DIR.mkdir(parents=True, exist_ok=True)

    if mode == "service-account":
        data = json.loads(src.read_text(encoding="utf-8"))
        if data.get("type") != "service_account":
            print("[ERROR] File khong phai Google Service Account JSON (type != 'service_account').")
            return 1
        compact = json.dumps(data, separators=(",", ":"))
        b64 = base64.b64encode(compact.encode("utf-8")).decode("ascii")
        out_file = OUT_DIR / "GOOGLE_SERVICE_ACCOUNT_B64.txt"
        out_file.write_text(b64, encoding="utf-8")
        print(f"[OK] Service Account email: {data.get('client_email')}")
        print("     Nho Share quyen Content Manager / Editor cho email nay vao folder TikTok Shop tren Drive!")
        print(f"[OK] Secret da luu tai: {out_file}")
        print("     Copy toan bo 1 dong va dan vao GitHub Secret: GOOGLE_SERVICE_ACCOUNT_B64")
        return 0

    # OAuth fallback
    from google_auth_oauthlib.flow import InstalledAppFlow

    flow = InstalledAppFlow.from_client_secrets_file(str(src), SCOPES)
    creds = flow.run_local_server(port=0, access_type="offline", prompt="consent")
    token_json = creds.to_json()
    b64 = base64.b64encode(token_json.encode("utf-8")).decode("ascii")
    out_file = OUT_DIR / "GOOGLE_OAUTH_TOKEN_B64.txt"
    out_file.write_text(b64, encoding="utf-8")
    print(f"[OK] OAuth token da luu tai: {out_file}")
    print("     Copy toan bo 1 dong va dan vao GitHub Secret: GOOGLE_OAUTH_TOKEN_B64")
    return 0


if __name__ == "__main__":
    sys.exit(main())
