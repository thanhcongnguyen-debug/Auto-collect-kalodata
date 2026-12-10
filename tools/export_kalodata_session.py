#!/usr/bin/env python3
"""
Export Kalodata authenticated session (cookies + localStorage) from local Chrome
profile into a single-line Base64 string ready to paste into GitHub Secret:
    KALODATA_STORAGE_STATE_B64
"""

from __future__ import annotations

import base64
import json
import sys
from pathlib import Path

from playwright.sync_api import sync_playwright

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

DEFAULT_PROFILE = Path(r"C:\Users\ASUS\.gemini\config\sidecars\kalodata-daily-health-beauty\pw_profile")
OUT_DIR = Path(__file__).resolve().parent.parent / "out"


def main() -> int:
    profile_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_PROFILE
    if not profile_dir.exists():
        print(f"[ERROR] Khong tim thay profile Chrome tai: {profile_dir}")
        print("Hay chay open_kalodata_login.bat, dang nhap Kalodata, roi dong Chrome truoc!")
        return 1

    OUT_DIR.mkdir(parents=True, exist_ok=True)
    state_json_path = OUT_DIR / "kalodata_state.json"
    b64_path = OUT_DIR / "KALODATA_STORAGE_STATE_B64.txt"

    print(f"[1/3] Dang kiem tra phien dang nhap Kalodata tu: {profile_dir}")
    with sync_playwright() as p:
        kwargs = dict(
            user_data_dir=str(profile_dir),
            headless=True,
            viewport={"width": 1440, "height": 900},
            locale="vi-VN",
            timezone_id="Asia/Ho_Chi_Minh",
            args=["--disable-blink-features=AutomationControlled", "--no-first-run"],
        )
        try:
            ctx = p.chromium.launch_persistent_context(channel="chrome", **kwargs)
        except Exception:
            ctx = p.chromium.launch_persistent_context(**kwargs)

        try:
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            page.goto(
                "https://www.kalodata.com/product?language=vi-VN&currency=VND&region=VN",
                wait_until="domcontentloaded",
                timeout=30000,
            )
            page.wait_for_timeout(3000)

            url = page.url.lower()
            body = page.locator("body").inner_text(timeout=5000).lower()
            if "/login" in url or ("đăng nhập" in body and "tải xuống" not in body):
                print("[ERROR] Profile CHUA dang nhap Kalodata (dang bi LOGIN_REQUIRED).")
                print("Hay chay open_kalodata_login.bat -> dang nhap vao han trang du lieu -> DONG CHROME -> chay lai file nay!")
                return 2

            print("[2/3] Phien Kalodata HOP LE! Dang xuat storage_state...")
            state = ctx.storage_state()
        finally:
            ctx.close()

    # Keep only Kalodata-related cookies/origins to keep secret compact & clean
    filtered_cookies = [c for c in state.get("cookies", []) if "kalodata" in c.get("domain", "").lower()]
    filtered_origins = [o for o in state.get("origins", []) if "kalodata" in o.get("origin", "").lower()]
    compact_state = {"cookies": filtered_cookies, "origins": filtered_origins}

    raw_json = json.dumps(compact_state, ensure_ascii=False, separators=(",", ":"))
    state_json_path.write_text(raw_json, encoding="utf-8")
    b64_str = base64.b64encode(raw_json.encode("utf-8")).decode("ascii")
    b64_path.write_text(b64_str, encoding="utf-8")

    print(f"[3/3] THANH CONG! ({len(filtered_cookies)} cookies, {len(filtered_origins)} origins, {len(b64_str)} chars)")
    print(f"      File secret Base64: {b64_path}")
    print("      Hay mo file tren, copy TOAN BO 1 dong va dan vao GitHub Secret: KALODATA_STORAGE_STATE_B64")
    return 0


if __name__ == "__main__":
    sys.exit(main())
