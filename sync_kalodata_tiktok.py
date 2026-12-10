#!/usr/bin/env python3
"""
Standalone Kalodata TikTok Shop VN Daily Sync -> Google Sheets (NINA Group)

Runs cleanly on:
  - GitHub Actions (ubuntu-latest, headless Chromium + KALODATA_STORAGE_STATE_B64)
  - Vietnam VPS / Office PC (persistent Chrome profile via --profile-dir)

Produces 1 formatted Google Sheet per completed day (T-1 / "Hôm qua") inside
NINA Group's TikTok Shop Google Drive folder, matching the exact 8-tab layout of
`Kalodata_TikTok_Health_Beauty_VN_2026-12-08`:
  Daily_Overview, Products_1D, Shops_1D, Creators_1D, Videos_1D,
  Livestreams_1D, Brands_7D, Categories_7D.
"""

from __future__ import annotations

import argparse
import base64
import datetime as dt
import json
import os
import re
import sys
import tempfile
import time
import warnings
from pathlib import Path
from typing import Any

import openpyxl

warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

VN_TZ = dt.timezone(dt.timedelta(hours=7))

DEFAULT_DRIVE_FOLDER_ID = "1_dN1cXhArnbiCtnp-gfTNJYIWJmAmYnd"
DEFAULT_FILE_PREFIX = "Kalodata_TikTok_Health_Beauty_VN_"

CAT_BEAUTY_ID = "601450"
CAT_HEALTH_ID = "700645"
CAT_BEAUTY_NAME = "Chăm sóc sắc đẹp & Chăm sóc cá nhân"
CAT_HEALTH_NAME = "Sức khỏe"

USER_AGENT_CHROME = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
)

DAILY_TAB_SPECS = [
    {
        "tab": "Products_1D",
        "key": "product",
        "route": "/product",
        "pattern": "Kalodata_Product_*.xlsx",
        "window": "1D",
        "has_modal": True,
        "note": "Top {n} sản phẩm doanh thu cao nhất ngành Health & Beauty",
        "num_cols": [(4, 6), (8, 10), (11, 12), (13, 17)],
    },
    {
        "tab": "Shops_1D",
        "key": "shop",
        "route": "/shop",
        "pattern": "Kalodata_Shop_*.xlsx",
        "window": "1D",
        "has_modal": True,
        "note": "Top {n} cửa hàng doanh thu cao nhất ngành Health & Beauty",
        "num_cols": [(3, 12)],
    },
    {
        "tab": "Creators_1D",
        "key": "creator",
        "route": "/creator",
        "pattern": "Kalodata_Creator_*.xlsx",
        "window": "1D",
        "has_modal": True,
        "note": "Top {n} nhà sáng tạo / KOC doanh thu cao nhất",
        "num_cols": [(3, 7), (8, 15)],
    },
    {
        "tab": "Videos_1D",
        "key": "video",
        "route": "/video",
        "pattern": "Kalodata_Video_*.xlsx",
        "window": "1D",
        "has_modal": False,
        "note": "Top {n} video bán hàng (kèm chỉ số GPM, CPA, Ads, ROAS)",
        "num_cols": [(5, 7), (9, 12), (13, 14)],
    },
    {
        "tab": "Livestreams_1D",
        "key": "livestream",
        "route": "/livestream",
        "pattern": "Kalodata_Live_*.xlsx",
        "window": "1D",
        "has_modal": False,
        "note": "Top {n} phiên livestream bán hàng",
        "num_cols": [(5, 10)],
    },
]

WEEKLY_TAB_SPECS = [
    {
        "tab": "Brands_7D",
        "key": "brand",
        "route": "/brand",
        "pattern": "Kalodata_Brand_*.xlsx",
        "window": "7D",
        "has_modal": True,
        "note": "Kalodata mục Thương hiệu chỉ hỗ trợ tối thiểu 7 ngày",
        "num_cols": [(3, 4), (6, 8), (11, 14)],
    },
    {
        "tab": "Categories_7D",
        "key": "category",
        "route": "/category",
        "pattern": "Kalodata_Category_*.xlsx",
        "window": "7D",
        "has_modal": True,
        "note": "Kalodata danh sách ngành hàng L1/L2/L3 hỗ trợ tối thiểu 7 ngày",
        "num_cols": [(2, 3), (4, 6), (10, 16)],
    },
]


def now_vn() -> dt.datetime:
    return dt.datetime.now(VN_TZ)


def env_bool(name: str, default: bool) -> bool:
    raw = os.getenv(name)
    if raw is None or raw.strip() == "":
        return default
    return raw.strip().lower() in ("1", "true", "yes", "y", "on")


def decode_json_secret(b64_env: str, raw_env: str) -> dict[str, Any] | None:
    b64_val = (os.getenv(b64_env) or "").strip()
    if b64_val:
        raw_bytes = base64.b64decode(b64_val)
        return json.loads(raw_bytes.decode("utf-8"))
    raw_val = (os.getenv(raw_env) or "").strip()
    if raw_val:
        return json.loads(raw_val)
    return None


# ---------------------------------------------------------------------------
# Number & Vietnamese KPI parsers
# ---------------------------------------------------------------------------

def parse_vn_number(text: str) -> float | None:
    if not text:
        return None
    s = text.strip().replace("\xa0", " ")
    m = re.search(r"[-+]?\d[\d.,]*", s)
    if not m:
        return None
    num_str = m.group(0)
    if "," in num_str and "." in num_str:
        if num_str.rfind(",") > num_str.rfind("."):
            num_str = num_str.replace(".", "").replace(",", ".")
        else:
            num_str = num_str.replace(",", "")
    elif "," in num_str:
        parts = num_str.split(",")
        if len(parts) == 2 and len(parts[1]) != 3:
            num_str = num_str.replace(",", ".")
        else:
            num_str = num_str.replace(",", "")
    elif "." in num_str:
        parts = num_str.split(".")
        if len(parts) >= 2 and all(len(p) == 3 for p in parts[1:]):
            num_str = num_str.replace(".", "")
    try:
        return float(num_str)
    except ValueError:
        return None


def to_billion(text: str) -> float:
    val = parse_vn_number(text)
    if val is None:
        return 0.0
    low = text.lower()
    if "tỉ" in low or "tỷ" in low or re.search(r"\d\s*b\b", low) or low.endswith("b"):
        return round(val, 2)
    if "triệu" in low or "tr" in low or re.search(r"\d\s*m\b", low) or low.endswith("m"):
        return round(val / 1000.0, 2)
    if "nghìn" in low or "ngàn" in low or re.search(r"\d\s*k\b", low) or low.endswith("k"):
        return round(val / 1_000_000.0, 4)
    if val > 1e6:
        return round(val / 1e9, 2)
    return round(val, 2)


def to_million(text: str) -> float:
    val = parse_vn_number(text)
    if val is None:
        return 0.0
    low = text.lower()
    if "tỉ" in low or "tỷ" in low or re.search(r"\d\s*b\b", low) or low.endswith("b"):
        return round(val * 1000.0, 2)
    if "triệu" in low or "tr" in low or re.search(r"\d\s*m\b", low) or low.endswith("m"):
        return round(val, 2)
    if "nghìn" in low or "ngàn" in low or re.search(r"\d\s*k\b", low) or low.endswith("k"):
        return round(val / 1000.0, 2)
    if val > 1e4:
        return round(val / 1e6, 2)
    return round(val, 2)


def to_int_count(text: str) -> int:
    val = parse_vn_number(text)
    if val is None:
        return 0
    low = text.lower()
    if "k" in low or "nghìn" in low:
        return int(round(val * 1000))
    if "m" in low or "triệu" in low or "tr" in low:
        return int(round(val * 1_000_000))
    return int(round(val))


def to_pct_str(text: str) -> str:
    m = re.search(r"[-+]?\d[\d.,]*\s*%", text or "")
    if not m:
        return "0.00%"
    val = parse_vn_number(m.group(0))
    if val is None:
        return "0.00%"
    return f"{val:.2f}%"


def parse_category_detail_text(core_text: str, channel_text: str, content_text: str) -> dict[str, Any]:
    def grab_after(text: str, label_pattern: str) -> str:
        m = re.search(label_pattern + r"[\s:\n]+([^\n]+)", text, re.I)
        return m.group(1).strip() if m else ""

    def grab_pair(text: str, label_pattern: str) -> tuple[float, str]:
        m = re.search(label_pattern + r"([\s\S]{0,180})", text, re.I)
        if not m:
            return 0.0, "0.00%"
        chunk = m.group(1)
        pct_m = re.search(r"(\d[\d.,]*\s*%)", chunk)
        val_m = re.search(
            r"(₫\s*\d[\d.,]*\s*(?:tỉ|tỷ|triệu|tr|nghìn|k|m|b)?|"
            r"\d[\d.,]*\s*(?:tỉ|tỷ|triệu|tr|nghìn|k|m|b)?\s*₫)",
            chunk,
            re.I,
        )
        bil = to_billion(val_m.group(1)) if val_m else 0.0
        pct = to_pct_str(pct_m.group(1)) if pct_m else "0.00%"
        return bil, pct

    rev_raw = grab_after(core_text, r"Doanh thu(?:\s+ngành hàng)?")
    mkt_raw = grab_after(core_text, r"Thị phần(?:\s+toàn sàn|\s+ngành hàng)?")
    shops_raw = grab_after(core_text, r"Số cửa hàng(?:\s+hoạt động|\s+có doanh thu)?")
    avg_raw = grab_after(core_text, r"Doanh thu\s*(?:TB|trung bình)\s*/?\s*(?:cửa hàng|shop)")
    top3_raw = grab_after(core_text, r"(?:Tỷ lệ|Thị phần)\s*Top\s*3")
    top10_raw = grab_after(core_text, r"(?:Tỷ lệ|Thị phần)\s*Top\s*10")

    self_b, self_p = grab_pair(channel_text, r"Tài khoản tự vận hành")
    aff_b, aff_p = grab_pair(channel_text, r"Affiliate|Tiếp thị liên kết")
    shop_b, shop_p = grab_pair(channel_text, r"(?:Cửa hàng|Mua sắm tại cửa hàng|Shop)")

    live_b, live_p = grab_pair(content_text, r"LIVE|Livestream")
    vid_b, vid_p = grab_pair(content_text, r"Video")
    card_b, card_p = grab_pair(content_text, r"Thẻ sản phẩm|Sản phẩm|Product Card")

    return {
        "revenueBillion": to_billion(rev_raw),
        "marketShare": to_pct_str(mkt_raw),
        "activeShops": to_int_count(shops_raw),
        "avgRevenuePerShopMillion": to_million(avg_raw),
        "top3Share": to_pct_str(top3_raw),
        "top10Share": to_pct_str(top10_raw),
        "selfOperatedBillion": self_b,
        "selfOperatedPct": self_p,
        "affiliateBillion": aff_b,
        "affiliatePct": aff_p,
        "shopBillion": shop_b,
        "shopPct": shop_p,
        "liveBillion": live_b,
        "livePct": live_p,
        "videoBillion": vid_b,
        "videoPct": vid_p,
        "productCardBillion": card_b,
        "productCardPct": card_p,
    }


# ---------------------------------------------------------------------------
# Playwright Kalodata TikTok Shop VN extractor
# ---------------------------------------------------------------------------

def detect_auth_or_captcha(page) -> str:
    """Return 'OK', 'LOGIN_REQUIRED', 'DEVICE_CONFLICT', or 'CAPTCHA_BLOCKED'."""
    url = page.url.lower()
    if "/login" in url or "/signin" in url or "/register" in url:
        return "LOGIN_REQUIRED"
    try:
        body = page.locator("body").inner_text(timeout=5000)
    except Exception:
        body = ""
    low = body.lower()

    captcha_signals = [
        "verify you are human",
        "cloudflare",
        "turnstile",
        "recaptcha",
        "hcaptcha",
        "slide to verify",
        "kéo thanh trượt",
        "xác minh bảo mật",
        "security verification",
    ]
    if any(s in low for s in captcha_signals):
        return "CAPTCHA_BLOCKED"

    if "logged in on a new device" in low or "đăng nhập trên thiết bị" in low:
        return "DEVICE_CONFLICT"

    login_btn_visible = False
    for sel in [
        'button:has-text("Đăng nhập")',
        'a:has-text("Đăng nhập")',
        'button:has-text("Log in")',
        'button:has-text("Sign in")',
    ]:
        try:
            if page.locator(sel).first.is_visible(timeout=800):
                login_btn_visible = True
                break
        except Exception:
            pass

    if login_btn_visible and ("tải xuống" not in low and "export" not in low):
        return "LOGIN_REQUIRED"
    if "đăng nhập để xem" in low or "log in to view" in low:
        return "LOGIN_REQUIRED"

    return "OK"


def wait_table_ready(page, timeout_ms: int = 25000):
    row = page.locator("tbody tr.ant-table-row").first
    reload_btn = page.get_by_text("Tải lại", exact=True).first
    try:
        row.or_(reload_btn).wait_for(state="visible", timeout=timeout_ms)
    except Exception:
        pass
    for _ in range(3):
        try:
            if reload_btn.is_visible(timeout=600):
                print("[TIKTOK] Transient table error detected, clicking 'Tải lại'...", flush=True)
                reload_btn.click()
                page.wait_for_timeout(1500)
                row.wait_for(state="visible", timeout=20000)
        except Exception:
            break


def select_tiktok_date_and_categories(
    page,
    window: str = "1D",
    select_categories: bool = True,
) -> str:
    """Select 'Hôm qua' (1D) or '7 ngày trước' (7D) + multi-select Beauty & Health L1 categories."""
    page.keyboard.press("Escape")
    page.wait_for_timeout(300)

    data_date = (now_vn() - dt.timedelta(days=1)).strftime("%Y-%m-%d")

    # 1. Select time window
    target_regex = re.compile(r"Hôm qua", re.I) if window == "1D" else re.compile(r"7 ngày trước|7 ngày gần nhất|7 ngày", re.I)
    for loc in [
        page.get_by_text("Thời gian", exact=True).first,
        page.locator('[class*="date"], button').filter(
            has_text=re.compile(r"Thời gian|7 ngày|30 ngày|Hôm qua", re.I)
        ).first,
    ]:
        try:
            if loc.is_visible(timeout=2500):
                loc.click()
                page.wait_for_timeout(450)
                opt = page.get_by_text(target_regex).last
                if opt.is_visible(timeout=3000):
                    o_txt = opt.inner_text()
                    if window == "1D":
                        dm = re.search(r"(\d{2})/(\d{2})", o_txt)
                        if dm:
                            dd, mm = int(dm.group(1)), int(dm.group(2))
                            yy = now_vn().year - (1 if mm == 12 and now_vn().month == 1 else 0)
                            data_date = f"{yy:04d}-{mm:02d}-{dd:02d}"
                    opt.click()
                    page.wait_for_timeout(500)
                    break
        except Exception:
            continue

    # 2. Multi-select Health & Beauty L1 categories
    if select_categories:
        try:
            body_head = page.locator("body").inner_text(timeout=3000)[:1400]
        except Exception:
            body_head = ""
        already_both = (
            CAT_BEAUTY_NAME in body_head
            and CAT_HEALTH_NAME in body_head
            and ("Ngành hàng:" in body_head or "Danh mục:" in body_head)
        )
        if not already_both:
            opened_cat = False
            for loc in [
                page.get_by_text("Ngành hàng", exact=True).first,
                page.get_by_text("Danh mục", exact=True).first,
                page.locator('[class*="cascader"], [class*="category"]').first,
            ]:
                try:
                    if loc.is_visible(timeout=2500):
                        loc.click()
                        page.wait_for_timeout(500)
                        if page.locator(".ant-cascader-menu").first.is_visible(timeout=3000):
                            opened_cat = True
                            break
                except Exception:
                    continue

            if opened_cat:
                for cat_name in [CAT_BEAUTY_NAME, CAT_HEALTH_NAME]:
                    try:
                        item = page.locator(".ant-cascader-menu-item").filter(has_text=cat_name).first
                        item.scroll_into_view_if_needed(timeout=4000)
                        cb = item.locator(".ant-cascader-checkbox").first
                        cls = cb.get_attribute("class") or ""
                        if "checked" not in cls:
                            cb.click()
                            page.wait_for_timeout(250)
                    except Exception as e:
                        print(f"[WARN] Could not check category '{cat_name}': {e}", file=sys.stderr)

                for btn_txt in ["Áp dụng", "Xác nhận", "OK"]:
                    try:
                        b = page.locator(
                            ".ant-popover:visible, .ant-tooltip:visible, .ant-cascader-dropdown:visible"
                        ).get_by_role("button", name=btn_txt).last
                        if b.is_visible(timeout=1200):
                            b.click()
                            page.wait_for_timeout(300)
                            break
                    except Exception:
                        pass

    # 3. Click 'Nộp' (Submit filter) if visible
    for sub_txt in ["Nộp", "Áp dụng", "Tìm kiếm"]:
        try:
            sb = page.get_by_role("button", name=sub_txt, exact=True).first
            if sb.is_visible(timeout=1500):
                sb.click()
                page.wait_for_timeout(1500)
                break
        except Exception:
            pass

    wait_table_ready(page, timeout_ms=25000)
    page.wait_for_timeout(800)
    return data_date


def export_tiktok_excel(
    page,
    route: str,
    downloads_dir: Path,
    limit_range: int | None,
) -> tuple[Path, str | None]:
    """Click Tải xuống -> Excel and save downloaded .xlsx."""
    from playwright.sync_api import TimeoutError as PWTimeoutError

    page.keyboard.press("Escape")
    page.wait_for_timeout(300)

    dl_btn = page.get_by_role("button", name=re.compile(r"Tải xuống|Export", re.I)).first
    dl_btn.scroll_into_view_if_needed(timeout=5000)
    dl_btn.click()
    page.wait_for_timeout(500)

    excel_opt = page.get_by_text("Excel", exact=True).last
    excel_opt.wait_for(state="visible", timeout=6000)

    remaining_quota = None

    if limit_range is not None:
        excel_opt.click()
        dialog = page.locator('[role="dialog"], .ant-modal-content').first
        try:
            dialog.wait_for(state="visible", timeout=6000)
            modal_text = dialog.inner_text()
            qm = re.search(r"còn\s+xuất\s+được\s+([\d.,]+)", modal_text, re.I) or re.search(
                r"remaining[^\d]*([\d.,]+)", modal_text, re.I
            )
            if qm:
                remaining_quota = re.sub(r"[^\d]", "", qm.group(1))

            inputs = dialog.locator("input")
            if inputs.count() >= 2:
                inputs.nth(0).fill("1")
                inputs.nth(1).fill(str(limit_range))
                page.wait_for_timeout(200)

            confirm_btn = dialog.get_by_role(
                "button", name=re.compile(r"Tải xuống|Xuất|Xác nhận|Export|Confirm|OK", re.I)
            ).last
            with page.expect_download(timeout=60000) as dl_info:
                confirm_btn.click()
            dl = dl_info.value
            target = downloads_dir / dl.suggested_filename
            dl.save_as(str(target))
            try:
                dialog.wait_for(state="hidden", timeout=4000)
            except Exception:
                page.keyboard.press("Escape")
            return target, remaining_quota
        except PWTimeoutError as exc:
            raise RuntimeError(f"Export modal/download timed out on {route}") from exc
    else:
        with page.expect_download(timeout=75000) as dl_info:
            excel_opt.click()
            try:
                dlg = page.locator('[role="dialog"], .ant-modal-content').first
                if dlg.is_visible(timeout=2500):
                    mt = dlg.inner_text()
                    qm = re.search(r"còn\s+xuất\s+được\s+([\d.,]+)", mt, re.I)
                    if qm:
                        remaining_quota = re.sub(r"[^\d]", "", qm.group(1))
                    cbtn = dlg.get_by_role(
                        "button", name=re.compile(r"Tải xuống|Xuất|Xác nhận|Export|Confirm|OK", re.I)
                    ).last
                    cbtn.click()
            except Exception:
                pass
        dl = dl_info.value
        target = downloads_dir / dl.suggested_filename
        dl.save_as(str(target))
        return target, remaining_quota


def pull_tiktok_category_detail(page, cat_id: str, debug_dir: Path) -> tuple[dict[str, Any], str | None]:
    url = f"https://www.kalodata.com/category/detail?id={cat_id}&language=vi-VN&currency=VND&region=VN"
    page.goto(url, wait_until="domcontentloaded", timeout=35000)
    page.wait_for_timeout(2500)

    data_date = None
    for sel in [
        page.get_by_role("button", name=re.compile(r"7 ngày|30 ngày|Hôm qua|ngày trước", re.I)).first,
        page.locator("button, .ant-select, [class*='date']").filter(
            has_text=re.compile(r"7 ngày|30 ngày|ngày trước", re.I)
        ).first,
    ]:
        try:
            if sel.is_visible(timeout=2500):
                sel.click()
                page.wait_for_timeout(500)
                y_opt = page.get_by_text(re.compile(r"Hôm qua")).last
                if y_opt.is_visible(timeout=3000):
                    yt = y_opt.inner_text()
                    dm = re.search(r"(\d{2})/(\d{2})", yt)
                    if dm:
                        dd, mm = int(dm.group(1)), int(dm.group(2))
                        yy = now_vn().year - (1 if mm == 12 and now_vn().month == 1 else 0)
                        data_date = f"{yy:04d}-{mm:02d}-{dd:02d}"
                    y_opt.click()
                    page.wait_for_timeout(2200)
                    break
        except Exception:
            continue

    body_channel = page.locator("body").inner_text(timeout=8000)
    if not data_date:
        dm_iso = re.search(r"(20\d{2}-\d{2}-\d{2})", body_channel[:1000])
        if dm_iso:
            data_date = dm_iso.group(1)

    body_content = body_channel
    try:
        ctab = page.get_by_text("Theo nội dung", exact=True).first
        if ctab.is_visible(timeout=3000):
            ctab.scroll_into_view_if_needed()
            ctab.click()
            page.wait_for_timeout(1300)
            body_content = page.locator("body").inner_text(timeout=8000)
    except Exception:
        pass

    (debug_dir / f"tiktok_cat_{cat_id}_channel.txt").write_text(body_channel[:6000], encoding="utf-8")
    (debug_dir / f"tiktok_cat_{cat_id}_content.txt").write_text(body_content[:6000], encoding="utf-8")

    def slice_section(txt: str, start_kw: str, end_kw: str, fallback_len: int = 2000) -> str:
        s = txt.find(start_kw)
        if s < 0:
            return txt[:fallback_len]
        e = txt.find(end_kw, s + len(start_kw))
        return txt[s:e] if e > s else txt[s : s + fallback_len]

    core_sec = slice_section(body_channel, "Chỉ số cốt lõi", "Tổng quan", 1800)
    ch_sec = slice_section(body_channel, "Tổng quan", "BXH sản phẩm", 1600)
    co_sec = slice_section(body_content, "Tổng quan", "BXH sản phẩm", 1600)

    return parse_category_detail_text(core_sec, ch_sec, co_sec), data_date


def run_kalodata_extraction(
    out_dir: Path,
    export_limit: int,
    include_7d: bool,
    storage_state: dict[str, Any] | None,
    profile_dir: Path | None,
    headed: bool = False,
) -> dict[str, Any]:
    from playwright.sync_api import sync_playwright

    downloads_dir = out_dir / "downloads"
    debug_dir = out_dir / "debug"
    downloads_dir.mkdir(parents=True, exist_ok=True)
    debug_dir.mkdir(parents=True, exist_ok=True)

    tab_specs = list(DAILY_TAB_SPECS) + (list(WEEKLY_TAB_SPECS) if include_7d else [])

    with sync_playwright() as p:
        launch_args = [
            "--disable-blink-features=AutomationControlled",
            "--no-first-run",
            "--no-default-browser-check",
        ]
        browser = None
        if profile_dir is not None:
            profile_dir.mkdir(parents=True, exist_ok=True)
            ctx_kwargs: dict[str, Any] = dict(
                user_data_dir=str(profile_dir),
                headless=(not headed),
                viewport={"width": 1440, "height": 900},
                locale="vi-VN",
                timezone_id="Asia/Ho_Chi_Minh",
                accept_downloads=True,
                downloads_path=str(downloads_dir),
                user_agent=USER_AGENT_CHROME,
                args=launch_args,
            )
            try:
                ctx = p.chromium.launch_persistent_context(channel="chrome", **ctx_kwargs)
            except Exception:
                ctx = p.chromium.launch_persistent_context(**ctx_kwargs)
        else:
            if not storage_state:
                return {
                    "status": "MISSING_AUTH_SECRET",
                    "error": "Neither KALODATA_STORAGE_STATE_B64 nor --profile-dir was provided.",
                }
            browser = p.chromium.launch(headless=(not headed), args=launch_args)
            ctx = browser.new_context(
                storage_state=storage_state,
                viewport={"width": 1440, "height": 900},
                locale="vi-VN",
                timezone_id="Asia/Ho_Chi_Minh",
                accept_downloads=True,
                user_agent=USER_AGENT_CHROME,
            )

        try:
            page = ctx.pages[0] if ctx.pages else ctx.new_page()
            page.set_viewport_size({"width": 1440, "height": 900})

            # 1. Auth check
            print("[KALODATA] Checking authenticated session on /product...", flush=True)
            page.goto(
                "https://www.kalodata.com/product?language=vi-VN&currency=VND&region=VN",
                wait_until="domcontentloaded",
                timeout=35000,
            )
            page.wait_for_timeout(3000)
            auth = detect_auth_or_captcha(page)
            if auth != "OK":
                page.screenshot(path=str(debug_dir / "auth_blocked.png"), full_page=False)
                return {
                    "status": auth,
                    "url": page.url,
                    "error": f"Kalodata blocked at auth check: {auth}. Refresh session and update secret.",
                }

            # 2. Export all target Excel tabs
            exported: dict[str, str] = {}
            remaining_quota = "N/A"
            data_date = None

            for spec in tab_specs:
                route = spec["route"]
                url = f"https://www.kalodata.com{route}?language=vi-VN&currency=VND&region=VN"
                print(f"[KALODATA] Navigating to {route} ({spec['tab']})...", flush=True)
                if not page.url.startswith(f"https://www.kalodata.com{route}"):
                    page.goto(url, wait_until="domcontentloaded", timeout=35000)
                    page.wait_for_timeout(2000)
                wait_table_ready(page)

                d_str = select_tiktok_date_and_categories(
                    page, window=spec["window"], select_categories=True
                )
                if spec["window"] == "1D" and not data_date and d_str:
                    data_date = d_str

                limit_n = export_limit if spec["has_modal"] else None
                last_err = None
                for attempt in range(2):
                    try:
                        fpath, rq = export_tiktok_excel(page, route, downloads_dir, limit_n)
                        exported[spec["tab"]] = str(fpath)
                        if rq:
                            remaining_quota = rq
                        print(
                            f"[KALODATA] Exported {spec['tab']} -> {fpath.name} (quota={remaining_quota})",
                            flush=True,
                        )
                        last_err = None
                        break
                    except Exception as e:
                        last_err = e
                        page.screenshot(path=str(debug_dir / f"err_{spec['key']}_try{attempt + 1}.png"))
                        page.wait_for_timeout(1500)

                if last_err:
                    return {
                        "status": "EXPORT_FAILED",
                        "failedTab": spec["tab"],
                        "error": str(last_err),
                        "exported": exported,
                    }

            # 3. Pull Daily_Overview KPIs (0 quota)
            print(f"[KALODATA] Reading Beauty ({CAT_BEAUTY_ID}) category overview...", flush=True)
            beauty_kpi, d_b = pull_tiktok_category_detail(page, CAT_BEAUTY_ID, debug_dir)
            print(f"[KALODATA] Reading Health ({CAT_HEALTH_ID}) category overview...", flush=True)
            health_kpi, d_h = pull_tiktok_category_detail(page, CAT_HEALTH_ID, debug_dir)

            final_date = d_b or d_h or data_date or (now_vn() - dt.timedelta(days=1)).strftime("%Y-%m-%d")
            overview = {
                "dataDate": final_date,
                "pulledAt": now_vn().strftime("%Y-%m-%d %H:%M (GMT+7)"),
                "remainingQuota": str(remaining_quota),
                "beauty": beauty_kpi,
                "health": health_kpi,
            }
            ov_path = out_dir / "tiktok_overview.json"
            ov_path.write_text(json.dumps(overview, ensure_ascii=False, indent=2), encoding="utf-8")

            return {
                "status": "OK",
                "dataDate": final_date,
                "remainingQuota": str(remaining_quota),
                "downloadsDir": str(downloads_dir),
                "overviewJson": str(ov_path),
                "overview": overview,
                "exported": exported,
            }
        finally:
            ctx.close()
            if browser is not None:
                browser.close()


# ---------------------------------------------------------------------------
# Excel parser & exact 08/12 Google Sheets payload builder
# ---------------------------------------------------------------------------

def sanitize_cell(val: Any) -> Any:
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, (int, float)):
        if isinstance(val, float) and val.is_integer():
            return int(val)
        return round(float(val), 2)
    s = str(val)
    if s.startswith("=") or s.startswith("+"):
        return "'" + s
    return s


def read_xlsx_clean(xlsx_path: Path) -> list[list[Any]]:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    try:
        ws = wb.active
        rows: list[list[Any]] = []
        max_cols = 0
        for raw_row in ws.iter_rows(values_only=True):
            cleaned = [sanitize_cell(v) for v in raw_row]
            if any(c != "" for c in cleaned):
                max_cols = max(max_cols, len(cleaned))
                rows.append(cleaned)
        # Pad rows uniformly
        for r in rows:
            if len(r) < max_cols:
                r.extend([""] * (max_cols - len(r)))
        return rows
    finally:
        wb.close()


def format_date_range_label(raw_range: str, fallback_date: str, window: str) -> str:
    if window == "1D":
        return f"{fallback_date} (1 ngày)"
    m = re.search(r"(\d{4}-\d{2}-\d{2})\s*[~-]\s*(\d{4}-\d{2}-\d{2})", raw_range or "")
    if m:
        return f"{m.group(1)} ~ {m.group(2)} (7 ngày)"
    try:
        end_d = dt.date.fromisoformat(fallback_date)
        start_d = end_d - dt.timedelta(days=6)
        return f"{start_d.isoformat()} ~ {end_d.isoformat()} (7 ngày)"
    except ValueError:
        return f"{fallback_date} (7 ngày)"


def build_sheet_dataset(
    downloads_dir: Path,
    overview: dict[str, Any],
    include_7d: bool,
) -> tuple[dict[str, list[list[Any]]], dict[str, dict[str, Any]]]:
    """Parse all downloaded .xlsx files and build the exact 08/12 Daily_Overview + data tabs."""
    specs = list(DAILY_TAB_SPECS) + (list(WEEKLY_TAB_SPECS) if include_7d else [])
    tab_rows: dict[str, list[list[Any]]] = {}
    meta: dict[str, dict[str, Any]] = {}

    for spec in specs:
        matches = sorted(downloads_dir.glob(spec["pattern"]), key=lambda p: p.stat().st_mtime, reverse=True)
        if not matches:
            raise FileNotFoundError(f"Missing Excel file matching '{spec['pattern']}' in {downloads_dir}")
        f = matches[0]
        rows = read_xlsx_clean(f)
        data_rows = max(0, len(rows) - 1)
        cols = len(rows[0]) if rows else 0
        raw_range = str(rows[1][0]) if len(rows) > 1 and rows[1] else ""
        tab_rows[spec["tab"]] = rows
        meta[spec["tab"]] = {
            "rows": len(rows),
            "dataRows": data_rows,
            "cols": cols,
            "file": f.name,
            "route": spec["route"],
            "window": spec["window"],
            "rangeLabel": format_date_range_label(raw_range, overview["dataDate"], spec["window"]),
            "note": spec["note"].format(n=data_rows),
            "numCols": spec["num_cols"],
        }
        print(f"[PARSE] {spec['tab']:15s}: {data_rows:4d} rows x {cols:2d} cols ({f.name})", flush=True)

    b = overview["beauty"]
    h = overview["health"]
    d_date = overview["dataDate"]
    quota_note = (
        f"Nguồn: Kalodata Enterprise | Quota còn lại: {overview.get('remainingQuota', 'N/A')}"
        if overview.get("remainingQuota") and overview.get("remainingQuota") != "N/A"
        else "Nguồn: Kalodata Enterprise"
    )

    overview_rows: list[list[Any]] = [
        ["KALODATA DAILY REPORT — HEALTH & BEAUTY (VIETNAM)", "", "", "", "", "", ""],
        [
            "Ngày dữ liệu (Data Date)",
            f"{d_date} (Hôm qua)",
            "Thời điểm tải (Pulled At)",
            overview["pulledAt"],
            "Thị trường / Tiền tệ",
            "TikTok Shop VN (VND)",
            quota_note,
        ],
        [
            "Phạm vi ngành (L1)",
            f"{CAT_BEAUTY_NAME} (id={CAT_BEAUTY_ID}) + {CAT_HEALTH_NAME} (id={CAT_HEALTH_ID})",
            "",
            "",
            "",
            "",
            "",
        ],
        ["", "", "", "", "", "", ""],
        [f"1. TỔNG QUAN NGÀNH HÀNG NGÀY {d_date} (DAILY CATEGORY OVERVIEW)", "", "", "", "", "", ""],
        [
            "Ngành hàng (L1)",
            "Doanh thu ngày (tỉ ₫)",
            "Thị phần toàn sàn",
            "Số cửa hàng hoạt động",
            "Doanh thu TB / Cửa hàng (tr ₫)",
            "Tỷ lệ Top 3 cửa hàng",
            "Tỷ lệ Top 10 cửa hàng",
        ],
        [
            CAT_BEAUTY_NAME,
            b["revenueBillion"],
            b["marketShare"],
            b["activeShops"],
            b["avgRevenuePerShopMillion"],
            b["top3Share"],
            b["top10Share"],
        ],
        [
            CAT_HEALTH_NAME,
            h["revenueBillion"],
            h["marketShare"],
            h["activeShops"],
            h["avgRevenuePerShopMillion"],
            h["top3Share"],
            h["top10Share"],
        ],
        ["Tổng Health & Beauty (Cộng gộp)", "=SUM(B7:B8)", "=SUM(C7:C8)", "=SUM(D7:D8)", "=IF(D9>0,ROUND(B9*1000/D9,2),0)", "-", "-"],
        ["", "", "", "", "", "", ""],
        [f"2. PHÂN BỔ DOANH THU THEO KÊNH (CHANNEL SPLIT — {d_date})", "", "", "", "", "", ""],
        [
            "Ngành hàng (L1)",
            "Tài khoản tự vận hành (tỉ ₫)",
            "% Tự vận hành",
            "Affiliate (tỉ ₫)",
            "% Affiliate",
            "Cửa hàng / Shop (tỉ ₫)",
            "% Cửa hàng",
        ],
        [
            CAT_BEAUTY_NAME,
            b["selfOperatedBillion"],
            b["selfOperatedPct"],
            b["affiliateBillion"],
            b["affiliatePct"],
            b["shopBillion"],
            b["shopPct"],
        ],
        [
            CAT_HEALTH_NAME,
            h["selfOperatedBillion"],
            h["selfOperatedPct"],
            h["affiliateBillion"],
            h["affiliatePct"],
            h["shopBillion"],
            h["shopPct"],
        ],
        [
            "Tổng Health & Beauty",
            "=SUM(B13:B14)",
            "=IF(B15+D15+F15>0,B15/(B15+D15+F15),0)",
            "=SUM(D13:D14)",
            "=IF(B15+D15+F15>0,D15/(B15+D15+F15),0)",
            "=SUM(F13:F14)",
            "=IF(B15+D15+F15>0,F15/(B15+D15+F15),0)",
        ],
        ["", "", "", "", "", "", ""],
        [f"3. PHÂN BỔ DOANH THU THEO NỘI DUNG (CONTENT SPLIT — {d_date})", "", "", "", "", "", ""],
        [
            "Ngành hàng (L1)",
            "LIVE (tỉ ₫)",
            "% LIVE",
            "Video (tỉ ₫)",
            "% Video",
            "Thẻ sản phẩm (tỉ ₫)",
            "% Thẻ sản phẩm",
        ],
        [
            CAT_BEAUTY_NAME,
            b["liveBillion"],
            b["livePct"],
            b["videoBillion"],
            b["videoPct"],
            b["productCardBillion"],
            b["productCardPct"],
        ],
        [
            CAT_HEALTH_NAME,
            h["liveBillion"],
            h["livePct"],
            h["videoBillion"],
            h["videoPct"],
            h["productCardBillion"],
            h["productCardPct"],
        ],
        [
            "Tổng Health & Beauty",
            "=SUM(B19:B20)",
            "=IF(B21+D21+F21>0,B21/(B21+D21+F21),0)",
            "=SUM(D19:D20)",
            "=IF(B21+D21+F21>0,D21/(B21+D21+F21),0)",
            "=SUM(F19:F20)",
            "=IF(B21+D21+F21>0,F21/(B21+D21+F21),0)",
        ],
        ["", "", "", "", "", "", ""],
        ["4. DANH MỤC CÁC TAB DỮ LIỆU TRONG FILE NÀY", "", "", "", "", "", ""],
        ["Tên Tab", "Nguồn Kalodata", "Phạm vi thời gian", "Số dòng dữ liệu", "Ghi chú", "", ""],
    ]

    for spec in specs:
        m = meta[spec["tab"]]
        overview_rows.append([spec["tab"], m["route"], m["rangeLabel"], m["dataRows"], m["note"], "", ""])

    ordered_tabs: dict[str, list[list[Any]]] = {"Daily_Overview": overview_rows}
    for spec in specs:
        ordered_tabs[spec["tab"]] = tab_rows[spec["tab"]]

    return ordered_tabs, meta


def _hex_to_rgb(hex_color: str) -> dict[str, float]:
    h = hex_color.lstrip("#")
    return {
        "red": int(h[0:2], 16) / 255.0,
        "green": int(h[2:4], 16) / 255.0,
        "blue": int(h[4:6], 16) / 255.0,
    }


def build_format_requests(sheet_map: dict[str, int], meta: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    reqs: list[dict[str, Any]] = []

    def add_bg(sid: int, r0: int, r1: int, c0: int, c1: int, bg: str, fg: str, bold: bool, h_align: str | None, wrap: bool):
        fmt: dict[str, Any] = {
            "backgroundColor": _hex_to_rgb(bg),
            "textFormat": {"bold": bold, "foregroundColor": _hex_to_rgb(fg)},
        }
        if h_align:
            fmt["horizontalAlignment"] = h_align
        if wrap:
            fmt["wrapStrategy"] = "WRAP"
        reqs.append({
            "repeatCell": {
                "range": {"sheetId": sid, "startRowIndex": r0, "endRowIndex": r1, "startColumnIndex": c0, "endColumnIndex": c1},
                "cell": {"userEnteredFormat": fmt},
                "fields": "userEnteredFormat(backgroundColor,textFormat,horizontalAlignment,wrapStrategy)",
            }
        })

    def add_num_fmt(sid: int, r0: int, r1: int, c0: int, c1: int, ntype: str, pattern: str):
        reqs.append({
            "repeatCell": {
                "range": {"sheetId": sid, "startRowIndex": r0, "endRowIndex": r1, "startColumnIndex": c0, "endColumnIndex": c1},
                "cell": {"userEnteredFormat": {"numberFormat": {"type": ntype, "pattern": pattern}}},
                "fields": "userEnteredFormat.numberFormat",
            }
        })

    # Style Daily_Overview (exact 08/12 navy palette)
    ov_id = sheet_map["Daily_Overview"]
    for mr in (0, 4, 10, 16, 22):
        reqs.append({
            "mergeCells": {
                "range": {"sheetId": ov_id, "startRowIndex": mr, "endRowIndex": mr + 1, "startColumnIndex": 0, "endColumnIndex": 7},
                "mergeType": "MERGE_ALL",
            }
        })
    add_bg(ov_id, 0, 1, 0, 7, "#1B365D", "#FFFFFF", True, "LEFT", False)
    for sr in (4, 10, 16, 22):
        add_bg(ov_id, sr, sr + 1, 0, 7, "#E8F0FE", "#1B365D", True, "LEFT", False)
    for hr in (5, 11, 17, 23):
        add_bg(ov_id, hr, hr + 1, 0, 7, "#2C5282", "#FFFFFF", True, "CENTER", True)
    for tr in (8, 14, 20):
        add_bg(ov_id, tr, tr + 1, 0, 7, "#EDF2F7", "#1A202C", True, None, False)
    for pr in (14, 20):
        for pc in (2, 4, 6):
            add_num_fmt(ov_id, pr, pr + 1, pc, pc + 1, "PERCENT", "0.00%")
    add_num_fmt(ov_id, 8, 9, 2, 3, "PERCENT", "0.00%")
    add_num_fmt(ov_id, 6, 9, 3, 4, "NUMBER", "#,##0")
    reqs.append({
        "autoResizeDimensions": {
            "dimensions": {"sheetId": ov_id, "dimension": "COLUMNS", "startIndex": 0, "endIndex": 7}
        }
    })

    # Style every data tab
    for tab, m in meta.items():
        if tab not in sheet_map:
            continue
        sid = sheet_map[tab]
        end_row = int(m["rows"])
        end_col = int(m["cols"])
        reqs.append({
            "updateSheetProperties": {
                "properties": {"sheetId": sid, "gridProperties": {"frozenRowCount": 1}},
                "fields": "gridProperties.frozenRowCount",
            }
        })
        add_bg(sid, 0, 1, 0, end_col, "#1B365D", "#FFFFFF", True, "CENTER", True)
        for c0, c1 in m["numCols"]:
            if c0 < end_col:
                add_num_fmt(sid, 1, max(2, end_row), c0, min(c1, end_col), "NUMBER", "#,##0")
        reqs.append({
            "autoResizeDimensions": {
                "dimensions": {"sheetId": sid, "dimension": "COLUMNS", "startIndex": 0, "endIndex": min(end_col, 20)}
            }
        })

    return reqs


# ---------------------------------------------------------------------------
# Google Drive + Google Sheets Publisher (Service Account OR OAuth Refresh)
# ---------------------------------------------------------------------------

def load_google_credentials():
    import google.auth
    from google.auth.transport.requests import Request
    from google.oauth2 import credentials as oauth_creds
    from google.oauth2 import service_account

    scopes = [
        "https://www.googleapis.com/auth/drive",
        "https://www.googleapis.com/auth/spreadsheets",
    ]

    sa_info = decode_json_secret("GOOGLE_SERVICE_ACCOUNT_B64", "GOOGLE_SERVICE_ACCOUNT_JSON")
    if sa_info:
        print(f"[GOOGLE] Using Service Account JSON: {sa_info.get('client_email', 'unknown')}", flush=True)
        return service_account.Credentials.from_service_account_info(sa_info, scopes=scopes)

    oauth_info = decode_json_secret("GOOGLE_OAUTH_TOKEN_B64", "GOOGLE_OAUTH_TOKEN_JSON")
    if oauth_info:
        print("[GOOGLE] Using OAuth Refresh Token credentials", flush=True)
        creds = oauth_creds.Credentials.from_authorized_user_info(oauth_info, scopes=scopes)
        if not creds.valid and creds.refresh_token:
            creds.refresh(Request())
        return creds

    # Keyless Workload Identity Federation / Application Default Credentials (google-github-actions/auth)
    if os.getenv("GOOGLE_APPLICATION_CREDENTIALS") or os.getenv("CLOUDSDK_AUTH_ACCESS_TOKEN"):
        print("[GOOGLE] Using Application Default Credentials (Workload Identity Federation)", flush=True)
        creds, _ = google.auth.default(scopes=scopes)
        if not creds.valid:
            creds.refresh(Request())
        return creds

    raise RuntimeError(
        "Missing Google credentials. Configure Workload Identity Federation (GOOGLE_APPLICATION_CREDENTIALS), "
        "GOOGLE_SERVICE_ACCOUNT_B64, or GOOGLE_OAUTH_TOKEN_B64."
    )


def publish_to_google_sheets(
    folder_id: str,
    title: str,
    ordered_tabs: dict[str, list[list[Any]]],
    meta: dict[str, dict[str, Any]],
    force_recreate: bool = False,
) -> dict[str, Any]:
    from googleapiclient.discovery import build

    creds = load_google_credentials()
    drive_svc = build("drive", "v3", credentials=creds, cache_discovery=False)
    sheets_svc = build("sheets", "v4", credentials=creds, cache_discovery=False)

    # 1. Idempotency check in target Shared Drive folder
    escaped_title = title.replace("'", "\\'")
    q = f"'{folder_id}' in parents and name = '{escaped_title}' and trashed = false"
    existing = drive_svc.files().list(
        q=q,
        fields="files(id, name, webViewLink)",
        supportsAllDrives=True,
        includeItemsFromAllDrives=True,
        pageSize=5,
    ).execute().get("files", [])

    if existing and not force_recreate:
        f0 = existing[0]
        url = f0.get("webViewLink") or f"https://docs.google.com/spreadsheets/d/{f0['id']}/edit"
        print(f"[GOOGLE] Sheet '{title}' already exists -> skipping duplicate ({url})", flush=True)
        return {"status": "ALREADY_EXISTS", "spreadsheetId": f0["id"], "url": url}

    # 2. Create spreadsheet directly inside the target Shared Drive folder
    created = drive_svc.files().create(
        body={
            "name": title,
            "mimeType": "application/vnd.google-apps.spreadsheet",
            "parents": [folder_id],
        },
        fields="id, webViewLink",
        supportsAllDrives=True,
    ).execute()
    spreadsheet_id = created["id"]
    url = created.get("webViewLink") or f"https://docs.google.com/spreadsheets/d/{spreadsheet_id}/edit"
    print(f"[GOOGLE] Created Google Sheet in folder {folder_id}: {spreadsheet_id}", flush=True)

    # 3. Inspect default sheet 0 & create exact 8 tabs
    ss_info = sheets_svc.spreadsheets().get(spreadsheetId=spreadsheet_id).execute()
    first_sheet_id = ss_info["sheets"][0]["properties"]["sheetId"]

    tab_names = list(ordered_tabs.keys())
    struct_reqs: list[dict[str, Any]] = [
        {
            "updateSheetProperties": {
                "properties": {"sheetId": first_sheet_id, "title": tab_names[0]},
                "fields": "title",
            }
        }
    ]
    for tab in tab_names[1:]:
        rows = ordered_tabs[tab]
        struct_reqs.append({
            "addSheet": {
                "properties": {
                    "title": tab,
                    "gridProperties": {
                        "rowCount": max(100, len(rows) + 10),
                        "columnCount": max(20, (len(rows[0]) if rows else 20) + 2),
                    },
                }
            }
        })

    resp = sheets_svc.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": struct_reqs},
    ).execute()

    sheet_map: dict[str, int] = {tab_names[0]: first_sheet_id}
    for idx, reply in enumerate(resp.get("replies", [])[1:], start=1):
        sheet_map[tab_names[idx]] = reply["addSheet"]["properties"]["sheetId"]

    # 4. Write all tabs via single values.batchUpdate (USER_ENTERED so formulas work)
    value_data = [
        {"range": f"'{tab}'!A1", "majorDimension": "ROWS", "values": rows}
        for tab, rows in ordered_tabs.items()
    ]
    sheets_svc.spreadsheets().values().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"valueInputOption": "USER_ENTERED", "data": value_data},
    ).execute()
    print(f"[GOOGLE] Wrote {len(value_data)} tabs cleanly.", flush=True)

    # 5. Apply exact 08/12 visual formatting
    fmt_reqs = build_format_requests(sheet_map, meta)
    sheets_svc.spreadsheets().batchUpdate(
        spreadsheetId=spreadsheet_id,
        body={"requests": fmt_reqs},
    ).execute()
    print(f"[GOOGLE] Applied {len(fmt_reqs)} formatting requests.", flush=True)

    # 6. Verify formulas on Daily_Overview
    verify_vals = sheets_svc.spreadsheets().values().get(
        spreadsheetId=spreadsheet_id,
        range="Daily_Overview!A1:G31",
        valueRenderOption="FORMATTED_VALUE",
    ).execute().get("values", [])

    formula_errors = []
    for r_idx, row in enumerate(verify_vals, start=1):
        for c_idx, cell in enumerate(row, start=1):
            s = str(cell)
            if any(err in s for err in ("#ERROR!", "#REF!", "#DIV/0!", "#VALUE!", "#NAME?")):
                formula_errors.append(f"R{r_idx}C{c_idx}={s}")

    if formula_errors:
        raise RuntimeError(f"Formula verification failed on Daily_Overview: {formula_errors}")

    print("[GOOGLE] Verification PASSED (0 formula errors).", flush=True)
    return {
        "status": "CREATED",
        "spreadsheetId": spreadsheet_id,
        "url": url,
        "verifiedOverviewPreview": verify_vals[:22],
    }


def write_github_summary(summary_lines: list[str]):
    summary_path = os.getenv("GITHUB_STEP_SUMMARY")
    if not summary_path:
        return
    with open(summary_path, "a", encoding="utf-8") as f:
        f.write("\n".join(summary_lines) + "\n")


def main() -> int:
    ap = argparse.ArgumentParser(description="Standalone Kalodata TikTok Shop VN Daily Sync -> Google Sheets")
    ap.add_argument("--out-dir", type=str, default="out", help="Working output directory")
    ap.add_argument("--drive-folder-id", type=str, default=os.getenv("DRIVE_FOLDER_ID") or DEFAULT_DRIVE_FOLDER_ID)
    ap.add_argument("--export-limit", type=int, default=int(os.getenv("EXPORT_LIMIT") or "20"))
    ap.add_argument("--include-7d", type=str, default=os.getenv("INCLUDE_7D_TABS") or "true")
    ap.add_argument("--force-recreate", action="store_true", default=env_bool("FORCE_RECREATE", False))
    ap.add_argument("--profile-dir", type=str, default=os.getenv("KALODATA_PROFILE_DIR") or "")
    ap.add_argument("--headed", action="store_true", help="Run visible browser for local debugging")
    ap.add_argument("--from-downloads-dir", type=str, default="", help="Skip Playwright; parse existing .xlsx directory")
    ap.add_argument("--overview-json", type=str, default="", help="Overview JSON used with --from-downloads-dir")
    ap.add_argument("--dry-run", action="store_true", help="Build dataset & format requests without calling Google API")
    args = ap.parse_args()

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    include_7d = args.include_7d.strip().lower() in ("1", "true", "yes", "y", "on")

    result: dict[str, Any] = {
        "ranAt": now_vn().isoformat(),
        "exportLimit": args.export_limit,
        "include7D": include_7d,
    }

    # Step 1: Extract or load local downloads
    if args.from_downloads_dir:
        downloads_dir = Path(args.from_downloads_dir)
        if args.overview_json:
            overview = json.loads(Path(args.overview_json).read_text(encoding="utf-8"))
        else:
            overview = {
                "dataDate": (now_vn() - dt.timedelta(days=1)).strftime("%Y-%m-%d"),
                "pulledAt": now_vn().strftime("%Y-%m-%d %H:%M (GMT+7)"),
                "remainingQuota": "DRY_RUN",
                "beauty": {
                    "revenueBillion": 194.27, "marketShare": "18.00%", "activeShops": 19366,
                    "avgRevenuePerShopMillion": 10.03, "top3Share": "7.45%", "top10Share": "13.73%",
                    "selfOperatedBillion": 35.70, "selfOperatedPct": "18.38%",
                    "affiliateBillion": 137.65, "affiliatePct": "70.86%",
                    "shopBillion": 20.91, "shopPct": "10.76%",
                    "liveBillion": 73.86, "livePct": "38.02%",
                    "videoBillion": 92.49, "videoPct": "47.61%",
                    "productCardBillion": 27.91, "productCardPct": "14.37%",
                },
                "health": {
                    "revenueBillion": 19.12, "marketShare": "2.00%", "activeShops": 3369,
                    "avgRevenuePerShopMillion": 5.67, "top3Share": "7.72%", "top10Share": "18.63%",
                    "selfOperatedBillion": 3.83, "selfOperatedPct": "20.05%",
                    "affiliateBillion": 13.09, "affiliatePct": "68.48%",
                    "shopBillion": 2.19, "shopPct": "11.47%",
                    "liveBillion": 8.12, "livePct": "42.46%",
                    "videoBillion": 8.11, "videoPct": "42.40%",
                    "productCardBillion": 2.89, "productCardPct": "15.14%",
                },
            }
        ext_res = {"status": "OK", "dataDate": overview["dataDate"], "remainingQuota": overview["remainingQuota"]}
    else:
        storage_state = decode_json_secret("KALODATA_STORAGE_STATE_B64", "KALODATA_STORAGE_STATE")
        profile_dir = Path(args.profile_dir) if args.profile_dir else None
        ext_res = run_kalodata_extraction(
            out_dir=out_dir,
            export_limit=args.export_limit,
            include_7d=include_7d,
            storage_state=storage_state,
            profile_dir=profile_dir,
            headed=args.headed,
        )
        result["extraction"] = ext_res
        if ext_res.get("status") != "OK":
            (out_dir / "run_result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
            write_github_summary([
                f"## Kalodata TikTok Shop VN Sync — BLOCKED (`{ext_res.get('status')}`)",
                f"- **Lỗi:** {ext_res.get('error')}",
                "- **Cách xử lý:** Chạy `tools\\1_export_kalodata_session.bat` trên máy Windows → dán chuỗi mới vào GitHub Secret `KALODATA_STORAGE_STATE_B64` rồi chạy lại workflow.",
            ])
            print(json.dumps(result, ensure_ascii=False, indent=2))
            return 1
        downloads_dir = Path(ext_res["downloadsDir"])
        overview = ext_res["overview"]

    # Step 2: Parse Excel & build exact 08/12 dataset
    ordered_tabs, meta = build_sheet_dataset(downloads_dir, overview, include_7d=include_7d)
    sheet_title = f"{DEFAULT_FILE_PREFIX}{overview['dataDate']}"
    result["sheetTitle"] = sheet_title
    result["tabs"] = {k: {"rows": len(v), "cols": len(v[0]) if v else 0} for k, v in ordered_tabs.items()}

    if args.dry_run:
        dummy_map = {tab: idx for idx, tab in enumerate(ordered_tabs.keys())}
        fmt_reqs = build_format_requests(dummy_map, meta)
        result["dryRun"] = True
        result["formatRequestCount"] = len(fmt_reqs)
        (out_dir / "dry_run_overview.json").write_text(
            json.dumps(ordered_tabs["Daily_Overview"], ensure_ascii=False, indent=2), encoding="utf-8"
        )
        (out_dir / "run_result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
        print(f"[DRY-RUN] OK — {len(ordered_tabs)} tabs, {len(fmt_reqs)} format requests ready for '{sheet_title}'")
        return 0

    # Step 3: Publish to Google Drive & Google Sheets
    pub_res = publish_to_google_sheets(
        folder_id=args.drive_folder_id,
        title=sheet_title,
        ordered_tabs=ordered_tabs,
        meta=meta,
        force_recreate=args.force_recreate,
    )
    result["publish"] = pub_res
    (out_dir / "run_result.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")

    b = overview["beauty"]
    h = overview["health"]
    total_rev = round(float(b["revenueBillion"]) + float(h["revenueBillion"]), 2)
    write_github_summary([
        f"## Kalodata TikTok Shop VN Sync — `{overview['dataDate']}` ({pub_res['status']})",
        f"- **Google Sheet:** [{sheet_title}]({pub_res['url']})",
        f"- **Thư mục Drive:** [TikTok Shop](https://drive.google.com/drive/folders/{args.drive_folder_id})",
        f"- **Tổng doanh thu Health & Beauty ({overview['dataDate']}):** `{total_rev:,.2f} tỉ ₫` (Sắc đẹp: `{b['revenueBillion']} tỉ ₫` | Sức khỏe: `{h['revenueBillion']} tỉ ₫`)",
        f"- **Số tab xuất:** `{len(ordered_tabs)}` tabs (`{', '.join(ordered_tabs.keys())}`)",
        f"- **Quota xuất Kalodata còn lại:** `{overview.get('remainingQuota', 'N/A')}` mục",
    ])
    print(f"[DONE] {sheet_title} -> {pub_res['url']}", flush=True)
    return 0


if __name__ == "__main__":
    sys.exit(main())
