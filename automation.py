#!/usr/bin/env python3
"""
ID Document Downloader + WMS Uploader
======================================
Reads a waybill range (--start / --end) or xlsx file, looks up buyer name +
mobile from phones.txt, downloads face + back ID images to a daily subfolder,
scrapes the ID number and validity period from the ID viewer page, then
uploads everything to the WMS API (api/Open/IdcardAdd).

If a buyer never completed Taobao real-name verification ("no id"), the script
tries a same-name photo pair first, then a random old pair as a placeholder.
If the WMS API rejects photos with HTTP 413, the same files are retried through
the public website wizard (today's folder, then yesterday's).

Quick start
-----------
1.  pip install -r requirements.txt
2.  playwright install chromium
3.  Edit phones.txt with this run's waybill → name + mobile data
4.  python automation.py --start JR25135001E --end JR25135050E
5.  python automation.py --from-log "<OUTPUT_DIR>\\log_YYYYMMDD_HHMMSS.txt"
"""

import argparse
import asyncio
import base64
import sys
import hashlib
import json
import re
import os
import logging
import random
import string
import threading
import time
from pathlib import Path
from datetime import datetime, timedelta

import openpyxl
import requests as _sync_requests
from playwright.async_api import async_playwright, TimeoutError as PlaywrightTimeout


# ════════════════════════════════════════════════════════════════════════════
# CONFIGURATION  — edit before first run
# ════════════════════════════════════════════════════════════════════════════

_AUTOMATION_DIR = Path(__file__).resolve().parent

XLSX_PATH          = _AUTOMATION_DIR / "testorders.xlsx"
OUTPUT_DIR         = r"C:\Users\Lynn\Documents\JJ\身份证"
CHROME_PROFILE_DIR = _AUTOMATION_DIR / "chrome_profile"
PHONES_PATH        = _AUTOMATION_DIR / "phones.txt"
ORDER_SEARCH_URL   = "https://myseller.taobao.com/home.htm/trade-platform/tp/sold"
UPLOAD_WEBSITE_URL = "https://www.auodexpress.com/user.html#/upload-card-id"

# Daily output subfolder created once at startup, e.g. "2026-09-18"
# (ISO format — sorts correctly and avoids "18SEP" colliding across years)
_TODAY_LABEL = datetime.now().strftime("%Y-%m-%d")
OUTPUT_DAILY = Path(OUTPUT_DIR) / _TODAY_LABEL
_YESTERDAY_LABEL = (
    datetime.strptime(_TODAY_LABEL, "%Y-%m-%d") - timedelta(days=1)
).strftime("%Y-%m-%d")
OUTPUT_YESTERDAY = Path(OUTPUT_DIR) / _YESTERDAY_LABEL

# ── WMS API credentials ───────────────────────────────────────────────────────
API_BASE      = "http://open-api.auodexpress.com"
API_CONSIGNOR = "HZ20250346"
API_TOKEN     = "b8f13aeb-7135-2633-8b15-cd5d38d3ae27"


# ── Selectors ─────────────────────────────────────────────────────────────────
SELECTORS = {
    # Search page
    "search_input":  "input[aria-label='搜索']",
    "search_button": "span.next-btn-helper:has-text('搜索订单')",
    "view_id_link":  "a[href*='global-buy-idcards']",

    # Eye icons on the ID viewer page (姓名 / 证件号码)
    "reveal_name_icon":   ".next-row:has(.next-col-2:has-text('姓名')) span.icon[aria-haspopup='true']",
    "reveal_idcard_icon": ".next-row:has(.next-col-2:has-text('证件号码')) span.icon[aria-haspopup='true']",

    # Balloon that appears after clicking either eye icon
    "balloon_text": ".next-balloon-content",

    # Validity period — typically plain text (not hidden) in the 有效期 row
    "validity_period_row": ".next-row:has(.next-col-2:has-text('有效期'))",

    # Image viewer links
    "face_id_icon": "xpath=//div[contains(.,'查看正面') and contains(.,'查看反面')]//a[@rel='noreferrer'][1]",
    "back_id_icon": "xpath=//div[contains(.,'查看正面') and contains(.,'查看反面')]//a[@rel='noreferrer'][2]",
}

# auodexpress.com "身份证上传" wizard — used for the same-name-match fallback upload.
# All three steps live in the DOM at once (Element UI v-show), toggled via a "hidden" class.
UPLOAD_SELECTORS = {
    "front_input":   ".step1 input.el-upload__input",   # .nth(0)
    "back_input":    ".step1 input.el-upload__input",   # .nth(1)
    "ocr_button":    "button:has-text('开始识别身份证')",
    "step2_visible": ".step2:not(.hidden)",
    "waybill_input": ".step2 form input.el-input__inner:not([disabled])",
    "submit_button": ".step2 button:has-text('确认提交')",
    "step3_visible": ".step3:not(.hidden)",
    # Token/auth failures surface as an el-notification, not an el-message toast.
    "error_toast":   ".el-message--error, .el-message--warning, .el-notification",
}

# Timeouts (milliseconds)
PAGE_TIMEOUT    = 30_000
ELEMENT_TIMEOUT = 15_000
CONCURRENCY     = 2

# Random placeholder for unmatched "no id": reuse a photo pair from a folder
# older than this, or from files sitting directly in OUTPUT_DIR. First attempt
# plus this many retries (different pairs); then log `no id - retried x times`.
OLD_FOLDER_MIN_AGE_DAYS          = 10
RANDOM_PLACEHOLDER_MAX_RETRIES   = 2
SAME_NAME_MAX_RETRIES            = 2  # extra attempts with the same same-name pair
PLACEHOLDER_MAX_NAME_LEN         = 3  # skip names like 欧阳春晓 (4+ chars)
PLACEHOLDER_MIN_IDLE_DAYS        = 10  # skip pairs uploaded this recently


# ════════════════════════════════════════════════════════════════════════════
# internals
# ════════════════════════════════════════════════════════════════════════════

LOG_PATH = os.path.join(OUTPUT_DIR, f"log_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-5s  %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

_new_tab_lock = asyncio.Lock()
_output_lock  = asyncio.Lock()
_website_upload_lock = asyncio.Lock()  # serializes the auodexpress.com upload flow (single-tab for now)
_disk_index_lock = threading.Lock()  # name-index cache + upload history on disk
# waybill -> ID-page name used when saving today's photo pair (413 website fallback)
_last_saved_id_names: dict[str, str] = {}
_live_name_index: dict = {}


# ── Human-like interaction helpers ────────────────────────────────────────────

async def human_sleep(min_s: float, max_s: float) -> None:
    await asyncio.sleep(random.uniform(min_s, max_s))


async def human_click(locator, page, timeout: int = 15_000) -> None:
    await locator.wait_for(state="visible", timeout=timeout)
    await locator.scroll_into_view_if_needed(timeout=timeout)
    box = await locator.bounding_box()
    if box:
        tx = box["x"] + box["width"]  * random.uniform(0.3, 0.7)
        ty = box["y"] + box["height"] * random.uniform(0.3, 0.7)
        await page.mouse.move(
            tx + random.uniform(-40, 40),
            ty + random.uniform(-20, 20),
            steps=random.randint(4, 10),
        )
        await human_sleep(0.05, 0.15)
        await page.mouse.move(tx, ty, steps=random.randint(3, 6))
        await human_sleep(0.04, 0.10)
        await page.mouse.click(tx, ty)
    else:
        await locator.click(timeout=timeout)


# ── Tracking number extraction ────────────────────────────────────────────────

def get_tracking_numbers(xlsx_path: str | Path) -> list[str]:
    pattern = re.compile(r"^JR251\d+E?$")
    found: list[str] = []
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    for sheet in wb.worksheets:
        for row in sheet.iter_rows(values_only=True):
            for val in row:
                if isinstance(val, str) and pattern.match(val.strip()):
                    found.append(val.strip())
    wb.close()
    logger.info(f"Found {len(found)} tracking numbers in xlsx")
    return found


def generate_tracking_range(start: str, end: str) -> list[str]:
    pat = re.compile(r"^([A-Za-z]*)(\d+)([A-Za-z]*)$")
    ms, me = pat.match(start.strip()), pat.match(end.strip())
    if not ms or not me:
        raise ValueError(f"Cannot parse tracking numbers: {start!r}, {end!r}")
    prefix, start_digits, suffix = ms.group(1), ms.group(2), ms.group(3)
    prefix2, end_digits, suffix2 = me.group(1), me.group(2), me.group(3)
    if prefix != prefix2 or suffix != suffix2:
        raise ValueError(f"Start and end have different prefix/suffix: {start!r} vs {end!r}")
    n_start, n_end = int(start_digits), int(end_digits)
    if n_start > n_end:
        raise ValueError(f"Start {start!r} is after end {end!r}")
    width = len(start_digits)
    numbers = [f"{prefix}{n:0{width}d}{suffix}" for n in range(n_start, n_end + 1)]
    logger.info(f"Generated {len(numbers)} tracking numbers ({start} → {end})")
    return numbers


# ── phones.txt parser ─────────────────────────────────────────────────────────

_MOBILE_RE  = re.compile(r"^1[3-9]\d{9}$")
_JR_CODE_RE = re.compile(r"^JR\d+E?$")

def parse_phones_file(path: Path) -> dict[str, dict]:
    """
    Parse phones.txt into {waybill: {'name': str, 'mobile': str}}.

    Entries may or may not be separated by blank lines. Entry boundaries are
    detected by a short numeric sequence number whose next non-empty line is
    a JR waybill code. Mobile is identified by pattern (11-digit Chinese
    mobile starting with 1[3-9]); name is the line immediately before it.
    Robust to extra status lines (e.g. 已揽收) between name and mobile.
    """
    mapping: dict[str, dict] = {}
    try:
        text = Path(path).read_text(encoding="utf-8")
    except FileNotFoundError:
        logger.warning(f"phones.txt not found at {path} — name/mobile mapping unavailable")
        return mapping

    lines = [l.strip() for l in text.split("\n") if l.strip()]

    # Find indices where each new entry starts (digit-only line followed by JR code)
    starts = [
        i for i in range(len(lines) - 1)
        if re.match(r"^\d{1,5}$", lines[i]) and _JR_CODE_RE.match(lines[i + 1])
    ]

    for j, start in enumerate(starts):
        end   = starts[j + 1] if j + 1 < len(starts) else len(lines)
        entry = lines[start:end]

        waybill = entry[1]
        mobile = name = ""
        # Name is always the line immediately after the print-status field
        for i, line in enumerate(entry):
            if line in ("已打印", "未打印") and i + 1 < len(entry):
                name = entry[i + 1]
                break
        # Mobile is the first 11-digit number starting with 1[3-9]
        for line in entry:
            if _MOBILE_RE.match(line):
                mobile = line
                break

        if waybill and name and mobile:
            mapping[waybill] = {"name": name, "mobile": mobile}
            logger.info(f"  phones  : {waybill} → {name} / {mobile}")
        else:
            logger.warning(
                f"  phones  : could not parse entry — "
                f"waybill={waybill!r} name={name!r} mobile={mobile!r}"
            )

    logger.info(f"Loaded {len(mapping)} entries from phones.txt")

    # ── Validation ────────────────────────────────────────────────────────────
    _STATUS_WORDS = {
        "已揽收", "已提交", "已打印", "直邮", "仓配",
        "已签收", "已发货", "运输中", "已入库", "已退回",
    }
    problems: list[str] = []
    for waybill, info in mapping.items():
        name, mobile = info["name"], info["mobile"]
        if not name:
            problems.append(f"  {waybill}: name is empty")
        elif name in _STATUS_WORDS:
            problems.append(f"  {waybill}: name={name!r} looks like a status/logistics word")
        elif any(ch.isdigit() for ch in name):
            problems.append(f"  {waybill}: name={name!r} contains digits")
        elif len(name) > 10:
            problems.append(f"  {waybill}: name={name!r} is suspiciously long (>{10} chars)")
        if not _MOBILE_RE.match(mobile):
            problems.append(f"  {waybill}: mobile={mobile!r} is not a valid 11-digit mobile")

    if problems:
        logger.warning("phones.txt has suspicious entries:")
        for p in problems:
            logger.warning(p)
        answer = input("Continue anyway? [Y/N]: ").strip().upper()
        if answer != "Y":
            logger.error("Aborted.")
            sys.exit(1)
        logger.info("Continuing with suspicious entries as-is.")

    return mapping


# ── Log-file replay parser ────────────────────────────────────────────────────

def parse_log_file(path: Path) -> list[tuple[str, str, str]]:
    """
    Parse a previous run's log file into (waybill, name, reason) tuples.
    Skips the "=== Run started ===" header and the duplicate-name summary
    footer — only tab-separated waybill/name/reason lines are kept.
    """
    entries: list[tuple[str, str, str]] = []
    text = Path(path).read_text(encoding="utf-8")
    for line in text.splitlines():
        parts = line.split("\t")
        if len(parts) != 3:
            continue
        waybill, name, reason = (p.strip() for p in parts)
        waybill = waybill.lstrip("*")
        if not re.match(r"^JR\d+E?$", waybill):
            continue
        entries.append((waybill, name, reason))
    return entries


# ── Waybill resolution ───────────────────────────────────────────────────────

def _parse_tracking_parts(s: str) -> tuple[str, int, str]:
    m = re.match(r"^([A-Za-z]*)(\d+)([A-Za-z]*)$", s.strip())
    if not m:
        raise ValueError(f"Cannot parse tracking number: {s!r}")
    return m.group(1), int(m.group(2)), m.group(3)


def resolve_waybill(tracking_num: str, phones_map: dict) -> tuple[str, dict]:
    """
    Return (canonical_waybill, phones_entry).
    canonical_waybill is the exact key from phones.txt when a match exists
    (with or without trailing E). Use it for search, API upload, and logging.
    """
    for candidate in (tracking_num, tracking_num[:-1] if tracking_num.endswith("E") else tracking_num + "E"):
        if candidate in phones_map:
            return candidate, phones_map[candidate]
    return tracking_num, {}


def phones_waybills_in_range(phones_map: dict, start: str, end: str) -> list[str]:
    """Return phones.txt waybill keys whose numeric segment is within start..end."""
    prefix, n_start, _ = _parse_tracking_parts(start)
    prefix2, n_end, _ = _parse_tracking_parts(end)
    if prefix != prefix2:
        raise ValueError(f"Start and end have different prefix: {start!r} vs {end!r}")
    if n_start > n_end:
        raise ValueError(f"Start {start!r} is after end {end!r}")

    matched = []
    for wb in phones_map:
        p, n, _ = _parse_tracking_parts(wb)
        if p == prefix and n_start <= n <= n_end:
            matched.append(wb)
    matched.sort(key=lambda wb: _parse_tracking_parts(wb)[1])
    return matched


# ── Validity period parser ────────────────────────────────────────────────────

def parse_validity_end_date(text: str) -> str:
    """
    Extract the end/expiry date from various validity period formats and
    return it as YYYY-MM-DD.

    Handles: "20160913-20360913", "2016-09-13至2036-09-13",
             "2037-05-08", "20370508", "长期"
    """
    text = text.strip()
    if not text:
        return ""
    if "长期" in text:
        return "长期"

    # "YYYYMMDD-YYYYMMDD" — take the second
    m = re.search(r"\d{8}-(\d{8})$", text)
    if m:
        d = m.group(1)
        return f"{d[:4]}-{d[4:6]}-{d[6:8]}"

    # "YYYY-MM-DD至YYYY-MM-DD" — take the second
    m = re.search(r"\d{4}-\d{2}-\d{2}至(\d{4}-\d{2}-\d{2})", text)
    if m:
        return m.group(1)

    # Standalone "YYYY-MM-DD"
    m = re.search(r"\d{4}-\d{2}-\d{2}", text)
    if m:
        return m.group(0)

    # Standalone "YYYYMMDD"
    m = re.search(r"(\d{8})", text)
    if m:
        d = m.group(1)
        return f"{d[:4]}-{d[4:6]}-{d[6:8]}"

    return text  # fallback: return as-is


# ── Output path logic ──────────────────────────────────────────────────────────

def get_output_paths(name: str) -> tuple[Path, Path]:
    """Returns (front_path, back_path) under OUTPUT_DAILY. Overwrites if already exists."""
    base = OUTPUT_DAILY
    base.mkdir(parents=True, exist_ok=True)
    return base / f"{name}.jpg", base / f"{name}1.jpg"


async def get_output_paths_async(name: str) -> tuple[Path, Path]:
    async with _output_lock:
        return get_output_paths(name)


# ── Same-name-match lookup ────────────────────────────────────────────────────
# A persisted, incrementally-updated index of name -> photo pairs, so a run
# doesn't have to re-walk the entire (currently ~40k file) OUTPUT_DIR tree
# every time. Photo folders are append-only in normal use: every dated
# subfolder except *today's* (which can still be growing mid-run) is scanned
# once and then trusted as-is on later runs. Delete the cache file to force
# a full rebuild (e.g. after manually reorganizing/deleting photos).

_IMG_EXTS = {".jpg", ".jpeg", ".png"}
NAME_INDEX_CACHE_PATH = _AUTOMATION_DIR / "name_index_cache.json"
PHOTO_HISTORY_PATH = _AUTOMATION_DIR / "photo_upload_history.json"

NameIndex = dict[str, list[tuple[Path, Path]]]


def _split_name_suffix(stem: str) -> tuple[str, int] | None:
    """Split "张三12" -> ("张三", 12). Returns None if stem is all digits."""
    i = len(stem)
    while i > 0 and stem[i - 1].isdigit():
        i -= 1
    if i == 0:
        return None
    suffix_str = stem[i:]
    return stem[:i], (int(suffix_str) if suffix_str else 0)


def _scan_folder_for_pairs(
    folder: Path, recursive: bool = False
) -> dict[str, list[tuple[str, str]]]:
    """Group every complete front/back photo pair in `folder` by buyer name.

    Pairs are matched within one directory. With `recursive`, nested
    subfolders (e.g. 2026-05-08/07MAY) are scanned too.
    """
    by_name_suffix: dict[str, dict[int, str]] = {}
    subdirs: list[Path] = []
    for entry in os.scandir(folder):
        if entry.is_dir():
            subdirs.append(Path(entry.path))
            continue
        if not entry.is_file():
            continue
        p = Path(entry.path)
        if p.suffix.lower() not in _IMG_EXTS:
            continue
        split = _split_name_suffix(p.stem)
        if split is None:
            continue
        name, suffix = split
        by_name_suffix.setdefault(name, {})[suffix] = str(p)

    result: dict[str, list[tuple[str, str]]] = {}
    for name, by_suffix in by_name_suffix.items():
        pairs = [
            (by_suffix[s], by_suffix[s + 1])
            for s in by_suffix
            if s % 2 == 0 and (s + 1) in by_suffix
        ]
        if pairs:
            result[name] = pairs
    if recursive:
        for sub in subdirs:
            for name, pairs in _scan_folder_for_pairs(sub, recursive=True).items():
                result.setdefault(name, []).extend(pairs)
    return result


def _folder_tree_mtime(folder: Path) -> float:
    """Latest mtime of `folder` or any nested subfolder (changes when files
    are added/removed/renamed directly inside it)."""
    latest = 0.0
    stack = [folder]
    while stack:
        d = stack.pop()
        try:
            latest = max(latest, d.stat().st_mtime)
            stack.extend(Path(e.path) for e in os.scandir(d) if e.is_dir())
        except OSError:
            continue
    return latest


def _load_name_index_cache() -> dict[str, dict]:
    try:
        return json.loads(NAME_INDEX_CACHE_PATH.read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def _save_name_index_cache(cache: dict[str, dict]) -> None:
    tmp = NAME_INDEX_CACHE_PATH.with_suffix(".tmp")
    tmp.write_text(json.dumps(cache, ensure_ascii=False), encoding="utf-8")
    tmp.replace(NAME_INDEX_CACHE_PATH)


_NAME_INDEX_CACHE_VERSION = 2   # bump to force a one-time full rebuild
_CACHE_META_KEY = "__meta__"    # {"version": int, "mtimes": {folder: mtime}}


def build_name_index(root: str | Path = OUTPUT_DIR) -> NameIndex:
    """
    Refresh the on-disk per-folder cache and return the merged
    name -> [(front, back), ...] index.

    - Photos sitting directly in `root` are scanned on every run (not cached;
      that folder keeps growing).
    - Each subfolder (including nested subfolders) is cached, and rescanned
      when it is new, is today's folder, or its folder mtime has changed
      (i.e. files were added/removed since the last scan).
    """
    root = Path(root)
    if not root.is_dir():
        return {}
    cache = _load_name_index_cache()
    meta = cache.pop(_CACHE_META_KEY, None)
    if not isinstance(meta, dict) or meta.get("version") != _NAME_INDEX_CACHE_VERSION:
        logger.info("Same-name index: cache format changed — rebuilding all folders once")
        cache, meta = {}, {}
    mtimes: dict[str, float] = meta.get("mtimes") or {}

    subfolders = {e.name: Path(e.path) for e in os.scandir(root) if e.is_dir()}

    rescanned = 0
    for folder_name, folder_path in subfolders.items():
        mtime = _folder_tree_mtime(folder_path)
        if (
            folder_name in cache
            and folder_name != _TODAY_LABEL
            and mtimes.get(folder_name) == mtime
        ):
            continue
        cache[folder_name] = _scan_folder_for_pairs(folder_path, recursive=True)
        mtimes[folder_name] = mtime
        rescanned += 1

    for stale in set(cache) - set(subfolders):
        del cache[stale]
    mtimes = {k: v for k, v in mtimes.items() if k in subfolders}
    if rescanned:
        logger.info(f"Same-name index: rescanned {rescanned} folder(s)")

    merged: NameIndex = {}
    for folder_pairs in cache.values():
        for name, pairs in folder_pairs.items():
            merged.setdefault(name, []).extend((Path(f), Path(b)) for f, b in pairs)

    for name, pairs in _scan_folder_for_pairs(root).items():
        merged.setdefault(name, []).extend((Path(f), Path(b)) for f, b in pairs)

    cache[_CACHE_META_KEY] = {"version": _NAME_INDEX_CACHE_VERSION, "mtimes": mtimes}
    _save_name_index_cache(cache)
    return merged


def find_same_name_photo_pair(name: str, index: NameIndex) -> tuple[Path, Path] | None:
    """Pick one random complete photo pair for `name` from a prebuilt index.

    Pairs whose files are gone are dropped from the persisted index and skipped.
    """
    pairs = list(index.get(name) or [])
    existing: list[tuple[Path, Path]] = []
    for front, back in pairs:
        if _pair_files_exist(front, back):
            existing.append((front, back))
        else:
            prune_missing_photo_pair(front, back)
    return random.choice(existing) if existing else None


def find_same_name_pair_in_folder(name: str, folder: Path) -> tuple[Path, Path] | None:
    """Return one complete front/back pair for `name` in `folder`, if any.

    Prefers the unnumbered pair (`张三.jpg` / `张三1.jpg`) that get_output_paths
    writes; otherwise the first complete numbered pair.
    """
    if not name or name == "?" or not folder.is_dir():
        return None
    pairs = _scan_folder_for_pairs(folder).get(name) or []
    if not pairs:
        return None
    preferred: list[tuple[Path, Path]] = []
    others: list[tuple[Path, Path]] = []
    for front, back in pairs:
        front_p, back_p = Path(front), Path(back)
        if _split_name_suffix(front_p.stem) == (name, 0):
            preferred.append((front_p, back_p))
        else:
            others.append((front_p, back_p))
    chosen = preferred or others
    return chosen[0]


def find_same_name_pair_today_or_yesterday(
    *names: str,
) -> tuple[tuple[Path, Path], str] | None:
    """Look up a same-name pair in today's folder, then yesterday's only."""
    seen: set[str] = set()
    candidates: list[str] = []
    for name in names:
        if name and name != "?" and name not in seen:
            seen.add(name)
            candidates.append(name)
    for label, folder in (
        ("today", OUTPUT_DAILY),
        ("yesterday", OUTPUT_YESTERDAY),
    ):
        for name in candidates:
            pair = find_same_name_pair_in_folder(name, folder)
            if pair:
                return pair, label
    return None


def is_api_413_after_retry(reason: str) -> bool:
    return (
        reason.startswith("failed after retry: API upload failed:")
        and "413" in reason
    )


ID_VIEWER_FAIL_AFTER_RETRY = "failed after retry: could not open ID viewer page"
CONFIRM_ORDER_INFO = "请确认订单信息"


def should_run_no_id_fallback(reason: str) -> bool:
    """True for a genuine 'no id', or an ID-viewer miss treated the same way.

    Exact match only — reasons that merely start with "no id" (e.g.
    "no id, uploaded 贺雨菲 - to be replaced later" or "no id - retried 2 times")
    are carried through unchanged on --from-log.
    """
    return reason == "no id" or reason == ID_VIEWER_FAIL_AFTER_RETRY


def _is_recent_folder(path: Path, days: int = OLD_FOLDER_MIN_AGE_DAYS) -> bool:
    """True if `path` was created within the last `days` days (Windows ctime)."""
    try:
        created = datetime.fromtimestamp(path.stat().st_ctime)
    except OSError:
        return True
    return datetime.now() - created < timedelta(days=days)


def _history_key(front_path: Path) -> str:
    try:
        rel = Path(front_path).resolve().relative_to(Path(OUTPUT_DIR).resolve())
        return rel.as_posix()
    except ValueError:
        return Path(front_path).name


class PhotoUploadHistory:
    """Persisted per-pair website-upload counts and last-used timestamps."""

    def __init__(self, data: dict | None = None):
        self._data: dict[str, dict] = data if isinstance(data, dict) else {}

    @classmethod
    def load(cls) -> "PhotoUploadHistory":
        try:
            raw = json.loads(PHOTO_HISTORY_PATH.read_text(encoding="utf-8"))
        except (FileNotFoundError, json.JSONDecodeError):
            raw = {}
        return cls(raw if isinstance(raw, dict) else {})

    def save(self) -> None:
        tmp = PHOTO_HISTORY_PATH.with_suffix(".tmp")
        tmp.write_text(
            json.dumps(self._data, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        tmp.replace(PHOTO_HISTORY_PATH)

    def is_recent(self, front_path: Path, days: int = PLACEHOLDER_MIN_IDLE_DAYS) -> bool:
        rec = self._data.get(_history_key(front_path))
        if not rec:
            return False
        raw = rec.get("last_uploaded") or ""
        try:
            last = datetime.fromisoformat(raw)
        except ValueError:
            return False
        return datetime.now() - last < timedelta(days=days)

    async def record(self, front_path: Path) -> None:
        with _disk_index_lock:
            key = _history_key(front_path)
            rec = self._data.get(key) or {"count": 0, "last_uploaded": ""}
            rec["count"] = int(rec.get("count") or 0) + 1
            rec["last_uploaded"] = datetime.now().isoformat(timespec="seconds")
            self._data[key] = rec
            try:
                self.save()
            except OSError as exc:
                logger.warning(f"Could not save photo upload history: {exc}")

    def summary_line(self) -> str:
        if not self._data:
            return "Upload history: none yet"
        key, rec = max(
            self._data.items(),
            key=lambda kv: (int(kv[1].get("count") or 0), kv[1].get("last_uploaded") or ""),
        )
        return (
            f"Upload history: {len(self._data)} pair(s) tracked; "
            f"most used: {key} ×{rec.get('count', 0)} "
            f"(last {rec.get('last_uploaded', '?')})"
        )


_upload_history = PhotoUploadHistory()


def load_upload_history() -> PhotoUploadHistory:
    global _upload_history
    _upload_history = PhotoUploadHistory.load()
    return _upload_history


def _pair_files_exist(front_path: Path, back_path: Path) -> bool:
    return Path(front_path).is_file() and Path(back_path).is_file()


def _same_file(a: Path, b: Path) -> bool:
    try:
        return Path(a).resolve() == Path(b).resolve()
    except OSError:
        return Path(a) == Path(b)


def _prune_from_name_index_cache(front: Path, back: Path) -> bool:
    cache = _load_name_index_cache()
    changed = False
    for folder_name, folder_pairs in list(cache.items()):
        if folder_name == _CACHE_META_KEY or not isinstance(folder_pairs, dict):
            continue
        for name, pairs in list(folder_pairs.items()):
            kept = []
            for item in pairs:
                if not (isinstance(item, (list, tuple)) and len(item) == 2):
                    continue
                f, b = item
                if _same_file(Path(f), front) or _same_file(Path(b), back):
                    changed = True
                    continue
                kept.append([str(f), str(b)])
            if kept:
                folder_pairs[name] = kept
            else:
                del folder_pairs[name]
                changed = True
        if not folder_pairs:
            del cache[folder_name]
            changed = True
    if changed:
        try:
            _save_name_index_cache(cache)
        except OSError as exc:
            logger.warning(f"Could not save name index cache: {exc}")
    return changed


def _prune_from_live_name_index(front: Path, back: Path) -> None:
    for name, pairs in list(_live_name_index.items()):
        kept = [
            (f, b) for f, b in pairs
            if not (_same_file(Path(f), front) or _same_file(Path(b), back))
        ]
        if len(kept) == len(pairs):
            continue
        if kept:
            _live_name_index[name] = kept
        else:
            del _live_name_index[name]


def prune_missing_photo_pair(front_path: Path, back_path: Path) -> None:
    """Drop one gone pair from the persisted name index, live index, and history."""
    front, back = Path(front_path), Path(back_path)
    logger.info(f"  pruning missing photo pair from index: {_history_key(front)}")
    with _disk_index_lock:
        _prune_from_name_index_cache(front, back)
        _prune_from_live_name_index(front, back)
        key = _history_key(front)
        if key in _upload_history._data:
            del _upload_history._data[key]
            try:
                _upload_history.save()
            except OSError as exc:
                logger.warning(f"Could not save photo upload history: {exc}")


def build_old_photo_pool(root: str | Path = OUTPUT_DIR) -> list[tuple[Path, Path]]:
    """
    Complete photo pairs eligible as random 'no id' placeholders:
    files sitting directly in OUTPUT_DIR, plus pairs inside subfolders whose
    Windows creation time is at least OLD_FOLDER_MIN_AGE_DAYS ago.
    Buyer names longer than PLACEHOLDER_MAX_NAME_LEN characters are skipped.

    Call after build_name_index() so the on-disk cache is already fresh —
    old folders are read from that cache instead of being walked again.
    """
    root = Path(root)
    pairs: list[tuple[Path, Path]] = []
    if not root.is_dir():
        return pairs

    def add_short_name_pairs(by_name: dict[str, list]) -> None:
        # `name` is already split off the numeric suffix: 李小明.jpg / 李小明1.jpg
        # both count as 李小明 (3 chars), so they stay eligible.
        nonlocal skipped_recent
        for name, file_pairs in by_name.items():
            if len(name) > PLACEHOLDER_MAX_NAME_LEN:
                continue
            for f, b in file_pairs:
                front, back = Path(f), Path(b)
                if not _pair_files_exist(front, back):
                    prune_missing_photo_pair(front, back)
                    continue
                if _upload_history.is_recent(front):
                    skipped_recent += 1
                    continue
                pairs.append((front, back))

    skipped_recent = 0
    add_short_name_pairs(_scan_folder_for_pairs(root))

    cache = _load_name_index_cache()
    for folder_name, folder_pairs in cache.items():
        if folder_name == _CACHE_META_KEY:
            continue
        folder_path = root / folder_name
        if not folder_path.is_dir() or _is_recent_folder(folder_path):
            continue
        add_short_name_pairs(folder_pairs)
    if skipped_recent:
        logger.info(
            f"Placeholder pool skipped {skipped_recent} pair(s) used in the last "
            f"{PLACEHOLDER_MIN_IDLE_DAYS} days"
        )
    return pairs


def _pair_buyer_name(front_path: Path) -> str:
    split = _split_name_suffix(front_path.stem)
    return split[0] if split else front_path.stem


def _pair_source_folder(front_path: Path) -> str:
    """Immediate subfolder under OUTPUT_DIR, or '' if the file sits in OUTPUT_DIR."""
    try:
        rel = Path(front_path).resolve().relative_to(Path(OUTPUT_DIR).resolve())
    except ValueError:
        return Path(front_path).parent.name
    if len(rel.parts) <= 1:
        return ""
    return rel.parts[0]


def _placeholder_upload_label(front_path: Path) -> str:
    """e.g. '朱俊峰(2026-04-23)' or '朱俊峰' for a root-level file."""
    name = _pair_buyer_name(front_path)
    folder = _pair_source_folder(front_path)
    return f"{name}({folder})" if folder else name


def _pair_log_filename(front_path: Path) -> str:
    try:
        return str(front_path.relative_to(OUTPUT_DIR))
    except ValueError:
        return front_path.name


class RandomPlaceholderPool:
    """Thread-safe bag of old photo pairs; each pair is used at most once per run."""

    def __init__(self, pairs: list[tuple[Path, Path]]):
        self._available = list(pairs)
        self._failed: list[tuple[str, str]] = []  # (filename, error)
        self._lock = asyncio.Lock()

    def __len__(self) -> int:
        return len(self._available)

    async def take(self) -> tuple[Path, Path] | None:
        async with self._lock:
            if not self._available:
                return None
            idx = random.randrange(len(self._available))
            return self._available.pop(idx)

    async def record_failure(self, pair: tuple[Path, Path], error: str) -> None:
        async with self._lock:
            self._failed.append((_pair_log_filename(pair[0]), error or ""))

    def failed_lines(self) -> list[str]:
        lines = []
        for filename, error in self._failed:
            msg = f"{filename} has been tried and reported error"
            if error:
                msg += f": {error}"
            lines.append(msg)
        return lines


def prepare_photo_lookups() -> tuple[NameIndex, RandomPlaceholderPool]:
    global _live_name_index
    load_upload_history()
    logger.info(_upload_history.summary_line())
    name_index = build_name_index()
    _live_name_index = name_index
    logger.info(f"Same-name index: {len(name_index)} name(s) with a usable photo pair")
    placeholder_pool = RandomPlaceholderPool(build_old_photo_pool())
    logger.info(f"Placeholder pool: {len(placeholder_pool)} old photo pair(s)")
    return name_index, placeholder_pool


# ── New-tab helpers ───────────────────────────────────────────────────────────

async def find_content_frame(page, selector: str, timeout_ms: int = 5_000):
    for scan in range(2):
        try:
            await page.locator(selector).first.wait_for(state="attached", timeout=timeout_ms)
            return page
        except Exception:
            pass
        for frame in page.frames:
            if frame == page.main_frame:
                continue
            try:
                await frame.locator(selector).first.wait_for(state="attached", timeout=timeout_ms)
                return frame
            except Exception:
                continue
        if scan == 0:
            await asyncio.sleep(3.0)
    logger.warning(
        f"  '{selector}' not found in page or any of {len(page.frames)} frame(s) — using page"
    )
    return page


async def open_new_tab(ctx, page, selector: str):
    for attempt in range(3):
        new_tab = None
        url_before = page.url
        try:
            async with _new_tab_lock:
                pages_before = set(ctx.pages)
                await human_click(page.locator(selector).first, page, timeout=15_000)
                # Poll up to 10 s for a new tab
                for _ in range(100):
                    new_pages = set(ctx.pages) - pages_before
                    if new_pages:
                        new_tab = next(iter(new_pages))
                        break
                    await asyncio.sleep(0.1)

                if not new_tab:
                    # Taobao may have navigated in the same tab instead of opening a new one
                    await asyncio.sleep(0.5)
                    if page.url != url_before:
                        logger.info(f"  Link navigated same tab → {page.url[:80]}")
                        new_tab = page  # treat current page as id_page; caller must NOT close it

            if not new_tab:
                logger.warning(
                    f"  No new tab appeared (attempt {attempt + 1}/3) — "
                    f"pages in ctx: {len(ctx.pages)}, page url: {page.url[:60]}"
                )
                await human_sleep(1.5, 3.0)
                continue

            if new_tab is not page:
                logger.info(f"  New tab opened: {new_tab.url[:80]}")
                try:
                    await new_tab.wait_for_load_state("load", timeout=PAGE_TIMEOUT)
                except PlaywrightTimeout:
                    logger.warning("  Tab load timed out — continuing anyway")
            return new_tab

        except Exception as exc:
            logger.warning(f"  Open-tab attempt {attempt + 1}/3 failed: {str(exc)[:140]}")
            if attempt < 2:
                await human_sleep(1.5, 3.0)

    logger.error(f"  Failed to open new tab after 3 attempts ({selector})")
    return None


async def capture_image(ctx, content, selector: str, id_page) -> bytes | None:
    image_future: asyncio.Future[bytes] = asyncio.get_running_loop().create_future()

    async def on_page_response(response):
        ct = response.headers.get("content-type", "")
        if ct.startswith("image/jpeg") and not image_future.done():
            try:
                body = await response.body()
                if len(body) >= 20_000 and not image_future.done():
                    image_future.set_result(body)
            except Exception:
                pass

    id_page.on("response", on_page_response)
    new_tab = None

    try:
        async with _new_tab_lock:
            pages_before = set(ctx.pages)
            await human_click(content.locator(selector).first, id_page, timeout=15_000)
            # Poll up to 3 s; a timeout here just means the image loads inline (Mode B)
            new_tab = None
            for _ in range(30):
                new_pages = set(ctx.pages) - pages_before
                if new_pages:
                    new_tab = next(iter(new_pages))
                    break
                await asyncio.sleep(0.1)

        if new_tab:
            async def on_tab_response(response):
                ct = response.headers.get("content-type", "")
                if ct.startswith("image/") and not image_future.done():
                    try:
                        body = await response.body()
                        if len(body) >= 20_000 and not image_future.done():
                            image_future.set_result(body)
                    except Exception:
                        pass
            new_tab.on("response", on_tab_response)
            try:
                await new_tab.wait_for_load_state("load", timeout=PAGE_TIMEOUT)
            except PlaywrightTimeout:
                pass
        else:
            await human_sleep(3.5, 5.5)

        try:
            body = await asyncio.wait_for(asyncio.shield(image_future), timeout=4.0)
            return body
        except asyncio.TimeoutError:
            logger.warning("    Response interceptor: no image yet, trying img src…")

        img_targets = [new_tab] if new_tab else ([content, id_page] if content is not id_page else [id_page])
        for tgt in img_targets:
            try:
                img_el = tgt.locator("img").first
                if await img_el.count() > 0:
                    src = await img_el.get_attribute("src")
                    if src:
                        result = await id_page.evaluate(
                            """async (url) => {
                                const r = await fetch(url, {credentials: 'include'});
                                const ab = await r.arrayBuffer();
                                return Array.from(new Uint8Array(ab));
                            }""",
                            src,
                        )
                        result_bytes = bytes(result)
                        if len(result_bytes) >= 20_000:
                            return result_bytes
            except Exception:
                continue

        for tgt in img_targets:
            try:
                img_el = tgt.locator("img").first
                if await img_el.count() > 0:
                    return await img_el.screenshot()
            except Exception:
                continue

        return None

    finally:
        id_page.remove_listener("response", on_page_response)
        if new_tab:
            try:
                await new_tab.close()
            except Exception:
                pass


# ── WMS API upload ────────────────────────────────────────────────────────────

def _make_nonce() -> str:
    return "".join(random.choices(string.ascii_lowercase + string.digits, k=11))


def _sign(consignor: str, token: str, ts: str, nonce: str, body_json: str) -> str:
    combined = consignor + token + ts + nonce + body_json
    return hashlib.md5("".join(sorted(combined)).encode("utf-8")).hexdigest().upper()


def upload_idcard(
    tracking_num: str,
    name: str,
    mobile: str,
    idcard_code: str,
    validity_period: str,
    face_bytes: bytes,
    back_bytes: bytes,
) -> tuple[bool, str]:
    """Synchronous API call — run via run_in_executor from async code."""
    payload = {
        "fullName":          name,
        "idCardCode":        idcard_code,
        "positiveServerUrl": base64.b64encode(face_bytes).decode("ascii"),
        "negativeServerUrl": base64.b64encode(back_bytes).decode("ascii"),
        "validityPeriod":    validity_period,
        "mobile":            mobile,
        "wayBillCode":       tracking_num,
    }
    body_json = json.dumps(payload, ensure_ascii=False, separators=(",", ":"))
    ts    = str(int(time.time() * 1000))
    nonce = _make_nonce()
    headers = {
        "Content-Type":  "application/json",
        "apiType":       "consignor",
        "consignorCode": API_CONSIGNOR,
        "token":         API_TOKEN,
        "timestamp":     ts,
        "nonce":         nonce,
        "signature":     _sign(API_CONSIGNOR, API_TOKEN, ts, nonce, body_json),
    }
    try:
        resp = _sync_requests.post(
            f"{API_BASE}/api/Open/IdcardAdd",
            data=body_json.encode("utf-8"),
            headers=headers,
            timeout=30,
        )
    except Exception as exc:
        return False, f"HTTP request failed: {exc}"

    raw = resp.content
    try:
        parsed = json.loads(raw.decode("gbk"))
        return parsed.get("result", False), parsed.get("msg", "unknown")
    except Exception:
        # Server returned non-JSON — surface the status code and raw body
        preview = raw[:200].decode("utf-8", errors="replace").strip()
        return False, f"HTTP {resp.status_code}, non-JSON response: {preview!r}"


# ── Same-name-match website upload ────────────────────────────────────────────
# Fallback for buyers who never completed Taobao real-name verification ("no id"):
# if we already have a front/back photo pair on file for the exact same name from
# a previous order, upload it through auodexpress.com's public OCR wizard instead
# of the signed WMS API (which requires an ID number we don't have from a photo
# alone). One attempt only — any failure gives up on that waybill.

async def wait_for_step_transition(
    page, success_selector: str, timeout_s: float = 45.0
) -> tuple[bool, str]:
    """Poll until either `success_selector` appears or an error toast shows up."""
    deadline = time.monotonic() + timeout_s
    success_loc = page.locator(success_selector)
    error_loc = page.locator(UPLOAD_SELECTORS["error_toast"])
    while time.monotonic() < deadline:
        if await success_loc.count() > 0:
            return True, ""
        if await error_loc.count() > 0:
            text = (await error_loc.first.text_content() or "").strip()
            if text:
                return False, text
        await asyncio.sleep(0.2)
    return False, "timeout waiting for page response"


_UPLOAD_API_MARKERS = ("/api/auth/getToken", "IdCardDistinguishByUrl", "/addIdCard")


async def _note_upload_api_response(response, notes: list[str]) -> None:
    """Record status + server message of the wizard's API calls (never the token itself)."""
    url = response.url
    marker = next((m for m in _UPLOAD_API_MARKERS if m in url), None)
    if marker is None:
        return
    note = f"{marker.strip('/').split('/')[-1]} HTTP {response.status}"
    try:
        data = await response.json()
        if isinstance(data, dict):
            data = {k.lower(): v for k, v in data.items()}
            if marker == "/api/auth/getToken":
                note += " (token received)" if data.get("data") else " (no token returned)"
            else:
                if data.get("result") is not None:
                    note += f" result={data.get('result')}"
                msg = data.get("msg") or data.get("message") or data.get("exceptionmessage")
                if msg:
                    note += f" msg={re.sub(r'<[^>]+>', '', str(msg))[:120]}"
    except Exception:
        pass
    notes.append(note)


async def upload_via_website(
    ctx, waybill: str, front_path: Path, back_path: Path
) -> tuple[bool, str]:
    """
    Drive the auodexpress.com "身份证上传" wizard end to end for one waybill.
    Runs one at a time (single tab) regardless of caller concurrency.
    """
    if not _pair_files_exist(front_path, back_path):
        prune_missing_photo_pair(front_path, back_path)
        return False, "photo file missing"

    async with _website_upload_lock:
        page = await ctx.new_page()
        page.set_default_timeout(PAGE_TIMEOUT)
        api_notes: list[str] = []
        page.on("response", lambda r: asyncio.ensure_future(_note_upload_api_response(r, api_notes)))

        def with_api(reason: str) -> str:
            if "#/login" in page.url:
                reason += " [redirected to login page]"
            return reason + (f" [{'; '.join(api_notes)}]" if api_notes else "")

        try:
            # The site embeds its OSS upload key in app~user.*.js and has rotated
            # the key without renaming the file, so a cached copy uploads with a
            # dead key (403 InvalidAccessKeyId → "网络超时请检查网络后重试").
            # Always fetch the wizard's scripts fresh.
            cdp = await ctx.new_cdp_session(page)
            await cdp.send("Network.enable")
            await cdp.send("Network.setCacheDisabled", {"cacheDisabled": True})
            await page.goto(UPLOAD_WEBSITE_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
            await page.wait_for_selector(
                UPLOAD_SELECTORS["ocr_button"], state="visible", timeout=PAGE_TIMEOUT
            )

            file_inputs = page.locator(UPLOAD_SELECTORS["front_input"])
            await file_inputs.nth(0).set_input_files(str(front_path))
            await human_sleep(1.0, 1.8)
            await file_inputs.nth(1).set_input_files(str(back_path))
            await human_sleep(1.0, 1.8)

            await human_click(page.locator(UPLOAD_SELECTORS["ocr_button"]).first, page)
            ok, reason = await wait_for_step_transition(page, UPLOAD_SELECTORS["step2_visible"])
            if not ok:
                return False, with_api(f"OCR step failed: {reason}")

            waybill_input = page.locator(UPLOAD_SELECTORS["waybill_input"]).first
            await waybill_input.wait_for(state="visible", timeout=ELEMENT_TIMEOUT)
            await waybill_input.click()
            await page.keyboard.press("Control+a")
            await human_sleep(0.1, 0.25)
            await waybill_input.type(waybill, delay=random.randint(60, 140))
            await human_sleep(0.3, 0.7)

            await human_click(page.locator(UPLOAD_SELECTORS["submit_button"]).first, page)
            ok, reason = await wait_for_step_transition(page, UPLOAD_SELECTORS["step3_visible"])
            if not ok:
                return False, with_api(f"submit step failed: {reason}")

            try:
                await _upload_history.record(front_path)
            except Exception as exc:
                logger.warning(f"Could not record photo upload history: {exc}")
            return True, ""

        except Exception as exc:
            if not _pair_files_exist(front_path, back_path):
                prune_missing_photo_pair(front_path, back_path)
                return False, "photo file missing"
            return False, with_api(f"error: {str(exc)[:160]}")
        finally:
            await page.close()


async def try_random_placeholder_upload(
    ctx,
    waybill: str,
    original_name: str,
    pool: RandomPlaceholderPool,
    err_log,
    uploads: list[tuple[str, str]],
    reason: str = "no id",
) -> bool:
    """
    Upload a random old photo pair as a placeholder for a 'no id' (or
    '请确认订单信息') waybill. `reason` prefixes the log lines.
    First attempt plus RANDOM_PLACEHOLDER_MAX_RETRIES different pairs.
    Per-attempt failures are held until the end of the run.
    """
    max_attempts = 1 + RANDOM_PLACEHOLDER_MAX_RETRIES
    attempts = 0
    for _ in range(max_attempts):
        pair = await pool.take()
        if pair is None:
            break
        attempts += 1
        front_path, back_path = pair
        label = _placeholder_upload_label(front_path)
        logger.info(
            f"  {waybill}\t{original_name}\t{reason}, trying placeholder {label}"
        )
        ok, up_reason = await upload_via_website(ctx, waybill, front_path, back_path)
        if ok:
            write_match_note(
                err_log,
                waybill,
                original_name,
                f"{reason}, uploaded {label} - to be replaced later",
            )
            uploads.append((waybill, original_name))
            return True
        await pool.record_failure(pair, up_reason)
        write_upload_error_detail(err_log, f"{waybill} placeholder {label}: {up_reason}")
        await human_sleep(0.4, 1.2)

    if attempts == 0:
        write_error(err_log, waybill, original_name, reason)
    else:
        write_error(
            err_log, waybill, original_name, f"{reason} - retried {attempts - 1} times"
        )
    return False


async def handle_no_id(
    ctx,
    waybill: str,
    name: str,
    name_index: NameIndex,
    pool: RandomPlaceholderPool,
    err_log,
    uploads: list[tuple[str, str]],
    reason: str = "no id",
) -> bool:
    """
    Same-name website upload if a pair exists for `name`; otherwise a random
    old-pair placeholder. Returns True if some website upload succeeded.
    `reason` is the original failure ('no id' or '请确认订单信息'); anything
    other than 'no id' is prefixed onto the same-name log lines.
    """
    prefix = "" if reason == "no id" else f"{reason}, "
    if name != "?":
        pair = find_same_name_photo_pair(name, name_index)
        if pair:
            logger.info(f"  {waybill}\t{name}\t{prefix}found a same name match")
            front_path, back_path = pair
            max_attempts = 1 + SAME_NAME_MAX_RETRIES
            for attempt in range(1, max_attempts + 1):
                ok, up_reason = await upload_via_website(ctx, waybill, front_path, back_path)
                if ok:
                    write_match_note(
                        err_log, waybill, name,
                        f"{prefix}same name match uploaded successfully",
                    )
                    uploads.append((waybill, name))
                    return True
                write_upload_error_detail(
                    err_log,
                    f"{front_path.name} (attempt {attempt}/{max_attempts}): {up_reason}",
                )
                if attempt < max_attempts:
                    logger.info(f"  {waybill}\t{name}\tsame name upload failed — retrying same pair…")
                    await human_sleep(1.5, 3.0)
            write_error(
                err_log, waybill, name,
                f"{prefix}same name match fail to upload - retried {SAME_NAME_MAX_RETRIES} times",
            )
            return False

    return await try_random_placeholder_upload(
        ctx, waybill, name, pool, err_log, uploads, reason
    )


async def try_website_upload_today_or_yesterday(
    ctx, waybill: str, display_name: str
) -> bool:
    """
    HTTP 413 fallback: the REST API rejected the payload, but the public
    website wizard often accepts the same photos. Use today's same-name pair
    if present, otherwise yesterday's only. One website attempt; the caller
    must not write a log line on success.
    """
    saved_name = _last_saved_id_names.get(waybill, "")
    found = find_same_name_pair_today_or_yesterday(saved_name, display_name)
    if not found:
        logger.info(
            f"  {waybill}\t{display_name}\t413 fallback: no same-name pair in today/yesterday"
        )
        return False
    (front_path, back_path), source = found
    logger.info(
        f"  {waybill}\t{display_name}\t413 fallback: uploading {front_path.name} via website ({source})"
    )
    ok, up_reason = await upload_via_website(ctx, waybill, front_path, back_path)
    if ok:
        logger.info(f"  {waybill}\t{display_name}\t413 fallback uploaded via website")
        return True
    logger.info(
        f"  {waybill}\t{display_name}\t413 fallback website upload failed: {up_reason}"
    )
    return False


# ── Error logging ─────────────────────────────────────────────────────────────

def is_successful_upload_note(reason: str) -> bool:
    """True for log reasons that mean a waybill did get an ID uploaded.

    Also matches the '请确认订单信息, …' prefixed variants.
    """
    if reason.endswith("same name match uploaded successfully"):
        return True
    if reason.endswith("found a same name match"):
        return True
    return ", uploaded " in reason and reason.endswith("to be replaced later")


# Every waybill that ends this run with nothing uploaded (one entry per
# write_error call) — listed in the end-of-run summary.
_run_failures: list[tuple[str, str, str]] = []


def write_error(err_log, tracking_num: str, name: str, reason: str) -> None:
    """Unsuccessful waybill — `**`-prefixed so it stands out from upload notes."""
    tracking_num = tracking_num.lstrip("*").strip()
    _run_failures.append((tracking_num, name, reason))
    line = f"**{tracking_num}\t{name}\t{reason}"
    logger.warning(f"  SKIP  {line}")
    err_log.write(line + "\n")
    err_log.flush()


def write_match_note(err_log, tracking_num: str, name: str, note: str) -> None:
    """Informational / successful-upload log line (not a skip)."""
    tracking_num = tracking_num.lstrip("*").strip()
    line = f"{tracking_num}\t{name}\t{note}"
    logger.info(f"  {line}")
    err_log.write(line + "\n")
    err_log.flush()


def write_upload_error_detail(err_log, detail: str) -> None:
    """Website-upload failure reason, written as it happens (no tabs, so
    --from-log parsing ignores it)."""
    line = "    upload error: " + detail.replace("\t", " ")
    logger.warning(line)
    err_log.write(line + "\n")
    err_log.flush()


def write_placeholder_failure_summary(err_log, pool: "RandomPlaceholderPool") -> None:
    """Append end-of-run notes for placeholder pairs that failed to upload."""
    lines = pool.failed_lines()
    if not lines:
        return
    logger.info("Placeholder upload errors:")
    for line in lines:
        marked = line if line.startswith("**") else f"** {line}"
        logger.warning(f"  SKIP  {marked}")
        err_log.write(marked + "\n")
    err_log.flush()


def write_run_summary(err_log, results: list[bool]) -> None:
    """Append the final success/failure counts and the list of waybills that
    ended with nothing uploaded. Uses spaces, not tabs, so --from-log never
    re-parses these lines as waybill entries."""
    ok_count = sum(results)
    fail_count = len(results) - ok_count
    lines = [
        "",
        f"=== 本次汇总：共 {len(results)} 单 · 成功 {ok_count} 单 · 失败 {fail_count} 单 ===",
    ]
    if _run_failures:
        lines.append("最终失败（没有上传任何证件）：")
        width = max(len(wb) for wb, _, _ in _run_failures)
        for waybill, name, reason in _run_failures:
            lines.append(f"  {waybill.ljust(width)}  {name}  （{reason}）")
    else:
        lines.append("最终失败：无")
    text = "\n".join(lines)
    for line in lines:
        logger.info(line)
    err_log.write(text + "\n")
    err_log.flush()


def format_duplicate_name_summary(uploads: list[tuple[str, str]]) -> str:
    """Build a summary of uploaded names that appear on more than one waybill."""
    by_name: dict[str, list[str]] = {}
    for waybill, name in uploads:
        by_name.setdefault(name, []).append(waybill)
    dups = [(name, wbs) for name, wbs in by_name.items() if len(wbs) > 1]
    if not dups:
        return "No duplicated names among uploaded waybills."
    dups.sort(key=lambda item: (-len(item[1]), item[0]))
    lines = ["Duplicated names:"]
    for name, wbs in dups:
        lines.append(f"  {name}  ×{len(wbs)}")
        for wb in wbs:
            lines.append(f"    {wb}")
    return "\n".join(lines)


# ── Balloon reveal helper ─────────────────────────────────────────────────────

async def reveal_field(content, icon_selector: str, id_page, label: str) -> str:
    """
    Click the eye icon for `label`, read the balloon text, then dismiss.
    Retries up to 3×. Returns the revealed text, or "" on failure.
    """
    value = ""
    for attempt in range(3):
        try:
            await human_click(content.locator(icon_selector).first, id_page)
            value = (
                await content.locator(SELECTORS["balloon_text"]).text_content(timeout=8_000) or ""
            ).strip()
        except Exception:
            pass
        if value:
            break
        if attempt < 2:
            logger.warning(f"  {label} balloon didn't appear, retrying ({attempt + 2}/3)…")
            await human_sleep(1.2, 2.5)

    # Dismiss balloon so the next icon click works cleanly
    try:
        await id_page.keyboard.press("Escape")
        await human_sleep(0.3, 0.6)
    except Exception:
        pass

    return value


async def wait_for_search_result(
    page, waybill: str, old_count: int, old_href: str | None
) -> None:
    """
    The sold page is a SPA — clicking 搜索订单 does not navigate, so
    wait_for_load_state('load') can return immediately while the default
    order list is still showing.

    Do not wait for the JR waybill in page text: the list usually shows
    buyer name / courier tracking only, so that wait never completes.
    Instead wait until the ID-link list has actually changed from the
    pre-search snapshot (a unique waybill search should leave 0 or 1).
    """
    links = page.locator(SELECTORS["view_id_link"])
    no_id = page.locator("text=请联系消费者完成实名认证")
    deadline = time.monotonic() + PAGE_TIMEOUT / 1000
    stable_since: float | None = None
    last_seen: tuple[int, str | None] | None = None

    while time.monotonic() < deadline:
        if await no_id.count() > 0:
            return

        count = await links.count()
        href = await links.first.get_attribute("href") if count else None
        changed = count != old_count or href != old_href
        snapshot = (count, href)

        if count <= 1 and changed:
            if last_seen != snapshot:
                last_seen = snapshot
                stable_since = time.monotonic()
            elif stable_since is not None and time.monotonic() - stable_since >= 0.4:
                return
        else:
            last_seen = None
            stable_since = None

        await asyncio.sleep(0.15)

    raise PlaywrightTimeout(
        f"Timeout {PAGE_TIMEOUT}ms exceeded waiting for search results ({waybill})"
    )


# ── Per-order workflow ────────────────────────────────────────────────────────

async def process_one(
    page, tracking_num: str, phones_map: dict
) -> tuple[bool | None, str]:
    """
    Returns (result, reason):
        (True,  uploaded_name) — success
        (False, reason)        — non-retryable skip (no id, already exists)
        (None,  reason)        — retryable failure
    Never writes to the error log — that is the worker's responsibility.
    """
    ctx = page.context
    effective_num, phones_entry = resolve_waybill(tracking_num, phones_map)
    display_name = phones_entry.get("name", "?")
    mobile       = phones_entry.get("mobile", "")
    if effective_num != tracking_num:
        logger.info(f"  waybill : {tracking_num} → {effective_num} (using phones.txt)")

    try:
        # 1 ── Search ────────────────────────────────────────────────────────
        await page.goto(ORDER_SEARCH_URL, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT)
        await page.wait_for_selector(
            SELECTORS["search_input"], state="visible", timeout=PAGE_TIMEOUT
        )
        await page.click(SELECTORS["search_input"])
        await page.keyboard.press("Control+a")
        await human_sleep(0.1, 0.25)
        await page.type(SELECTORS["search_input"], effective_num, delay=random.randint(60, 140))
        await human_sleep(0.3, 0.7)
        id_links = page.locator(SELECTORS["view_id_link"])
        old_id_count = await id_links.count()
        old_id_href = await id_links.first.get_attribute("href") if old_id_count else None
        await human_click(page.locator(SELECTORS["search_button"]).first, page)
        await page.wait_for_load_state("load", timeout=PAGE_TIMEOUT)
        await wait_for_search_result(page, effective_num, old_id_count, old_id_href)
        await human_sleep(1.2, 2.5)

        # 2 ── Check results ─────────────────────────────────────────────────
        id_link_loc = page.locator(SELECTORS["view_id_link"])
        if await id_link_loc.count() == 0:
            if await page.locator("text=请联系消费者完成实名认证").count() > 0:
                return False, "no id"
            return False, CONFIRM_ORDER_INFO

        # 3 ── Open ID viewer page (Tab 1) ───────────────────────────────────
        id_page = await open_new_tab(ctx, page, SELECTORS["view_id_link"])
        if not id_page:
            return None, "could not open ID viewer page"

        try:
            await human_sleep(1.2, 2.2)
            content = await find_content_frame(id_page, SELECTORS["reveal_name_icon"])

            # 4 ── Reveal buyer name ──────────────────────────────────────────
            idcard_name = await reveal_field(
                content, SELECTORS["reveal_name_icon"], id_page, "name"
            )
            if not idcard_name:
                return None, "failed to reveal name on ID page"
            if display_name != "?" and idcard_name != display_name:
                logger.warning(
                    f"  NAME MISMATCH  phones.txt={display_name!r}  id_page={idcard_name!r}"
                    f"  — using id_page name for upload"
                )
            logger.info(f"  name    : {idcard_name}")

            # 5 ── Reveal ID card number ──────────────────────────────────────
            idcard_code = await reveal_field(
                content, SELECTORS["reveal_idcard_icon"], id_page, "ID number"
            )
            if not idcard_code:
                return None, "failed to reveal ID card number"
            logger.info(f"  id code : {idcard_code}")

            # 6 ── Get validity period ────────────────────────────────────────
            validity_raw = ""
            try:
                row = content.locator(SELECTORS["validity_period_row"])
                if await row.count() > 0:
                    row_text = (await row.inner_text(timeout=5_000) or "").strip()
                    validity_raw = re.sub(r"^有效期\s*", "", row_text).strip()
            except Exception as exc:
                logger.debug(f"  validity period direct read failed: {exc}")

            validity_period = parse_validity_end_date(validity_raw) if validity_raw else ""
            if not validity_period:
                return None, "failed to read validity period"
            logger.info(f"  validity: {validity_period}  (raw: {validity_raw!r})")

            # 7 ── Resolve output paths ───────────────────────────────────────
            front_path, back_path = await get_output_paths_async(idcard_name)

            # 8 ── Face image ─────────────────────────────────────────────────
            id_viewer_url = id_page.url
            face_bytes = await capture_image(
                ctx, content, SELECTORS["face_id_icon"], id_page
            )
            if face_bytes:
                front_path.write_bytes(face_bytes)
                logger.info(f"  face    → {front_path.name}")
            else:
                return None, "face image not captured"

            # 9 ── Back image ─────────────────────────────────────────────────
            await human_sleep(1.2, 2.5)
            if id_page.url != id_viewer_url:
                logger.info("  Page navigated during face capture — returning to ID viewer…")
                try:
                    await id_page.goto(
                        id_viewer_url, wait_until="domcontentloaded", timeout=PAGE_TIMEOUT
                    )
                except Exception as exc:
                    logger.warning(f"  Could not return to ID viewer: {exc}")
            content = await find_content_frame(id_page, SELECTORS["back_id_icon"], timeout_ms=8_000)
            back_bytes = await capture_image(
                ctx, content, SELECTORS["back_id_icon"], id_page
            )
            if back_bytes:
                back_path.write_bytes(back_bytes)
                logger.info(f"  back    → {back_path.name}")
            else:
                return None, "back image not captured"

            _last_saved_id_names[effective_num] = idcard_name
            _last_saved_id_names[tracking_num] = idcard_name

            # 10 ── Upload to WMS API ─────────────────────────────────────────
            if not mobile:
                return None, "no mobile in phones.txt"

            ok, msg = await asyncio.get_running_loop().run_in_executor(
                None,
                lambda: upload_idcard(
                    effective_num, idcard_name, mobile,
                    idcard_code, validity_period,
                    face_bytes, back_bytes,
                ),
            )
            if ok:
                logger.info(f"  API     : uploaded OK")
                return True, idcard_name
            # 535 = ID already exists — non-retryable
            non_retryable = "已存在" in (msg or "") or "535" in (msg or "")
            return (False if non_retryable else None), f"API upload failed: {msg}"

        finally:
            if id_page is not page:
                await id_page.close()

    except PlaywrightTimeout as exc:
        return None, f"timeout: {str(exc)[:120]}"
    except Exception as exc:
        return None, f"error: {str(exc)[:120]}"


# ── Worker ────────────────────────────────────────────────────────────────────

async def worker(
    ctx, queue: asyncio.Queue, err_log, results: list, phones_map: dict,
    uploads: list[tuple[str, str]], name_index: NameIndex,
    placeholder_pool: RandomPlaceholderPool,
) -> None:
    page = await ctx.new_page()
    page.set_default_timeout(PAGE_TIMEOUT)
    try:
        while True:
            try:
                idx, total, num = queue.get_nowait()
            except asyncio.QueueEmpty:
                break
            waybill, phones_entry = resolve_waybill(num, phones_map)
            display_name = phones_entry.get("name", "?")
            if waybill != num:
                logger.info(f"[{idx}/{total}]  {waybill}  ({display_name})  [input: {num}]")
            else:
                logger.info(f"[{idx}/{total}]  {waybill}  ({display_name})")

            result, reason = await process_one(page, waybill, phones_map)
            if result is None:
                logger.info(f"  retrying in 2 s…")
                await human_sleep(1.5, 3.0)
                result, reason = await process_one(page, waybill, phones_map)
                if result is None:
                    reason = f"failed after retry: {reason}"

            # "no id" fallback (also used when the ID viewer tab never opened):
            # same-name pair via the website wizard, or else a random old pair.
            if should_run_no_id_fallback(reason):
                ok = await handle_no_id(
                    ctx, waybill, display_name, name_index,
                    placeholder_pool, err_log, uploads,
                )
                results.append(ok)
                await human_sleep(0.4, 1.2)
                continue

            # "请确认订单信息": log it, then still try same-name / random placeholder.
            if reason == CONFIRM_ORDER_INFO:
                logger.warning(f"  {waybill}\t{display_name}\t{CONFIRM_ORDER_INFO} — trying upload anyway")
                ok = await handle_no_id(
                    ctx, waybill, display_name, name_index,
                    placeholder_pool, err_log, uploads, reason=CONFIRM_ORDER_INFO,
                )
                results.append(ok)
                await human_sleep(0.4, 1.2)
                continue

            # HTTP 413: REST API rejected the payload; website upload often works.
            if is_api_413_after_retry(reason):
                ok = await try_website_upload_today_or_yesterday(
                    ctx, waybill, display_name
                )
                if ok:
                    results.append(True)
                else:
                    write_error(err_log, waybill, display_name, reason)
                    results.append(False)
                await human_sleep(0.4, 1.2)
                continue

            # One log entry per waybill, written only on failure
            if result is True:
                uploads.append((waybill, reason))
            else:
                write_error(err_log, waybill, display_name, reason)

            results.append(result is True)
            await human_sleep(0.4, 1.2)
    finally:
        await page.close()


# ── Replay mode (--from-log) ──────────────────────────────────────────────────

async def run_from_log(log_path: Path) -> None:
    """
    Replay a previous run's log file: retry 'no id' / ID-viewer-fail via
    same-name then placeholder, and retry HTTP 413 lines via today's (then
    yesterday's) same-name website upload. No Taobao search. Every other
    reason is carried over unchanged into a new log file.
    """
    entries = parse_log_file(log_path)
    if not entries:
        logger.error(f"No parseable waybill/name/reason lines found in {log_path}")
        return

    no_id_entries = [
        (wb, name) for wb, name, reason in entries if should_run_no_id_fallback(reason)
    ]
    http_413_entries = [
        (wb, name, reason) for wb, name, reason in entries if is_api_413_after_retry(reason)
    ]
    other_entries = [
        (wb, name, reason) for wb, name, reason in entries
        if not should_run_no_id_fallback(reason) and not is_api_413_after_retry(reason)
    ]
    logger.info(
        f"Loaded {len(entries)} entries from {log_path} — "
        f"{len(no_id_entries)} 'no id' / ID-viewer-fail, "
        f"{len(http_413_entries)} HTTP 413, "
        f"{len(other_entries)} other entries carried over unchanged"
    )

    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)
    CHROME_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    logger.info("Launching browser…")

    async with async_playwright() as p:
        ctx = await p.chromium.launch_persistent_context(
            user_data_dir=str(CHROME_PROFILE_DIR),
            headless=False,
            viewport={"width": 1920, "height": 1080},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/132.0.0.0 Safari/537.36"
            ),
            args=[
                "--window-size=1920,1080",
                "--no-first-run",
                "--no-default-browser-check",
                "--disable-blink-features=AutomationControlled",
                "--disable-infobars",
            ],
        )

        name_index, placeholder_pool = prepare_photo_lookups()

        uploads: list[tuple[str, str]] = []
        results: list[bool] = []
        with open(LOG_PATH, "a", encoding="utf-8") as err_log:
            err_log.write(f"\n=== Replay run started {datetime.now()}  (source: {log_path}) ===\n")

            for waybill, name, reason in other_entries:
                if is_successful_upload_note(reason):
                    write_match_note(err_log, waybill, name, reason)
                    results.append(True)
                else:
                    write_error(err_log, waybill, name, reason)
                    results.append(False)

            for idx, (waybill, name) in enumerate(no_id_entries, 1):
                logger.info(f"[{idx}/{len(no_id_entries)}]  {waybill}  ({name})")
                ok = await handle_no_id(
                    ctx, waybill, name, name_index, placeholder_pool, err_log, uploads
                )
                results.append(ok)
                await human_sleep(0.4, 1.2)

            for idx, (waybill, name, reason) in enumerate(http_413_entries, 1):
                logger.info(f"[413 {idx}/{len(http_413_entries)}]  {waybill}  ({name})")
                ok = await try_website_upload_today_or_yesterday(ctx, waybill, name)
                if ok:
                    results.append(True)
                else:
                    write_error(err_log, waybill, name, reason)
                    results.append(False)
                await human_sleep(0.4, 1.2)

            summary = format_duplicate_name_summary(uploads)
            for line in summary.splitlines():
                logger.info(line)
            err_log.write(summary + "\n")
            write_placeholder_failure_summary(err_log, placeholder_pool)
            write_run_summary(err_log, results)

        ok_count = sum(results)
        logger.info(
            f"Replay finished — {ok_count} OK  ·  {len(results) - ok_count} issues  ·  log: {LOG_PATH}"
        )
        await ctx.close()


# ── Main ──────────────────────────────────────────────────────────────────────

async def main() -> None:
    parser = argparse.ArgumentParser(description="ID Document Downloader + WMS Uploader")
    src = parser.add_mutually_exclusive_group()
    src.add_argument("--xlsx", metavar="FILE",
                     help="Path to xlsx containing tracking numbers "
                          "(default with no source flag: every waybill in phones.txt)")
    src.add_argument("--start", metavar="NUM",
                     help="First tracking number in a range, e.g. JR25135001E")
    src.add_argument("--from-log", metavar="FILE",
                     help="Replay a previous run's log file: retry 'no id', "
                          "'could not open ID viewer page', and HTTP 413 lines via "
                          "website upload, skipping Taobao entirely")
    parser.add_argument("--end", metavar="NUM",
                        help="Last tracking number in range (required with --start)")
    args = parser.parse_args()

    if args.from_log:
        await run_from_log(Path(args.from_log))
        return

    phones_map = parse_phones_file(PHONES_PATH)

    if args.start:
        if not args.end:
            parser.error("--end is required when --start is used")
        try:
            numbers = phones_waybills_in_range(phones_map, args.start, args.end)
            if numbers:
                logger.info(
                    f"Using {len(numbers)} waybill(s) from phones.txt "
                    f"({numbers[0]} → {numbers[-1]})"
                )
            else:
                numbers = generate_tracking_range(args.start, args.end)
                logger.warning(
                    "No phones.txt entries in range — using generated tracking numbers; "
                    "upload/log will use phones.txt format only when a match exists"
                )
        except ValueError as exc:
            parser.error(str(exc))
    elif args.xlsx:
        numbers = get_tracking_numbers(Path(args.xlsx))
    else:
        numbers = list(phones_map)
        if numbers:
            logger.info(f"Using all {len(numbers)} waybill(s) from phones.txt")

    numbers = list(dict.fromkeys(
        resolve_waybill(num, phones_map)[0] for num in numbers
    ))

    # Create output dirs
    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)
    OUTPUT_DAILY.mkdir(parents=True, exist_ok=True)
    logger.info(f"Output folder: {OUTPUT_DAILY}")

    if not numbers:
        logger.error("No tracking numbers found — check your input.")
        return

    CHROME_PROFILE_DIR.mkdir(parents=True, exist_ok=True)
    logger.info("Launching browser…")

    async with async_playwright() as p:
        ctx = await p.chromium.launch_persistent_context(
            user_data_dir=str(CHROME_PROFILE_DIR),
            headless=False,
            viewport={"width": 1920, "height": 1080},
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/132.0.0.0 Safari/537.36"
            ),
            args=[
                "--window-size=1920,1080",
                "--no-first-run",
                "--no-default-browser-check",
                "--disable-blink-features=AutomationControlled",
                "--disable-infobars",
            ],
        )
        login_page = ctx.pages[0] if ctx.pages else await ctx.new_page()
        login_page.set_default_timeout(PAGE_TIMEOUT)

        await asyncio.get_event_loop().run_in_executor(
            None,
            input,
            "\nBrowser is open. Log in to the ordering system if needed,\n"
            "then press Enter here to start processing… ",
        )
        print()

        queue: asyncio.Queue = asyncio.Queue()
        for idx, num in enumerate(numbers, 1):
            await queue.put((idx, len(numbers), num))

        n_workers = min(CONCURRENCY, len(numbers))
        logger.info(f"Starting {n_workers} parallel worker(s) for {len(numbers)} order(s)…")

        name_index, placeholder_pool = prepare_photo_lookups()

        results: list[bool] = []
        uploads: list[tuple[str, str]] = []
        with open(LOG_PATH, "a", encoding="utf-8") as err_log:
            err_log.write(f"\n=== Run started {datetime.now()} ===\n")
            await asyncio.gather(
                *[asyncio.create_task(
                    worker(
                        ctx, queue, err_log, results, phones_map,
                        uploads, name_index, placeholder_pool,
                    )
                ) for _ in range(n_workers)]
            )

            summary = format_duplicate_name_summary(uploads)
            for line in summary.splitlines():
                logger.info(line)
            err_log.write(summary + "\n")
            write_placeholder_failure_summary(err_log, placeholder_pool)
            write_run_summary(err_log, results)

        ok_count   = sum(results)
        fail_count = len(results) - ok_count
        logger.info(
            f"Finished — {ok_count} OK  ·  {fail_count} issues  ·  log: {LOG_PATH}"
        )
        await ctx.close()


if __name__ == "__main__":
    asyncio.run(main())
