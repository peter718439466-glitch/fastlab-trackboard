#!/usr/bin/env python3
"""
FastLab TrackBoard — LCSD Official Jogging Timetable Excel Scraper (v2 Matrix A/L/B/M Parser)
"""
import io
import json
import re
from datetime import datetime, timezone, timedelta
from urllib.parse import urljoin

import requests
from bs4 import BeautifulSoup
import pandas as pd

HKT = timezone(timedelta(hours=8))
LCSD_LIST_URL = "https://www.lcsd.gov.hk/clpss/tc/webApp/Facility/Details.do?ftid=38"
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
}

VENUE_NAME_TO_ID = {
    "灣仔運動場": "wan-chai",
    "銅鑼灣運動場": "causeway-bay",
    "小西灣運動場": "siu-sai-wan",
    "香港仔運動場": "aberdeen",
    "九龍仔運動場": "kowloon-tsai",
    "巴富街運動場": "perth-street",
    "斧山道運動場": "hammer-hill",
    "九龍灣運動場": "kowloon-bay",
    "深水埗運動場": "sham-shui-po",
    "沙田運動場": "sha-tin",
    "馬鞍山運動場": "ma-on-shan",
    "大埔運動場": "tai-po",
    "北區運動場": "north-district",
    "葵涌運動場": "kwai-chung",
    "青衣運動場": "tsing-yi",
    "和宜合道運動場": "wo-yi-hop",
    "城門谷運動場": "shing-mun-valley",
    "屯門鄧肇堅運動場": "tuen-mun-tsk",
    "兆麟運動場": "siu-lun",
    "天水圍運動場": "tin-shui-wai",
    "西貢鄧肇堅運動場": "sai-kung-tsk",
    "將軍澳運動場": "tseung-kwan-o",
}

HOURS = list(range(6, 23))  # 06:00 - 22:00
TIME_RANGE_RE = re.compile(r"(\d{1,2})[:：](\d{2})\s*[-–—至to]+\s*(\d{1,2})[:：](\d{2})")


def extract_month_year(text: str, url: str):
    m = re.search(r"(20\d{2})\s*年\s*(\d{1,2})\s*月", text)
    if m:
        return int(m.group(1)), int(m.group(2))
    m = re.search(r"(\d{1,2})\s*/\s*(20\d{2})", text)
    if m:
        return int(m.group(2)), int(m.group(1))
    m = re.search(r"(20\d{2})[-_]?(\d{2})", url)
    if m:
        return int(m.group(1)), int(m.group(2))
    now = datetime.now(HKT)
    return now.year, now.month


def parse_matrix_excel(df: pd.DataFrame, year: int, month: int) -> dict:
    """Parse LCSD A/L/B/M matrix timetable (columns=days 1..31, rows=30-min slots)."""
    header_row_idx = None
    day_cols = {}  # col_idx -> day_num

    for r_idx in range(min(20, len(df))):
        row_vals = [str(x).strip() for x in df.iloc[r_idx].tolist()]
        cand = {}
        for c_idx, val in enumerate(row_vals):
            if not val:
                continue
            d = None
            m_iso = re.match(r"^20\d{2}[-/](\d{1,2})[-/](\d{1,2})", val)
            if m_iso:
                d = int(m_iso.group(2))
            elif re.match(r"^4\d{4}(?:\.0+)?$", val):
                from datetime import datetime as _dt, timedelta as _td
                d = (_dt(1899, 12, 30) + _td(days=int(float(val)))).day
            else:
                m = re.match(r"^(\d{1,2})(?:\s|$|週|星期|日|Mon|Tue|Wed|Thu|Fri|Sat|Sun)", val, re.I)
                if m:
                    d = int(m.group(1))
            if d is not None and 1 <= d <= 31 and d not in cand.values():
                cand[c_idx] = d
        if len(cand) >= 15:
            header_row_idx = r_idx
            day_cols = cand
            break

    if header_row_idx is None:
        return {}

    # Track per-day open/blocked minutes for both hour blocks and half-hour slots (h.0, h.5)
    HALF_SLOTS = [h + x for h in HOURS for x in (0.0, 0.5)]
    stats = {d: {h: {"open": 0, "blocked": 0} for h in HOURS} for d in day_cols.values()}
    hstats = {d: {s: {"open": 0, "blocked": 0} for s in HALF_SLOTS} for d in day_cols.values()}

    for r_idx in range(header_row_idx + 1, len(df)):
        row = [str(x).strip() for x in df.iloc[r_idx].tolist()]
        if not any(row):
            continue
        time_cell = row[0] if row else ""
        tm = TIME_RANGE_RE.search(time_cell)
        if not tm:
            continue
        sh, sm, eh, em = int(tm.group(1)), int(tm.group(2)), int(tm.group(3)), int(tm.group(4))
        r_start, r_end = sh * 60 + sm, eh * 60 + em
        if r_end <= r_start:
            continue

        for c_idx, d in day_cols.items():
            if c_idx >= len(row):
                continue
            code = row[c_idx].upper().strip()
            # Take primary single letter if present
            letter = code[0] if code else ""
            is_open = letter in ("A", "L", "T", "F", "R") or ("緩步跑" in code) or ("外" in code)
            is_blocked = letter in ("B", "M", "S") or ("團體" in code) or ("關閉" in code) or ("維修" in code)

            for h in HOURS:
                b_start, b_end = h * 60, (h + 1) * 60
                ov = max(0, min(b_end, r_end) - max(b_start, r_start))
                if ov <= 0:
                    continue
                if is_blocked:
                    stats[d][h]["blocked"] += ov
                elif is_open:
                    stats[d][h]["open"] += ov
            for s in HALF_SLOTS:
                sb_start = int(s * 60)
                sb_end = sb_start + 30
                sov = max(0, min(sb_end, r_end) - max(sb_start, r_start))
                if sov <= 0:
                    continue
                if is_blocked:
                    hstats[d][s]["blocked"] += sov
                elif is_open:
                    hstats[d][s]["open"] += sov

    out = {}
    for d in sorted(stats.keys()):
        date_iso = f"{year:04d}-{month:02d}-{d:02d}"
        open_hours = []
        for h in HOURS:
            op = stats[d][h]["open"]
            bl = stats[d][h]["blocked"]
            # Usable only if open >= 30 mins and not mostly blocked
            if op >= 30 and bl == 0:
                open_hours.append(h)
        open_slots = [s for s in HALF_SLOTS if hstats[d][s]["open"] >= 15 and hstats[d][s]["blocked"] == 0]
        out[date_iso] = {"openHours": open_hours, "openSlots": open_slots}
    return out


def parse_excel_file(content: bytes, url: str, fallback_year: int, fallback_month: int) -> dict:
    ext = "openpyxl" if url.lower().endswith(".xlsx") else "xlrd"
    try:
        sheets = pd.read_excel(io.BytesIO(content), engine=ext, sheet_name=None, header=None, dtype=str)
    except Exception:
        sheets = pd.read_excel(io.BytesIO(content), sheet_name=None, header=None, dtype=str)

    all_days = {}
    sub_days = {}
    for sname, df in sheets.items():
        df = df.fillna("")
        top_text = " ".join(str(x) for x in df.iloc[:3].values.flatten() if str(x).strip())
        y, m_ = extract_month_year(top_text, url) if ("20" in top_text) else (fallback_year, fallback_month)
        parsed = parse_matrix_excel(df, y, m_)
        if not parsed:
            continue
        is_sub = any(k in str(sname) or k in top_text for k in ("副場", "Secondary", "Sub Field"))
        if is_sub:
            sub_days.update(parsed)
        elif not all_days:
            all_days.update(parsed)
    return all_days, sub_days


def discover_venue_links():
    """Find Excel links directly on ftid=38 AND inside individual venue pages."""
    links_by_venue = {vid: [] for vid in VENUE_NAME_TO_ID.values()}
    detail_pages = {}  # vid -> url

    resp = requests.get(LCSD_LIST_URL, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")

    def scan_soup_for_excel(s, vid_hint=None):
        for a in s.find_all("a", href=True):
            href = a["href"]
            if not re.search(r"\.(xls|xlsx)(\?|$)", href, re.I):
                continue
            full_url = urljoin(LCSD_LIST_URL, href)
            label = a.get_text(" ", strip=True)
            vid = vid_hint
            if not vid:
                parent = a
                for _ in range(8):
                    parent = parent.parent
                    if parent is None:
                        break
                    pt = parent.get_text(" ", strip=True)
                    for vn, v_id in VENUE_NAME_TO_ID.items():
                        if vn in pt:
                            vid = v_id
                            break
                    if vid:
                        break
            if vid:
                y, m = extract_month_year(label, full_url)
                links_by_venue[vid].append((y, m, full_url))

    scan_soup_for_excel(soup)

    # Collect individual venue detail page links
    for a in soup.find_all("a", href=True):
        txt = a.get_text(" ", strip=True)
        href = a["href"]
        if "fid=" not in href and "Details.do" not in href:
            continue
        for vn, vid in VENUE_NAME_TO_ID.items():
            if vn in txt and vid not in detail_pages:
                detail_pages[vid] = urljoin(LCSD_LIST_URL, href)

    # Fetch individual venue pages that still have no Excel links
    for vid, durl in detail_pages.items():
        if links_by_venue[vid] or vid == "wan-chai":
            continue
        try:
            r = requests.get(durl, headers=HEADERS, timeout=20)
            r.raise_for_status()
            scan_soup_for_excel(BeautifulSoup(r.text, "html.parser"), vid_hint=vid)
        except Exception as e:
            print(f"  WARN page {vid}: {e}")

    # Fallback for Siu Lun SG (often missed in ftid=38 initial scan)
    siu_lun_url = "https://www.lcsd.gov.hk/clpss/tc/webApp/Facility/Details.do?ftid=38&did=14"
    detail_pages.setdefault("siu-lun", siu_lun_url)
    if not links_by_venue.get("siu-lun"):
        try:
            r_sl = requests.get(siu_lun_url, headers=HEADERS, timeout=20)
            r_sl.raise_for_status()
            scan_soup_for_excel(BeautifulSoup(r_sl.text, "html.parser"), vid_hint="siu-lun")
        except Exception as e:
            print(f"  WARN siu-lun fallback: {e}")
    # Exact verified LCSD Excel codes per venue (eliminates cross-venue mismatches)
    LCSD_EXCEL_CODES = {
        "causeway-bay": "907",
        "siu-sai-wan": "488",
        "aberdeen": "547",
        "kowloon-tsai": "48",
        "perth-street": "63",
        "hammer-hill": "723",
        "kowloon-bay": "962",
        "sham-shui-po": "683",
        "sha-tin": "428",
        "ma-on-shan": "413",
        "tai-po": "97",
        "north-district": "309",
        "kwai-chung": "790",
        "tsing-yi": "845",
        "wo-yi-hop": "851",
        "shing-mun-valley": "618",
        "tuen-mun-tsk": "263",
        "siu-lun": "238",
        "tin-shui-wai": "197",
        "sai-kung-tsk": "375",
        "tseung-kwan-o": "1060",
    }
    now_hkt = datetime.now(HKT)
    y1, m1 = now_hkt.year, now_hkt.month
    y2, m2 = (y1 + 1, 1) if m1 == 12 else (y1, m1 + 1)
    target_months = [(y1, m1), (y2, m2)]
    base = "https://www.lcsd.gov.hk/file_upload_clpss/leisure_facilities/lsb/jogging"
    exact_links = {vid: [] for vid in VENUE_NAME_TO_ID.values()}
    for vid, code in LCSD_EXCEL_CODES.items():
        for yy, mm in target_months:
            u = f"{base}/{code}_{yy:04d}{mm:02d}.xlsx"
            try:
                hr = requests.head(u, headers=HEADERS, timeout=10, allow_redirects=True)
                if hr.status_code == 200:
                    exact_links[vid].append((yy, mm, u))
            except Exception:
                pass
    return exact_links, detail_pages


def main():
    now_hkt = datetime.now(HKT)
    output = {
        "updatedAt": now_hkt.strftime("%Y-%m-%d %H:%M HKT"),
        "source": LCSD_LIST_URL,
        "venues": {"wan-chai": {"nonPublic": True, "days": {}}},
        "errors": {},
    }

    print(f"[{output['updatedAt']}] Discovering LCSD Excel files...")
    links_by_venue, detail_pages = discover_venue_links()

    total_days = 0
    for vid, items in links_by_venue.items():
        if vid == "wan-chai":
            continue
        days_map = {}
        sub_days_map = {}
        excel_urls = {}
        seen = set()
        for year, month, url in items:
            if url in seen:
                continue
            seen.add(url)
            try:
                r = requests.get(url, headers=HEADERS, timeout=25)
                r.raise_for_status()
                parsed, sub_parsed = parse_excel_file(r.content, url, year, month)
                days_map.update(parsed)
                if sub_parsed:
                    sub_days_map.update(sub_parsed)
                excel_urls[f"{year:04d}-{month:02d}"] = url
                print(f"  OK {vid} ({year}-{month:02d}): {len(parsed)} days")
            except Exception as e:
                err = f"{url}: {e}"
                output["errors"].setdefault(vid, []).append(err)
                print(f"  ERR {vid}: {err}")
        total_days += len(days_map)
        entry = {"nonPublic": False, "days": days_map, "excelUrls": excel_urls, "detailUrl": detail_pages.get(vid, "")}
        if sub_days_map:
            entry["subDays"] = sub_days_map
        output["venues"][vid] = entry

    print(f"Total parsed venue-days: {total_days}")
    with open("schedules.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)


if __name__ == "__main__":
    main()
