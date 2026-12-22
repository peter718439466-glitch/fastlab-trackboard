#!/usr/bin/env python3
"""
FastLab TrackBoard — LCSD Official Jogging Timetable Excel Scraper
Automatically fetches the official Excel (.xls / .xlsx) files from each
of the 22 Hong Kong LCSD sports grounds on lcsd.gov.hk and generates
schedules.json (green=open, dark-grey=closed).

Excluded per FastLab coach requirements:
- 元朗大球場 (Yuen Long Stadium)
- 長洲運動場 (Cheung Chau Sports Ground)
- 粉嶺遊樂場 (Fanling Recreation Ground)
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
    "User-Agent": "Mozilla/5.0 (compatible; FastLab-TrackBoard/1.0; +https://github.com)"
}

# Mapping LCSD Chinese venue names -> FastLab TrackBoard venue IDs (22 venues)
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

HOURS = list(range(6, 23))  # 06:00 to 22:00
TIME_RANGE_RE = re.compile(r"(\d{1,2})[:：](\d{2})\s*[-–—至to]+\s*(\d{1,2})[:：](\d{2})")


def parse_excel_to_daily_hours(content: bytes, filename: str, year: int, month: int) -> dict:
    """
    Parse LCSD accessible Excel jogging timetable into:
    { "YYYY-MM-DD": { "openHours": [6,7,...], "raw": "..." } }
    """
    ext = "openpyxl" if filename.lower().endswith(".xlsx") else "xlrd"
    try:
        df = pd.read_excel(io.BytesIO(content), engine=ext, header=None, dtype=str)
    except Exception:
        # Fallback try both engines
        df = pd.read_excel(io.BytesIO(content), header=None, dtype=str)

    df = df.fillna("")
    result = {}

    for _, row in df.iterrows():
        cells = [str(c).strip() for c in row.tolist() if str(c).strip()]
        if not cells:
            continue
        joined = " ".join(cells)

        # Match day number in first cell (e.g. "22", "22日", "2026-12-22", "22/12/2026")
        day_num = None
        first = cells[0]
        m_iso = re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})", first)
        m_dmy = re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})", first)
        m_day = re.match(r"^(\d{1,2})(?:日|\s|$|\()", first)

        if m_iso:
            y, m, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
            if y == year and m == month:
                day_num = d
        elif m_dmy:
            d, m, y = int(m_dmy.group(1)), int(m_dmy.group(2)), int(m_dmy.group(3))
            if y == year and m == month:
                day_num = d
        elif m_day:
            cand = int(m_day.group(1))
            if 1 <= cand <= 31:
                day_num = cand

        if not day_num:
            continue

        date_iso = f"{year:04d}-{month:02d}-{day_num:02d}"

        # Check if explicitly closed all day
        if any(kw in joined for kw in ["暫停開放", "關閉", "不開放", "維修", "保養日"]):
            # Still parse if there are explicit open ranges on the same row
            ranges = TIME_RANGE_RE.findall(joined)
            if not ranges:
                result[date_iso] = {"openHours": [], "raw": joined[:120]}
                continue

        # Extract all open time ranges e.g. 06:30–10:00, 18:00–22:30
        open_set = set()
        for h1, m1, h2, m2 in TIME_RANGE_RE.findall(joined):
            sh, sm, eh, em = int(h1), int(m1), int(h2), int(m2)
            # Mark an hour block as usable if >= 30 mins of that hour is open
            for h in HOURS:
                b_start = h * 60
                b_end = (h + 1) * 60
                r_start = sh * 60 + sm
                r_end = eh * 60 + em
                overlap = max(0, min(b_end, r_end) - max(b_start, r_start))
                if overlap >= 30:
                    open_set.add(h)

        if open_set or "暫停" in joined or "不開放" in joined:
            result[date_iso] = {
                "openHours": sorted(open_set),
                "raw": " / ".join(cells[1:])[:160],
            }

    return result


def fetch_venue_excel_links() -> dict:
    """
    Scrape LCSD Sports Grounds page to collect Excel timetable URLs per venue.
    Returns: { venue_id: [ (year, month, url), ... ] }
    """
    resp = requests.get(LCSD_LIST_URL, headers=HEADERS, timeout=30)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "html.parser")

    links_by_venue = {vid: [] for vid in VENUE_NAME_TO_ID.values()}
    text_blocks = soup.find_all(["h2", "h3", "h4", "div", "table"])

    # Walk all anchor tags ending in .xls or .xlsx
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if not re.search(r"\.(xls|xlsx)(\?|$)", href, re.I):
            continue
        full_url = urljoin(LCSD_LIST_URL, href)
        label = a.get_text(" ", strip=True)

        # Find nearest preceding heading/section containing a known venue name
        venue_id = None
        parent = a
        for _ in range(8):
            parent = parent.parent
            if parent is None:
                break
            p_text = parent.get_text(" ", strip=True)
            for vname, vid in VENUE_NAME_TO_ID.items():
                if vname in p_text:
                    venue_id = vid
                    break
            if venue_id:
                break

        if not venue_id:
            continue

        # Parse MM/YYYY from link text or URL
        m = re.search(r"(\d{1,2})\s*/\s*(20\d{2})", label) or re.search(r"(20\d{2})[-_]?(\d{2})", full_url)
        if m:
            g1, g2 = int(m.group(1)), int(m.group(2))
            if g1 > 2000:
                year, month = g1, g2
            else:
                month, year = g1, g2
        else:
            now = datetime.now(HKT)
            year, month = now.year, now.month

        links_by_venue[venue_id].append((year, month, full_url))

    return links_by_venue


def main():
    now_hkt = datetime.now(HKT)
    output = {
        "updatedAt": now_hkt.strftime("%Y-%m-%d %H:%M HKT"),
        "source": LCSD_LIST_URL,
        "venues": {},
        "errors": {},
    }

    # Wan Chai SG officially has no public jogging hours
    output["venues"]["wan-chai"] = {"nonPublic": True, "days": {}}

    print(f"[{output['updatedAt']}] Fetching LCSD sports grounds Excel index...")
    links_by_venue = fetch_venue_excel_links()

    for vid, items in links_by_venue.items():
        if vid == "wan-chai":
            continue
        days_map = {}
        seen = set()
        for year, month, url in items:
            if url in seen:
                continue
            seen.add(url)
            try:
                r = requests.get(url, headers=HEADERS, timeout=25)
                r.raise_for_status()
                parsed = parse_excel_to_daily_hours(r.content, url, year, month)
                days_map.update(parsed)
                print(f"  OK {vid} ({year}-{month:02d}): {len(parsed)} days")
            except Exception as e:
                err = f"{url}: {e}"
                output["errors"].setdefault(vid, []).append(err)
                print(f"  ERR {vid}: {err}")

        output["venues"][vid] = {"nonPublic": False, "days": days_map}

    with open("schedules.json", "w", encoding="utf-8") as f:
        json.dump(output, f, ensure_ascii=False, indent=2)
    print("Saved schedules.json successfully.")


if __name__ == "__main__":
    main()
