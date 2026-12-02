#!/usr/bin/env python3
"""
Automated Daily Box Office Updater (Sacnilk-only)
-------------------------------------------------
Usage:
    python auto_update.py

What it does:
1. Fetches Sacnilk's latest box office collection page.
2. Extracts daily Net India figures from the 'In cinemas now' section.
3. Adds new films to 'Films' and appends/updates daily figures in 'Daily Log' (no row cap).
4. Runs build_site.py to refresh site/index.html and site/data.json.
"""
import datetime
import html as html_lib
import re
import sys
import urllib.request
from pathlib import Path

import openpyxl

import build_site

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)
SACNILK_URL = "https://www.sacnilk.com/latest-boxoffice-collection"
KNOWN_LANGS = {
    "Hindi", "Tamil", "Telugu", "Malayalam", "Kannada",
    "English", "Bengali", "Punjabi", "Marathi", "Gujarati",
}


def fetch_html(url):
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return resp.read().decode("utf-8", errors="ignore")
    except Exception as e:
        print(f"Warning: Could not fetch from {url}: {e}")
        return None


def _clean_text(raw_html):
    text = re.sub(r"<(script|style)[^>]*>.*?</\1>", " ", raw_html, flags=re.S | re.I)
    text = re.sub(r"<[^>]+>", " | ", text)
    text = html_lib.unescape(text)
    text = re.sub(r"(\s*\|\s*)+", " | ", text)
    return re.sub(r"\s+", " ", text).strip()


def _extract_language_map(page_text):
    """Maps film titles to their language using the 2026 releases list on the same page."""
    lang_map = {}
    pattern = re.compile(
        r"\|\s*([^|]{2,80}?)\s*\|\s*(Hindi|Tamil|Telugu|Malayalam|Kannada|English|Bengali|Punjabi|Marathi|Gujarati)\s*·",
        re.IGNORECASE,
    )
    for m in pattern.finditer(page_text):
        title = m.group(1).strip()
        lang = m.group(2).capitalize()
        if title and lang in KNOWN_LANGS:
            lang_map[title.lower()] = lang
    return lang_map


def parse_sacnilk_daily(raw_html):
    """
    Parses daily Net India figures from Sacnilk's 'In cinemas now' section.
    Matches entries like: 'Ramayana | Day 27 · 1 Dec 2026 | ₹6.75 Cr' or '₹99 L'.
    """
    if not raw_html:
        return []

    page_text = _clean_text(raw_html)
    lang_map = _extract_language_map(page_text)

    # Isolate the 'In cinemas now' section
    start_match = re.search(r"In cinemas now", page_text, re.IGNORECASE)
    if not start_match:
        print("Warning: Could not locate 'In cinemas now' section on Sacnilk.")
        return []

    section = page_text[start_match.start():]
    end_match = re.search(r"All \d+ running films|Showing \d+ of", section, re.IGNORECASE)
    if end_match:
        section = section[:end_match.start()]

    # Match: <Title> | Day <N> · <DD Mon YYYY> | ₹<Amount> <Cr|L>
    entry_pattern = re.compile(
        r"\|\s*([^|]{2,80}?)\s*\|\s*Day\s+(\d+)\s*·\s*(\d{1,2}\s+[A-Za-z]{3}\s+\d{4})\s*\|\s*₹\s*(\d+(?:\.\d+)?)\s*(Cr|L)\b",
        re.IGNORECASE,
    )

    results = []
    seen = set()
    for m in entry_pattern.finditer(section):
        title = m.group(1).strip()
        day_num = int(m.group(2))
        date_str_raw = m.group(3).strip()
        amount = float(m.group(4))
        unit = m.group(5).lower()

        # Skip section header noise if accidentally captured
        if not title or "films ran on" in title.lower():
            continue

        # Convert Lakhs to Crores
        gross_cr = round(amount / 100.0, 2) if unit == "l" else round(amount, 2)
        if gross_cr < 0.01:
            continue

        try:
            biz_date = datetime.datetime.strptime(date_str_raw, "%d %b %Y").date()
        except ValueError:
            biz_date = datetime.date.today()

        rel_date = biz_date - datetime.timedelta(days=max(0, day_num - 1))
        key = (title.lower(), biz_date.isoformat())
        if key in seen:
            continue
        seen.add(key)

        results.append({
            "film": title,
            "lang": lang_map.get(title.lower(), "Other"),
            "rel": rel_date.isoformat(),
            "date": biz_date.isoformat(),
            "gross": gross_cr,
            "source": "Sacnilk",
        })

    return results


def update_workbook(wb_path, new_entries):
    wb = openpyxl.load_workbook(wb_path)
    ws_films = wb["Films"]
    ws_log = wb["Daily Log"]

    # 1. Existing films (dynamic row scan — no 100-row cap)
    existing_films = set()
    for r in range(2, ws_films.max_row + 1):
        val = ws_films.cell(r, 1).value
        if val:
            existing_films.add(str(val).strip())

    # 2. Existing log keys -> row index (dynamic row scan — no 500-row cap)
    existing_log = {}
    for r in range(2, ws_log.max_row + 1):
        f = ws_log.cell(r, 2).value
        d = ws_log.cell(r, 3).value
        src = ws_log.cell(r, 7).value
        basis = ws_log.cell(r, 6).value
        if f and d and src:
            d_str = (
                d.strftime("%Y-%m-%d")
                if isinstance(d, (datetime.datetime, datetime.date))
                else str(d)[:10]
            )
            key = (str(f).strip(), d_str, str(src).strip(), str(basis or "").strip())
            existing_log[key] = r

    # 3. Add new films
    added_films = 0
    next_film_row = ws_films.max_row + 1
    for e in new_entries:
        film = e["film"].strip()
        if film not in existing_films:
            ws_films.cell(next_film_row, 1, film)
            ws_films.cell(next_film_row, 2, e.get("lang", "Other"))
            ws_films.cell(next_film_row, 3, datetime.datetime.strptime(e["rel"], "%Y-%m-%d"))
            ws_films.cell(next_film_row, 4, "Auto-discovered")
            ws_films.cell(next_film_row, 5, "Added by auto_update.py")
            existing_films.add(film)
            next_film_row += 1
            added_films += 1

    # 4. Add or update daily logs
    added_logs = 0
    updated_logs = 0
    now = datetime.datetime.now()
    next_log_row = ws_log.max_row + 1

    for e in new_entries:
        film = e["film"].strip()
        d_str = e["date"]
        src = e["source"].strip()
        gross = float(e["gross"])
        key = (film, d_str, src, "Net India")

        if key in existing_log:
            row_idx = existing_log[key]
            old_val = ws_log.cell(row_idx, 5).value
            if old_val != gross:
                ws_log.cell(row_idx, 1, now)
                ws_log.cell(row_idx, 5, gross)
                updated_logs += 1
        else:
            ws_log.cell(next_log_row, 1, now)
            ws_log.cell(next_log_row, 2, film)
            ws_log.cell(next_log_row, 3, datetime.datetime.strptime(d_str, "%Y-%m-%d"))
            ws_log.cell(next_log_row, 5, gross)
            ws_log.cell(next_log_row, 6, "Net India")
            ws_log.cell(next_log_row, 7, src)
            ws_log.cell(next_log_row, 8, "Trade estimate")
            ws_log.cell(next_log_row, 9, "Auto-updated")
            existing_log[key] = next_log_row
            next_log_row += 1
            added_logs += 1

    wb.save(wb_path)
    print(
        f"Workbook updated: {added_films} new film(s), "
        f"{added_logs} new log(s), {updated_logs} updated log(s)."
    )
    return added_films, added_logs


def main():
    wb_file = Path("box_office_tracker.xlsx")
    if not wb_file.exists():
        sys.exit("Error: box_office_tracker.xlsx not found in current folder.")

    print("Fetching latest Sacnilk box office updates...")
    raw_html = fetch_html(SACNILK_URL)

    entries = parse_sacnilk_daily(raw_html)
    if not entries:
        print("Note: Scraper received 0 daily rows from Sacnilk. Keeping existing data.")
    else:
        print(f"Discovered {len(entries)} daily Sacnilk figures.")
        update_workbook(wb_file, entries)

    print("Rebuilding website leaderboard...")
    build_site.main()
    print("Done! Open site/index.html to view your updated Weekly Top 10.")


if __name__ == "__main__":
    main()
