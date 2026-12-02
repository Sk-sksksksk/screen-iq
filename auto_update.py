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
from data_quality import LANGUAGES, looks_like_polluted_title

USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36"
)
SACNILK_URL = "https://www.sacnilk.com/latest-boxoffice-collection"
KNOWN_LANGS = {language.casefold(): language for language in LANGUAGES}


def fetch_html(url):
    req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            return resp.read().decode("utf-8", errors="ignore")
    except Exception as e:
        print(f"Warning: Could not fetch from {url}: {e}")
        return None


def _strip_html(fragment):
    text = re.sub(r"<[^>]*>", " ", fragment)
    return re.sub(r"\s+", " ", html_lib.unescape(text)).strip()


def _extract_language_map(raw_html):
    """Read language tags from Sacnilk's structured data-name/data-langs rows."""
    lang_map = {}
    for tag_match in re.finditer(r"<[a-z][^>]*\bdata-name\s*=\s*(['\"])[^'\"]+\1[^>]*>", raw_html, re.I):
        tag = tag_match.group(0)
        attrs = {
            key.casefold(): html_lib.unescape(value)
            for key, _quote, value in re.findall(
                r"([\w:-]+)\s*=\s*(['\"])(.*?)\2", tag, re.S
            )
        }
        title = attrs.get("data-name", "").strip().casefold()
        langs = attrs.get("data-langs", "")
        match = re.search(r"\|\s*([^|]+?)\s*\|", langs)
        if title and match:
            language = KNOWN_LANGS.get(match.group(1).strip().casefold())
            if language:
                lang_map[title] = language
    return lang_map


def parse_sacnilk_daily(raw_html):
    """
    Parse only the explicit running-film list under "In cinemas now".

    The page also contains annual release tables, language-share summaries,
    lifetime totals and other rows with day/collection text. Parsing flattened
    page text can mistake those for daily box-office records.
    """
    if not raw_html:
        return []

    header = re.search(
        r"<h2\b[^>]*\bid\s*=\s*(['\"])ds-run\1[^>]*>\s*In\s+cinemas\s+now\s*</h2\s*>",
        raw_html,
        re.IGNORECASE,
    )
    if not header:
        print("Warning: Could not locate 'In cinemas now' section on Sacnilk.")
        return []

    remainder = raw_html[header.end():]
    run_list = re.search(
        r"<ul\b(?=[^>]*\bclass\s*=\s*(['\"])[^'\"]*\bds-runlist\b[^'\"]*\1)[^>]*>(.*?)</ul\s*>",
        remainder,
        re.IGNORECASE | re.DOTALL,
    )
    if not run_list:
        print("Warning: Could not locate Sacnilk's running-film list.")
        return []

    lang_map = _extract_language_map(raw_html)
    row_pattern = re.compile(
        r"<li\b(?=[^>]*\bclass\s*=\s*(['\"])[^'\"]*\bds-lrow--norank\b[^'\"]*\1)[^>]*>(.*?)</li\s*>",
        re.IGNORECASE | re.DOTALL,
    )
    title_pattern = re.compile(
        r"<a\b(?=[^>]*\bclass\s*=\s*(['\"])[^'\"]*\bds-lrow__name\b[^'\"]*\1)[^>]*>(.*?)</a\s*>",
        re.IGNORECASE | re.DOTALL,
    )
    figure_pattern = re.compile(
        r"<div\b(?=[^>]*\bclass\s*=\s*(['\"])[^'\"]*\bds-runfig\b[^'\"]*\1)[^>]*>(.*?)</div\s*>",
        re.IGNORECASE | re.DOTALL,
    )
    day_pattern = re.compile(
        r"\bDay\s+(\d+)\s*[·•]\s*(\d{1,2}\s+[A-Za-z]{3}\s+\d{4})\b",
        re.IGNORECASE,
    )
    amount_pattern = re.compile(
        r"₹\s*([\d,]+(?:\.\d+)?)\s*(Cr|L)\b", re.IGNORECASE
    )

    results = []
    seen = set()
    rejected = 0
    for row in row_pattern.finditer(run_list.group(2)):
        row_html = row.group(2)
        title_match = title_pattern.search(row_html)
        figure_match = figure_pattern.search(row_html)
        row_text = _strip_html(row_html)
        day_match = day_pattern.search(row_text)
        amount_match = amount_pattern.search(_strip_html(figure_match.group(2))) if figure_match else None
        if not title_match or not figure_match or not day_match or not amount_match:
            rejected += 1
            continue

        title = _strip_html(title_match.group(2))
        if not title or looks_like_polluted_title(title):
            rejected += 1
            continue

        day_num = int(day_match.group(1))
        amount = float(amount_match.group(1).replace(",", ""))
        unit = amount_match.group(2).casefold()
        gross_cr = round(amount / 100.0, 2) if unit == "l" else round(amount, 2)
        if day_num < 1 or gross_cr <= 0:
            rejected += 1
            continue

        try:
            biz_date = datetime.datetime.strptime(day_match.group(2), "%d %b %Y").date()
        except ValueError:
            rejected += 1
            continue

        rel_date = biz_date - datetime.timedelta(days=max(0, day_num - 1))
        key = (title.casefold(), biz_date.isoformat())
        if key in seen:
            continue
        seen.add(key)

        results.append({
            "film": title,
            "lang": lang_map.get(title.casefold(), "Other"),
            "rel": rel_date.isoformat(),
            "date": biz_date.isoformat(),
            "gross": gross_cr,
            "source": "Sacnilk",
        })

    if rejected:
        print(f"Skipped {rejected} malformed row(s) in Sacnilk's running-film list.")
    return results


def update_workbook(wb_path, new_entries):
    wb = openpyxl.load_workbook(wb_path)
    ws_films = wb["Films"]
    ws_log = wb["Daily Log"]

    # Remove only clearly polluted rows previously created by this updater.
    # Keep manual data and clean auto-discovered records intact.
    polluted_films = set()
    cleaned_films = 0
    for r in range(2, ws_films.max_row + 1):
        name = ws_films.cell(r, 1).value
        created_by = str(ws_films.cell(r, 4).value or "").strip()
        note = str(ws_films.cell(r, 5).value or "").strip()
        if name and (created_by == "Auto-discovered" or note == "Added by auto_update.py"):
            if looks_like_polluted_title(name):
                polluted_films.add(str(name).strip().casefold())
                for col in range(1, 6):
                    ws_films.cell(r, col).value = None
                cleaned_films += 1

    # Clear corresponding scraper-generated log rows, leaving formula columns intact.
    cleaned_logs = 0
    input_log_columns = (1, 2, 3, 5, 6, 7, 8, 9)
    for r in range(2, ws_log.max_row + 1):
        film_name = str(ws_log.cell(r, 2).value or "").strip()
        note = str(ws_log.cell(r, 9).value or "").strip()
        is_automatic = note == "Auto-updated"
        if (is_automatic and looks_like_polluted_title(film_name)) or (
            is_automatic and film_name.casefold() in polluted_films
        ):
            for col in input_log_columns:
                ws_log.cell(r, col).value = None
            cleaned_logs += 1

    # Existing films, compared case-insensitively to avoid duplicate spellings.
    existing_films = {}
    for r in range(2, ws_films.max_row + 1):
        val = ws_films.cell(r, 1).value
        if val:
            existing_films[str(val).strip().casefold()] = str(val).strip()

    # Existing log keys -> row index (scan the whole sheet, not just template rows).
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
            key = (
                str(f).strip().casefold(), d_str,
                str(src).strip().casefold(), str(basis or "").strip().casefold(),
            )
            existing_log[key] = r

    # 3. Add new films
    added_films = 0
    for e in new_entries:
        film = e["film"].strip()
        film_key = film.casefold()
        if film_key not in existing_films:
            next_film_row = next(
                (r for r in range(2, ws_films.max_row + 2) if not ws_films.cell(r, 1).value),
                ws_films.max_row + 1,
            )
            ws_films.cell(next_film_row, 1, film)
            ws_films.cell(next_film_row, 2, e.get("lang", "Other"))
            ws_films.cell(next_film_row, 3, datetime.datetime.strptime(e["rel"], "%Y-%m-%d"))
            ws_films.cell(next_film_row, 4, "Auto-discovered")
            ws_films.cell(next_film_row, 5, "Added by auto_update.py")
            existing_films[film_key] = film
            added_films += 1

    # 4. Add or update daily logs
    added_logs = 0
    updated_logs = 0
    now = datetime.datetime.now()

    for e in new_entries:
        film = existing_films.get(e["film"].strip().casefold(), e["film"].strip())
        d_str = e["date"]
        src = e["source"].strip()
        gross = float(e["gross"])
        key = (film.casefold(), d_str, src.casefold(), "net india")

        if key in existing_log:
            row_idx = existing_log[key]
            old_val = ws_log.cell(row_idx, 5).value
            if old_val != gross:
                ws_log.cell(row_idx, 1, now)
                ws_log.cell(row_idx, 5, gross)
                updated_logs += 1
        else:
            next_log_row = next(
                (
                    r for r in range(2, ws_log.max_row + 2)
                    if ws_log.cell(r, 2).value in (None, "")
                    and ws_log.cell(r, 5).value in (None, "")
                ),
                ws_log.max_row + 1,
            )
            ws_log.cell(next_log_row, 1, now)
            ws_log.cell(next_log_row, 2, film)
            ws_log.cell(next_log_row, 3, datetime.datetime.strptime(d_str, "%Y-%m-%d"))
            ws_log.cell(next_log_row, 5, gross)
            ws_log.cell(next_log_row, 6, "Net India")
            ws_log.cell(next_log_row, 7, src)
            ws_log.cell(next_log_row, 8, "Trade estimate")
            ws_log.cell(next_log_row, 9, "Auto-updated")
            existing_log[key] = next_log_row
            added_logs += 1

    wb.save(wb_path)
    print(
        f"Workbook updated: removed {cleaned_films} polluted film(s) and "
        f"{cleaned_logs} polluted log row(s); added {added_films} new film(s), "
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
        sys.exit(
            "Error: no valid daily rows were parsed from Sacnilk; "
            "the workbook and website were left untouched."
        )

    print(f"Discovered {len(entries)} daily Sacnilk figures.")
    update_workbook(wb_file, entries)

    print("Rebuilding website leaderboard...")
    build_site.main()
    print("Done! Open site/index.html to view your updated Weekly Top 10.")


if __name__ == "__main__":
    main()
