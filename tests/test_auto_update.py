import json
import shutil
import sys
import tempfile
import unittest
from datetime import datetime
from pathlib import Path
from unittest.mock import patch

import openpyxl

import auto_update
import build_site
from data_quality import looks_like_polluted_title


ROOT = Path(__file__).resolve().parents[1]


class SacnilkParserTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.sample_html = (ROOT / "site" / "debug_sacnilk.html").read_text(encoding="utf-8")

    def test_parses_only_current_running_film_rows(self):
        entries = auto_update.parse_sacnilk_daily(self.sample_html)

        self.assertEqual(len(entries), 30)
        ramayana = next(entry for entry in entries if entry["film"] == "Ramayana")
        self.assertEqual(ramayana["date"], "2026-12-01")
        self.assertEqual(ramayana["rel"], "2026-11-05")
        self.assertEqual(ramayana["gross"], 6.75)
        self.assertFalse(any(looks_like_polluted_title(entry["film"]) for entry in entries))
        self.assertFalse(any("%" in entry["film"] for entry in entries))

    def test_missing_running_section_fails_closed(self):
        self.assertEqual(auto_update.parse_sacnilk_daily("<html><body>unrelated page</body></html>"), [])


class WorkbookRepairTests(unittest.TestCase):
    def test_repair_removes_polluted_rows_and_build_reads_past_old_limits(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            temp_dir = Path(temp_dir)
            workbook_path = temp_dir / "tracker.xlsx"
            shutil.copy2(ROOT / "box_office_tracker.xlsx", workbook_path)

            # Add representative debris from the old flattened-page parser.
            wb = openpyxl.load_workbook(workbook_path)
            films = wb["Films"]
            films.cell(101, 1, "Fake FilmHindi · Bollywood · released 1 Dec 2026")
            films.cell(101, 2, "Hindi")
            films.cell(101, 3, datetime(2026, 12, 1))
            films.cell(101, 4, "Auto-discovered")
            films.cell(101, 5, "Added by auto_update.py")
            films.cell(102, 1, "Hindi42.4%")
            films.cell(102, 2, "Hindi")
            films.cell(102, 3, datetime(2026, 12, 1))
            films.cell(102, 4, "Auto-discovered")
            films.cell(102, 5, "Added by auto_update.py")
            log = wb["Daily Log"]
            for row, name in ((501, "Fake FilmHindi · Bollywood · released 1 Dec 2026"),
                              (502, "Hindi42.4%")):
                log.cell(row, 2, name)
                log.cell(row, 3, datetime(2026, 12, 1))
                log.cell(row, 5, 42.4)
                log.cell(row, 6, "Net India")
                log.cell(row, 7, "Sacnilk")
                log.cell(row, 8, "Trade estimate")
                log.cell(row, 9, "Auto-updated")
            wb.save(workbook_path)

            entries = auto_update.parse_sacnilk_daily(
                (ROOT / "site" / "debug_sacnilk.html").read_text(encoding="utf-8")
            )
            auto_update.update_workbook(workbook_path, entries)

            wb = openpyxl.load_workbook(workbook_path)
            films = wb["Films"]
            film_names = [films.cell(r, 1).value for r in range(2, films.max_row + 1)]
            self.assertIn("Drishyam 3: The Conclusion", film_names)
            self.assertIn("Ramayana", film_names)
            self.assertNotIn("Fake FilmHindi · Bollywood · released 1 Dec 2026", film_names)
            self.assertNotIn("Hindi42.4%", film_names)
            self.assertFalse(any(looks_like_polluted_title(name) for name in film_names if name))

            # Verify the builder sees entries beyond the old hard-coded 100/500 row limits.
            row_limit_film = max(101, films.max_row + 1)
            films.cell(row_limit_film, 1, "Row Limit Film")
            films.cell(row_limit_film, 2, "Hindi")
            films.cell(row_limit_film, 3, datetime(2026, 11, 30))
            log = wb["Daily Log"]
            row_limit_log = max(501, log.max_row + 1)
            log.cell(row_limit_log, 2, "Row Limit Film")
            log.cell(row_limit_log, 3, datetime(2026, 12, 1))
            log.cell(row_limit_log, 5, 2.5)
            log.cell(row_limit_log, 6, "Net India")
            log.cell(row_limit_log, 7, "Sacnilk")
            log.cell(row_limit_log, 8, "Trade estimate")
            wb.save(workbook_path)

            output_dir = temp_dir / "site"
            with patch.object(
                sys, "argv", ["build_site.py", "--file", str(workbook_path), "--out", str(output_dir)]
            ):
                build_site.main()

            payload = json.loads((output_dir / "data.json").read_text(encoding="utf-8"))
            output_names = {film["name"] for film in payload["films"]}
            self.assertIn("Ramayana", output_names)
            self.assertIn("Row Limit Film", output_names)
            self.assertFalse(any(looks_like_polluted_title(name) for name in output_names))


if __name__ == "__main__":
    unittest.main()
