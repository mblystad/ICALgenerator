"""Exercise the real CLI on fictional schedules."""

from datetime import datetime, time, timedelta, timezone
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest

import pandas as pd
from icalendar import Calendar


APP = Path(__file__).resolve().parents[1] / "main.py"


class ConversionTest(unittest.TestCase):
    def test_cli_emits_readable_calendar_and_reports_skipped_rows(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "timeplan.xlsx"
            pd.DataFrame(
                [
                    {"Dato": "14.09.2026", "Tid": "09:15–10:45", "Emne": "FIKT101", "Tittel": "A", "Timer": "1,5"},
                    {"Dato": datetime(2026, 12, 14), "Tid": time(10, 15), "Emne": "FIKT101", "Tittel": "B"},
                    {"Dato": "ugyldig", "Tid": "12:00", "Emne": "FIKT101", "Tittel": "C"},
                ]
            ).to_excel(source, index=False)
            process = subprocess.run(
                [sys.executable, str(APP), str(source)], cwd=root, capture_output=True, text=True
            )
            self.assertEqual(process.returncode, 0, process.stderr)
            self.assertIn("Rad 4", process.stdout)
            cal = Calendar.from_ical(source.with_suffix(".ics").read_bytes())
            self.assertEqual(str(cal["version"]), "2.0")
            self.assertIn("prodid", cal)
            events = cal.walk("VEVENT")
            self.assertEqual(len(events), 2)
            self.assertEqual(len({str(event["uid"]) for event in events}), 2)
            for event in events:
                self.assertIn("dtstamp", event)
            starts = [event.decoded("dtstart") for event in events]
            self.assertEqual(starts[0], datetime(2026, 9, 14, 7, 15, tzinfo=timezone.utc))
            self.assertEqual(starts[1], datetime(2026, 12, 14, 9, 15, tzinfo=timezone.utc))
            self.assertEqual(events[0].decoded("dtend") - starts[0], timedelta(minutes=90))
            self.assertEqual(events[1].decoded("dtend") - starts[1], timedelta(minutes=30))

    def test_cli_fails_clearly_when_header_missing(self):
        with TemporaryDirectory() as directory:
            source = Path(directory) / "bad.xlsx"
            pd.DataFrame([{"Dato": "14.09.2026"}]).to_excel(source, index=False)
            process = subprocess.run(
                [sys.executable, str(APP), str(source)], capture_output=True, text=True
            )
            self.assertNotEqual(process.returncode, 0)
            self.assertIn("Mangler kolonner", process.stderr)
            self.assertFalse(source.with_suffix(".ics").exists())


if __name__ == "__main__":
    unittest.main()
