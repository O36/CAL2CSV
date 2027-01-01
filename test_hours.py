from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from openpyxl import load_workbook


SCRIPT = Path(__file__).with_name("cal2csv.py")


class HoursTests(unittest.TestCase):
    def test_fractional_hours_and_complete_days(self):
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "calendar.ics"
            source.write_text(
                "BEGIN:VCALENDAR\nVERSION:2.0\n"
                "BEGIN:VEVENT\nSUMMARY:Meeting\nSTATUS:CONFIRMED\nTRANSP:OPAQUE\n"
                "DTSTART:20241015T140000\nDTEND:20241015T153000\nEND:VEVENT\n"
                "BEGIN:VEVENT\nSUMMARY:Workshop\nSTATUS:CONFIRMED\nTRANSP:OPAQUE\n"
                "DTSTART:20241016T090000\nDTEND:20241017T103000\n"
                "RRULE:FREQ=WEEKLY;COUNT=2\nEND:VEVENT\nEND:VCALENDAR\n",
                encoding="utf-8",
            )
            subprocess.run([sys.executable, str(SCRIPT), source.name], cwd=tmp, check=True)
            book = load_workbook(source.with_suffix(".xlsx"))
            hours = [float(row[4]) for row in book.active.iter_rows(min_row=2, values_only=True) if row[1]]
            book.close()
            self.assertEqual(hours, [1.5, 25.5, 25.5])
