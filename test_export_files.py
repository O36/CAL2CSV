from pathlib import Path
import subprocess
import sys
import tempfile
import unittest

from openpyxl import load_workbook


SCRIPT = Path(__file__).with_name("cal2csv.py")


class ExportFileTests(unittest.TestCase):
    def test_export_does_not_consume_or_replace_existing_csv_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "calendar.ics"
            source.write_text(
                "BEGIN:VCALENDAR\nVERSION:2.0\nBEGIN:VEVENT\nSUMMARY:Workshop\n"
                "STATUS:CONFIRMED\nTRANSP:OPAQUE\nDTSTART:20241015T140000\n"
                "DTEND:20241015T150000\nEND:VEVENT\nEND:VCALENDAR\n",
                encoding="utf-8",
            )
            existing = [source.parent / name for name in ("year_2024.csv", "unrelated.csv")]
            for path in existing:
                path.write_bytes(b"preserve,me\n")
            subprocess.run([sys.executable, str(SCRIPT), source.name], cwd=tmp, check=True)
            book = load_workbook(source.with_suffix(".xlsx"))
            self.assertEqual(len(book.worksheets), 1)
            self.assertEqual(book.active["B2"].value, "Workshop")
            book.close()
            for path in existing:
                self.assertEqual(path.read_bytes(), b"preserve,me\n")
