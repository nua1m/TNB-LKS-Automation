import unittest
from datetime import date, datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
from types import SimpleNamespace
from unittest.mock import patch

from openpyxl import load_workbook

from core.services.lks_merge_service import (
    MergeRow, _backup_inputs, _collect_tras, _date_value, _make_skeleton, _renumber_rows, _runs,
)


class LksMergeServiceTests(unittest.TestCase):
    def test_renumbers_each_output_from_one(self):
        class Sheet:
            def __init__(self):
                self.ranges = {}

            def Range(self, address):
                cell_range = SimpleNamespace(Value2=None)
                self.ranges[address] = cell_range
                return cell_range

        first_part = Sheet()
        balance = Sheet()
        _renumber_rows(first_part, 3)
        _renumber_rows(balance, 2)
        self.assertEqual(first_part.ranges["A3:A5"].Value2, ((1,), (2,), (3,)))
        self.assertEqual(balance.ranges["A3:A4"].Value2, ((1,), (2,)))

    def test_renumbers_single_row(self):
        class Sheet:
            def Range(self, address):
                self.address = address
                return self

        sheet = Sheet()
        _renumber_rows(sheet, 1)
        self.assertEqual(sheet.address, "A3:A3")
        self.assertEqual(sheet.Value2, 1)

    def test_runs_split_on_source_and_noncontiguous_rows(self):
        rows = [
            MergeRow(0, 3, 3, ()),
            MergeRow(0, 4, 4, ()),
            MergeRow(1, 3, 3, ()),
            MergeRow(1, 5, 5, ()),
        ]
        groups = [(start, len(group)) for start, group in _runs(rows)]
        self.assertEqual(groups, [(0, 2), (2, 1), (3, 1)])

    def test_excel_date_is_timezone_naive(self):
        value = datetime(2026, 11, 22, tzinfo=timezone.utc)
        self.assertEqual(_date_value(value), datetime(2026, 11, 22))

    def test_backs_up_both_sources_without_overwriting_prior_backups(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            first = root / "previous.xlsm"
            second = root / "new.xlsm"
            first.write_bytes(b"first workbook with images")
            second.write_bytes(b"second workbook with images")

            first_run = _backup_inputs(first, second, root / "output", log=lambda _: None)
            second_run = _backup_inputs(first, second, root / "output", log=lambda _: None)

            self.assertEqual(len(set(first_run + second_run)), 4)
            for backups in (first_run, second_run):
                self.assertEqual(backups[0].read_bytes(), first.read_bytes())
                self.assertEqual(backups[1].read_bytes(), second.read_bytes())
                self.assertEqual(backups[0].parent.name, "backup")

    def test_insufficient_space_stops_before_copying(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            first = root / "previous.xlsm"
            second = root / "new.xlsm"
            first.write_bytes(b"one")
            second.write_bytes(b"two")

            with patch("core.services.lks_merge_service.shutil.disk_usage", return_value=SimpleNamespace(free=0)):
                with self.assertRaisesRegex(OSError, "Not enough free space"):
                    _backup_inputs(first, second, root / "output", log=lambda _: None)
            self.assertEqual(list((root / "output" / "backup").iterdir()), [])

    def test_adds_tras_by_date_from_both_sources(self):
        class Sheet:
            def __init__(self, rows):
                self.rows = rows
                self.UsedRange = SimpleNamespace(Row=1, Rows=SimpleNamespace(Count=len(rows) + 5))

            def Cells(self, row, col):
                return SimpleNamespace(Value2=self.rows[row - 6][col == 15])

        class Workbook:
            def __init__(self, rows):
                self.sheet = Sheet(rows)

            def Worksheets(self, name):
                self_name = "Summary (SM INSTALLATION)"
                assert name == self_name
                return self.sheet

        first = Workbook([(46320, 2), ("JUMLAH", 2)])
        second = Workbook([(46320, 3), ("Unknown date", 1), ("JUMLAH", 4)])
        counts = _collect_tras([first, second])
        self.assertEqual(counts[date(2026, 10, 25)], 5)
        self.assertEqual(counts[None], 1)

    def test_skeleton_keeps_tras_only_in_first_output(self):
        values = [None] * 18
        values[1] = "12345678"
        values[5] = "01"
        values[7] = "KMRT0001"
        values[8] = datetime(2026, 11, 22)
        values[14] = "Hari Biasa"
        row = MergeRow(0, 3, 3, tuple(values))

        with TemporaryDirectory() as directory:
            first = Path(directory) / "first.xlsm"
            balance = Path(directory) / "balance.xlsm"
            _make_skeleton(first, [row], {date(2026, 11, 22): 5})
            _make_skeleton(balance, [row], {})
            for path, expected in ((first, 5), (balance, None)):
                workbook = load_workbook(path, read_only=True, keep_vba=True)
                try:
                    sheet = workbook["Summary (SM INSTALLATION)"]
                    self.assertEqual(sheet["O6"].value, expected)
                finally:
                    workbook.close()


if __name__ == "__main__":
    unittest.main()
