import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from core.excel_handler import ExcelHandler
from core.output_paths import next_available_path


class OutputPathTests(unittest.TestCase):
    def test_repeated_names_get_numbered_without_touching_old_files(self):
        with tempfile.TemporaryDirectory() as directory:
            base = Path(directory) / "LKS (sample).xlsm"
            base.write_bytes(b"manual edits")
            second = next_available_path(base)
            self.assertEqual(second.name, "LKS (sample) (2).xlsm")
            second.write_bytes(b"second run")
            self.assertEqual(next_available_path(base).name, "LKS (sample) (3).xlsm")
            self.assertEqual(base.read_bytes(), b"manual edits")
            self.assertEqual(second.read_bytes(), b"second run")

    def test_exclusive_save_refuses_to_replace_existing_workbook(self):
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "LKS.xlsm"
            output.write_bytes(b"existing workbook")
            handler = ExcelHandler(output, output_path=output)
            handler.wb = Workbook()
            with self.assertRaises(FileExistsError):
                handler.save_new()
            self.assertEqual(output.read_bytes(), b"existing workbook")

    def test_exclusive_save_creates_new_workbook(self):
        with tempfile.TemporaryDirectory() as directory:
            output = Path(directory) / "LKS.xlsm"
            handler = ExcelHandler(output, output_path=output)
            handler.wb = Workbook()
            handler.save_new()
            self.assertGreater(output.stat().st_size, 0)
