import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace

from pypdf import PdfReader, PdfWriter

from core.services.pdf_export_service import (
    _hide_blank_runs,
    _prepare_summary,
    _prepare_so_sheet,
    _split_attachment_pdf,
)


class FakeSheet:
    def __init__(self, name, values):
        self.Name = name
        self.values = values
        self.UsedRange = SimpleNamespace(Row=1, Rows=SimpleNamespace(Count=len(values) + 2))
        self.PageSetup = SimpleNamespace(PrintArea=None, PrintTitleRows=None, Zoom=None, FitToPagesWide=None, FitToPagesTall=None)
        self.hidden = []

    def Range(self, address):
        return SimpleNamespace(Value2=tuple((value,) for value in self.values))

    def Rows(self, address):
        item = SimpleNamespace(Hidden=False)
        self.hidden.append((address, item))
        return item


class PdfExportServiceTests(unittest.TestCase):
    def test_summary_hides_only_undated_table_rows(self):
        sheet = FakeSheet("SUMMARY", [46357, None, 46359, "JUMLAH", None])
        sheet.UsedRange.Rows.Count = 10
        count = _prepare_summary(sheet)
        self.assertEqual(count, 2)
        self.assertEqual([address for address, _ in sheet.hidden], ["7:7"])
        self.assertEqual(sheet.PageSetup.FitToPagesTall, 1)

    def test_excludes_blank_so_rows_inside_print_range(self):
        sheet = FakeSheet("CLAIM", ["SO-1", None, "SO-2", None, None])
        count = _prepare_so_sheet(sheet, "R")
        self.assertEqual(count, 2)
        self.assertEqual(sheet.PageSetup.PrintArea, "$A$1:$R$5")
        self.assertEqual([address for address, _ in sheet.hidden], ["4:4"])
        self.assertEqual(sheet.PageSetup.FitToPagesWide, 1)
        self.assertEqual(sheet.PageSetup.FitToPagesTall, False)

    def test_groups_consecutive_blank_rows(self):
        sheet = FakeSheet("CLAIM", [])
        _hide_blank_runs(sheet, [4, 5, 6, 9])
        self.assertEqual([address for address, _ in sheet.hidden], ["4:6", "9:9"])

    def test_attachment_is_split_by_pages_not_sos(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "attachment.pdf"
            writer = PdfWriter()
            for _ in range(9):
                writer.add_blank_page(width=595, height=842)
            with source.open("wb") as stream:
                writer.write(stream)

            parts = _split_attachment_pdf(source, root)
            self.assertEqual([len(PdfReader(path).pages) for path in parts], [4, 4, 1])
            self.assertEqual([path.name for path in parts], [
                "Att Part 1.pdf", "Att Part 2.pdf", "Att Part 3.pdf",
            ])

    def test_single_attachment_file_has_short_name(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            source = root / "attachment.pdf"
            writer = PdfWriter()
            writer.add_blank_page(width=595, height=842)
            with source.open("wb") as stream:
                writer.write(stream)

            parts = _split_attachment_pdf(source, root)
            self.assertEqual([path.name for path in parts], ["Att.pdf"])


if __name__ == "__main__":
    unittest.main()
