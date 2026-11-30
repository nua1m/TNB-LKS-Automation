"""Export a reviewed LKS workbook to upload-ready PDFs using local Excel."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory

from pypdf import PdfReader, PdfWriter

from core.so_utils import clean_so


SUMMARY_SHEET = "Summary (SM INSTALLATION)"
KPI_SHEET = "KPI"
CLAIM_SHEET = "CLAIM"
ATTACHMENT_SHEET = "ATTACHMENT"
FIRST_DATA_ROW = 3
SUMMARY_FIRST_DATE_ROW = 6
ATTACHMENT_PAGES_PER_FILE = 4


def _column_values(sheet, column: str, first_row: int) -> list:
    last_row = sheet.UsedRange.Row + sheet.UsedRange.Rows.Count - 1
    if last_row < first_row:
        return []
    values = sheet.Range(f"{column}{first_row}:{column}{last_row}").Value2
    if last_row == first_row:
        return [values]
    return [row[0] for row in values]


def _hide_blank_runs(sheet, rows: list[int]) -> None:
    if not rows:
        return
    start = previous = rows[0]
    for row in rows[1:] + [None]:
        if row is not None and row == previous + 1:
            previous = row
            continue
        sheet.Rows(f"{start}:{previous}").Hidden = True
        if row is not None:
            start = previous = row


def _prepare_summary(sheet) -> int:
    dates = _column_values(sheet, "A", SUMMARY_FIRST_DATE_ROW)
    total_offset = next(
        (index for index, value in enumerate(dates) if str(value or "").strip().upper() == "JUMLAH"),
        None,
    )
    if total_offset is None:
        raise ValueError("Could not find the JUMLAH row in the SUMMARY sheet.")
    blank_rows = [
        SUMMARY_FIRST_DATE_ROW + index
        for index, value in enumerate(dates[:total_offset])
        if value is None or str(value).strip() == ""
    ]
    _hide_blank_runs(sheet, blank_rows)
    _fit_to_width(sheet, one_page_tall=True)
    return total_offset - len(blank_rows)


def _prepare_so_sheet(sheet, last_column: str) -> int:
    values = _column_values(sheet, "B", FIRST_DATA_ROW)
    nonempty = [index for index, value in enumerate(values) if clean_so(value)]
    if not nonempty:
        raise ValueError(f"{sheet.Name} has no SOs in column B.")
    last_row = FIRST_DATA_ROW + nonempty[-1]
    blanks = [FIRST_DATA_ROW + index for index, value in enumerate(values[:nonempty[-1] + 1]) if not clean_so(value)]
    _hide_blank_runs(sheet, blanks)
    sheet.PageSetup.PrintArea = f"$A$1:${last_column}${last_row}"
    sheet.PageSetup.PrintTitleRows = "$1:$2"
    _fit_to_width(sheet, one_page_tall=False)
    return len(nonempty)


def _fit_to_width(sheet, *, one_page_tall: bool) -> None:
    setup = sheet.PageSetup
    setup.Zoom = False
    setup.FitToPagesWide = 1
    setup.FitToPagesTall = 1 if one_page_tall else False


def _split_attachment_pdf(source: Path, destination_dir: Path) -> list[Path]:
    paths: list[Path] = []
    with source.open("rb") as stream:
        reader = PdfReader(stream)
        if not reader.pages:
            raise ValueError("Excel generated an empty ATTACHMENT PDF.")
        part_count = (len(reader.pages) + ATTACHMENT_PAGES_PER_FILE - 1) // ATTACHMENT_PAGES_PER_FILE
        for start in range(0, len(reader.pages), ATTACHMENT_PAGES_PER_FILE):
            writer = PdfWriter()
            for page in reader.pages[start:start + ATTACHMENT_PAGES_PER_FILE]:
                writer.add_page(page)
            name = "Att.pdf" if part_count == 1 else f"Att Part {len(paths) + 1}.pdf"
            path = destination_dir / name
            with path.open("wb") as output:
                writer.write(output)
            paths.append(path)
    return paths


def export_lks_pdfs(source: Path, log=print) -> dict:
    source = Path(source).resolve()
    if not source.is_file() or source.suffix.lower() != ".xlsm":
        raise ValueError("Select a completed LKS .xlsm workbook.")

    import win32com.client as win32

    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    excel.EnableEvents = False
    excel.AutomationSecurity = 3
    workbook = None
    try:
        log("Opening LKS read-only in a separate Excel process...")
        workbook = excel.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True)
        summary = workbook.Worksheets(SUMMARY_SHEET)
        kpi = workbook.Worksheets(KPI_SHEET)
        claim = workbook.Worksheets(CLAIM_SHEET)
        attachment = workbook.Worksheets(ATTACHMENT_SHEET)

        summary_dates = _prepare_summary(summary)
        _fit_to_width(kpi, one_page_tall=True)
        claim_sos = _prepare_so_sheet(claim, "R")
        attachment_sos = _prepare_so_sheet(attachment, "H")
        log(f"SUMMARY dates: {summary_dates}; CLAIM SOs: {claim_sos}; ATTACHMENT SOs: {attachment_sos}.")

        base = source.parent / "PDF Exports"
        base.mkdir(exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
        output_dir = base / f"{source.stem} {stamp}"
        with TemporaryDirectory(prefix=".pdf-working-", dir=base) as temporary:
            working = Path(temporary)
            summary_path = working / "Summary & KPI.pdf"
            claim_path = working / "Claim.pdf"
            attachment_full = working / "attachment-full.pdf"
            summary.Select(Replace=True)
            kpi.Select(Replace=False)
            log("Exporting SUMMARY and KPI...")
            excel.ActiveSheet.ExportAsFixedFormat(0, str(summary_path))
            claim.Select(Replace=True)
            log("Exporting CLAIM...")
            claim.ExportAsFixedFormat(0, str(claim_path))
            attachment.Select(Replace=True)
            log("Exporting ATTACHMENT and splitting into four-page files...")
            attachment.ExportAsFixedFormat(0, str(attachment_full))
            attachment_paths = _split_attachment_pdf(attachment_full, working)
            attachment_full.unlink()

            for path in (summary_path, claim_path, *attachment_paths):
                if not path.is_file() or path.stat().st_size == 0:
                    raise OSError(f"PDF export failed: {path.name}")
            working.rename(output_dir)
        log(f"Created {len(attachment_paths)} ATTACHMENT PDF file(s) in {output_dir}.")
        return {
            "output_dir": str(output_dir),
            "summary_path": str(output_dir / summary_path.name),
            "claim_path": str(output_dir / claim_path.name),
            "attachment_paths": [str(output_dir / path.name) for path in attachment_paths],
            "summary_dates": summary_dates,
            "claim_sos": claim_sos,
            "attachment_sos": attachment_sos,
        }
    finally:
        try:
            if workbook is not None:
                workbook.Close(SaveChanges=False)
        finally:
            excel.Quit()
