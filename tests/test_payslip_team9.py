import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook

from core.services.payslip_service import (
    ADDITIONAL_TEAM_SHEET,
    DEFAULT_CALC_PATH,
    SupervisorCalculation,
    TeamCalculation,
    WorkerIdentity,
    build_entries,
    create_calculation_workbook,
    load_claim_counts,
)


class PayslipTeam9Tests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.root = Path(self.temp_dir.name)
        self.lks_path = self.root / "team9.xlsm"
        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "CLAIM"
        sheet.append(["Labor", "Voltage", "Hari Biasa / Hujung Minggu / Cuti Umum", "REMARKS 2"])
        sheet.append(["KMRT0009", "01", "HARI BIASA", ""])
        sheet.append(["ZMRT0009", "02", "HUJUNG MINGGU", ""])
        sheet.append(["KMRT0009", "01", "HARI BIASA", "kiv"])
        workbook.save(self.lks_path)
        workbook.close()

    def tearDown(self):
        self.temp_dir.cleanup()

    def test_team9_claims_are_counted(self):
        summary = load_claim_counts([self.lks_path])
        self.assertEqual(summary.counted_rows, 3)
        self.assertEqual(summary.skipped_rows, 0)
        self.assertEqual(summary.counts_by_team["KMRT0009"], (1, 0, 0, 1, 0, 0))
        self.assertEqual(summary.kiv_counts_by_team["KMRT0009"], (1, 0))

    def test_appointment_uses_kiv_rates_once(self):
        workbook = load_workbook(self.lks_path)
        try:
            sheet = workbook["CLAIM"]
            sheet.append(["KMRT0009", "02", "HARI BIASA", "appointment"])
            sheet.append(["KMRT0009", "01", "HARI BIASA", "KIV / APPOINTMENT"])
            workbook.save(self.lks_path)
        finally:
            workbook.close()

        summary = load_claim_counts([self.lks_path])
        self.assertEqual(summary.counted_rows, 5)
        self.assertEqual(summary.counts_by_team["KMRT0009"], (1, 0, 0, 1, 0, 0))
        self.assertEqual(summary.kiv_counts_by_team["KMRT0009"], (2, 1))
        calc_path, _ = create_calculation_workbook(
            DEFAULT_CALC_PATH, self.root, "November 2026", date(2026, 11, 30), [self.lks_path]
        )
        calculation = load_workbook(calc_path, read_only=True)
        try:
            self.assertEqual(calculation[ADDITIONAL_TEAM_SHEET]["I5"].value, 2)
            self.assertEqual(calculation[ADDITIONAL_TEAM_SHEET]["J5"].value, 1)
        finally:
            calculation.close()

    def test_calculation_sheet_includes_team9_and_supervisor(self):
        path, _ = create_calculation_workbook(
            DEFAULT_CALC_PATH, self.root, "November 2026", date(2026, 11, 30), [self.lks_path]
        )
        workbook = load_workbook(path, read_only=True)
        try:
            sheet = workbook[ADDITIONAL_TEAM_SHEET]
            self.assertEqual(sheet["B5"].value, "KMRT0009")
            self.assertEqual([sheet[f"{col}5"].value for col in "CDEFGHIJ"], [1, 0, 0, 1, 0, 0, 1, 0])
            self.assertIn("K5", sheet["M5"].value)
            self.assertIn("L5", sheet["N5"].value)
            self.assertIn("Q5", workbook.active["J53"].value)
            self.assertEqual(workbook.active["P53"].value, "=J53-180")
        finally:
            workbook.close()

    def test_team9_worker_mapping_creates_both_payslips(self):
        team = TeamCalculation(
            "KMRT0009", (1, 0, 0, 1, 0, 0), (1, 0),
            28.5, 35.5, 43.5, 53.5, -136.5, -126.5,
        )
        members = {
            "KMRT0009": {
                role: WorkerIdentity("KMRT0009", "KMRT0009", "KMRS0001", role, "TEST", role, role)
                for role in ("helper", "installer")
            }
        }
        entries, warnings = build_entries(
            [team], SupervisorCalculation((1, 0, 0, 1, 0, 0), 11, -169, (1, 0)),
            members, None, "November 2026", date(2026, 11, 30),
        )
        self.assertEqual({entry.role for entry in entries}, {"helper", "installer"})
        self.assertEqual({entry.team_code for entry in entries}, {"KMRT0009"})
        self.assertEqual(len(warnings), 1)  # This test intentionally omits the supervisor mapping.


if __name__ == "__main__":
    unittest.main()
