"""Shared payroll paths without importing Excel processing libraries."""
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parents[2]
AUTO_PAYSLIP_DIR = PROJECT_ROOT / "docs" / "Auto-Payslip"
DEFAULT_CALC_PATH = AUTO_PAYSLIP_DIR / "TNBGAJICALCULATION.xlsx"
DEFAULT_MASTER_PATH = AUTO_PAYSLIP_DIR / "CONSTRUCTION TEAM BSG.xlsx"
DEFAULT_PAYSLIP_TEMPLATE_PATH = AUTO_PAYSLIP_DIR / "Masburan Salary Template.xlsx"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "results" / "payslips"
DEFAULT_LKS_SAMPLE_PATH = AUTO_PAYSLIP_DIR / "LKS Sample.xlsm"
