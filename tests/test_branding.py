import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(ROOT))
import branding  # noqa: E402
import journal_checks as jc  # noqa: E402
import reconcile as rec  # noqa: E402


def reconciliation_summary(folder):
    columns = ["Date", "Document_No", "Description", "Debit", "Credit"]
    ours = pd.DataFrame([["2026-01-05", "INV-1", "", 100.50, 0]], columns=columns)
    theirs = pd.DataFrame([["2026-01-05", "INV-1", "", 0, 100.50]], columns=columns)
    rec.write_report(rec.reconcile(ours, theirs), folder / "report.xlsx")
    return load_workbook(folder / "report.xlsx")["Summary"]


def journal_summary(folder):
    columns = ["Date", "Entry_No", "Account", "Description", "Debit", "Credit"]
    journal = pd.DataFrame([["2026-01-05", "1", "100", "Sale", 5, 0]], columns=columns)
    jc.write_report(jc.check_journal(journal), folder / "journal.xlsx")
    return load_workbook(folder / "journal.xlsx")["Summary"]


@pytest.mark.parametrize("make_summary, title", [
    (reconciliation_summary, "Account Reconciliation Summary"),
    (journal_summary, "Journal Entry Risk Checks"),
])
def test_both_reports_have_the_banner(tmp_path, make_summary, title):
    sheet = make_summary(tmp_path)
    first_row = [cell.value for cell in sheet[1]]
    assert first_row[0] == title
    assert first_row[-1] == branding.NAME
    assert len(sheet._images) == 1


def test_banner_does_not_move_the_amounts(tmp_path):
    sheet = reconciliation_summary(tmp_path)
    assert sheet["A4"].value == "Our closing balance"
    assert sheet["C4"].value == 100.50


def test_report_works_without_the_logo_file(tmp_path, monkeypatch):
    monkeypatch.setattr(branding, "LOGO", tmp_path / "missing.png")
    sheet = reconciliation_summary(tmp_path)
    assert sheet["A1"].value == "Account Reconciliation Summary"
    assert sheet._images == []
