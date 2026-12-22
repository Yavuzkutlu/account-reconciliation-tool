import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(ROOT))
import journal_checks as jc  # noqa: E402
from reconcile import read_ledger  # noqa: E402

# 5 January 2026 is a Monday.
COLUMNS = ["Date", "Entry_No", "Account", "Description", "Debit", "Credit"]


def journal(*rows):
    return pd.DataFrame(rows, columns=COLUMNS)


def reasons(*rows, **options):
    return jc.check_journal(journal(*rows), **options)["reasons"].tolist()


def test_ordinary_entry_is_not_flagged():
    # Both lines have the same amount, as in every double entry.
    assert reasons(["2026-01-05", "1", "100", "Sale", 1250, 0],
                   ["2026-01-05", "1", "600", "Sale", 0, 1250]) == ["", ""]


def test_weekend():
    assert reasons(["2026-01-09", "1", "100", "Friday", 5, 0],
                   ["2026-01-10", "2", "100", "Saturday", 6, 0],
                   ["2026-01-11", "3", "100", "Sunday", 7, 0],
                   ["2026-01-12", "4", "100", "Monday", 8, 0]) == ["", jc.WEEKEND, jc.WEEKEND, ""]


def test_large_round_amount():
    assert reasons(["2026-01-05", "1", "100", "On the limit", 10000, 0],
                   ["2026-01-05", "2", "100", "Credit side", 0, 25000],
                   ["2026-01-05", "3", "100", "Too small", 9000, 0],
                   ["2026-01-05", "4", "100", "Not round", 10500, 0],
                   ["2026-01-05", "5", "100", "Not round", 11000.01, 0],
                   ) == [jc.ROUND, jc.ROUND, "", "", ""]


def test_round_limit_can_be_changed():
    row = ["2026-01-05", "1", "100", "Sale", 10000, 0]
    assert reasons(row, round_limit=50000) == [""]


def test_repeated_amount():
    # The time of day does not matter, only the day.
    assert reasons(["2026-01-05 09:00", "1", "100", "Sale", 1250, 0],
                   ["2026-01-05 16:30", "2", "100", "Sale", 1250, 0]) == [jc.REPEATED] * 2


@pytest.mark.parametrize("other", [
    ["2026-01-06", "2", "100", "Other day", 1250, 0],
    ["2026-01-05", "1", "100", "Same entry", 1250, 0],
    ["2026-01-05", "2", "102", "Other account", 1250, 0],
    ["2026-01-05", "2", "100", "Other side", 0, 1250],
    ["2026-01-05", "2", "100", "Other amount", 1250.01, 0],
])
def test_not_a_repeated_amount(other):
    assert reasons(["2026-01-05", "1", "100", "Sale", 1250, 0], other) == ["", ""]


def test_different_credit_amounts_are_not_repeated():
    assert reasons(["2026-01-05", "1", "100", "Sale", 0, 1250],
                   ["2026-01-05", "2", "100", "Sale", 0, 900]) == ["", ""]


def test_zero_is_not_a_repeated_amount():
    assert reasons(["2026-01-05", "1", "100", "Note", 0, 0],
                   ["2026-01-05", "2", "100", "Note", 0, 0]) == ["", ""]


def test_empty_description():
    assert reasons(["2026-01-05", "1", "100", None, 5, 0],
                   ["2026-01-05", "2", "100", "  ", 6, 0]) == [jc.EMPTY] * 2


def test_one_line_can_have_several_reasons():
    assert reasons(["2026-01-10", "1", "100", None, 50000, 0]) == [
        f"{jc.WEEKEND}; {jc.ROUND}; {jc.EMPTY}"]


def test_turkish_columns_and_text_amounts():
    table = pd.DataFrame([["10.01.2026", 1, 100, "Satış", "1.234,56", None]],
                         columns=["TARİH", "FİŞ NO", "HESAP KODU", "AÇIKLAMA", "BORÇ", "ALACAK"])
    result = jc.check_journal(table)
    assert result["reasons"].tolist() == [jc.WEEKEND]
    assert result["debit"].tolist() == [123456]


def test_missing_entry_number_is_an_error():
    with pytest.raises(ValueError, match="journal, row 3: no entry number"):
        reasons(["2026-01-05", "1", "100", "Sale", 5, 0],
                ["2026-01-05", None, "600", "Sale", 0, 5])


def test_report_shows_the_note_and_only_flagged_lines(tmp_path):
    table = jc.check_journal(journal(["2026-01-05", "1", "100", "Sale", 5, 0],
                                     ["2026-01-10", "2", "100", "Sale", 7.25, 0]))
    jc.write_report(table, tmp_path / "report.xlsx")
    book = load_workbook(tmp_path / "report.xlsx")
    assert jc.NOTE in [cell.value for cell in book["Summary"]["A"]]
    sheet = book["Flagged entries"]
    assert sheet.max_row == 2
    # Row 3 is where this line is in the journal file.
    assert sheet["A2"].value == 3
    assert sheet["B2"].value == jc.WEEKEND
    assert sheet["G2"].value == 7.25


def test_sample_journal_finds_every_planted_case():
    result = jc.check_journal(read_ledger(ROOT / "sample_data/journal.xlsx"))
    assert result["debit"].sum() == result["credit"].sum()
    # Every planted entry has two lines.
    assert jc.count_flags(result) == {jc.WEEKEND: 4, jc.ROUND: 2, jc.REPEATED: 4, jc.EMPTY: 4}
    assert (result["reasons"] != "").sum() == 12
