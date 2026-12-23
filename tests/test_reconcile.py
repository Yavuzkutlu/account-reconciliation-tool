import sys
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).parent.parent
sys.path.insert(0, str(ROOT))
import reconcile as rec  # noqa: E402


def ledger(*rows):
    return pd.DataFrame(rows, columns=["Date", "Document_No", "Description", "Debit", "Credit"])


def statuses(ours, theirs):
    return list(rec.reconcile(ours, theirs)["status"])


def test_same_entry_on_opposite_sides_matches():
    ours = ledger(["2026-01-05", "INV-1", "", 100.10, 0])
    theirs = ledger(["2026-01-06", "inv 1", "", 0, 100.10])
    assert statuses(ours, theirs) == [rec.MATCHED]


def test_same_side_is_not_a_match():
    ours = ledger(["2026-01-05", "INV-1", "", 100, 0])
    result = rec.reconcile(ours, ours)
    assert result["difference"].tolist() == [200]


def test_amount_difference():
    ours = ledger(["2026-01-05", "INV-1", "", 100, 0])
    theirs = ledger(["2026-01-05", "INV-1", "", 0, 130])
    result = rec.reconcile(ours, theirs)
    assert result.loc[0, "status"] == rec.AMOUNT_DIFF
    assert result.loc[0, "difference"] == -30


def test_date_tolerance():
    ours = ledger(["2026-01-05", "INV-1", "", 100, 0])
    on_limit = ledger(["2026-01-08", "INV-1", "", 0, 100])
    over_limit = ledger(["2026-01-09", "INV-1", "", 0, 100])
    assert statuses(ours, on_limit) == [rec.MATCHED]
    assert statuses(ours, over_limit) == [rec.DATE_DIFF]


def test_duplicate_is_reported_once():
    row = ["2026-01-05", "INV-1", "", 100, 0]
    theirs = ledger(["2026-01-05", "INV-1", "", 0, 100])
    assert statuses(ledger(row, row), theirs) == [rec.MATCHED, rec.DUP_OURS]


def test_wrong_document_number_is_only_a_possible_match():
    ours = ledger(["2026-01-05", "INV-18", "", 100, 0])
    theirs = ledger(["2026-01-05", "INV-81", "", 0, 100])
    assert statuses(ours, theirs) == [rec.POSSIBLE]


def test_missing_entries():
    ours = ledger(["2026-01-05", "INV-1", "", 100, 0])
    theirs = ledger(["2026-03-05", "INV-2", "", 0, 250])
    assert statuses(ours, theirs) == [rec.ONLY_OURS, rec.ONLY_THEIRS]


def test_turkish_column_names():
    ours = pd.DataFrame([["2026-01-05", "F-1", "", 100, 0]],
                        columns=["Tarih", "Belge No", "Açıklama", "Borç", "Alacak"])
    theirs = ledger(["2026-01-05", "F-1", "", 0, 100])
    assert statuses(ours, theirs) == [rec.MATCHED]


def test_uppercase_turkish_columns_and_text_dates():
    ours = pd.DataFrame([["05.01.2026", "F-1", "", 100, 0]],
                        columns=["TARİH", "BELGE NO", "AÇIKLAMA", "BORÇ", "ALACAK"])
    theirs = ledger(["2026-01-05", "F-1", "", 0, 100])
    assert statuses(ours, theirs) == [rec.MATCHED]


def test_missing_column_gives_clear_error():
    ours = ledger(["2026-01-05", "INV-1", "", 100, 0])
    with pytest.raises(ValueError, match="credit"):
        rec.reconcile(ours, ours.drop(columns="Credit"))


def test_turkish_text_amounts():
    assert rec.parse_amount("1.234,56", "") == 1234.56
    assert rec.parse_amount("1.234", "") == 1234
    assert rec.parse_amount("1.234.567,8", "") == 1234567.8
    assert rec.parse_amount("1234,5", "") == 1234.5
    assert rec.parse_amount(" -1.234,56 ", "") == -1234.56
    assert rec.parse_amount("  ", "") == 0


def test_real_numbers_are_not_changed():
    assert rec.parse_amount(1.234, "") == 1.234
    assert rec.parse_amount(1234, "") == 1234


@pytest.mark.parametrize("text", ["1234.56", "1.23", "1,234", "1,234.56", "0.500", "100 TL", "N/A"])
def test_unclear_text_amount_is_an_error(text):
    with pytest.raises(ValueError, match="cannot read amount"):
        rec.parse_amount(text, "")


def test_text_amounts_in_an_excel_file(tmp_path):
    # pandas turns the text "1.234" into the number 1.234 unless told not to.
    path = tmp_path / "ledger.xlsx"
    ledger(["2026-01-05", "INV-1", "", "1.234", None],
           ["2026-01-06", "INV-2", "", None, "2.500"]).to_excel(path, index=False)
    table = rec.prepare(rec.read_ledger(path), "our ledger")
    assert table["amount"].tolist() == [123400, -250000]


@pytest.mark.parametrize("text", ["1234.56", "N/A"])
def test_amount_error_names_the_file_and_excel_row(tmp_path, text):
    # The header is row 1 and row 3 is empty, so the bad amount is in row 4.
    path = tmp_path / "ledger.xlsx"
    ledger(["2026-01-05", "INV-1", "", 100, 0],
           [None, None, None, None, None],
           ["2026-01-06", "INV-2", "", 0, text]).to_excel(path, index=False)
    with pytest.raises(ValueError, match="their statement, row 4, credit"):
        rec.prepare(rec.read_ledger(path), "their statement")


@pytest.mark.parametrize("error", ["#REF!", "#N/A", "#DIV/0!"])
def test_excel_error_names_the_file_and_cell(tmp_path, error):
    # openpyxl saves these texts as real Excel errors, not as text.
    path = tmp_path / "ledger.xlsx"
    ledger(["2026-01-05", "INV-1", "", 100, 0],
           ["2026-01-06", "INV-2", "", error, 0]).to_excel(path, index=False)
    with pytest.raises(ValueError, match=f"ledger.xlsx, cell D3: Excel error {error}"):
        rec.read_ledger(path)


def test_one_entry_recorded_in_two_parts():
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 1000.10])
    theirs = ledger(["2026-01-05", "TR-51", "", 600.05, 0],
                    ["2026-01-06", "TR-52", "", 400.05, 0])
    result = rec.reconcile(ours, theirs)
    # Every entry keeps its own row, and the group adds up to zero.
    assert result["status"].tolist() == [rec.GROUP] * 3
    assert result["group"].tolist() == [1, 1, 1]
    assert result["difference"].tolist() == [-1000.10, 600.05, 400.05]


def test_our_three_parts_match_one_entry_of_theirs():
    ours = ledger(["2026-01-05", "A", "", 500, 0],
                  ["2026-01-05", "B", "", 300, 0],
                  ["2026-01-05", "C", "", 200, 0])
    theirs = ledger(["2026-01-05", "X", "", 0, 1000])
    assert statuses(ours, theirs) == [rec.GROUP] * 4


def test_group_date_tolerance():
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 1000])
    on_limit = ledger(["2026-01-05", "A", "", 600, 0], ["2026-01-08", "B", "", 400, 0])
    over_limit = ledger(["2026-01-05", "A", "", 600, 0], ["2026-01-09", "B", "", 400, 0])
    assert statuses(ours, on_limit) == [rec.GROUP] * 3
    assert rec.GROUP not in statuses(ours, over_limit)


def test_group_parts_must_have_the_same_sign():
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 1000])
    theirs = ledger(["2026-01-05", "A", "", 1500, 0], ["2026-01-05", "B", "", 0, 500])
    assert rec.GROUP not in statuses(ours, theirs)


def test_zero_amount_is_not_part_of_a_group():
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 1000])
    theirs = ledger(["2026-01-05", "A", "", 600, 0], ["2026-01-05", "B", "", 400, 0],
                    ["2026-01-05", "C", "", 0, 0])
    assert statuses(ours, theirs) == [rec.GROUP] * 3 + [rec.ONLY_THEIRS]


def test_two_possible_combinations_are_unclear():
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 1000])
    theirs = ledger(["2026-01-05", "A", "", 600, 0], ["2026-01-05", "B", "", 400, 0],
                    ["2026-01-05", "C", "", 700, 0], ["2026-01-05", "D", "", 300, 0])
    assert statuses(ours, theirs) == [rec.UNCLEAR] * 5


def test_parts_that_fit_two_entries_are_unclear():
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 1000], ["2026-01-05", "PAY-8", "", 0, 1000])
    theirs = ledger(["2026-01-05", "A", "", 600, 0], ["2026-01-05", "B", "", 400, 0])
    assert statuses(ours, theirs) == [rec.UNCLEAR] * 4


def test_group_total_is_not_shown_as_minus_zero():
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 0.8])
    theirs = ledger(["2026-01-05", "A", "", 0.1, 0], ["2026-01-05", "B", "", 0.7, 0])
    summary = rec.summarize(rec.reconcile(ours, theirs))
    assert str(summary.loc[rec.GROUP, "sum"]) == "0.0"


def test_group_in_the_report(tmp_path):
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 1000])
    theirs = ledger(["2026-01-05", "A", "", 600, 0], ["2026-01-06", "B", "", 400, 0])
    rec.write_report(rec.reconcile(ours, theirs), tmp_path / "report.xlsx")
    sheet = load_workbook(tmp_path / "report.xlsx")["Exceptions"]
    assert [cell.value for cell in sheet[1]] == rec.HEADERS
    assert [cell.value for cell in sheet["B"]] == ["Group", 1, 1, 1]
    assert sheet["C2"].number_format == "dd.mm.yyyy"
    assert sheet["E2"].number_format == rec.MONEY


def unclear_example():
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 1000])
    theirs = ledger(["2026-01-05", "A", "", 600, 0], ["2026-01-06", "B", "", 400, 0],
                    ["2026-01-07", "C", "", 400, 0])
    return rec.reconcile(ours, theirs)


def test_unclear_entries_appear_once_with_their_options():
    results = unclear_example()
    assert results["status"].tolist() == [rec.UNCLEAR] * 4
    assert results["group"].tolist() == ["Option 1 or 2", "Option 1 or 2", "Option 1", "Option 2"]
    # Nothing is chosen, so the difference is still there: 1,000 against 1,400.
    assert results["difference"].sum() == 400


def test_entry_outside_the_options_is_still_missing():
    ours = ledger(["2026-01-05", "PAY-7", "", 0, 1000], ["2026-01-05", "INV-1", "", 55, 0])
    theirs = ledger(["2026-01-05", "A", "", 600, 0], ["2026-01-05", "B", "", 400, 0],
                    ["2026-01-05", "C", "", 400, 0])
    assert statuses(ours, theirs) == [rec.UNCLEAR] * 4 + [rec.ONLY_OURS]


def test_summary_says_what_to_do_next(tmp_path):
    rec.write_report(unclear_example(), tmp_path / "report.xlsx")
    sheet = load_workbook(tmp_path / "report.xlsx")["Summary"]
    steps = {row[0].value: row[3].value for row in sheet.iter_rows(min_row=9)}
    assert steps[rec.UNCLEAR] == rec.NEXT_STEPS[rec.UNCLEAR]
    # A category without entries needs no action.
    assert steps[rec.AMOUNT_DIFF] is None


def test_every_status_has_a_next_step():
    assert list(rec.NEXT_STEPS) == rec.STATUSES


def test_sample_data_finds_every_planted_error():
    result = rec.reconcile(rec.read_ledger(ROOT / "sample_data/our_ledger.xlsx"),
                           rec.read_ledger(ROOT / "sample_data/their_statement.xlsx"))
    counts = result["status"].value_counts().to_dict()
    counts.pop(rec.MATCHED)
    assert counts == {rec.AMOUNT_DIFF: 2, rec.DATE_DIFF: 1, rec.POSSIBLE: 1, rec.GROUP: 3,
                      rec.UNCLEAR: 4, rec.DUP_OURS: 1, rec.ONLY_OURS: 2, rec.ONLY_THEIRS: 1}
    balance_gap = result["our_amount"].sum() - result["their_amount"].sum()
    assert balance_gap == pytest.approx(result["difference"].sum())
