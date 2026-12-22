import sys
from pathlib import Path

import pandas as pd
import pytest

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


def test_sample_data_finds_every_planted_error():
    result = rec.reconcile(rec.read_ledger(ROOT / "sample_data/our_ledger.xlsx"),
                           rec.read_ledger(ROOT / "sample_data/their_statement.xlsx"))
    counts = result["status"].value_counts().to_dict()
    counts.pop(rec.MATCHED)
    assert counts == {rec.AMOUNT_DIFF: 2, rec.DATE_DIFF: 1, rec.POSSIBLE: 1,
                      rec.DUP_OURS: 1, rec.ONLY_OURS: 2, rec.ONLY_THEIRS: 1}
    balance_gap = result["our_amount"].sum() - result["their_amount"].sum()
    assert balance_gap == pytest.approx(result["difference"].sum())
