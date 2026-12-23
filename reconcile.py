"""Account Reconciliation Tool

Compares our ledger for one customer or supplier with the statement that
the other party sent, and writes the differences to an Excel report.

Usage:
    python reconcile.py our_ledger.xlsx their_statement.xlsx -o report.xlsx
"""

import argparse
import re
from collections import Counter
from itertools import combinations
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from branding import add_banner, style_header

COLUMNS = ["date", "document_no", "description", "debit", "credit"]

# Turkish column names are accepted as well.
TURKISH_NAMES = {
    "tarih": "date",
    "belge no": "document_no",
    "açıklama": "description",
    "açiklama": "description",  # how Python lowercases "AÇIKLAMA"
    "borç": "debit",
    "alacak": "credit",
    # Used only by journal_checks.py.
    "fiş no": "entry_no",
    "hesap kodu": "account",
}

# An optional minus, then digits with or without dots between the thousands,
# then an optional comma with one or two decimals.
TURKISH_AMOUNT = re.compile(r"-?([1-9]\d{0,2}(\.\d{3})+|\d+)(,\d{1,2})?")

MATCHED = "Matched"
DATE_DIFF = "Date difference"
AMOUNT_DIFF = "Amount difference"
POSSIBLE = "Possible match"
GROUP = "Possible group match"
UNCLEAR = "Unclear group"
DUP_OURS = "Duplicate in our ledger"
DUP_THEIRS = "Duplicate in their statement"
ONLY_OURS = "Missing in their statement"
ONLY_THEIRS = "Missing in our ledger"

STATUSES = [MATCHED, DATE_DIFF, POSSIBLE, GROUP, UNCLEAR, AMOUNT_DIFF,
            DUP_OURS, DUP_THEIRS, ONLY_OURS, ONLY_THEIRS]

# Shown in the report, so that the reader knows how to continue.
NEXT_STEPS = {
    MATCHED: "Nothing to do",
    DATE_DIFF: "Check which date is right",
    POSSIBLE: "Compare the documents and confirm",
    GROUP: "Confirm that the parts belong together",
    UNCLEAR: "Check which option in the Group column is right",
    AMOUNT_DIFF: "Check the amount on the original document",
    DUP_OURS: "Check if we entered it twice",
    DUP_THEIRS: "Ask if they entered it twice",
    ONLY_OURS: "Ask the other party about it",
    ONLY_THEIRS: "Find the document and record it",
}

RESULT_COLUMNS = ["status", "group", "our_date", "our_document", "our_amount",
                  "their_date", "their_document", "their_amount",
                  "difference", "description"]


# ---------------------------------------------------------------- 1. Read

def check_for_excel_errors(path):
    """Stop if the first sheet has an error such as #REF!.

    pandas reads these cells as empty, so a broken amount would count as zero.
    """
    # data_only=True reads the saved result of a formula, not its text.
    sheet = load_workbook(path, data_only=True).worksheets[0]
    for row in sheet.iter_rows():
        for cell in row:
            if cell.data_type == "e":  # "e" means error
                raise ValueError(f"{Path(path).name}, cell {cell.coordinate}: "
                                 f"Excel error {cell.value}")


def read_ledger(path):
    """Read the first sheet exactly as it is stored: text stays text.

    Without dtype=object, pandas would turn the text "1.234" into the number
    1.234. The other two options make only empty cells count as empty, so that
    text such as "N/A" is not silently treated as zero.
    """
    check_for_excel_errors(path)
    return pd.read_excel(path, dtype=object, keep_default_na=False, na_values=[""])


def parse_date(value):
    """Read a date. Text such as 05.01.2026 means 5 January, not 1 May."""
    if isinstance(value, str) and re.match(r"\d{1,2}[./]", value.strip()):
        return pd.to_datetime(value.strip().replace("/", "."), format="%d.%m.%Y")
    return pd.to_datetime(value)


def parse_amount(value, place):
    """Read an amount. Text must be in the Turkish format, such as 1.234,56.

    Real Excel numbers are returned unchanged. `place` says where the value is,
    so that the error message can point to it.
    """
    if not isinstance(value, str):
        return value
    text = value.strip()
    if text == "":
        return 0
    if not TURKISH_AMOUNT.fullmatch(text):
        raise ValueError(f"{place}: cannot read amount '{text}' "
                         "(expected a format such as 1.234,56)")
    return float(text.replace(".", "").replace(",", "."))


def clean_table(table, columns, name):
    """Check the columns and read the dates and amounts.

    `name` is used in error messages. Row labels are kept, so the Excel row
    of a line is its label plus 2: row 1 is the header and pandas counts from 0.
    """
    names = [str(column).strip().replace("İ", "i").lower() for column in table.columns]
    table = table.set_axis([TURKISH_NAMES.get(column, column) for column in names], axis=1)
    missing = [column for column in columns if column not in table.columns]
    if missing:
        raise ValueError(f"Missing column(s) in {name}: {', '.join(missing)}")

    table = table[columns].dropna(how="all")
    for column in ["debit", "credit"]:
        table[column] = [parse_amount(value, f"{name}, row {index + 2}, {column}")
                         for index, value in table[column].items()]
        table[column] = pd.to_numeric(table[column]).fillna(0)
    table["date"] = [parse_date(value) for value in table["date"]]
    if table["date"].isna().any():
        raise ValueError(f"Some rows in {name} have no date")
    table["description"] = table["description"].fillna("")
    return table


def prepare(table, side):
    """Clean the table and add the two fields used for matching.

    `amount` is the effect on the balance from OUR point of view. An invoice
    we issue is a debit in our books but a credit in the customer's books,
    so the sign is reversed for their statement. Amounts are kept as whole
    cents, because decimals such as 0.1 + 0.2 are not exact in Python.
    """
    table = clean_table(table, COLUMNS, side)
    table["document_no"] = table["document_no"].fillna("").astype(str)

    net = table["debit"] - table["credit"]
    if side == "their statement":
        net = -net
    table["amount"] = (net * 100).round().astype(int)

    # "inv-0012 " and "INV 0012" should be treated as the same document.
    table["key"] = [re.sub(r"[^A-Z0-9]", "", text.upper()) for text in table["document_no"]]
    return table


# --------------------------------------------------------------- 2. Match

def split_duplicates(rows):
    """Separate repeated entries: same document number and same amount."""
    seen, unique, duplicates = set(), [], []
    for row in rows:
        identity = (row["key"], row["amount"])
        if row["key"] and identity in seen:
            duplicates.append(row)
        else:
            seen.add(identity)
            unique.append(row)
    return unique, duplicates


def take_pairs(ours, theirs, is_match):
    """Pair rows that satisfy `is_match` and remove them from both lists."""
    pairs = []
    for our_row in list(ours):
        for their_row in theirs:
            if is_match(our_row, their_row):
                pairs.append((our_row, their_row))
                ours.remove(our_row)
                theirs.remove(their_row)
                break
    return pairs


def days_apart(a, b):
    return abs((a["date"] - b["date"]).days)


def find_groups(singles, others, tolerance_days):
    """Find 2 or 3 rows in `others` whose total equals one row in `singles`."""
    groups = []
    for single in singles:
        # Parts must be close in date and have the same sign as the single row.
        # Two numbers have the same sign when their product is above zero.
        parts = [row for row in others
                 if days_apart(single, row) <= tolerance_days
                 and row["amount"] * single["amount"] > 0]
        for size in (2, 3):
            for group in combinations(parts, size):
                if sum(row["amount"] for row in group) == single["amount"]:
                    groups.append((single, group))
    return groups


def take_groups(ours, theirs, tolerance_days):
    """Return the clear groups and the unclear ones.

    If a row fits more than one group, we cannot know which group is right.
    All of those groups are unclear, and their rows stay in the lists. The
    rows of a clear group are removed from both lists.
    """
    groups = [([single], parts) for single, parts in find_groups(ours, theirs, tolerance_days)]
    groups += [(parts, [single]) for single, parts in find_groups(theirs, ours, tolerance_days)]

    times_used = Counter(row["id"] for our_rows, their_rows in groups
                         for row in [*our_rows, *their_rows])
    clear_groups, unclear_groups = [], []
    for our_rows, their_rows in groups:
        if all(times_used[row["id"]] == 1 for row in [*our_rows, *their_rows]):
            clear_groups.append((our_rows, their_rows))
            for row in our_rows:
                ours.remove(row)
            for row in their_rows:
                theirs.remove(row)
        else:
            unclear_groups.append((our_rows, their_rows))
    return clear_groups, unclear_groups


def option_labels(unclear_groups):
    """Say for each row which options it belongs to, such as "Option 1 or 2"."""
    labels = {}
    for number, (our_rows, their_rows) in enumerate(unclear_groups, start=1):
        for row in [*our_rows, *their_rows]:
            if row["id"] in labels:
                labels[row["id"]] += f" or {number}"
            else:
                labels[row["id"]] = f"Option {number}"
    return labels


def result(status, ours=None, theirs=None, group=""):
    our_amount = ours["amount"] if ours else 0
    their_amount = theirs["amount"] if theirs else 0
    return {
        "status": status,
        "group": group,
        "our_date": ours["date"] if ours else None,
        "our_document": ours["document_no"] if ours else "",
        "our_amount": our_amount / 100 if ours else None,
        "their_date": theirs["date"] if theirs else None,
        "their_document": theirs["document_no"] if theirs else "",
        "their_amount": their_amount / 100 if theirs else None,
        "difference": (our_amount - their_amount) / 100,
        "description": (ours or theirs)["description"],
    }


def reconcile(our_table, their_table, tolerance_days=3):
    """Compare two ledgers and return one row per entry or matched pair."""
    ours = prepare(our_table, "our ledger").to_dict("records")
    theirs = prepare(their_table, "their statement").to_dict("records")
    # Number the rows so that no two are ever equal when removing from a list.
    for number, row in enumerate(ours + theirs):
        row["id"] = number

    ours, our_duplicates = split_duplicates(ours)
    theirs, their_duplicates = split_duplicates(theirs)
    results = []

    # Step 1: same document number and same amount.
    for a, b in take_pairs(ours, theirs, lambda a, b:
                           a["key"] and a["key"] == b["key"] and a["amount"] == b["amount"]):
        status = MATCHED if days_apart(a, b) <= tolerance_days else DATE_DIFF
        results.append(result(status, a, b))

    # Step 2: same document number, different amount.
    for a, b in take_pairs(ours, theirs, lambda a, b: a["key"] and a["key"] == b["key"]):
        results.append(result(AMOUNT_DIFF, a, b))

    # Step 3: different document number, but same amount and close dates.
    # This is only a suggestion, so a person has to confirm it.
    for a, b in take_pairs(ours, theirs, lambda a, b:
                           a["amount"] == b["amount"] and days_apart(a, b) <= tolerance_days):
        results.append(result(POSSIBLE, a, b))

    # Step 4: one entry on one side, recorded in 2 or 3 parts on the other.
    # Every entry keeps its own row, and the rows share a group number.
    groups, unclear_groups = take_groups(ours, theirs, tolerance_days)
    for number, (our_rows, their_rows) in enumerate(groups, start=1):
        results += [result(GROUP, ours=row, group=number) for row in our_rows]
        results += [result(GROUP, theirs=row, group=number) for row in their_rows]

    # Step 5: rows that fit more than one group. Nothing is chosen, but every
    # row says which options it belongs to.
    labels = option_labels(unclear_groups)
    results += [result(UNCLEAR, ours=row, group=labels[row["id"]])
                for row in ours if row["id"] in labels]
    results += [result(UNCLEAR, theirs=row, group=labels[row["id"]])
                for row in theirs if row["id"] in labels]
    ours = [row for row in ours if row["id"] not in labels]
    theirs = [row for row in theirs if row["id"] not in labels]

    # Step 6: whatever is left exists on one side only.
    results += [result(DUP_OURS, ours=row) for row in our_duplicates]
    results += [result(DUP_THEIRS, theirs=row) for row in their_duplicates]
    results += [result(ONLY_OURS, ours=row) for row in ours]
    results += [result(ONLY_THEIRS, theirs=row) for row in theirs]
    return pd.DataFrame(results, columns=RESULT_COLUMNS)


def summarize(results):
    """Explain the balance difference by category."""
    summary = results.groupby("status")["difference"].agg(["count", "sum"])
    # Rounding can leave "-0.0", and adding 0 turns it into a normal zero.
    return summary.reindex(STATUSES, fill_value=0).round(2) + 0


# -------------------------------------------------------------- 3. Report

YELLOW = PatternFill("solid", fgColor="FFF2CC")
RED = PatternFill("solid", fgColor="F8CBAD")
MONEY = "#,##0.00;[Red]-#,##0.00;0.00"
HEADERS = ["Status", "Group", "Our date", "Our document", "Our amount",
           "Their date", "Their document", "Their amount",
           "Difference", "Description"]


def add_detail_sheet(book, title, rows):
    sheet = book.create_sheet(title)
    sheet.append(HEADERS)
    style_header(sheet, 1)
    for row in rows.itertuples(index=False):
        sheet.append([None if pd.isna(value) else value for value in row])
        for column in (3, 6):
            sheet.cell(sheet.max_row, column).number_format = "dd.mm.yyyy"
        for column in (5, 8, 9):
            sheet.cell(sheet.max_row, column).number_format = MONEY
        if row.status != MATCHED:
            # A group adds up to zero, although its single rows do not.
            no_effect = row.status == GROUP or row.difference == 0
            sheet.cell(sheet.max_row, 1).fill = YELLOW if no_effect else RED
    for column, width in enumerate([28, 14, 12, 16, 14, 12, 16, 14, 14, 32], start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.freeze_panes = "A2"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    sheet.auto_filter.ref = sheet.dimensions


def write_report(results, path):
    summary = summarize(results)
    our_balance = round(results["our_amount"].sum(), 2)
    their_balance = round(results["their_amount"].sum(), 2)
    difference = round(our_balance - their_balance, 2)
    explained = round(summary["sum"].sum(), 2)

    book = Workbook()
    sheet = book.active
    sheet.title = "Summary"
    add_banner(sheet, "Account Reconciliation Summary", columns=4)
    sheet.append([])
    sheet.append(["Balance", "", "Amount"])
    style_header(sheet, 3)
    sheet.append(["Our closing balance", "", our_balance])
    sheet.append(["Their closing balance (our point of view)", "", their_balance])
    sheet.append(["Difference to explain", "", difference])
    sheet.append([])
    sheet.append(["Category", "Entries", "Effect on difference", "What to do next"])
    style_header(sheet, 8)
    for status, count, total in summary.itertuples():
        next_step = NEXT_STEPS[status] if count else None
        sheet.append([status, int(count), float(total), next_step])
        sheet.cell(sheet.max_row, 4).alignment = Alignment(horizontal="left", indent=1)
    sheet.append(["Total explained", int(summary["count"].sum()), explained])
    sheet.append(["Unexplained difference", "", round(difference - explained, 2)])
    for row in (6, sheet.max_row - 1, sheet.max_row):
        for cell in sheet[row]:
            cell.font = Font(name="Calibri", bold=True)
    for row in range(4, sheet.max_row + 1):
        if row != 8:
            sheet.cell(row, 3).number_format = MONEY
    for column, width in zip("ABCD", (44, 12, 22, 54)):
        sheet.column_dimensions[column].width = width
    sheet.page_setup.orientation = "landscape"
    sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

    add_detail_sheet(book, "Exceptions", results[results["status"] != MATCHED])
    add_detail_sheet(book, "All entries", results)
    book.save(path)


def main():
    parser = argparse.ArgumentParser(description="Reconcile two account ledgers.")
    parser.add_argument("our_ledger", help="Excel file exported from our books")
    parser.add_argument("their_statement", help="Excel file sent by the other party")
    parser.add_argument("-o", "--output", default="reconciliation_report.xlsx")
    parser.add_argument("--days", type=int, default=3,
                        help="date tolerance in days (default: 3)")
    args = parser.parse_args()

    results = reconcile(read_ledger(args.our_ledger),
                        read_ledger(args.their_statement), args.days)
    write_report(results, args.output)
    print(summarize(results).rename(columns={"count": "entries", "sum": "effect"}).to_string())
    print(f"\nDifference: {results['difference'].sum():,.2f}")
    print(f"Report saved to {args.output}")


if __name__ == "__main__":
    main()
