"""Journal Entry Risk Checks

Reads a journal and lists the lines that an auditor may want to look at.
A flag is a reason to look closer, not proof of an error or fraud.

Usage:
    python journal_checks.py journal.xlsx -o journal_report.xlsx
"""

import argparse

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.properties import PageSetupProperties

from reconcile import MONEY, clean_table, read_ledger, style_header

COLUMNS = ["date", "entry_no", "account", "description", "debit", "credit"]

WEEKEND = "Weekend"
ROUND = "Large round amount"
REPEATED = "Repeated amount"
EMPTY = "Empty description"
CHECKS = [WEEKEND, ROUND, REPEATED, EMPTY]

ROUND_LIMIT = 10000  # smallest amount that counts as large
ROUND_UNIT = 1000    # a round amount is an exact multiple of this

NOTE = "A flag is a reason to look closer, not proof of an error or fraud."


# --------------------------------------------------------------- 1. Check

def check_journal(table, round_limit=ROUND_LIMIT):
    """Return every journal line with the reasons to look at it, if any."""
    table = clean_table(table, COLUMNS, "journal")
    for index, value in table["entry_no"].isna().items():
        if value:
            raise ValueError(f"journal, row {index + 2}: no entry number")
    table["entry_no"] = table["entry_no"].astype(str)
    table["account"] = table["account"].fillna("").astype(str)
    # Whole cents, because decimals such as 0.1 + 0.2 are not exact in Python.
    for column in ["debit", "credit"]:
        table[column] = (table[column] * 100).round().astype(int)

    # A line normally has a debit or a credit, and the other one is zero.
    amount = table[["debit", "credit"]].abs().max(axis=1)
    day = table["date"].dt.normalize()  # drops the time of day

    # In double entry, both sides of one entry have the same amount. That is
    # normal, so only lines from DIFFERENT entries count as repeated.
    same_lines = table.groupby([day, "account", "debit", "credit"])
    entries_with_same_line = same_lines["entry_no"].transform("nunique")

    flags = {
        WEEKEND: day.dt.day_of_week >= 5,  # Monday is 0, so Saturday is 5
        ROUND: (amount >= round_limit * 100) & (amount % (ROUND_UNIT * 100) == 0),
        REPEATED: (entries_with_same_line > 1) & (amount > 0),
        EMPTY: table["description"].astype(str).str.strip() == "",
    }
    table["reasons"] = ["; ".join(check for check in CHECKS if flags[check][index])
                        for index in table.index]
    return table


def count_flags(table):
    """Count the lines flagged by each check."""
    return {check: sum(check in reasons.split("; ") for reasons in table["reasons"])
            for check in CHECKS}


# -------------------------------------------------------------- 2. Report

def write_report(table, path):
    flagged = table[table["reasons"] != ""]

    book = Workbook()
    sheet = book.active
    sheet.title = "Summary"
    sheet.append(["Journal Entry Risk Checks"])
    sheet["A1"].font = Font(name="Calibri", bold=True, size=14)
    sheet.append([NOTE])
    sheet.append([])
    sheet.append(["Check", "Flagged lines"])
    style_header(sheet, 4)
    for check, count in count_flags(table).items():
        sheet.append([check, count])
    sheet.append(["Lines with at least one flag", len(flagged)])
    sheet.append(["Lines in the journal", len(table)])
    for row in (sheet.max_row - 1, sheet.max_row):
        for cell in sheet[row]:
            cell.font = Font(name="Calibri", bold=True)
    sheet.column_dimensions["A"].width = 44
    sheet.column_dimensions["B"].width = 16

    sheet = book.create_sheet("Flagged entries")
    sheet.append(["Excel row", "Reasons", "Date", "Entry no", "Account",
                  "Description", "Debit", "Credit"])
    style_header(sheet, 1)
    for index, line in flagged.iterrows():
        sheet.append([index + 2, line["reasons"], line["date"], line["entry_no"],
                      line["account"], line["description"],
                      line["debit"] / 100, line["credit"] / 100])
        sheet.cell(sheet.max_row, 3).number_format = "dd.mm.yyyy"
        sheet.cell(sheet.max_row, 7).number_format = MONEY
        sheet.cell(sheet.max_row, 8).number_format = MONEY
    for column, width in zip("ABCDEFGH", (11, 40, 12, 12, 12, 32, 14, 14)):
        sheet.column_dimensions[column].width = width
    sheet.freeze_panes = "A2"
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToHeight = 0
    sheet.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    sheet.auto_filter.ref = sheet.dimensions
    book.save(path)


def main():
    parser = argparse.ArgumentParser(description="Flag journal lines worth a closer look.")
    parser.add_argument("journal", help="Excel file with the journal")
    parser.add_argument("-o", "--output", default="journal_report.xlsx")
    parser.add_argument("--round-limit", type=int, default=ROUND_LIMIT,
                        help=f"smallest large round amount (default: {ROUND_LIMIT})")
    args = parser.parse_args()

    table = check_journal(read_ledger(args.journal), args.round_limit)
    write_report(table, args.output)
    for check, count in count_flags(table).items():
        print(f"{check:20} {count:5}")
    print(f"\n{NOTE}")
    print(f"Report saved to {args.output}")


if __name__ == "__main__":
    main()
