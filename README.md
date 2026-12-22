# Account Reconciliation Tool

[![Tests](https://github.com/Yavuzkutlu/recon/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/Yavuzkutlu/recon/actions/workflows/tests.yml)

A small Python tool that compares two account ledgers and explains why their balances differ.

Companies regularly check their customer and supplier balances against the other party's statement. When the balances do not agree, someone has to find the entries behind the difference. This tool does the first pass and writes the result to an Excel report.

![Example report](docs/report.png)

## What it finds

| Category | Meaning |
|---|---|
| Matched | Same document and amount, dates within 3 days |
| Date difference | Same document and amount, recorded further apart |
| Possible match | Same amount and close dates, but a different document number |
| Possible group match | One entry on one side equals the total of 2 or 3 entries on the other, with close dates |
| Amount difference | Same document, different amount |
| Duplicate | Same document and amount entered twice in one ledger |
| Missing | Entry exists on one side only |

The Summary sheet shows how much each category contributes to the balance difference. Its Entries column counts report rows: a matched pair is one row, while every entry in a group has its own row.

In a group, the rows share a number in the Group column and their differences add up to zero.

## How to run it

```bash
pip install -r requirements.txt
python reconcile.py sample_data/our_ledger.xlsx sample_data/their_statement.xlsx -o my_report.xlsx
```

Use `--days` to change the date tolerance, for example `--days 5`.

Both Excel files need these columns: `Date`, `Document_No`, `Description`, `Debit`, `Credit`. The Turkish names `Tarih`, `Belge No`, `Açıklama`, `Borç`, `Alacak` also work.

Amounts can be real Excel numbers or text in the Turkish format:

| Text in the cell | Read as |
|---|---|
| `1.234,56` | 1,234.56 |
| `1.234` | 1,234.00 |
| `1234,5` | 1,234.50 |
| `1234.56`, `1.23`, `1,234`, `100 TL` | Error that names the ledger, row and column |

## How it works

1. **Read.** An invoice is a debit in the seller's books and a credit in the buyer's, so the sign of the other party's entries is reversed before comparing.
2. **Match.** Repeated entries are set aside first. The rest are matched by document number and amount, then by document number only, then by amount and date. Finally, the tool looks for one entry that the other side recorded in 2 or 3 parts.
3. **Report.** Every entry gets one status, and the differences are totalled by category.

## Limits

- One account and one currency at a time.
- A group has one entry on one side and 2 or 3 on the other. Larger groups are not found.
- If an entry fits more than one group, the tool does not choose, and the entries are reported as missing.
- If one part has the same document number as the full entry, the two are reported as an amount difference, not as a group.
- A "possible match" or "possible group match" is a suggestion and needs a person to confirm it.
- Text amounts are read only in the Turkish format. The tool stops at anything else instead of guessing.
- A cell with an Excel error such as `#REF!` is read as empty, so an amount there counts as zero.
- The column names must be in the first row of the sheet.
- Leading zeros in a document number count: the text `0012` and the number `12` are different documents.
- A genuine second entry with the same document number and amount is reported as a duplicate.

## Tests

```bash
python -m pytest
```

GitHub Actions runs the same tests on every push.

The sample data contains planted errors, and one test checks that the tool finds all of them.

## Data

All data in this repository is fictional. `make_sample_data.py` creates it.

Built with AI-assisted development.
