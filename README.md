<img src="assets/logo.png" alt="Raven Anchor logo" width="96">

# Account Reconciliation Tool

**A Raven Anchor project**

[![Tests](https://github.com/Yavuzkutlu/account-reconciliation-tool/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/Yavuzkutlu/account-reconciliation-tool/actions/workflows/tests.yml)

**Compares two account ledgers and explains, entry by entry, why their balances differ.**

![Example report](docs/report.png)

- **Finds the differences:** missing, duplicated and mismatched entries, and payments recorded in parts.
- **Explains the whole gap:** the Excel report splits the balance difference by category, with nothing left unexplained.
- **Leaves judgement to people:** uncertain matches are only suggestions, and unclear amounts stop the tool instead of being guessed.

A second tool [flags journal entries](#journal-entry-risk-checks) that an auditor may want to look at.

Raven Anchor is my own venture. I built this tool under that name, with AI-assisted development. All sample data is fictional.

[Download the example report](output/sample_report.xlsx) · [How to run it](#how-to-run-it) · [How it works](#how-it-works) · [Limits](#limits)

## Türkçe özet

Şirketler cari hesap bakiyelerini müşteri ve tedarikçilerinin ekstreleriyle düzenli olarak karşılaştırır. Bakiyeler tutmadığında farkın hangi kayıtlardan geldiğini bulmak gerekir.

Bu araç iki cari hesap ekstresini karşılaştırır; eksik, mükerrer, tutarı farklı ve parçalı ödenmiş kayıtları bulur. Sonucu, bakiye farkını kategorilere ayırarak açıklayan bir Excel raporuna yazar. Emin olmadığı eşleşmeleri yalnızca önerir, son kararı insan verir.

İkinci araç, yevmiye kayıtlarında denetçinin bakmak isteyebileceği satırları işaretler. İşaret, hata veya hile kanıtı değildir. Bütün veriler kurgusaldır.

Bu araç, kendi girişimim olan Raven Anchor adı altında yayımlanmıştır.

## The problem

Companies regularly check their customer and supplier balances against the other party's statement. When the balances do not agree, someone has to find the entries behind the difference. This tool does the first pass.

## What it finds

| Category | Meaning |
|---|---|
| Matched | Same document and amount, dates within 3 days |
| Date difference | Same document and amount, recorded further apart |
| Possible match | Same amount and close dates, but a different document number |
| Possible group match | One entry on one side equals the total of 2 or 3 entries on the other, with close dates |
| Unclear group | The entry fits more than one such combination, so none is chosen |
| Amount difference | Same document, different amount |
| Duplicate | Same document and amount entered twice in one ledger |
| Missing | Entry exists on one side only |

The Summary sheet shows how much each category contributes to the balance difference. Its Entries column counts report rows: a matched pair is one row, while every entry in a group has its own row.

The Summary sheet also says what to do next for each category. Explaining a difference does not correct it, so someone still has to follow up.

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
2. **Match.** Repeated entries are set aside first. The rest are matched by document number and amount, then by document number only, then by amount and date. Finally, the tool looks for one entry that the other side recorded in 2 or 3 parts. If several combinations fit, none is chosen, and the options are marked for a person to check.
3. **Report.** Every entry gets one status, and the differences are totalled by category.

## Journal entry risk checks

A second, separate tool reads a journal and lists the lines an auditor may want to look at.

**A flag is a reason to look closer, not proof of an error or fraud.**

| Flag | Rule |
|---|---|
| Weekend | Dated on a Saturday or Sunday |
| Large round amount | At least 10,000 and an exact multiple of 1,000 |
| Repeated amount | Same day, account, side and amount as a line in a different entry |
| Empty description | No description, or only spaces |

![Example journal report](docs/journal_report.png)

```bash
python journal_checks.py sample_data/journal.xlsx -o my_journal_report.xlsx
```

Use `--round-limit` to change what counts as large, for example `--round-limit 50000`.

The file needs these columns: `Date`, `Entry_No`, `Account`, `Description`, `Debit`, `Credit`. The Turkish names `Tarih`, `Fiş No`, `Hesap Kodu`, `Açıklama`, `Borç`, `Alacak` also work.

## Limits

Both tools:

- Text amounts are read only in the Turkish format. The tool stops at anything else instead of guessing.
- An Excel error such as `#REF!` anywhere in the first sheet stops the tool, even in a column it does not use. The message names the file and cell.
- Some programs save a formula without its result. Such a cell is read as empty, so an amount there counts as zero. Opening and saving the file in Excel fixes this.
- The column names must be in the first row of the sheet.

Reconciliation:

- One account and one currency at a time.
- A group has one entry on one side and 2 or 3 on the other. Larger groups are not found.
- If an entry fits more than one group, the tool does not choose. The entries are reported as an unclear group, and the Group column names every option they belong to. This text can be long when many entries have the same amount.
- If one part has the same document number as the full entry, the two are reported as an amount difference, not as a group.
- A "possible match" or "possible group match" is a suggestion and needs a person to confirm it.
- Leading zeros in a document number count: the text `0012` and the number `12` are different documents.
- A genuine second entry with the same document number and amount is reported as a duplicate.

Journal checks:

- Public holidays are not checked, only Saturdays and Sundays.
- The tool does not check that the debits and credits of an entry are equal.
- Every line needs its own entry number. The tool stops if one is missing.
- The limit of 10,000 is only a starting point. A suitable limit depends on the company.

## Tests

```bash
python -m pytest
```

GitHub Actions runs the same tests on every push.

The sample data contains planted cases, and the tests check that each tool finds all of them.

## Data

All data in this repository is fictional. `make_sample_data.py` and `make_sample_journal.py` create it.
