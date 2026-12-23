"""Create two fictional ledgers that contain known errors.

Every company, document and amount here is invented.
"""

import random
from datetime import date, timedelta

import pandas as pd

random.seed(42)  # the same data is created every time

# Correct transactions first: (date, document, description, debit, credit)
entries = [(date(2026, 1, 1), "OPENING", "Opening balance", 12500.00, 0)]
day = date(2026, 1, 5)
for number in range(1, 26):
    amount = round(random.uniform(800, 9000), 2)
    entries.append((day, f"INV-{number:04}", "Sales invoice", amount, 0))
    if number % 2 == 0:
        entries.append((day + timedelta(days=2), f"PAY-{number:04}", "Bank transfer received",
                        0, round(amount * 0.9, 2)))
    day += timedelta(days=random.randint(3, 7))

ours = pd.DataFrame(entries, columns=["Date", "Document_No", "Description", "Debit", "Credit"])

# The other party records the same transactions on the opposite side.
theirs = ours.rename(columns={"Debit": "Credit", "Credit": "Debit"})[ours.columns]
theirs["Description"] = theirs["Description"].replace(
    {"Sales invoice": "Purchase invoice", "Bank transfer received": "Bank transfer sent"})


def row_of(table, document):
    return table.index[table["Document_No"] == document][0]


# Now add the errors.
theirs.loc[row_of(theirs, "INV-0007"), "Credit"] += 270.00                  # wrong amount
theirs.loc[row_of(theirs, "PAY-0012"), "Debit"] -= 100.00                   # wrong amount
theirs.loc[row_of(theirs, "INV-0010"), "Date"] += timedelta(days=12)        # booked late
theirs.loc[row_of(theirs, "INV-0018"), "Document_No"] = "INV-0081"          # typing error
theirs = theirs.drop([row_of(theirs, "INV-0024"), row_of(theirs, "INV-0025")])  # not booked yet
payment = theirs.loc[row_of(theirs, "PAY-0016")]                            # paid in two parts
first, second = payment.copy(), payment.copy()
first["Document_No"], first["Debit"] = "TRF-0161", 1000.00
second["Document_No"], second["Debit"] = "TRF-0162", round(payment["Debit"] - 1000, 2)
second["Date"] += timedelta(days=1)
theirs = theirs.drop(payment.name)
theirs = pd.concat([theirs, pd.DataFrame([first, second])])
# One payment, but three transfers: 600 + 400 fits in two ways.
unclear_day = date(2026, 5, 12)
ours.loc[len(ours)] = [unclear_day, "PAY-0026", "Bank transfer received", 0, 1000.00]
for document, amount in [("TRF-0261", 600.00), ("TRF-0262", 400.00), ("TRF-0263", 400.00)]:
    theirs.loc[document] = [unclear_day, document, "Bank transfer sent", amount, 0]
ours = pd.concat([ours, ours.loc[[row_of(ours, "INV-0015")]]])              # entered twice
ours = ours.drop(row_of(ours, "PAY-0020"))                                  # we forgot a payment

for table, name in [(ours, "our_ledger"), (theirs, "their_statement")]:
    table = table.sort_values("Date", kind="stable")
    path = f"sample_data/{name}.xlsx"
    with pd.ExcelWriter(path, engine="openpyxl", date_format="DD.MM.YYYY") as writer:
        table.to_excel(writer, index=False)
        for column, width in zip("ABCDE", (12, 14, 26, 14, 14)):
            writer.sheets["Sheet1"].column_dimensions[column].width = width
    print("Created", path)
