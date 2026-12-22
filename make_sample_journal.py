"""Create a fictional journal that contains known cases for the risk checks.

Every entry and amount here is invented.
"""

import random
from datetime import date, timedelta

import pandas as pd

random.seed(7)  # the same data is created every time

# (description, account debited, account credited)
KINDS = [("Bank deposit", "102", "100"), ("Customer payment", "102", "120"),
         ("Supplier payment", "320", "102"), ("Office expense", "770", "100")]

# Ordinary entries first: (date, description, debit account, credit account, amount)
entries = []
day = date(2026, 1, 5)
while day < date(2026, 2, 14):
    if day.weekday() < 5:  # Monday to Friday
        description, debit, credit = random.choice(KINDS)
        entries.append((day, description, debit, credit, round(random.uniform(200, 9000), 2)))
    day += timedelta(days=1)

# Now add the cases that the checks should find.
entries += [
    (date(2026, 1, 17), "Office expense", "770", "100", 845.30),     # Saturday
    (date(2026, 1, 25), "", "770", "100", 2310.75),                  # Sunday, no description
    (date(2026, 1, 30), "Month-end adjustment", "770", "320", 50000.00),  # large and round
    (date(2026, 2, 4), "Supplier payment", "320", "102", 3478.60),   # same amount twice
    (date(2026, 2, 4), "Supplier payment", "320", "102", 3478.60),
    (date(2026, 2, 10), "", "102", "120", 1965.40),                  # no description
]
entries.sort(key=lambda entry: entry[0])

# Every entry becomes two lines: a debit and a credit.
lines = []
for number, (day, description, debit, credit, amount) in enumerate(entries, start=1):
    lines.append((day, f"JE-{number:04}", debit, description, amount, 0))
    lines.append((day, f"JE-{number:04}", credit, description, 0, amount))

table = pd.DataFrame(lines, columns=["Date", "Entry_No", "Account", "Description", "Debit", "Credit"])
path = "sample_data/journal.xlsx"
with pd.ExcelWriter(path, engine="openpyxl", date_format="DD.MM.YYYY") as writer:
    table.to_excel(writer, index=False)
    for column, width in zip("ABCDEF", (12, 12, 10, 26, 14, 14)):
        writer.sheets["Sheet1"].column_dimensions[column].width = width
print("Created", path)
