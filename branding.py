"""The Raven Anchor name, colours and logo used in the Excel reports."""

from io import BytesIO
from pathlib import Path

from openpyxl.drawing.image import Image
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

NAME = "Raven Anchor"
LOGO = Path(__file__).parent / "assets" / "logo.png"

# Colours measured from the logo.
DARK = "07090E"
CREAM = "EEE9E3"
ORANGE = "CA6017"


def add_banner(sheet, title, columns):
    """Turn row 1 into a dark banner with the logo, the title and the name."""
    sheet.row_dimensions[1].height = 60
    for column in range(1, columns + 1):
        cell = sheet.cell(1, column)
        cell.fill = PatternFill("solid", fgColor=DARK)
        cell.border = Border(bottom=Side("thick", color=ORANGE))
        cell.font = Font(name="Calibri", bold=True, color=CREAM)

    # The indent leaves room for the logo.
    sheet["A1"] = title
    sheet["A1"].font = Font(name="Calibri", bold=True, size=14, color=CREAM)
    sheet["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=8)
    last = sheet.cell(1, columns, NAME)
    last.alignment = Alignment(horizontal="right", vertical="center")

    if LOGO.exists():
        # Reading the bytes first closes the file at once.
        logo = Image(BytesIO(LOGO.read_bytes()))
        logo.width = logo.height = 72
        sheet.add_image(logo, "A1")


def style_header(sheet, row):
    """Style one row as a table header."""
    for cell in sheet[row]:
        cell.font = Font(name="Calibri", bold=True, color=CREAM)
        cell.fill = PatternFill("solid", fgColor=DARK)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
