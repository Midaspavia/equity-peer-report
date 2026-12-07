"""Creates fictional workbooks in the layout the tool expects."""
from pathlib import Path

from openpyxl import Workbook

HEADER = ["Holding", "Universe", "Sub-Industry", "Focus", "RIC", "P/E", "P/B", "ROE"]

FILES = {
    "Consumer_Equity_Keyfigures.xlsx": [
        ["Alpine Apparel", "Alpine Apparel", "Apparel", "Outdoor", "ALPA.DEMO", 18.4, 3.1, 14.2],
        [None, "Nordlicht Wear", "Apparel", "Outdoor", "NORW.DEMO", 22.0, 4.0, 17.5],
        [None, "Seeblick Fashion", "Apparel", "Premium", "SEEF.DEMO", 15.5, 2.2, "N/A"],
        [None, "Bergkristall Watches", "Accessories", "Premium", "BKWA.DEMO", 27.3, 6.4, 24.1],
    ],
    "IT_Technology_Keyfigures.xlsx": [
        ["Quellcode Systems", "Quellcode Systems", "Software", "Cloud", "QCSY.DEMO", 31.0, 7.2, 21.0],
        [None, "Lichtleiter Labs", "Software", "Cloud", "LILA.DEMO", 25.0, 5.0, 18.0],
    ],
}

# Name, RIC, GICS Sector, Sub-Industry, Focus, workbook figure, API field
REQUEST = [
    ["Name", "RIC", "GICS Sector", "Sub-Industry", "Focus",
     "Kennzahlen aus Excel", "Kennzahlen aus Refinitiv"],
    [None, "ALPA.DEMO", "Consumer Discretionary", "X", None, "P/E", "TR.EBIT"],
    ["Bergkristall", None, None, None, "X", "P/B", "TR.Revenue"],
    [None, None, None, None, None, "ROE", None],
]


def _save(path, sheet_name, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = sheet_name
    for row in rows:
        sheet.append(row)
    workbook.save(path)


def create_sample_data(folder):
    """Write the fictional research workbooks and input_user.xlsx into the folder."""
    folder = Path(folder)
    (folder / "data").mkdir(parents=True, exist_ok=True)
    for file, companies in FILES.items():
        rows = [["Fictional sample data"], [None], HEADER] + companies
        _save(folder / "data" / file, "Equity Key Figures", rows)
    _save(folder / "input_user.xlsx", "Input", REQUEST)
