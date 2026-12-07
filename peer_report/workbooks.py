"""Access to the research workbooks.

The tool expects a fixed, company-specific layout (see README):
one or more files per sector with the sector in the file name, the header
in row 3 and the columns Holding, Universe, Sub-Industry, Focus, RIC (A-E)
followed by key figures.
"""
import logging
import os
import re

import pandas as pd

log = logging.getLogger(__name__)

HOLDING, UNIVERSE, SUB_INDUSTRY, FOCUS, RIC = range(5)
HEADER_ROW = 2

UNIVERSE_SHEETS = ("equity", "key", "revenue", "profitability", "financial", "growth", "figures")
METRIC_SHEETS = ("equity", "key", "figures", "data", "working", "capital", "stability", "cashflow")
ERROR_MARKERS = ("THE RECORD COULD NOT BE FOUND", "ERROR CODE: 0", "NO DATA AVAILABLE",
                 "DATA NOT AVAILABLE", "N/A", "#N/A", "#ERROR", "NULL")

SECTOR_FILE_PATTERNS = {
    "consumer": (r"^Consumer_.*\.xlsx$", r"^Basic.*Consumer.*\.xlsx$"),
    "materials": (r"^Materials_.*\.xlsx$",),
    "health": (r"^Health.*\.xlsx$",),
    "it": (r"^IT.*\.xlsx$", r"^.*Technology.*\.xlsx$"),
    "technology": (r"^IT.*\.xlsx$", r"^.*Technology.*\.xlsx$"),
    "utilities": (r"^Utilities.*\.xlsx$",),
    "housing": (r"^Housing.*\.xlsx$",),
}


def sector_from_filename(name):
    """Return the GICS sector encoded in a file name, or None. The order matters."""
    if "Consumer" in name:
        return "Consumer Staples" if "Basic" in name else "Consumer Discretionary"
    keywords = (
        (("Health",), "Health Care"),
        (("IT", "Technology"), "Information Technology"),
        (("Materials",), "Materials"),
        (("Housing",), "Real Estate"),
        (("Utilities",), "Utilities"),
        (("Energy",), "Energy"),
        (("Financial", "Bank"), "Financials"),
        (("Industrial", "Manufacturing"), "Industrials"),
        (("Communication", "Telecom", "Media"), "Communication Services"),
    )
    return next((sector for words, sector in keywords if any(w in name for w in words)), None)


def _normalise(value):
    return str(value).strip().upper()


def _one_line(value):
    return str(value).replace("\n", " ").replace("\r", " ").strip()


def _filled(value):
    return pd.notna(value) and str(value).strip() != ""


def _lookup(columns, row, field):
    """Find a key figure in a row: exact column name first, then looser matches."""
    if field in columns and _filled(row[field]):
        return row[field]
    wanted = _one_line(field)
    matchers = [
        lambda name: name == wanted,
        lambda name: name.lower() == wanted.lower(),
    ]
    if len(wanted) > 4:
        matchers.append(lambda name: len(name) > 3 and (
            wanted.lower() in name.lower() or name.lower() in wanted.lower()))
    for matches in matchers:
        for column in columns:
            if matches(_one_line(column)) and _filled(row[column]):
                return row[column]
    return None


def _clean(value, ric):
    """Turn error texts into "" and drop cells that contain a ticker instead of a figure."""
    text = _normalise(value)
    if any(marker in text for marker in ERROR_MARKERS):
        return ""
    looks_like_ric = (text == _normalise(ric)
                      or re.match(r"^[A-Z]{1,6}\.[A-Z]{1,3}$", text)
                      or re.match(r"^[A-Z]{1,6}$", text))
    return None if looks_like_ric else value


def _company(name, row):
    return {
        "Name": name,
        "RIC": str(row.iloc[RIC]).strip(),
        "Sub-Industry": str(row.iloc[SUB_INDUSTRY]).strip(),
        "Focus": str(row.iloc[FOCUS]).strip(),
    }


class Workbooks:
    """The research workbooks in one folder. Sheets are cached after the first read."""

    def __init__(self, data_dir):
        self.data_dir = data_dir
        self._sheet_names = {}
        self._frames = {}
        self._peers = {}

    def files(self):
        """Excel files in the data folder, without Excel lock files."""
        return sorted(f for f in os.listdir(self.data_dir)
                      if f.endswith(".xlsx") and not f.startswith("~$"))

    def _sheets(self, file, keywords):
        if file not in self._sheet_names:
            try:
                with pd.ExcelFile(os.path.join(self.data_dir, file)) as workbook:
                    self._sheet_names[file] = workbook.sheet_names
            except Exception as error:
                log.warning("Cannot open %s: %s", file, error)
                self._sheet_names[file] = []
        return [s for s in self._sheet_names[file] if any(k in s.lower() for k in keywords)]

    def _read(self, file, sheet, header):
        key = (file, sheet, header)
        if key not in self._frames:
            path = os.path.join(self.data_dir, file)
            self._frames[key] = pd.read_excel(path, sheet_name=sheet, header=header)
        return self._frames[key]

    def _universe(self):
        """Yield (file name, table) for every sheet that lists companies."""
        for file in self.files():
            for sheet in self._sheets(file, UNIVERSE_SHEETS):
                try:
                    table = self._read(file, sheet, HEADER_ROW)
                except Exception as error:
                    log.debug("Skipping %s/%s: %s", file, sheet, error)
                    continue
                if len(table.columns) > RIC:
                    yield file, table

    @staticmethod
    def _rows_with_ric(table, ric):
        return table[table.iloc[:, RIC].astype(str).str.upper().str.strip() == _normalise(ric)]

    def find_by_ric(self, ric):
        """Company with this RIC (Name, RIC, Sub-Industry, Focus), or None."""
        for _, table in self._universe():
            rows = self._rows_with_ric(table, ric)
            if rows.empty:
                continue
            row = rows.iloc[0]
            names = (str(row.iloc[HOLDING]).strip(), str(row.iloc[UNIVERSE]).strip())
            name = next((n for n in names if n.lower() not in ("nan", "none", "") and len(n) > 2),
                        f"Company_{str(row.iloc[RIC]).strip()}")
            return _company(name, row)
        return None

    def find_by_name(self, name):
        """First company whose name contains the text (at least 4 characters), or None."""
        if len(name) < 4:
            return None
        for _, table in self._universe():
            for column in (HOLDING, UNIVERSE):
                hit = table.iloc[:, column].astype(str).str.contains(
                    name, case=False, na=False, regex=False)
                if not hit.any():
                    continue
                row = table[hit].iloc[0]
                holding = str(row.iloc[HOLDING]).strip()
                valid = holding != "nan" and len(holding) > 2
                return _company(holding if valid else str(row.iloc[UNIVERSE]).strip(), row)
        return None

    def peers(self, column, value):
        """All companies whose Sub-Industry or Focus column equals the value."""
        key = (column, value)
        if key not in self._peers:
            found = {}
            for _, table in self._universe():
                for _, row in table.iterrows():
                    if any(pd.isna(row.iloc[c]) for c in (UNIVERSE, column, RIC)):
                        continue
                    if str(row.iloc[column]).strip() == value.strip():
                        company = _company(str(row.iloc[UNIVERSE]).strip(), row)
                        found.setdefault(company["RIC"], company)
            self._peers[key] = list(found.values())
        return self._peers[key]

    def sector_of(self, ric):
        """GICS sector, taken from the name of the file that lists the company; "" if unknown."""
        for file, table in self._universe():
            sector = sector_from_filename(file)
            if sector and not self._rows_with_ric(table, ric).empty:
                return sector
        return ""

    def _files_for_sectors(self, sectors):
        files = self.files()
        if not sectors:
            return files
        selected = []
        for sector in (s.strip().lower() for s in sectors):
            if sector in SECTOR_FILE_PATTERNS:
                matches = [f for p in SECTOR_FILE_PATTERNS[sector] for f in files
                           if re.match(p, f, re.IGNORECASE)]
            else:
                matches = [f for f in files if sector in f.lower()]
            selected += [f for f in matches if f not in selected]
        return selected or files

    def metrics(self, ric, fields, sectors=None):
        """Key figures of one company. Fields that are not found are returned as ""."""
        result = {}
        for file in self._files_for_sectors(sectors):
            for sheet in self._sheets(file, METRIC_SHEETS):
                try:
                    raw = self._read(file, sheet, None)
                    header = next((i for i in range(min(10, len(raw)))
                                   if any(pd.notna(c) and _normalise(c) == "RIC"
                                          for c in raw.iloc[i].values)), None)
                    if header is None:
                        continue
                    table = self._read(file, sheet, header)
                    if "RIC" not in table.columns:
                        continue
                    rows = table[table["RIC"].astype(str).str.upper().str.strip() == _normalise(ric)]
                    if rows.empty:
                        continue
                    row = rows.iloc[0]
                    for field in fields:
                        if field in result:
                            continue
                        value = _lookup(table.columns, row, field)
                        if value is None:
                            continue
                        value = _clean(value, ric)
                        if value is not None:
                            result[field] = value
                    if result:
                        break
                except Exception as error:
                    log.debug("Skipping %s/%s: %s", file, sheet, error)
        for field in fields:
            result.setdefault(field, "")
        return result
