"""Builds the peer comparison table from the input file."""
import logging

import pandas as pd

from .market_data import short_name
from .workbooks import FOCUS, SUB_INDUSTRY

log = logging.getLogger(__name__)

# Column names of the input template
EXCEL_FIELDS_COLUMN = "Kennzahlen aus Excel"
API_FIELDS_COLUMN = "Kennzahlen aus Refinitiv"

BASE_COLUMNS = ["Name", "RIC", "GICS Sector", "Sub-Industry", "Focus", "Peer_Group_Type", "Input_Row"]
AVERAGE_PREFIXES = ("💼 Ø", "🎯 Ø", "🏭 Ø")


def _text(value):
    text = str(value).strip()
    return None if text.lower() in ("", "nan", "none") else text


def _marked(row, column):
    return str(row.get(column, "")).strip().upper() == "X"


def _field_list(table, column):
    return list(dict.fromkeys(table[column].dropna().astype(str).str.strip()))


def _peer_rows(table, excel_fields, api_fields, workbooks, market_data):
    """One row per company of every peer group requested in the input file."""
    rows, done = [], set()
    default_focus = _marked(table.iloc[0], "Focus")

    for index, entry in table.iterrows():
        name, ric = _text(entry.iloc[0]), _text(entry.iloc[1])
        sector = _text(entry.get("GICS Sector", ""))
        if ric:
            start = workbooks.find_by_ric(ric)
        elif name:
            start = workbooks.find_by_name(name)  # needs at least 4 characters
        else:
            continue
        if not start:
            log.warning("Input row %s: company not found (%s)", index + 1, ric or name)
            continue

        use_focus = _marked(entry, "Focus") or (not _marked(entry, "Sub-Industry") and default_focus)
        group_type = "Focus" if use_focus else "Sub-Industry"
        key = (group_type, start[group_type])
        if key in done:
            continue
        done.add(key)

        if use_focus and start["Focus"]:
            peers = workbooks.peers(FOCUS, start["Focus"])
        else:
            peers = workbooks.peers(SUB_INDUSTRY, start["Sub-Industry"])
        peers = peers or [start]
        log.info("Input row %s: %s peers by %s", index + 1, len(peers), group_type)

        api_values = market_data.company_values([p["RIC"] for p in peers], api_fields)
        for company in peers:
            row = {
                **company,
                "GICS Sector": workbooks.sector_of(company["RIC"]),
                "Peer_Group_Type": group_type,
                "Input_Row": f"Zeile {index + 1}",
            }
            if excel_fields:
                row.update(workbooks.metrics(company["RIC"], excel_fields,
                                             [sector] if sector else None))
            for field in api_fields:
                row[short_name(field)] = api_values.get(company["RIC"], {}).get(short_name(field), "")
            rows.append(row)
    return rows


def _mean_row(companies, fields, workbooks):
    figures = pd.DataFrame([workbooks.metrics(c["RIC"], fields) for c in companies])
    result = {}
    for field in fields:
        values = pd.to_numeric(figures[field], errors="coerce").dropna()
        result[field] = values.mean() if len(values) else ""
    return result


def _add_group_averages(table, excel_fields, workbooks):
    """Averages over the whole sub-industry and focus group, from the workbooks."""
    if not excel_fields:
        return table
    averages = []
    for value in table["Sub-Industry"].dropna().unique():
        companies = workbooks.peers(SUB_INDUSTRY, value) if value.strip() else []
        if len(companies) > 1:
            averages.append({"Name": f"💼 Ø {value}", "RIC": "", "GICS Sector": "",
                             "Sub-Industry": value, "Focus": "", "Peer_Group_Type": "",
                             "Input_Row": "", **_mean_row(companies, excel_fields, workbooks)})
    for value in table["Focus"].dropna().unique():
        companies = workbooks.peers(FOCUS, value) if value.strip() else []
        if len(companies) > 1:
            averages.append({"Name": f"🎯 Ø {value}", "RIC": "", "GICS Sector": "",
                             "Sub-Industry": "", "Focus": value,
                             "Peer_Group_Type": "Focus-Durchschnitt",
                             "Input_Row": f"Focus-Ø ({len(companies)} Unternehmen)",
                             **_mean_row(companies, excel_fields, workbooks)})
    for row in averages:
        table = pd.concat([table, pd.DataFrame([row])], ignore_index=True)
    return table


def _add_sector_averages(table, api_fields, workbooks, market_data):
    """GICS sector averages from the market data API."""
    if not api_fields:
        return table
    sectors = list(dict.fromkeys(
        sector
        for name, ric in zip(table["Name"], table["RIC"])
        if ric and not name.startswith(AVERAGE_PREFIXES)
        for sector in [workbooks.sector_of(ric)] if sector
    ))
    rows = [{"Name": f"🏭 Ø {sector}", "RIC": "", "GICS Sector": sector, "Sub-Industry": "",
             "Focus": "", "Peer_Group_Type": "GICS-Sektor-Durchschnitt",
             "Input_Row": "GICS-Sektor-Ø (Refinitiv-Branchendurchschnitt)",
             **{short_name(f): values.get(short_name(f), "") for f in api_fields}}
            for sector, values in market_data.sector_averages(sectors, api_fields).items()]
    return pd.concat([table, pd.DataFrame(rows)], ignore_index=True) if rows else table


def _drop_unused_columns(table, excel_fields, api_fields):
    wanted = dict.fromkeys(BASE_COLUMNS + excel_fields + [short_name(f) for f in api_fields])
    keep = [c for c in wanted
            if c in table.columns and str(c).strip()
            and not table[c].isna().all()
            and not (table[c].astype(str).str.strip() == "").all()]
    return table[keep].copy()


def build_report(input_path, workbooks, market_data):
    """Return (table, number of companies); (None, 0) if nothing was found."""
    request = pd.read_excel(input_path)
    excel_fields = _field_list(request, EXCEL_FIELDS_COLUMN)
    api_fields = _field_list(request, API_FIELDS_COLUMN)

    rows = _peer_rows(request, excel_fields, api_fields, workbooks, market_data)
    if not rows:
        return None, 0
    table = _add_group_averages(pd.DataFrame(rows), excel_fields, workbooks)
    table = _add_sector_averages(table, api_fields, workbooks, market_data)
    return _drop_unused_columns(table, excel_fields, api_fields), len(rows)
