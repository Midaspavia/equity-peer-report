"""Key figures from LSEG (Refinitiv).

The client is passed in: either the `refinitiv.data` library (needs an LSEG
licence) or the stand-in in `demo/fake_refinitiv.py`.
"""
import logging

import pandas as pd

log = logging.getLogger(__name__)

GICS_SECTOR_CODES = {
    "Energy": "10", "Materials": "15", "Industrials": "20",
    "Consumer Discretionary": "25", "Consumer Staples": "30", "Health Care": "35",
    "Financials": "40", "Information Technology": "45", "Communication Services": "50",
    "Utilities": "55", "Real Estate": "60",
}

SECTOR_SCREEN = ('SCREEN(U(IN(Equity(active,public,primary))/*UNV:Public*/), '
                 'IN(TR.GICSSectorCode,"{code}"), CURN=USD)')


def short_name(field):
    """TR.EBIT(Period=FY-1) -> EBIT(Period=FY-1)"""
    return field.replace("TR.", "") if field.startswith("TR.") else field


def _api_field(field):
    return field if field.startswith("TR.") else f"TR.{field}"


def format_value(value):
    """Text for the report: thousands separators from 1000 on, otherwise two decimals."""
    if pd.isna(value):
        return ""
    number = pd.to_numeric(value, errors="coerce")
    if pd.isna(number):
        return str(value)
    return f"{number:,.0f}" if number >= 1000 else f"{number:.2f}"


class MarketData:
    """Fetches key figures through a client that works like refinitiv.data."""

    def __init__(self, client):
        self.client = client

    def company_values(self, rics, fields):
        """{RIC: {field: formatted value}} for a peer group."""
        if not rics or not fields:
            return {}
        columns = {}
        self.client.open_session()
        try:
            for field in filter(str.strip, fields):
                try:
                    data = self.client.get_data(universe=rics, fields=[_api_field(field)])
                    if data.empty:
                        continue
                    data = data.reset_index().rename(columns={"Instrument": "RIC"})
                    data["RIC"] = data["RIC"].str.upper()
                    value_columns = [c for c in data.columns if c not in ("RIC", "index")]
                    if value_columns:
                        columns[short_name(field)] = data.set_index("RIC")[value_columns[0]].to_dict()
                except Exception as error:
                    log.warning("No data for %s: %s", field, error)
        finally:
            self.client.close_session()
        return {ric: {name: format_value(values.get(ric.upper())) for name, values in columns.items()}
                for ric in rics}

    def sector_averages(self, sectors, fields):
        """{sector: {field: average}} over all listed companies of a GICS sector.

        The lowest and highest 5 % are removed as outliers.
        """
        averages = {}
        if not sectors or not fields:
            return averages
        self.client.open_session()
        try:
            for sector in sectors:
                code = GICS_SECTOR_CODES.get(sector)
                if not code:
                    continue
                for field in filter(str.strip, fields):
                    try:
                        data = self.client.get_data(universe=SECTOR_SCREEN.format(code=code),
                                                    fields=[_api_field(field)])
                        column = next((c for c in data.columns if c != "Instrument"), None)
                        if data.empty or column is None:
                            continue
                        values = pd.to_numeric(data[column], errors="coerce").dropna()
                        if len(values) <= 5:
                            continue
                        trimmed = values[values.between(values.quantile(0.05), values.quantile(0.95))]
                        if not trimmed.empty:
                            averages.setdefault(sector, {})[short_name(field)] = round(trimmed.mean(), 4)
                    except Exception as error:
                        log.warning("No sector average for %s/%s: %s", sector, field, error)
        finally:
            self.client.close_session()
        return averages
