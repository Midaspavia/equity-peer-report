"""Stand-in for `refinitiv.data`: deterministic, made-up numbers."""
import hashlib

import pandas as pd


def open_session():
    pass


def close_session():
    pass


def _number(instrument, field):
    digest = hashlib.sha256(f"{instrument}|{field}".encode()).digest()
    return int.from_bytes(digest[:2], "big") % 5000 / 100


def get_data(universe, fields):
    """One row per instrument, one column per field; a SCREEN query gives 40 instruments."""
    if isinstance(universe, str) and universe.startswith("SCREEN("):
        instruments = [f"PEER{i:02d}{universe[-15:]}" for i in range(40)]
    else:
        instruments = [universe] if isinstance(universe, str) else list(universe)
    data = {"Instrument": instruments}
    for field in fields:
        data[field.replace("TR.", "")] = [_number(i, field) for i in instruments]
    return pd.DataFrame(data)
