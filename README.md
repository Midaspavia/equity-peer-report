# Equity Peer Report

A Python command line tool that turns a short request in Excel into a formatted peer comparison of listed companies. For each requested company it finds the peer group (same sub-industry or same focus group), collects key figures from research workbooks and from the LSEG (Refinitiv) API, adds group and GICS sector averages and writes everything to a formatted Excel sheet.

## About this repository

The original tool was my project during a summer internship in 2025. This is a version for my portfolio:

- **No company data.** The original read internal workbooks that followed a company-specific layout. Those files are not included, and neither is the original commit history. All companies and figures in the demo are fictional.
- **Cleaned up** with the help of an AI assistant (Claude): unused code and debug output removed, code split into modules, demo mode and tests added.

## My contribution (Midas Pavia Dominguez)

I developed the original tool during the internship: reading the research workbooks, querying the Refinitiv API, building peer groups and averages and generating the Excel report.

## Try it

Python 3.9 or newer.

```bash
pip install -r requirements.txt
python main.py --demo
python -m unittest
```

The demo creates fictional workbooks in `sample_data/` and writes the report to `sample_data/output.xlsx`. No LSEG licence is needed; the API is replaced by a stand-in that returns made-up numbers.

## Project structure

| Path | Content |
|---|---|
| `main.py` | command line entry point |
| `peer_report/workbooks.py` | reads the research workbooks |
| `peer_report/market_data.py` | key figures and sector averages from LSEG |
| `peer_report/report.py` | builds the comparison table |
| `peer_report/excel_output.py` | formats the Excel report |
| `demo/` | fictional data and API stand-in |
| `tests/` | unit tests |

## Company-specific Excel layout

The code relies on the folder and column structure used at the company:

```
excel_data/
  input_user.xlsx   the request
  data/*.xlsx       research workbooks; the file name tells the sector (Consumer_..., Health..., IT...)
  output.xlsx       the generated report
```

**Research workbooks:** header in row 3, sheet names containing words such as "equity" or "key figures".

| A | B | C | D | E | F and further |
|---|---|---|---|---|---|
| Holding | Universe | Sub-Industry | Focus | RIC | key figures |

**Request (`input_user.xlsx`):** column names are German, as in the original template.

| Column | Meaning |
|---|---|
| first two columns (Name, RIC) | company to start from: its RIC, or a name of at least 4 characters |
| GICS Sector | optional hint such as `Consumer` or `IT` to narrow down the workbooks searched |
| Sub-Industry, Focus | mark with `X` how the peer group is built; a row without a mark follows the first row, the default is Sub-Industry |
| Kennzahlen aus Excel | "key figures from Excel": figures to read from the workbooks, one per row |
| Kennzahlen aus Refinitiv | "key figures from Refinitiv": API fields, one per row, for example `TR.EBIT` |

The two lists of key figures apply to all requested companies.

## Output

The report (sheet `Financial Analysis`) lists every company of the requested peer groups with its sector, sub-industry, focus and key figures, followed by average rows where data is available:

| Row | Average of | Source |
|---|---|---|
| 💼 Ø | the whole sub-industry | workbooks |
| 🎯 Ø | the whole focus group | workbooks |
| 🏭 Ø | the GICS sector, without the lowest and highest 5 % | LSEG API |

Some labels in the report are German, as in the original:

| Label | English |
|---|---|
| Zeile 1 | row 1 of the request |
| Focus-Durchschnitt | focus average |
| Unternehmen | companies |
| GICS-Sektor-Durchschnitt | GICS sector average |
| Branchendurchschnitt | industry average |

## Running with real data

Install `refinitiv-data`, configure a session with your own LSEG licence and run `python main.py` (or `python main.py --folder <path>`).

## Limitations

- The Excel layout above is hard-wired.
- This cleaned-up version was checked against the original using fictional data and the API stand-in. It has not been run against the live LSEG API.
- API values are written to Excel as text.
