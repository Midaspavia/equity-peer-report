"""Command line entry point."""
import argparse
import logging
import warnings
from pathlib import Path

from peer_report.excel_output import write_report
from peer_report.market_data import MarketData
from peer_report.report import build_report
from peer_report.workbooks import Workbooks


def main(argv=None):
    """Run the tool; return the path of the written report, or None if nothing was found."""
    parser = argparse.ArgumentParser(description="Peer comparison report as Excel file")
    parser.add_argument("--folder", default="excel_data",
                        help="folder with input_user.xlsx and data/ (default: excel_data)")
    parser.add_argument("--demo", action="store_true",
                        help="use fictional data, no LSEG licence needed")
    args = parser.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(message)s")
    warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

    if args.demo:
        from demo import fake_refinitiv as client
        from demo.sample_data import create_sample_data
        folder = Path("sample_data")
        create_sample_data(folder)
    else:
        import refinitiv.data as client
        folder = Path(args.folder)

    table, companies = build_report(folder / "input_user.xlsx", Workbooks(folder / "data"),
                                    MarketData(client))
    if table is None:
        logging.warning("No companies found, nothing written.")
        return None
    output = folder / "output.xlsx"
    write_report(table, output, companies)
    logging.info("Report with %s companies written to %s", companies, output)
    return output


if __name__ == "__main__":
    main()
