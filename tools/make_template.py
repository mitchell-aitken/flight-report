"""Turn an Ovintiv site list into a Flight Report V2 template.

Usage:
    python tools/make_template.py SITE_LIST.xlsx OUTPUT.xlsx [--facility-type Battery]

The web app does this by itself when it is given a site list, so this script
is only needed to look at or hand-edit the template before a merge.
The layout code lives in flight_report.py (build_v2_template).
"""
import argparse
import os
import sys

import openpyxl

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
from flight_report import FlightReportV2, build_v2_template  # noqa: E402


def main(argv=None):
    parser = argparse.ArgumentParser(description="Build a Flight Report V2 template from a site list.")
    parser.add_argument("site_list")
    parser.add_argument("output")
    parser.add_argument("--facility-type", default="Battery",
                        help="Facility Type for sites that do not have one (default: Battery)")
    args = parser.parse_args(argv)
    wb = openpyxl.load_workbook(args.site_list, data_only=True)
    sheet = None
    for ws in wb.worksheets:
        if FlightReportV2._has_id_headers(ws):
            sheet = ws
            break
    if sheet is None:
        raise SystemExit("No sheet has FID and Facility ID in row 1.")
    out, sites, missing = build_v2_template(sheet, args.facility_type)
    out.save(args.output)
    print(f"Wrote {args.output}: {sites} sites from '{sheet.title}'.")
    if missing:
        print("Not in the site list, left blank: " + ", ".join(missing))


if __name__ == "__main__":
    sys.exit(main())
