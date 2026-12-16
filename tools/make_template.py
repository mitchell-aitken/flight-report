"""Make a month's template from Ovintiv's site list.

Usage:
    python tools/make_template.py SITE_LIST.xlsx OUTPUT.xlsx           # tablet template (default)
    python tools/make_template.py SITE_LIST.xlsx OUTPUT.xlsx --report  # V2 report layout instead

The default output is the template the tablet starts from, in the same layout
as Ovintiv_Template_November_1.xlsx: one sheet, Data Collection, with FID,
Facility_ID, NAME, FIELD, COUNTY, AREA, LATITUDE, LONGITUDE filled in and the
19 tablet columns (Date ... General Notes) left blank. The web app turns a file
like this into the V2 report layout during the merge, so it is all you need.

Site lists in either layout work:
  FID, Facility ID, NAME, FIELD, AREA, LATITUDE, LONGITUDE     (to November 2026)
  Route, Facility Name, Facility ID, SLB Inspection Type, ...   (December 2026 on)
When the list has no FID, sites are numbered 1, 2, 3 ... in list order.
"""
import argparse
import os
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
from flight_report import FlightReportV2, area_from_route, build_v2_template  # noqa: E402

TABLET_HEADERS = [
    "FID", "Facility_ID", "NAME", "FIELD", "COUNTY", "AREA", "LATITUDE", "LONGITUDE",
    "Date", "Time", "Emission Classification", "Emission_Size", "Equipment_Type",
    "Component_Type", "# of Tanks", "# of Flares", "Consistency", "PICTURE", "VIDEO",
    "Verified Date", "Verified Time", "Verified", "HSE", "HSE Notes", "Source Latitude",
    "Source Longitude", "General Notes",
]
# Column widths from Ovintiv_Template_November_1.xlsx (others use Excel's default).
TABLET_WIDTHS = {"B": 25.4, "C": 36.9, "D": 31.4, "E": 21.0, "F": 31.9, "G": 28.9, "H": 23.7,
                 "I": 23.4, "J": 48.0, "K": 29.7, "L": 34.3, "M": 24.1, "N": 30.1, "O": 24.9,
                 "P": 21.0, "Z": 32.9, "AA": 25.9}

# Site-list header (normalized) → tablet template column.
SOURCE = {
    "fid": "FID", "site #": "FID", "site no": "FID", "site number": "FID",
    "facility id": "Facility_ID", "facility_id": "Facility_ID", "facilityid": "Facility_ID",
    "name": "NAME", "facility name": "NAME", "site name": "NAME",
    "field": "FIELD", "slb inspection type": "FIELD", "inspection type": "FIELD",
    "county": "COUNTY",
    "area": "AREA", "route": "AREA",
    "latitude": "LATITUDE", "site latitude": "LATITUDE",
    "longitude": "LONGITUDE", "site longitude": "LONGITUDE",
}


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").strip()).lower()


def find_site_sheet(wb):
    for ws in wb.worksheets:
        if FlightReportV2._has_id_headers(ws):
            return ws
    # Lists without a Facility ID (for example Site #, Site Name, Latitude, Longitude).
    for ws in wb.worksheets:
        heads = {SOURCE.get(norm(c.value)) for c in ws[1]}
        if "NAME" in heads and ("FID" in heads or "LATITUDE" in heads):
            return ws
    raise SystemExit("No sheet has a site name with a Facility ID, FID or Site # in row 1.")


def build_tablet_template(src):
    cols = {}
    for c in src[1]:
        target = SOURCE.get(norm(c.value))
        if target and target not in cols:
            cols[target] = c.column

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data Collection"
    bold = Font(bold=True)
    center = Alignment(horizontal="center")
    for idx, header in enumerate(TABLET_HEADERS, 1):
        cell = ws.cell(1, idx, header)
        cell.font = bold
        cell.alignment = center
    for letter, width in TABLET_WIDTHS.items():
        ws.column_dimensions[letter].width = width

    out = 2
    no_id = []
    for r in range(2, src.max_row + 1):
        def get(name):
            if name not in cols:
                return None
            v = src.cell(r, cols[name]).value
            return v.strip() if isinstance(v, str) else v
        if get("Facility_ID") in (None, "") and get("NAME") in (None, "") and get("FID") in (None, ""):
            continue
        row = {
            "FID": get("FID") if "FID" in cols else out - 1,
            "Facility_ID": get("Facility_ID"),
            "NAME": get("NAME"),
            "FIELD": get("FIELD"),
            "COUNTY": get("COUNTY"),
            "AREA": area_from_route(get("AREA")),
            "LATITUDE": get("LATITUDE"),
            "LONGITUDE": get("LONGITUDE"),
        }
        if isinstance(row["FIELD"], str):
            row["FIELD"] = {"voluntary": "Voluntary", "required": "Required"}.get(norm(row["FIELD"]), row["FIELD"])
        if row["Facility_ID"] in (None, ""):
            no_id.append(row["NAME"])
        for idx, header in enumerate(TABLET_HEADERS, 1):
            if header in row and row[header] not in (None, ""):
                ws.cell(out, idx, row[header])
        out += 1

    last = out - 1
    ws.auto_filter.ref = f"A1:{get_column_letter(len(TABLET_HEADERS))}{last}"
    # Inspection Type dropdown, as in Ovintiv's template, but with the list in
    # the cell rule instead of a link to another workbook.
    dv = DataValidation(type="list", formula1='"Required,Voluntary"', allow_blank=True)
    dv.add(f"D2:D{max(last, 2)}")
    ws.add_data_validation(dv)
    notes = []
    if "FID" not in cols:
        notes.append("the list has no FID, so sites are numbered 1, 2, 3 ... in list order")
    if "Facility_ID" not in cols:
        notes.append("the list has no Facility ID column, so Facility_ID is blank for every site")
    elif no_id:
        notes.append("no Facility ID for: " + ", ".join(str(n) for n in no_id))
    for name in ("FIELD", "AREA", "COUNTY"):
        if name not in cols:
            notes.append(f"the list has no {name} column, so {name} is blank")
    return wb, last - 1, notes


def main(argv=None):
    parser = argparse.ArgumentParser(description="Make a month's template from Ovintiv's site list.")
    parser.add_argument("site_list")
    parser.add_argument("output")
    parser.add_argument("--report", action="store_true",
                        help="build the V2 report layout instead of the tablet template")
    parser.add_argument("--facility-type", default="Battery",
                        help="with --report: Facility Type for sites that do not have one")
    args = parser.parse_args(argv)
    sheet = find_site_sheet(openpyxl.load_workbook(args.site_list, data_only=True))
    if args.report:
        out, sites, notes = build_v2_template(sheet, args.facility_type)
    else:
        out, sites, notes = build_tablet_template(sheet)
    out.save(args.output)
    print(f"Wrote {args.output}: {sites} sites from '{sheet.title}'.")
    for note in notes:
        print("Note: " + note)


if __name__ == "__main__":
    sys.exit(main())
