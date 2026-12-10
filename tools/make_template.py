"""Turn an Ovintiv site list into a Flight Report V2 template that works with the app.

Usage:
    python tools/make_template.py SITE_LIST.xlsx OUTPUT.xlsx [--facility-type Battery]

The site list is the workbook Ovintiv sends: one row per site with FID,
Facility ID (or Facility_ID), NAME, FIELD, AREA, LATITUDE and LONGITUDE
(COUNTY and General Notes are ignored). A sheet that is already in the V2
layout (Site Name, Inspection Type, Site Latitude, ...) works too.

The output has a Data Collection sheet with the 32 report columns, the
Validation sheet with its named lists, and the dropdowns on each column,
laid out like the October 2026 final report.
"""
import argparse
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

HEADERS = [
    "FID", "Facility_ID", "Site Name", "Inspection Type", "Area", "Site Latitude",
    "Site Longitude", "Facility Type", "Detection Date", "Detection Time",
    "End Time of Survey", "Detection Type", "Magnitude", "Persistence", "Equipment",
    "Component", "Any Tank Hatches Fully Open?", "Flare Pilot Lit?",
    "Are Any Uncontrolled Emissions From Control Devices Visible With The OGI camera?",
    "HSE Observations", "HSE Notes", "Flyover Notes", "Number of Tanks", "Number of Flares",
    "Image URL", "Video URL", "Was Daily Verification Check Complete?",
    "Monitoring Instrument Used", "Technician Name", "Wind Speed (Knots)",
    "Temperature (F)", "Weather Conditions",
]

WIDTHS = [16.1, 16.1, 27.4, 48.4, 41.4, 24.6, 17.4, 14.4, 19.6, 18.4, 26.9, 17.6, 18.1,
          14.6, 14.9, 16.4, 30.0, 44.4, 77.6, 25.0, 34.4, 45.6, 21.0, 25.4, 33.6, 47.1,
          37.0, 27.4, 20.9, 19.6, 22.9, 22.4]

# Highlighted columns in the final report.
YELLOW = {"Any Tank Hatches Fully Open?", "Flare Pilot Lit?",
          "Are Any Uncontrolled Emissions From Control Devices Visible With The OGI camera?",
          "Number of Tanks", "Number of Flares", "Image URL", "Video URL",
          "Monitoring Instrument Used", "Technician Name", "Wind Speed (Knots)",
          "Temperature (F)", "Weather Conditions"}

# Validation sheet: column letter → (defined name or None, values). Same as the final report.
VALIDATION = {
    "A": ("YesNo", ["Yes", "No"]),
    "B": ("Facility_type", ["Well Site", "Battery", "Compressor Station", "Other"]),
    "C": ("Weather_Conditions", ["Sunny", "Cloudy"]),
    "D": ("Emission_Type", ["Leak", "Vent", "No Emission"]),
    "E": ("Size", ["Large", "Medium", "Small"]),
    "F": ("Persistence", ["Persistent", "Intermittent"]),
    "G": ("Tank_Hatches", ["Yes", "No", "N/A - No Tanks On-Site"]),
    "H": ("Flare_Unlit", ["Yes", "No", "N/A - No Control Device(s) On-Site"]),
    "I": ("Equipment", ["Tank - Oil", "Tank - PVRV", "Flare/Combustor", "Piping",
                        "Engine/Compr/Gen", "Separator", "Line Heater", "Pump", "Wellhead"]),
    "J": ("Component", ["Hatch", "PRV", "Connector", "Flange", "Pump Seal", "Valve", "Other"]),
    "K": ("Instrument", ["GSS 512"]),
    "L": ("InspectionType", ["Required", "Voluntary"]),
    "M": (None, ["Required LDAR", "Voluntary LDAR", "Voluntary OOOO", "Voluntary OOOOa",
                 "Voluntary OOOOb"]),
    "N": ("Control_Device_Emissions", ["Yes", "No", "N/A - No Control Device(s) On-Site"]),
}

# Report column → defined name for its dropdown.
DROPDOWNS = {
    "Inspection Type": "InspectionType",
    "Facility Type": "Facility_type",
    "Detection Type": "Emission_Type",
    "Magnitude": "Size",
    "Persistence": "Persistence",
    "Equipment": "Equipment",
    "Component": "Component",
    "Any Tank Hatches Fully Open?": "Tank_Hatches",
    "Flare Pilot Lit?": "Flare_Unlit",
    "Are Any Uncontrolled Emissions From Control Devices Visible With The OGI camera?": "Control_Device_Emissions",
    "Was Daily Verification Check Complete?": "YesNo",
    "Monitoring Instrument Used": "Instrument",
    "Weather Conditions": "Weather_Conditions",
}

# Site-list header (normalized) → report column.
SOURCE_ALIASES = {
    "fid": "FID",
    "facility id": "Facility_ID",
    "facility_id": "Facility_ID",
    "facilityid": "Facility_ID",
    "name": "Site Name",
    "site name": "Site Name",
    "field": "Inspection Type",
    "inspection type": "Inspection Type",
    "area": "Area",
    "latitude": "Site Latitude",
    "site latitude": "Site Latitude",
    "longitude": "Site Longitude",
    "site longitude": "Site Longitude",
    "facility type": "Facility Type",
}


def norm(text):
    return re.sub(r"\s+", " ", str(text or "").strip()).lower()


def snap(value, allowed):
    if value is None:
        return None
    key = norm(value)
    for item in allowed:
        if norm(item) == key:
            return item
    return str(value).strip()


def find_site_sheet(wb):
    for ws in wb.worksheets:
        heads = {norm(c.value) for c in ws[1]}
        if "fid" in heads and ({"facility id", "facility_id", "facilityid"} & heads):
            return ws
    raise SystemExit("No sheet has FID and Facility ID in row 1.")


def build(site_list, output, facility_type="Battery"):
    src = find_site_sheet(openpyxl.load_workbook(site_list, data_only=True))
    src_cols = {}
    for c in src[1]:
        target = SOURCE_ALIASES.get(norm(c.value))
        if target and target not in src_cols:
            src_cols[target] = c.column

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data Collection"
    val = wb.create_sheet("Validation")

    for letter, (name, items) in VALIDATION.items():
        for i, item in enumerate(items, 1):
            val[f"{letter}{i}"] = item
        if name:
            ref = f"Validation!${letter}$1:${letter}${len(items)}" if len(items) > 1 else f"Validation!${letter}$1"
            wb.defined_names[name] = DefinedName(name, attr_text=ref)
        val.column_dimensions[letter].width = max(12, max(len(x) for x in items) + 2)

    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    yellow = PatternFill("solid", fgColor="FFFFFF00")
    center = Alignment(horizontal="center", vertical="center")

    for idx, header in enumerate(HEADERS, 1):
        cell = ws.cell(1, idx, header)
        cell.font = Font(name="Calibri", size=11, bold=True)
        cell.alignment = center
        cell.border = border
        if header in YELLOW:
            cell.fill = yellow
        ws.column_dimensions[get_column_letter(idx)].width = WIDTHS[idx - 1]

    out_row = 2
    sites = 0
    for r in range(2, src.max_row + 1):
        fid = src.cell(r, src_cols["FID"]).value if "FID" in src_cols else None
        fac = src.cell(r, src_cols["Facility_ID"]).value if "Facility_ID" in src_cols else None
        if fid in (None, "") and fac in (None, ""):
            continue
        values = {}
        for header, col in src_cols.items():
            v = src.cell(r, col).value
            if isinstance(v, str):
                v = v.strip()
            values[header] = v
        values["Inspection Type"] = snap(values.get("Inspection Type"), VALIDATION["L"][1])
        if not values.get("Facility Type"):
            values["Facility Type"] = facility_type
        values["Facility Type"] = snap(values["Facility Type"], VALIDATION["B"][1])
        for idx, header in enumerate(HEADERS, 1):
            cell = ws.cell(out_row, idx, values.get(header))
            cell.alignment = center
            cell.border = border
            if header in YELLOW:
                cell.fill = yellow
        out_row += 1
        sites += 1

    last = get_column_letter(len(HEADERS))
    ws.auto_filter.ref = f"A1:{last}{max(out_row - 1, 1)}"
    for header, name in DROPDOWNS.items():
        letter = get_column_letter(HEADERS.index(header) + 1)
        dv = DataValidation(type="list", formula1=name, allow_blank=True, showErrorMessage=True)
        dv.add(f"{letter}2:{letter}1048576")
        ws.add_data_validation(dv)

    wb.save(output)
    print(f"Wrote {output}: {sites} sites from '{src.title}'.")
    missing = [h for h in ("FID", "Facility_ID", "Site Name", "Inspection Type", "Area",
                           "Site Latitude", "Site Longitude") if h not in src_cols]
    if missing:
        print("Not in the site list, left blank: " + ", ".join(missing))


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("site_list")
    parser.add_argument("output")
    parser.add_argument("--facility-type", default="Battery",
                        help="Facility Type for sites that do not have one (default: Battery)")
    args = parser.parse_args(argv)
    build(args.site_list, args.output, args.facility_type)


if __name__ == "__main__":
    sys.exit(main())
