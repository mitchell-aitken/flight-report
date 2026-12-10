"""Build a synthetic Flight Report V2 template and results folder for tests."""
import io
import os
import re
import sys
import zipfile
from datetime import datetime, time

import openpyxl
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

HEADERS = [
    "FID", "Facility_ID", "Site Name", "Inspection Type", "Area", "Site Latitude",
    "Site Longitude", "Facility Type", "Detection Date", "Detection Time",
    "End Time of Survey", "Detection Type", "Equipment", "Component",
    "Number of Tanks", "Number of Flares", "Magnitude", "Persistence",
    "HSE Observations", "HSE Notes", "Image URL", "Video URL", "Flyover Notes",
    "Flare Pilot Lit?", "Any Tank Hatches Fully Open?", "Flag",
]

LISTS = {
    "Emission_Type": ["Fugitive", "Vented", "Combustion"],
    "Size": ["Small", "Medium", "Large"],
    "Persistence": ["Intermittent", "Continuous"],
    "Equipment": ["Tank - Oil", "Tank - Water", "Flare/Combustor", "Line Heater",
                  "Piping", "Engine/Compr/Gen", "Wellhead", "Separator"],
    "Component": ["Hatch", "Connector", "PRV", "Other", "Valve"],
    "Flare_Unlit": ["Yes", "No", "N/A"],
    "Tank_Hatches": ["Yes", "No"],
}

X14_EXT = (
    '<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    '<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
    '<x14:dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" '
    'xr:uid="{11111111-2222-3333-4444-555555555555}">'
    '<x14:formula1><xm:f>Validation!$H$2:$H$4</xm:f></x14:formula1>'
    '<xm:sqref>W3:W500</xm:sqref></x14:dataValidation></x14:dataValidations></ext>'
)


def build_template(path, title="Data Collection", cover=False):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title
    if cover:
        c = wb.create_sheet("Cover", 0)
        c["A1"] = "Ovintiv flight report"
    for i, h in enumerate(HEADERS, 1):
        ws.cell(1, i, h)
    # Row 2: formula row like the real template.
    for i in range(1, len(HEADERS) + 1):
        ws.cell(2, i, f'=IF(COUNTA({openpyxl.utils.get_column_letter(i)}3:{openpyxl.utils.get_column_letter(i)}500)>0,"ok","")')
    sites = [
        (12, "OV-1044", "North Pad", "Voluntary", "North", 52.1, -114.2, "Well Site"),
        (18, "OV-2201", "Flare Bank", "TOA", "South", 52.2, -114.3, "Facility"),
        (21, "OV-3000", "East Battery", "Voluntary", "East", 52.3, -114.4, "Facility"),
        (25, 777, "Numeric Pad", "TOA", "West", 52.4, -114.5, "Well Site"),
    ]
    for r, row in enumerate(sites, 3):
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
        ws.cell(r, 6).number_format = "0.0000"
        ws.cell(r, len(HEADERS), f"=IF(M{r}=\"\",\"\",\"x\")")
    # Formula row in the middle of where appended rows go.
    ws.cell(9, len(HEADERS), "=1+1")

    val = wb.create_sheet("Validation")
    col = 1
    for name, items in LISTS.items():
        letter = openpyxl.utils.get_column_letter(col)
        val.cell(1, col, name)
        for r, item in enumerate(items, 2):
            val.cell(r, col, item)
        ref = f"Validation!${letter}$2:${letter}${len(items) + 1}"
        wb.defined_names[name] = DefinedName(name, attr_text=ref)
        col += 1
    # Flyover notes list in column H
    val.cell(1, 8, "Notes")
    for r, item in enumerate(["Leak confirmed", "No leak", "Venting"], 2):
        val.cell(r, 8, item)

    dv = DataValidation(type="list", formula1="Equipment", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("M3:M500")
    ws.protection.sheet = True
    ws.protection.password = "secret"

    buf = io.BytesIO()
    wb.save(buf)
    data = inject_x14(buf.getvalue(), "xl/worksheets/sheet2.xml" if cover else "xl/worksheets/sheet1.xml")
    with open(path, "wb") as f:
        f.write(data)


def inject_x14(data, part="xl/worksheets/sheet1.xml"):
    src = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            payload = src.read(info.filename)
            if info.filename == part:
                xml = payload.decode()
                xml = xml.replace(
                    "<worksheet ",
                    '<worksheet xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" ',
                    1,
                )
                xml = xml.replace("</worksheet>", "<extLst>" + X14_EXT + "</extLst></worksheet>")
                payload = xml.encode()
            dst.writestr(info, payload)
    return out.getvalue()


RES_HEADERS = ["Company Name", "Batch #", "Site #", "Date", "Time", "Emission Classification",
               "Equipment_Type", "Component_Type", "# of Tanks", "# of Flares",
               "Emission_Size", "Consistency", "HSE", "HSE Notes", "PICTURE", "VIDEO",
               "Pin #", "Gen. Notes"]


def write_results(path, rows, headers=RES_HEADERS, links=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    for i, h in enumerate(headers, 1):
        ws.cell(1, i, h)
    for r, row in enumerate(rows, 2):
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
    for (r, c), url in (links or {}).items():
        ws.cell(r, c).hyperlink = url
    wb.save(path)


def build_results(folder):
    os.makedirs(folder, exist_ok=True)
    pic, vid = 15, 16
    a_rows = [
        ["Acme", 1, "OV-1044", "2026-03-04", "09:14", "fugitive", "tank", "thief hatch", 2, None,
         "small", " continuous ", "No", None, "IMG_1", "VID_1", 3, "Hatch on west tank"],
        ["Acme", 1, "OV-1044", "2026-03-04", "09:16", "Vented", "flare", "unlit", None, 1,
         "Medium", "n/a", None, None, "IMG_2", None, 4, "Emissions, flare not burning"],
        ["Acme", 1, 18, datetime(2026, 3, 5), time(13, 58), "Combustion", "heater", "lit", None, 2,
         "huge", "Intermittent", "Yes", "Slippery stairs", None, "VID_3", 5, None],
        ["Acme", 1, "OV-9999", "2026-03-05", "10:00", "Fugitive", "pipe", "t connection", None, None,
         None, None, None, None, None, None, None, "Unknown site"],
        ["Acme", 1, "OV-3000", "03/06/2026", "9:59 (MST)", "Fugitive", "compressor", "prv", None, None,
         "Large", "Continuous", None, None, None, None, None, "PRV leak"],
        ["Acme", 1, None, None, None, None, None, None, None, None, None, None, None, None, None, None, None, None],
        ["Acme", 1, "OV-2201", None, None, None, None, None, None, None, None, None, None, None, None, None, None, None],
    ]
    a_links = {(2, pic): "https://contoso-my.sharepoint.com/img1", (2, vid): "https://x/vid1",
               (3, pic): "https://x/img2", (4, vid): "https://x/vid3"}
    write_results(os.path.join(folder, "a_tablet.xlsx"), a_rows, links=a_links)

    hdr_b = [h if h != "Gen. Notes" else "Gen Notes" for h in RES_HEADERS]
    b_rows = [
        # duplicate of first leak in a with fewer cells -> dropped
        ["Acme", 2, "OV-1044", "2026-03-04", "09:14", "fugitive", "tank", "thief hatch", 2, None,
         "small", "continuous", "No", None, None, None, None, "Hatch on west tank"],
        # third leak at OV-1044 -> appended row
        ["Acme", 2, "OV-1044", "2026-03-07", 0.5, "Fugitive", "wellhead", "open tank", None, None,
         "Small", "Intermittent", None, None, None, None, None, "Open hatch"],
        # numeric facility id 777 as 777.0
        ["Acme", 2, 777.0, "2026-03-07", "23:59", "Fugitive", "Separator", "weird thing", None, None,
         "Small", "sometimes", None, None, None, None, None, "x"],
        # matches FID 21 (fallback key)
        ["Acme", 2, 21, "2026-03-08", "bad time", "Fugitive", "Separator", "other", None, None,
         None, None, None, None, None, None, None, "fid match"],
    ]
    write_results(os.path.join(folder, "b_tablet.xlsx"), b_rows, headers=hdr_b)
    with open(os.path.join(folder, "~$a_tablet.xlsx"), "wb") as f:
        f.write(b"lock")
    with open(os.path.join(folder, "notes.txt"), "w") as f:
        f.write("ignore me")


if __name__ == "__main__":
    out = sys.argv[1]
    os.makedirs(out, exist_ok=True)
    build_template(os.path.join(out, "template.xlsx"))
    build_results(os.path.join(out, "results"))
    build_template(os.path.join(out, "template_renamed.xlsx"), "Sept Flights & Data", cover=True)
    print("fixtures in", out)
