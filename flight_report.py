"""Flight Report V2 merge logic.

This is the Flight Report V2 path of csvmerge.py with the Tk window removed,
so the same code runs in the browser (Pyodide) or from the command line.
File dialogs and message boxes are replaced by arguments, a log callback and
a status callback. Files are passed in and returned as bytes.
"""

import copy
import io
import re
import traceback
import zipfile
from xml.sax.saxutils import escape as xml_escape
from datetime import datetime, date, timedelta, time as time_of_day

import openpyxl
from openpyxl.worksheet.hyperlink import Hyperlink


# ── Flight Report V2 template layout (from the October 2026 final report) ──
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.utils import get_column_letter

V2_HEADERS = [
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

# FID, then the column widths of the November 2026 final report.
V2_WIDTHS = [10.0, 28.71, 29.14, 48.43, 26.71, 18.0, 17.43, 14.43, 24.14, 18.43, 26.86, 17.71, 18.14,
             14.71, 22.71, 16.43, 30.0, 44.43, 76.57, 25.0, 77.29, 45.71, 21.0, 25.43, 39.86, 42.71,
             37.0, 27.29, 16.14, 19.71, 22.86, 22.29]

V2_YELLOW = set()  # the November 2026 final report has no highlighted columns

# Validation sheet: column letter → (defined name or None, values). Same as the final report.
V2_VALIDATION = {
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
V2_DROPDOWNS = {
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
SITE_LIST_ALIASES = {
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
    # Site lists with Facility Name / Route / SLB Inspection Type (December 2026 on).
    "facility name": "Site Name",
    "route": "Area",
    "slb inspection type": "Inspection Type",
}

# Ovintiv route codes (December 2026 site list) → the areas used in the reports.
AREA_BY_ROUTE = (
    ("east", "EAST - HOWARD/GLASSCOCK"),
    ("north", "NORTH - MARTIN/ANDREWS"),
    ("south", "SOUTH - MIDLAND/UPTON"),
    ("west", "WEST - MARTIN/ANDREW"),
)


def area_from_route(value):
    """'WT SOUTH RT 01' → 'SOUTH - MIDLAND/UPTON'. Other values are returned unchanged."""
    if not isinstance(value, str):
        return value
    m = re.match(r"^\s*WT\s+(east|north|south|west)\b", value, re.I)
    if not m:
        return value
    return dict(AREA_BY_ROUTE)[m.group(1).lower()]


# Site-list facility types → Validation spelling.
FACILITY_TYPE_SYNONYMS = {
    "tank battery": "Battery",
    "battery": "Battery",
    "ctb": "Battery",
    "central tank battery": "Battery",
    "well": "Well Site",
    "wellsite": "Well Site",
    "well site": "Well Site",
    "compressor": "Compressor Station",
    "compressor station": "Compressor Station",
}


def _norm(text):
    return re.sub(r"\s+", " ", str(text or "").strip()).lower()


def _snap_list(value, allowed):
    if value is None:
        return None
    key = _norm(value)
    for item in allowed:
        if _norm(item) == key:
            return item
    return str(value).strip()



def is_site_list_header(text):
    return _norm(text) in ("facility id", "facility_id", "facilityid")


def build_v2_template(src, facility_type="Battery"):
    """Flight Report V2 workbook built from an Ovintiv site-list worksheet.

    Returns (workbook, number of sites, report columns the list did not have).
    """
    src_cols = {}
    for c in src[1]:
        target = SITE_LIST_ALIASES.get(_norm(c.value))
        if target and target not in src_cols:
            src_cols[target] = c.column

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Data Collection"
    val = wb.create_sheet("Validation")

    for letter, (name, items) in V2_VALIDATION.items():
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

    for idx, header in enumerate(V2_HEADERS, 1):
        cell = ws.cell(1, idx, header)
        cell.font = Font(name="Calibri", size=11, bold=True)
        if header in V2_YELLOW:
            cell.fill = yellow
        ws.column_dimensions[get_column_letter(idx)].width = V2_WIDTHS[idx - 1]

    out_row = 2
    sites = 0
    for r in range(2, src.max_row + 1):
        fid = src.cell(r, src_cols["FID"]).value if "FID" in src_cols else sites + 1
        fac = src.cell(r, src_cols["Facility_ID"]).value if "Facility_ID" in src_cols else None
        name = src.cell(r, src_cols["Site Name"]).value if "Site Name" in src_cols else None
        if fac in (None, "") and name in (None, "") and ("FID" not in src_cols or fid in (None, "")):
            continue
        values = {}
        for header, col in src_cols.items():
            v = src.cell(r, col).value
            if isinstance(v, str):
                v = v.strip()
            values[header] = v
        values["Inspection Type"] = _snap_list(values.get("Inspection Type"), V2_VALIDATION["L"][1])
        values["Area"] = area_from_route(values.get("Area"))
        if not values.get("Facility Type"):
            values["Facility Type"] = facility_type
        values["Facility Type"] = FACILITY_TYPE_SYNONYMS.get(_norm(values["Facility Type"]), values["Facility Type"])
        values["Facility Type"] = _snap_list(values["Facility Type"], V2_VALIDATION["B"][1])
        if "FID" not in src_cols:
            values["FID"] = fid  # numbered 1, 2, 3 ... in site-list order
        for idx, header in enumerate(V2_HEADERS, 1):
            cell = ws.cell(out_row, idx, values.get(header))
            cell.border = border
            if header in V2_YELLOW:
                cell.fill = yellow
        out_row += 1
        sites += 1

    last = get_column_letter(len(V2_HEADERS))
    ws.auto_filter.ref = f"A1:{last}{max(out_row - 1, 1)}"
    for header, name in V2_DROPDOWNS.items():
        letter = get_column_letter(V2_HEADERS.index(header) + 1)
        dv = DataValidation(type="list", formula1=name, allow_blank=True, showErrorMessage=True)
        dv.add(f"{letter}2:{letter}1048576")
        ws.add_data_validation(dv)

    missing = [h for h in ("Facility_ID", "Site Name", "Inspection Type", "Area",
                           "Site Latitude", "Site Longitude") if h not in src_cols]
    if "FID" not in src_cols:
        missing.insert(0, "FID (numbered 1, 2, 3 ... in site-list order)")
    if "Facility_ID" in src_cols:
        no_id = [ws.cell(r, 3).value for r in range(2, ws.max_row + 1)
                 if ws.cell(r, 2).value in (None, "") and ws.cell(r, 3).value not in (None, "")]
        if no_id and len(no_id) == sites:
            missing.append("Facility_ID (blank for every site; tablet Site # is matched to FID)")
        else:
            missing.extend(f"Facility_ID for {n} (left blank)" for n in no_id)
    return wb, sites, missing



class MergeError(Exception):
    """A problem the desktop app showed in an error box."""


class FlightReportV2:
    # Results column → Flight Report V2 header. File 2 stays the tablet workbook.
    FLIGHT_V2_COLUMN_MAP = {
        'Date':                     'Detection Date',
        'Time':                     'Detection Time',
        'Emission Classification':  'Detection Type',
        'Equipment_Type':           'Equipment',
        'Component_Type':           'Component',
        '# of Tanks':               'Number of Tanks',
        '# of Flares':              'Number of Flares',
        'Emission_Size':            'Magnitude',
        'Consistency':              'Persistence',
        'HSE':                      'HSE Observations',
        'HSE Notes':                'HSE Notes',
        'PICTURE':                  'Image URL',
        'VIDEO':                    'Video URL',
        'Gen. Notes':               'Flyover Notes',
    }

    # Copied onto extra detection rows. Never overwritten from the tablet file.
    FLIGHT_V2_IDENTITY_COLUMNS = (
        'FID',
        'Facility_ID',
        'Site Name',
        'Inspection Type',
        'Area',
        'Site Latitude',
        'Site Longitude',
        'Facility Type',
        # Older templates that use the tablet column names.
        'NAME',
        'FIELD',
        'COUNTY',
        'AREA',
        'LATITUDE',
        'LONGITUDE',
    )

    # Older templates name their columns like the tablet file (Date, Time,
    # Equipment_Type, PICTURE, ...). Tablet header → template header where
    # the names differ.
    LEGACY_ALIASES = {
        'gen. notes': 'General Notes',
        'gen notes': 'General Notes',
    }
    # Tablet columns never copied into an older template.
    LEGACY_SKIP = {'site #', 'company name', 'batch #', 'site name', 'fid', 'facility_id'}
    # Any of these in the template means the V2 layout.
    V2_MARKER_HEADERS = ('Detection Date', 'Detection Time', 'Detection Type')

    # Template header → defined name on the Validation sheet.
    FLIGHT_V2_DROPDOWN_NAMES = {
        'Detection Type': 'Emission_Type',
        'Magnitude': 'Size',
        'Persistence': 'Persistence',
        'Equipment': 'Equipment',
        'Component': 'Component',
        'Flare Pilot Lit?': 'Flare_Unlit',
        'Any Tank Hatches Fully Open?': 'Tank_Hatches',
    }

    # Tablet wording → Validation-sheet wording. Keys are lowercase.
    FLIGHT_V2_SYNONYMS = {
        'Detection Type': {
            'maintenance': 'Vent',
            'venting': 'Vent',
        },
        'Magnitude': {},
        'Persistence': {},
        'Equipment': {
            'tank': 'Tank - Oil',
            'flare': 'Flare/Combustor',
            'heater': 'Line Heater',
            'pipe': 'Piping',
            'compressor': 'Engine/Compr/Gen',
            'wellhead': 'Wellhead',
        },
        'Component': {
            'thief hatch': 'Hatch',
            't connection': 'Connector',
            'prv': 'PRV',
            'other': 'Other',
            'tank vent': 'Other',
        },
    }

    # Component_Type values that belong on a different dropdown column.
    # Component itself is left blank.
    FLIGHT_V2_COMPONENT_REROUTE = {
        'lit': ('Flare Pilot Lit?', 'Yes'),
        'unlit': ('Flare Pilot Lit?', 'No'),
        'open tank': ('Any Tank Hatches Fully Open?', 'Yes'),
    }

    FLIGHT_V2_SHEET = 'Data Collection'
    FLIGHT_V2_DATA_START_ROW = 3
    _X14_EXT_RE = re.compile(
        r'<ext\b[^>]*uri="\{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF\}"[^>]*>.*?</ext>',
        re.DOTALL,
    )

    FLIGHT_V2_DEDUP_FIELDS = (
        "Date",
        "Time",
        "Emission Classification",
        "Equipment_Type",
        "Component_Type",
        "# of Tanks",
        "# of Flares",
        "Emission_Size",
        "Consistency",
        "HSE",
        "HSE Notes",
        "Gen. Notes",
    )

    def __init__(self, log=None, status=None):
        self._log = log
        self._status = status
        self._data_sheet = None

    def log(self, message, level="INFO"):
        if self._log is not None:
            self._log(str(message), level)
        else:
            stamp = datetime.now().strftime("%H:%M:%S")
            print(f"[{stamp}] [{level}] {message}")

    def status(self, message):
        if self._status is not None:
            self._status(str(message))

    # ── Helpers (unchanged from csvmerge.py) ──────────────────────────
    @staticmethod
    def _norm_merge_key(value):
        """Normalize an id so 2, 2.0, and "2" match."""
        if value is None:
            return ""
        text = str(value).strip()
        if not text:
            return ""
        try:
            number = float(text)
            if number.is_integer():
                return str(int(number))
            return str(number)
        except (ValueError, TypeError):
            return text

    @staticmethod
    def _header_map(worksheet):
        headers = {}
        for col_idx in range(1, worksheet.max_column + 1):
            header = worksheet.cell(1, col_idx).value
            if header is None:
                continue
            text = str(header).strip()
            if text:
                headers[text] = col_idx
        return headers

    @staticmethod
    def _lookup_header(headers, name):
        if name in headers:
            return headers[name]
        target = name.strip().lower()
        for header, col_idx in headers.items():
            if header.strip().lower() == target:
                return col_idx
        return None

    @staticmethod
    def _cell_is_formula(cell):
        value = cell.value
        if value is None:
            return False
        if isinstance(value, str):
            return value.startswith("=")
        return hasattr(value, "text")

    @staticmethod
    def _collapse_text(value):
        return re.sub(r"\s+", " ", str(value).strip())

    @staticmethod
    def _snap_dropdown(value, allowed, synonyms):
        """Return (canonical value or None, status).

        status is empty, blank, match, synonym, or unmatched.
        The canonical value is the exact Validation-sheet string.
        """
        if value is None:
            return None, "empty"
        text = FlightReportV2._collapse_text(value)
        if text == "":
            return None, "empty"
        if text.lower() == "n/a":
            return None, "blank"
        allowed_map = {}
        for item in allowed:
            allowed_map[FlightReportV2._collapse_text(item).lower()] = str(item).strip()
        key = text.lower()
        if key in allowed_map:
            return allowed_map[key], "match"
        synonym = synonyms.get(key)
        if synonym:
            synonym_key = FlightReportV2._collapse_text(synonym).lower()
            if synonym_key in allowed_map:
                return allowed_map[synonym_key], "synonym"
        return None, "unmatched"

    @staticmethod
    def _flight_v2_end_time(value):
        """Detection time plus 2 minutes, keeping the timezone suffix."""
        if value is None:
            return None
        suffix = ""
        hour_width = 2
        if isinstance(value, datetime):
            hours, minutes = value.hour, value.minute
        elif isinstance(value, time_of_day):
            hours, minutes = value.hour, value.minute
        elif isinstance(value, (int, float)) and not isinstance(value, bool):
            number = float(value)
            if number < 0 or number >= 1:
                return None
            total_minutes = int(round(number * 24 * 60))
            hours, minutes = divmod(total_minutes, 60)
        else:
            text = str(value).strip()
            if not text:
                return None
            match = re.match(r"^(\d{1,2}):(\d{2})(?::\d{2})?\s*(\([^)]*\))?$", text)
            if not match:
                return None
            hours = int(match.group(1))
            minutes = int(match.group(2))
            hour_width = len(match.group(1))
            suffix = match.group(3) or ""
        if hours > 23 or minutes > 59:
            return None
        rolled = datetime(2000, 1, 1, hours, minutes) + timedelta(minutes=2)
        if hour_width >= 2:
            hour_text = f"{rolled.hour:02d}"
        else:
            hour_text = str(rolled.hour)
        body = f"{hour_text}:{rolled.minute:02d}"
        if suffix:
            body = f"{body} {suffix}"
        return body

    @staticmethod
    def _parse_result_date(value):
        if value is None or value == "":
            return None
        if isinstance(value, datetime):
            return value.date()
        if isinstance(value, date):
            return value
        text = str(value).strip()
        if not text:
            return None
        for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m/%d/%y", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(text, fmt).date()
            except ValueError:
                continue
        try:
            return datetime.fromisoformat(text.replace("Z", "")).date()
        except ValueError:
            return None

    def _flight_v2_named_values(self, workbook, defined_name):
        """Read one Validation-sheet list through its defined name."""
        defined = workbook.defined_names.get(defined_name)
        if defined is None:
            self.log(f"Defined name '{defined_name}' was not found.", "WARNING")
            return []
        match = re.search(
            r"(?:'(?P<quoted>[^']+)'|(?P<plain>[^'!]+))!"
            r"\$(?P<col1>[A-Z]+)\$(?P<row1>\d+)"
            r"(?::\$(?P<col2>[A-Z]+)\$(?P<row2>\d+))?",
            defined.attr_text,
        )
        if not match:
            self.log(
                f"Could not read defined name '{defined_name}': {defined.attr_text}",
                "WARNING",
            )
            return []
        sheet_name = match.group("quoted") or match.group("plain")
        if sheet_name not in workbook.sheetnames:
            self.log(f"Sheet '{sheet_name}' for '{defined_name}' is missing.", "WARNING")
            return []
        sheet = workbook[sheet_name]
        col1 = openpyxl.utils.column_index_from_string(match.group("col1"))
        row1 = int(match.group("row1"))
        col2 = openpyxl.utils.column_index_from_string(match.group("col2") or match.group("col1"))
        row2 = int(match.group("row2") or match.group("row1"))
        values = []
        for col_idx in range(min(col1, col2), max(col1, col2) + 1):
            for row_idx in range(min(row1, row2), max(row1, row2) + 1):
                cell_value = sheet.cell(row_idx, col_idx).value
                if cell_value is not None and str(cell_value).strip():
                    values.append(str(cell_value).strip())
        return values

    def _load_flight_v2_dropdowns(self, workbook):
        lists = {}
        for header, defined_name in self.FLIGHT_V2_DROPDOWN_NAMES.items():
            lists[header] = self._flight_v2_named_values(workbook, defined_name)
            self.log(f"Dropdown {header}: {lists[header]}")
        return lists

    def _write_flight_v2_cell(self, worksheet, row_idx, col_idx, value):
        cell = worksheet.cell(row_idx, col_idx)
        if self._cell_is_formula(cell):
            self.log(f"Skipped formula cell {cell.coordinate}", "WARNING")
            return None
        cell.value = value
        return cell

    def _identity_snapshot(self, worksheet, headers, row_idx):
        values = {}
        formats = {}
        for column_name in self.FLIGHT_V2_IDENTITY_COLUMNS:
            col_idx = headers.get(column_name)
            if not col_idx:
                continue
            cell = worksheet.cell(row_idx, col_idx)
            if self._cell_is_formula(cell):
                continue
            values[column_name] = cell.value
            formats[column_name] = cell.number_format
        return values, formats

    def _append_flight_v2_row(self, worksheet, headers, identity_values, identity_formats, row_idx):
        for column_name, value in identity_values.items():
            col_idx = headers.get(column_name)
            if not col_idx:
                continue
            cell = self._write_flight_v2_cell(worksheet, row_idx, col_idx, value)
            if cell is not None:
                number_format = identity_formats.get(column_name)
                if number_format:
                    cell.number_format = number_format
        return row_idx

    # ── Data-validation extension (works on bytes instead of paths) ───
    @staticmethod
    def _xlsx_sheet_part(archive, sheet_name):
        workbook_xml = archive.read("xl/workbook.xml").decode("utf-8")
        rels_xml = archive.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        # Sheet names are XML-escaped in workbook.xml (for example & -> &amp;).
        escaped = xml_escape(sheet_name, {'"': "&quot;"})
        names = {re.escape(sheet_name), re.escape(escaped)}
        name_re = "(?:" + "|".join(names) + ")"
        sheet_match = re.search(
            rf'<sheet\b[^>]*name="{name_re}"[^>]*r:id="([^"]+)"',
            workbook_xml,
        )
        if not sheet_match:
            sheet_match = re.search(
                rf'<sheet\b[^>]*r:id="([^"]+)"[^>]*name="{name_re}"',
                workbook_xml,
            )
        if not sheet_match:
            return None
        relationship_id = sheet_match.group(1)
        rel_match = re.search(
            rf'<Relationship\b[^>]*Id="{relationship_id}"[^>]*Target="([^"]+)"',
            rels_xml,
        )
        if not rel_match:
            rel_match = re.search(
                rf'<Relationship\b[^>]*Target="([^"]+)"[^>]*Id="{relationship_id}"',
                rels_xml,
            )
        if not rel_match:
            return None
        target = rel_match.group(1).lstrip("/")
        if target.startswith("../"):
            target = target[3:]
        if not target.startswith("xl/"):
            target = "xl/" + target
        return target

    @classmethod
    def _extract_x14_validation_ext(cls, xlsx_bytes, sheet_name):
        try:
            with zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as archive:
                part = cls._xlsx_sheet_part(archive, sheet_name)
                if not part or part not in archive.namelist():
                    return None
                xml = archive.read(part).decode("utf-8")
        except (OSError, zipfile.BadZipFile, KeyError, UnicodeDecodeError):
            return None
        match = cls._X14_EXT_RE.search(xml)
        return match.group(0) if match else None

    @classmethod
    def _restore_x14_validation_ext(cls, xlsx_bytes, sheet_name, ext_xml):
        """Put the extension dropdown back if openpyxl dropped it on save.

        Returns (restored, bytes). bytes is unchanged when nothing was restored.
        """
        if not ext_xml:
            return False, xlsx_bytes
        try:
            with zipfile.ZipFile(io.BytesIO(xlsx_bytes)) as archive:
                part = cls._xlsx_sheet_part(archive, sheet_name)
                if not part or part not in archive.namelist():
                    return False, xlsx_bytes
                xml = archive.read(part).decode("utf-8")
                if "x14:dataValidations" in xml:
                    return False, xlsx_bytes
                # xr:uid is declared on the original worksheet, which openpyxl
                # does not keep. The dropdown does not need that attribute.
                ext_xml = re.sub(r'\s+xr:uid="[^"]*"', "", ext_xml)
                if "</extLst>" in xml:
                    xml = xml.replace("</extLst>", ext_xml + "</extLst>", 1)
                else:
                    xml = xml.replace(
                        "</worksheet>",
                        "<extLst>" + ext_xml + "</extLst></worksheet>",
                        1,
                    )
                infos = archive.infolist()
                payloads = {info.filename: archive.read(info.filename) for info in infos}
            payloads[part] = xml.encode("utf-8")
            out = io.BytesIO()
            with zipfile.ZipFile(out, "w") as updated:
                for info in infos:
                    updated.writestr(info, payloads[info.filename])
            return True, out.getvalue()
        except (OSError, zipfile.BadZipFile, KeyError, UnicodeDecodeError):
            return False, xlsx_bytes

    @staticmethod
    def _external_link_parts(archive):
        """External link part paths, in the order workbook.xml lists them."""
        try:
            workbook_xml = archive.read("xl/workbook.xml").decode("utf-8")
            rels_xml = archive.read("xl/_rels/workbook.xml.rels").decode("utf-8")
        except KeyError:
            return []
        block = re.search(r"<(?:\w+:)?externalReferences\b.*?</(?:\w+:)?externalReferences>", workbook_xml, re.S)
        if not block:
            return []
        parts = []
        for rid in re.findall(r'<(?:\w+:)?externalReference\b[^>]*\bid="([^"]+)"', block.group(0)):
            rel = re.search(rf'<Relationship\b[^>]*Id="{re.escape(rid)}"[^>]*>', rels_xml)
            target = re.search(r'Target="([^"]+)"', rel.group(0)) if rel else None
            if not target:
                parts.append(None)
                continue
            t = target.group(1)
            if t.startswith("/"):
                t = t[1:]
            elif not t.startswith("xl/"):
                t = "xl/" + t
            parts.append(t)
        return parts

    def _restore_external_links(self, template_bytes, out_bytes):
        """Copy the template's external-link parts into the saved file unchanged.

        openpyxl rewrites the cached values of links to other workbooks, and
        Excel then reports 'Repaired Records: External formula reference'.
        """
        try:
            with zipfile.ZipFile(io.BytesIO(template_bytes)) as tz:
                t_parts = self._external_link_parts(tz)
                if not t_parts:
                    return out_bytes
                t_files = {n: tz.read(n) for n in tz.namelist()}
            with zipfile.ZipFile(io.BytesIO(out_bytes)) as oz:
                o_parts = self._external_link_parts(oz)
                infos = oz.infolist()
                payloads = {i.filename: oz.read(i.filename) for i in infos}
        except (OSError, zipfile.BadZipFile, UnicodeDecodeError):
            return out_bytes
        if len(t_parts) != len(o_parts):
            self.log("External links in the template could not be matched; left as openpyxl wrote them.", "WARNING")
            return out_bytes

        def rels_of(part):
            folder, name = part.rsplit("/", 1)
            return f"{folder}/_rels/{name}.rels"

        replaced = 0
        for t_part, o_part in zip(t_parts, o_parts):
            if not t_part or not o_part or t_part not in t_files or o_part not in payloads:
                continue
            payloads[o_part] = t_files[t_part]
            t_rels, o_rels = rels_of(t_part), rels_of(o_part)
            if t_rels in t_files and o_rels in payloads:
                payloads[o_rels] = t_files[t_rels]
            replaced += 1
        if not replaced:
            return out_bytes
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zw:
            for info in infos:
                zw.writestr(info, payloads[info.filename])
        self.log(f"Kept {replaced} link(s) to other workbooks exactly as in the template.")
        return out.getvalue()

    SHAREPOINT_SITES = "https://championx.sharepoint.com/sites/"

    @classmethod
    def normalize_media_url(cls, url):
        """Return (url, problem). Links become https://championx.sharepoint.com/sites/...

        Drops the /:v:/r or /:i:/r redirect prefix SharePoint adds to copied
        links, fixes the OneDrive host (championx-my) and http. problem is a
        short reason when the link still does not start with the standard prefix.
        """
        if url is None:
            return None, None
        text = str(url).strip()
        if not text:
            return None, None
        text = re.sub(r"^http://", "https://", text, flags=re.I)
        text = re.sub(r"^https://championx-my\.sharepoint\.com", "https://championx.sharepoint.com", text, flags=re.I)
        text = re.sub(r"^https://championx\.sharepoint\.com", "https://championx.sharepoint.com", text, flags=re.I)
        text = re.sub(r"^(https://championx\.sharepoint\.com)/:[a-z]:/r/", r"\1/", text, flags=re.I)
        if text.startswith(cls.SHAREPOINT_SITES):
            return text, None
        if re.match(r"^https://championx\.sharepoint\.com/:[a-z]:/s/", text, re.I):
            return text, "is a sharing link (/:x:/s/), not a file link"
        if re.match(r"^https://championx\.sharepoint\.com/personal/", text, re.I):
            return text, "points to a personal OneDrive, not the team site"
        if not re.match(r"^https?://", text, re.I):
            return None, "is not a web link"
        return text, "is not on championx.sharepoint.com/sites"

    def _media_link(self, record, res_name, source_label):
        """Normalized link for a PICTURE or VIDEO cell, from its hyperlink or its text."""
        raw = record["hyperlinks"].get(res_name)
        if not raw:
            value = record["values"].get(res_name)
            if isinstance(value, str) and re.match(r"^\s*https?://", value, re.I):
                raw = value
        if not raw:
            return None
        url, problem = self.normalize_media_url(raw)
        if url and url != raw:
            self._links_fixed = getattr(self, "_links_fixed", 0) + 1
        if problem:
            self.log(f"{source_label} Site # '{record['site_key']}': {res_name} link {problem}: {str(raw)[:120]}", "WARNING")
        return url

    # ── Results folder ────────────────────────────────────────────────
    def _flight_v2_signature(self, site_key, values):
        """Identity of one detection, so the same leak in two files is kept once."""
        parts = [site_key]
        for field in self.FLIGHT_V2_DEDUP_FIELDS:
            value = values.get(field)
            if field == "Date":
                parsed = self._parse_result_date(value)
                parts.append(parsed.isoformat() if parsed else "")
            elif value is None:
                parts.append("")
            else:
                parts.append(self._collapse_text(value).lower())
        return tuple(parts)

    def _load_flight_v2_folder(self, result_files):
        """Read every results workbook in a folder.

        result_files is a list of (file name, bytes) for the files directly in
        the selected folder. Rows that describe the same detection are
        collapsed to one, keeping the copy that has more filled cells.
        Distinct leaks at the same site and time stay separate.
        """
        by_name = {}
        for name, data in result_files:
            by_name[name] = data
        names = sorted(
            name for name in by_name
            if not name.startswith("~$") and name.lower().endswith((".xlsx", ".xlsm"))
        )
        if not names:
            self.log(
                "The results folder is empty or has no Excel files. "
                "The report is saved with no detections.",
                "WARNING",
            )
            self.log("Results files: 0")
            self.log("Distinct detections: 0")
            self.log("Duplicate detections skipped: 0")
            self.log("Dates included: none")
            return []

        records = []
        best_by_signature = {}
        duplicates = 0
        for name in names:
            self.log(f"Loading results: {name}")
            workbook = openpyxl.load_workbook(io.BytesIO(by_name[name]), data_only=False)
            worksheet = workbook.active
            headers = self._header_map(worksheet)
            site_col = self._lookup_header(headers, "Site #")
            if site_col is None:
                workbook.close()
                raise ValueError(f"'Site #' column was not found in {name}.")

            resolved = {}
            for res_name in self.FLIGHT_V2_COLUMN_MAP:
                res_col = self._lookup_header(headers, res_name)
                if res_col is None and res_name == "Gen. Notes":
                    res_col = self._lookup_header(headers, "Gen Notes")
                resolved[res_name] = res_col

            file_rows = 0
            for row_idx in range(2, worksheet.max_row + 1):
                site_key = self._norm_merge_key(worksheet.cell(row_idx, site_col).value)
                if not site_key:
                    continue
                values = {}
                hyperlinks = {}
                all_values = {}
                all_links = {}
                for header, col_idx in headers.items():
                    cell = worksheet.cell(row_idx, col_idx)
                    if cell.value is None or str(cell.value).strip() == "":
                        continue
                    all_values[header] = cell.value
                    if cell.hyperlink and cell.hyperlink.target:
                        all_links[header] = cell.hyperlink.target
                for res_name, res_col in resolved.items():
                    if res_col is None:
                        continue
                    cell = worksheet.cell(row_idx, res_col)
                    if cell.value is None or str(cell.value).strip() == "":
                        continue
                    values[res_name] = cell.value
                    if cell.hyperlink and cell.hyperlink.target:
                        hyperlinks[res_name] = cell.hyperlink.target
                if not any(values.get(field) not in (None, "") for field in (
                    "Date", "Time", "Emission Classification", "Equipment_Type",
                    "Component_Type", "Gen. Notes", "HSE Notes", "PICTURE", "VIDEO",
                    "Emission_Size", "Consistency",
                )):
                    continue
                record = {
                    "site_key": site_key,
                    "source": name,
                    "source_row": row_idx,
                    "date": self._parse_result_date(values.get("Date")),
                    "values": values,
                    "hyperlinks": hyperlinks,
                    "all_values": all_values,
                    "all_links": all_links,
                }
                signature = self._flight_v2_signature(site_key, values)
                score = len(values) + len(hyperlinks)
                previous = best_by_signature.get(signature)
                if previous is None:
                    best_by_signature[signature] = (score, len(records))
                    records.append(record)
                    file_rows += 1
                elif score > previous[0]:
                    records[previous[1]] = record
                    best_by_signature[signature] = (score, previous[1])
                    duplicates += 1
                else:
                    duplicates += 1
            workbook.close()
            self.log(f"  {file_rows} detection rows kept from {name}")

        def sort_key(record):
            site_key = record["site_key"]
            try:
                site_num = (0, int(site_key))
            except ValueError:
                site_num = (1, site_key)
            clock = record["values"].get("Time")
            return (
                site_num,
                record["date"] or date.min,
                "" if clock is None else str(clock),
                self._collapse_text(record["values"].get("Gen. Notes") or ""),
            )

        records.sort(key=sort_key)
        dates_found = sorted({record["date"].isoformat() for record in records if record["date"]})
        self.log(f"Results files: {len(names)}")
        self.log(f"Distinct detections: {len(records)}")
        self.log(f"Duplicate detections skipped: {duplicates}")
        self.log(f"Dates included: {', '.join(dates_found) if dates_found else 'none'}")
        return records

    def _find_data_sheet(self, workbook):
        """Name of the sheet to fill, whatever it is called.

        'Data Collection' when it exists (any capitalization or spacing),
        otherwise the first sheet whose row 1 has FID and Facility_ID.
        """
        if self.FLIGHT_V2_SHEET in workbook.sheetnames:
            return self.FLIGHT_V2_SHEET
        wanted = self._collapse_text(self.FLIGHT_V2_SHEET).lower()
        for name in workbook.sheetnames:
            if self._collapse_text(name).lower() == wanted and self._has_id_headers(workbook[name]):
                return name
        for name in workbook.sheetnames:
            if self._has_id_headers(workbook[name]):
                return name
        return None

    @classmethod
    def _is_legacy_layout(cls, headers):
        lowered = {h.strip().lower() for h in headers}
        return not any(h.lower() in lowered for h in cls.V2_MARKER_HEADERS)

    FLIGHT_DETAIL_HEADERS = (
        'Was Daily Verification Check Complete?',
        'Monitoring Instrument Used',
        'Technician Name',
        'Wind Speed (Knots)',
        'Temperature (F)',
        'Weather Conditions',
    )
    UNCONTROLLED_HEADER = 'Are Any Uncontrolled Emissions From Control Devices Visible With The OGI camera?'
    NO_FLARE = 'N/A - No Control Device(s) On-Site'
    NO_TANKS = 'N/A - No Tanks On-Site'

    @staticmethod
    def _as_count(value):
        if value is None:
            return None
        if isinstance(value, (int, float)) and not isinstance(value, bool):
            return int(value)
        text = str(value).strip()
        if re.fullmatch(r"\d+(\.0+)?", text):
            return int(float(text))
        return None

    def _allowed(self, dropdowns, header, value):
        """value spelled as the dropdown has it, or value itself when the column has no list."""
        allowed = dropdowns.get(header)
        if not allowed:
            return value
        canonical, status = self._snap_dropdown(value, allowed, {})
        return canonical if status in ("match", "synonym") else None

    _FLARE_WORD = r"(?:flares?|candle\s*sticks?|pilots?)"
    _FLARE_NOT_LIT = re.compile(
        _FLARE_WORD + r"\s*(?:is\s*|are\s*)?(?:not|un)\s*-?\s*lit|\bunlit\b|" + _FLARE_WORD + r"\s*(?:is\s*|are\s*)?out\b", re.I)
    _FLARE_LIT = re.compile(_FLARE_WORD + r"\s*(?:is\s*|are\s*)?lit\b", re.I)

    def _flare_state_from_notes(self, ws, headers, rows):
        """'Yes' or 'No' when HSE Notes or Flyover Notes say the flare is lit or not."""
        cols = [self._lookup_header(headers, h) for h in ("HSE Notes", "Flyover Notes")]
        found = None
        for row in rows:
            for c in cols:
                if c is None:
                    continue
                text = ws.cell(row, c).value
                if not text:
                    continue
                text = str(text)
                if self._FLARE_NOT_LIT.search(text):
                    return "No"
                if self._FLARE_LIT.search(text):
                    found = "Yes"
        return found

    def _apply_report_defaults(self, ws, headers, dropdowns, site_groups, flight_details):
        """Fill the columns a finished report always has but the tablet does not record.

        Only empty cells on filled rows are written, and only when the column exists.
        """
        def col(name):
            return self._lookup_header(headers, name)

        def empty(row, c):
            v = ws.cell(row, c).value
            return v is None or str(v).strip() == ""

        filled = {}

        def put(row, c, header, value):
            if c is None or value is None or not empty(row, c):
                return
            value = self._allowed(dropdowns, header, value)
            if value is None:
                return
            if self._write_flight_v2_cell(ws, row, c, value) is not None:
                filled[header] = filled.get(header, 0) + 1

        flares_c = col("Number of Flares")
        tanks_c = col("Number of Tanks")
        lit_c = col("Flare Pilot Lit?")
        hatch_c = col("Any Tank Hatches Fully Open?")
        hse_c = col("HSE Observations")
        type_c = col("Detection Type")
        unc_c = col(self.UNCONTROLLED_HEADER)

        details = []
        for header in self.FLIGHT_DETAIL_HEADERS:
            raw = flight_details.get(header)
            if raw is None or str(raw).strip() == "":
                continue
            value = str(raw).strip()
            if header in ("Wind Speed (Knots)", "Temperature (F)"):
                try:
                    number = float(value)
                    value = int(number) if number.is_integer() else number
                except ValueError:
                    pass
            details.append((header, col(header), value))

        for parent, rows in site_groups.items():
            # One Lit/Unlit answer applies to every row at the site.
            site_lit = None
            if lit_c is not None:
                for row in rows:
                    v = ws.cell(row, lit_c).value
                    if v not in (None, "") and str(v).strip() != self.NO_FLARE:
                        site_lit = v
                        break
            if site_lit is None:
                site_lit = self._flare_state_from_notes(ws, headers, rows)
            site_emission = type_c is not None and any(
                self._is_emission(ws.cell(r, type_c).value) for r in rows)
            if site_lit == "No" and not site_emission:
                # Checklist #12/#13: "not lit" only when emissions are visible from the flare.
                for r in rows:
                    if lit_c is not None and str(ws.cell(r, lit_c).value or "").strip() == "No":
                        self._write_flight_v2_cell(ws, r, lit_c, None)
                self._qa_add("issues", ws, headers, rows[0], "12/13",
                             "Flare marked not lit, but the site has no emissions. Flare Pilot Lit? left blank: "
                             "check the video (no flame with no flow is normal for a candlestick flare).")
                site_lit = None
            site_flares = None
            if flares_c is not None:
                for row in rows:
                    n = self._as_count(ws.cell(row, flares_c).value)
                    if n is not None:
                        site_flares = n if site_flares is None else max(site_flares, n)
            for row in rows:
                if tanks_c is not None and empty(row, tanks_c):
                    put(row, tanks_c, "Number of Tanks", "0")
                if flares_c is not None and empty(row, flares_c):
                    if site_flares is not None:
                        guess = site_flares
                    elif site_lit is not None:
                        guess = 1  # the notes or tablet say there is a flare
                    else:
                        guess = 0
                    put(row, flares_c, "Number of Flares", str(guess))
                flares = self._as_count(ws.cell(row, flares_c).value) if flares_c else None
                if lit_c is not None:
                    if flares == 0:
                        put(row, lit_c, "Flare Pilot Lit?", self.NO_FLARE)
                    elif site_lit is not None:
                        put(row, lit_c, "Flare Pilot Lit?", site_lit)
                if hatch_c is not None:
                    tanks = self._as_count(ws.cell(row, tanks_c).value) if tanks_c else None
                    put(row, hatch_c, "Any Tank Hatches Fully Open?", self.NO_TANKS if tanks == 0 else "No")
                if hse_c is not None:
                    put(row, hse_c, "HSE Observations", "No")
                if unc_c is not None and type_c is not None:
                    dtype = ws.cell(row, type_c).value
                    if dtype not in (None, ""):
                        is_leak = str(dtype).strip().lower() == "leak"
                        put(row, unc_c, self.UNCONTROLLED_HEADER, "Yes" if is_leak else "No")
                for header, c, value in details:
                    put(row, c, header, value)
                self._checklist_fixes(ws, headers, dropdowns, row)

        if filled:
            self.log("Filled report defaults: " + ", ".join(f"{h} ({n})" for h, n in filled.items()))
        missing = [h for h in self.FLIGHT_DETAIL_HEADERS
                   if col(h) is not None and not any(h == d[0] for d in details)]
        if missing and site_groups:
            self.log("Flight details left blank (not entered on the page): " + ", ".join(missing), "WARNING")

    @staticmethod
    def _is_emission(value):
        text = re.sub(r"\s+", " ", str(value or "").strip().lower())
        return bool(text) and text not in ("no emission", "no emissions", "none", "n/a")

    def _row_label(self, ws, headers, row):
        def get(name):
            c = self._lookup_header(headers, name)
            return ws.cell(row, c).value if c else None
        return get("FID"), get("Facility_ID"), get("Site Name") or get("NAME"), get("Detection Time")

    def _qa_add(self, kind, ws, headers, row, check, text, row_number=None):
        fid, fac, site, clock = self._row_label(ws, headers, row)
        self._qa[kind].append({
            "row": row_number, "fid": fid, "facility_id": fac, "site": site,
            "time": clock, "check": check, "text": text,
        })

    def _notes_text(self, ws, headers, row):
        parts = []
        for name in ("HSE Notes", "Flyover Notes"):
            c = self._lookup_header(headers, name)
            if c and ws.cell(row, c).value:
                parts.append(str(ws.cell(row, c).value))
        return " / ".join(parts)

    def _checklist_fixes(self, ws, headers, dropdowns, row):
        """Checklist rules with a clear answer, applied to one filled row."""
        def col(name):
            return self._lookup_header(headers, name)

        def val(name):
            c = col(name)
            return ws.cell(row, c).value if c else None

        def set_val(name, value):
            c = col(name)
            if c is None:
                return False
            value = self._allowed(dropdowns, name, value)
            if value is None:
                return False
            return self._write_flight_v2_cell(ws, row, c, value) is not None

        emission = self._is_emission(val("Detection Type"))
        notes = self._notes_text(ws, headers, row)

        # #24: emissions from an unlit flare → Component Other, Flare Pilot Lit? No.
        if row in self._unlit_rows and emission:
            changed = []
            if not val("Component") and set_val("Component", "Other"):
                changed.append("Component = Other")
            if not val("Equipment") and set_val("Equipment", "Flare/Combustor"):
                changed.append("Equipment = Flare/Combustor")
            if changed:
                self._qa_add("fixes", ws, headers, row, "24", "Unlit flare with emissions: " + ", ".join(changed) + ".")

        # #23: threaded piping → Component Connector.
        if emission and re.search(r"thread", notes, re.I):
            comp = str(val("Component") or "").strip()
            if comp in ("", "Other"):
                changed = []
                if set_val("Component", "Connector"):
                    changed.append("Component = Connector")
                if not val("Equipment") and set_val("Equipment", "Piping"):
                    changed.append("Equipment = Piping")
                if changed:
                    self._qa_add("fixes", ws, headers, row, "23",
                                 "Notes mention threaded piping: " + ", ".join(changed) + ".")

    # Words that say a note describes more than one leak.
    _MANY = re.compile(r"\b(multiple|several|many)\b|\b(\d+)\s*(?:lg\s*|sm\s*|small\s*|large\s*)?(?:lks|leaks|vents|hatches)\b", re.I)
    _STOP = {"battery", "batteries", "the", "and", "of", "a", "facility", "site", "tank", "tanks", "mp4", "mov",
             "jpg", "jpeg", "png", "pic", "pics", "leak", "leaks", "vent", "venting", "hatch", "prv", "video"}

    def _tokens(self, text):
        return {t for t in re.findall(r"[a-z]+|[0-9]+", str(text or "").lower())
                if t not in self._STOP and (len(t) > 2 or t.isdigit())}

    def run_qa(self, ws, headers, dropdowns):
        """Checklist items the data can show, as issues for the QA report."""
        def col(name):
            return self._lookup_header(headers, name)

        c_type, c_time, c_end, c_date = col("Detection Type"), col("Detection Time"), col("End Time of Survey"), col("Detection Date")
        c_equip, c_comp, c_lit = col("Equipment"), col("Component"), col("Flare Pilot Lit?")
        c_flares, c_img, c_vid = col("Number of Flares"), col("Image URL"), col("Video URL")
        c_fac, c_site, c_fid = col("Facility_ID"), col("Site Name"), col("FID")
        if c_type is None or c_fid is None:
            return

        filled = []
        for r in range(2, ws.max_row + 1):
            if self._cell_is_formula(ws.cell(r, c_fid)):
                continue
            if ws.cell(r, c_type).value not in (None, "") or (c_date and ws.cell(r, c_date).value not in (None, "")):
                filled.append(r)

        def v(r, c):
            return ws.cell(r, c).value if c else None

        def issue(r, check, text):
            self._qa_add("issues", ws, headers, r, check, text, row_number=r)

        by_site = {}
        for r in filled:
            by_site.setdefault(str(v(r, c_fid)), []).append(r)

        img_sites = {}
        for r in filled:
            dtype = str(v(r, c_type) or "").strip()
            emission = self._is_emission(dtype)
            notes = self._notes_text(ws, headers, r)
            low = notes.lower()

            # #7 Facility ID
            if c_fac and v(r, c_fac) in (None, ""):
                issue(r, "7", "Facility_ID is blank.")
            # #5 / #6 / #20 dropdown wording
            for name, allowed in dropdowns.items():
                c = col(name)
                value = v(r, c)
                if c and value not in (None, "") and allowed:
                    _, status = self._snap_dropdown(value, allowed, {})
                    if status != "match" or str(value).strip() not in allowed:
                        issue(r, "5/20", f"{name} '{value}' is not written exactly as the dropdown option.")
            # #3 / #4 / #10 say exactly what is leaking
            if emission:
                if c_equip and v(r, c_equip) in (None, ""):
                    issue(r, "3/10", f"{dtype} with no Equipment. Name the equipment (tank vs heater treater, flare vs T-bar).")
                if c_comp and v(r, c_comp) in (None, ""):
                    issue(r, "3/4", f"{dtype} with no Component.")
            if re.fullmatch(r"\s*(emissions?( observed)?|leak(s)?|vent(s|ing)?)\s*", low or "x"):
                issue(r, "4", f"Notes are too vague: '{notes}'.")
            # #1 / #2 one row per leak
            m = self._MANY.search(notes)
            if m:
                site_rows = [x for x in by_site.get(str(v(r, c_fid)), []) if self._is_emission(v(x, c_type))]
                wanted = int(m.group(2)) if m.group(2) else 2
                if len(site_rows) < wanted:
                    issue(r, "1/2", f"Notes say '{m.group(0)}' but the site has {len(site_rows)} leak/vent row(s). "
                                    "Give each leak its own row.")
            # #9 permitted venting is not a leak
            if "permit" in low and dtype.lower() == "leak":
                issue(r, "9", "Notes mention permitted venting but Detection Type is Leak. Use Vent if it is allowed to vent.")
            # #11 T-bar vs flare
            if re.search(r"t[\s-]?bar", low):
                if str(v(r, c_equip) or "") == "Flare/Combustor" or str(v(r, c_lit) or "").strip() == "No":
                    issue(r, "11", "Notes mention a T-bar but the row is coded as a flare / unlit flare. Do not mark a T-bar as an unlit flare.")
            # #12 / #13 / #14 flares
            lit = str(v(r, c_lit) or "").strip()
            if lit == "No" and re.search(r"candle", low):
                issue(r, "12", "Candlestick flare marked not lit. No flame with no flow is normal.")
            if lit == "No" and re.search(r"\b(down|shut[\s-]?in|offline)\b", low):
                issue(r, "14", "Notes say the site is down but the flare is marked not lit. Use N/A.")
            flares = self._as_count(v(r, c_flares))
            if flares == 0 and lit not in ("", self.NO_FLARE):
                issue(r, "14", f"Number of Flares is 0 but Flare Pilot Lit? is '{lit}'. Use N/A.")
            if flares and flares > 0 and lit == "":
                issue(r, "13/14", "Site has a flare but Flare Pilot Lit? is blank. Check the video.")
            # #24 unlit flare coding
            if lit == "No" and emission and str(v(r, c_equip) or "") == "Flare/Combustor" and str(v(r, c_comp) or "") != "Other":
                issue(r, "24", "Emissions from an unlit flare: Component should be Other.")
            # #23 threaded piping
            if emission and re.search(r"thread", low) and str(v(r, c_comp) or "") != "Connector":
                issue(r, "23", "Notes mention threaded piping: Component should be Connector.")
            # #15 / #16 / #18 video and photo
            vid_text = v(r, c_vid)
            if emission and c_vid and vid_text in (None, ""):
                issue(r, "15", f"{dtype} with no video. Check the video shows it, or remove the row.")
            if emission and c_img and v(r, c_img) in (None, ""):
                issue(r, "16", f"{dtype} with no photo attached.")
            site_name = v(r, c_site)
            for c, what in ((c_vid, "Video"), (c_img, "Photo")):
                text = v(r, c)
                if text and site_name:
                    shown = str(text).rsplit("/", 1)[-1]
                    if not (self._tokens(shown) & self._tokens(site_name)):
                        issue(r, "16/19", f"{what} '{shown}' does not look like it belongs to '{site_name}'.")
            cell = ws.cell(r, c_img) if c_img else None
            if cell is not None and cell.hyperlink and cell.hyperlink.target:
                img_sites.setdefault(cell.hyperlink.target, set()).add(str(v(r, c_fid)))
            for c, what in ((c_img, "Image"), (c_vid, "Video")):
                cell = ws.cell(r, c) if c else None
                if cell is not None and cell.value and not (cell.hyperlink and cell.hyperlink.target):
                    issue(r, "26", f"{what} URL has text but no link.")
                elif cell is not None and cell.hyperlink and not str(cell.hyperlink.target).startswith(self.SHAREPOINT_SITES):
                    issue(r, "26", f"{what} link does not start with {self.SHAREPOINT_SITES}.")
            # #22 survey times
            start, end = v(r, c_time), v(r, c_end)
            if c_time and start in (None, ""):
                issue(r, "22", "Detection Time is blank.")
            elif c_end:
                expected = self._flight_v2_end_time(start)
                if end in (None, ""):
                    issue(r, "22", "End Time of Survey is blank.")
                elif expected and str(end).strip() != expected:
                    issue(r, "22", f"End Time of Survey '{end}' is not detection time + 2 minutes ({expected}).")
        for target, sites in img_sites.items():
            if len(sites) > 1:
                for r in filled:
                    cell = ws.cell(r, c_img)
                    if cell.hyperlink and cell.hyperlink.target == target:
                        issue(r, "19", "The same photo link is used on more than one site.")

    # Columns a double-pin site copies from the site it shares a pin with.
    _PIN_SKIP = ("FID", "Facility_ID", "Site Name", "Inspection Type", "Area", "Site Latitude",
                 "Site Longitude", "Facility Type", "Image URL", "Video URL", "Flyover Notes")

    def _fill_double_pins(self, ws, headers, max_metres=100.0):
        """A site with no tablet data next to a flown site (two sites on one pad) gets its data.

        Like the November 2026 report: the copied row's Flyover Notes say
        "Same pin <site>", and the flown site's say "(Double pin)".
        """
        import math

        def col(name):
            return self._lookup_header(headers, name)

        c_type, c_date, c_lat, c_lon = col("Detection Type"), col("Detection Date"), col("Site Latitude"), col("Site Longitude")
        c_name, c_notes, c_fid = col("Site Name"), col("Flyover Notes"), col("FID")
        if None in (c_type, c_lat, c_lon, c_name):
            return

        def num(v):
            try:
                return float(v)
            except (TypeError, ValueError):
                return None

        def visited(r):
            return ws.cell(r, c_type).value not in (None, "") or (c_date and ws.cell(r, c_date).value not in (None, ""))

        rows = [r for r in range(2, ws.max_row + 1) if ws.cell(r, c_name).value not in (None, "")]
        flown = [r for r in rows if visited(r)]
        seen_sites = set()
        for r in rows:
            name = ws.cell(r, c_name).value
            if name in seen_sites:
                continue
            seen_sites.add(name)
            if any(visited(x) for x in rows if ws.cell(x, c_name).value == name):
                continue
            lat, lon = num(ws.cell(r, c_lat).value), num(ws.cell(r, c_lon).value)
            if lat is None or lon is None:
                continue
            best, best_d = None, None
            for f in flown:
                flat, flon = num(ws.cell(f, c_lat).value), num(ws.cell(f, c_lon).value)
                if flat is None or flon is None:
                    continue
                d = math.hypot((flat - lat) * 111320.0, (flon - lon) * 111320.0 * math.cos(math.radians(lat)))
                if best_d is None or d < best_d:
                    best, best_d = f, d
            if best is None or best_d > max_metres:
                continue
            other = ws.cell(best, c_name).value
            for header, c in headers.items():
                if header in self._PIN_SKIP:
                    continue
                self._write_flight_v2_cell(ws, r, c, ws.cell(best, c).value)
            if c_notes:
                ws.cell(r, c_notes).value = f"Same pin {other}"
                existing = ws.cell(best, c_notes).value
                if not existing:
                    ws.cell(best, c_notes).value = "(Double pin)"
                elif "double pin" not in str(existing).lower():
                    ws.cell(best, c_notes).value = f"{existing} (Double pin)"
            self._qa_add("fixes", ws, headers, r, "double pin",
                         f"No tablet data; {round(best_d)} m from {other}, so its data was copied (double pin).")
            flown.append(r)

    def _drop_column(self, ws, header):
        """Remove one column and keep links, dropdowns, widths and the filter in step."""
        from openpyxl.utils import get_column_letter, column_index_from_string
        col = self._lookup_header(self._header_map(ws), header)
        if col is None:
            return
        links = {}
        for row in ws.iter_rows():
            for cell in row:
                if cell.hyperlink and cell.hyperlink.target and cell.column != col:
                    links[(cell.row, cell.column)] = cell.hyperlink.target
                    cell.hyperlink = None
        widths = {}
        for c in range(1, ws.max_column + 1):
            dim = ws.column_dimensions.get(get_column_letter(c))
            if dim is not None and dim.width:
                widths[c] = dim.width
        rules = []
        for dv in ws.data_validations.dataValidation:
            ranges = []
            for rng in str(dv.sqref).split():
                m = re.match(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$", rng)
                if not m:
                    continue
                c1 = column_index_from_string(m.group(1))
                c2 = column_index_from_string(m.group(3) or m.group(1))
                if c1 <= col <= c2 and c1 == c2:
                    continue
                shift = lambda c: c - 1 if c > col else c
                a = f"{get_column_letter(shift(c1))}{m.group(2)}"
                b = f"{get_column_letter(shift(c2))}{m.group(4) or m.group(2)}"
                ranges.append(a if a == b else f"{a}:{b}")
            if ranges:
                rules.append((dv, " ".join(ranges)))
        ws.data_validations.dataValidation = []
        ws.delete_cols(col)
        for dv, sqref in rules:
            new = DataValidation(type=dv.type, formula1=dv.formula1, formula2=dv.formula2,
                                 allow_blank=dv.allow_blank, showErrorMessage=dv.showErrorMessage)
            new.sqref = MultiCellRange(sqref)
            ws.add_data_validation(new)
        for (r, c), target in links.items():
            cell = ws.cell(r, c - 1 if c > col else c)
            font = copy.copy(cell.font)
            cell.hyperlink = Hyperlink(ref=cell.coordinate, target=target)
            cell.font = font
        for letter in list(ws.column_dimensions.keys()):
            del ws.column_dimensions[letter]
        for c, w in widths.items():
            if c == col:
                continue
            ws.column_dimensions[get_column_letter(c - 1 if c > col else c)].width = w
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

    def _group_extra_rows(self, ws, keyed_rows, site_groups):
        """Move each extra leak row directly under its site's row."""
        if not keyed_rows:
            return
        first = min(keyed_rows)
        last = ws.max_row
        max_col = ws.max_column
        for r in range(first, last + 1):
            for c in range(1, max_col + 1):
                if self._cell_is_formula(ws.cell(r, c)):
                    self.log("Extra leak rows stay at the bottom: the sheet has formulas in its data rows.")
                    return
        children = {}
        all_children = set()
        for parent, rows in site_groups.items():
            extra = [r for r in rows if r != parent]
            children[parent] = extra
            all_children.update(extra)
        order = []
        for r in range(first, last + 1):
            if r in all_children:
                continue
            order.append(r)
            order.extend(children.get(r, []))
        if order == list(range(first, last + 1)):
            return
        snapshot = {}
        for r in order:
            cells = []
            for c in range(1, max_col + 1):
                cell = ws.cell(r, c)
                cells.append((cell.value, cell._style, cell.hyperlink.target if cell.hyperlink else None))
            snapshot[r] = cells
        for new_r, old_r in enumerate(order, start=first):
            for c, (value, style, link) in enumerate(snapshot[old_r], start=1):
                cell = ws.cell(new_r, c)
                cell.hyperlink = None
                cell.value = value
                cell._style = copy.copy(style)
                if link:
                    cell.hyperlink = Hyperlink(ref=cell.coordinate, target=link)
        self.log("Extra leak rows placed directly under their site.")

    def _legacy_target(self, tmpl_headers, res_header):
        key = res_header.strip().lower()
        if key in self.LEGACY_SKIP:
            return None, None
        name = self.LEGACY_ALIASES.get(key, res_header)
        col = self._lookup_header(tmpl_headers, name)
        if col is None:
            return None, None
        for header, idx in tmpl_headers.items():
            if idx == col:
                name = header
        if name in self.FLIGHT_V2_IDENTITY_COLUMNS or name.lower() in self.LEGACY_SKIP:
            return None, None
        return col, name

    def _fill_legacy_row(self, ws, tmpl_headers, row_idx, record, source_label, state):
        """Fill one row of an older template by matching column names."""
        for res_header, value in record["all_values"].items():
            col, name = self._legacy_target(tmpl_headers, res_header)
            if col is None:
                continue
            if name.lower() in ("date", "verified date"):
                parsed = self._parse_result_date(value)
                if parsed is not None:
                    value = parsed
            if name.lower() == "emission classification" and isinstance(value, str):
                value = {"leak": "Leak", "vent": "Vent", "no emission": "No Emission",
                         "maintenance": "Maintenance"}.get(self._collapse_text(value).lower(), value)
            if name.lower() in ("# of tanks", "# of flares") and isinstance(value, str):
                if re.fullmatch(r"\s*\d+\s*", value):
                    value = int(value)
            written = self._write_flight_v2_cell(ws, row_idx, col, value)
            if written is None:
                continue
            state["columns"].add(name)
            if isinstance(value, date) and not isinstance(value, datetime):
                written.number_format = "mm/dd/yyyy"
            target_url = record["all_links"].get(res_header)
            if target_url and res_header.strip().upper() in ("PICTURE", "VIDEO"):
                target_url, problem = self.normalize_media_url(target_url)
                if problem:
                    self.log(f"{source_label}: {res_header} link {problem}", "WARNING")
            if target_url:
                written.hyperlink = Hyperlink(ref=written.coordinate, target=target_url)
                written.font = openpyxl.styles.Font(color="0563C1", underline="single")
            if name.lower() == "time":
                end_col = self._lookup_header(tmpl_headers, "End Time of Survey")
                if end_col is not None:
                    end_value = self._flight_v2_end_time(value)
                    if end_value is None:
                        self.log(
                            f"{source_label} Site # '{record['site_key']}': "
                            f"could not add 2 minutes to detection time '{value}'. "
                            "End Time of Survey left blank.",
                            "WARNING",
                        )
                    else:
                        self._write_flight_v2_cell(ws, row_idx, end_col, end_value)

    def _drop_unused_columns(self, ws):
        """Basic report: remove columns that are empty on every row, and Facility_ID when it only repeats FID."""
        headers = self._header_map(ws)
        last = ws.max_row
        drop = []
        for name, col in headers.items():
            values = [ws.cell(r, col).value for r in range(2, last + 1)]
            if all(v in (None, "") for v in values):
                drop.append(name)
        fid, fac = headers.get("FID"), headers.get("Facility_ID")
        if fid and fac and "Facility_ID" not in drop and all(
                self._norm_merge_key(ws.cell(r, fid).value) == self._norm_merge_key(ws.cell(r, fac).value)
                for r in range(2, last + 1)):
            drop.append("Facility_ID")
        for name in drop:
            self._drop_column(ws, name)
        if drop:
            self.log("Removed empty or repeated columns: " + ", ".join(drop))
        from openpyxl.utils import get_column_letter
        for c in range(1, ws.max_column + 1):
            longest = max(len(str(ws.cell(r, c).value)) for r in range(1, ws.max_row + 1)
                          if ws.cell(r, c).value not in (None, ""))
            ws.column_dimensions[get_column_letter(c)].width = max(10, min(55, longest + 3))

    def _basic_counts(self, ws, headers, site_groups):
        """Basic report: blank # of Tanks / # of Flares on filled rows become 0."""
        cols = [self._lookup_header(headers, h) for h in ("# of Tanks", "# of Flares")]
        changed = 0
        for rows in site_groups.values():
            for row in rows:
                for c in cols:
                    if c and ws.cell(row, c).value in (None, ""):
                        if self._write_flight_v2_cell(ws, row, c, 0) is not None:
                            changed += 1
        if changed:
            self.log(f"Blank # of Tanks / # of Flares set to 0: {changed}")

    @staticmethod
    def _has_id_headers(worksheet):
        if not hasattr(worksheet, "max_column"):
            return False  # chart sheets
        headers = FlightReportV2._header_map(worksheet)
        has_fac = any(is_site_list_header(h) for h in headers)
        has_site = "FID" in headers or any(_norm(h) in ("facility name", "name", "site name") for h in headers)
        return has_fac and has_site

    # ── Main merge ────────────────────────────────────────────────────
    def populate(self, template_name, template_bytes, result_files, flight_details=None, report_type="advanced"):
        """Fill the Flight Report V2 template from every results file in a folder.

        Returns (workbook, x14_ext, matched). Call save() afterwards with the
        output name the user chose; that mirrors the desktop app, which asked
        for the save location after the merge finished.

        Raises MergeError for problems the desktop app showed in an error box.
        """
        self.log("Starting Flight Report V2 merge...")
        self._template_bytes = template_bytes
        self._links_fixed = 0
        self._unlit_rows = set()
        self._qa = {"fixes": [], "issues": []}

        if not template_name or template_bytes is None:
            self.log("Error: The Flight Report template must be selected.", "ERROR")
            raise MergeError("Please select the Flight Report template.")
        if result_files is None:
            result_files = []
        if not template_name.lower().endswith((".xlsx", ".xlsm")):
            self.log("Error: Template file is not an Excel file.", "ERROR")
            raise MergeError("The Flight Report template must be an Excel file.")

        # Look at the template first: a site list is turned into the V2 layout.
        try:
            preloaded = openpyxl.load_workbook(io.BytesIO(template_bytes))
            pre_sheet = self._find_data_sheet(preloaded)
            legacy = pre_sheet is not None and self._is_legacy_layout(
                self._header_map(preloaded[pre_sheet])
            )
        except Exception:
            preloaded, legacy = None, False

        # An Ovintiv site list (NAME, FIELD, LATITUDE, ... or Date, Time,
        # Equipment_Type, ...) is turned into the V2 report layout first, so
        # every report comes out like the final report.
        basic = str(report_type or "").lower() == "basic"
        if basic and not legacy:
            self.log("Basic report needs a site template with the tablet column names "
                     "(FID, NAME, Date, Time, Emission Classification ...). This template is already "
                     "in the V2 layout, so the Advanced report is made instead.", "WARNING")
            basic = False
        if basic:
            self.log("Basic report: the template's own columns are filled from the tablet by matching "
                     "column names. Values are copied as written.")
        converted = legacy and not basic
        self._converted = converted
        if legacy and not basic:
            site_ws = preloaded[pre_sheet]
            built, site_count, missing = build_v2_template(site_ws)
            buffer = io.BytesIO()
            built.save(buffer)
            template_bytes = buffer.getvalue()
            self._template_bytes = template_bytes
            preloaded = openpyxl.load_workbook(io.BytesIO(template_bytes))
            legacy = False
            self.log(
                f"'{template_name}' is a site list, not a V2 template. Built the V2 report layout "
                f"from its {site_count} sites (Data Collection and Validation sheets, dropdowns). "
                "Facility Type is Battery where the list does not give one."
            )
            if missing:
                self.log("Not in the site list: " + ", ".join(missing), "WARNING")

        self.log("Date filter is not used. Every date in the results folder is included.")

        try:
            self.status("Loading Flight Report template...")

            tmpl_wb = preloaded or openpyxl.load_workbook(io.BytesIO(template_bytes))
            sheet_name = self._find_data_sheet(tmpl_wb)
            self._data_sheet = sheet_name

            if sheet_name is not None:
                x14_ext = self._extract_x14_validation_ext(template_bytes, sheet_name)
            else:
                x14_ext = None
            if x14_ext:
                self.log("Captured Flyover Notes dropdown from the template.")
            elif not converted and not basic:
                self.log("Flyover Notes extension dropdown was not found in the template.", "WARNING")

            self.log(f"Loading template: {template_name}")
            if sheet_name is None:
                self.log(
                    "Error: no sheet in the template has FID and Facility_ID in its header row. "
                    f"Sheets: {', '.join(tmpl_wb.sheetnames)}",
                    "ERROR",
                )
                raise MergeError(
                    "No sheet in the template has FID and Facility_ID columns in row 1."
                )
            if sheet_name != self.FLIGHT_V2_SHEET:
                self.log(f"Using sheet '{sheet_name}' for the flight report data.")
            tmpl_ws = tmpl_wb[sheet_name]
            tmpl_headers = self._header_map(tmpl_ws)
            self.log(f"Template headers: {list(tmpl_headers.keys())}")

            fac_col = tmpl_headers.get("Facility_ID")
            fid_col = tmpl_headers.get("FID")
            if fac_col is None or fid_col is None:
                self.log("Error: FID or Facility_ID column missing from template.", "ERROR")
                raise MergeError("The template must have FID and Facility_ID columns.")

            dropdowns = {} if basic else self._load_flight_v2_dropdowns(tmpl_wb)
            legacy_state = {"columns": set()}

            fac_rows = {}
            fid_rows = {}
            fac_identity = {}
            fid_identity = {}
            keyed_rows = []
            # Row 2 is a formula row on the original template, but a filled
            # copy may start site data on row 2. Index every row that has an
            # id, and skip rows that only hold flag formulas.
            for row_idx in range(2, tmpl_ws.max_row + 1):
                fac_cell = tmpl_ws.cell(row_idx, fac_col)
                fid_cell = tmpl_ws.cell(row_idx, fid_col)
                if self._cell_is_formula(fac_cell) or self._cell_is_formula(fid_cell):
                    continue
                fac_key = self._norm_merge_key(fac_cell.value)
                fid_key = self._norm_merge_key(fid_cell.value)
                if not fac_key and not fid_key:
                    continue
                keyed_rows.append(row_idx)
                snapshot = self._identity_snapshot(tmpl_ws, tmpl_headers, row_idx)
                if fac_key:
                    fac_rows.setdefault(fac_key, []).append(row_idx)
                    fac_identity.setdefault(fac_key, snapshot)
                if fid_key:
                    fid_rows.setdefault(fid_key, []).append(row_idx)
                    fid_identity.setdefault(fid_key, snapshot)
            self.log(f"Template Facility_ID entries: {len(fac_rows)}")
            self.log(f"Template FID entries: {len(fid_rows)}")

            fac_first = {k: v[0] for k, v in fac_rows.items()}
            fid_first = {k: v[0] for k, v in fid_rows.items()}
            # Template site row → the rows filled for that site, in order.
            site_groups = {}

            records = self._load_flight_v2_folder(result_files)

            self.status("Populating Flight Report...")

            used_rows = set()
            next_row = (max(keyed_rows) if keyed_rows else 1) + 1
            if next_row < 2:
                next_row = 2

            def row_has_formula(row_idx):
                for col_idx in range(1, tmpl_ws.max_column + 1):
                    if self._cell_is_formula(tmpl_ws.cell(row_idx, col_idx)):
                        return True
                return False

            matched = 0
            appended = 0
            skipped_no_match = 0
            dropdown_rewritten = 0
            dropdown_blanked = 0
            rerouted = 0
            matched_by_facility = 0
            matched_by_fid = 0

            def take_existing(site_key):
                if site_key in fac_identity:
                    row_map = fac_rows
                    identity = fac_identity
                    key_name = "Facility_ID"
                elif site_key in fid_identity:
                    row_map = fid_rows
                    identity = fid_identity
                    key_name = "FID"
                else:
                    return None, None, None
                bucket = row_map.get(site_key, [])
                while bucket:
                    row_idx = bucket.pop(0)
                    if row_idx not in used_rows:
                        used_rows.add(row_idx)
                        return row_idx, identity.get(site_key), key_name
                return None, identity.get(site_key), key_name

            for record in records:
                site_key = record["site_key"]
                source_label = f"{record['source']} row {record['source_row']}"
                tmpl_row, snapshot, key_name = take_existing(site_key)
                if key_name == "Facility_ID":
                    matched_by_facility += 1
                elif key_name == "FID":
                    matched_by_fid += 1
                if tmpl_row is None:
                    if snapshot is None:
                        skipped_no_match += 1
                        self.log(
                            f"{source_label}: No template match for Site # '{site_key}'.",
                            "WARNING",
                        )
                        continue
                    identity_values, identity_formats = snapshot
                    while row_has_formula(next_row):
                        next_row += 1
                    # The new row looks like its site's row (borders, fills, fonts).
                    style_from = (fac_first if key_name == "Facility_ID" else fid_first).get(site_key)
                    if style_from:
                        for c in range(1, tmpl_ws.max_column + 1):
                            src = tmpl_ws.cell(style_from, c)
                            if src.has_style:
                                tmpl_ws.cell(next_row, c)._style = copy.copy(src._style)
                    tmpl_row = self._append_flight_v2_row(
                        tmpl_ws, tmpl_headers, identity_values, identity_formats, next_row
                    )
                    used_rows.add(tmpl_row)
                    next_row += 1
                    appended += 1

                parent = (fac_first if key_name == "Facility_ID" else fid_first).get(site_key, tmpl_row)
                group = site_groups.setdefault(parent, [])
                if tmpl_row not in group:
                    group.append(tmpl_row)

                if basic:
                    self._fill_legacy_row(tmpl_ws, tmpl_headers, tmpl_row, record, source_label, legacy_state)
                    matched += 1
                    if matched <= 5:
                        self.log(f"  Populated template row {tmpl_row} from Site # '{site_key}' using {key_name}")
                    continue

                for res_name, tmpl_name in self.FLIGHT_V2_COLUMN_MAP.items():
                    if tmpl_name == "Component":
                        continue
                    tmpl_col = tmpl_headers.get(tmpl_name)
                    if tmpl_col is None:
                        continue
                    value = record["values"].get(res_name)
                    if value is None or str(value).strip() == "":
                        continue

                    if tmpl_name in self.FLIGHT_V2_DROPDOWN_NAMES:
                        canonical, status = self._snap_dropdown(
                            value,
                            dropdowns.get(tmpl_name, []),
                            self.FLIGHT_V2_SYNONYMS.get(tmpl_name, {}),
                        )
                        if status == "empty":
                            continue
                        if status in ("blank", "unmatched"):
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_col, None)
                            dropdown_blanked += 1
                            if status == "unmatched":
                                self.log(
                                    f"{source_label} Site # '{site_key}': "
                                    f"'{self._collapse_text(value)}' is not in the {tmpl_name} "
                                    "dropdown. Left blank.",
                                    "WARNING",
                                )
                            continue
                        value = canonical
                        dropdown_rewritten += 1

                    written = self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_col, value)
                    if written is None:
                        continue
                    if res_name in ("PICTURE", "VIDEO"):
                        target_url = self._media_link(record, res_name, source_label)
                        if target_url:
                            written.hyperlink = Hyperlink(
                                ref=written.coordinate, target=target_url
                            )
                            written.font = openpyxl.styles.Font(color="0563C1", underline="single")

                    if res_name == "Time":
                        end_col = tmpl_headers.get("End Time of Survey")
                        end_value = self._flight_v2_end_time(value)
                        if end_col is None:
                            self.log("Template column 'End Time of Survey' was not found.", "WARNING")
                        elif end_value is None:
                            self.log(
                                f"{source_label} Site # '{site_key}': "
                                f"could not add 2 minutes to detection time '{value}'. "
                                "End Time of Survey left blank.",
                                "WARNING",
                            )
                        else:
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, end_col, end_value)

                tmpl_component_col = tmpl_headers.get("Component")
                raw_component = record["values"].get("Component_Type")
                if tmpl_component_col is not None and raw_component not in (None, ""):
                    component_text = self._collapse_text(raw_component)
                    reroute = self.FLIGHT_V2_COMPONENT_REROUTE.get(component_text.lower())
                    if reroute:
                        target_header, target_value = reroute
                        self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_component_col, None)
                        target_col = tmpl_headers.get(target_header)
                        canonical, status = self._snap_dropdown(
                            target_value,
                            dropdowns.get(target_header, []),
                            {},
                        )
                        if target_col is not None and status in ("match", "synonym"):
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, target_col, canonical)
                            rerouted += 1
                            if target_header == "Flare Pilot Lit?" and target_value == "No":
                                self._unlit_rows.add(tmpl_row)
                        else:
                            self.log(
                                f"{source_label} Site # '{site_key}': "
                                f"could not write '{target_value}' into {target_header}.",
                                "WARNING",
                            )
                    else:
                        canonical, status = self._snap_dropdown(
                            raw_component,
                            dropdowns.get("Component", []),
                            self.FLIGHT_V2_SYNONYMS.get("Component", {}),
                        )
                        if status in ("blank", "unmatched"):
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_component_col, None)
                            dropdown_blanked += 1
                            if status == "unmatched":
                                self.log(
                                    f"{source_label} Site # '{site_key}': "
                                    f"'{component_text}' is not in the Component dropdown. Left blank.",
                                    "WARNING",
                                )
                        elif status in ("match", "synonym"):
                            self._write_flight_v2_cell(tmpl_ws, tmpl_row, tmpl_component_col, canonical)
                            dropdown_rewritten += 1

                matched += 1
                if matched <= 5:
                    self.log(
                        f"  Populated template row {tmpl_row} from Site # '{site_key}' "
                        f"using {key_name}"
                    )

            if basic:
                self._basic_counts(tmpl_ws, tmpl_headers, site_groups)
                self.log("Columns filled by name: " + (", ".join(sorted(legacy_state["columns"])) or "none"))
                self._drop_unused_columns(tmpl_ws)
            else:
                self._apply_report_defaults(
                    tmpl_ws, tmpl_headers, dropdowns, site_groups, flight_details or {}
                )
                self._fill_double_pins(tmpl_ws, tmpl_headers)
                self.run_qa(tmpl_ws, tmpl_headers, dropdowns)
            fixes, issues = self._qa["fixes"], self._qa["issues"]
            self.log(f"QA checklist: {len(fixes)} fix(es) made, {len(issues)} item(s) to check.")
            for item in fixes:
                self.log(f"  Fixed (checklist #{item['check']}) {item['site']}: {item['text']}")
            for item in issues:
                where = f"row {item['row']} " if item['row'] else ""
                self.log(f"  Check (checklist #{item['check']}) {where}{item['site']}: {item['text']}", "WARNING")

            if converted:
                self._drop_column(tmpl_ws, "FID")
            if getattr(self, "_links_fixed", 0):
                self.log(f"Picture/video links changed to start with {self.SHAREPOINT_SITES}: {self._links_fixed}")
            self.log("Populate statistics:")
            self.log(f"  Matched detections:              {matched}")
            self.log(f"  Extra leak rows appended:        {appended}")
            self.log(f"  Matched on Facility_ID:          {matched_by_facility}")
            self.log(f"  Matched on FID:                  {matched_by_fid}")
            self.log(f"  Skipped (no template match):     {skipped_no_match}")
            self.log(f"  Dropdown values rewritten:       {dropdown_rewritten}")
            self.log(f"  Dropdown values left blank:      {dropdown_blanked}")
            self.log(f"  Component values moved:          {rerouted}")
            return tmpl_wb, x14_ext, matched

        except MergeError:
            raise
        except Exception as e:
            error_msg = f"An error occurred during Flight Report V2 merge: {str(e)}"
            self.status("Error during Flight Report V2 merge.")
            self.log(f"Error: {error_msg}\n{traceback.format_exc()}", "ERROR")
            raise MergeError(error_msg) from None

    def save(self, tmpl_wb, x14_ext, matched, output_name):
        """Save the filled workbook and return its bytes."""
        try:
            self.log(f"Saving to {output_name}...")
            # The template sheet is password-protected. Turn protection off on
            # this saved copy only; the selected template file is not overwritten.
            for worksheet in tmpl_wb.worksheets:
                worksheet.protection.sheet = False
            buffer = io.BytesIO()
            tmpl_wb.save(buffer)
            data = buffer.getvalue()
            if x14_ext:
                sheet_name = getattr(self, "_data_sheet", None) or self.FLIGHT_V2_SHEET
                restored, data = self._restore_x14_validation_ext(data, sheet_name, x14_ext)
                still_there = self._extract_x14_validation_ext(data, sheet_name)
                if restored:
                    self.log("Restored the Flyover Notes dropdown.")
                elif still_there:
                    self.log("Flyover Notes dropdown was already present after save.")
                else:
                    self.log("Could not restore the Flyover Notes dropdown.", "WARNING")

            if getattr(self, "_template_bytes", None):
                data = self._restore_external_links(self._template_bytes, data)

            success_msg = (
                f"Flight Report V2 populated successfully! "
                f"{matched} rows filled. Saved to {output_name}"
            )
            self.status(success_msg)
            self.log(success_msg)
            return data
        except Exception as e:
            error_msg = f"An error occurred during Flight Report V2 merge: {str(e)}"
            self.status("Error during Flight Report V2 merge.")
            self.log(f"Error: {error_msg}\n{traceback.format_exc()}", "ERROR")
            raise MergeError(error_msg) from None


def main(argv=None):
    """Command-line use: python flight_report.py TEMPLATE RESULTS_FOLDER OUTPUT."""
    import os
    import sys

    args = list(sys.argv[1:] if argv is None else argv)
    if len(args) != 3:
        print("Usage: python flight_report.py TEMPLATE.xlsx RESULTS_FOLDER OUTPUT.xlsx")
        return 2
    template, folder, output = args
    files = []
    for name in os.listdir(folder):
        path = os.path.join(folder, name)
        if os.path.isfile(path):
            with open(path, "rb") as handle:
                files.append((name, handle.read()))
    with open(template, "rb") as handle:
        template_bytes = handle.read()
    app = FlightReportV2()
    try:
        wb, ext, matched = app.populate(os.path.basename(template), template_bytes, files)
        data = app.save(wb, ext, matched, os.path.basename(output))
    except MergeError as exc:
        print(f"Error: {exc}")
        return 1
    with open(output, "wb") as handle:
        handle.write(data)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
