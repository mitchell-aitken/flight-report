# Flight Report V2

**Open the app:** https://mitchell-aitken.github.io/flight-report/

A web version of `csvmerge.py`. It fills an Ovintiv flight-report template from the tablet Excel files and writes one row per leak. It runs entirely in your browser: the files you pick are read on your computer and are never uploaded.

The merge code is the same Python as the desktop app (`flight_report.py`, run in the browser with [Pyodide](https://pyodide.org) and openpyxl 3.1.5), so the output file and the log match the desktop app. You still finish the report by hand in Excel, using the QA checklist.

## 1. Run it

Open the link above in Chrome or Edge (Firefox and Safari work too). The first visit takes a few seconds while the merge engine loads; the status bar says **Ready** when it is done.

The window has three boxes. Only the template is required.

- **Flight Report Template (V2).** The Ovintiv Excel template (.xlsx or .xlsm).
- **Results Folder.** A folder of tablet workbooks for this report. Every date in the folder is included. If the folder is empty (or you skip this box), the template is still saved, with no detections filled in, and the log says so. Only files directly inside the folder are read, not subfolders. Your browser may ask you to confirm that the site can read the folder; it is only read locally.
- **KMZ File.** Optional. With a V2 template, leave this empty: that report does not use KMZ coordinates. With an older template that has Source Latitude and Source Longitude columns (see below), each tablet row's Pin # is looked up in the KMZ and its coordinates go into those columns.

Under **Flight Details**, enter the technician, wind speed, temperature and weather for the flight, and check the instrument and daily verification answers. They go on every filled row. The page remembers them in your browser for next time, so update them each flight. Anything left blank stays blank, and the log says so.

Click **MERGE**, then choose a file name. In Chrome and Edge you get a normal Save As window; in other browsers you type a name and the file goes to your Downloads folder. The app saves a separate .xlsx. It does not change the template. Sheet protection is turned off on that saved copy so you can edit it.

Read the on-screen log before you close the page. Click **Save Log** to keep a copy as `csvmerge_log_<date>_<time>.txt`.

## 2. What the merge does

- Reads the first sheet of every .xlsx and .xlsm in the results folder. Excel lock files (`~$...`) are skipped.
- Matches the tablet Site # to Facility_ID. If that fails, it tries FID. 2, 2.0, and "2" are treated as the same id.
- Fills the site's existing row with the first leak. Each additional leak at that site is a new row directly under it, with the same formatting. (In a sheet that has formulas in its data rows, extra rows go at the bottom instead.)
- If the same leak shows up in more than one file, one copy is kept: the row with more filled cells.
- Rewrites known tablet words to the Validation-sheet dropdown spelling. A value that is not on the list is left blank and written to the log.
- Sets End Time of Survey to the detection time plus 2 minutes.
- Copies PICTURE and VIDEO hyperlinks onto Image URL and Video URL.
- Fills the columns a finished report always has but the tablet does not record, only where the cell is still empty:
  - **Flare Pilot Lit?**: "N/A - No Control Device(s) On-Site" when Number of Flares is 0. Otherwise Yes or No from the tablet's Lit/Unlit, or from HSE Notes / Flyover Notes that say "flare lit" or "flare not lit". One site gets one answer on all its rows.
  - **Number of Flares**: the site's count from the tablet; 1 when only the notes mention a flare; otherwise 0.
  - **Any Tank Hatches Fully Open?**: No, or "N/A - No Tanks On-Site" when Number of Tanks is 0. (Open Tank on the tablet still makes it Yes.)
  - **HSE Observations**: No.
  - **Are Any Uncontrolled Emissions From Control Devices Visible With The OGI camera?**: Yes on Leak rows, No on Vent and No Emission rows.
  - The six **Flight Details** from the page.
- Tablet "Maintenance" becomes Detection Type "Vent".

A Site # that matches neither Facility_ID nor FID is skipped. The log says "No template match" for that row.

## 3. Flight report template

One workbook. The app fills the sheet named **Data Collection**. If there is no sheet with that name, it uses the first sheet whose row 1 has FID and Facility_ID, whatever it is called, and the log names the sheet it used. Row 1 is the header row. FID and Facility_ID are required. The app never overwrites these identity columns from the tablet, and it copies them onto any extra leak rows: FID, Facility_ID, Site Name, Inspection Type, Area, Site Latitude, Site Longitude, Facility Type.

The detection columns the app fills, when the tablet has a value: Detection Date, Detection Time, End Time of Survey, Detection Type, Equipment, Component, Number of Tanks, Number of Flares, Magnitude, Persistence, HSE Observations, HSE Notes, Image URL, Video URL, Flyover Notes, Flare Pilot Lit?, and Any Tank Hatches Fully Open?.

Dropdown lists come from the Validation sheet (defined names Emission_Type, Size, Persistence, Equipment, Component, Flare_Unlit, and Tank_Hatches). Do not reword those lists.

### Older templates (tablet column names)

Some templates, such as the September one, name their columns like the tablet file: Date, Time, Emission Classification, Equipment_Type, Component_Type, PICTURE, VIDEO, General Notes, and so on. The app spots this when the template has no Detection Date, Detection Time or Detection Type column. Then:

- Each tablet column goes into the template column with the same name (capitalization and extra spaces do not matter). Gen. Notes goes into General Notes.
- Values are copied as written: there are no Validation lists to check them against, and tablet words such as "tank" are not rewritten. Date becomes a real date (mm/dd/yyyy), and # of Tanks and # of Flares become numbers.
- PICTURE and VIDEO keep their hyperlinks.
- Extra leak rows get the site's FID, Facility_ID, NAME, FIELD, COUNTY, AREA, LATITUDE and LONGITUDE from the template.
- If you pick a KMZ, Source Latitude and Source Longitude are filled from the tablet's Pin #, but only where they are empty.

The log lists which columns were filled by name.

### Making a template from Ovintiv's site list

Ovintiv sends a plain site list (FID, Facility ID, NAME, FIELD, AREA, LATITUDE, LONGITUDE). Turn it into a proper V2 template with:

```
python tools/make_template.py SITE_LIST.xlsx Ovintiv_Template_<Month>_V2.xlsx
```

That gives the Data Collection sheet with all 32 report columns in the final-report layout (widths, borders, highlighted columns, filter), the Validation sheet with its named lists, and the dropdown on every list column. NAME becomes Site Name, FIELD becomes Inspection Type, LATITUDE/LONGITUDE become Site Latitude/Longitude, and Facility Type is set to Battery unless you pass `--facility-type`. Sites added after the list was sent need a row added before the merge, or their tablet rows are skipped as "No template match".

## 4. Tablet results

Put only this flight's result files in the folder. Each file's first sheet needs a header row and a Site # column. One leak per row. Two leaks at the same site are two rows, not one row that says "multiple."

| Site # | Date | Time | Equipment_Type | Component_Type | Gen. Notes |
|---|---|---|---|---|---|
| OV-1044 | 2026-03-04 | 09:14 | tank | thief hatch | Hatch on west tank |
| OV-1044 | 2026-03-04 | 09:16 | flare | unlit | Emissions, flare not burning |

Also include these columns when you have the data: Emission Classification, Emission_Size, Consistency, # of Tanks, # of Flares, HSE, HSE Notes, PICTURE, VIDEO. Gen Notes is accepted if the header is not Gen. Notes. Put the real hyperlink on the PICTURE and VIDEO cells, not only the display text.

| Tablet Equipment_Type | Written to Equipment |
|---|---|
| tank | Tank - Oil |
| flare | Flare/Combustor |
| heater | Line Heater |
| pipe | Piping |
| compressor | Engine/Compr/Gen |
| wellhead | Wellhead |

| Tablet Component_Type | What is written |
|---|---|
| thief hatch | Component = Hatch |
| t connection | Component = Connector |
| prv | Component = PRV |
| other | Component = Other |
| lit | Flare Pilot Lit? = Yes. Component is left blank. |
| unlit | Flare Pilot Lit? = No. Component is left blank. |
| open tank | Any Tank Hatches Fully Open? = Yes. Component is left blank. |

Emission Classification, Emission_Size, and Consistency are copied only when they match a dropdown (capitalization and extra spaces do not matter). n/a is cleared. Anything else is left blank.

## 5. Output file

The saved workbook is the template with Data Collection filled in. Using the rows above, North Pad comes out as two leak rows. The second row is new; its identity columns are copied from the template, not from the tablet.

Image URL and Video URL are blue underlined links when the tablet cells had hyperlinks. Detection Type, Magnitude, and Persistence appear only when the tablet value matched the Validation list. Check the log for skipped sites and for values left blank.

## 6. Finish it in Excel

The merge is not the finished report. Open the saved workbook in Excel and complete every item in `Ovintiv_Flight_Reporting_QA_Checklist.pdf` before anyone sends the file to Ovintiv. The app cannot see the video or decide what the leak really is. You still have to:

- Watch each video and keep one row per real leak. Remove a row when the video shows no emissions.
- Confirm the photo and video on that row are the leak you named.
- For an unlit flare, set Component to Other. The app only sets Flare Pilot Lit? to No and clears Component.
- For threaded piping, set Component to Connector.
- Keep Facility_ID and tags such as TOA or voluntary inspection exactly as Ovintiv supplied them.
- Use the dropdowns as written. Do not retype them. Use N/A when a flare is not on site, and do not mark a T-bar as an unlit flare.
- Note permitted venting, and do not mark it as a leak that needs repair.
- Confirm each site's end time. The app adds 2 minutes to that row's detection time; do not copy one site's times onto another.
- Confirm the Ovintiv contacts can open the pictures, the videos, and the workbook, then email them. The target is 48 hours.

## Files

| File | What it is |
|---|---|
| `index.html` | The page: three boxes, MERGE, log, status bar. |
| `worker.js` | Loads Pyodide and openpyxl and runs the merge off the page's main thread. |
| `flight_report.py` | The Flight Report V2 merge logic from `csvmerge.py`, without the Tk window. Also runs from the command line: `python flight_report.py TEMPLATE.xlsx RESULTS_FOLDER OUTPUT.xlsx` |
| `tools/make_template.py` | Builds a V2 template from Ovintiv's site list. |
| `desktop/csvmerge.py` | The original desktop app, unchanged. |
| `tests/` | Builds a sample template and results folder and checks that the web version's output matches `csvmerge.py` cell for cell. |

### Running the check

```
pip install openpyxl pandas
python tests/make_fixtures.py /tmp/fx
python tests/compare.py desktop/csvmerge.py . /tmp/fx /tmp/out
```
