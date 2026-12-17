# Flight Report V2

**Open the app:** https://mitchell-aitken.github.io/flight-report/

A web version of `csvmerge.py`. It fills an Ovintiv flight-report template from the tablet Excel files and writes one row per leak. It runs entirely in your browser: the files you pick are read on your computer and are never uploaded.

The merge code is the same Python as the desktop app (`flight_report.py`, run in the browser with [Pyodide](https://pyodide.org) and openpyxl 3.1.5), so the output file and the log match the desktop app. You still finish the report by hand in Excel, using the QA checklist.

## 1. Run it

Open the link above in Chrome or Edge (Firefox and Safari work too). The first visit takes a few seconds while the merge engine loads; the status bar says **Ready** when it is done.

The window has two boxes. Only the template is required.

- **Flight Report Template (V2).** The Ovintiv Excel template (.xlsx or .xlsm).
- **Results Folder.** A folder of tablet workbooks for this report. Every date in the folder is included. If the folder is empty (or you skip this box), the template is still saved, with no detections filled in, and the log says so. Only files directly inside the folder are read, not subfolders. Your browser may ask you to confirm that the site can read the folder; it is only read locally.

Pick the **Report Type**:

- **Advanced** (Ovintiv): the full report in Ovintiv's layout (31 columns from Facility_ID, Validation sheet and dropdowns, flare/hatch/uncontrolled-emission answers, flight details, QA checklist checks). Everything below describes this report.
- **Basic** (for example Hannathon): the site template's own columns (FID, Facility_ID, NAME, FIELD, COUNTY, AREA, LATITUDE, LONGITUDE, Date, Time, Emission Classification ... PICTURE, VIDEO, General Notes) filled from the tablet by matching column names. Values are copied as the tablet wrote them (Tank, Thief Hatch, ...), Date becomes a real date, PICTURE/VIDEO keep their links (in the `https://championx.sharepoint.com/sites/...` form), blank # of Tanks / # of Flares become 0, and extra leak rows go at the bottom. Columns that are empty on every row are removed, and so is Facility_ID when it only repeats FID; the other columns are sized to fit. No Validation sheet, flight details or QA checks. Basic needs a site template in the tablet layout; given a V2 template it makes the Advanced report instead.

The page remembers your choice.

Under **Flight Details** (Advanced only), enter the technician, wind speed, temperature and weather for the flight, and check the instrument and daily verification answers. They go on every filled row. The page remembers them in your browser for next time, so update them each flight. Anything left blank stays blank, and the log says so.

Click **MERGE**, then choose a file name. In Chrome and Edge you get a normal Save As window; in other browsers you type a name and the file goes to your Downloads folder. The app saves a separate .xlsx. It does not change the template. Sheet protection is turned off on that saved copy so you can edit it.

Read the on-screen log before you close the page. Click **Save Log** to keep a copy as `csvmerge_log_<date>_<time>.txt`.

## 2. What the merge does

- Reads the first sheet of every .xlsx and .xlsm in the results folder. Excel lock files (`~$...`) are skipped.
- Matches the tablet Site # to Facility_ID. If that fails, it tries FID. 2, 2.0, and "2" are treated as the same id.
- Fills the site's existing row with the first leak. Each additional leak at that site is a new row at the bottom of the sheet, with the site's details and formatting, as in the November 2026 final report.
- Double pins (two sites on one pad): a site with no tablet data within 100 m of a flown site gets that site's data, with Flyover Notes "Same pin <site>"; the flown site gets "(Double pin)".
- A report built from a site list matches the November 2026 final report: 31 columns starting at Facility_ID (the FID column is used to match Site # and then removed), no highlighted columns, and Number of Tanks / Number of Flares written as text.
- If the same leak shows up in more than one file, one copy is kept: the row with more filled cells.
- Rewrites known tablet words to the Validation-sheet dropdown spelling. A value that is not on the list is left blank and written to the log.
- Sets End Time of Survey to the detection time plus 2 minutes.
- Copies PICTURE and VIDEO hyperlinks onto Image URL and Video URL, and makes every link start with `https://championx.sharepoint.com/sites/...` so it does not break: the `/:v:/r` or `/:i:/r` part SharePoint adds to copied links is removed, `championx-my.sharepoint.com` becomes `championx.sharepoint.com`, and `http` becomes `https`. A cell that holds a link as plain text gets it as a hyperlink. Links that still cannot start that way (sharing links with `/:v:/s/`, personal OneDrive links, other sites) are kept and listed in the log as warnings.
- Fills the columns a finished report always has but the tablet does not record, only where the cell is still empty:
  - **Flare Pilot Lit?**: "N/A - No Control Device(s) On-Site" when Number of Flares is 0. Otherwise Yes or No from the tablet's Lit/Unlit, or from HSE Notes / Flyover Notes that say "flare lit" or "flare not lit". One site gets one answer on all its rows.
  - **Number of Tanks**: 0 when the tablet left it blank.
  - **Number of Flares**: the site's count from the tablet; 1 when the tablet left it blank but the notes say a flare is lit or not lit; otherwise 0.
  - **Any Tank Hatches Fully Open?**: No, or "N/A - No Tanks On-Site" when Number of Tanks is 0. (Open Tank on the tablet still makes it Yes.)
  - **HSE Observations**: No.
  - **Are Any Uncontrolled Emissions From Control Devices Visible With The OGI camera?**: Yes on Leak rows, No on Vent and No Emission rows.
  - The six **Flight Details** from the page.
- Tablet "Maintenance" becomes Detection Type "Vent", and Component_Type "Tank Vent" becomes Component "Other".

A Site # that matches neither Facility_ID nor FID is skipped. The log says "No template match" for that row.

## 3. Flight report template

One workbook. The app fills the sheet named **Data Collection**. If there is no sheet with that name, it uses the first sheet whose row 1 has FID and Facility_ID, whatever it is called, and the log names the sheet it used. Row 1 is the header row. FID and Facility_ID are required. The app never overwrites these identity columns from the tablet, and it copies them onto any extra leak rows: FID, Facility_ID, Site Name, Inspection Type, Area, Site Latitude, Site Longitude, Facility Type.

The detection columns the app fills, when the tablet has a value: Detection Date, Detection Time, End Time of Survey, Detection Type, Equipment, Component, Number of Tanks, Number of Flares, Magnitude, Persistence, HSE Observations, HSE Notes, Image URL, Video URL, Flyover Notes, Flare Pilot Lit?, and Any Tank Hatches Fully Open?.

Dropdown lists come from the Validation sheet (defined names Emission_Type, Size, Persistence, Equipment, Component, Flare_Unlit, and Tank_Hatches). Do not reword those lists.

### Site lists (older templates)

You can also pick the plain site list Ovintiv sends (FID, Facility ID, NAME, FIELD, AREA, LATITUDE, LONGITUDE, and sometimes Date, Time, Equipment_Type ... columns). The app spots it because it has no Detection Date, Detection Time or Detection Type column, builds the V2 report layout from it first (see below), and then merges as usual. The log says when it did this. Facility Type is set to Battery for every site; change it in Excel where that is wrong.

### Making a template from Ovintiv's site list

The monthly template is the file the tablet starts from: one sheet, Data Collection, with FID, Facility_ID, NAME, FIELD, COUNTY, AREA, LATITUDE and LONGITUDE filled in for each site and the tablet columns (Date, Time, Emission Classification ... General Notes) left blank, like `Ovintiv_Template_November_1.xlsx`. The report columns (Detection Date, Flare Pilot Lit?, Validation sheet ...) are added by the merge, not by the template.

Ovintiv sends the site list in one of two layouts:

- FID, Facility ID, NAME, FIELD, AREA, LATITUDE, LONGITUDE (up to November 2026), or
- Route, Facility Name, Facility ID, Facility Type, SLB Inspection Type, Latitude, Longitude, ... (December 2026 on). There is no FID, so sites are numbered 1, 2, 3 ... in the order of the list. Route becomes AREA as its area name (WT EAST → EAST - HOWARD/GLASSCOCK, WT NORTH → NORTH - MARTIN/ANDREWS, WT SOUTH → SOUTH - MIDLAND/UPTON, WT WEST → WEST - MARTIN/ANDREW) and SLB Inspection Type goes into FIELD. A site with no Facility ID is kept with that cell blank.

Make the template with:

```
python tools/make_template.py SITE_LIST.xlsx Ovintiv_Template_<Month>_<Year>.xlsx
```

Add `--report` to build the V2 report layout instead (only needed to look at the report columns before a merge). `samples/Ovintiv_Template_SAMPLE.xlsx` is a template with 5 fake sites.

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

## 6. QA checklist

While merging, the app goes through the Ovintiv Flight Reporting QA Checklist as far as the data allows. The report itself gets no extra sheets or highlights, so Ovintiv's upload is not affected (#20). The log lists every fix and every item to check, with the report row and checklist number. Click **Save Log** to keep it.

**Fixed during the merge:**
- #24 Emissions from an unlit flare: Component = Other (Equipment = Flare/Combustor if blank), Flare Pilot Lit? = No.
- #23 Notes that mention threaded piping: Component = Connector (Equipment = Piping if blank).
- #12/#13 A flare is only marked not lit when the site has emissions. Otherwise Flare Pilot Lit? is left blank and listed to check.
- #14 N/A when there is no flare; #22 end time = detection time + 2 minutes, per row; #7/#8 Facility ID and Inspection Type are copied from the template, never changed.

**Listed in the log to check:**
- #1/#2 Notes say several leaks ("several vents", "2 lks") but the site has fewer leak/vent rows.
- #3/#4/#10 Leak or Vent rows with no Equipment or Component; vague notes like "emissions observed".
- #5/#20 Dropdown cells not written exactly as the Validation list.
- #9 Notes mention permitted venting on a Leak row.
- #11 Notes mention a T-bar on a row coded as a flare or unlit flare.
- #12/#13/#14 Candlestick or shut-in flares marked not lit; flares with no lit answer; 0 flares with a lit answer.
- #15/#16 Leak or Vent rows with no video or photo.
- #16/#19 Photo or video file names that do not look like the site name (often a typo, sometimes the wrong row); one photo link used on more than one site.
- #22 Missing detection or end times.
- #26 Image/Video cells with no link, or links that do not start with `https://championx.sharepoint.com/sites/`.

Watching the videos, text updates from the flight, file access and emailing the report are still done by hand (section 7).

## 7. Finish it in Excel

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
| `samples/` | A sample template (5 obviously fake sites) and a matching sample tablet results file, to try the app or start a new template from. |
| `tools/make_template.py` | Makes the monthly tablet template from Ovintiv's site list (`--report` for the V2 report layout). |
| `desktop/csvmerge.py` | The original desktop app, unchanged. |
| `tests/` | Builds a sample template and results folder and checks that the web version's output matches `csvmerge.py` cell for cell. |

### Running the check

```
pip install openpyxl pandas
python tests/make_fixtures.py /tmp/fx
python tests/compare.py desktop/csvmerge.py . /tmp/fx /tmp/out
```
