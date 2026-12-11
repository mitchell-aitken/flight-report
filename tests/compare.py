"""Run the original csvmerge.py and flight_report.py on the same inputs and compare."""
import io
import os
import re
import sys
import types
import zipfile
from unittest import mock

import openpyxl

ORIGINAL, PORT_DIR, FIXTURES, OUT = sys.argv[1:5]
os.makedirs(OUT, exist_ok=True)


def run_original():
    sys.modules.setdefault("tkinter", mock.MagicMock())
    for sub in ("filedialog", "messagebox", "scrolledtext", "ttk"):
        sys.modules.setdefault(f"tkinter.{sub}", getattr(sys.modules["tkinter"], sub))
    import importlib.util
    spec = importlib.util.spec_from_file_location("csvmerge", ORIGINAL)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    app = mod.XLSXMergerApp.__new__(mod.XLSXMergerApp)
    logs = []
    app.log = lambda m, level="INFO": logs.append((level, m))
    app.status_var = mock.MagicMock()
    app.root = mock.MagicMock()
    app.file1_path = os.path.join(FIXTURES, "template.xlsx")
    app.file2_path = os.path.join(FIXTURES, "results")
    app.kmz_path = "some.kmz"
    out = os.path.join(OUT, "original.xlsx")
    mod.filedialog.asksaveasfilename = lambda **k: out
    mod.messagebox.showerror = lambda *a: logs.append(("BOX", a))
    app.populate_flight_v2()
    return out, logs


def run_port():
    sys.path.insert(0, PORT_DIR)
    from flight_report import FlightReportV2
    logs = []
    app = FlightReportV2(log=lambda m, l: logs.append((l, m)))
    folder = os.path.join(FIXTURES, "results")
    files = []
    for name in os.listdir(folder):
        with open(os.path.join(folder, name), "rb") as f:
            files.append((name, f.read()))
    with open(os.path.join(FIXTURES, "template.xlsx"), "rb") as f:
        tb = f.read()
    wb, ext, matched = app.populate("template.xlsx", tb, files)
    data = app.save(wb, ext, matched, "original.xlsx")
    out = os.path.join(OUT, "port.xlsx")
    with open(out, "wb") as f:
        f.write(data)
    return out, logs


def describe(path):
    wb = openpyxl.load_workbook(path)
    rows = []
    for ws in wb.worksheets:
        rows.append(("sheet", ws.title, ws.protection.sheet))
        for row in ws.iter_rows():
            for c in row:
                if c.value is None and not c.hyperlink:
                    continue
                rows.append((ws.title, c.coordinate, repr(c.value), c.number_format,
                             c.hyperlink.target if c.hyperlink else None,
                             c.font.color.rgb if c.font and c.font.color else None,
                             c.font.underline))
        rows.append(("dv", ws.title, [(d.sqref.ranges.__str__(), d.formula1) for d in ws.data_validations.dataValidation]))
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    ext = re.search(r"<extLst>.*</extLst>", xml, re.S)
    rows.append(("ext", ext.group(0) if ext else None))
    return rows


def norm_logs(logs):
    out = []
    for level, m in logs:
        m = re.sub(r"Saved to .*", "Saved to X", str(m))
        m = re.sub(r"Saving to .*", "Saving to X", m)
        m = re.sub(r"Loading template: .*", "Loading template: X", m)
        out.append((level, m))
    return out


o_path, o_logs = run_original()
p_path, p_logs = run_port()
a, b = describe(o_path), describe(p_path)
# Columns the web version fills with report defaults where the original left
# them empty. Every other cell must match exactly.
DEFAULT_COLS = {"Component": "N", "Number of Tanks": "O", "Number of Flares": "P", "Any Tank Hatches Fully Open?": "Y",
                "HSE Observations": "S", "Flare Pilot Lit?": "X"}
def strip_defaults(rows, other):
    keep = []
    other_cells = {(r[0], r[1]) for r in other if len(r) == 7}
    for r in rows:
        if len(r) == 7 and r[0] == "Data Collection" and re.match(r"[A-Z]+", r[1]).group(0) in DEFAULT_COLS.values() \
                and (r[0], r[1]) not in other_cells:
            continue
        keep.append(r)
    return keep
b = strip_defaults(b, a)
diffs = [(x, y) for x, y in zip(a, b) if x != y]
print("cells compared:", len(a), len(b))
print("differences:", len(diffs) + abs(len(a) - len(b)))
for d in diffs[:20]:
    print(" ", d)
lo, lp = norm_logs(o_logs), norm_logs(p_logs)
# The original prints "Prompting for output file location..." from inside the merge;
# in the web app the page logs that line itself, between merge and save.
lo = [x for x in lo if x[1] != "Prompting for output file location..." and "KMZ" not in str(x[1])]
lp = [x for x in lp if not x[1].startswith(("Filled report defaults", "Flight details left blank", "Extra leak rows", "Picture/video links", "QA checklist", "  Fixed (checklist", "  Check (checklist"))
      and " link " not in x[1]]
print("log lines:", len(lo), len(lp), "identical:", lo == lp)
for x, y in zip(lo, lp):
    if x != y:
        print("  LOG DIFF", x, "|", y)
        break
print("\nPort log (tail):")
for level, m in p_logs[-14:]:
    print(f"  [{level}] {m}")
