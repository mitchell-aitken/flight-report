// Runs flight_report.py inside Pyodide, off the page's main thread,
// so the log keeps updating while a merge runs.
const PYODIDE_VERSION = "0.27.7";
const OPENPYXL = "openpyxl==3.1.5";

importScripts(`https://cdn.jsdelivr.net/pyodide/v${PYODIDE_VERSION}/full/pyodide.js`);

let pyodide = null;
let glue = null;

const post = (msg) => self.postMessage(msg);
const log = (message, level = "INFO") => post({ type: "log", message, level });
const status = (message) => post({ type: "status", message });

const ready = (async () => {
  try {
    pyodide = await loadPyodide({
      indexURL: `https://cdn.jsdelivr.net/pyodide/v${PYODIDE_VERSION}/full/`,
    });
    await pyodide.loadPackage("micropip");
    const micropip = pyodide.pyimport("micropip");
    await micropip.install(OPENPYXL);
    const source = await (await fetch("flight_report.py", { cache: "no-cache" })).text();
    pyodide.FS.writeFile("/home/pyodide/flight_report.py", source);
    pyodide.runPython(`
import sys
if "/home/pyodide" not in sys.path:
    sys.path.insert(0, "/home/pyodide")
from flight_report import FlightReportV2, MergeError

_pending = {}

def run_merge(template_name, template_data, names, datas, kmz_selected, kmz_name, kmz_data, details, log_cb, status_cb):
    app = FlightReportV2(log=lambda m, l: log_cb(m, l), status=lambda m: status_cb(m))
    files = [(str(n), bytes(d.to_py())) for n, d in zip(names, datas)]
    _pending.clear()
    try:
        kmz_bytes = bytes(kmz_data.to_py()) if kmz_data is not None else None
        wb, ext, matched = app.populate(str(template_name), bytes(template_data.to_py()), files, bool(kmz_selected), str(kmz_name) if kmz_name is not None else None, kmz_bytes, dict(details.to_py()) if details is not None else None)
    except MergeError as exc:
        return str(exc)
    _pending.update(app=app, wb=wb, ext=ext, matched=matched)
    return None

_last = {}

def run_save(output_name):
    p = _pending
    try:
        data = p["app"].save(p["wb"], p["ext"], p["matched"], str(output_name))
        _last["app"] = p["app"]
        return data, None
    except MergeError as exc:
        return None, str(exc)
    finally:
        p.clear()

def run_qa_report(report_name):
    app = _last.get("app")
    return app.qa_report_bytes(str(report_name)) if app else None

def cancel_save():
    _pending.clear()
`);
    glue = pyodide.globals;
    post({ type: "ready" });
  } catch (err) {
    post({ type: "fatal", message: String(err && err.message ? err.message : err) });
  }
})();

self.onmessage = async (event) => {
  const msg = event.data;
  await ready;
  if (!glue) return;
  try {
    if (msg.type === "merge") {
      const run = glue.get("run_merge");
      const error = run(
        msg.templateName,
        msg.templateData,
        msg.files.map((f) => f.name),
        msg.files.map((f) => f.data),
        msg.kmzSelected,
        msg.kmzName,
        msg.kmzData,
        msg.details,
        log,
        status
      );
      run.destroy();
      if (error) post({ type: "error", message: error });
      else post({ type: "merged" });
    } else if (msg.type === "save") {
      const save = glue.get("run_save");
      const result = save(msg.outputName);
      save.destroy();
      const [data, error] = result.toJs();
      result.destroy();
      if (error) {
        post({ type: "error", message: error });
      } else {
        const bytes = data instanceof Uint8Array ? data : data.toJs();
        self.postMessage({ type: "saved", outputName: msg.outputName, data: bytes }, [bytes.buffer]);
      }
    } else if (msg.type === "qa") {
      const qa = glue.get("run_qa_report");
      const result = qa(msg.reportName);
      qa.destroy();
      if (!result) {
        post({ type: "error", message: "Run a merge first." });
      } else {
        const bytes = result instanceof Uint8Array ? result : result.toJs();
        if (result.destroy) result.destroy();
        self.postMessage({ type: "qa", data: bytes }, [bytes.buffer]);
      }
    } else if (msg.type === "cancel") {
      const cancel = glue.get("cancel_save");
      cancel();
      cancel.destroy();
    }
  } catch (err) {
    post({ type: "error", message: String(err && err.message ? err.message : err) });
  }
};
