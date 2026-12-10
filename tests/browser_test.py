"""Drive index.html in headless Chromium. CDN requests are served from local copies."""
import hashlib
import json
import os
import sys
import threading
import urllib.request
from functools import partial
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer

from playwright.sync_api import sync_playwright

SITE, PYODIDE_DIR, WHEELS, FIXTURES, OUT = sys.argv[1:6]
CDN = "https://cdn.jsdelivr.net/pyodide/v0.27.7/full/"

handler = partial(SimpleHTTPRequestHandler, directory=SITE)
handler.log_message = lambda *a: None
server = ThreadingHTTPServer(("127.0.0.1", 8765), handler)
threading.Thread(target=server.serve_forever, daemon=True).start()

lock = json.load(open(os.path.join(PYODIDE_DIR, "pyodide-lock.json")))
for name in ("micropip", "packaging"):
    fn = lock["packages"][name]["file_name"]
    lock["packages"][name]["sha256"] = hashlib.sha256(open(os.path.join(WHEELS, fn), "rb").read()).hexdigest()
lock_bytes = json.dumps(lock).encode()


def route(r):
    url = r.request.url
    if url.startswith(CDN):
        name = url[len(CDN):].split("?")[0]
        if name == "pyodide-lock.json":
            return r.fulfill(body=lock_bytes, content_type="application/json")
        for d in (PYODIDE_DIR, WHEELS):
            p = os.path.join(d, name)
            if os.path.exists(p):
                ctype = "application/wasm" if name.endswith(".wasm") else (
                    "text/javascript" if name.endswith(".js") or name.endswith(".mjs") else "application/octet-stream")
                return r.fulfill(body=open(p, "rb").read(), content_type=ctype,
                                 headers={"Access-Control-Allow-Origin": "*"})
        return r.fulfill(status=404, body=b"missing " + name.encode())
    if url.startswith("http://127.0.0.1"):
        return r.continue_()
    # PyPI metadata and wheels: fetch through the sandbox proxy.
    try:
        with urllib.request.urlopen(url, timeout=60) as resp:
            body = resp.read()
            ctype = resp.headers.get("Content-Type", "application/octet-stream")
        return r.fulfill(body=body, content_type=ctype, headers={"Access-Control-Allow-Origin": "*"})
    except Exception as exc:
        print("route fail", url, exc)
        return r.fulfill(status=502, body=str(exc).encode())


with sync_playwright() as p:
    browser = p.chromium.launch()
    ctx = browser.new_context(accept_downloads=True)
    ctx.route("**/*", route)
    ctx.add_init_script("delete window.showSaveFilePicker;")
    page = ctx.new_page()
    errors = []
    page.on("pageerror", lambda e: errors.append(str(e)))
    page.on("dialog", lambda d: (print("DIALOG:", d.type, d.message.replace("\n", " ")), d.accept("Test Report")))
    page.goto("http://127.0.0.1:8765/index.html")

    # 1) MERGE with nothing selected -> error box, like the desktop app.
    page.click("#merge")
    page.wait_for_timeout(300)

    page.set_input_files("#file1", os.path.join(FIXTURES, "template.xlsx"))
    results = os.environ.get("RESULTS", os.path.join(FIXTURES, "results"))
    if results != "none":
        page.set_input_files("#file2", results)
    page.set_input_files("#kmz", os.path.join(FIXTURES, "template.xlsx"))  # any file; only its name is used
    page.wait_for_function("document.getElementById('status').textContent.startsWith('KMZ')")
    page.wait_for_function("!document.getElementById('status').textContent.startsWith('Loading the merge')", timeout=180000)

    with page.expect_download(timeout=180000) as dl:
        page.click("#merge")
    download = dl.value
    target = os.path.join(OUT, "browser.xlsx")
    download.save_as(target)
    print("downloaded:", download.suggested_filename)
    page.wait_for_timeout(300)
    print("status:", page.inner_text("#status"))
    with page.expect_download() as dq:
        page.click("#saveQa")
    print("qa file:", dq.value.suggested_filename)
    dq.value.save_as(os.path.join(OUT, "qa.xlsx"))
    with page.expect_download() as dl2:
        page.click("#saveLog")
    print("log file:", dl2.value.suggested_filename)
    log_text = page.inner_text("#log")
    open(os.path.join(OUT, "browser_log.txt"), "w").write(log_text)
    page.set_viewport_size({"width": 1180, "height": 760})
    page.screenshot(path=os.path.join(OUT, "screenshot.png"))
    print("page errors:", errors)
    browser.close()
server.shutdown()
