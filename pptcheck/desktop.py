"""PPTcheck desktop window.

The dashboard (static/index.html + app.js + styles.css) is shown inside a
native app window using pywebview, which uses the web engine built into the
operating system (Edge WebView2 on Windows, WebKit on macOS).

There is no web server: the page is loaded directly into the window, and it
calls the Api methods below through pywebview's in-process bridge. Files are
read straight from disk by their location; nothing is uploaded or sent over
any network. The page itself is also locked down by a Content-Security-Policy
that forbids network requests.
"""
from __future__ import annotations

import json
import os
import subprocess
import sys
import tempfile
import threading
import webbrowser

from . import __version__
from .analyzer import analyze_pptx
from .diff import diff_reports, snapshot
from .files import expand_paths, is_presentation
from .history import History
from .media import engine_name, media_available
from .paths import resource_dir
from .report_pdf import build_pdf

WINDOW_TITLE = "PPTcheck"
WEBVIEW2_URL = "https://developer.microsoft.com/microsoft-edge/webview2/"
# pywebview's webview.FileDialog values (kept here so Api doesn't need to import pywebview).
OPEN_DIALOG, FOLDER_DIALOG, SAVE_DIALOG = 10, 20, 30


# --------------------------------------------------------------------------- #
# Page assembly
# --------------------------------------------------------------------------- #

def build_page_html() -> str:
    """index.html with its stylesheet and script inlined (one self-contained page)."""
    static = os.path.join(resource_dir(), "static")

    def read(name: str) -> str:
        with open(os.path.join(static, name), encoding="utf-8") as fh:
            return fh.read()

    html = read("index.html")
    html = html.replace('<link rel="stylesheet" href="styles.css">', "<style>\n" + read("styles.css") + "\n</style>")
    html = html.replace('<script src="app.js"></script>', "<script>\n" + read("app.js") + "\n</script>")
    return html


# --------------------------------------------------------------------------- #
# Functions the page can call (window.pywebview.api.*)
# --------------------------------------------------------------------------- #

class Api:
    """Public methods are callable from JavaScript. Names starting with "_"
    are hidden from the page by pywebview."""

    def __init__(self, selftest_out: str | None = None, history_dir: str | None = None):
        self._window = None
        self._history = History(history_dir)
        self._selftest_out = selftest_out
        self._selftest_result: dict | None = None
        self._selftest_event = threading.Event()

    # -- information ---------------------------------------------------------
    def info(self) -> dict:
        return {"version": __version__, "media_engine": engine_name(),
                "media_available": media_available()}

    # -- choosing files --------------------------------------------------------
    def choose_files(self) -> list[str]:
        result = self._window.create_file_dialog(
            OPEN_DIALOG, allow_multiple=True,
            file_types=("PowerPoint presentations (*.pptx;*.pptm;*.ppsx;*.ppsm)", "All files (*.*)"))
        return [p for p in (result or []) if is_presentation(p)]

    def choose_folder(self) -> list[str]:
        result = self._window.create_file_dialog(FOLDER_DIALOG)
        if isinstance(result, str):
            result = [result]
        return list(result or [])

    def expand_paths(self, paths: list[str], recursive: bool = True) -> dict:
        return expand_paths(paths, bool(recursive))

    # -- analysis ------------------------------------------------------------
    def analyze(self, path: str, display_name: str | None = None) -> dict:
        try:
            if not os.path.isfile(path) or not is_presentation(path):
                return {"bridge_error": f"Not a PowerPoint file: {path}"}
            report = analyze_pptx(path, display_name=display_name or os.path.basename(path),
                                  source_dir=os.path.dirname(path))
        except Exception as exc:  # report, don't crash the window
            return {"bridge_error": f"{type(exc).__name__}: {exc}"}
        report["deck_diff"] = self._deck_diff(report, path)
        return report

    # -- Deck Diff (what changed since the last scan) -------------------------------
    def _deck_diff(self, report: dict, path: str) -> dict | None:
        """Compare with the last scan of the same deck, then remember this scan."""
        if report.get("error"):
            return None
        if not self._history.enabled():
            return {"disabled": True}
        try:
            snap = snapshot(report, path)
            return self._history.compare_and_record(snap) if snap else None
        except Exception as exc:  # history is a convenience; never break a scan
            return {"error": f"{type(exc).__name__}: {exc}"}

    def history_info(self) -> dict:
        return self._history.info()

    def set_history_enabled(self, on: bool) -> dict:
        self._history.set_enabled(bool(on))
        return self._history.info()

    def clear_history(self) -> dict:
        deleted = self._history.clear()
        return {**self._history.info(), "deleted": deleted}

    def history_versions(self, report: dict, path: str | None = None) -> list[dict]:
        """Earlier scans of this deck, for the "Compare with" menu."""
        snap = snapshot(report, path)
        return self._history.versions(snap) if snap else []

    def compare_with_history(self, entry_id: str, report: dict, path: str | None = None) -> dict:
        snap = snapshot(report, path)
        result = self._history.compare_with(entry_id, snap) if snap else None
        return result or {"error": "That earlier scan is no longer in the scan history."}

    def compare_reports(self, old_report: dict, new_report: dict) -> dict:
        """Compare two presentations that are both in the list."""
        return diff_reports(old_report, new_report) or {"error": "One of the files could not be read."}

    # -- exporting -------------------------------------------------------------
    def export_pdf(self, reports: list[dict], suggested_name: str = "PPTcheck report.pdf") -> dict:
        """Ask where to save, write the PDF summary report, then open it."""
        if not reports:
            return {"error": "Nothing to export"}
        target = self._window.create_file_dialog(SAVE_DIALOG, save_filename=suggested_name,
                                                 file_types=("PDF document (*.pdf)",))
        if isinstance(target, (list, tuple)):
            target = target[0] if target else None
        if not target:
            return {"saved": None}
        if not target.lower().endswith(".pdf"):
            target += ".pdf"
        try:
            build_pdf(reports, target)
        except OSError as exc:
            return {"error": exc.strerror or str(exc)}
        except Exception as exc:
            return {"error": f"{type(exc).__name__}: {exc}"}
        _open_with_default_app(target)
        return {"saved": target}

    # -- links -------------------------------------------------------------------
    def open_url(self, url: str) -> bool:
        """Open a font download/search link in the normal web browser."""
        if isinstance(url, str) and url.startswith("https://"):
            webbrowser.open(url)
            return True
        return False

    # -- automated self-test (used by the build) ---------------------------------
    def selftest_export_pdf(self, reports: list[dict]) -> bool:
        """Self-test only: write the PDF next to the self-test results (no dialog)."""
        if not self._selftest_out:
            return False
        build_pdf(reports, os.path.splitext(self._selftest_out)[0] + ".pdf")
        return True

    def selftest_done(self, result: dict) -> None:
        self._selftest_result = result
        self._selftest_event.set()


def _open_with_default_app(path: str) -> None:
    """Open a saved file in the computer's default app (e.g. the PDF viewer)."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)  # type: ignore[attr-defined]
        elif sys.platform == "darwin":
            subprocess.Popen(["open", path])
        else:
            subprocess.Popen(["xdg-open", path])
    except Exception:
        pass


# --------------------------------------------------------------------------- #
# Windows: make sure the modern web engine (WebView2) is present
# --------------------------------------------------------------------------- #

def _windows_has_webview2() -> bool:
    import winreg
    key = r"{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
    places = [
        (winreg.HKEY_LOCAL_MACHINE, rf"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{key}"),
        (winreg.HKEY_LOCAL_MACHINE, rf"SOFTWARE\Microsoft\EdgeUpdate\Clients\{key}"),
        (winreg.HKEY_CURRENT_USER, rf"SOFTWARE\Microsoft\EdgeUpdate\Clients\{key}"),
    ]
    for hive, path in places:
        try:
            with winreg.OpenKey(hive, path) as k:
                version, _ = winreg.QueryValueEx(k, "pv")
                if version and version != "0.0.0.0":
                    return True
        except OSError:
            continue
    return False


def _windows_message(title: str, text: str) -> None:
    import ctypes
    ctypes.windll.user32.MessageBoxW(None, text, title, 0x40)  # MB_ICONINFORMATION


# --------------------------------------------------------------------------- #
# Self-test helpers
# --------------------------------------------------------------------------- #

def _screenshot(path: str) -> None:
    """Best-effort screenshot of the whole screen (build machines only)."""
    try:
        if sys.platform == "darwin":
            subprocess.run(["screencapture", "-x", path], timeout=30, check=False)
        elif sys.platform.startswith("win"):
            ps = (
                "Add-Type -AssemblyName System.Windows.Forms,System.Drawing;"
                "$b=[System.Windows.Forms.Screen]::PrimaryScreen.Bounds;"
                "$i=New-Object System.Drawing.Bitmap $b.Width,$b.Height;"
                "$g=[System.Drawing.Graphics]::FromImage($i);"
                "$g.CopyFromScreen($b.Location,[System.Drawing.Point]::Empty,$b.Size);"
                f"$i.Save('{path}',[System.Drawing.Imaging.ImageFormat]::Png)"
            )
            subprocess.run(["powershell", "-NoProfile", "-Command", ps], timeout=30, check=False,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception:
        pass


def _write_json(path: str, data: dict) -> None:
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(data, fh, indent=2)


# --------------------------------------------------------------------------- #
# Main
# --------------------------------------------------------------------------- #

def run(selftest_out: str | None = None, selftest_file: str | None = None) -> int:
    """Open the PPTcheck window. Returns a process exit code."""
    if sys.platform.startswith("win") and not _windows_has_webview2():
        msg = ("PPTcheck needs the Microsoft Edge WebView2 Runtime, a free Microsoft component "
               "that is already included in Windows 11 and most Windows 10 computers.\n\n"
               "Click OK to open Microsoft's download page. Install the \"Evergreen Bootstrapper\", "
               "then open PPTcheck again.")
        if selftest_out:
            _write_json(selftest_out, {"ok": False, "error": "WebView2 runtime not installed"})
            return 3
        _windows_message("PPTcheck", msg)
        webbrowser.open(WEBVIEW2_URL)
        return 3

    import webview
    from webview.dom import DOMEventHandler

    # The build's self-test uses an empty, throw-away scan history.
    api = Api(selftest_out, history_dir=tempfile.mkdtemp(prefix="pptcheck-history-") if selftest_out else None)
    window = webview.create_window(
        WINDOW_TITLE, html=build_page_html(), js_api=api,
        width=1280, height=860, min_size=(820, 560), text_select=True,
    )
    api._window = window

    def on_drop(event):
        files = (event.get("dataTransfer") or {}).get("files") or []
        paths = [f.get("pywebviewFullPath") for f in files if f.get("pywebviewFullPath")]
        if paths:
            window.evaluate_js(f"window.PPTcheck.dropped({json.dumps(paths)})")
        elif files:
            window.evaluate_js("window.PPTcheck && document.querySelector('#toast') && "
                               "(document.querySelector('#toast').textContent='Could not read the dropped "
                               "items. Use Choose files… or Choose folder… instead.', "
                               "document.querySelector('#toast').className='toast bad')")

    def on_started():
        # Called on a background thread once the window exists.
        window.events.loaded.wait(60)
        window.dom.document.events.drop += DOMEventHandler(on_drop, prevent_default=True)

        if selftest_out:
            result: dict = {"ok": False}
            try:
                window.evaluate_js(f"window.PPTcheck.selfTest({json.dumps(selftest_file)})")
                if api._selftest_event.wait(120):
                    page = api._selftest_result or {}
                    result = {"ok": True, "page": page}
                    shot = os.path.splitext(selftest_out)[0] + ".png"
                    threading.Event().wait(2)  # let the detail panel finish drawing
                    _screenshot(shot)
                else:
                    result = {"ok": False, "error": "Page did not finish the self-test in time"}
            except Exception as exc:
                result = {"ok": False, "error": f"{type(exc).__name__}: {exc}"}
            _write_json(selftest_out, result)
            window.destroy()

    gui = "edgechromium" if sys.platform.startswith("win") else None
    storage = os.path.join(tempfile.gettempdir(), "pptcheck-webview")
    webview.start(on_started, gui=gui, private_mode=True, storage_path=storage)
    return 0
