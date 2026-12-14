"""DocReplacer desktop app (WebView2 UI on top of docreplacer_core)."""
import base64
import ctypes
import io
import json
import os
import subprocess
import sys
import threading
import time
import uuid
from pathlib import Path

import webview
from webview.dom import DOMEventHandler
from PIL import Image, ImageOps

import docreplacer_core as core
from pdf_combine import prewarm_office, combine_to_pdf

RESOURCE_DIR = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
UI_FILE = RESOURCE_DIR / "ui" / "docreplacer.html"
IMAGE_TYPES = ("Images and PDF (*.png;*.jpg;*.jpeg;*.bmp;*.pdf)",)
LOGO_SUFFIXES = core.IMAGE_SUFFIXES | {".pdf"}


def to_image(path):
    """A PDF logo becomes a JPEG of its first page (cached); images pass through unchanged."""
    if not path:
        return path
    src = Path(path)
    if src.suffix.lower() != ".pdf" or not src.is_file():
        return str(path)
    import hashlib
    import fitz
    st = src.stat()
    tag = hashlib.sha1(f"{src.resolve()}|{st.st_size}|{st.st_mtime_ns}".encode()).hexdigest()[:10]
    out = Path(os.getenv("LOCALAPPDATA", Path.home())) / "DocReplacer" / "pdf-images" / tag / (src.stem + ".jpg")
    if not out.is_file():
        out.parent.mkdir(parents=True, exist_ok=True)
        with fitz.open(src) as pdf:
            if pdf.needs_pass and not pdf.authenticate(""):
                raise ValueError(f"Encrypted PDF: {src.name}")
            page = pdf[0]
            # crop to the drawn content so the logo has no big white page margins
            box = page.rect
            try:
                drawn = [b["bbox"] for b in page.get_text("dict")["blocks"]] + [d["rect"] for d in page.get_drawings()]
                drawn += [i["bbox"] for i in page.get_image_info()]
                if drawn:
                    r = fitz.Rect(drawn[0])
                    for b in drawn[1:]:
                        r |= fitz.Rect(b)
                    r = (r + (-6, -6, 6, 6)) & page.rect
                    if r.width > 20 and r.height > 20:
                        box = r
            except Exception:
                pass
            zoom = min(8.0, max(2.0, 2400 / max(box.width, box.height)))
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), clip=box, alpha=False)
            pix.save(str(out), jpg_quality=92)
    return str(out)


def load_settings():
    for path in (core.SETTINGS_FILE,):
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except (OSError, ValueError):
            continue
    return {}


def save_settings(data):
    try:
        core.SETTINGS_DIR.mkdir(parents=True, exist_ok=True)
        tmp = core.SETTINGS_FILE.with_suffix(".tmp")
        tmp.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(tmp, core.SETTINGS_FILE)
    except OSError:
        pass


def thumbnail(path, size=96):
    try:
        with Image.open(path) as img:
            img = ImageOps.exif_transpose(img).convert("RGBA")
            img.thumbnail((size, size), Image.Resampling.LANCZOS)
            buf = io.BytesIO()
            img.save(buf, "PNG")
        return "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
    except (OSError, ValueError):
        return ""


APP_TITLE = "DocReplacer"


class Api:
    def __init__(self):
        self._window = None
        self.settings = load_settings()
        self.busy = False

    # ---- plumbing -------------------------------------------------------
    def _emit(self, event, payload=None):
        if self._window:
            self._window.evaluate_js(f"window.app && app.emit({json.dumps(event)}, {json.dumps(payload, ensure_ascii=False, default=str)})")

    def _log(self, text, tag="info"):
        for line in str(text).strip("\n").split("\n"):
            if line.strip():
                self._emit("log", {"text": line, "tag": tag, "t": time.strftime("%H:%M:%S")})

    def _progress(self, text):
        self._emit("progress", text)

    def _run(self, job, *args):
        if self.busy:
            return {"error": "Another job is still running."}
        self.busy = True
        self._emit("busy", True)

        def wrapper():
            try:
                job(*args)
            except Exception as exc:  # surfaced to UI
                self._log(f"Error: {exc}", "err")
                self._emit("toast", {"kind": "err", "title": "Job failed", "text": str(exc)})
                notify(self._window, "Job failed", str(exc), ok=False)
            finally:
                self.busy = False
                self._progress("")
                self._emit("busy", False)

        threading.Thread(target=wrapper, daemon=True).start()
        return {"ok": True}

    # ---- state ----------------------------------------------------------
    def get_state(self):
        s = self.settings
        folder = s.get("folder", "")
        return {
            "version": core.APP_VERSION,
            "folder": folder if folder and Path(folder).is_dir() else "",
            "logo": s.get("logo", "") if s.get("logo") and Path(s["logo"]).is_file() else "",
            "old": s.get("old", ""),
            "create_pdf": s.get("create_pdf", True),
            "batch_pdf": s.get("batch_pdf", True),
        }

    def save(self, patch):
        self.settings.update(patch or {})
        save_settings(self.settings)

    # ---- dialogs --------------------------------------------------------
    def pick_folder(self, title="Choose a folder"):
        res = self._window.create_file_dialog(webview.FOLDER_DIALOG)
        return res[0] if res else ""

    def pick_logo(self):
        res = self._window.create_file_dialog(webview.OPEN_DIALOG, file_types=IMAGE_TYPES)
        return to_image(res[0]) if res else ""

    def pick_logos(self):
        res = self._window.create_file_dialog(webview.OPEN_DIALOG, allow_multiple=True, file_types=IMAGE_TYPES)
        return self.describe_logos(list(res or []))

    def pick_zips(self):
        res = self._window.create_file_dialog(webview.OPEN_DIALOG, allow_multiple=True, file_types=("ZIP archives (*.zip)",))
        return list(res or [])

    def open_path(self, path, reveal=False):
        if not path or not Path(path).exists():
            return False
        if reveal:
            subprocess.Popen(["explorer", "/select,", str(Path(path))])
        else:
            os.startfile(str(path))
        return True

    # ---- single folder --------------------------------------------------
    def classify(self, paths):
        out = []
        for p in paths:
            path = Path(p)
            if path.is_dir():
                out.append({"path": str(path), "type": "folder"})
            elif path.suffix.lower() in LOGO_SUFFIXES:
                out.append({"path": to_image(path), "type": "image"})
            elif path.suffix.lower() == ".zip":
                out.append({"path": str(path), "type": "zip"})
            elif path.is_file():
                out.append({"path": str(path.parent), "type": "folder"})
        return out

    def inspect(self, folder, warm=True):
        if warm:  # user picked a folder: get Word ready while they fill in the phrases
            prewarm_office()
        try:
            d = core.inspect_folder(folder)
        except Exception as exc:
            return {"error": str(exc)}
        return {"folder": str(d["folder"]), "folder_name": d["folder"].name, "docx": d["docx"]}

    def preview_target(self, folder, old, new):
        try:
            return core.copy_name_for(folder, old, new) if new.strip() else ""
        except Exception:
            return ""

    def logo_preview(self, path, size=720):
        return thumbnail(path, size)

    def prepare_single(self, v):
        def job():
            self._log(f"Preparing: {v['old']} → {v['new']}", "summary")
            result = core.prepare_copy(v["folder"], v["old"], v["new"], to_image(v.get("logo")) or None,
                                       log=self._log, progress=self._progress)
            pdf = None
            if result["ok"] and v.get("pdf"):
                self._progress("Building the combined PDF…")
                pdf = combine_to_pdf(result["folder"], log=self._log, progress=self._progress)
                self._log(f"PDF ready: {pdf['output'].name} ({pdf['pages']} pages)", "ok")
            notify(self._window, "Copy ready", f"Finished preparing the copy for {v['new']}.")
            self._emit("single_done", {
                "ok": result["ok"], "folder": str(result["folder"]),
                "folder_name": Path(result["folder"]).name,
                "zip": str(result["zip"]) if result["zip"] else "",
                "pdf": str(pdf["output"]) if pdf else "", "pages": pdf["pages"] if pdf else 0,
                "changed": result["changed"], "unchanged": result["unchanged"], "failed": result["failed"],
                "leftover": len(result["leftover"]), "new": v["new"],
            })
        return self._run(job)

    # ---- batch ----------------------------------------------------------
    def describe_logos(self, paths):
        out = []
        for item in paths:
            p = Path(item)
            files = sorted(x for x in p.iterdir() if x.suffix.lower() in LOGO_SUFFIXES) if p.is_dir() else (
                [p] if p.suffix.lower() in LOGO_SUFFIXES else [])
            for f in files:
                f = Path(to_image(f))
                out.append({"path": str(f), "file": f.name, "guess": core.name_from_logo(f),
                            "key": core.match_key(core.name_from_logo(f)), "thumb": thumbnail(f)})
        return out

    def key(self, text):
        return core.match_key(text)

    def match_logo_folder(self, names):
        folder = self.pick_folder()
        if not folder:
            return None
        images = [p for p in Path(folder).iterdir() if p.suffix.lower() in LOGO_SUFFIXES]
        result = {}
        for name in names:
            key = core.match_key(name)
            exact = [p for p in images if core.match_key(p.stem) == key]
            loose = [p for p in images if key and len(core.match_key(p.stem)) >= 3 and (
                key in core.match_key(p.stem) or core.match_key(p.stem) in key)]
            pick = exact[0] if exact else (loose[0] if len(loose) == 1 else None)
            if pick:
                pick = Path(to_image(pick))
                result[name] = {"path": str(pick), "file": pick.name, "thumb": thumbnail(pick)}
        return result

    def run_batch(self, source, old, rows, pdf_too):
        try:
            d = core.inspect_folder(source)
        except Exception as exc:
            return {"error": f"Could not read the source folder: {exc}"}
        old = (old or "").strip()
        if not old:
            return {"error": "Enter the phrase to find first."}
        seen = set()
        for r in rows:
            name = r["name"].strip()
            k = core.normalized(name).casefold()
            if not name:
                return {"error": "The list has an empty row."}
            if k in seen:
                return {"error": f"The list has the same phrase twice: {name}"}
            if core.same_name(name, old):
                return {"error": f"“{name}” is the same as the phrase to find."}
            if r.get("logo") and not Path(r["logo"]).is_file():
                return {"error": f"Image not found: {r['logo']}"}
            seen.add(k)

        def job():
            from concurrent.futures import ThreadPoolExecutor
            ok = [0]
            pdf_pool = ThreadPoolExecutor(max_workers=1)  # PDF of copy N overlaps copying of N+1
            pending = []

            def make_pdf(r, folder, prefix):
                try:
                    combine_to_pdf(folder, log=self._log, progress=lambda t: self._progress(prefix + t))
                    ok[0] += 1
                    self._emit("row", {"id": r["id"], "status": "ok", "label": "Folder + ZIP + PDF", "folder": str(folder)})
                except Exception as exc:
                    self._log(f"{r['name']} PDF: {exc}", "err")
                    self._emit("row", {"id": r["id"], "status": "err", "label": "PDF error", "folder": str(folder)})

            self._log(f"Batch · source: {d['folder'].name} · find: {old}", "summary")
            for i, r in enumerate(rows, 1):
                prefix = f"{i}/{len(rows)} · {r['name']} · "
                self._emit("row", {"id": r["id"], "status": "run", "label": "Preparing"})
                try:
                    res = core.prepare_copy(
                        d["folder"], old, r["name"], to_image(r.get("logo")) or None,
                        log=lambda t, tag="info": None if t.startswith("✓") else self._log(t, tag),
                        progress=lambda t: self._progress(prefix + t))
                    if not res["ok"]:
                        self._emit("row", {"id": r["id"], "status": "err", "label": f"{res['failed']} failed",
                                           "folder": str(res["folder"])})
                        continue
                    if pdf_too:
                        self._emit("row", {"id": r["id"], "status": "run", "label": "PDF queued"})
                        pending.append(pdf_pool.submit(make_pdf, r, res["folder"], prefix))
                    else:
                        ok[0] += 1
                        self._emit("row", {"id": r["id"], "status": "ok", "label": "Folder + ZIP", "folder": str(res["folder"])})
                except Exception as exc:
                    self._log(f"{r['name']}: {exc}", "err")
                    self._emit("row", {"id": r["id"], "status": "err", "label": "Error"})
            for future in pending:
                future.result()
            pdf_pool.shutdown()
            self._log(f"Batch finished: {ok[0]}/{len(rows)} succeeded.", "summary")
            self._emit("batch_done", {"ok": ok[0], "total": len(rows)})
            notify(self._window, "Batch finished", f"{ok[0]}/{len(rows)} copies prepared.", ok[0] == len(rows))
        return self._run(job)

    # ---- pdf ------------------------------------------------------------
    def run_pdfs(self, items):
        def job():
            for it in items:
                self._emit("pdfrow", {"id": it["id"], "status": "run", "label": "Combining"})
                try:
                    res = combine_to_pdf(it["path"], log=self._log, progress=self._progress)
                    self._log(f"PDF created: {res['output'].name} · {res['pages']} pages · {res['seconds']:.1f} s", "ok")
                    self._emit("pdfrow", {"id": it["id"], "status": "ok", "label": f"{res['pages']} pages",
                                          "output": str(res["output"])})
                except Exception as exc:
                    self._log(f"PDF error ({Path(it['path']).name}): {exc}", "err")
                    self._emit("pdfrow", {"id": it["id"], "status": "err", "label": "Error"})
            notify(self._window, "PDFs ready", f"Finished {len(items)} PDF merge job(s).")
        return self._run(job)


def notify(window, title, text, ok=True):
    """Finish sound plus a Windows notification, so a long job can run in the background."""
    try:
        import winsound
        winsound.PlaySound("SystemAsterisk" if ok else "SystemHand",
                           winsound.SND_ALIAS | winsound.SND_ASYNC)
    except Exception:
        pass
    try:
        import clr  # noqa: F401
        from System import Action
        from System.Drawing import Icon
        from System.Windows.Forms import NotifyIcon, ToolTipIcon

        def show():
            tray = NotifyIcon()
            tray.Icon = Icon(str(RESOURCE_DIR / "ui" / "app.ico"))
            tray.Text = APP_TITLE
            tray.Visible = True
            tray.ShowBalloonTip(6000, title, text, ToolTipIcon.Info if ok else ToolTipIcon.Warning)
            threading.Timer(12, lambda: window.native.Invoke(Action(tray.Dispose))).start()

        window.native.Invoke(Action(show))
    except Exception:
        pass


def set_window_icon(window):
    try:
        import clr  # noqa: F401  (pythonnet, loaded by pywebview)
        from System import Action
        from System.Drawing import Icon
        icon = Icon(str(RESOURCE_DIR / "ui" / "app.ico"))
        window.native.Invoke(Action(lambda: setattr(window.native, "Icon", icon)))
    except Exception:
        pass


def style_titlebar(window):
    set_window_icon(window)
    """Dark, colour-matched native title bar on Windows 11."""
    try:
        hwnd = window.native.Handle.ToInt32()
        dwm = ctypes.windll.dwmapi
        on = ctypes.c_int(1)
        dwm.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(on), 4)
        color = ctypes.c_int(0x00110F0E)  # COLORREF 0x00BBGGRR -> #0E0F11
        dwm.DwmSetWindowAttribute(hwnd, 35, ctypes.byref(color), 4)
    except Exception:
        pass


def window_geometry(saved, w, h):
    """Saved size/position if it still fits on the current screens, else a centred default."""
    import ctypes
    u = ctypes.windll.user32
    try:  # metrics come back in physical pixels only when the process is DPI aware
        aware = u.GetAwarenessFromDpiAwarenessContext(u.GetThreadDpiAwarenessContext())
        scale = u.GetDpiForSystem() / 96 if aware else 1
    except Exception:
        scale = 1
    vx, vy = u.GetSystemMetrics(76) / scale, u.GetSystemMetrics(77) / scale
    vw, vh = u.GetSystemMetrics(78) / scale, u.GetSystemMetrics(79) / scale
    sw, sh = u.GetSystemMetrics(0) / scale, u.GetSystemMetrics(1) / scale
    W = int(min(saved.get("w", w), vw)); H = int(min(saved.get("h", h), vh - 40))
    W = int(min(W, sw * .94)) if "w" not in saved else W
    H = int(min(H, sh * .9)) if "h" not in saved else H
    x, y = saved.get("x"), saved.get("y")
    if x is None or y is None or not (vx - W + 80 <= x <= vx + vw - 80 and vy <= y <= vy + vh - 60):
        x = y = None
    return {"width": W, "height": H, "x": x, "y": y, "maximized": bool(saved.get("max"))}


def track_window(window, settings, save):
    """Remember the normal size, position and maximized state, ignoring minimize."""
    geo = settings.setdefault("window", {})
    state = {"max": geo.get("max", False), "min": False}

    def resized(w, h):
        if not state["max"] and not state["min"] and w > 200 and h > 200:
            geo["w"], geo["h"] = w, h

    def moved(x, y):
        if not state["max"] and not state["min"] and x > -10000 and y > -10000:
            geo["x"], geo["y"] = x, y

    def maximized():
        state["max"] = True; geo["max"] = True

    def minimized():
        state["min"] = True

    def restored():
        if state["min"]:
            state["min"] = False
        else:
            state["max"] = False; geo["max"] = False

    window.events.resized += resized
    window.events.moved += moved
    window.events.maximized += maximized
    window.events.minimized += minimized
    window.events.restored += restored
    window.events.closing += lambda: save(settings)


def main():
    try:
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("DocReplacer.App")
    except Exception:
        pass
    api = Api()
    geo = window_geometry(api.settings.get("window", {}), 1240, 800)
    window = webview.create_window("DocReplacer", url=UI_FILE.as_uri(), js_api=api, **geo, min_size=(980, 660),
        background_color="#0E0F11", text_select=False,
    )
    api._window = window

    def on_drop(event):
        files = (event.get("dataTransfer") or {}).get("files") or []
        paths = [f.get("pywebviewFullPath") for f in files if f.get("pywebviewFullPath")]
        if paths:
            window.evaluate_js(f"app.onDrop({json.dumps(api.classify(paths), ensure_ascii=False)})")

    def on_loaded():
        window.dom.document.events.drop += DOMEventHandler(on_drop, True, True)

    def on_closing():
        save_settings(api.settings)

    window.events.loaded += on_loaded
    window.events.shown += lambda: style_titlebar(window)
    track_window(window, api.settings, save_settings)
    window.events.closing += on_closing
    webview.start(gui="edgechromium", private_mode=False,
                  storage_path=str(core.SETTINGS_DIR / "webview"))


if __name__ == "__main__":
    main()
