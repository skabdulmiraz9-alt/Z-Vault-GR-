"""Z-Vault (GR) — Windows ডেস্কটপ অ্যাপ (pywebview + HTML UI)।"""
import os, queue, sys, threading, traceback

import engine

VERSION = "2.0"


def res_path(*p):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, *p)


class Api:
    """JS থেকে ডাকা হয় (window.pywebview.api.*). `_` দিয়ে শুরু নামগুলো JS এ যায় না।"""

    def __init__(self):
        self._q = queue.Queue()
        self._cancel = False
        self._running = False
        self._cfg = engine.load_cfg()
        self._window = None
        self._src = None

    def set_window(self, w):
        self._window = w

    # ---- অবস্থা ----
    def get_state(self):
        return {"email": self._cfg.get("email", ""), "theme": self._cfg.get("theme", "dark"), "lang": self._cfg.get("lang", "en"),
                "history": engine.list_history(), "version": VERSION}

    def set_lang(self, lang):
        self._cfg["lang"] = "bn" if lang == "bn" else "en"
        engine.save_cfg(self._cfg)

    def set_theme(self, t):
        self._cfg["theme"] = t
        engine.save_cfg(self._cfg)

    # ---- ফাইল ----
    def pick_file(self):
        import webview
        opener = webview.FileDialog.OPEN if hasattr(webview, "FileDialog") else webview.OPEN_DIALOG
        d = self._cfg.get("dir", "")
        r = self._window.create_file_dialog(
            opener, directory=d if d and os.path.isdir(d) else "",
            file_types=("CSV or Excel (*.csv;*.xlsx;*.xls)", "All files (*.*)"))
        if not r:
            return None
        p = r[0] if isinstance(r, (list, tuple)) else r
        self._cfg["dir"] = os.path.dirname(p)
        engine.save_cfg(self._cfg)
        return p

    def open_file(self, p):
        if p and os.path.isfile(p) and p.lower().endswith((".xlsx", ".csv")):
            engine.open_path(p)

    def open_folder(self, p):
        d = os.path.dirname(p) if p else ""
        if d and os.path.isdir(d):
            engine.open_path(d)

    # ---- কাজ ----
    def start(self, path, email, password):
        if self._running:
            return {"ok": False, "msg": "A report is already running"}
        if not path or not os.path.isfile(path):
            return {"ok": False, "msg": "File not found"}
        if not email or not password:
            return {"ok": False, "msg": "Enter email and password"}
        self._cfg["email"] = email
        engine.save_cfg(self._cfg)
        self._cancel, self._running, self._src = False, True, path
        threading.Thread(target=self._work, args=(path, email, password), daemon=True).start()
        return {"ok": True}

    def cancel(self):
        self._cancel = True

    def _work(self, path, email, password):
        try:
            r = engine.run_job(path, email, password,
                               lambda m: self._q.put({"k": "log", "v": m}),
                               lambda i, n: self._q.put({"k": "prog", "v": [i, n]}),
                               lambda: self._cancel)
            payload = engine.to_payload(r, path)
            payload["hid"] = engine.save_history(payload)
            self._q.put({"k": "done", "v": payload})
        except Exception as e:
            self._q.put({"k": "log", "v": traceback.format_exc()})
            self._q.put({"k": "err", "v": str(e)})
        finally:
            self._running = False

    def poll(self):
        out = []
        try:
            while True:
                out.append(self._q.get_nowait())
        except queue.Empty:
            pass
        return out

    # ---- ইতিহাস ----
    def history(self):
        return engine.list_history()

    def history_get(self, hid):
        try:
            return engine.get_history(hid)
        except Exception:
            return None

    def history_delete(self, hid):
        engine.delete_history(hid)
        return engine.list_history()


def webview2_ok():
    """Windows এ Edge WebView2 আছে কি না দেখে (Win10/11 এ সাধারণত থাকে)।"""
    if not sys.platform.startswith("win"):
        return True
    try:
        import winreg
        guid = r"SOFTWARE\WOW6432Node\Microsoft\EdgeUpdate\Clients\{F3017226-FE2A-4295-8BDF-00C3A9A7E4C5}"
        for root, key in ((winreg.HKEY_LOCAL_MACHINE, guid), (winreg.HKEY_CURRENT_USER,
                          guid.replace("WOW6432Node\\", ""))):
            try:
                winreg.CloseKey(winreg.OpenKey(root, key))
                return True
            except OSError:
                pass
        return False
    except Exception:
        return True


def fatal(msg):
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, msg, "Z-Vault (GR)", 0x10)
    except Exception:
        print(msg)


def main():
    if not webview2_ok():
        fatal("This app needs Microsoft Edge WebView2.\n\n"
              "Download: https://go.microsoft.com/fwlink/p/?LinkId=2124703\n"
              "Install it, then open the app again.")
        return
    if sys.platform.startswith("win"):
        try:  # own taskbar identity so Windows shows our icon
            import ctypes
            ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ZVault.GR.Desktop")
        except Exception:
            pass
    import webview
    api = Api()
    w = webview.create_window("Z-Vault (GR)", res_path("web", "index.html"), js_api=api,
                              width=1366, height=860, min_size=(960, 640), background_color="#09090D")
    api.set_window(w)

    def set_icon():  # taskbar / title-bar icon = GR monogram (the exe/shortcut keeps the full logo)
        if not sys.platform.startswith("win"):
            return
        try:
            import ctypes
            from ctypes import wintypes
            u = ctypes.windll.user32
            u.FindWindowW.restype = wintypes.HWND
            u.LoadImageW.restype = wintypes.HANDLE
            u.LoadImageW.argtypes = [wintypes.HINSTANCE, wintypes.LPCWSTR, wintypes.UINT, ctypes.c_int, ctypes.c_int, wintypes.UINT]
            u.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
            hwnd = u.FindWindowW(None, "Z-Vault (GR)")
            ico = res_path("assets", "taskbar.ico")
            if hwnd and os.path.isfile(ico):
                for which, metric in ((1, 11), (0, 49)):  # ICON_BIG/SM_CXICON, ICON_SMALL/SM_CXSMICON
                    sz = u.GetSystemMetrics(metric)
                    h = u.LoadImageW(None, ico, 1, sz, sz, 0x10)
                    if h:
                        u.SendMessageW(hwnd, 0x80, which, h)
        except Exception:
            traceback.print_exc()

    def setup_drop():  # ফাইল টেনে ছেড়ে দেওয়া (সম্ভব না হলে চুপচাপ বাদ, "বাছুন" বাটন আছে)
        try:
            from webview.dom import DOMEventHandler
            import json

            def on_drop(e):
                files = (e.get("dataTransfer") or {}).get("files") or []
                p = files[0].get("pywebviewFullPath") if files else None
                if p:
                    w.evaluate_js("window.onFileDropped(%s)" % json.dumps(p))
            w.dom.document.events.drop += DOMEventHandler(on_drop, True, True)
        except Exception:
            traceback.print_exc()
    w.events.loaded += setup_drop
    w.events.loaded += set_icon
    try:
        webview.start(gui="edgechromium" if sys.platform.startswith("win") else None)
    except Exception as e:
        fatal("The app could not start:\n" + str(e))


if __name__ == "__main__":
    main()
