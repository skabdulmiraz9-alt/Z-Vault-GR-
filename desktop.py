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
        return {"email": self._cfg.get("email", ""), "theme": self._cfg.get("theme", "dark"),
                "history": engine.list_history(), "version": VERSION}

    def set_theme(self, t):
        self._cfg["theme"] = t
        engine.save_cfg(self._cfg)

    # ---- ফাইল ----
    def pick_file(self):
        import webview
        opener = webview.FileDialog.OPEN if hasattr(webview, "FileDialog") else webview.OPEN_DIALOG
        r = self._window.create_file_dialog(
            opener, directory=self._cfg.get("dir", ""),
            file_types=("CSV / Excel (*.csv;*.xlsx;*.xls)", "All files (*.*)"))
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
            return {"ok": False, "msg": "আগের কাজ চলছে"}
        if not path or not os.path.isfile(path):
            return {"ok": False, "msg": "ফাইলটি পাওয়া যায়নি"}
        if not email or not password:
            return {"ok": False, "msg": "Email ও password দিন"}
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
        fatal("এই অ্যাপ চালাতে Microsoft Edge WebView2 লাগে।\n\n"
              "ডাউনলোড: https://go.microsoft.com/fwlink/p/?LinkId=2124703\n"
              "ইনস্টল করে অ্যাপ আবার খুলুন।")
        return
    import webview
    api = Api()
    w = webview.create_window("Z-Vault (GR)", res_path("web", "index.html"), js_api=api,
                              width=1180, height=800, min_size=(940, 640), background_color="#09090D")
    api.set_window(w)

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
    try:
        webview.start(gui="edgechromium" if sys.platform.startswith("win") else None)
    except Exception as e:
        fatal("অ্যাপ চালু করা যায়নি:\n" + str(e))


if __name__ == "__main__":
    main()
