"""Z-Vault (GR) — Windows ডেস্কটপ অ্যাপ (pywebview + HTML UI)।"""
import os, queue, sys, threading, time, traceback

import engine
import merge
import charges
import chargeback

def _read_asset(name, default=""):
    for base in (res_path("assets"), os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")):
        try:
            return open(os.path.join(base, name), encoding="utf-8").read().strip() or default
        except OSError:
            pass
    return default




def res_path(*p):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, *p)


VERSION = _read_asset("version.txt", "2.0.0")
UPDATE_REPO = _read_asset("repo.txt", "")   # "owner/repo", written by the GitHub build


def _vt(v):
    out = []
    for x in str(v).lstrip("vV").split("."):
        try:
            out.append(int(x))
        except ValueError:
            out.append(0)
    return tuple(out + [0] * (4 - len(out)))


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
        return {"email": self._cfg.get("email", ""), "url": self._cfg.get("url", ""), "theme": self._cfg.get("theme", "dark"), "lang": self._cfg.get("lang", "en"), "sb": bool(self._cfg.get("sb", False)), "pct": self._cfg.get("pct", ""), "rate": self._cfg.get("rate", ""),
                "pro": bool(self._cfg.get("pro", False)), "anim": bool(self._cfg.get("anim", True)), "sound": bool(self._cfg.get("sound", True)), "notify": bool(self._cfg.get("notify", True)),
                "zoom": self._cfg.get("zoom", 100), "guide": bool(self._cfg.get("guide", False)),
                "history": engine.list_history(), "version": VERSION}

    def set_sidebar(self, v):
        self._cfg["sb"] = bool(v)
        engine.save_cfg(self._cfg)

    def set_lang(self, lang):
        self._cfg["lang"] = "bn" if lang == "bn" else "en"
        engine.save_cfg(self._cfg)

    def set_pref(self, key, val):
        """Saves one app setting (animation, sound, notification, text size, guide seen)."""
        if key in ("anim", "sound", "notify", "guide", "pro"):
            self._cfg[key] = bool(val)
        elif key == "zoom":
            try:
                self._cfg[key] = max(50, min(100, int(float(val))))
            except (TypeError, ValueError):
                return False
        else:
            return False
        engine.save_cfg(self._cfg)
        return True

    # ---- updates (GitHub Releases) ----
    def check_update(self):
        """Asks GitHub for the newest release. Never raises; returns {ok, available, version, notes, url, size}.
        1) the API (cache-busted, 2 tries)  2) fallback: the public 'releases/latest' redirect (no rate limit)."""
        if not UPDATE_REPO:
            return {"ok": False, "available": False, "version": VERSION, "why": "no-repo"}
        import json as _j, re as _re
        import urllib.request, urllib.error
        hdr = {"Accept": "application/vnd.github+json", "User-Agent": "ZVault-GR", "Cache-Control": "no-cache", "Pragma": "no-cache"}
        up_to_date = {"ok": True, "available": False, "version": VERSION, "current": VERSION}
        why = ""
        for attempt in range(2):
            try:
                req = urllib.request.Request(
                    "https://api.github.com/repos/%s/releases?per_page=30&_=%d" % (UPDATE_REPO, int(time.time())), headers=hdr)
                with urllib.request.urlopen(req, timeout=12) as r:
                    rels = _j.loads(r.read().decode("utf-8"))
                best = None  # newest by VERSION NUMBER among releases that have an installer
                for rel in rels:
                    if rel.get("draft") or rel.get("prerelease"):
                        continue
                    asset = next((a for a in rel.get("assets", []) if a.get("name", "").lower().endswith(".exe")), None)
                    if not asset:
                        continue
                    v = _vt(rel.get("tag_name", ""))
                    if best is None or v > best[0]:
                        best = (v, rel, asset)
                if best is None:
                    return up_to_date
                _, rel, asset = best
                ver = str(rel.get("tag_name", "")).lstrip("vV")
                new = _vt(ver) > _vt(VERSION)
                self._upd = asset["browser_download_url"]
                return {"ok": True, "available": new, "version": ver or VERSION, "current": VERSION,
                        "notes": (rel.get("body") or "").strip()[:1200], "size": asset.get("size", 0),
                        "url": self._upd if new else None}
            except urllib.error.HTTPError as he:
                if he.code == 404:  # no releases at all yet
                    return up_to_date
                why = "HTTP %s" % he.code
            except Exception as e:
                why = str(e)[:120]
            time.sleep(1.2)
        try:  # fallback: github.com redirect, not limited like the API
            class _NoRedir(urllib.request.HTTPRedirectHandler):
                def redirect_request(self, *a, **k):
                    return None
            op = urllib.request.build_opener(_NoRedir)
            loc = ""
            try:
                op.open(urllib.request.Request("https://github.com/%s/releases/latest?_=%d" % (UPDATE_REPO, int(time.time())),
                                               headers={"User-Agent": "ZVault-GR"}), timeout=12)
            except urllib.error.HTTPError as he:
                loc = he.headers.get("Location", "") if he.code in (301, 302, 303, 307, 308) else ""
            m = _re.search(r"/releases/tag/v?([0-9][0-9.]*)", loc)
            if not m:
                return {"ok": False, "available": False, "version": VERSION, "why": why or "no-release-info"}
            ver = m.group(1)
            new = _vt(ver) > _vt(VERSION)
            self._upd = "https://github.com/%s/releases/download/v%s/ZVault-GR-Setup.exe" % (UPDATE_REPO, ver)
            return {"ok": True, "available": new, "version": ver, "current": VERSION, "notes": "", "size": 0,
                    "url": self._upd if new else None}
        except Exception as e:
            return {"ok": False, "available": False, "version": VERSION, "why": (why or str(e))[:160]}

    def install_update(self, url=None):
        """Downloads the new installer (progress -> poll() as {k:'upd'}), runs it silently, then closes the app."""
        url = url or getattr(self, "_upd", None)
        if not url or not url.startswith("https://"):
            return {"ok": False, "msg": "No update link"}
        threading.Thread(target=self._do_update, args=(url,), daemon=True).start()
        return {"ok": True}

    def _do_update(self, url):
        try:
            import tempfile
            import urllib.request
            dest = os.path.join(tempfile.gettempdir(), "ZVault-GR-Setup.exe")
            req = urllib.request.Request(url, headers={"User-Agent": "ZVault-GR"})
            with urllib.request.urlopen(req, timeout=30) as r, open(dest, "wb") as f:
                total = int(r.headers.get("Content-Length") or 0)
                got = 0
                while True:
                    b = r.read(65536)
                    if not b:
                        break
                    f.write(b)
                    got += len(b)
                    self._q.put({"k": "upd", "v": {"got": got, "total": total}})
            self._q.put({"k": "upd", "v": {"got": 1, "total": 1, "done": True}})
            import subprocess
            time.sleep(0.8)
            subprocess.Popen([dest, "/SILENT", "/CLOSEAPPLICATIONS", "/RESTARTAPPLICATIONS"],
                             creationflags=0x00000008 if sys.platform.startswith("win") else 0)
            time.sleep(0.4)
            os._exit(0)
        except Exception as e:
            self._q.put({"k": "upd", "v": {"err": str(e)[:160]}})

    def notify(self, title, msg):
        """Windows toast notification (best effort; silently ignored elsewhere)."""
        if not sys.platform.startswith("win"):
            return False
        try:
            import subprocess
            t = str(title).replace("'", "''")[:80]
            m = str(msg).replace("'", "''")[:200]
            img = "file:///" + res_path("web", "logo.png").replace("\\", "/")
            ps = (
                "[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType = WindowsRuntime] | Out-Null;"
                "$x = [Windows.UI.Notifications.ToastNotificationManager]::GetTemplateContent([Windows.UI.Notifications.ToastTemplateType]::ToastImageAndText02);"
                "$x.GetElementsByTagName('image').Item(0).SetAttribute('src', '%s');"
                "$n = $x.GetElementsByTagName('text');"
                "$n.Item(0).AppendChild($x.CreateTextNode('%s')) | Out-Null;"
                "$n.Item(1).AppendChild($x.CreateTextNode('%s')) | Out-Null;"
                "$a = '{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\\WindowsPowerShell\\v1.0\\powershell.exe';"
                "[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier($a).Show([Windows.UI.Notifications.ToastNotification]::new($x))"
            ) % (img, t, m)
            subprocess.Popen(["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps],
                             creationflags=0x08000000)
            return True
        except Exception:
            return False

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

    def pick_files(self):
        """Choose one or many files at once; returns a list of paths."""
        import webview
        opener = webview.FileDialog.OPEN if hasattr(webview, "FileDialog") else webview.OPEN_DIALOG
        d = self._cfg.get("dir", "")
        r = self._window.create_file_dialog(
            opener, directory=d if d and os.path.isdir(d) else "", allow_multiple=True,
            file_types=("CSV or Excel (*.csv;*.xlsx;*.xls)", "All files (*.*)"))
        if not r:
            return []
        r = list(r) if isinstance(r, (list, tuple)) else [r]
        self._cfg["dir"] = os.path.dirname(r[0])
        engine.save_cfg(self._cfg)
        return r

    # ---- export (nothing is saved to disk until the user clicks Download) ----
    def _dlg(self, kind):
        import webview
        fd = getattr(webview, "FileDialog", None)
        return {"save": getattr(fd, "SAVE", None) or getattr(webview, "SAVE_DIALOG", None),
                "folder": getattr(fd, "FOLDER", None) or getattr(webview, "FOLDER_DIALOG", None)}[kind]

    def _save_dir(self):
        d = self._cfg.get("save_dir", "")
        return d if d and os.path.isdir(d) else os.path.join(os.path.expanduser("~"), "Downloads")

    def _ask_save(self, default):
        r = self._window.create_file_dialog(self._dlg("save"), directory=self._save_dir(), save_filename=default,
                                            file_types=("Excel (*.xlsx)",))
        if not r:
            return None
        p = r[0] if isinstance(r, (list, tuple)) else r
        if not p.lower().endswith(".xlsx"):
            p += ".xlsx"
        self._cfg["save_dir"] = os.path.dirname(p)
        engine.save_cfg(self._cfg)
        return p

    def export_main(self, hid):
        try:
            import export
            p = engine.get_history(hid)
            stem = os.path.splitext(p["file"])[0]
            path = self._ask_save("Z-Vault_Report_%s.xlsx" % export.safe_name(stem))
            if not path:
                return {"ok": False, "cancel": True}
            export.build_main(p, path)
            return {"ok": True, "path": path}
        except Exception as e:
            traceback.print_exc()
            return {"ok": False, "msg": str(e)}

    def export_admin(self, hid):
        try:
            import export
            p = engine.get_history(hid)
            stem = os.path.splitext(p["file"])[0]
            path = self._ask_save("Z-Vault_Admin_%s.xlsx" % export.safe_name(stem))
            if not path:
                return {"ok": False, "cancel": True}
            export.build_admin(p, path)
            return {"ok": True, "path": path}
        except Exception as e:
            traceback.print_exc()
            return {"ok": False, "msg": str(e)}

    def export_user(self, hid, name):
        try:
            import export
            p = engine.get_history(hid)
            path = self._ask_save(export.user_filename(p, name))
            if not path:
                return {"ok": False, "cancel": True}
            export.build_user(p, name, path)
            return {"ok": True, "path": path}
        except Exception as e:
            traceback.print_exc()
            return {"ok": False, "msg": str(e)}

    def export_all_users(self, hid):
        try:
            import export
            p = engine.get_history(hid)
            r = self._window.create_file_dialog(self._dlg("folder"), directory=self._save_dir())
            if not r:
                return {"ok": False, "cancel": True}
            d = r[0] if isinstance(r, (list, tuple)) else r
            self._cfg["save_dir"] = d
            engine.save_cfg(self._cfg)
            n = 0
            for x in p["rows"]:
                if x["name"].startswith("\u26a0"):
                    continue
                export.build_user(p, x["name"], os.path.join(d, export.user_filename(p, x["name"])))
                n += 1
            return {"ok": True, "path": d, "n": n}
        except Exception as e:
            traceback.print_exc()
            return {"ok": False, "msg": str(e)}

    def open_telegram(self):
        """Opens the developer's Telegram (fixed address, nothing else can be opened from the UI)."""
        import webbrowser
        webbrowser.open("https://t.me/urjarif7")
        return True

    def show_in_folder(self, p):
        if p and os.path.exists(p):
            d = p if os.path.isdir(p) else os.path.dirname(p)
            engine.open_path(d)

    # ---- কাজ ----
    def start(self, files, email, password, pct=0, rfiles=None, url="", rate=0):
        """files / rfiles: [{path, wall}]. rate = taka per 1 USD (used in the user files)."""
        if self._running:
            return {"ok": False, "msg": "A report is already running"}
        files = [(f.get("path"), (f.get("wall") or "").strip()) for f in (files or [])]
        rfiles = [(f.get("path"), (f.get("wall") or "").strip()) for f in (rfiles or [])]
        if not files:
            return {"ok": False, "msg": "Add at least one file"}
        for p_, w_ in files + rfiles:
            if not p_ or not os.path.isfile(p_):
                return {"ok": False, "msg": "File not found: %s" % os.path.basename(str(p_ or ""))}
            if not w_:
                return {"ok": False, "msg": "Write the offerwall name next to every file"}
        if not email or not password:
            return {"ok": False, "msg": "Enter email and password"}
        try:
            from admin_client import normalize_url, AdminError
            url = normalize_url(url)
        except AdminError as e:
            return {"ok": False, "msg": str(e)}
        try:
            pct = float(str(pct).replace(",", ".") or 0)
        except ValueError:
            return {"ok": False, "msg": "Admin share must be a number between 0 and 100"}
        if not 0 <= pct <= 100:
            return {"ok": False, "msg": "Admin share must be a number between 0 and 100"}
        try:
            rate = float(str(rate).replace(",", ".") or 0)
        except ValueError:
            rate = -1
        if rate <= 0:
            return {"ok": False, "msg": "Enter the dollar rate (taka per $1)"}
        self._cfg["email"] = email
        self._cfg["url"] = url
        self._cfg["pct"] = pct
        self._cfg["rate"] = rate
        engine.save_cfg(self._cfg)
        self._cancel, self._running, self._src = False, True, files[0][0]
        threading.Thread(target=self._work, args=(files, email, password, pct, rfiles, url, rate), daemon=True).start()
        return {"ok": True}

    def cancel(self):
        self._cancel = True

    def _work(self, path, email, password, pct=0.0, rpath=None, url="", rate=0.0):
        try:
            r = engine.run_job(path, email, password,
                               lambda m: self._q.put({"k": "log", "v": m}),
                               lambda i, n: self._q.put({"k": "prog", "v": [i, n]}),
                               lambda: self._cancel, pct=pct, reject_path=rpath, admin_url=url)
            payload = engine.to_payload(r, path, rpath, rate)
            merge.apply_groups(payload, self._cfg.get("merges", []))   # names you merged before are merged again automatically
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
    # ---- merging several accounts of one person ----
    def merge_suggestions(self, hid):
        """Possible same-person accounts in a report (similar names / same IP). Suggestions only."""
        try:
            p = engine.get_history(hid)
            return merge.suggest(p, self._cfg.get("merges", []), self._cfg.get("merge_ignored", []))
        except Exception:
            return []

    def merge_names(self, hid, names):
        """Merges the given names inside report `hid` and remembers the group for every future report."""
        try:
            p = engine.get_history(hid)
            main = merge.merge_into(p, names)
            if not main:
                return {"ok": False, "msg": "Select at least two names"}
            self._cfg["merges"] = merge.add_group(self._cfg.get("merges", []), names)
            engine.save_cfg(self._cfg)
            engine.write_history(p)
            return {"ok": True, "payload": p, "main": main}
        except Exception as e:
            return {"ok": False, "msg": str(e)[:120]}

    def merge_ignore(self, key):
        ig = list(self._cfg.get("merge_ignored", []))
        if key not in ig:
            ig.append(key)
        self._cfg["merge_ignored"] = ig
        engine.save_cfg(self._cfg)
        return True

    def set_charges(self, hid, name, lst):
        """Saves the charges (reason + dollars) of one person in this report; returns the updated report."""
        try:
            p = engine.get_history(hid)
            if not charges.set_charges(p, name, lst):
                return {"ok": False, "msg": "Name not found"}
            engine.write_history(p)
            return {"ok": True, "payload": p}
        except Exception as e:
            return {"ok": False, "msg": str(e)[:120]}

    def cb_lines(self, hid, name):
        """Approved lines of one person (for the Add Chargebacks window)."""
        try:
            return chargeback.view(engine.get_history(hid), name)
        except Exception:
            return []

    def cb_set(self, hid, name, idx, on):
        """Charge back (on=True) or undo (on=False) one approved line."""
        try:
            p = engine.get_history(hid)
            if not chargeback.toggle(p, name, int(idx), bool(on)):
                return {"ok": False, "msg": "Could not change this line"}
            charges.recalc(p)
            engine.write_history(p)
            return {"ok": True, "payload": p, "lines": chargeback.view(p, name)}
        except Exception as e:
            return {"ok": False, "msg": str(e)[:120]}

    def merge_groups(self):
        return self._cfg.get("merges", [])

    def merge_remove(self, i):
        g = list(self._cfg.get("merges", []))
        if 0 <= int(i) < len(g):
            g.pop(int(i))
        self._cfg["merges"] = g
        engine.save_cfg(self._cfg)
        return g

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
                for f in files:
                    p = f.get("pywebviewFullPath")
                    if p:
                        w.evaluate_js("window.onFileDropped(%s)" % json.dumps(p))
            w.dom.document.events.drop += DOMEventHandler(on_drop, True, True)
        except Exception:
            traceback.print_exc()
    try:  # হ্যাং/ক্র্যাশ হলে কারণ জানতে লগ: ~/.genz_hisab/crash.log
        import faulthandler
        _d = os.path.join(os.path.expanduser("~"), ".genz_hisab"); os.makedirs(_d, exist_ok=True)
        _f = open(os.path.join(_d, "crash.log"), "a"); faulthandler.enable(_f)
        faulthandler.dump_traceback_later(20, repeat=True, file=_f) if os.environ.get("ZV_HANG_DEBUG") else None
    except Exception:
        pass
    w.events.loaded += setup_drop
    w.events.loaded += set_icon
    try:
        webview.start(gui="edgechromium" if sys.platform.startswith("win") else None)
    except Exception as e:
        fatal("The app could not start:\n" + str(e))


if __name__ == "__main__":
    main()
