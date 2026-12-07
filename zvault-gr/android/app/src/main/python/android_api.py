"""Android glue: runs the same Z-Vault engine inside the phone app (Chaquopy)."""
import json, os

_api = None
_out = None


def init(files_dir, cache_dir):
    global _out
    os.environ["HOME"] = files_dir  # engine keeps history/config under ~/.genz_hisab
    os.environ["DEBUG_DIR"] = os.path.join(files_dir, "debug")
    _out = os.path.join(cache_dir, "exports")
    os.makedirs(_out, exist_ok=True)


def _get():
    global _api
    if _api is None:
        import desktop, export

        class MobileApi(desktop.Api):
            def _ask_save(self, default):  # no dialog on the phone: build in cache, Java copies to Downloads
                return os.path.join(_out, default)

            def export_all_users(self, hid):
                try:
                    p = __import__("engine").get_history(hid)
                    stem = export.safe_name(os.path.splitext(p["file"])[0])
                    d = os.path.join(_out, "ZVault_%s" % stem)
                    os.makedirs(d, exist_ok=True)
                    n = 0
                    for x in p["rows"]:
                        if x["name"].startswith("\u26a0"):
                            continue
                        export.build_user(p, x["name"], os.path.join(d, "ZVault_%s_%s.xlsx" % (export.safe_name(x["name"]), stem)))
                        n += 1
                    return {"ok": True, "path": d, "n": n}
                except Exception as e:
                    return {"ok": False, "msg": str(e)}

            def show_in_folder(self, p):
                return None

        _api = MobileApi()
    return _api


def call(name, args_json):
    fn = getattr(_get(), name)
    res = fn(*json.loads(args_json or "[]"))
    return json.dumps(res, default=str)
