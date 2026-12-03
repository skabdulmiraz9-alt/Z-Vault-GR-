"""Z-Vault (GR) — মূল ইঞ্জিন (GUI ছাড়া): কনফিগ, হিসাব চালানো, ফলাফল JSON আকারে।"""
import json, os, subprocess, sys, time
from datetime import datetime

APP_DIR = os.path.join(os.path.expanduser("~"), ".genz_hisab")
HIST_DIR = os.path.join(APP_DIR, "history")
os.makedirs(HIST_DIR, exist_ok=True)
os.environ.setdefault("DEBUG_DIR", os.path.join(APP_DIR, "debug"))

from core import load_file, aggregate, write_report, unit
from admin_client import AdminClient

CFG = os.path.join(APP_DIR, "config.json")


def load_cfg():
    try:
        return json.load(open(CFG, encoding="utf-8"))
    except Exception:
        return {}


def save_cfg(d):
    try:
        json.dump(d, open(CFG, "w", encoding="utf-8"), ensure_ascii=False)
    except Exception:
        pass


def open_path(p):
    try:
        if sys.platform.startswith("win"):
            os.startfile(p)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", p])
        else:
            subprocess.Popen(["xdg-open", p])
    except Exception:
        pass


def pick_cols(t):
    """যেকোনো রিপোর্ট টেবিল থেকে Earned / Rejected / Net কলামের নাম বের করে।"""
    cols = list(t.columns)
    earned = next(c for c in cols if c.startswith("Earned"))
    rej = next(c for c in cols if c.startswith("Rejected") and "Count" not in c)
    net = "Net Points" if "Net Points" in cols else next(c for c in cols if c.startswith("Net"))
    return earned, rej, net


def run_job(path, email, password, log, progress, cancelled, delay=0.3, client_factory=AdminClient):
    """মূল কাজ। dict ফেরত দেয়: out, summary, detail, offers, df, unit।"""
    log("ফাইল পড়ছি...")
    df = load_file(path)
    ids = sorted(df["user"].unique(), key=int)
    log(f"{len(df)} টি সারি, {len(ids)} জন ইউজার পাওয়া গেছে।")
    log("Admin এ লগইন করছি...")
    c = client_factory(email, password)
    c.login()
    log("লগইন সফল ✔ — নাম খুঁজছি...")
    names = {}
    for i, uid in enumerate(ids, 1):
        if cancelled():
            raise RuntimeError("বাতিল করা হয়েছে")
        names[uid] = c.get_name(uid)
        progress(i, len(ids))
        if not names[uid]:
            log(f"⚠ ID {uid} এর নাম পাওয়া যায়নি")
        time.sleep(delay)
    summary, detail, offers, rows, rejected = aggregate(df, names)
    out = os.path.join(os.path.dirname(os.path.abspath(path)),
                       "hisab_" + os.path.splitext(os.path.basename(path))[0] + ".xlsx")
    write_report(out, summary, detail, offers, rows, rejected)
    if not df.attrs.get("has_points", True):
        log("ℹ ফাইলে Reward/Points কলাম নেই, তাই Payout (USD) দিয়ে হিসাব করা হয়েছে।")
    log(f"✔ Excel তৈরি: {out}")
    return {"out": out, "summary": summary, "detail": detail, "offers": offers, "df": df, "unit": unit(df)}


def to_payload(r, src):
    """run_job এর ফলাফল → JSON-সামঞ্জস্যপূর্ণ dict (UI ও ইতিহাসের জন্য)।"""
    s, d, o = r["summary"], r["detail"], r["offers"]
    e, rj, n = pick_cols(s)
    rows = [dict(name=str(a), ids=str(i), conv=int(c), rejc=int(k), earned=float(x), rej=float(y), net=float(z))
            for a, i, c, k, x, y, z in zip(s["Name"], s["User IDs"], s["Conversions"], s["Rejected Count"],
                                          s[e], s[rj], s[n])]
    de, dr, dn = pick_cols(d)
    off = {}
    for nm, of, cnt, x, y, z in zip(d["Name"], d["Offer"], d["Count"], d[de], d[dr], d[dn]):
        off.setdefault(str(nm), []).append(dict(offer=str(of), count=int(cnt), earned=float(x), rej=float(y), net=float(z)))
    oe, orj, on = pick_cols(o)
    otot = [dict(offer=str(a), count=int(c), net=float(z)) for a, c, z in zip(o["Offer"], o["Count"], o[on])]
    missing = sum(len(x["ids"].split(",")) for x in rows if x["name"].startswith("⚠"))
    return {
        "unit": r["unit"], "file": os.path.basename(src), "out": r["out"],
        "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "totals": dict(names=len([x for x in rows if not x["name"].startswith("⚠")]),
                       conv=sum(x["conv"] for x in rows), earned=sum(x["earned"] for x in rows),
                       rej=sum(x["rej"] for x in rows), net=sum(x["net"] for x in rows),
                       rows=int(len(r["df"])), missing=missing),
        "rows": rows, "offers": off, "offer_totals": otot[:12],
    }


def save_history(payload):
    """ফলাফল ফাইলে সেভ করে, ইতিহাস-আইডি ফেরত দেয়।"""
    hid = datetime.now().strftime("%Y%m%d-%H%M%S")
    json.dump(payload, open(os.path.join(HIST_DIR, hid + ".json"), "w", encoding="utf-8"), ensure_ascii=False)
    return hid


def list_history(limit=50):
    items = []
    for f in sorted(os.listdir(HIST_DIR), reverse=True)[:limit]:
        if not f.endswith(".json"):
            continue
        try:
            p = json.load(open(os.path.join(HIST_DIR, f), encoding="utf-8"))
            items.append(dict(id=f[:-5], file=p["file"], date=p["date"], unit=p["unit"], out=p["out"],
                              names=p["totals"]["names"], net=p["totals"]["net"]))
        except Exception:
            pass
    return items


def get_history(hid):
    safe = "".join(ch for ch in hid if ch.isalnum() or ch == "-")
    return json.load(open(os.path.join(HIST_DIR, safe + ".json"), encoding="utf-8"))


def delete_history(hid):
    safe = "".join(ch for ch in hid if ch.isalnum() or ch == "-")
    try:
        os.remove(os.path.join(HIST_DIR, safe + ".json"))
    except OSError:
        pass
