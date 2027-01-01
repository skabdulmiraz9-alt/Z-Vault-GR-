"""Z-Vault (GR) — মূল ইঞ্জিন (GUI ছাড়া): কনফিগ, হিসাব চালানো, ফলাফল JSON আকারে।"""
import json
import pandas as pd, os, subprocess, sys, time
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


def _label(df, wall):
    """Puts the offerwall name in front of every offer: 'GemiAd - Novig (...)'."""
    w = (wall or "").strip()
    if w:
        df["offer"] = df["offer"].map(lambda o: o if o.lower().startswith(w.lower() + " -") else (w + " - " + o if o else w))
    return df


def _as_list(x):
    """Accepts a path, or a list of paths / (path, wall) / {path, wall}; returns [(path, wall)]."""
    if not x:
        return []
    if isinstance(x, str):
        return [(x, "")]
    out = []
    for i in x:
        if isinstance(i, str):
            out.append((i, ""))
        elif isinstance(i, dict):
            out.append((i.get("path", ""), i.get("wall", "")))
        else:
            out.append((i[0], i[1] if len(i) > 1 else ""))
    return out


def run_job(path, email, password, log, progress, cancelled, delay=0.05, client_factory=AdminClient, pct=0.0, reject_path=None, admin_url=None):
    """মূল কাজ। path / reject_path: একটি ফাইল অথবা [(ফাইল, offerwall)] তালিকা। dict ফেরত দেয়।"""
    mains, rejs = _as_list(path), _as_list(reject_path)
    frames, keep = [], None
    for k, (pth, wall) in enumerate(mains, 1):
        log(f"Reading file {k}/{len(mains)}{' (' + wall + ')' if wall else ''}...")
        d = _label(load_file(pth), wall)
        if keep is None:
            keep = dict(d.attrs)
        frames.append(d)
    for k, (pth, wall) in enumerate(rejs, 1):
        log(f"Reading reject file {k}/{len(rejs)}{' (' + wall + ')' if wall else ''}...")
        rd = _label(load_file(pth), wall)
        rd["points"] = -rd["points"].abs()
        rd["usd"] = -rd["usd"].abs()
        rd["status"] = rd["status"].where(rd["status"] != "", "rejected")
        log(f"{len(rd)} rows from the reject file added.")
        frames.append(rd)
    if len({bool(f.attrs.get("has_points")) for f in frames}) > 1:
        # some offerwalls give Points, some give dollars: bring everything to dollars (1000 points = $1)
        log("Files use different units - converting Points to dollars (1000 points = $1).")
        for f in frames:
            if f.attrs.get("has_points"):
                f["usd"] = f["points"] / 1000.0
                f["points"] = f["usd"]
                f.attrs["has_points"] = False
    df = pd.concat(frames, ignore_index=True)
    df.attrs["has_points"] = bool(frames[0].attrs.get("has_points"))
    ids = sorted(df["user"].unique(), key=int)
    log(f"{len(df)} rows, {len(ids)} users found.")
    log("Logging in to admin...")
    c = client_factory(email, password, admin_url)
    c.login()
    log("Login OK ✔ - looking up names...")
    names = {}
    import threading
    from concurrent.futures import ThreadPoolExecutor
    lock, done = threading.Lock(), [0]

    def look(uid):
        if cancelled():
            return uid, None
        n = c.get_name(uid)
        time.sleep(delay)
        with lock:
            done[0] += 1
            progress(done[0], len(ids))
            if not n:
                log(f"⚠ Name not found for ID {uid}")
        return uid, n

    workers = 1 if delay >= 1 else 4        # several lookups at the same time = much faster
    with ThreadPoolExecutor(max_workers=workers) as ex:
        for uid, n in ex.map(look, ids):
            names[uid] = n
    if cancelled():
        raise RuntimeError("Cancelled")
    summary, detail, offers, rows, rejected = aggregate(df, names)
    if not df.attrs.get("has_points", True):
        log("ℹ No Reward/Points column in the file, so Payout (USD) was used.")
    log("✔ Report ready")
    return {"summary": summary, "detail": detail, "offers": offers, "rows_df": rows, "df": df, "unit": unit(df), "pct": pct}


def _flabel(x):
    L = [os.path.basename(p) for p, _ in _as_list(x)]
    return "" if not L else (L[0] if len(L) == 1 else "%s +%d" % (L[0], len(L) - 1))


def to_payload(r, src, rsrc=None, rate=0.0):
    """run_job result -> JSON-friendly dict (UI, history and Excel export all use it).
    pct = admin share in percent. admin = gross * pct/100; net = what the user receives."""
    pct = max(0.0, min(100.0, float(r.get("pct") or 0)))
    k = pct / 100.0
    s, d, o = r["summary"], r["detail"], r["offers"]
    e, rj, n = pick_cols(s)
    rows = []
    for a, i, c, kk, x, y, z in zip(s["Name"], s["User IDs"], s["Conversions"], s["Rejected Count"], s[e], s[rj], s[n]):
        z = float(z)
        rows.append(dict(name=str(a), ids=str(i), conv=int(c), rejc=int(kk), earned=float(x), rej=float(y),
                         gross=z, admin=z * k, net=z - z * k))
    de, dr, dn = pick_cols(d)
    off = {}
    for nm, of, cnt, x, y, z in zip(d["Name"], d["Offer"], d["Count"], d[de], d[dr], d[dn]):
        z = float(z)
        off.setdefault(str(nm), []).append(dict(offer=str(of), count=int(cnt), earned=float(x), rej=float(y),
                                                gross=z, admin=z * k, net=z - z * k))
    oe, orj, on = pick_cols(o)
    otot = [dict(offer=str(a), count=int(c), net=float(z)) for a, c, z in zip(o["Offer"], o["Count"], o[on])]
    vcol = r["unit"]
    lines = {}
    rdf = r["rows_df"]
    ex = r["df"].loc[rdf.index]
    for nm, uid, of, v, st, tm, ip, cc in zip(rdf["Name"], rdf["User ID"], rdf["Offer"], rdf[vcol], rdf["Credit Status"],
                                              ex["time"], ex["ip"], ex["country"]):
        lines.setdefault(str(nm), []).append([str(uid), str(of), float(v), "" if st is None else str(st), tm, ip, cc])
    missing = sum(len(x["ids"].split(",")) for x in rows if x["name"].startswith("⚠"))
    return {
        "unit": r["unit"], "file": _flabel(src), "rfile": _flabel(rsrc), "pct": pct, "rate": float(rate or 0),
        "walls": sorted({w for _, w in _as_list(src) + _as_list(rsrc) if w}),
        "date": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "totals": dict(names=len([x for x in rows if not x["name"].startswith("⚠")]),
                       conv=sum(x["conv"] for x in rows), earned=sum(x["earned"] for x in rows),
                       rej=sum(x["rej"] for x in rows), gross=sum(x["gross"] for x in rows),
                       admin=sum(x["admin"] for x in rows), net=sum(x["net"] for x in rows),
                       rows=int(len(r["df"])), missing=missing),
        "rows": rows, "offers": off, "offer_totals": otot[:12], "lines": lines,
    }


def save_history(payload):
    """ফলাফল ফাইলে সেভ করে, ইতিহাস-আইডি ফেরত দেয়।"""
    hid = datetime.now().strftime("%Y%m%d-%H%M%S")
    payload["hid"] = hid
    json.dump(payload, open(os.path.join(HIST_DIR, hid + ".json"), "w", encoding="utf-8"), ensure_ascii=False)
    return hid


def list_history(limit=50):
    items = []
    for f in sorted(os.listdir(HIST_DIR), reverse=True)[:limit]:
        if not f.endswith(".json"):
            continue
        try:
            p = json.load(open(os.path.join(HIST_DIR, f), encoding="utf-8"))
            items.append(dict(id=f[:-5], file=p["file"], date=p["date"], unit=p["unit"], pct=p.get("pct", 0),
                              names=p["totals"]["names"], net=p["totals"]["net"], admin=p["totals"].get("admin", 0)))
        except Exception:
            pass
    return items


def write_history(p):
    """Saves a (changed) report back to its own history file."""
    safe = "".join(ch for ch in p["hid"] if ch.isalnum() or ch == "-")
    json.dump(p, open(os.path.join(HIST_DIR, safe + ".json"), "w", encoding="utf-8"), ensure_ascii=False)


def get_history(hid):
    safe = "".join(ch for ch in hid if ch.isalnum() or ch == "-")
    p = json.load(open(os.path.join(HIST_DIR, safe + ".json"), encoding="utf-8"))
    p["hid"] = safe
    p.setdefault("pct", 0)
    for x in p["rows"]:  # reports made before the admin-share feature
        x.setdefault("gross", x["net"]); x.setdefault("admin", 0.0)
    for lst in p["offers"].values():
        for x in lst:
            x.setdefault("gross", x["net"]); x.setdefault("admin", 0.0)
    t = p["totals"]
    t.setdefault("gross", t["net"]); t.setdefault("admin", 0.0)
    p.setdefault("lines", {})
    return p


def delete_history(hid):
    safe = "".join(ch for ch in hid if ch.isalnum() or ch == "-")
    try:
        os.remove(os.path.join(HIST_DIR, safe + ".json"))
    except OSError:
        pass
