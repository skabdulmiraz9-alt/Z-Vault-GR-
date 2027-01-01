"""ফাইল পড়া + নাম অনুযায়ী হিসাব + Excel রিপোর্ট তৈরি (বট ছাড়াও আলাদা চালানো যায়)।"""
import re
from collections import defaultdict
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

COLS = {  # কলাম নাম (ছোট হাতের, স্পেস/চিহ্ন ছাড়া) -> আমাদের নাম
    "user": ["userid", "identityid", "uid", "user", "memberid", "subid", "subid1"],
    "offer": ["offername", "offer", "offertitle", "campaignname", "campaign", "taskname", "task"],
    "points": ["reward", "points", "point", "coins"],
    "usd": ["payout", "usd", "amount", "amountusd", "payoutusd", "revenue", "earnings"],
    "status": ["creditstatus", "status"],
    "time": ["conversiontime", "conversiondate", "convertedat", "createdat", "timestamp", "datetime", "date", "time"],
    "ip": ["ip", "ipaddress"],
    "country": ["country", "countrycode"],
}
# fallback: any column whose name merely CONTAINS one of these words
FUZZY = {"usd": ("usd", "payout", "amount"), "time": ("conversionat", "convertedat", "time", "date", "created", "convers", "convert"), "ip": ("ipaddr",), "country": ("country", "geo", "region")}


def _norm(c):
    return re.sub(r"[^a-z0-9]", "", str(c).lower())


def _money(v):
    """'+$1.68', '-$0.50', '1,234.5', 0.715 -> সংখ্যা"""
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return float("nan")
    if isinstance(v, (int, float)):
        return float(v)
    t = str(v).strip()
    neg = t.startswith(("-", "\u2212", "(")) or "-$" in t
    d = re.sub(r"[^0-9.]", "", t.replace(",", ""))
    if not d or d == ".":
        return float("nan")
    return -float(d) if neg else float(d)


def _raw_rows(path):
    """ফাইলের সব সারি (header সহ) তালিকা আকারে।"""
    if path.lower().endswith((".xlsx", ".xlsm", ".xls")):
        return pd.read_excel(path, header=None, dtype=object).values.tolist()
    import csv
    with open(path, encoding="utf-8-sig", newline="") as f:
        return list(csv.reader(f))


def load_file(path):
    """CSV/XLSX পড়ে স্ট্যান্ডার্ড DataFrame ফেরত দেয়: user, offer, points, usd, status।
    হেডার যেকোনো সারিতে থাকতে পারে (যেমন প্রথম সারিতে 'Exported data' লেখা থাকলেও চলবে)।"""
    rows = _raw_rows(path)
    hdr = next((i for i, r in enumerate(rows[:25])
                if any(_norm(c) in COLS["user"] for c in r if c is not None)), None)
    if hdr is None:
        sample = [[c for c in r if c is not None and str(c) != "nan"] for r in rows[:3]]
        raise ValueError(f"User ID column not found. First rows of the file: {sample}")
    heads = [_norm(c) if c is not None else "" for c in rows[hdr]]
    body = pd.DataFrame(rows[hdr + 1:], columns=range(len(heads)))
    out = pd.DataFrame()
    for key, names in COLS.items():
        idx = next((heads.index(n) for n in names if n in heads), None)
        if idx is None and key in FUZZY:   # column named differently in this offerwall's file
            idx = next((i for i, h in enumerate(heads) if h and any(w in h for w in FUZZY[key])), None)
        if idx is None:
            if key == "offer":
                raise ValueError("Offer Name column not found.")
            out[key] = None
        else:
            out[key] = body[idx]
    for k in ("time", "ip", "country"):
        out[k] = out[k].map(lambda v: "" if v is None or (isinstance(v, float) and pd.isna(v)) else str(v).strip())
    out["time"] = out["time"].map(lambda t: re.sub(r"^(\d{4}-\d{2}-\d{2})[T ](\d{2}:\d{2}:\d{2})(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?$", r"\1 \2", t))
    def _fixdate(t):   # "Nov 29, 2026 - 11:44" -> "2026-11-29 11:44:00"
        m = re.match(r"^([A-Za-z]{3,9}) (\d{1,2}), (\d{4})\s*-\s*(\d{1,2}:\d{2})(:\d{2})?$", t)
        if not m:
            return t
        try:
            d = pd.to_datetime(f"{m.group(1)[:3]} {m.group(2)} {m.group(3)}", format="%b %d %Y")
        except Exception:
            return t
        hm = m.group(4).zfill(5)
        return f"{d:%Y-%m-%d} {hm}{m.group(5) or ':00'}"
    out["time"] = out["time"].map(_fixdate)
    out["user"] = out["user"].astype(str).str.extract(r"(\d+)")[0]
    out["offer"] = out["offer"].fillna("").astype(str).str.strip()
    out["usd"] = out["usd"].map(_money)
    out["usd"] = out["usd"].fillna(0.0)
    pts = out["points"].map(_money) if out["points"].notna().any() else None
    has_points = pts is not None and pts.notna().any()
    out["points"] = pts.fillna(0.0) if has_points else out["usd"]
    out["status"] = out["status"].fillna("").astype(str).str.lower().str.strip()
    cb = out["status"].str.contains("chargeback|reversed|reversal", na=False)   # chargeback rows come with a positive payout
    for k in ("usd", "points"):
        out.loc[cb, k] = -out.loc[cb, k].abs()
    out = out.dropna(subset=["user"]).reset_index(drop=True)
    out.attrs["has_points"] = bool(has_points)
    return out


def unit(df):
    return "Points" if df.attrs.get("has_points", True) else "USD"


def norm_name(n):
    return re.sub(r"\s+", " ", n or "").strip().title()


def aggregate(df, names):
    """names: {user_id: name or None}. নাম অনুযায়ী গ্রুপ করে।"""
    df = df.copy()
    df["name"] = df["user"].map(lambda u: norm_name(names.get(u)) or "⚠ NOT FOUND")
    df["is_reversal"] = df["points"] < 0
    by_name = []
    for name, g in df.groupby("name"):
        by_name.append({
            "Name": name,
            "User IDs": ", ".join(sorted(g["user"].unique(), key=int)),
            "Conversions": int((~g.is_reversal).sum()),
            "Rejected Count": int(g.is_reversal.sum()),
            "Earned Points": g.loc[~g.is_reversal, "points"].sum(),
            "Rejected Points": g.loc[g.is_reversal, "points"].sum(),
            "Net Points": g["points"].sum(),
            "Net USD": round(g["usd"].sum(), 2),
        })
    summary = pd.DataFrame(by_name).sort_values("Net Points", ascending=False)
    def split(keys, label_cols):
        g = df.groupby(keys)
        t = g.agg(Count=("points", "size"), Net_Points=("points", "sum"), USD=("usd", "sum")).reset_index()
        t["Earned"] = g.apply(lambda x: x.loc[~x.is_reversal, "points"].sum()).values
        t["Rejected"] = g.apply(lambda x: x.loc[x.is_reversal, "points"].sum()).values
        t["Rejected Count"] = g.apply(lambda x: int(x.is_reversal.sum())).values
        t["USD"] = t["USD"].round(2)
        t = t[label_cols + ["Count", "Earned", "Rejected", "Rejected Count", "Net_Points", "USD"]]
        return t.rename(columns={"Net_Points": "Net Points", "Earned": "Earned Points",
                                 "Rejected": "Rejected Points"})
    detail = split(["name", "offer"], ["name", "offer"]).rename(columns={"name": "Name", "offer": "Offer"})
    detail = detail.sort_values(["Name", "Net Points"], ascending=[True, False])
    offers = split(["offer"], ["offer"]).rename(columns={"offer": "Offer"}).sort_values("Net Points", ascending=False)
    rejected = df[df.is_reversal][["name", "user", "offer", "points", "usd"]].sort_values(["name", "offer"])
    rejected.columns = ["Name", "User ID", "Offer", "Rejected Points", "USD"]
    rows = df[["name", "user", "offer", "points", "usd", "status"]]
    rows.columns = ["Name", "User ID", "Offer", "Points", "USD", "Credit Status"]
    if not df.attrs.get("has_points", True):
        def usd_only(t):
            t = t.drop(columns=[c for c in ("USD", "Net USD") if c in t.columns])
            return t.rename(columns=lambda c: c.replace("Points", "USD"))
        summary, detail, offers, rows, rejected = map(usd_only, (summary, detail, offers, rows, rejected))
    return summary, detail, offers, rows, rejected


def write_report(path, summary, detail, offers, rows, rejected, title=""):
    sheets = [("Summary (Name)", summary), ("Name x Offer", detail),
              ("Offer Totals", offers), ("Rejected List", rejected), ("All Rows", rows)]
    wb = Workbook(); wb.remove(wb.active)
    for sname, df in sheets:
        ws = wb.create_sheet(sname)
        ws.append(list(df.columns))
        for r in df.itertuples(index=False):
            ws.append([float(x) if hasattr(x, "item") and not isinstance(x, str) else x for x in r])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="E5147A")
            c.alignment = Alignment(horizontal="center")
        for i, col in enumerate(df.columns, 1):
            w = max([len(str(col))] + [len(str(v)) for v in df[col].head(300)]) + 2
            ws.column_dimensions[get_column_letter(i)].width = min(w, 50)
        ws.freeze_panes = "A2"
        # মোট সারি
        num = [i for i, c in enumerate(df.columns, 1) if c in ("Points", "Net Points", "Earned Points",
               "Reversed Points", "Rejected Points", "Earned USD", "Rejected USD", "Net USD", "Rejected Count", "USD", "Count", "Conversions", "Reversals")]
        if sname != "All Rows" and num:
            n = len(df) + 1
            ws.append([])
            tot = ["TOTAL"] + [""] * (len(df.columns) - 1)
            for i in num:
                L = get_column_letter(i); tot[i - 1] = f"=SUM({L}2:{L}{n})"
            ws.append(tot)
            for c in ws[n + 2]: c.font = Font(bold=True)
        for row in ws.iter_rows(min_row=2):
            for c in row:
                if isinstance(c.value, float): c.number_format = "#,##0.00"
    wb.save(path)
