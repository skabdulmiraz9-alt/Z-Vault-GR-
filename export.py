"""Z-Vault (GR) - Excel exports built from a saved report (payload dict).
build_main: the full report. build_user: one person's own file (nothing about anyone else)."""
import re
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HEAD = PatternFill("solid", fgColor="6366F1")
SOFT = PatternFill("solid", fgColor="EEEEFE")


def _fmt(unit):
    return '"$"#,##0.00' if unit == "USD" else "#,##0.00"


def _pct_txt(p):
    return f"{float(p or 0):g}%"


def safe_name(s):
    return re.sub(r'[\\/:*?"<>|]+', "_", str(s)).strip() or "user"


def _title(ws, lines):
    """Info block at the top of a sheet; returns nothing, rows are appended."""
    ws.append(["Z-Vault (GR)"])
    ws["A1"].font = Font(bold=True, size=15, color="6366F1")
    for lab, val in lines:
        ws.append([lab, val])
        r = ws.max_row
        ws.cell(r, 1).font = Font(bold=True)
        ws.cell(r, 2).alignment = Alignment(horizontal="left")
    ws.append([])


def _table(ws, headers, rows, money_cols, total_cols=(), fmt="#,##0.00", int_cols=()):
    """Styled table appended at the bottom of ws, with a TOTAL row (SUM formulas) for total_cols (1-based)."""
    hr = ws._current_row + 1
    ws.append(headers)
    for c in ws[hr]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD
        c.alignment = Alignment(horizontal="center")
    for r in rows:
        ws.append(list(r))
    first, last = hr + 1, ws.max_row
    for row in ws.iter_rows(min_row=first, max_row=last):
        for c in row:
            if c.column in money_cols:
                c.number_format = fmt
            elif c.column in int_cols:
                c.number_format = "#,##0"
    if total_cols and rows:
        tot = ["TOTAL"] + [""] * (len(headers) - 1)
        for i in total_cols:
            L = get_column_letter(i)
            tot[i - 1] = f"=SUM({L}{first}:{L}{last})"
        ws.append(tot)
        for c in ws[ws.max_row]:
            c.font = Font(bold=True)
            c.fill = SOFT
            if c.column in money_cols:
                c.number_format = fmt
            elif c.column in int_cols:
                c.number_format = "#,##0"
    ws.freeze_panes = ws.cell(first, 1)
    for i, h in enumerate(headers, 1):
        cur = ws.column_dimensions[get_column_letter(i)].width or 0
        w = max([len(str(h))] + [len(str(r[i - 1])) for r in rows[:300]]) + 3
        ws.column_dimensions[get_column_letter(i)].width = max(cur, min(max(w, 11), 48))
    return first, last


def _lines(p, names):
    out = []
    for n in names:
        for row in p.get("lines", {}).get(n, []):
            uid, offer, v, st = row[:4]
            out.append((n, uid, offer, v, st))
    return out


def build_admin(p, path):
    u = p["unit"]
    fm = _fmt(u)
    pct = p.get("pct", 0)
    t = p["totals"]
    wb = Workbook()
    ws = wb.active
    ws.title = "Admin Summary"
    _title(ws, [("Source file", p["file"]), ("Date", p["date"]), ("Unit", "USD (Payout)" if u == "USD" else "Points"),
                ("Admin share", _pct_txt(pct) + " of every offer"), ("Admin total", t.get("admin", 0)),
                ("Net total (users)", t["net"])])
    for r in (6, 7):
        ws.cell(r, 2).number_format = fm
    rows = [(x["name"], x["ids"], x["conv"], x["rejc"], x["earned"], x["rej"], x["gross"], pct / 100.0,
             x["admin"], x["net"]) for x in p["rows"]]
    first, last = _table(ws, ["Name", "User IDs", "Conversions", "Rejected Count", f"Earned ({u})", f"Rejected ({u})",
                              f"Gross Net ({u})", "Admin %", f"Admin Share ({u})", f"Net Total ({u})"], rows,
                         money_cols={5, 6, 7, 9, 10}, total_cols=(3, 4, 5, 6, 7, 9, 10), fmt=fm, int_cols={3, 4})
    for r in range(first, last + 1):
        ws.cell(r, 8).number_format = "0.##%"
    ws.column_dimensions["A"].width = max(ws.column_dimensions["A"].width or 0, 22)

    ws2 = wb.create_sheet("Name x Offer")
    ws2.append(["Z-Vault (GR) - Name x Offer", f"Admin share {_pct_txt(pct)}"])
    ws2["A1"].font = Font(bold=True, size=13, color="6366F1")
    ws2.append([])
    rows2 = [(n, o["offer"], o["count"], o["earned"], o["rej"], o["gross"], o["admin"], o["net"])
             for n in [x["name"] for x in p["rows"]]
             for o in sorted(p["offers"].get(n, []), key=lambda z: -z["gross"])]
    _table(ws2, ["Name", "Offer", "Count", f"Earned ({u})", f"Rejected ({u})", f"Gross Net ({u})",
                 f"Admin Share ({u})", f"Net Total ({u})"], rows2, money_cols={4, 5, 6, 7, 8},
           total_cols=(3, 4, 5, 6, 7, 8), fmt=fm, int_cols={3})

    ws3 = wb.create_sheet("Offer Totals")
    tot = {}
    for n in p["offers"]:
        for o in p["offers"][n]:
            a = tot.setdefault(o["offer"], [0, 0.0])
            a[0] += o["count"]
            a[1] += o["gross"]
    rows3 = sorted(([k, v[0], v[1]] for k, v in tot.items()), key=lambda z: -z[2])
    _table(ws3, ["Offer", "Count", f"Gross Net ({u})"], rows3, money_cols={3}, total_cols=(2, 3), fmt=fm, int_cols={2})

    lines = _lines(p, [x["name"] for x in p["rows"]])
    ws4 = wb.create_sheet("Rejected List")
    _table(ws4, ["Name", "User ID", "Offer", f"Rejected ({u})"], [(n, a, o, v) for n, a, o, v, s in lines if v < 0],
           money_cols={4}, total_cols=(4,), fmt=fm)
    ws5 = wb.create_sheet("All Rows")
    _table(ws5, ["Name", "User ID", "Offer", f"Value ({u})", "Credit Status"], lines, money_cols={4}, fmt=fm)
    wb.save(path)


def _fac(p):
    return 1.0 - float(p.get("pct", 0) or 0) / 100.0


def _wrap(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width
    for r in range(1, ws.max_row + 1):
        c = ws.cell(r, col)
        if r > 1 and c.value:
            c.alignment = Alignment(wrap_text=True, vertical="top")


# ---------------------------------------------------------------------------
# User-facing files: values are what the USER gets (admin share already taken out).
# Nothing in these files shows the admin share, the percent, the date or the source file.
# ---------------------------------------------------------------------------
def build_main(p, path):
    u = p["unit"]
    fm = _fmt(u)
    f = _fac(p)
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(["Z-Vault (GR)"])
    ws["A1"].font = Font(bold=True, size=15, color="6366F1")
    ws.append([])
    rows = [(x["name"], x["ids"], x["conv"], x["rejc"], x["earned"] * f, x["rej"] * f, x["net"]) for x in p["rows"]]
    _table(ws, ["Name", "User IDs", "Conversions", "Rejected Count", f"Earned ({u})", f"Rejected ({u})", f"Net Total ({u})"],
           rows, money_cols={5, 6, 7}, total_cols=(3, 4, 5, 6, 7), fmt=fm, int_cols={3, 4})
    _wrap(ws, 2, 46)

    ws2 = wb.create_sheet("Name x Offer")
    ws2.append(["Z-Vault (GR)"])
    ws2["A1"].font = Font(bold=True, size=15, color="6366F1")
    ws2.append([])
    rows2 = [(n, o["offer"], o["count"], o["earned"] * f, o["rej"] * f, o["net"])
             for n in [x["name"] for x in p["rows"]]
             for o in sorted(p["offers"].get(n, []), key=lambda z: -z["net"])]
    _table(ws2, ["Name", "Offer", "Count", f"Earned ({u})", f"Rejected ({u})", f"Net Total ({u})"], rows2,
           money_cols={4, 5, 6}, total_cols=(3, 4, 5, 6), fmt=fm, int_cols={3})

    ws3 = wb.create_sheet("Offer Totals")
    tot = {}
    for n in p["offers"]:
        for o in p["offers"][n]:
            a = tot.setdefault(o["offer"], [0, 0.0])
            a[0] += o["count"]
            a[1] += o["net"]
    ws3.append(["Z-Vault (GR)"])
    ws3["A1"].font = Font(bold=True, size=15, color="6366F1")
    ws3.append([])
    rows3 = sorted(([k, v[0], v[1]] for k, v in tot.items()), key=lambda z: -z[2])
    _table(ws3, ["Offer", "Count", f"Net Total ({u})"], rows3, money_cols={3}, total_cols=(2, 3), fmt=fm, int_cols={2})

    lines = _lines(p, [x["name"] for x in p["rows"]])
    ws4 = wb.create_sheet("Rejected List")
    _table(ws4, ["Name", "User ID", "Offer", f"Rejected ({u})"], [(n, a, o, v * f) for n, a, o, v, s in lines if v < 0],
           money_cols={4}, total_cols=(4,), fmt=fm)
    ws5 = wb.create_sheet("All Rows")
    _table(ws5, ["Name", "User ID", "Offer", f"Value ({u})", "Credit Status"], [(n, a, o, v * f, s) for n, a, o, v, s in lines],
           money_cols={4}, fmt=fm)
    wb.save(path)


def _month(p, name=None):
    """'10-2026' - the month most conversions happened in (falls back to the report date)."""
    import collections, re
    c = collections.Counter()
    names = [name] if name else list(p.get("lines", {}))
    for n in names:
        for row in p.get("lines", {}).get(n, []):
            m = re.match(r"(\d{4})-(\d{2})", str(row[4]) if len(row) > 4 else "")
            if m:
                c[(m.group(1), m.group(2))] += 1
    if c:
        y, mo = c.most_common(1)[0][0]
    else:
        y, mo = str(p.get("date", ""))[:4] or "0000", str(p.get("date", ""))[5:7] or "00"
    return "%s-%s" % (mo, y)


def user_filename(p, name):
    return "Earning_%s_%s.xlsx" % (safe_name(name), _month(p, name))


def build_user(p, name, path):
    """One person's own file: their rows + a pivot (approved / rejected by offer), chargebacks, total $ and total taka.
    Points already have the admin share taken out and nothing in the file shows the share."""
    import collections
    k = _fac(p)
    rate = float(p.get("rate") or 0) or 125.0
    per = 1000.0 if p.get("unit", "Points") != "USD" else 1.0
    usd_mode = per == 1.0
    rows = []
    for row in p.get("lines", {}).get(name, []):
        uid, offer, v, st = row[:4]
        tm, ip, cc = (list(row[4:7]) + ["", "", ""])[:3]
        s_ = str(st or "").lower()
        if v < 0 or any(w in s_ for w in ("reject", "revers", "charge")):
            stat = "rejected"
        elif s_ in ("", "approved", "credited", "completed", "paid", "success", "ok"):
            stat = "approved"
        else:
            stat = s_
        rows.append((name, offer, "offer", stat, round(v * k, 2), ip, cc, tm))
    rows.sort(key=lambda r: str(r[7]), reverse=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Export"
    ws.append(["User", "Name", "Type", "Status", "Amount ($)" if usd_mode else "Points", "Ip", "Country", "Conversion Time"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD
        c.alignment = Alignment(vertical="center")
    for r in rows:
        ws.append(r)
    for i in range(2, ws.max_row + 1):
        ws.cell(i, 5).number_format = "#,##0.00"
    r0 = ws.max_row + 3
    ws.cell(r0, 4, "Row Labels")
    ws.cell(r0, 5, "Sum of " + ("Amount" if usd_mode else "Points"))
    for c in (4, 5):
        ws.cell(r0, c).font = Font(bold=True, color="FFFFFF")
        ws.cell(r0, c).fill = HEAD
    by = collections.defaultdict(lambda: collections.defaultdict(float))
    for r in rows:
        by[r[3]][r[1]] += r[4]
    order = [x for x in ("approved", "rejected") if x in by] + sorted(x for x in by if x not in ("approved", "rejected"))
    r = r0 + 1
    gt = 0.0
    tot = {}
    for stt in order:
        sm = sum(by[stt].values())
        tot[stt] = sm
        gt += sm
        ws.cell(r, 4, stt).font = Font(bold=True)
        ws.cell(r, 5, round(sm, 2)).font = Font(bold=True)
        for c in (4, 5):
            ws.cell(r, c).fill = SOFT
        r += 1
        for o in sorted(by[stt], key=str.lower):
            ws.cell(r, 4, o).alignment = Alignment(indent=1)
            ws.cell(r, 5, round(by[stt][o], 2))
            r += 1
    ws.cell(r, 4, "Grand Total").font = Font(bold=True)
    ws.cell(r, 5, round(gt, 2)).font = Font(bold=True)
    r += 2
    appr, rej = tot.get("approved", 0.0), tot.get("rejected", 0.0)
    for lab, val, sym in (("Chargebacks", abs(rej) / per * rate, "\u09f3"),
                          ("Total amount in dollar", appr / per, "$"),
                          ("Total amount in taka", appr / per * rate, "\u09f3")):
        ws.cell(r, 4, lab).font = Font(bold=True)
        ws.cell(r, 5, round(val, 3))
        ws.cell(r, 6, sym)
        r += 2
    for rr in range(r0 + 1, r):
        ws.cell(rr, 5).number_format = "#,##0.00"
    for col, w in dict(A=26, B=62, C=8, D=58, E=16, F=34, G=9, H=26).items():
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(path)
