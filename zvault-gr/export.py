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
        for uid, offer, v, st in p.get("lines", {}).get(n, []):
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


def build_user(p, name, path):
    u = p["unit"]
    fm = _fmt(u)
    f = _fac(p)
    x = next(r for r in p["rows"] if r["name"] == name)
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(["Z-Vault (GR)"])
    ws["A1"].font = Font(bold=True, size=15, color="6366F1")
    ws.append(["Name", x["name"]])
    ws.append(["User IDs", x["ids"]])
    ws.append([])
    for r in (2, 3):
        ws.cell(r, 1).font = Font(bold=True)
        ws.cell(r, 1).alignment = Alignment(vertical="top")
        ws.cell(r, 2).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)

    def line(lab, val, money=True, bold=False):
        ws.append([lab, val])
        r = ws.max_row
        ws.cell(r, 1).font = Font(bold=True)
        ws.cell(r, 2).alignment = Alignment(horizontal="right")
        if money:
            ws.cell(r, 2).number_format = fm
        if bold:
            for c in ws[r]:
                c.fill = HEAD
                c.font = Font(bold=True, color="FFFFFF")
    line("Conversions", x["conv"], money=False)
    line("Rejected count", x["rejc"], money=False)
    line(f"Earned ({u})", x["earned"] * f)
    line(f"Rejected ({u})", x["rej"] * f)
    line(f"Net total ({u})", x["net"], bold=True)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 46

    ws2 = wb.create_sheet("Offers")
    ws2.append(["Z-Vault (GR)"])
    ws2["A1"].font = Font(bold=True, size=15, color="6366F1")
    ws2.append([])
    rows = [(o["offer"], o["count"], o["earned"] * f, o["rej"] * f, o["net"])
            for o in sorted(p["offers"].get(name, []), key=lambda z: -z["net"])]
    _table(ws2, ["Offer", "Count", f"Earned ({u})", f"Rejected ({u})", f"Net Total ({u})"], rows,
           money_cols={3, 4, 5}, total_cols=(2, 3, 4, 5), fmt=fm, int_cols={2})
    lines = _lines(p, [name])
    rej = [(a, o, v * f) for n, a, o, v, s in lines if v < 0]
    if rej:
        ws3 = wb.create_sheet("Rejected")
        ws3.append(["Z-Vault (GR)"])
        ws3["A1"].font = Font(bold=True, size=15, color="6366F1")
        ws3.append([])
        _table(ws3, ["User ID", "Offer", f"Rejected ({u})"], rej, money_cols={3}, total_cols=(3,), fmt=fm)
    ws4 = wb.create_sheet("All Rows")
    ws4.append(["Z-Vault (GR)"])
    ws4["A1"].font = Font(bold=True, size=15, color="6366F1")
    ws4.append([])
    _table(ws4, ["User ID", "Offer", f"Value ({u})", "Credit Status"], [(a, o, v * f, s) for n, a, o, v, s in lines],
           money_cols={3}, fmt=fm)
    wb.save(path)
