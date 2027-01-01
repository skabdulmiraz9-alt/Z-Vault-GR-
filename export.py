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


def _stat(st, v):
    s_ = str(st or "").lower()
    if v < 0 or any(w in s_ for w in ("reject", "revers", "charge")):
        return "rejected"
    if s_ in ("", "approved", "credited", "completed", "paid", "success", "ok") or "payable" in s_:
        return "approved"
    return s_


def _write_export(wb, p, names, group, admin):
    """The one layout used by every export: rows on top, pivot (Row Labels / Sum) under it,
    then Grand Total (approved only, chargebacks NOT taken out), Chargebacks, and Total $ / Total taka (chargebacks taken out).
    group = 'offer' or 'user' (what the pivot is grouped by). admin=True adds Gross / Admin / Net columns."""
    import collections
    k = _fac(p)
    rate = float(p.get("rate") or 0) or 125.0
    usd_mode = p.get("unit", "Points") == "USD"
    per = 1.0 if usd_mode else 1000.0
    lab = "Amount" if usd_mode else "Points"
    rows = []
    for n in names:
        _ar = set((p.get("arej") or {}).get(n, []))
        for _ix, row in enumerate(p.get("lines", {}).get(n, [])):
            uid, offer, v, st = row[:4]
            tm, cc = (row[4] if len(row) > 4 else ""), (row[6] if len(row) > 6 else "")
            cc = cc.upper() if isinstance(cc, str) and len(cc) == 2 else cc
            rows.append(dict(user=n, offer=offer, stat=_stat(st, v), gross=v, net=v * k, admin=v - v * k, cc=cc, tm=tm))
            if _ix in _ar:   # charged back by you: the approved line stays, a matching rejected (minus) line is added, like a reject file
                rows.append(dict(user=n, offer=offer, stat="rejected", gross=-abs(v), net=-abs(v) * k, admin=-abs(v) + abs(v) * k, cc=cc, tm=tm))
    rows.sort(key=lambda r: str(r["tm"]), reverse=True)
    for n in names:   # manual charges go last: Type "Cost", Status "Charge", amount with a minus
        for c in (p.get("charges", {}) or {}).get(n, []):
            a = float(c["amt"]) * per
            rows.append(dict(user=n, offer=c["reason"], stat="charge", gross=-a, net=-a, admin=0.0, cc="", tm="", typ="Cost"))
    vc = ["gross", "admin", "net"] if admin else ["net"]
    heads = ["User", "Name", "Type", "Status"] + ([f"Gross {lab}", "Admin", f"User {lab}"] if admin else [lab if usd_mode else "Points"]) \
        + ["Country", "Conversion Time"]
    if usd_mode and not admin:
        heads[4] = "Amount ($)"
    ws = wb.active
    ws.title = "Export"
    ws.append(heads)
    hc = len(heads)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = HEAD
        c.alignment = Alignment(vertical="center")
    for r in rows:
        ws.append([r["user"], r["offer"], r.get("typ", "offer"), r["stat"]] + [round(r[x], 2) for x in vc] + [r["cc"], r["tm"]])
    for i in range(2, ws.max_row + 1):
        for j in range(5, 5 + len(vc)):
            ws.cell(i, j).number_format = "#,##0.00"
    # ---- pivot: labels in column B, values right after (columns C...)
    r0 = ws.max_row + 3
    ws.cell(r0, 2, "Row Labels")
    for j, x in enumerate(vc):
        ws.cell(r0, 3 + j, ("Sum of " + lab) if not admin else ["Gross", "Admin", "User"][j])
    for c in range(2, 3 + len(vc)):
        ws.cell(r0, c).font = Font(bold=True, color="FFFFFF")
        ws.cell(r0, c).fill = HEAD
    by = collections.defaultdict(lambda: collections.defaultdict(lambda: [0.0] * len(vc)))
    for r in rows:
        key = r["offer"] if group == "offer" else r["user"]
        for j, x in enumerate(vc):
            by[r["stat"]][key][j] += r[x] if x != "net" else r["net"]
    order = [x for x in ("approved", "rejected", "charge") if x in by] + sorted(x for x in by if x not in ("approved", "rejected", "charge"))
    r = r0 + 1
    grand = [0.0] * len(vc)
    tot = {}
    for stt in order:
        sm = [sum(v[j] for v in by[stt].values()) for j in range(len(vc))]
        tot[stt] = sm
        for j in range(len(vc)):
            grand[j] += sm[j]
        ws.cell(r, 2, stt).font = Font(bold=True)
        for j in range(len(vc)):
            ws.cell(r, 3 + j, round(sm[j], 2)).font = Font(bold=True)
        for c in range(2, 3 + len(vc)):
            ws.cell(r, c).fill = SOFT
        r += 1
        for o in sorted(by[stt], key=str.lower):
            ws.cell(r, 2, o).alignment = Alignment(indent=1)
            for j in range(len(vc)):
                ws.cell(r, 3 + j, round(by[stt][o][j], 2))
            r += 1
    rej = tot.get("rejected", [0.0] * len(vc))
    appr = tot.get("approved", [0.0] * len(vc))
    taka = "\u09f3"
    r2 = lambda x: round(x + 0.0, 2)
    blocks = [("Grand Total", [r2(x) for x in appr], ""),
              ("Chargebacks", [r2(abs(x) / per) * rate for x in rej], taka),
              ("Charge", [round(abs(x) / per, 2) * rate for x in tot.get("charge", [0.0] * len(vc))], taka),
              ("Total amount in dollar", [r2(x / per) for x in grand], "$"),
              ("Total amount in taka", [r2(x / per) * rate for x in grand], taka)]
    r += 1
    for t, vals, sym in blocks:
        ws.cell(r, 2, t).font = Font(bold=True)
        for j, v in enumerate(vals):
            c = ws.cell(r, 3 + j, round(v, 2))
            c.number_format = "#,##0.00"
            c.font = Font(bold=True) if t.startswith("Grand") else Font()
        if sym:
            ws.cell(r, 3 + len(vc), sym)
        r += 1 if t.startswith("Grand") else 2
        if t.startswith("Grand"):
            r += 1
    for rr in range(r0 + 1, r):
        for j in range(len(vc)):
            ws.cell(rr, 3 + j).number_format = "#,##0.00"
    # ---- every column is as wide as its content needs, no more
    for col in range(1, hc + 1):
        m = 0
        for rr in range(1, ws.max_row + 1):
            v = ws.cell(rr, col).value
            if v is None:
                continue
            L = len(f"{v:,.2f}") if isinstance(v, (int, float)) else len(str(v)) + (ws.cell(rr, col).alignment.indent or 0) * 2
            m = max(m, L)
        ws.column_dimensions[get_column_letter(col)].width = min(max(m + 3, 8), 70)
    ws.freeze_panes = "A2"


def build_user(p, name, path):
    """One person's own file. Points already have the admin share taken out; nothing shows the share."""
    wb = Workbook()
    _write_export(wb, p, [name], "offer", False)
    wb.save(path)


def build_main(p, path):
    """All users together, user values (admin share taken out)."""
    wb = Workbook()
    _write_export(wb, p, [x["name"] for x in p["rows"]], "user", False)
    wb.save(path)


def build_admin(p, path):
    """All users together for the admin: gross, admin share and user amount side by side."""
    wb = Workbook()
    _write_export(wb, p, [x["name"] for x in p["rows"]], "user", True)
    wb.save(path)
