"""Manual charges (for example the bank fee): you decide who pays how much and why.
Charges are stored in dollars inside the report (p["charges"] = {name: [{reason, amt}]});
they are taken out of that person's Net everywhere: app, user file, main file, admin file."""


def per(p):
    return 1.0 if p.get("unit", "Points") == "USD" else 1000.0


def clean(lst):
    out = []
    for c in lst or []:
        try:
            a = round(abs(float(c.get("amt", 0))), 2)
        except Exception:
            continue
        if a > 0:
            out.append({"reason": str(c.get("reason", "")).strip()[:60] or "Charge", "amt": a})
    return out


def total_usd(p, name):
    return round(sum(c["amt"] for c in p.get("charges", {}).get(name, [])), 2)


def recalc(p):
    """Net = gross - admin share - charges, for every row, and the report totals."""
    ch = p.setdefault("charges", {})
    for n in [n for n, v in ch.items() if not v]:
        ch.pop(n)
    k = per(p)
    for x in p["rows"]:
        x["chg"] = total_usd(p, x["name"]) * k
        x["net"] = x.get("gross", 0.0) - x.get("admin", 0.0) - x["chg"]
    t = p.setdefault("totals", {})
    t["net"] = sum(x["net"] for x in p["rows"])
    t["chg"] = sum(x["chg"] for x in p["rows"])
    return p


def set_charges(p, name, lst):
    if not any(x["name"] == name for x in p["rows"]):
        return False
    lst = clean(lst)
    if lst:
        p.setdefault("charges", {})[name] = lst
    else:
        p.setdefault("charges", {}).pop(name, None)
    recalc(p)
    return True
