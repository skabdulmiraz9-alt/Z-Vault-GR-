"""Chargebacks set by you: an approved conversion is turned into a rejected one everywhere
(app, user file, main file, admin file) exactly like a line from a reject file. Nothing tells the user it was you.
p["arej"] = {name: [index into p["lines"][name], ...]}  (only the indexes are stored, so Undo is exact)."""
import export


def _k(p):
    return float(p.get("pct", 0) or 0) / 100.0


def view(p, name):
    """Approved lines of one person (+ the ones you already charged back, flagged) - newest first."""
    done = set((p.get("arej") or {}).get(name, []))
    out = []
    for i, row in enumerate(p.get("lines", {}).get(name, [])):
        uid, offer, v, st = row[:4]
        if export._stat(st, v) != "approved" or float(v) <= 0:
            continue
        out.append(dict(i=i, uid=str(uid), offer=str(offer), v=float(v), t=(row[4] if len(row) > 4 else ""), done=i in done))
    out.sort(key=lambda x: str(x["t"]), reverse=True)
    return out


def _bump(p, name, offer, v, sign):
    """sign=+1 reject it, -1 undo. v > 0 is the approved value."""
    k = _k(p)
    d = -v * sign
    for x in p["rows"]:
        if x["name"] == name:
            x["rej"] += d
            x["gross"] += d
            x["admin"] += d * k
            x["rejc"] = int(x.get("rejc", 0)) + sign
            x["net"] = x["gross"] - x["admin"] - x.get("chg", 0.0)
    for o in p.get("offers", {}).get(name, []):
        if o["offer"] == offer:
            o["rej"] += d
            o["gross"] += d
            o["admin"] += d * k
            o["net"] = o["gross"] - o["admin"]
            break
    for o in p.get("offer_totals", []):
        if o["offer"] == offer:
            o["net"] += d * (1 - k)
            break
    t = p["totals"]
    t["rej"] = t.get("rej", 0.0) + d
    t["gross"] = t.get("gross", 0.0) + d
    t["admin"] = t.get("admin", 0.0) + d * k
    t["net"] = sum(x["net"] for x in p["rows"])


def toggle(p, name, idx, on):
    lines = p.get("lines", {}).get(name, [])
    if not (0 <= idx < len(lines)):
        return False
    lst = p.setdefault("arej", {}).setdefault(name, [])
    row = lines[idx]
    v = float(row[2])
    if on and idx not in lst and v > 0 and export._stat(row[3], v) == "approved":
        lst.append(idx)
        _bump(p, name, str(row[1]), v, +1)
    elif not on and idx in lst:
        lst.remove(idx)
        _bump(p, name, str(row[1]), v, -1)
    else:
        return False
    if not lst:
        p["arej"].pop(name, None)
    return True
