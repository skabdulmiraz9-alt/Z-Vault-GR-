"""একই মানুষের একাধিক অ্যাকাউন্ট (ভিন্ন নাম) এক নামে মেলানো।
কাজ হয় তৈরি-হওয়া payload-এর উপর, তাই অ্যাডমিন প্যানেলে আবার লগইন লাগে না।"""
import difflib
import re


def _key(n):
    return re.sub(r"[^a-z]", "", str(n).lower())


def _ids(s):
    return sorted({i.strip() for i in str(s).split(",") if i.strip()}, key=lambda x: int(x) if x.isdigit() else 0)


def merge_into(p, names):
    """names: list of names in the report -> one row. Primary name = the one with the most coins (earned).
    Returns the primary name, or None if fewer than two of them are in this report."""
    want = {str(n) for n in names}
    present = [x for x in p["rows"] if x["name"] in want and not x["name"].startswith("\u26a0")]
    if len(present) < 2:
        return None
    main = max(present, key=lambda x: (abs(x.get("earned", 0)), abs(x.get("gross", 0))))["name"]
    nm = {x["name"] for x in present}
    comb = dict(name=main, ids=", ".join(_ids(", ".join(x["ids"] for x in present))))
    for f in ("conv", "rejc"):
        comb[f] = sum(int(x.get(f, 0)) for x in present)
    for f in ("earned", "rej", "gross", "admin", "net"):
        comb[f] = sum(float(x.get(f, 0)) for x in present)
    p["rows"] = [x for x in p["rows"] if x["name"] not in nm] + [comb]
    p["rows"].sort(key=lambda x: x["gross"], reverse=True)
    # offers
    acc = {}
    for n in nm:
        for o in p.get("offers", {}).pop(n, []):
            a = acc.setdefault(o["offer"], dict(offer=o["offer"], count=0, earned=0.0, rej=0.0, gross=0.0, admin=0.0, net=0.0))
            for f in ("count", "earned", "rej", "gross", "admin", "net"):
                a[f] += o.get(f, 0)
    p.setdefault("offers", {})[main] = sorted(acc.values(), key=lambda o: o["gross"], reverse=True)
    # raw lines (for the user Excel files)
    ls = []
    ar = p.get("arej", {})
    newar = []
    for n in nm:
        off = len(ls)
        newar += [i + off for i in ar.pop(n, [])]
        ls += p.get("lines", {}).pop(n, [])
    if newar:
        ar[main] = newar
        p["arej"] = ar
    p.setdefault("lines", {})[main] = ls
    # charges of the merged names go to the main name
    ch = p.get("charges", {})
    moved = []
    for n in nm:
        moved += ch.pop(n, [])
    if moved:
        ch[main] = moved
        p["charges"] = ch
    try:
        import charges
        charges.recalc(p)
    except Exception:
        pass
    p["totals"]["names"] = len([x for x in p["rows"] if not x["name"].startswith("\u26a0")])
    return main


def apply_groups(p, groups):
    for g in groups or []:
        merge_into(p, g)
    return p


def add_group(groups, names):
    """Adds names as one group; any old group that shares a name is joined with it."""
    new = {str(n) for n in names}
    keep = []
    for g in groups:
        if new & {x for x in g}:
            new |= set(g)
        else:
            keep.append(g)
    keep.append(sorted(new))
    return keep


def suggest(p, groups=(), ignored=()):
    """Possible same-person accounts: similar names and/or the same IP address.
    Returns [{names:[...], why:[...], key}] - only SUGGESTIONS, nothing is merged automatically."""
    rows = [x for x in p["rows"] if not x["name"].startswith("\u26a0")]
    names = [x["name"] for x in rows]
    parent = {n: n for n in names}
    why = {n: set() for n in names}

    def find(a):
        while parent[a] != a:
            parent[a] = parent[parent[a]]
            a = parent[a]
        return a

    def union(a, b, reason):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[ra] = rb
        why[find(a)].add(reason)

    keys = {n: _key(n) for n in names}
    for i, a in enumerate(names):
        for b in names[i + 1:]:
            ka, kb = keys[a], keys[b]
            if not ka or not kb:
                continue
            short, long_ = sorted((ka, kb), key=len)
            if (len(short) >= 3 and long_.startswith(short)) or difflib.SequenceMatcher(None, ka, kb).ratio() >= 0.78:
                union(a, b, "name")
    ipn = {}
    for n in names:
        for ln in p.get("lines", {}).get(n, []):
            ip = ln[5] if len(ln) > 5 else ""
            if ip:
                ipn.setdefault(ip, set()).add(n)
    for ip, ns in ipn.items():
        if 2 <= len(ns) <= 3:  # an IP used by many accounts is a shared network, not one person
            ns = sorted(ns)
            for b in ns[1:]:
                union(ns[0], b, "ip")
    groups_ = {}
    for n in names:
        groups_.setdefault(find(n), []).append(n)
    all_why = {}
    for n in names:
        all_why.setdefault(find(n), set()).update(why[n])
    # reasons are stored on roots at the time of union; collect again for correctness
    out = []
    em = {x["name"]: x for x in rows}
    done = [{str(x) for x in g} for g in groups]
    for root, ms in groups_.items():
        if len(ms) < 2:
            continue
        ms.sort(key=lambda n: abs(em[n]["earned"]), reverse=True)
        key = "|".join(sorted(m.lower() for m in ms))
        if key in set(ignored):
            continue
        out.append(dict(names=ms, why=sorted(all_why.get(root, set()) or {"name"}), key=key,
                        earned=sum(em[m]["earned"] for m in ms)))
    out.sort(key=lambda g: g["earned"], reverse=True)
    return out
