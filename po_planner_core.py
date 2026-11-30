"""Logic for the customer PO balance and menu planner (no Streamlit here, so it can be tested)."""
import json, os, re
from collections import OrderedDict, defaultdict

from po_menu_data import CATALOGUE_CODES

HERE = os.path.dirname(os.path.abspath(__file__))

# prefix -> (group, plain-English label)
PREFIX = OrderedDict([
    ("SWM", ("Main", "Western (special)")), ("WM", ("Main", "Western")),
    ("LMS", ("Main", "Local (special)")), ("LM", ("Main", "Local")),
    ("NA", ("Main", "Nasi Arab")), ("ID", ("Main", "Indian")),
    ("BFT", ("Main", "Breakfast")), ("BEF", ("Drink", "Drinks")),
    ("FD", ("Main", "Fried rice / noodles")), ("CS", ("Main", "Chicken rice")),
    ("NOD", ("Main", "Noodles")), ("V", ("Main", "Vegetarian")),
    ("FR", ("Fruit", "Fruits")), ("BEV", ("Drink", "Drinks")),
    ("DESS", ("Dessert", "Dessert / kuih / cake")), ("ADD", ("Add-on", "Add-on")),
])
GROUPS = ["Main", "Drink", "Fruit", "Dessert", "Add-on"]
GROUP_TITLE = {"Main": "Main meal", "Drink": "Drinks", "Fruit": "Fruit", "Dessert": "Dessert / kuih / cake", "Add-on": "Add-ons"}
NOT_PER_PAX = {"DESS-40"}  # whole cake: counted per item, not per person


def prefix(code):
    return re.match(r"[A-Z]+", code).group(0)


def group_of(code):
    return PREFIX.get(prefix(code), ("Add-on", "Other"))[0]


def label_of(code):
    return PREFIX.get(prefix(code), ("Add-on", "Other"))[1]


def clean_po(text):
    return re.sub(r"\D", "", str(text or ""))


def load_data(path=None):
    path = path or os.path.join(HERE, "po_data.json")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def dishes_for(code):
    base = re.sub(r"\s*\(.*\)\s*$", "", str(code)).strip()   # 'DESS-1.5 (1 type)' -> 'DESS-1.5'
    seen, out = set(), []
    for name, c, _ in CATALOGUE_CODES:
        if c == base and name not in seen:
            seen.add(name)
            out.append(name)
    return out


def summarise(po):
    """Per code: totals over all valid PO lines with that code."""
    codes = OrderedDict()
    for ln in po["lines"]:
        c = codes.setdefault(ln["code"], {"code": ln["code"], "price": ln["price"], "approved": 0.0, "left": 0.0,
                                         "lines": [], "to_confirm": False})
        c["lines"].append(ln["line"])
        if ln.get("dishes"):
            c["dishes_override"] = list(ln["dishes"])
        if ln.get("unverified"):
            c["to_confirm"] = True      # shown, but not counted as orderable
            c["approved_unconfirmed"] = c.get("approved_unconfirmed", 0.0) + ln["qty"]
            continue
        c["approved"] += ln["qty"]
        c["left"] += ln["left"]
    for c in codes.values():
        c["used"] = c["approved"] - c["left"]
        c["left_rm"] = round(c["left"] * c["price"], 2)
        c["group"] = group_of(c["code"])
        c["dishes"] = c.get("dishes_override") or dishes_for(c["code"])
        if c["approved"] == 0 and c["to_confirm"]:
            c["status"] = "To be confirmed"
        elif c["left"] <= 0:
            c["status"] = "Fully used"
        elif c["left"] / c["approved"] < 0.2:
            c["status"] = "Low balance"
        else:
            c["status"] = "Available"
    return codes


def totals(po):
    appr = sum(l["qty"] * l["price"] for l in po["lines"])
    left_ok = sum(l["left"] * l["price"] for l in po["lines"] if not l.get("unverified"))
    appr_ok = sum(l["qty"] * l["price"] for l in po["lines"] if not l.get("unverified"))
    pending = sum(l["qty"] * l["price"] for l in po["lines"] if l.get("unverified"))
    used = appr_ok - left_ok
    return {"approved": round(appr, 2), "used": round(used, 2),
            "left": round(appr - used, 2), "left_orderable": round(left_ok, 2),
            "to_confirm": round(pending, 2)}


def check_order(codes, items):
    """items: list of (code, qty). Returns rows and a summary."""
    rows, total, over = [], 0.0, []
    for code, qty in items:
        c = codes.get(code)
        if not c or qty <= 0:
            continue
        amount = round(qty * c["price"], 2)
        total += amount
        after = c["left"] - qty
        ok = after >= 0
        if not ok:
            over.append(code)
        rows.append({"code": code, "qty": qty, "price": c["price"], "amount": amount,
                     "left_before": c["left"], "left_after": after, "ok": ok})
    return rows, {"total": round(total, 2), "over": over}


def suggest(codes, pax, budget=None, limit=6):
    """Combinations of 1 main + optional drink + optional fruit/dessert that the balance can cover for pax."""
    def pool(group, skip=()):
        return [c for c in codes.values()
                if c["group"] == group and c["code"] not in skip and c["code"] not in NOT_PER_PAX
                and c["left"] >= pax and c["approved"] > 0]
    mains = pool("Main")
    drinks = sorted(pool("Drink"), key=lambda c: c["price"])
    sides = sorted(pool("Fruit") + pool("Dessert"), key=lambda c: c["price"])
    out = []
    for m in sorted(mains, key=lambda c: c["price"]):
        best = None
        # try every drink/side option (including none); keep the richest set within budget
        for d in [None] + drinks:
            for s in [None] + sides:
                parts = [p for p in (m, d, s) if p]
                per = sum(p["price"] for p in parts)
                if budget is not None and per > budget + 1e-9:
                    continue
                score = (len(parts), per)
                if best is None or score > best[0]:
                    best = (score, parts, per)
        if best:
            out.append({"parts": best[1], "per_pax": round(best[2], 2), "total": round(best[2] * pax, 2)})
    out.sort(key=lambda x: (-x["per_pax"] if budget is not None else x["per_pax"]))
    return out[:limit]


def access_ok(po_no, given, secret_codes):
    """True only when RR Services has set an access code for this PO and the customer typed the same one.
    No code on file for a PO means it stays locked."""
    import hmac
    want = str((secret_codes or {}).get(po_no, "")).strip()
    return bool(want) and hmac.compare_digest(str(given or "").strip().encode(), want.encode())
