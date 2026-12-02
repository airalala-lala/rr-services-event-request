"""RR Services public Event Request Form.

Streamlit secrets: SUPABASE_URL and SUPABASE_ANON_KEY.
Never put a service-role key in this public app.
"""
import math
import re
from datetime import date, time
import streamlit as st
from supabase import create_client
from event_excel import excel_bytes

# Optional: approved-code picker for blanket POs. If anything here fails, the form works as before.
try:
    import po_planner_core as core
    PO_DATA = core.load_data()
except Exception:
    core, PO_DATA = None, {}

st.set_page_config(page_title="RR Services | Event Request", page_icon="🍽️", layout="centered")
st.title("RR SERVICES")
st.subheader("Event Request Form")
st.caption("Please provide your event and food delivery requirements. RR Services will review your request.")

if not st.secrets.get("SUPABASE_URL") or not st.secrets.get("SUPABASE_ANON_KEY"):
    st.error("App not configured. Please contact RR Services.")
    st.stop()

@st.cache_resource
def client(url, key):
    return create_client(url, key)

db = client(st.secrets["SUPABASE_URL"], st.secrets["SUPABASE_ANON_KEY"])

def po_picks_by_code(picks):
    """Add up quantities per code across all sessions and menu lines."""
    out = {}
    for code, qty in picks:
        out[code] = out.get(code, 0) + qty
    return list(out.items())


# ---- Packaging pilot (Pack serving) --------------------------------------------------------
SESSION_TYPES = ["Breakfast", "Lunch", "Tea Time", "Other"]
PACK_RATE = {"Breakfast": 0.50, "Tea Time": 0.50, "Lunch": 1.50, "Other": 1.50}   # RM per pax, meal packaging
HOT_RATE = 0.50              # RM per packed hot drink, any session
PO_PACK_CODE, PO_PACK_PRICE = "ADD-1.5", 1.50
HOT_WORDS = re.compile(r"\b(teh|tea|kopi|coffee|milo|nescafe|tarik|latte|cappuccino|panas|hot)\b", re.I)
COLD_WORDS = re.compile(r"\b(ais|ice|iced|cold|sejuk|bandung|mojito|juice|jus|sirap|cordial)\b", re.I)


def looks_hot(text):
    t = str(text or "")
    return bool(HOT_WORDS.search(t)) and not COLD_WORDS.search(t)


def apply_idea(parts, pax, target):
    """Button callback: fill a session with a suggested menu option (the customer can still change it)."""
    s = int(target) - 1
    st.session_state["nsessions"] = max(int(st.session_state.get("nsessions", 1)), s + 1)
    st.session_state[f"pax{s}"] = int(pax)
    st.session_state[f"count{s}"] = len(parts)
    for j, p in enumerate(parts):
        st.session_state[f"pocode{s}_{j}"] = p["code"]
        if p["dishes"]:
            st.session_state[f"podish{s}_{j}"] = p["dishes"][0]
        st.session_state[f"qty{s}_{j}_{int(pax)}"] = float(pax)


if "submitted_request" not in st.session_state:
    st.session_state.submitted_request = None

if st.session_state.submitted_request is not None:
    saved = st.session_state.submitted_request
    st.success(f"Request submitted! Reference: {saved['reference']}")
    st.info("Status: Pending Review. RR Services will confirm your event after reviewing the request.")
    if saved.get("excel"):
        st.download_button(
            "📥 Download Event Request Excel",
            data=saved["excel"],
            file_name=saved["filename"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.warning("Request submitted, but the Excel file could not be generated.")
    if st.button("Start a New Request"):
        st.session_state.submitted_request = None
        st.rerun()
    st.stop()

with st.container():   # was st.form: a form does not refresh until Submit is pressed
    st.markdown("### Part 1 — Requestor Details")
    requester = st.text_input("Requestor Full Name *", max_chars=150)
    email = st.text_input("Email Address *", max_chars=200)
    phone = st.text_input("Contact Number", max_chars=80)
    dept = st.text_input("Dept / Cost Centre", max_chars=200)
    title = st.text_input("Event Title *", max_chars=200)
    # A personal link like  <app link>/?po=80112835  pre-fills the PO, so the customer need not remember it.
    try:
        po_from_link = str(st.query_params.get("po", "")).strip()[:20]
    except Exception:
        po_from_link = ""
    po_hint = st.text_input("PO Number / Blanket PO (if known)", value=po_from_link,
                            help="Optional. RR Services will verify the PO.")

    po_codes = None   # approved codes of the PO the customer typed, when we have it on file
    po_known = None
    if core is not None and po_hint.strip() and PO_DATA:
        try:
            po_known = PO_DATA.get(core.clean_po(po_hint))
            if po_known:
                po_codes = core.summarise(po_known)
                tot = core.totals(po_known)
        except Exception:
            po_codes, po_known = None, None
    if po_known and po_codes:
        st.success(f"PO {core.clean_po(po_hint)} found. You can pick approved codes for each menu item below.")
        m1, m2, m3 = st.columns(3)
        m1.metric("Approved", f"RM {tot['approved']:,.0f}")
        m2.metric("Used", f"RM {tot['used']:,.0f}")
        m3.metric("Balance", f"RM {tot['left']:,.0f}")
        st.caption(f"Based on accounting records as of {po_known.get('as_of', '')}. Orders not yet invoiced may not be included.")
        with st.expander("See balance by code"):
            st.dataframe([{
                "Code": c["code"],
                "Covers": "; ".join(c["dishes"]) if c["dishes"] else core.label_of(c["code"]),
                "Price (RM)": c["price"],
                "Left": int(c["left"]) if c["approved"] else "-",
                "Status": c["status"],
            } for c in po_codes.values()], use_container_width=True, hide_index=True)
        with st.expander("Need menu ideas?"):
            ideas_pax = st.number_input("Number of people", min_value=1, max_value=2000, value=20, step=1, key="ideas_pax")
            ideas_budget_on = st.checkbox("I have a budget per person", key="ideas_budget_on")
            ideas_budget = st.number_input("Budget per person (RM)", min_value=1.0, max_value=200.0, value=25.0, step=0.5, key="ideas_budget") if ideas_budget_on else None
            st.number_input("Fill into Session no.", min_value=1, max_value=12, value=1, step=1, key="ideas_target",
                            help="The option you press fills this session. You can still change anything afterwards.")
            ideas = core.suggest(po_codes, int(ideas_pax), ideas_budget)
            if not ideas:
                st.info("Nothing on the PO can cover this many people right now. Try fewer people or a higher budget.")
            for i, idea in enumerate(ideas, 1):
                parts = " + ".join(f"{p['code']} ({p['dishes'][0] if p['dishes'] else core.label_of(p['code'])})" for p in idea["parts"])
                st.markdown(f"**Option {i}:** {parts}  \nRM {idea['per_pax']:.2f} per person, RM {idea['total']:,.2f} for {int(ideas_pax)}")
                st.button(f"Use Option {i} in my order", key=f"useidea{i}", on_click=apply_idea,
                          args=(idea["parts"], int(ideas_pax), int(st.session_state.get("ideas_target", 1))))
    elif po_hint.strip() and core is not None and PO_DATA:
        st.caption("We do not have this PO on file yet. You can still describe your menu below and RR Services will verify the PO.")

    st.markdown("### Part 2 — Delivery Sessions")
    count = st.number_input("Number of delivery sessions", min_value=1, max_value=12, value=1, step=1, key="nsessions")
    sessions = []
    serving_summaries = []
    po_picks = []   # (code, qty) of every menu item that uses a PO code
    pack_has_po_code = bool(po_codes and po_codes.get(PO_PACK_CODE) and po_codes[PO_PACK_CODE]["approved"] > 0
                            and po_codes[PO_PACK_CODE]["left"] > 0)

    for s in range(int(count)):
        with st.expander(f"Session {s + 1}", expanded=(s == 0)):
            default_type = ["Lunch", "Tea Time", "Breakfast"][s % 3]
            stype = st.selectbox("Meal / Session", SESSION_TYPES, index=SESSION_TYPES.index(default_type), key=f"stype{s}")
            label = st.text_input("Describe the session", key=f"label{s}", max_chars=80) if stype == "Other" else stype
            c1, c2 = st.columns(2)
            day = c1.date_input("Event Date *", value=date.today(), key=f"date{s}")
            try:
                tm = c2.time_input("Time (Food Ready Time) *", value=None, key=f"time{s}")   # blank until the customer picks
            except Exception:                                                              # older Streamlit cannot show a blank time
                tm = c2.time_input("Time (Food Ready Time) *", value=time(12, 0), key=f"time{s}")
            venue = st.text_input("Venue / Location *", key=f"venue{s}")
            pax = int(st.number_input("Number of pax *", min_value=1, max_value=5000, value=10, step=1, key=f"pax{s}"))

            serving_type = st.radio(
                "Serving Type *",
                options=["Pack", "Buffet", "Individual Plating"],
                horizontal=True,
                key=f"serving{s}",
                help="Pack = individually packed meals. Buffet = food served for sharing. Individual Plating = each guest's meal plated and served.",
            )
            st.caption("Pack: individually packed meals · Buffet: food served for sharing · Individual Plating: each guest's meal plated and served")
            serving_summaries.append(f"Session {s + 1} ({label}): Serving Type - {serving_type}")
            is_pack = serving_type == "Pack"

            n = st.number_input("Number of menu lines", min_value=1, max_value=30, value=1, step=1, key=f"count{s}")
            items = []
            hot_cups = 0.0
            for j in range(int(n)):
                st.markdown(f"**Menu item {j + 1}**")
                NONE_OPT = "Not from my PO (type my own)"
                pick = NONE_OPT
                if po_codes:
                    avail = [c for c in po_codes.values() if c["approved"] > 0 and c["left"] > 0]
                    labels = {c["code"]: f"{c['code']} · RM{c['price']:g} · " + (c["dishes"][0] if c["dishes"] else core.label_of(c["code"]))
                                         + (" …" if len(c["dishes"]) > 1 else "") + f" · {int(c['left'])} left" for c in avail}
                    pick = st.selectbox("Approved code from your PO", [NONE_OPT] + [c["code"] for c in avail],
                                        format_func=lambda k, l=labels: NONE_OPT if k == NONE_OPT else l[k], key=f"pocode{s}_{j}")
                if pick != NONE_OPT:
                    chosen = po_codes[pick]
                    OTHER = "Other (describe below)"
                    dish = st.selectbox("Dish", chosen["dishes"] + [OTHER], key=f"podish{s}_{j}") if chosen["dishes"] else OTHER
                    if dish == OTHER:
                        extra = st.text_input("Description / Menu *", key=f"desc{s}_{j}", max_chars=480)
                        desc = (extra.strip() + f" [{pick}]") if extra.strip() else ""
                    else:
                        desc = f"{dish} [{pick}]"
                    a, b = st.columns(2)
                    qty = a.number_input("Quantity / Pax *", min_value=1.0, value=float(pax), step=1.0, key=f"qty{s}_{j}_{pax}")
                    price = float(chosen["price"])
                    b.markdown(f"**PO unit price:** RM {price:.2f}")
                    po_picks.append((pick, float(qty)))
                else:
                    desc = st.text_input("Description / Menu *", key=f"desc{s}_{j}", max_chars=500)
                    a, b = st.columns(2)
                    qty = a.number_input("Quantity / Pax *", min_value=1.0, value=float(pax), step=1.0, key=f"qty{s}_{j}_{pax}")
                    price = b.number_input("Requested Unit Price (RM) *", min_value=0.0, value=0.0, step=0.5, format="%.2f", key=f"price{s}_{j}")
                if is_pack:
                    hot = st.checkbox("Hot drink, packed (RM 0.50 packing per drink)", value=looks_hot(desc),
                                      key=f"hot{s}_{j}_{int(looks_hot(desc))}")
                    if hot:
                        hot_cups += float(qty)
                remarks = st.text_input("Menu Item Remarks", placeholder="e.g. No chili, less sugar", key=f"remarks{s}_{j}")
                items.append({
                    "menu_description": desc.strip(),
                    "actual_qty": qty,
                    "requested_unit_price": price,
                    "remarks": remarks.strip(),
                })

            if is_pack:
                meal_rate = PACK_RATE[stype]
                meal_rm = pax * meal_rate
                hot_rm = hot_cups * HOT_RATE
                total_rm = meal_rm + hot_rm
                breakdown = f"{pax} pax x RM{meal_rate:.2f}" + (f" + {int(hot_cups)} hot drinks x RM{HOT_RATE:.2f}" if hot_cups else "") + f" = RM{total_rm:.2f}"
                st.markdown("**Packaging (Pack serving)**")
                if pack_has_po_code:
                    equiv = math.ceil(total_rm / PO_PACK_PRICE - 1e-9)
                    pq = st.number_input(
                        f"Packaging quantity under {PO_PACK_CODE} (RM{PO_PACK_PRICE:.2f} each)", min_value=0.0,
                        value=float(equiv), step=1.0, key=f"packqty{s}_{pax}_{int(total_rm * 100)}",
                        help="Worked out from the packaging charge, rounded up. RR Services will confirm the final figure.")
                    st.caption(f"Charge: {breakdown}, which is {equiv} x RM{PO_PACK_PRICE:.2f} on your PO. You can change the quantity.")
                    if pq > 0:
                        items.append({"menu_description": f"Packaging [{PO_PACK_CODE}]", "actual_qty": float(pq),
                                      "requested_unit_price": PO_PACK_PRICE, "remarks": f"Auto: {breakdown}"})
                        po_picks.append((PO_PACK_CODE, float(pq)))
                else:
                    pq = st.number_input(f"Meal packaging quantity (RM{meal_rate:.2f} each)", min_value=0.0, value=float(pax),
                                         step=1.0, key=f"packqty{s}_{pax}_{stype}")
                    if pq > 0:
                        items.append({"menu_description": f"Packaging ({label})", "actual_qty": float(pq),
                                      "requested_unit_price": meal_rate, "remarks": "Auto: pack serving"})
                    if hot_cups:
                        hq = st.number_input(f"Hot drink packaging quantity (RM{HOT_RATE:.2f} each)", min_value=0.0, value=float(hot_cups),
                                             step=1.0, key=f"hotqty{s}_{int(hot_cups)}")
                        if hq > 0:
                            items.append({"menu_description": "Packaging (hot drinks)", "actual_qty": float(hq),
                                          "requested_unit_price": HOT_RATE, "remarks": "Auto: packed hot drinks"})
                    st.caption(f"Charge: {breakdown}. You can change the quantities.")
            sessions.append({
                "session_label": label.strip(),
                "delivery_date": day.isoformat(),
                "delivery_time": tm.strftime("%H:%M") if tm else "",
                "venue": venue.strip(),
                "items": items,
            })

    if po_codes and po_picks:
        rows, summ = core.check_order(po_codes, po_picks_by_code(po_picks))
        if summ["over"]:
            st.error("Over the PO balance for: " + ", ".join(summ["over"]) +
                     ". Please reduce the quantity or choose another code. You can still submit; RR Services will check with your buyer.")
        else:
            st.success("Your PO items fit within the PO balance.")

    st.markdown("### Part 3 — Additional Instructions")
    notes = st.text_area("Additional Instructions", placeholder="e.g. Include cutlery, separate sauces, buffet setup required")
    st.caption("Billing codes are assigned internally by RR Services. Packaging charges for Pack serving are a pilot and will be confirmed by RR Services. Submission does not confirm your booking.")
    confirmed = st.checkbox("I confirm the information above is accurate.")
    submit = st.button("Submit Event Request", type="primary")

if submit:
    errors = []
    if len(requester.strip()) < 2 or "@" not in email or "." not in email.split("@")[-1] or len(title.strip()) < 2:
        errors.append("Complete your name, valid email and event title.")
    if not confirmed:
        errors.append("Please confirm the information.")
    for k, session in enumerate(sessions, 1):
        if not session["delivery_time"]:
            errors.append(f"Session {k}: please choose the food ready time.")
        if len(session["venue"]) < 2 or not session["session_label"]:
            errors.append(f"Session {k}: meal/session and venue are required.")
        if any(len(item["menu_description"]) < 2 for item in session["items"]):
            errors.append(f"Session {k}: menu descriptions are required.")

    if errors:
        for error in errors:
            st.error(error)
    else:
        all_notes = "\n".join(serving_summaries)
        if notes.strip():
            all_notes += "\n\nAdditional Instructions:\n" + notes.strip()
        payload = {
            "requestor": requester.strip(),
            "email": email.strip(),
            "phone": phone.strip(),
            "department": dept.strip(),
            "event_name": title.strip(),
            "po_hint": po_hint.strip(),
            "notes": all_notes,
            "sessions": sessions,
        }
        try:
            response = db.rpc("rr_submit_event_request", {"payload": payload}).execute()
            reference = str(response.data)
        except Exception:
            st.error("Submission failed. Please contact RR Services and try again. Do not repeatedly resubmit if you already received a reference.")
        else:
            excel_data = None
            try:
                excel_data = excel_bytes(payload, sessions)
            except Exception:
                st.warning("Request submitted, but the Excel export could not be prepared.")
            st.session_state.submitted_request = {
                "reference": reference,
                "excel": excel_data,
                "filename": "RR_Event_Request_" + date.today().strftime("%Y%m%d") + ".xlsx",
            }
            st.rerun()
