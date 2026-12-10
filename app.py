from __future__ import annotations

import io
import hashlib
from datetime import date
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

APP_DIR = Path(__file__).parent
DEFAULT_WORKBOOK = APP_DIR / "data" / "demo_data.xlsx"

st.set_page_config(
    page_title="Arms Monitoring System",
    page_icon="🛡️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ------------------------------ Styling -------------------------------------
st.markdown("""
<style>
:root {
  --navy:#142b4a; --blue:#1f5a94; --muted:#64748b;
  color-scheme: light;
}
/* Force a consistent light palette so inherited dark-theme white text
   never appears on white cards, inputs, or page backgrounds. */
html, body, .stApp, [data-testid="stAppViewContainer"],
[data-testid="stMain"], [data-testid="stMainBlockContainer"] {
  background:#f8fafc !important;
  color:#1e293b !important;
}
.stApp, .stApp p, .stApp span, .stApp label, .stApp li,
.stApp h1, .stApp h2, .stApp h3, .stApp h4,
.stApp [data-testid="stMarkdownContainer"],
.stApp [data-testid="stCaptionContainer"],
.stApp [data-testid="stWidgetLabel"] {
  color:#1e293b;
}
.stApp [data-testid="stCaptionContainer"] {color:#64748b !important;}
.block-container {padding-top: 1.1rem; padding-bottom: 2rem; max-width: 100%;}
[data-testid="stSidebar"] {
  background:#f1f5f9 !important;
  color:#1e293b !important;
}
[data-testid="stSidebar"] * {color:#1e293b !important;}
[data-testid="stMetric"] {
  background:#ffffff !important; color:#1e293b !important;
  border:1px solid #e5eaf1; padding:14px 16px;
  border-radius:12px; min-width:0; overflow-wrap:anywhere;
}
[data-testid="stMetric"] label,
[data-testid="stMetric"] [data-testid="stMetricLabel"],
[data-testid="stMetric"] [data-testid="stMetricValue"],
[data-testid="stMetric"] [data-testid="stMetricDelta"] {
  color:#1e293b !important;
}
.stTextInput input, .stNumberInput input, .stDateInput input,
.stTimeInput input, .stTextArea textarea,
[data-baseweb="select"] > div,
[data-baseweb="input"] > div,
[data-baseweb="textarea"] {
  background:#ffffff !important;
  color:#1e293b !important;
  border-color:#cbd5e1 !important;
}
input, textarea {color:#1e293b !important; caret-color:#1e293b !important;}
[data-baseweb="select"] *, [data-baseweb="popover"] *,
[role="listbox"] *, [role="option"] {
  color:#1e293b !important;
}
[data-testid="stDataFrame"], [data-testid="stTable"] {max-width:100%; overflow-x:auto;}
[data-testid="stPlotlyChart"] {width:100%; max-width:100%; overflow:hidden;}
.stButton button, .stDownloadButton button {
  white-space:normal !important;
  color:#ffffff !important;
  background:#1f5a94 !important;
  border:1px solid #1f5a94 !important;
}
.stButton button:hover, .stDownloadButton button:hover {
  background:#174675 !important;
  border-color:#174675 !important;
}
.stButton button p, .stDownloadButton button p {color:#ffffff !important;}
[data-testid="stAlert"] * {color:inherit;}

@media (max-width: 768px) {
  .block-container {padding-left: .75rem !important; padding-right: .75rem !important; padding-top: .6rem !important;}
  [data-testid="stHorizontalBlock"] {flex-wrap:wrap !important; gap:.55rem !important;}
  [data-testid="stHorizontalBlock"] > [data-testid="column"] {
    flex: 1 1 100% !important; min-width: 100% !important; width:100% !important;
  }
  [data-testid="stMetric"] {padding:10px 12px !important;}
  [data-testid="stMetricValue"] {font-size:1.35rem !important;}
  h1 {font-size:1.65rem !important; line-height:1.2 !important;}
  h2 {font-size:1.35rem !important;}
  h3 {font-size:1.12rem !important;}
  [data-testid="stDataFrame"] {font-size:.82rem;}
  [data-testid="stSidebar"] {width:min(88vw, 340px) !important;}
  .stButton button, .stDownloadButton button {width:100% !important;}
}
</style>
""", unsafe_allow_html=True)


# ------------------------------ Helpers -------------------------------------
def empty_df(columns: list[str]) -> pd.DataFrame:
    return pd.DataFrame(columns=columns)


def safe_series(frame: pd.DataFrame, col: str) -> pd.Series:
    if col in frame.columns:
        return frame[col].fillna("").astype(str)
    return pd.Series([""] * len(frame), index=frame.index, dtype=str)


def load_workbook(file_bytes: bytes):
    book = pd.ExcelFile(io.BytesIO(file_bytes))
    required = {"Arms Master", "Shop Master", "Sales"}
    missing = required - set(book.sheet_names)
    if missing:
        raise ValueError("Workbook is missing sheets: " + ", ".join(sorted(missing)))
    arms = pd.read_excel(book, "Arms Master", dtype=str).fillna("")
    shops = pd.read_excel(book, "Shop Master", dtype=str).fillna("")
    sales = pd.read_excel(book, "Sales", dtype=str).fillna("")
    if "Date" in sales:
        sales["Date"] = pd.to_datetime(sales["Date"], errors="coerce", dayfirst=True)
    else:
        sales["Date"] = pd.NaT
    if "Quantity" in sales:
        sales["Quantity"] = pd.to_numeric(sales["Quantity"], errors="coerce").fillna(0)
    else:
        sales["Quantity"] = 0
    return arms, shops, sales



def norm(value) -> str:
    """Normalize identifiers/text for conservative comparisons."""
    return " ".join(str(value or "").strip().casefold().split())


def make_case_id(category: str, source: str, reference: str) -> str:
    raw = "|".join([norm(category), norm(source), norm(reference)])
    return "DISC-" + hashlib.sha1(raw.encode("utf-8")).hexdigest()[:10].upper()


def build_auto_discrepancies(
    arms: pd.DataFrame,
    shops: pd.DataFrame,
    sales: pd.DataFrame,
    physical_reports: dict,
    inspections: list,
    verifications: dict,
    submissions: list,
) -> pd.DataFrame:
    """Build discrepancy register from source records and workflow findings.

    This deliberately does not create cases from a manual discrepancy-entry form.
    It compares only fields that actually exist; uncertain weapon matching is
    not guessed because Sales has no weapon serial number in the supplied schema.
    """
    found = []

    def add(category, source, reference, description, *, uin="", weapon="", tx="", shop="", thana="", priority="Normal", evidence=""):
        case_id = make_case_id(category, source, reference)
        found.append({
            "Case ID": case_id, "Category": category, "Source": source,
            "UIN": str(uin), "Weapon / Type": str(weapon),
            "Transaction ID": str(tx), "Shop": str(shop), "Thana": str(thana),
            "Priority": priority, "Finding": description,
            "Evidence": evidence, "Reference": str(reference),
        })

    # Build source lookups using the complete, unfiltered workbook.
    arms_uin = {}
    if "UIN" in arms.columns:
        for _, row in arms.iterrows():
            key = norm(row.get("UIN", ""))
            if key:
                arms_uin.setdefault(key, []).append(row)
    shops_id = {}
    if "Shop ID" in shops.columns:
        for _, row in shops.iterrows():
            key = norm(row.get("Shop ID", ""))
            if key:
                shops_id.setdefault(key, []).append(row)

    # 1. Sales transactions: unmatched licence, shop, jurisdiction and data mismatches.
    if not sales.empty:
        for idx, row in sales.iterrows():
            txid = str(row.get("Transaction ID", "")).strip()
            uin = str(row.get("UIN", "")).strip()
            shop_id = str(row.get("Shop ID", "")).strip()
            thana = str(row.get("Thana", "")).strip()
            name = str(row.get("Name", "")).strip()
            weapon_type = str(row.get("Weapon Type", "")).strip()
            tx_ref = txid or f"sales-row-{idx}"

            matches = arms_uin.get(norm(uin), []) if uin else []
            if uin and not matches:
                add("Transaction UIN absent from Arms Master", "Ammunition Sales", tx_ref,
                    f"Transaction {tx_ref} refers to UIN {uin}, which is not present in Arms Master.",
                    uin=uin, tx=txid, shop=str(row.get("Shop Name", shop_id)), thana=thana,
                    priority="High", evidence=f"Sales row {idx + 2}; holder={name}; weapon type={weapon_type}")
            elif matches:
                # One UIN can legitimately have multiple weapon rows. Compare
                # licence-holder fields once and compare weapon type against all
                # weapon rows; do not treat repeated UIN as a duplicate by itself.
                master = matches[0]
                master_name = str(master.get("Application Name", "")).strip()
                master_thana = str(master.get("Police Station", "")).strip()
                master_weapon_types = sorted({str(m.get("Weapon", "")).strip() for m in matches if str(m.get("Weapon", "")).strip()})
                if name and master_name and norm(name) != norm(master_name):
                    add("Transaction holder-name mismatch", "Ammunition Sales vs Arms Master", tx_ref,
                        f"Transaction holder name '{name}' differs from master name '{master_name}' for UIN {uin}.",
                        uin=uin, tx=txid, shop=str(row.get("Shop Name", shop_id)), thana=thana,
                        priority="High", evidence=f"Master={master_name}; transaction={name}")
                if thana and master_thana and norm(thana) != norm(master_thana):
                    add("Transaction police-station mismatch", "Ammunition Sales vs Arms Master", tx_ref,
                        f"Transaction thana '{thana}' differs from Arms Master police station '{master_thana}' for UIN {uin}.",
                        uin=uin, tx=txid, shop=str(row.get("Shop Name", shop_id)), thana=thana,
                        priority="High", evidence=f"Master thana={master_thana}; transaction thana={thana}")
                if weapon_type and master_weapon_types and not any(norm(weapon_type) == norm(x) for x in master_weapon_types):
                    add("Transaction weapon-type mismatch", "Ammunition Sales vs Arms Master", tx_ref,
                        f"Transaction weapon type '{weapon_type}' does not match any weapon description recorded for UIN {uin}; verify the weapon assignment.",
                        uin=uin, weapon=weapon_type, tx=txid, shop=str(row.get("Shop Name", shop_id)), thana=thana,
                        priority="Normal", evidence=f"Master weapon descriptions={'; '.join(master_weapon_types)}; transaction weapon type={weapon_type}")

            shop_matches = shops_id.get(norm(shop_id), []) if shop_id else []
            if shop_id and not shop_matches:
                add("Transaction shop absent from Shop Master", "Ammunition Sales", tx_ref,
                    f"Transaction {tx_ref} refers to Shop ID {shop_id}, which is not present in Shop Master.",
                    uin=uin, tx=txid, shop=str(row.get("Shop Name", shop_id)), thana=thana,
                    priority="High", evidence=f"Sales row {idx + 2}; Shop ID={shop_id}")
            elif len(shop_matches) > 1:
                add("Duplicate Shop ID in Shop Master", "Shop Master + Ammunition Sales", shop_id,
                    f"Shop ID {shop_id} appears more than once in Shop Master.",
                    uin=uin, tx=txid, shop=str(row.get("Shop Name", shop_id)), thana=thana,
                    priority="High", evidence=f"Matching Shop Master rows={len(shop_matches)}")
            elif shop_matches:
                shop_row = shop_matches[0]
                shop_district = str(shop_row.get("District ID", "")).strip()
                holder_districts = sorted({str(m.get("District ID", "")).strip() for m in matches if str(m.get("District ID", "")).strip()})
                if shop_district and holder_districts and all(norm(d) != norm(shop_district) for d in holder_districts):
                    add("Out-of-district licence holder sale", "Ammunition Sales vs Arms Master + Shop Master", tx_ref,
                        f"Shop {row.get('Shop Name', shop_id)} is in district '{shop_district}', while licence UIN {uin} is registered in district(s) {', '.join(holder_districts)}.",
                        uin=uin, tx=txid, shop=str(row.get("Shop Name", shop_id)), thana=thana,
                        priority="High", evidence=f"Licence holder District ID={'; '.join(holder_districts)}; Shop District ID={shop_district}")

        # Duplicate transaction IDs are data-integrity findings.
        if "Transaction ID" in sales.columns:
            txids = sales["Transaction ID"].astype(str).str.strip()
            dupes = txids[(txids != "") & txids.duplicated(keep=False)]
            for txid in sorted(dupes.unique()):
                add("Duplicate Transaction ID", "Ammunition Sales", txid,
                    f"Transaction ID {txid} occurs {int((txids == txid).sum())} times in Sales.",
                    tx=txid, priority="High", evidence="Duplicate transaction identifier in source sheet.")

    # 2. Field verification: discrepancy results are surfaced automatically.
    for key, report in (physical_reports or {}).items():
        result = str(report.get("status", "")).strip()
        if result == "Discrepancy":
            uin = str(report.get("uin", ""))
            weapon = str(report.get("weapon_number", "") or report.get("weapon", ""))
            add("Physical verification mismatch", "Physical Verification", key,
                f"Field verification for UIN {uin} / weapon {weapon} was marked Discrepancy.",
                uin=uin, weapon=weapon, priority="High", evidence=str(report.get("remarks", "")))
        if report.get("out_of_jurisdiction") == "Yes":
            uin = str(report.get("uin", ""))
            weapon = str(report.get("weapon_number", "") or report.get("weapon", ""))
            add("Weapon outside assigned jurisdiction", "Physical Verification", key,
                f"Physical verification reports UIN {uin} / weapon {weapon} outside the assigned jurisdiction.",
                uin=uin, weapon=weapon, priority="High", evidence=str(report.get("remarks", "")))

    # 3. Stock variances: generated from saved inspection snapshots, not manually entered cases.
    for inspection in inspections or []:
        variance = int(inspection.get("variance", 0) or 0)
        if variance != 0:
            ref = str(inspection.get("inspection_id", ""))
            add("Shop stock mismatch", "Shop Inspection", ref,
                f"Shop {inspection.get('shop_name', inspection.get('shop_id', ''))}: physical closing stock differs from calculated closing stock by {variance:+d}.",
                shop=str(inspection.get("shop_name", inspection.get("shop_id", ""))),
                priority="High", evidence=f"Expected closing={inspection.get('expected_closing')}; physical closing={inspection.get('physical_closing')}; category={inspection.get('category')}; item={inspection.get('item_type')}")

    # 4. A transaction marked discrepant / quantity mismatch during verification.
    sales_by_id = {}
    if "Transaction ID" in sales.columns:
        sales_by_id = {str(r.get("Transaction ID", "")).strip(): r for _, r in sales.iterrows()}
    for txid, verification in (verifications or {}).items():
        if verification.get("status") == "Discrepancy":
            row = sales_by_id.get(str(txid), {})
            add("Transaction verification discrepancy", "Transaction Verification", txid,
                f"Transaction {txid} was marked Discrepancy during verification.",
                uin=str(row.get("UIN", "")) if hasattr(row, "get") else "",
                tx=str(txid), shop=str(row.get("Shop Name", "")) if hasattr(row, "get") else "",
                thana=str(row.get("Thana", "")) if hasattr(row, "get") else "",
                priority="High", evidence=str(verification.get("remarks", "")))
        elif txid in sales_by_id and verification.get("observed_quantity") is not None:
            expected = pd.to_numeric(sales_by_id[txid].get("Quantity", 0), errors="coerce")
            observed = pd.to_numeric(verification.get("observed_quantity"), errors="coerce")
            if pd.notna(expected) and pd.notna(observed) and float(expected) != float(observed):
                row = sales_by_id[txid]
                add("Verified quantity differs from transaction", "Transaction Verification", txid,
                    f"Transaction {txid}: source quantity {int(expected)} differs from verified quantity {int(observed)}.",
                    uin=str(row.get("UIN", "")), tx=str(txid), shop=str(row.get("Shop Name", "")),
                    thana=str(row.get("Thana", "")), priority="High",
                    evidence=str(verification.get("remarks", "")))

    # 5. Proposed new weapons from field officers become auto-listed for approval review.
    for proposal in submissions or []:
        ref = str(proposal.get("Proposal ID", ""))
        add("New weapon reported; master inclusion pending", "Field Proposal", ref,
            f"A new weapon / licence proposal for UIN {proposal.get('UIN', '')} was submitted and is awaiting approval.",
            uin=str(proposal.get("UIN", "")), weapon=str(proposal.get("Weapon Number", "")),
            thana=str(proposal.get("Police Station", "")), priority="Normal",
            evidence=str(proposal.get("Note", "")))

    if not found:
        return empty_df(["Case ID", "Category", "Source", "UIN", "Weapon / Type", "Transaction ID", "Shop", "Thana", "Priority", "Finding", "Evidence", "Reference"])
    return pd.DataFrame(found).drop_duplicates(subset=["Case ID"]).sort_values(["Priority", "Category"], ascending=[True, True]).reset_index(drop=True)

def status_badge(status: str):
    color = {
        "Verified": "🟢", "Pending": "🟡", "Discrepancy": "🔴",
        "Under Review": "🟠", "Resolved": "🟢", "Closed": "⚫",
        "Approved": "🟢", "Rejected": "🔴",
    }.get(status, "⚪")
    st.write(f"{color} **{status}**")


def csv_download(frame: pd.DataFrame, filename: str, label: str = "Download CSV"):
    st.download_button(
        label, frame.to_csv(index=False).encode("utf-8-sig"),
        file_name=filename, mime="text/csv",
    )


def weapon_report_key(row) -> str:
    return f"{str(row.get('UIN', '')).strip()}|{str(row.get('Weapon Number', '')).strip()}|{str(row.get('Weapon', '')).strip()}"


def verification_display(report: dict):
    status = str(report.get("status", "Pending") or "Pending")
    icon = {"Verified": "🟢", "Discrepancy": "🔴", "Under Review": "🟠", "Pending": "🟡", "Not Available": "⚪"}.get(status, "⚪")
    return f"{icon} {status}"


def safe_int(value, default=0):
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return default


# ------------------------------ Session state -------------------------------
defaults = {
    "role": "District Admin",
    "page": "Dashboard",
    "verifications": {},
    "physical_reports": {},
    "inspections": [],
    "case_updates": {},
    "submissions": [],
    "approval_log": [],
    "selected_uin": "",
    "selected_transaction": "",
    "selected_shop": "",
    "selected_weapon": "",
    "shop_additions": [],
    "show_shop_report": False,
}
for key, value in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = value


# ------------------------------ Sidebar --------------------------------------
st.sidebar.markdown("## 🛡️ Arms Monitoring")
st.sidebar.caption("DISTRICT WORKSPACE · UI PREVIEW")
role_options = ["District Admin", "District Nodal", "Thana Nodal", "Beat Officer"]
st.sidebar.selectbox("Preview role", role_options, key="role")
st.sidebar.caption("Role selector is for UI demonstration only; it is not authentication.")
st.sidebar.divider()

st.sidebar.markdown("### Data source")
uploaded = st.sidebar.file_uploader(
    "Upload Excel workbook", type=["xlsx"], help="Required sheets: Arms Master, Shop Master, Sales"
)
workbook_bytes = None
if uploaded is not None:
    workbook_bytes = uploaded.getvalue()
elif DEFAULT_WORKBOOK.exists():
    workbook_bytes = DEFAULT_WORKBOOK.read_bytes()

if workbook_bytes:
    try:
        arms_all, shops_all, sales_all = load_workbook(workbook_bytes)
        st.sidebar.success("Workbook loaded")
    except Exception as exc:
        st.sidebar.error(f"Workbook error: {exc}")
        arms_all = empty_df(["UIN", "Application Name", "Police Station", "beat", "Weapon Number", "Weapon"])
        shops_all = empty_df(["Shop ID", "Shop Name", "Police Station"])
        sales_all = empty_df(["Transaction ID", "Shop ID", "Shop Name", "Date", "UIN", "Name", "Thana", "Quantity", "Ammunition Type"])
else:
    arms_all = empty_df(["UIN", "Application Name", "Police Station", "beat", "Weapon Number", "Weapon"])
    shops_all = empty_df(["Shop ID", "Shop Name", "Police Station"])
    sales_all = empty_df(["Transaction ID", "Shop ID", "Shop Name", "Date", "UIN", "Name", "Thana", "Quantity", "Ammunition Type"])
    st.sidebar.info("No workbook loaded. Upload the demo Excel to populate tables and charts.")

# Newly entered shops are available throughout this preview session.
if st.session_state.shop_additions:
    additions_df = pd.DataFrame(st.session_state.shop_additions)
    shops_all = pd.concat([shops_all, additions_df], ignore_index=True).fillna("")

st.sidebar.divider()
st.sidebar.markdown("### Filters")
thana_values = sorted(set(safe_series(arms_all, "Police Station")) | set(safe_series(sales_all, "Thana")))
thana_values = [x for x in thana_values if x.strip()]
selected_thanas = st.sidebar.multiselect("थाना", thana_values, default=thana_values)
valid_dates = sales_all["Date"].dropna() if "Date" in sales_all else pd.Series(dtype="datetime64[ns]")
if not valid_dates.empty:
    dmin, dmax = valid_dates.min().date(), valid_dates.max().date()
    date_range = st.sidebar.date_input("Transaction date", value=(dmin, dmax), min_value=dmin, max_value=dmax)
else:
    date_range = ()

# Role-scoped UI preview. Actual access control must be enforced in the backend.
arms = arms_all.copy()
shops = shops_all.copy()
sales = sales_all.copy()
if selected_thanas:
    if "Police Station" in arms.columns:
        arms = arms[safe_series(arms, "Police Station").isin(selected_thanas)]
    if "Police Station" in shops.columns:
        shops = shops[safe_series(shops, "Police Station").isin(selected_thanas)]
    if "Thana" in sales.columns:
        sales = sales[safe_series(sales, "Thana").isin(selected_thanas)]
if isinstance(date_range, (tuple, list)) and len(date_range) == 2 and "Date" in sales.columns:
    sales = sales[sales["Date"].dt.date.between(date_range[0], date_range[1])]

if st.sidebar.button("Reset demo session", use_container_width=True):
    for k in ["verifications", "physical_reports", "inspections", "case_updates", "submissions", "approval_log"]:
        st.session_state[k] = {} if k in ["verifications", "physical_reports", "case_updates"] else []
    st.rerun()

st.sidebar.divider()
st.sidebar.warning(
    "UI PREVIEW ONLY. Form entries are stored in this browser session and disappear when the session resets. "
    "Do not enter real Aadhaar, mobile, address or arms-licence data."
)


# ------------------------------ Header ---------------------------------------
header_left, header_right = st.columns([4, 1])
with header_left:
    st.title("जिला शस्त्र निगरानी प्रणाली")
    st.caption("Arms Licence · Ammunition Transactions · Shop Inspection · Physical Verification")
with header_right:
    st.markdown(f"**{st.session_state.role}**")
    st.caption("Preview workspace")
st.divider()

nav = [
    "Dashboard", "Arms Master", "Weapon Details", "Shop Management", "Ammunition Sales",
    "Transaction Verification", "Physical Verification", "Discrepancies",
    "Approval Queue", "Reports & Audit",
]
# Main-area navigation remains visible on phones; sidebar is reserved for data filters.
st.session_state.page = st.selectbox(
    "खोलें / Open section",
    nav,
    index=nav.index(st.session_state.page) if st.session_state.page in nav else 0,
    key="main_page_navigation",
)
page = st.session_state.page


# ------------------------------ Dashboard ------------------------------------
if page == "Dashboard":
    st.subheader("District overview")
    verified_ids = {k for k, v in st.session_state.verifications.items() if v.get("status") == "Verified"}
    pending_tx = max(len(sales) - sum(str(x) in verified_ids for x in safe_series(sales, "Transaction ID")), 0)
    auto_cases = build_auto_discrepancies(arms_all, shops_all, sales_all, st.session_state.physical_reports, st.session_state.inspections, st.session_state.verifications, st.session_state.submissions)
    open_cases = sum(1 for _, x in auto_cases.iterrows() if st.session_state.case_updates.get(x["Case ID"], {}).get("Status", "Open") not in ["Resolved", "Closed"])
    k = st.columns(4)
    k[0].metric("Registered weapons / licence rows", f"{len(arms):,}")
    k[1].metric("Shops", f"{len(shops):,}")
    k[2].metric("Ammunition transactions", f"{len(sales):,}")
    k[3].metric("Open discrepancies", f"{open_cases:,}")
    k = st.columns(3)
    k[0].metric("Verified transactions", f"{len(verified_ids):,}")
    k[1].metric("Pending transaction checks", f"{pending_tx:,}")
    k[2].metric("Physical verification reports", f"{len(st.session_state.physical_reports):,}")

    left, right = st.columns(2)
    with left:
        st.markdown("#### Thana-wise ammunition transactions")
        if not sales.empty and "Thana" in sales.columns:
            summary = sales.groupby("Thana", dropna=False).size().reset_index(name="Transactions").sort_values("Transactions", ascending=False)
            st.plotly_chart(px.bar(summary, x="Thana", y="Transactions"), use_container_width=True)
        else:
            st.info("Load the workbook to see thana-wise analytics.")
    with right:
        st.markdown("#### Monthly transaction trend")
        if not sales.empty and sales["Date"].notna().any():
            monthly = sales.dropna(subset=["Date"]).assign(Month=lambda x: x["Date"].dt.to_period("M").astype(str)).groupby("Month").size().reset_index(name="Transactions")
            st.plotly_chart(px.line(monthly, x="Month", y="Transactions", markers=True), use_container_width=True)
        else:
            st.info("No dated transaction records available.")

    st.markdown("#### Recent transactions")
    if not sales.empty:
        st.dataframe(sales.head(12), use_container_width=True, hide_index=True)
    else:
        st.info("No transaction data in the current view.")


# ------------------------------ Arms Master ----------------------------------
elif page == "Arms Master":
    st.subheader("Arms master")
    q = st.text_input("Search UIN / holder / weapon number / thana / beat")
    view = arms.copy()
    searchable = [c for c in ["UIN", "Application Name", "Weapon Number", "Weapon", "Police Station", "beat", "Present Address"] if c in view]
    if q.strip() and searchable:
        mask = pd.Series(False, index=view.index)
        for col in searchable:
            mask |= view[col].astype(str).str.contains(q.strip(), case=False, na=False, regex=False)
        view = view[mask]

    # Add current physical-verification status and date to every weapon row.
    if not view.empty:
        view["Verification Status"] = view.apply(
            lambda r: verification_display(st.session_state.physical_reports.get(weapon_report_key(r), {})), axis=1
        )
        view["Verification Date"] = view.apply(
            lambda r: st.session_state.physical_reports.get(weapon_report_key(r), {}).get("verified_on", "—"), axis=1
        )

    display_cols = [c for c in [
        "UIN", "Application Name", "Police Station", "halka chowki", "beat",
        "Weapon Number", "Weapon", "Valid Up To", "Contact No.",
        "Verification Status", "Verification Date"
    ] if c in view]
    st.caption(f"{len(view):,} weapon / licence records")
    st.dataframe(view[display_cols] if display_cols else view, use_container_width=True, hide_index=True)

    if not view.empty and "UIN" in view:
        weapon_options = []
        row_lookup = {}
        for _, r in view.iterrows():
            key = weapon_report_key(r)
            label = f"{r.get('UIN','')} | {r.get('Weapon Number','No serial')} | {r.get('Weapon','Weapon type unknown')}"
            weapon_options.append(label)
            row_lookup[label] = key
        selected_label = st.selectbox("Select a weapon to open complete details", weapon_options)
        c1, c2 = st.columns(2)
        if c1.button("Open full weapon details", type="primary", use_container_width=True):
            st.session_state.selected_weapon = row_lookup[selected_label]
            st.session_state.page = "Weapon Details"
            st.rerun()
        if c2.button("Open physical verification", use_container_width=True):
            selected_row = view[view.apply(lambda r: weapon_report_key(r) == row_lookup[selected_label], axis=1)].iloc[0]
            st.session_state.selected_uin = str(selected_row.get("UIN", ""))
            st.session_state.selected_weapon = row_lookup[selected_label]
            st.session_state.page = "Physical Verification"
            st.rerun()

    if not view.empty:
        csv_download(view, "arms_master_filtered.csv", "Download filtered arms list")


# ------------------------------ Weapon Details -------------------------------
elif page == "Weapon Details":
    st.subheader("Complete weapon / licence details")
    if arms.empty:
        st.info("No arms master records are available.")
    else:
        weapon_rows = arms.copy()
        labels = []
        lookup = {}
        for _, r in weapon_rows.iterrows():
            key = weapon_report_key(r)
            label = f"{r.get('UIN','')} | {r.get('Weapon Number','No serial')} | {r.get('Weapon','Weapon type unknown')}"
            labels.append(label)
            lookup[label] = key
        current_key = st.session_state.selected_weapon
        default_label = next((x for x in labels if lookup[x] == current_key), labels[0])
        selected_label = st.selectbox("Choose licence / weapon", labels, index=labels.index(default_label))
        selected_key = lookup[selected_label]
        st.session_state.selected_weapon = selected_key
        selected_row = weapon_rows[weapon_rows.apply(lambda r: weapon_report_key(r) == selected_key, axis=1)].iloc[0]

        left, right = st.columns([2, 1])
        with left:
            st.markdown("#### Registered details")
            details = pd.DataFrame({
                "Field": [str(c) for c in selected_row.index],
                "Registered value": [str(selected_row.get(c, "")) for c in selected_row.index],
            })
            st.dataframe(details, use_container_width=True, hide_index=True, height=560)
        with right:
            st.markdown("#### Verification status")
            report = st.session_state.physical_reports.get(selected_key, {})
            st.write(verification_display(report))
            st.write(f"**Verification date:** {report.get('verified_on', 'Not yet verified')}")
            if report:
                st.write(f"**Ammunition as per licence:** {report.get('licensed_ammunition', '—')}")
                st.write(f"**Physical rounds counted:** {report.get('physical_rounds', '—')}")
                st.write(f"**Rounds used:** {report.get('used_rounds', '—')}")
                st.write(f"**Total accounted:** {report.get('total_accounted', '—')}")
                st.write(f"**Remarks:** {report.get('remarks', '')}")
            if st.button("Go to physical verification", type="primary", use_container_width=True):
                st.session_state.selected_uin = str(selected_row.get("UIN", ""))
                st.session_state.page = "Physical Verification"
                st.rerun()

        st.markdown("#### Ammunition transactions linked to this licence")
        linked = sales_all[safe_series(sales_all, "UIN") == str(selected_row.get("UIN", ""))].copy()
        if not linked.empty:
            st.dataframe(linked, use_container_width=True, hide_index=True)
        else:
            st.info("No ammunition transactions are linked to this UIN.")


# ------------------------------ Shop Management -----------------------------
elif page == "Shop Management":
    st.subheader("Arms shop management")
    st.markdown("#### Shop register")
    st.dataframe(shops, use_container_width=True, hide_index=True)

    shop_ids = safe_series(shops, "Shop ID").tolist() if not shops.empty else []
    shop_ids = [x for x in shop_ids if x.strip()]
    shop_ids = list(dict.fromkeys(shop_ids))
    shop_options = shop_ids + ["__OTHER__"]

    if not shop_options:
        shop_options = ["__OTHER__"]
    shop_choice = st.selectbox(
        "Select existing shop",
        shop_options,
        index=shop_options.index(st.session_state.selected_shop) if st.session_state.selected_shop in shop_options else 0,
        format_func=lambda x: "Other — add a new shop" if x == "__OTHER__" else (
            f"{shops.loc[shops['Shop ID'].astype(str) == x, 'Shop Name'].iloc[0]} ({x})"
            if not shops.empty and "Shop Name" in shops and (shops["Shop ID"].astype(str) == x).any() else x
        ),
    )

    if shop_choice == "__OTHER__":
        st.markdown("#### Add a shop")
        st.caption("Select Other to enter a shop not already present in the Shop Master. It will be available in this preview session.")
        with st.form("add_shop_form"):
            c1, c2 = st.columns(2)
            new_shop_id = c1.text_input("Shop ID")
            new_shop_name = c2.text_input("Shop name")
            new_address = c1.text_input("Shop address")
            new_thana = c2.text_input("Police station")
            new_licence = c1.text_input("Shop licence number")
            new_valid = c2.text_input("Licence valid date")
            new_owner = c1.text_input("Owner name")
            new_owner_address = c2.text_input("Owner address")
            new_mobile = c1.text_input("Mobile number")
            new_aadhaar = c2.text_input("Aadhaar number (demo only)")
            new_district = c1.text_input("District ID")
            add_shop = st.form_submit_button("Add shop to session", type="primary")
        if add_shop:
            if not new_shop_id.strip() or not new_shop_name.strip():
                st.error("Shop ID and shop name are required.")
            elif new_shop_id.strip() in shop_ids:
                st.error("This Shop ID already exists. Select it from the existing shop list.")
            else:
                st.session_state.shop_additions.append({
                    "Shop ID": new_shop_id.strip(), "Shop Name": new_shop_name.strip(),
                    "Address": new_address.strip(), "Police Station": new_thana.strip(),
                    "Shop Licence No.": new_licence.strip(), "Valid Date": new_valid.strip(),
                    "Owner Name": new_owner.strip(), "Owner Address": new_owner_address.strip(),
                    "Mobile No.": new_mobile.strip(), "Aadhaar No.": new_aadhaar.strip(),
                    "Data Type": "Session entry", "District ID": new_district.strip(),
                })
                st.session_state.selected_shop = new_shop_id.strip()
                st.success("Shop added to the current preview session.")
                st.rerun()
    else:
        st.session_state.selected_shop = shop_choice
        shop_rows = shops[shops["Shop ID"].astype(str) == shop_choice] if "Shop ID" in shops else pd.DataFrame()
        if not shop_rows.empty:
            shop_row = shop_rows.iloc[0]
            st.markdown("#### Shop details")
            basic_cols = [c for c in ["Shop ID", "Shop Name", "Address", "Police Station", "Shop Licence No.", "Valid Date", "Owner Name", "Owner Address", "Mobile No."] if c in shop_row.index]
            basic = pd.DataFrame({"Field": basic_cols, "Details": [str(shop_row.get(c, "")) for c in basic_cols]})
            st.dataframe(basic, use_container_width=True, hide_index=True)

            shop_sales = sales_all.copy()
            if "Shop ID" in shop_sales:
                shop_sales = shop_sales[shop_sales["Shop ID"].astype(str) == shop_choice]
            elif "Shop Name" in shop_sales:
                shop_sales = shop_sales[safe_series(shop_sales, "Shop Name") == str(shop_row.get("Shop Name", ""))]
            st.markdown("#### All ammunition transactions for this shop")
            tx_count = len(shop_sales)
            qty_total = int(pd.to_numeric(shop_sales.get("Quantity", pd.Series(dtype=float)), errors="coerce").fillna(0).sum())
            m1, m2, m3 = st.columns(3)
            m1.metric("Number of sales", f"{tx_count:,}")
            m2.metric("Ammunition sold", f"{qty_total:,} rounds")
            m3.metric("Ammunition types", f"{shop_sales['Ammunition Type'].nunique() if 'Ammunition Type' in shop_sales else 0:,}")
            if not shop_sales.empty:
                st.dataframe(shop_sales.sort_values("Date", ascending=False) if "Date" in shop_sales else shop_sales, use_container_width=True, hide_index=True)
            else:
                st.info("No sales transactions are linked to this shop.")

            if st.button("Open shop verification report", type="primary"):
                st.session_state.show_shop_report = True
                st.rerun()

            if st.session_state.show_shop_report and st.session_state.selected_shop == shop_choice:
                st.markdown("#### Shop verification report")
                shop_inspections = sorted(
                    [x.copy() for x in st.session_state.inspections if str(x.get("shop_id", "")) == shop_choice],
                    key=lambda x: str(x.get("date", ""))
                )
                if shop_inspections:
                    # Derive transaction counts and rounds sold between consecutive inspection dates.
                    for i, inspection in enumerate(shop_inspections):
                        current_date = pd.to_datetime(inspection.get("date"), errors="coerce")
                        previous_date = pd.to_datetime(shop_inspections[i - 1].get("date"), errors="coerce") if i > 0 else pd.NaT
                        period_sales = shop_sales.copy()
                        if "Date" in period_sales and pd.notna(current_date):
                            period_sales = period_sales[period_sales["Date"].notna() & (period_sales["Date"] <= current_date)]
                            if pd.notna(previous_date):
                                period_sales = period_sales[period_sales["Date"] > previous_date]
                        inspection["transaction_count_in_period"] = len(period_sales)
                        inspection["transaction_rounds_in_period"] = int(
                            pd.to_numeric(period_sales.get("Quantity", pd.Series(dtype=float)), errors="coerce").fillna(0).sum()
                        )
                    report_df = pd.DataFrame(shop_inspections).rename(columns={
                        "date": "Inspection date", "category": "Stock category", "item_type": "Item / ammunition type",
                        "opening": "Opening stock", "receipts": "Receipts", "sales": "Sales / transfers out (entered)",
                        "transaction_count_in_period": "Number of sales since previous inspection",
                        "transaction_rounds_in_period": "Ammunition sold since previous inspection",
                        "other_outflows": "Other outflows", "expected_closing": "Expected closing stock",
                        "physical_closing": "Physical closing stock", "variance": "Variance",
                    })
                    show_cols = [c for c in [
                        "Inspection date", "Stock category", "Item / ammunition type",
                        "Opening stock", "Receipts", "Sales / transfers out (entered)",
                        "Number of sales since previous inspection", "Ammunition sold since previous inspection",
                        "Other outflows", "Expected closing stock", "Physical closing stock", "Variance", "remarks"
                    ] if c in report_df]
                    st.dataframe(report_df[show_cols], use_container_width=True, hide_index=True)
                else:
                    st.info("No stock inspection entries are available for this shop yet.")
                st.markdown("##### Transaction summary by ammunition type")
                if not shop_sales.empty and "Ammunition Type" in shop_sales:
                    type_summary = shop_sales.groupby("Ammunition Type", dropna=False).agg(
                        Number_of_sales=("Transaction ID", "count") if "Transaction ID" in shop_sales else ("Quantity", "count"),
                        Ammunition_sold=("Quantity", "sum"),
                    ).reset_index()
                    st.dataframe(type_summary, use_container_width=True, hide_index=True)

        with st.form("shop_inspection_form"):
            st.markdown("##### Record stock inspection snapshot")
            inspected_on = st.date_input("Inspection date", value=date.today())
            category = st.selectbox("Stock category", ["Ammunition", "Arms"])
            item_type = st.text_input("Bore / ammunition type / arms category")
            opening = st.number_input("Opening stock (as per register)", min_value=0, step=1)
            receipts = st.number_input("Receipts since opening", min_value=0, step=1)
            sales_qty = st.number_input("Sales / transfers out", min_value=0, step=1)
            other_out = st.number_input("Other outflows", min_value=0, step=1)
            physical = st.number_input("Physical closing stock", min_value=0, step=1)
            remarks = st.text_area("Inspection remarks")
            submitted = st.form_submit_button("Save inspection snapshot", type="primary")
        if submitted:
            expected = opening + receipts - sales_qty - other_out
            st.session_state.inspections.append({
                "inspection_id": f"INSP-{len(st.session_state.inspections)+1:04d}",
                "shop_id": shop_choice, "shop_name": str(shop_row.get("Shop Name", "")),
                "date": str(inspected_on), "category": category, "item_type": item_type,
                "opening": int(opening), "receipts": int(receipts), "sales": int(sales_qty),
                "other_outflows": int(other_out), "expected_closing": int(expected),
                "physical_closing": int(physical), "variance": int(physical - expected), "remarks": remarks,
            })
            st.success("Inspection snapshot added to this preview session.")
            if physical != expected:
                st.warning(f"Stock variance detected: {physical - expected:+d}")

    st.markdown("#### All shop inspection entries")
    if st.session_state.inspections:
        st.dataframe(pd.DataFrame(st.session_state.inspections), use_container_width=True, hide_index=True)
    else:
        st.info("No inspection snapshots recorded in this session.")


# ------------------------------ Ammunition Sales -----------------------------
elif page == "Ammunition Sales":
    st.subheader("Ammunition sale register")
    view = sales.copy()
    shop_values = ["All shops"]
    if not shops_all.empty and "Shop ID" in shops_all:
        shop_values += [x for x in safe_series(shops_all, "Shop ID").tolist() if x.strip()]
    shop_values = list(dict.fromkeys(shop_values))
    shop_lookup = {}
    for _, r in shops_all.iterrows():
        shop_lookup[str(r.get("Shop ID", ""))] = str(r.get("Shop Name", r.get("Shop ID", "")))
    chosen_shop = st.selectbox(
        "Select shop",
        shop_values,
        format_func=lambda x: "All shops" if x == "All shops" else f"{shop_lookup.get(x, x)} ({x})",
    )
    if chosen_shop != "All shops" and "Shop ID" in view:
        view = view[view["Shop ID"].astype(str) == chosen_shop]

    if "Ammunition Type" in view:
        types = sorted([x for x in safe_series(view, "Ammunition Type").unique() if x.strip()])
        chosen_types = st.multiselect("Ammunition type", types, default=types)
        view = view[safe_series(view, "Ammunition Type").isin(chosen_types)]

    if not view.empty and "Transaction ID" in view:
        view["Verification Status"] = view["Transaction ID"].astype(str).map(
            lambda x: verification_display(st.session_state.verifications.get(x, {}))
        )
        view["Verification Date"] = view["Transaction ID"].astype(str).map(
            lambda x: st.session_state.verifications.get(x, {}).get("verified_on", "—")
        )
    total_sales = len(view)
    total_rounds = int(pd.to_numeric(view.get("Quantity", pd.Series(dtype=float)), errors="coerce").fillna(0).sum())
    m1, m2 = st.columns(2)
    m1.metric("Number of sales", f"{total_sales:,}")
    m2.metric("Total ammunition sold", f"{total_rounds:,} rounds")

    st.markdown("#### Ammunition sold by type")
    if not view.empty and "Ammunition Type" in view:
        type_summary = view.groupby("Ammunition Type", dropna=False).agg(
            Number_of_sales=("Transaction ID", "count") if "Transaction ID" in view else ("Quantity", "count"),
            Ammunition_sold=("Quantity", "sum"),
        ).reset_index().rename(columns={"Ammunition Type": "Ammunition type", "Number_of_sales": "Number of sales", "Ammunition_sold": "Rounds sold"})
        st.dataframe(type_summary, use_container_width=True, hide_index=True)
    if view.empty:
        st.info("No sales records found for the selected shop and filters.")
    else:
        st.markdown("#### Transaction details")
        st.dataframe(view, use_container_width=True, hide_index=True)
        csv_download(view, "ammunition_sales_filtered.csv")


# ------------------------------ Transaction Verification ---------------------
elif page == "Transaction Verification":
    st.subheader("Transaction verification")
    st.caption("Select the hierarchy: Thana → Shop → Transaction. The date and thana filters above are applied first.")
    thana_col = "Thana" if "Thana" in sales.columns else None
    if sales.empty or not thana_col:
        st.info("No transaction rows available.")
    else:
        thana = st.selectbox("1. थाना", sorted(safe_series(sales, thana_col).unique()))
        thana_sales = sales[safe_series(sales, thana_col) == thana]
        shop_col = "Shop Name" if "Shop Name" in thana_sales.columns else "Shop ID"
        shop_names = sorted(safe_series(thana_sales, shop_col).unique())
        shop = st.selectbox("2. Shop", shop_names)
        shop_sales = thana_sales[safe_series(thana_sales, shop_col) == shop].copy()
        search = st.text_input("3. Search UIN / holder name / mobile / transaction ID")
        if search:
            fields = [c for c in ["Transaction ID", "UIN", "Name", "Contact No."] if c in shop_sales]
            mask = pd.Series(False, index=shop_sales.index)
            for c in fields:
                mask |= shop_sales[c].astype(str).str.contains(search, case=False, na=False, regex=False)
            shop_sales = shop_sales[mask]
        if "Transaction ID" in shop_sales:
            shop_sales["Verification Status"] = shop_sales["Transaction ID"].astype(str).map(
                lambda x: st.session_state.verifications.get(x, {}).get("status", "Pending")
            )
        st.dataframe(shop_sales, use_container_width=True, hide_index=True)
        if not shop_sales.empty and "Transaction ID" in shop_sales:
            txid = st.selectbox("Select transaction", shop_sales["Transaction ID"].astype(str).tolist())
            rec = shop_sales[shop_sales["Transaction ID"].astype(str) == txid].iloc[0]
            st.markdown("#### Transaction details")
            c = st.columns(4)
            for col, label in zip(c, ["UIN", "Name", "Quantity", "Ammunition Type"]):
                col.metric(label, str(rec.get(label, "—")))
            old = st.session_state.verifications.get(txid, {})
            with st.form("transaction_check_form"):
                status = st.selectbox("Verification status", ["Pending", "Verified", "Discrepancy", "Inconclusive"], index=["Pending", "Verified", "Discrepancy", "Inconclusive"].index(old.get("status", "Pending")))
                observed_qty = st.number_input("Quantity observed / supported by register", min_value=0, step=1, value=int(old.get("observed_quantity", 0)))
                remarks = st.text_area("Verification remarks", value=old.get("remarks", ""))
                save = st.form_submit_button("Save verification", type="primary")
            if save:
                st.session_state.verifications[txid] = {
                    "status": status, "observed_quantity": int(observed_qty),
                    "remarks": remarks, "thana": thana, "shop": shop,
                    "transaction_id": txid, "verified_on": str(date.today()),
                }
                st.success("Saved in this browser session only.")
                if status == "Discrepancy":
                    st.info("This finding is automatically added to the Discrepancies register.")


# ------------------------------ Physical Verification -----------------------
elif page == "Physical Verification":
    st.subheader("Physical verification")
    st.caption("Weapon-level verification. Ammunition reconciliation is automatic: physical rounds counted + rounds used are compared with the quantity recorded as per licence.")
    if arms.empty:
        st.info("No arms master records available.")
    else:
        uins = sorted([x for x in safe_series(arms, "UIN").unique() if x.strip()])
        default_uin = st.session_state.selected_uin if st.session_state.selected_uin in uins else (uins[0] if uins else "")
        uin = st.selectbox("Select UIN / licence holder", uins, index=uins.index(default_uin) if default_uin in uins else 0)
        holder_rows = arms[safe_series(arms, "UIN") == uin]
        if not holder_rows.empty:
            holder = holder_rows.iloc[0]
            st.markdown(f"**{holder.get('Application Name','')}** · {holder.get('Police Station','')} · Beat: {holder.get('beat','—')}")
            weapons = holder_rows.copy()
            weapon_labels = [f"{r.get('Weapon Number','No serial')} | {r.get('Weapon','Weapon type unknown')}" for _, r in weapons.iterrows()]
            preferred_key = st.session_state.selected_weapon
            preferred_idx = next((i for i, (_, r) in enumerate(weapons.iterrows()) if weapon_report_key(r) == preferred_key), 0)
            chosen_weapon = st.selectbox("Select individual weapon", weapon_labels, index=preferred_idx)
            weapon_idx = weapon_labels.index(chosen_weapon)
            weapon = weapons.iloc[weapon_idx]
            weapon_key = weapon_report_key(weapon)
            old = st.session_state.physical_reports.get(weapon_key, {})

            st.markdown("#### Ammunition reconciliation")
            st.caption("Enter all three quantities. The app will mark the verification as Discrepancy when counted rounds + used rounds do not equal the ammunition quantity recorded as per licence.")
            a1, a2, a3 = st.columns(3)
            licensed_ammunition = a1.number_input("Ammunition as per licence / record", min_value=0, step=1, value=safe_int(old.get("licensed_ammunition", 0)), key=f"lic_ammo_{hashlib.md5(weapon_key.encode()).hexdigest()}")
            physical_rounds = a2.number_input("Physical rounds counted", min_value=0, step=1, value=safe_int(old.get("physical_rounds", old.get("ammunition_count", 0))), key=f"physical_rounds_{hashlib.md5(weapon_key.encode()).hexdigest()}")
            used_rounds = a3.number_input("Rounds used", min_value=0, step=1, value=safe_int(old.get("used_rounds", 0)), key=f"used_rounds_{hashlib.md5(weapon_key.encode()).hexdigest()}")
            ammunition_checked = st.checkbox("Ammunition quantities checked and entered", value=bool(old.get("ammunition_checked", False)), key=f"ammo_checked_{hashlib.md5(weapon_key.encode()).hexdigest()}")
            total_accounted = int(physical_rounds + used_rounds)
            if ammunition_checked:
                auto_status = "Verified" if total_accounted == int(licensed_ammunition) else "Discrepancy"
                if auto_status == "Verified":
                    st.success(f"Automatic result: VERIFIED — {physical_rounds} counted + {used_rounds} used = {total_accounted}; licence record = {licensed_ammunition}.")
                else:
                    st.error(f"Automatic result: DISCREPANCY — {physical_rounds} counted + {used_rounds} used = {total_accounted}; licence record = {licensed_ammunition}; difference = {total_accounted - int(licensed_ammunition):+d}.")
            else:
                auto_status = "Pending"
                st.info("Mark the checkbox after entering all three quantities to calculate the automatic verification result.")

            with st.form("physical_verification_form"):
                st.markdown("##### Other physical verification findings")
                bore = st.text_input("Bore", value=old.get("bore", str(weapon.get("Weapon", ""))))
                last_purchase = st.date_input("Last ammunition purchase date", value=date.fromisoformat(old["last_purchase"]) if old.get("last_purchase") else date.today())
                shop_options = [""] + (safe_series(shops_all, "Shop Name").tolist() if not shops_all.empty else [])
                shop_options = list(dict.fromkeys(shop_options))
                current_shop = old.get("shop_name", "")
                shop_name = st.selectbox("Ammunition purchase shop", shop_options, index=shop_options.index(current_shop) if current_shop in shop_options else 0)
                shop_address = st.text_input("Shop address", value=old.get("shop_address", ""))
                mobile = st.text_input("Contact mobile", value=old.get("mobile", ""))
                out_of_jurisdiction = st.selectbox("Weapon outside jurisdiction?", ["No", "Yes"], index=1 if old.get("out_of_jurisdiction") == "Yes" else 0)
                remarks = st.text_area("Remarks", value=old.get("remarks", ""))
                save_report = st.form_submit_button("Save physical verification", type="primary")
            if save_report:
                if ammunition_checked:
                    final_status = auto_status
                else:
                    final_status = "Pending"
                st.session_state.physical_reports[weapon_key] = {
                    "uin": uin, "weapon_number": str(weapon.get("Weapon Number", "")),
                    "weapon": str(weapon.get("Weapon", "")), "bore": bore,
                    "last_purchase": str(last_purchase), "ammunition_count": int(physical_rounds),
                    "licensed_ammunition": int(licensed_ammunition), "physical_rounds": int(physical_rounds),
                    "used_rounds": int(used_rounds), "total_accounted": total_accounted,
                    "ammunition_checked": bool(ammunition_checked),
                    "shop_name": shop_name, "shop_address": shop_address, "mobile": mobile,
                    "out_of_jurisdiction": out_of_jurisdiction,
                    "status": final_status, "verified_on": str(date.today()) if ammunition_checked else "",
                    "remarks": remarks,
                }
                st.success(f"Physical verification saved. Status: {final_status}.")
                st.rerun()

        st.markdown("#### Verification register")
        if st.session_state.physical_reports:
            register = pd.DataFrame(st.session_state.physical_reports.values())
            if "verified_on" not in register:
                register["verified_on"] = ""
            st.dataframe(register, use_container_width=True, hide_index=True)
        else:
            st.info("No physical verification entries recorded yet.")


# ------------------------------ Discrepancies -------------------------------
elif page == "Discrepancies":
    st.subheader("Automatically detected discrepancy register")
    st.caption("Cases are generated by comparing Arms Master, Shop Master, Sales, transaction verification, physical verification and inspection findings. No manual case creation is required.")

    cases = build_auto_discrepancies(
        arms_all, shops_all, sales_all,
        st.session_state.physical_reports,
        st.session_state.inspections,
        st.session_state.verifications,
        st.session_state.submissions,
    )
    if not cases.empty:
        cases["Status"] = cases["Case ID"].map(lambda x: st.session_state.case_updates.get(x, {}).get("Status", "Open"))
        cases["Assigned To"] = cases["Case ID"].map(lambda x: st.session_state.case_updates.get(x, {}).get("Assigned To", ""))
        cases["Action / Resolution"] = cases["Case ID"].map(lambda x: st.session_state.case_updates.get(x, {}).get("Resolution", ""))

        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Detected findings", len(cases))
        c2.metric("Open", int((cases["Status"] == "Open").sum()))
        c3.metric("Under Review", int((cases["Status"] == "Under Review").sum()))
        c4.metric("Resolved / Closed", int(cases["Status"].isin(["Resolved", "Closed"]).sum()))

        categories = ["All"] + sorted(cases["Category"].dropna().unique().tolist())
        f1, f2 = st.columns(2)
        category_filter = f1.selectbox("Finding category", categories)
        status_filter = f2.multiselect("Status", ["Open", "Under Review", "Resolved", "Closed"], default=["Open", "Under Review", "Resolved", "Closed"])
        shown = cases.copy()
        if category_filter != "All":
            shown = shown[shown["Category"] == category_filter]
        if status_filter:
            shown = shown[shown["Status"].isin(status_filter)]
        display_cols = ["Case ID", "Category", "Source", "UIN", "Weapon / Type", "Transaction ID", "Shop", "Thana", "Priority", "Status", "Finding"]
        st.dataframe(shown[display_cols], use_container_width=True, hide_index=True)

        st.markdown("#### Review / assign detected finding")
        chosen_case = st.selectbox("Select detected case", cases["Case ID"].tolist(), format_func=lambda x: f"{x} — {cases.loc[cases['Case ID'] == x, 'Category'].iloc[0]}")
        selected = cases[cases["Case ID"] == chosen_case].iloc[0]
        st.info(selected["Finding"])
        with st.form("update_auto_discrepancy_form"):
            current = st.session_state.case_updates.get(chosen_case, {})
            new_status = st.selectbox("Status", ["Open", "Under Review", "Resolved", "Closed"], index=["Open", "Under Review", "Resolved", "Closed"].index(current.get("Status", "Open")))
            assigned_to = st.text_input("Assigned authority / officer", value=current.get("Assigned To", ""))
            resolution = st.text_area("Action taken / resolution remarks", value=current.get("Resolution", ""))
            update = st.form_submit_button("Save review update", type="primary")
        if update:
            st.session_state.case_updates[chosen_case] = {
                "Status": new_status, "Assigned To": assigned_to,
                "Resolution": resolution, "Updated": str(date.today()),
            }
            st.success("Review update saved for this preview session.")
            st.rerun()

        st.markdown("#### Supporting evidence")
        evidence_cols = ["Case ID", "Evidence", "Reference"]
        st.dataframe(cases.loc[cases["Case ID"] == chosen_case, evidence_cols], use_container_width=True, hide_index=True)
        csv_download(cases, "automatically_detected_discrepancies.csv", "Download detected discrepancy register")
    else:
        st.success("No discrepancies detected in the currently loaded source records and verification findings.")
        st.caption("The register refreshes automatically when the workbook is loaded or verification / inspection findings are saved.")


# ------------------------------ Approval Queue -------------------------------
elif page == "Approval Queue":
    st.subheader("New weapon / licence approval queue")
    st.caption("Beat Officer proposal → Thana Nodal review → District Nodal approval.")
    with st.form("new_weapon_proposal"):
        c1, c2 = st.columns(2)
        uin = c1.text_input("UIN")
        holder = c2.text_input("Licence holder name")
        weapon_no = c1.text_input("Weapon serial number")
        weapon_type = c2.text_input("Weapon type")
        bore = c1.text_input("Bore")
        police_station = c2.text_input("Police station")
        beat = c1.text_input("Beat")
        proposal_note = st.text_area("Field verification note")
        submit_proposal = st.form_submit_button("Submit proposal", type="primary")
    if submit_proposal:
        proposal_id = f"PROP-{len(st.session_state.submissions)+1:05d}"
        st.session_state.submissions.append({
            "Proposal ID": proposal_id, "UIN": uin, "Holder": holder,
            "Weapon Number": weapon_no, "Weapon": weapon_type, "Bore": bore,
            "Police Station": police_station, "Beat": beat,
            "Note": proposal_note, "Thana Status": "Pending",
            "District Status": "Pending",
        })
        st.success(f"Proposal {proposal_id} submitted.")
    if st.session_state.submissions:
        st.dataframe(pd.DataFrame(st.session_state.submissions), use_container_width=True, hide_index=True)
        proposal_ids = [x["Proposal ID"] for x in st.session_state.submissions]
        selected_proposal = st.selectbox("Select proposal to review", proposal_ids)
        proposal = next(x for x in st.session_state.submissions if x["Proposal ID"] == selected_proposal)
        with st.form("proposal_review"):
            stage = st.selectbox("Review stage", ["Thana Nodal", "District Nodal"])
            decision = st.selectbox("Decision", ["Pending", "Approved", "Rejected"])
            note = st.text_area("Review remarks")
            review = st.form_submit_button("Save review")
        if review:
            if stage == "Thana Nodal":
                proposal["Thana Status"] = decision
            else:
                if proposal["Thana Status"] != "Approved":
                    st.error("District review is locked until Thana Nodal approval.")
                else:
                    proposal["District Status"] = decision
            st.session_state.approval_log.append({
                "Proposal ID": selected_proposal, "Stage": stage,
                "Decision": decision, "Remarks": note, "Date": str(date.today()),
            })
            st.success("Review action recorded in this preview session.")
    else:
        st.info("No proposals awaiting review.")


# ------------------------------ Reports & Audit ------------------------------
elif page == "Reports & Audit":
    st.subheader("Reports and activity history")
    st.markdown("#### Shop inspection snapshots")
    if st.session_state.inspections:
        st.dataframe(pd.DataFrame(st.session_state.inspections), use_container_width=True, hide_index=True)
    else:
        st.info("No shop inspections in this session.")
    st.markdown("#### Approval history")
    if st.session_state.approval_log:
        st.dataframe(pd.DataFrame(st.session_state.approval_log), use_container_width=True, hide_index=True)
    else:
        st.info("No approval actions in this session.")
    st.markdown("#### Export current source tables")
    if not arms.empty:
        csv_download(arms, "arms_master.csv", "Download arms master")
    if not shops.empty:
        csv_download(shops, "shop_master.csv", "Download shop master")
    if not sales.empty:
        csv_download(sales, "ammunition_sales.csv", "Download ammunition sales")

st.divider()
st.caption(
    "Prototype boundary: this is a working UI preview. Workbook data is read-only; verification, inspection, "
    "approval and discrepancy entries are session-only. PostgreSQL persistence, secure login, role enforcement "
    "and audit-grade history are the next integration stage."
)
