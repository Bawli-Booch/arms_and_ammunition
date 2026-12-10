from __future__ import annotations

import io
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
    initial_sidebar_state="expanded",
)

# ------------------------------ Styling -------------------------------------
st.markdown("""
<style>
:root { --navy:#142b4a; --blue:#1f5a94; --muted:#64748b; }
.block-container {padding-top: 1.4rem; padding-bottom: 2rem;}
[data-testid="stSidebar"] {background: #f4f7fb;}
[data-testid="stMetric"] {
  background: #ffffff; border: 1px solid #e5eaf1; padding: 14px 16px;
  border-radius: 12px;
}
.section-note {color:#64748b;font-size:0.88rem;}
.smallcaps {text-transform:uppercase;letter-spacing:.08em;color:#64748b;font-size:.72rem;}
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


# ------------------------------ Session state -------------------------------
defaults = {
    "role": "District Admin",
    "page": "Dashboard",
    "verifications": {},
    "physical_reports": {},
    "inspections": [],
    "discrepancies": [],
    "submissions": [],
    "approval_log": [],
    "selected_uin": "",
    "selected_transaction": "",
    "selected_shop": "",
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
    for k in ["verifications", "physical_reports", "inspections", "discrepancies", "submissions", "approval_log"]:
        st.session_state[k] = {} if k in ["verifications", "physical_reports"] else []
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
    "Dashboard", "Arms Master", "Shop Management", "Ammunition Sales",
    "Transaction Verification", "Physical Verification", "Discrepancies",
    "Approval Queue", "Reports & Audit",
]
st.session_state.page = st.sidebar.radio("NAVIGATION", nav, index=nav.index(st.session_state.page) if st.session_state.page in nav else 0)
page = st.session_state.page


# ------------------------------ Dashboard ------------------------------------
if page == "Dashboard":
    st.subheader("District overview")
    verified_ids = {k for k, v in st.session_state.verifications.items() if v.get("status") == "Verified"}
    pending_tx = max(len(sales) - sum(str(x) in verified_ids for x in safe_series(sales, "Transaction ID")), 0)
    open_cases = sum(1 for x in st.session_state.discrepancies if x.get("status") not in ["Resolved", "Closed"])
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
    display_cols = [c for c in ["UIN", "Application Name", "Police Station", "halka chowki", "beat", "Weapon Number", "Weapon", "Valid Up To", "Contact No."] if c in view]
    st.caption(f"{len(view):,} records")
    st.dataframe(view[display_cols] if display_cols else view, use_container_width=True, hide_index=True)
    if not view.empty and "UIN" in view:
        selected_uin = st.selectbox("Open licence / weapon record", view["UIN"].astype(str).drop_duplicates().tolist())
        if st.button("View details", type="primary"):
            st.session_state.selected_uin = selected_uin
            st.session_state.page = "Physical Verification"
            st.rerun()
    if not view.empty:
        csv_download(view, "arms_master_filtered.csv", "Download filtered arms list")


# ------------------------------ Shop Management -----------------------------
elif page == "Shop Management":
    st.subheader("Arms shop management")
    st.markdown("#### Shop register")
    st.dataframe(shops, use_container_width=True, hide_index=True)
    if not shops.empty and "Shop ID" in shops:
        shop_ids = shops["Shop ID"].astype(str).tolist()
        shop_id = st.selectbox("Select shop for inspection", shop_ids)
        shop_row = shops[shops["Shop ID"].astype(str) == shop_id].iloc[0]
        st.markdown("#### Shop details")
        st.write(" · ".join([str(shop_row.get(c, "")) for c in ["Shop Name", "Address", "Owner Name", "Police Station"] if str(shop_row.get(c, "")).strip()]))
        with st.form("shop_inspection_form"):
            st.markdown("##### Stock inspection snapshot")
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
                "shop_id": shop_id, "shop_name": str(shop_row.get("Shop Name", "")),
                "date": str(inspected_on), "category": category, "item_type": item_type,
                "opening": int(opening), "receipts": int(receipts), "sales": int(sales_qty),
                "other_outflows": int(other_out), "expected_closing": int(expected),
                "physical_closing": int(physical), "variance": int(physical - expected), "remarks": remarks,
            })
            st.success("Inspection snapshot added to this preview session.")
            if physical != expected:
                st.warning(f"Stock variance detected: {physical - expected:+d}")
    st.markdown("#### Inspection history")
    if st.session_state.inspections:
        st.dataframe(pd.DataFrame(st.session_state.inspections), use_container_width=True, hide_index=True)
    else:
        st.info("No inspection snapshots recorded in this session.")


# ------------------------------ Ammunition Sales -----------------------------
elif page == "Ammunition Sales":
    st.subheader("Ammunition sale register")
    if sales.empty:
        st.info("No sales records found for current filters.")
    else:
        view = sales.copy()
        if "Ammunition Type" in view:
            types = sorted(view["Ammunition Type"].astype(str).unique())
            chosen = st.multiselect("Ammunition type", types, default=types)
            view = view[view["Ammunition Type"].astype(str).isin(chosen)]
        if "Quantity" in view:
            st.metric("Total ammunition quantity in view", int(view["Quantity"].sum()))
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
                    "transaction_id": txid,
                }
                st.success("Saved in this browser session only.")
                if status == "Discrepancy":
                    st.info("You can create a linked case in the Discrepancies section.")


# ------------------------------ Physical Verification -----------------------
elif page == "Physical Verification":
    st.subheader("Physical verification")
    st.caption("Weapon-level workflow preview. Photograph upload is intentionally disabled.")
    if arms.empty:
        st.info("No arms master records available.")
    else:
        uins = sorted(safe_series(arms, "UIN").unique())
        default_uin = st.session_state.selected_uin if st.session_state.selected_uin in uins else (uins[0] if uins else "")
        uin = st.selectbox("Select UIN / licence holder", uins, index=uins.index(default_uin) if default_uin in uins else 0)
        holder_rows = arms[safe_series(arms, "UIN") == uin]
        if not holder_rows.empty:
            holder = holder_rows.iloc[0]
            st.markdown(f"**{holder.get('Application Name','')}** · {holder.get('Police Station','')} · Beat: {holder.get('beat','—')}")
            weapons = holder_rows.copy()
            weapon_labels = []
            for _, r in weapons.iterrows():
                weapon_labels.append(f"{r.get('Weapon Number','No serial')} | {r.get('Weapon','Weapon type unknown')}")
            chosen_weapon = st.selectbox("Select individual weapon", weapon_labels)
            weapon_idx = weapon_labels.index(chosen_weapon)
            weapon = weapons.iloc[weapon_idx]
            weapon_key = f"{uin}|{weapon.get('Weapon Number','')}|{weapon.get('Weapon','')}"
            old = st.session_state.physical_reports.get(weapon_key, {})
            with st.form("physical_verification_form"):
                st.markdown("##### Physical verification findings")
                bore = st.text_input("Bore", value=old.get("bore", ""))
                last_purchase = st.date_input("Last ammunition purchase date", value=date.fromisoformat(old["last_purchase"]) if old.get("last_purchase") else date.today())
                ammunition_count = st.number_input("Ammunition found (number)", min_value=0, step=1, value=int(old.get("ammunition_count", 0)))
                shop_name = st.text_input("Shop name / address", value=old.get("shop_name", ""))
                mobile = st.text_input("Contact mobile", value=old.get("mobile", ""))
                aadhaar_note = st.text_input("Identity reference / Aadhaar (preview field; do not use real data)", value=old.get("identity_reference", ""))
                out_of_jurisdiction = st.selectbox("Weapon outside jurisdiction?", ["No", "Yes"], index=1 if old.get("out_of_jurisdiction") == "Yes" else 0)
                result = st.selectbox("Verification result", ["Pending", "Verified", "Discrepancy", "Not Available"], index=["Pending", "Verified", "Discrepancy", "Not Available"].index(old.get("status", "Pending")))
                remarks = st.text_area("Remarks", value=old.get("remarks", ""))
                save_report = st.form_submit_button("Save physical verification", type="primary")
            if save_report:
                st.session_state.physical_reports[weapon_key] = {
                    "uin": uin, "weapon_number": str(weapon.get("Weapon Number", "")),
                    "weapon": str(weapon.get("Weapon", "")), "bore": bore,
                    "last_purchase": str(last_purchase), "ammunition_count": int(ammunition_count),
                    "shop_name": shop_name, "mobile": mobile,
                    "identity_reference": aadhaar_note,
                    "out_of_jurisdiction": out_of_jurisdiction,
                    "status": result, "remarks": remarks,
                }
                st.success("Physical verification saved in this browser session only.")
        st.markdown("#### Verification register")
        if st.session_state.physical_reports:
            st.dataframe(pd.DataFrame(st.session_state.physical_reports.values()), use_container_width=True, hide_index=True)
        else:
            st.info("No physical verification entries recorded yet.")


# ------------------------------ Discrepancies -------------------------------
elif page == "Discrepancies":
    st.subheader("Central discrepancy register")
    st.caption("Single case register for issues discovered from transactions, physical verification and shop inspections.")
    with st.form("new_discrepancy_form"):
        c1, c2 = st.columns(2)
        category = c1.selectbox("Discrepancy category", [
            "New weapon found in field", "Transaction weapon not in master",
            "Ammunition transaction mismatch", "Shop stock mismatch",
            "Out-of-district licence sale", "District weapon missing from master",
            "Other",
        ])
        source = c2.selectbox("Detected from", ["Physical verification", "Ammunition transaction", "Shop inspection", "Master data review", "Other"])
        linked_ref = st.text_input("Linked UIN / weapon / transaction / shop ID")
        assigned_to = st.text_input("Assigned authority / officer")
        priority = st.selectbox("Priority", ["Normal", "High", "Urgent"])
        description = st.text_area("Issue details / evidence summary")
        create_case = st.form_submit_button("Create discrepancy case", type="primary")
    if create_case:
        case_id = f"DISC-{len(st.session_state.discrepancies)+1:05d}"
        st.session_state.discrepancies.append({
            "Case ID": case_id, "Category": category, "Source": source,
            "Linked reference": linked_ref, "Assigned to": assigned_to,
            "Priority": priority, "Description": description,
            "Status": "Open", "Created": str(date.today()), "Resolution": "",
        })
        st.success(f"Case {case_id} created in this preview session.")
    if st.session_state.discrepancies:
        cases = pd.DataFrame(st.session_state.discrepancies)
        st.dataframe(cases, use_container_width=True, hide_index=True)
        case_ids = cases["Case ID"].tolist()
        chosen_case = st.selectbox("Update case status", case_ids)
        selected_case = next(x for x in st.session_state.discrepancies if x["Case ID"] == chosen_case)
        with st.form("update_discrepancy_form"):
            new_status = st.selectbox("Status", ["Open", "Under Review", "Resolved", "Closed"])
            resolution = st.text_area("Action taken / resolution remarks", value=selected_case.get("Resolution", ""))
            update = st.form_submit_button("Update case")
        if update:
            selected_case["Status"] = new_status
            selected_case["Resolution"] = resolution
            st.success("Case updated in this browser session.")
        csv_download(pd.DataFrame(st.session_state.discrepancies), "discrepancy_register.csv")
    else:
        st.info("No discrepancy cases have been entered in this session.")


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
