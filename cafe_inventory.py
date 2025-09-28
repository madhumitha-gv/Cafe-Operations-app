# Streamlit app: Dining Waste Log & Cafe Transfers MVP
# ----------------------------------------------------
# Features
# - Two simple forms (Waste Log, Cafe Transfer)
# - Saves entries to CSV (append) and regenerates Excel reports on every submit
# - Download latest Excel reports from the UI
# - Lightweight validations & basic ID generation
#
# How to run locally:
#   1) pip install streamlit pandas openpyxl xlsxwriter python-dateutil
#   2) streamlit run app.py
#
# Optional: Host on Streamlit Cloud; or add as a Website tab in Microsoft Teams.

import os
import io
import uuid
from datetime import datetime, date

import pandas as pd
import streamlit as st
from dateutil import parser

# -------------------------
# Config & constants
# -------------------------
DATA_DIR = "data"
WASTE_CSV = os.path.join(DATA_DIR, "waste_log.csv")
TRANS_CSV = os.path.join(DATA_DIR, "cafe_transfers.csv")
WASTE_XLSX = os.path.join(DATA_DIR, "waste_log.xlsx")
TRANS_XLSX = os.path.join(DATA_DIR, "cafe_transfers.xlsx")

os.makedirs(DATA_DIR, exist_ok=True)

WASTE_COLUMNS = [
    "entry_id", "entry_datetime", "date", "location", "item", "category", "reason",
    "quantity", "unit", "weight", "weight_unit", "unit_cost", "estimated_cost", "comments"
]

TRANS_COLUMNS = [
    "entry_id", "entry_datetime", "date", "from_cafe", "to_cafe", "item",
    "quantity", "unit", "unit_cost", "total_cost", "reason", "comments"
]

# -------------------------
# Utility functions
# -------------------------

def _load_csv(path: str, cols: list[str]) -> pd.DataFrame:
    if os.path.exists(path):
        df = pd.read_csv(path)
        # Ensure expected columns exist; add missing with NA
        for c in cols:
            if c not in df.columns:
                df[c] = pd.NA
        # Keep only expected columns (ordered)
        df = df[cols]
    else:
        df = pd.DataFrame(columns=cols)
    return df


def _save_df(df: pd.DataFrame, csv_path: str, xlsx_path: str, sheet_name: str):
    df.to_csv(csv_path, index=False)
    with pd.ExcelWriter(xlsx_path, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name)


def _download_bytes(df: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="xlsxwriter") as writer:
        df.to_excel(writer, index=False, sheet_name="Sheet1")
    buf.seek(0)
    return buf.read()


def _money(x):
    try:
        return round(float(x), 2)
    except Exception:
        return None


def _qty(x):
    try:
        return float(x)
    except Exception:
        return None

# -------------------------
# Load data
# -------------------------
waste_df = _load_csv(WASTE_CSV, WASTE_COLUMNS)
trans_df = _load_csv(TRANS_CSV, TRANS_COLUMNS)

# -------------------------
# UI
# -------------------------
st.set_page_config(page_title="Dining Logs – Waste & Transfers", page_icon="🍽️", layout="wide")
st.title("Dining Logs – Waste & Cafe Transfers")
st.caption("Simple internal tool to capture waste and inter-cafe transfers. Exports clean Excel files.")

# Tabs
waste_tab, transfer_tab, reports_tab = st.tabs(["Waste Log", "Cafe Transfer", "Reports & Downloads"])

# -------------------------
# Waste Log Form
# -------------------------
with waste_tab:
    st.subheader("Record Waste")
    with st.form("waste_form", clear_on_submit=True):
        col1, col2, col3 = st.columns(3)
        with col1:
            w_date = st.date_input("Date", value=date.today())
            w_location = st.text_input("Location/Cafe", placeholder="e.g., Wells Cafeteria")
            w_item = st.text_input("Item", placeholder="e.g., Salad Mix")
            w_category = st.selectbox("Category", ["Produce", "Dairy", "Bakery", "Prepared", "Beverage", "Other"])
        with col2:
            w_reason = st.selectbox("Reason", ["Spoilage", "Expired", "Overproduction", "Damaged", "Other"])
            w_quantity = st.text_input("Quantity", placeholder="e.g., 5")
            w_unit = st.text_input("Unit", placeholder="e.g., trays, units")
            w_weight = st.text_input("Weight", placeholder="e.g., 2.5")
        with col3:
            w_weight_unit = st.selectbox("Weight Unit", ["lb", "kg", "g", "oz"], index=0)
            w_unit_cost = st.text_input("Unit Cost (optional)", placeholder="e.g., 3.25")
            w_comments = st.text_area("Comments", placeholder="Notes…")

        submitted = st.form_submit_button("Save Waste Entry")
        if submitted:
            # Validate
            qty = _qty(w_quantity)
            wgt = _qty(w_weight)
            ucost = _money(w_unit_cost) if w_unit_cost else None
            if not w_location or not w_item or qty is None:
                st.error("Please provide Location, Item, and a numeric Quantity.")
            else:
                entry = {
                    "entry_id": str(uuid.uuid4())[:8],
                    "entry_datetime": datetime.now().isoformat(timespec="seconds"),
                    "date": pd.to_datetime(w_date).date().isoformat(),
                    "location": w_location.strip(),
                    "item": w_item.strip(),
                    "category": w_category,
                    "reason": w_reason,
                    "quantity": qty,
                    "unit": w_unit.strip() if w_unit else "",
                    "weight": wgt,
                    "weight_unit": w_weight_unit,
                    "unit_cost": ucost,
                    "estimated_cost": round(qty * ucost, 2) if (qty is not None and ucost is not None) else None,
                    "comments": w_comments.strip() if w_comments else "",
                }
                waste_df = pd.concat([waste_df, pd.DataFrame([entry])], ignore_index=True)
                _save_df(waste_df, WASTE_CSV, WASTE_XLSX, sheet_name="WasteLog")
                st.success("Saved ✅ Entry ID: {}".format(entry["entry_id"]))

# -------------------------
# Cafe Transfer Form
# -------------------------
with transfer_tab:
    st.subheader("Record Cafe Transfer")
    with st.form("transfer_form", clear_on_submit=True):
        col1, col2, col3 = st.columns(3)
        with col1:
            t_date = st.date_input("Date", value=date.today(), key="t_date")
            t_from = st.text_input("From Cafe", placeholder="e.g., Wells Cafeteria", key="t_from")
            t_to = st.text_input("To Cafe", placeholder="e.g., Union Cafe", key="t_to")
        with col2:
            t_item = st.text_input("Item", placeholder="e.g., Milk (1 gal)", key="t_item")
            t_qty = st.text_input("Quantity", placeholder="e.g., 10", key="t_qty")
            t_unit = st.text_input("Unit", placeholder="e.g., gallons, cases", key="t_unit")
        with col3:
            t_unit_cost = st.text_input("Unit Cost (optional)", placeholder="e.g., 2.10", key="t_unit_cost")
            t_reason = st.selectbox("Reason", ["Balance stock", "Emergency", "Event", "Other"], key="t_reason")
            t_comments = st.text_area("Comments", placeholder="Notes…", key="t_comments")

        submitted_t = st.form_submit_button("Save Transfer Entry")
        if submitted_t:
            qty = _qty(t_qty)
            ucost = _money(t_unit_cost) if t_unit_cost else None
            if not t_from or not t_to or not t_item or qty is None:
                st.error("Please provide From, To, Item, and a numeric Quantity.")
            else:
                entry = {
                    "entry_id": str(uuid.uuid4())[:8],
                    "entry_datetime": datetime.now().isoformat(timespec="seconds"),
                    "date": pd.to_datetime(t_date).date().isoformat(),
                    "from_cafe": t_from.strip(),
                    "to_cafe": t_to.strip(),
                    "item": t_item.strip(),
                    "quantity": qty,
                    "unit": t_unit.strip() if t_unit else "",
                    "unit_cost": ucost,
                    "total_cost": round(qty * ucost, 2) if (qty is not None and ucost is not None) else None,
                    "reason": t_reason,
                    "comments": t_comments.strip() if t_comments else "",
                }
                trans_df = pd.concat([trans_df, pd.DataFrame([entry])], ignore_index=True)
                _save_df(trans_df, TRANS_CSV, TRANS_XLSX, sheet_name="CafeTransfers")
                st.success("Saved ✅ Entry ID: {}".format(entry["entry_id"]))

# -------------------------
# Reports & Downloads
# -------------------------
with reports_tab:
    st.subheader("Reports & Downloads")
    left, right = st.columns(2)

    with left:
        st.markdown("**Waste Log (latest)**")
        st.dataframe(waste_df.tail(25), use_container_width=True)
        waste_bytes = _download_bytes(waste_df)
        st.download_button(
            label="Download Waste Log (.xlsx)",
            data=waste_bytes,
            file_name="waste_log.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    with right:
        st.markdown("**Cafe Transfers (latest)**")
        st.dataframe(trans_df.tail(25), use_container_width=True)
        trans_bytes = _download_bytes(trans_df)
        st.download_button(
            label="Download Cafe Transfers (.xlsx)",
            data=trans_bytes,
            file_name="cafe_transfers.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    st.divider()
    st.caption("Tip: Use the tabs above to add entries. Reports regenerate automatically.")
