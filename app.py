import streamlit as st
import pandas as pd
import urllib.parse
from datetime import datetime, date
import io
import os

st.set_page_config(page_title="Patil Fintech Solution — GST Pro", page_icon="📊", layout="wide")

# ==============================================================================
# 👇 PASTE YOUR GOOGLE SHEET CSV LINK BELOW (Inside double quotes) 👇
# ==============================================================================
GOOGLE_SHEET_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vQw9fOUUhe0UsUd8CSLNCSPkgsrVF5gfPMgBuNc9-N1Ync9JKs-7GtsNAcv22YBR-1MZeyHaMS0c3ZS/pub?gid=0&single=true&output=csv"
# ==============================================================================

if os.path.exists("logo.png"):
    st.logo("logo.png")

def load_clients_from_sheet():
    users = {
        "admin": {
            "password": "Admin_2026",
            "company": "PATIL FINTECH SOLUTION",
            "expiry": "2030-12-31",
            "status": "Active",
            "role": "admin"
        }
    }
    try:
        url = GOOGLE_SHEET_CSV_URL.strip()
        if url.startswith("http"):
            if "/d/" in url and "output=csv" not in url and "format=csv" not in url:
                sheet_id = url.split("/d/")[1].split("/")[0]
                url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv"

            df_sheet = pd.read_csv(url)
            df_sheet.columns = [str(c).strip().upper() for c in df_sheet.columns]

            for _, row in df_sheet.iterrows():
                uid = str(row.get("CLIENT_ID", "")).strip().lower()
                if uid and uid != "nan":
                    users[uid] = {
                        "password": str(row.get("PASSWORD", "")).strip(),
                        "company": str(row.get("COMPANY_NAME", "")).strip(),
                        "expiry": str(row.get("EXPIRY_DATE", "")).strip(),
                        "status": str(row.get("STATUS", "")).strip().upper(),
                        "role": "admin" if uid == "admin" else "client"
                    }
    except Exception as e:
        st.warning(f"Google Sheet sync alert: {e}")
    return users

clients_db = load_clients_from_sheet()

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

if not st.session_state.authenticated:
    if os.path.exists("logo.png"):
        st.image("logo.png", width=150)
    st.title("🔐 Patil Fintech Solution — Client Portal")
    st.caption("GST ITC Reconciliation & Automated WhatsApp Follow-Up System")
    st.divider()

    col_login, _ = st.columns([1, 2])
    with col_login:
        user_id = st.text_input("Enter Client ID:")
        pwd = st.text_input("Enter Password:", type="password")
        if st.button("🔓 Login", type="primary"):
            uid = user_id.strip().lower()
            pw = pwd.strip()
            if uid in clients_db and clients_db[uid]["password"] == pw:
                user_info = clients_db[uid]
                if user_info["status"] not in ["ACTIVE", "ON", "YES"]:
                    st.error("🚫 Your account is currently Inactive/Blocked. Please contact Patil Fintech Solution for renewal.")
                else:
                    try:
                        exp_date = pd.to_datetime(user_info["expiry"], dayfirst=True).date()
                        if date.today() > exp_date:
                            st.error(f"⏳ Your subscription validity ({user_info['expiry']}) has expired. Please contact support for renewal.")
                            st.stop()
                    except Exception:
                        pass
                    st.session_state.authenticated = True
                    st.session_state.client_id = uid
                    st.session_state.client_label = user_info["company"]
                    st.session_state.role = user_info.get("role", "client")
                    st.rerun()
            else:
                st.error("❌ Invalid Client ID or Password!")
    st.stop()

if st.session_state.get("role") == "admin":
    with st.expander("👑 ADMIN PANEL: Connected Google Sheet Clients List", expanded=False):
        st.info("💡 To add, renew, or block a client, update the row directly in your connected Google Sheet.")
        rows = [
            {
                "CLIENT_ID": k,
                "PASSWORD": v["password"],
                "COMPANY_NAME": v["company"],
                "EXPIRY_DATE": v["expiry"],
                "STATUS": v["status"]
            }
            for k, v in clients_db.items()
        ]
        st.dataframe(pd.DataFrame(rows), use_container_width=True)
        if st.button("🔄 Refresh Google Sheet Data"):
            st.rerun()
    st.divider()

def read_smart_excel(uploaded_file, preferred_sheets=None):
    xl = pd.ExcelFile(uploaded_file)
    sheet = xl.sheet_names[0]
    if preferred_sheets:
        for ps in preferred_sheets:
            for actual_s in xl.sheet_names:
                if actual_s.strip().lower() == ps.lower():
                    sheet = actual_s
                    break

    preview = pd.read_excel(uploaded_file, sheet_name=sheet, header=None, nrows=12)
    header_row = 0
    for idx, row in preview.iterrows():
        row_str = " ".join([str(val).upper() for val in row.values if pd.notna(val)])
        if "GSTIN" in row_str and ("INVOICE" in row_str or "VOUCHER" in row_str or "BILL" in row_str):
            header_row = idx
            break

    df = pd.read_excel(uploaded_file, sheet_name=sheet, header=header_row)
    df.columns = [str(c).replace("\n", " ").strip() for c in df.columns]
    return df, sheet

def clean_invoice_no(series):
    return (
        series.astype(str)
        .str.strip()
        .str.upper()
        .str.replace(r"\.0$", "", regex=True)
    )

col_logo, col_title = st.columns([1, 6])
with col_logo:
    if os.path.exists("logo.png"):
        st.image("logo.png", width=110)
with col_title:
    st.title("📊 GST ITC Reconciliation & Auto-WhatsApp Follow-Up")
    st.caption(f"Patil Fintech Solution | Active License: {st.session_state.get('client_label')} (ID: {st.session_state.get('client_id')})")
st.divider()

with st.sidebar:
    st.header("⚙️ Configuration")
    selected_lang = st.selectbox("WhatsApp Message Language", ["Gujarati", "Hindi", "Marathi", "English"])
    tolerance = st.number_input("Rounding Tolerance (₹)", min_value=0.0, max_value=10.0, value=1.0, step=0.5)
    st.divider()
    st.caption("🔒 Zero-Storage Privacy: Your Excel files are processed in memory and never stored on the server.")
    if st.button("🚪 Logout"):
        st.session_state.authenticated = False
        st.rerun()

st.subheader("Step 1: Upload Your Excel Files")
c1, c2, c3 = st.columns(3)
with c1:
    books_file = st.file_uploader("1️⃣ Books GSTR-2 / Purchase Register (.xlsx)", type=["xlsx", "xls"])
with c2:
    gstr2b_file = st.file_uploader("2️⃣ GST Portal GSTR-2B (.xlsx)", type=["xlsx", "xls"])
with c3:
    master_file = st.file_uploader("3️⃣ Party Master — Mobile Numbers (Optional)", type=["xlsx", "xls"])

if books_file and gstr2b_file:
    try:
        df_books_raw, sheet_books = read_smart_excel(books_file, preferred_sheets=["b2b", "B2B", "Purchase"])
        df_2b_raw, sheet_2b = read_smart_excel(gstr2b_file, preferred_sheets=["B2B", "b2b"])

        st.divider()
        st.subheader("Step 2: Verify & Map Columns")
        
        col_b, col_2 = st.columns(2)
        with col_b:
            st.markdown(f"**📘 Books File Columns (Sheet: `{sheet_books}`):**")
            b_cols = list(df_books_raw.columns)
            b_gstin_idx = next((i for i, c in enumerate(b_cols) if "GSTIN" in c.upper()), 0)
            b_inv_idx = next((i for i, c in enumerate(b_cols) if "INVOICE NUMBER" in c.upper() or "INVOICE NO" in c.upper() or "VOUCHER" in c.upper()), min(1, len(b_cols)-1))
            b_taxable_idx = next((i for i, c in enumerate(b_cols) if "TAXABLE" in c.upper()), min(8, len(b_cols)-1))

            b_name_options = ["Auto Fetch from GSTR-2B (Optional)"] + b_cols
            b_name_idx = next((i + 1 for i, c in enumerate(b_cols) if any(k in c.upper() for k in ["SUPPLIER", "PARTY", "PARTICULARS", "LEDGER", "TRADE"]) and "GSTIN" not in c.upper()), 0)

            b_gstin = st.selectbox("Books — GSTIN Column", b_cols, index=b_gstin_idx)
            b_name = st.selectbox("Books — Supplier Name Column (Optional)", b_name_options, index=b_name_idx)
            b_inv = st.selectbox("Books — Invoice Number Column", b_cols, index=b_inv_idx)
            b_taxable = st.selectbox("Books — Taxable Value Column", b_cols, index=b_taxable_idx)
            
            default_b_tax = [c for c in b_cols if any(k in c.upper() for k in ["INTEGRATED TAX PAID", "CENTRAL TAX PAID", "STATE/UT TAX PAID", "TOTAL GST", "TOTAL TAX"])]
            if not default_b_tax:
                default_b_tax = [c for c in b_cols if "TAX PAID" in c.upper()][:3]
            b_tax_cols = st.multiselect("Books — GST Tax Columns (Select IGST, CGST, SGST)", b_cols, default=default_b_tax)
            
            b_mobile_options = ["Use Party Master File (Optional)"] + b_cols
            b_mobile_idx = next((i + 1 for i, c in enumerate(b_cols) if any(k in c.upper() for k in ["MOBILE", "PHONE", "WHATSAPP", "CONTACT"])), 0)
            b_mobile = st.selectbox("Books — Mobile Number Column (Optional)", b_mobile_options, index=b_mobile_idx)

        with col_2:
            st.markdown(f"**📗 GSTR-2B File Columns (Sheet: `{sheet_2b}`):**")
            p_cols = list(df_2b_raw.columns)
            p_gstin_idx = next((i for i, c in enumerate(p_cols) if "GSTIN" in c.upper()), 0)
            p_name_idx = next((i for i, c in enumerate(p_cols) if any(k in c.upper() for k in ["TRADE", "LEGAL", "NAME", "SUPPLIER"]) and "GSTIN" not in c.upper()), 0)
            p_inv_idx = next((i for i, c in enumerate(p_cols) if "INVOICE NUMBER" in c.upper() or "INVOICE NO" in c.upper()), min(2, len(p_cols)-1))
            p_taxable_idx = next((i for i, c in enumerate(p_cols) if "TAXABLE" in c.upper()), min(8, len(p_cols)-1))

            p_gstin = st.selectbox("2B — GSTIN Column", p_cols, index=p_gstin_idx)
            p_name = st.selectbox("2B — Party / Trade Name Column (Optional)", ["None"] + p_cols, index=p_name_idx + 1 if p_name_idx > 0 else 1)
            p_inv = st.selectbox("2B — Invoice Number Column", p_cols, index=p_inv_idx)
            p_taxable = st.selectbox("2B — Taxable Value Column", p_cols, index=p_taxable_idx)

            default_p_tax = [c for c in p_cols if any(k in c.upper() for k in ["INTEGRATED TAX(", "CENTRAL TAX(", "
