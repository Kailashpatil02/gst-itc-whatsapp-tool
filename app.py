import streamlit as st
import pandas as pd
import urllib.parse
from datetime import datetime, date
import io

st.set_page_config(page_title="GST ITC & Auto-WhatsApp Pro", page_icon="📊", layout="wide")

# ==============================================================================
# 👇 ITHE TUMCHI GOOGLE SHEET CHI PUBLISHED CSV LINK PASTE KARA 👇
# ==============================================================================
GOOGLE_SHEET_CSV_URL = "https://docs.google.com/spreadsheets/d/e/2PACX-1vQw9fOUUhe0UsUd8CSLNCSPkgsrVF5gfPMgBuNc9-N1Ync9JKs-7GtsNAcv22YBR-1MZeyHaMS0c3ZS/pub?gid=0&single=true&output=csv"
# ==============================================================================

# --- LOAD CLIENTS FROM GOOGLE SHEET ---
def load_clients_from_sheet():
    users = {
        "admin": {
            "password": "PATIL2026",
            "company": "Patil Fintech Admin",
            "expiry": "2030-12-31",
            "status": "Active",
            "role": "admin"
        }
    }
    try:
        if GOOGLE_SHEET_CSV_URL.startswith("http"):
            df_sheet = pd.read_csv(GOOGLE_SHEET_CSV_URL)
            df_sheet.columns = [str(c).strip() for c in df_sheet.columns]
            for _, row in df_sheet.iterrows():
                uid = str(row["Client_ID"]).strip().lower()
                if uid and uid != "nan":
                    users[uid] = {
                        "password": str(row["Password"]).strip(),
                        "company": str(row["Company_Name"]).strip(),
                        "expiry": str(row["Expiry_Date"]).strip(),
                        "status": str(row["Status"]).strip(),
                        "role": "admin" if uid == "admin" else "client"
                    }
    except Exception as e:
        st.warning(f"Google Sheet sync alert: {e}")
    return users

clients_db = load_clients_from_sheet()

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False

# --- LOGIN SCREEN ---
if not st.session_state.authenticated:
    st.title("🔐 Patil Fintech Solution — Client Portal")
    st.caption("GST ITC Reconciliation & Auto-WhatsApp Follow-Up System")
    st.divider()

    col_login, _ = st.columns([1, 2])
    with col_login:
        user_id = st.text_input("Client ID Taka:")
        pwd = st.text_input("Password Taka:", type="password")
        if st.button("🔓 Login Kara", type="primary"):
            uid = user_id.strip().lower()
            pw = pwd.strip()
            if uid in clients_db and clients_db[uid]["password"] == pw:
                user_info = clients_db[uid]
                if user_info["status"].lower() != "active":
                    st.error("🚫 Tumcha account Inactive/Blocked ahe. Renewal sathi Patil Fintech Solution shi sampark sadha.")
                else:
                    try:
                        exp_date = pd.to_datetime(user_info["expiry"]).date()
                        if date.today() > exp_date:
                            st.error(f"⏳ Tumchi validity ({exp_date}) sampli ahe. Renewal sathi sampark sadha.")
                            st.stop()
                    except Exception:
                        pass
                    st.session_state.authenticated = True
                    st.session_state.client_id = uid
                    st.session_state.client_label = user_info["company"]
                    st.session_state.role = user_info.get("role", "client")
                    st.rerun()
            else:
                st.error("❌ Chukicha Client ID kinva Password!")
    st.stop()

# --- ADMIN PANEL (Google Sheet Live View + Refresh) ---
if st.session_state.get("role") == "admin":
    with st.expander("👑 ADMIN PANEL: Connected Google Sheet Clients List", expanded=True):
        st.info("💡 Navin Client ID / Password banavnyasathi kinva Expiry/Status badalnyasathi tumchya **Google Sheet** madhe navin row add kara—ithe automatic update hoil!")
        
        rows = []
        for k, v in clients_db.items():
            rows.append({
                "Client_ID": k,
                "Password": v["password"],
                "Company_Name": v["company"],
                "Expiry_Date": v["expiry"],
                "Status": v["status"]
            })
        st.dataframe(pd.DataFrame(rows), use_container_width=True)
        
        if st.button("🔄 Google Sheet Data Refresh Kara"):
            st.rerun()
    st.divider()

# --- SMART EXCEL READER ---
def read_smart_excel(uploaded_file, preferred_sheet=None):
    xl = pd.ExcelFile(uploaded_file)
    sheet = preferred_sheet if (preferred_sheet and preferred_sheet in xl.sheet_names) else xl.sheet_names[0]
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

# --- MAIN GST RECONCILIATION APP ---
st.title("📊 GST ITC Reconciliation & Auto-WhatsApp Follow-Up")
st.caption(f"Patil Fintech Solution | Active License: {st.session_state.get('client_label')} (ID: {st.session_state.get('client_id')})")
st.divider()

with st.sidebar:
    st.header("⚙️ Configuration")
    selected_lang = st.selectbox("WhatsApp Message Language", ["Gujarati", "Hindi", "Marathi", "English"])
    tolerance = st.number_input("Rounding Tolerance (₹)", min_value=0.0, max_value=10.0, value=1.0, step=0.5)
    st.divider()
    if st.button("🚪 Logout"):
        st.session_state.authenticated = False
        st.rerun()

st.subheader("Step 1: Tumchya Excel Files Upload Kara")
c1, c2, c3 = st.columns(3)
with c1:
    books_file = st.file_uploader("1️⃣ Books GSTR-2 / Purchase (.xlsx)", type=["xlsx", "xls"])
with c2:
    gstr2b_file = st.file_uploader("2️⃣ Portal GSTR-2B (.xlsx)", type=["xlsx", "xls"])
with c3:
    master_file = st.file_uploader("3️⃣ Party Master - Mobile Nos (Optional)", type=["xlsx", "xls"])

if books_file and gstr2b_file:
    try:
        df_books_raw, sheet_books = read_smart_excel(books_file)
        df_2b_raw, sheet_2b = read_smart_excel(gstr2b_file, preferred_sheet="B2B")

        st.divider()
        st.subheader("Step 2: Columns Verify Kara")
        
        col_b, col_2 = st.columns(2)
        with col_b:
            st.markdown(f"**📘 Books File Columns (Sheet: {sheet_books}):**")
            b_cols = list(df_books_raw.columns)
            b_gstin = st.selectbox("Books - GSTIN Column", b_cols, index=0)
            b_name = st.selectbox("Books - Supplier Name Column", b_cols, index=min(1, len(b_cols)-1))
            b_inv = st.selectbox("Books - Invoice No Column", b_cols, index=min(2, len(b_cols)-1))
            b_taxable = st.selectbox("Books - Taxable Value Column", b_cols, index=min(3, len(b_cols)-1))
            b_tax = st.selectbox("Books - Total GST/Tax Column", b_cols, index=min(4, len(b_cols)-1))
            b_mobile_opt = ["Use Party Master File"] + b_cols
            b_mobile = st.selectbox("Books - Mobile No Column", b_mobile_opt, index=0)

        with col_2:
            st.markdown(f"**📗 GSTR-2B File Columns (Sheet: {sheet_2b}):**")
            p_cols = list(df_2b_raw.columns)
            p_gstin = st.selectbox("2B - GSTIN Column", p_cols, index=0)
            p_inv = st.selectbox("2B - Invoice No Column", p_cols, index=min(1, len(p_cols)-1))
            p_taxable = st.selectbox("2B - Taxable Value Column", p_cols, index=min(2, len(p_cols)-1))
            p_tax = st.selectbox("2B - Total GST/Tax Column", p_cols, index=min(3, len(p_cols)-1))

        m_gstin, m_mobile, df_master_raw = None, None, None
        if b_mobile == "Use Party Master File" and master_file is not None:
            df_master_raw, _ = read_smart_excel(master_file)
            m_cols = list(df_master_raw.columns)
            mc1, mc2 = st.columns(2)
            with mc1:
                m_gstin = st.selectbox("Party Master - GSTIN Column", m_cols, index=0)
            with mc2:
                m_mobile = st.selectbox("Party Master - Mobile Column", m_cols, index=min(1, len(m_cols)-1))

        st.divider()
        if st.button("🚀 Reconcile Kara & WhatsApp Links Banva", type="primary"):
            books_clean = pd.DataFrame({
                "GSTIN": df_books_raw[b_gstin].astype(str).str.strip().str.upper(),
                "Supplier_Name": df_books_raw[b_name].astype(str).str.strip(),
                "Invoice_No": df_books_raw[b_inv].astype(str).str.strip().str.upper(),
                "Taxable_Value": pd.to_numeric(df_books_raw[b_taxable], errors="coerce").fillna(0),
                "Total_Tax": pd.to_numeric(df_books_raw[b_tax], errors="coerce").fillna(0)
            })

            if b_mobile != "Use Party Master File":
                books_clean["Mobile"] = df_books_raw[b_mobile].astype(str).str.replace(".0", "", regex=False).str.strip()
            elif df_master_raw is not None:
                master_clean = pd.DataFrame({
                    "GSTIN": df_master_raw[m_gstin].astype(str).str.strip().str.upper(),
                    "Mobile": df_master_raw[m_mobile].astype(str).str.replace(".0", "", regex=False).str.strip()
                }).drop_duplicates(subset=["GSTIN"])
                books_clean = pd.merge(books_clean, master_clean, on="GSTIN", how="left")
            else:
                books_clean["Mobile"] = ""

            p2b_clean = pd.DataFrame({
                "GSTIN": df_2b_raw[p_gstin].astype(str).str.strip().str.upper(),
                "Invoice_No": df_2b_raw[p_inv].astype(str).str.strip().str.upper(),
                "Taxable_Value": pd.to_numeric(df_2b_raw[p_taxable], errors="coerce").fillna(0),
                "Total_Tax": pd.to_numeric(df_2b_raw[p_tax], errors="coerce").fillna(0)
            })

            books_clean = books_clean[books_clean["GSTIN"].str.len() == 15]
            p2b_clean = p2b_clean[p2b_clean["GSTIN"].str.len() == 15]

            merged = pd.merge(
                books_clean, p2b_clean,
                on=["GSTIN", "Invoice_No"],
                how="outer",
                suffixes=("_Books", "_2B"),
                indicator=True
            )

            merged["Taxable_Diff"] = merged["Taxable_Value_Books"].fillna(0) - merged["Taxable_Value_2B"].fillna(0)
            merged["Tax_Diff"] = merged["Total_Tax_Books"].fillna(0) - merged["Total_Tax_2B"].fillna(0)

            def get_status(row):
                if row["_merge"] == "left_only":
                    return "Not in GSTR-2B"
                elif row["_merge"] == "right_only":
                    return "Missing in Books"
                else:
                    if abs(row["Taxable_Diff"]) <= tolerance and abs(row["Tax_Diff"]) <= tolerance:
                        return "Matched"
                    return "Mismatch"

            merged["Status"] = merged.apply(get_status, axis=1)
            pending_df = merged[merged["Status"].isin(["Not in GSTR-2B", "Mismatch"])].copy()

            def build_wa(group):
                name = group["Supplier_Name"].iloc[0]
                phone = str(group["Mobile"].iloc[0]).replace(".0", "").strip()
                if len(phone) == 10 and phone.isdigit():
                    phone = "91" + phone

                lines = [f"• *{r['Invoice_No']}* | GST: ₹{r['Total_Tax_Books']:,.0f} ({r['Status']})" for _, r in group.iterrows()]
                bills_str = "\n".join(lines)
                tot_tax = group["Total_Tax_Books"].sum()
                cnt = len(group)

                if selected_lang == "English":
                    msg = f"Hello *{name}*,\nYour following *{cnt} invoice(s)* (Total GST: *₹{tot_tax:,.0f}*) are not reflecting properly in our GSTR-2B:\n\n{bills_str}\n\nKindly file/update your GSTR-1 at the earliest."
                elif selected_lang == "Hindi":
                    msg = f"नमस्ते *{name}*,\nआपके नीचे दिए गए *{cnt} बिल* (कुल GST: *₹{tot_tax:,.0f}*) हमारे GSTR-2B पोर्टल में शो नहीं हो रहे हैं:\n\n{bills_str}\n\nकृपया जल्द से जल्द अपना GSTR-1 फाइल/अपडेट करें।"
                elif selected_lang == "Gujarati":
                    msg = f"નમસ્તે *{name}*,\nતમારા નીચે મુજબના *{cnt} બિલ* (કુલ GST: *₹{tot_tax:,.0f}*) અમારા GSTR-2B પોર્ટલમાં દેખાતા નથી:\n\n{bills_str}\n\nકૃપા કરીને વહેલી તકે તમારું GSTR-1 ફાઈલ/અપડેટ કરશો."
                else:
                    msg = f"नमस्कार *{name}*,\nतुमची खालील *{cnt} बिले* (एकूण GST: *₹{tot_tax:,.0f}*) आमच्या GSTR-2B पोर्टलवर दिसत नाहीत:\n\n{bills_str}\n\nकृपया लवकरात लवकर तुमचे GSTR-1 फाईल/अपडेट करावे."

                link = f"https://wa.me/{phone}?text={urllib.parse.quote(msg)}" if len(phone) >= 12 else ""
                return pd.Series({
                    "Supplier_Name": name,
                    "Mobile": phone if phone else "No Mobile",
                    "Pending_Bills": cnt,
                    "Blocked_GST": tot_tax,
                    "Invoices": ", ".join(group["Invoice_No"]),
                    "Message_Text": msg,
                    "WhatsApp_Action": link
                })

            if len(pending_df) > 0:
                summary_wa = pending_df.groupby("GSTIN", as_index=False).apply(build_wa)
            else:
                summary_wa = pd.DataFrame(columns=["GSTIN", "Supplier_Name", "Mobile", "Pending_Bills", "Blocked_GST", "Invoices", "Message_Text", "WhatsApp_Action"])

            st.success("✅ Reconciliation Purna Jhale!")
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Total Valid GST Bills", len(merged))
            m2.metric("Matched Bills", len(merged[merged["Status"] == "Matched"]))
            m3.metric("Not in 2B / Mismatch", len(pending_df))
            m4.metric("Missing in Books", len(merged[merged["Status"] == "Missing in Books"]))

            clean_merged = merged.drop(columns=["_merge"])
            t1, t2, t3, t4 = st.tabs(["📲 Consolidated WhatsApp", "⚠️ Not in 2B / Mismatch", "🔍 Missing in Books", "✅ Matched Bills"])

            with t1:
                st.dataframe(
                    summary_wa[["Supplier_Name", "Mobile", "Pending_Bills", "Blocked_GST", "Invoices", "WhatsApp_Action"]],
                    column_config={"WhatsApp_Action": st.column_config.LinkColumn("Action", display_text="📲 Send WhatsApp")},
                    use_container_width=True
                )
            with t2:
                st.dataframe(clean_merged[clean_merged["Status"].isin(["Not in GSTR-2B", "Mismatch"])], use_container_width=True)
            with t3:
                st.dataframe(clean_merged[clean_merged["Status"] == "Missing in Books"], use_container_width=True)
            with t4:
                st.dataframe(clean_merged[clean_merged["Status"] == "Matched"], use_container_width=True)

            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                summary_wa.drop(columns=["WhatsApp_Action"], errors="ignore").to_excel(writer, sheet_name="WhatsApp_FollowUp", index=False)
                clean_merged[clean_merged["Status"] == "Matched"].to_excel(writer, sheet_name="Matched_Bills", index=False)
                clean_merged[clean_merged["Status"] == "Mismatch"].to_excel(writer, sheet_name="Mismatched_Bills", index=False)
                clean_merged[clean_merged["Status"] == "Not in GSTR-2B"].to_excel(writer, sheet_name="Not_In_GSTR2B", index=False)
                clean_merged[clean_merged["Status"] == "Missing in Books"].to_excel(writer, sheet_name="Missing_In_Books", index=False)

            st.divider()
            st.download_button(
                label="📥 Complete 5-Sheet Reconciliation Excel Download Kara",
                data=output.getvalue(),
                file_name=f"GST_Reconciliation_{selected_lang}_{datetime.today().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )
    except Exception as e:
        st.error(f"File process kartana error aala: {e}")
