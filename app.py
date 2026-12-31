import streamlit as st
import pandas as pd
import urllib.parse
from datetime import datetime, date
import io
import os

st.set_page_config(
    page_title="Patil Fintech Solution — GST Pro",
    page_icon="📊",
    layout="wide"
)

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
                    st.error("🚫 Account Inactive/Blocked. Contact Patil Fintech Solution.")
                else:
                    try:
                        exp_date = pd.to_datetime(user_info["expiry"], dayfirst=True).date()
                        if date.today() > exp_date:
                            st.error(f"⏳ Validity ({user_info['expiry']}) expired. Contact support.")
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
        st.info("💡 Add, renew, or block clients directly from your connected Google Sheet.")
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

def find_col_idx(cols, keywords, fallback=0):
    for i, c in enumerate(cols):
        cu = c.upper()
        if any(k in cu for k in keywords):
            return i
    return min(fallback, len(cols) - 1)

col_logo, col_title = st.columns([1, 6])
with col_logo:
    if os.path.exists("logo.png"):
        st.image("logo.png", width=110)
with col_title:
    st.title("📊 GST ITC Reconciliation & Auto-WhatsApp Follow-Up")
    st.caption(
        f"Patil Fintech Solution | License: {st.session_state.get('client_label')} "
        f"(ID: {st.session_state.get('client_id')})"
    )
st.divider()

with st.sidebar:
    st.header("⚙️ Configuration")
    selected_lang = st.selectbox(
        "WhatsApp Message Language",
        ["Gujarati", "Hindi", "Marathi", "English"]
    )
    tolerance = st.number_input(
        "Rounding Tolerance (₹)",
        min_value=0.0,
        max_value=10.0,
        value=1.0,
        step=0.5
    )
    st.divider()
    st.caption("🔒 Zero-Storage Privacy: Files are processed in memory only.")
    if st.button("🚪 Logout"):
        st.session_state.authenticated = False
        st.rerun()

st.subheader("Step 1: Upload Your Excel Files")
c1, c2, c3 = st.columns(3)
with c1:
    books_file = st.file_uploader(
        "1️⃣ Books GSTR-2 / Purchase Register (.xlsx)",
        type=["xlsx", "xls"]
    )
with c2:
    gstr2b_file = st.file_uploader(
        "2️⃣ GST Portal GSTR-2B (.xlsx)",
        type=["xlsx", "xls"]
    )
with c3:
    master_file = st.file_uploader(
        "3️⃣ Party Master — Mobile Numbers (Optional)",
        type=["xlsx", "xls"]
    )

if books_file and gstr2b_file:
    try:
        df_books_raw, sheet_books = read_smart_excel(
            books_file,
            preferred_sheets=["b2b", "B2B", "Purchase"]
        )
        df_2b_raw, sheet_2b = read_smart_excel(
            gstr2b_file,
            preferred_sheets=["B2B", "b2b"]
        )

        st.divider()
        st.subheader("Step 2: Verify & Map Columns")
        
        col_b, col_2 = st.columns(2)
        with col_b:
            st.markdown(f"**📘 Books File Columns (Sheet: `{sheet_books}`):**")
            b_cols = list(df_books_raw.columns)
            b_gstin_idx = find_col_idx(b_cols, ["GSTIN"], 0)
            b_inv_idx = find_col_idx(b_cols, ["INVOICE NUMBER", "INVOICE NO", "VOUCHER"], 1)
            b_taxable_idx = find_col_idx(b_cols, ["TAXABLE"], 8)

            b_name_options = ["Auto Fetch from GSTR-2B (Optional)"] + b_cols
            b_name_idx = 0
            for i, c in enumerate(b_cols):
                cu = c.upper()
                if "GSTIN" not in cu and any(k in cu for k in ["SUPPLIER", "PARTY", "PARTICULARS", "LEDGER", "TRADE"]):
                    b_name_idx = i + 1
                    break

            b_gstin = st.selectbox("Books — GSTIN Column", b_cols, index=b_gstin_idx)
            b_name = st.selectbox("Books — Supplier Name Column (Optional)", b_name_options, index=b_name_idx)
            b_inv = st.selectbox("Books — Invoice Number Column", b_cols, index=b_inv_idx)
            b_taxable = st.selectbox("Books — Taxable Value Column", b_cols, index=b_taxable_idx)
            
            b_tax_keys = ["INTEGRATED TAX PAID", "CENTRAL TAX PAID", "STATE/UT TAX PAID", "TOTAL GST", "TOTAL TAX"]
            default_b_tax = [c for c in b_cols if any(k in c.upper() for k in b_tax_keys)]
            if not default_b_tax:
                default_b_tax = [c for c in b_cols if "TAX PAID" in c.upper()][:3]
            b_tax_cols = st.multiselect(
                "Books — GST Tax Columns (Select IGST, CGST, SGST)",
                b_cols,
                default=default_b_tax
            )
            
            b_mobile_options = ["Use Party Master File (Optional)"] + b_cols
            b_mobile_idx = 0
            for i, c in enumerate(b_cols):
                if any(k in c.upper() for k in ["MOBILE", "PHONE", "WHATSAPP", "CONTACT"]):
                    b_mobile_idx = i + 1
                    break
            b_mobile = st.selectbox("Books — Mobile Number Column (Optional)", b_mobile_options, index=b_mobile_idx)

        with col_2:
            st.markdown(f"**📗 GSTR-2B File Columns (Sheet: `{sheet_2b}`):**")
            p_cols = list(df_2b_raw.columns)
            p_gstin_idx = find_col_idx(p_cols, ["GSTIN"], 0)
            p_inv_idx = find_col_idx(p_cols, ["INVOICE NUMBER", "INVOICE NO"], 2)
            p_taxable_idx = find_col_idx(p_cols, ["TAXABLE"], 8)

            p_name_idx = 0
            for i, c in enumerate(p_cols):
                cu = c.upper()
                if "GSTIN" not in cu and any(k in cu for k in ["TRADE", "LEGAL", "NAME", "SUPPLIER"]):
                    p_name_idx = i + 1
                    break

            p_gstin = st.selectbox("2B — GSTIN Column", p_cols, index=p_gstin_idx)
            p_name = st.selectbox("2B — Party / Trade Name Column (Optional)", ["None"] + p_cols, index=p_name_idx)
            p_inv = st.selectbox("2B — Invoice Number Column", p_cols, index=p_inv_idx)
            p_taxable = st.selectbox("2B — Taxable Value Column", p_cols, index=p_taxable_idx)

            p_tax_keys = ["INTEGRATED TAX(", "CENTRAL TAX(", "STATE/UT TAX(", "TOTAL TAX"]
            default_p_tax = [c for c in p_cols if any(k in c.upper() for k in p_tax_keys)]
            if not default_p_tax:
                fallback_keys = ["IGST", "CGST", "SGST", "INTEGRATED TAX", "CENTRAL TAX", "STATE/UT TAX"]
                default_p_tax = [c for c in p_cols if c.upper() in fallback_keys][:3]
            p_tax_cols = st.multiselect(
                "2B — GST Tax Columns (Select IGST, CGST, SGST)",
                p_cols,
                default=default_p_tax
            )

        m_gstin, m_name, m_mobile, df_master_raw = None, None, None, None
        if master_file is not None:
            df_master_raw, _ = read_smart_excel(master_file)
            m_cols = list(df_master_raw.columns)
            st.markdown("**📇 Party Master Columns (Optional):**")
            mc1, mc2, mc3 = st.columns(3)
            with mc1:
                m_gstin = st.selectbox("Master — GSTIN Column", m_cols, index=0)
            with mc2:
                m_name = st.selectbox("Master — Party Name Column (Optional)", ["None"] + m_cols, index=min(1, len(m_cols)))
            with mc3:
                m_mobile = st.selectbox("Master — Mobile Number Column", m_cols, index=min(2, len(m_cols)-1))

        st.divider()
        if st.button("🚀 Reconcile & Generate WhatsApp Links", type="primary"):
            if not b_tax_cols or not p_tax_cols:
                st.warning("⚠️ Please select at least one GST Tax column for both Books and GSTR-2B.")
                st.stop()

            books_total_tax = df_books_raw[b_tax_cols].apply(pd.to_numeric, errors="coerce").fillna(0).sum(axis=1)
            p2b_total_tax = df_2b_raw[p_tax_cols].apply(pd.to_numeric, errors="coerce").fillna(0).sum(axis=1)

            books_clean = pd.DataFrame({
                "GSTIN": df_books_raw[b_gstin].astype(str).str.strip().str.upper(),
                "Invoice_No": clean_invoice_no(df_books_raw[b_inv]),
                "Taxable_Value": pd.to_numeric(df_books_raw[b_taxable], errors="coerce").fillna(0),
                "Total_Tax": books_total_tax
            })

            if b_name != "Auto Fetch from GSTR-2B (Optional)":
                books_clean["Supplier_Name"] = (
                    df_books_raw[b_name].astype(str).str.strip().replace(["nan", "None", "NaN"], "")
                )
            else:
                books_clean["Supplier_Name"] = ""

            if b_mobile != "Use Party Master File (Optional)":
                books_clean["Mobile"] = (
                    df_books_raw[b_mobile]
                    .astype(str)
                    .str.replace(r"\.0$", "", regex=True)
                    .str.strip()
                    .replace(["nan", "None", "NaN"], "")
                )
            else:
                books_clean["Mobile"] = ""

            p2b_dict = {
                "GSTIN": df_2b_raw[p_gstin].astype(str).str.strip().str.upper(),
                "Invoice_No": clean_invoice_no(df_2b_raw[p_inv]),
                "Taxable_Value": pd.to_numeric(df_2b_raw[p_taxable], errors="coerce").fillna(0),
                "Total_Tax": p2b_total_tax
            }
            if p_name != "None":
                p2b_dict["Name_2B"] = (
                    df_2b_raw[p_name].astype(str).str.strip().replace(["nan", "None", "NaN"], "")
                )

            p2b_clean = pd.DataFrame(p2b_dict)

            books_clean = books_clean[books_clean["GSTIN"].str.len() == 15]
            p2b_clean = p2b_clean[p2b_clean["GSTIN"].str.len() == 15]

            gstin_name_map = {}
            valid_books_names = books_clean[books_clean["Supplier_Name"] != ""]
            gstin_name_map.update(dict(zip(valid_books_names["GSTIN"], valid_books_names["Supplier_Name"])))

            if "Name_2B" in p2b_clean.columns:
                valid_2b = p2b_clean[p2b_clean["Name_2B"] != ""]
                gstin_name_map.update(dict(zip(valid_2b["GSTIN"], valid_2b["Name_2B"])))

            if df_master_raw is not None:
                master_dict = {"GSTIN": df_master_raw[m_gstin].astype(str).str.strip().str.upper()}
                if m_name and m_name != "None":
                    master_dict["Master_Name"] = (
                        df_master_raw[m_name].astype(str).str.strip().replace(["nan", "None", "NaN"], "")
                    )
                master_dict["Master_Mobile"] = (
                    df_master_raw[m_mobile]
                    .astype(str)
                    .str.replace(r"\.0$", "", regex=True)
                    .str.strip()
                    .replace(["nan", "None", "NaN"], "")
                )

                master_clean = pd.DataFrame(master_dict).drop_duplicates(subset=["GSTIN"])
                if "Master_Name" in master_clean.columns:
                    valid_m_names = master_clean[master_clean["Master_Name"] != ""]
                    gstin_name_map.update(dict(zip(valid_m_names["GSTIN"], valid_m_names["Master_Name"])))

                books_clean = pd.merge(
                    books_clean,
                    master_clean[["GSTIN", "Master_Mobile"]],
                    on="GSTIN",
                    how="left"
                )
                books_clean["Mobile"] = books_clean["Mobile"].replace("", pd.NA).fillna(books_clean["Master_Mobile"])

            books_clean["Mobile"] = books_clean["Mobile"].fillna("")

            merged = pd.merge(
                books_clean,
                p2b_clean,
                on=["GSTIN", "Invoice_No"],
                how="outer",
                suffixes=("_Books", "_2B"),
                indicator=True
            )

            merged["Supplier_Name"] = merged["Supplier_Name"].fillna("").replace("", pd.NA)
            if "Name_2B" in merged.columns:
                merged["Supplier_Name"] = merged["Supplier_Name"].fillna(merged["Name_2B"].replace("", pd.NA))
            merged["Supplier_Name"] = (
                merged["Supplier_Name"]
                .fillna(merged["GSTIN"].map(gstin_name_map))
                .fillna(merged["GSTIN"])
            )

            tax_diff_books = merged["Taxable_Value_Books"].fillna(0)
            tax_diff_2b = merged["Taxable_Value_2B"].fillna(0)
            merged["Taxable_Diff"] = (tax_diff_books - tax_diff_2b).round(2)

            gst_books = merged["Total_Tax_Books"].fillna(0)
            gst_2b = merged["Total_Tax_2B"].fillna(0)
            merged["Tax_Diff"] = (gst_books - gst_2b).round(2)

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

                lines = [
                    f"• *{r['Invoice_No']}* | GST: ₹{r['Total_Tax_Books']:,.2f} ({r['Status']})"
                    for _, r in group.iterrows()
                ]
                bills_str = "\n".join(lines)
                tot_tax = group["Total_Tax_Books"].sum()
                cnt = len(group)

                if selected_lang == "English":
                    msg = (
                        f"Hello *{name}*,\n"
                        f"Your following *{cnt} invoice(s)* (Total GST: *₹{tot_tax:,.2f}*) "
                        f"are not reflecting properly in our GSTR-2B:\n\n{bills_str}\n\n"
                        f"Kindly file/update your GSTR-1 at the earliest."
                    )
                elif selected_lang == "Hindi":
                    msg = (
                        f"नमस्ते *{name}*,\n"
                        f"आपके नीचे दिए गए *{cnt} बिल* (कुल GST: *₹{tot_tax:,.2f}*) "
                        f"हमारे GSTR-2B पोर्टल में शो नहीं हो रहे हैं:\n\n{bills_str}\n\n"
                        f"कृपया जल्द से जल्द अपना GSTR-1 फाइल/अपडेट करें।"
                    )
                elif selected_lang == "Gujarati":
                    msg = (
                        f"નમસ્તે *{name}*,\n"
                        f"તમારા નીચે મુજબના *{cnt} બિલ* (કુલ GST: *₹{tot_tax:,.2f}*) "
                        f"અમારા GSTR-2B પોર્ટલમાં દેખાતા નથી:\n\n{bills_str}\n\n"
                        f"કૃપા કરીને વહેલી તકે તમારું GSTR-1 ફાઈલ/અપડેટ કરશો."
                    )
                else:
                    msg = (
                        f"नमस्कार *{name}*,\n"
                        f"तुमची खालील *{cnt} बिले* (एकूण GST: *₹{tot_tax:,.2f}*) "
                        f"आमच्या GSTR-2B पोर्टलवर दिसत नाहीत:\n\n{bills_str}\n\n"
                        f"कृपया लवकरात लवकर तुमचे GSTR-1 फाईल/अपडेट करावे."
                    )

                link = f"https://wa.me/{phone}?text={urllib.parse.quote(msg)}" if len(phone) >= 12 else ""
                return pd.Series({
                    "Supplier_Name": name,
                    "Mobile": phone if phone else "No Mobile",
                    "Pending_Bills": cnt,
                    "Blocked_GST": round(tot_tax, 2),
                    "Invoices": ", ".join(group["Invoice_No"]),
                    "Message_Text": msg,
                    "WhatsApp_Action": link
                })

            if len(pending_df) > 0:
                summary_wa = pending_df.groupby("GSTIN", as_index=False).apply(build_wa)
            else:
                wa_cols = [
                    "GSTIN", "Supplier_Name", "Mobile", "Pending_Bills",
                    "Blocked_GST", "Invoices", "Message_Text", "WhatsApp_Action"
                ]
                summary_wa = pd.DataFrame(columns=wa_cols)

            st.success("✅ Reconciliation Completed Successfully!")
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Total Valid GST Bills", len(merged))
            m2.metric("Matched Bills", len(merged[merged["Status"] == "Matched"]))
            m3.metric("Not in 2B / Mismatch", len(pending_df))
            m4.metric("Missing in Books", len(merged[merged["Status"] == "Missing in Books"]))

            clean_merged = merged.drop(columns=["_merge", "Master_Mobile", "Name_2B"], errors="ignore")
            front_cols = ["GSTIN", "Supplier_Name", "Invoice_No", "Status"]
            other_cols = [c for c in clean_merged.columns if c not in front_cols]
            clean_merged = clean_merged[front_cols + other_cols]

            t1, t2, t3, t4 = st.tabs([
                "📲 Consolidated WhatsApp",
                "⚠️ Not in 2B / Mismatch",
                "🔍 Missing in Books",
                "✅ Matched Bills"
            ])

            with t1:
                wa_display_cols = [
                    "GSTIN", "Supplier_Name", "Mobile", "Pending_Bills",
                    "Blocked_GST", "Invoices", "WhatsApp_Action"
                ]
                st.dataframe(
                    summary_wa[wa_display_cols],
                    column_config={
                        "WhatsApp_Action": st.column_config.LinkColumn(
                            "Action",
                            display_text="📲 Send WhatsApp"
                        )
                    },
                    use_container_width=True
                )
            with t2:
                st.dataframe(
                    clean_merged[clean_merged["Status"].isin(["Not in GSTR-2B", "Mismatch"])],
                    use_container_width=True
                )
            with t3:
                st.dataframe(
                    clean_merged[clean_merged["Status"] == "Missing in Books"],
                    use_container_width=True
                )
            with t4:
                st.dataframe(
                    clean_merged[clean_merged["Status"] == "Matched"],
                    use_container_width=True
                )

            output = io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                summary_wa.drop(columns=["WhatsApp_Action"], errors="ignore").to_excel(
                    writer, sheet_name="WhatsApp_FollowUp", index=False
                )
                clean_merged[clean_merged["Status"] == "Matched"].to_excel(
                    writer, sheet_name="Matched_Bills", index=False
                )
                clean_merged[clean_merged["Status"] == "Mismatch"].to_excel(
                    writer, sheet_name="Mismatched_Bills", index=False
                )
                clean_merged[clean_merged["Status"] == "Not in GSTR-2B"].to_excel(
                    writer, sheet_name="Not_In_GSTR2B", index=False
                )
                clean_merged[clean_merged["Status"] == "Missing in Books"].to_excel(
                    writer, sheet_name="Missing_In_Books", index=False
                )

            st.divider()
            st.download_button(
                label="📥 Download Complete 5-Sheet Reconciliation Excel",
                data=output.getvalue(),
                file_name=f"GST_Reconciliation_{selected_lang}_{datetime.today().strftime('%Y%m%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )
    except Exception as e:
        st.error(f"Error processing files: {e}")
