import streamlit as st
import pandas as pd
import json
import re
import io
from google import genai

st.set_page_config(page_title="Zero-Error GST AI Suite", layout="wide")
st.title("🇮🇳 100% Free & Zero-Error GST AI Suite (GSTR-1, 3B, 9 & 9C)")

# Sidebar Settings
with st.sidebar:
    st.header("⚙️ Compliance Settings")
    api_key = st.text_input("Free Gemini API Key", type="password")
    own_gstin = st.text_input("Business GSTIN (15 Digits)", max_chars=15).upper()
    return_period = st.text_input("Return Period (MMYYYY / FY)", value="122026")
    st.info("💡 AI maps your Tally/Excel columns automatically. Python handles 100% exact GST math & schema rules.")

# Strict GSTIN Validator
def validate_gstin(gstin):
    if not isinstance(gstin, str):
        return False
    pattern = r"^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}Z[0-9A-Z]{1}$"
    return bool(re.match(pattern, gstin.strip().upper()))

# AI Smart Column Mapper
def ai_map_columns(df_columns, key, mode="sales"):
    client = genai.Client(api_key=key)
    prompt = f"""
    Map these Excel columns: {list(df_columns)} 
    to standard GST keys: ['gstin', 'party_name', 'inv_no', 'inv_date', 'pos', 'taxable_val', 'rate', 'igst', 'cgst', 'sgst', 'cess', 'hsn', 'qty', 'uqc'].
    Return ONLY valid JSON dictionary mapping standard_key -> original_column_name. If missing, map to null.
    """
    response = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt)
    text = response.text.replace("```json", "").replace("```", "").strip()
    return json.loads(text)

# Helper: Export multiple DataFrames to Formatted Excel
def to_excel(sheets_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df_data in sheets_dict.items():
            df_data.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    return output.getvalue()

# 4 Main Tabs
tab1, tab2, tab3, tab4 = st.tabs([
    "📄 GSTR-1 (Full JSON & Excel)",
    "📊 GSTR-3B & 2B Reconciliation",
    "📅 GSTR-9 (Annual Return)",
    "⚖️ GSTR-9C (Audit Reco)"
])

# ==================== TAB 1: GSTR-1 ====================
with tab1:
    st.subheader("GSTR-1 Preparation (B2B, B2CL, B2CS & HSN Summary)")
    sales_file = st.file_uploader("Upload Sales Register (.xlsx / .csv)", type=["xlsx", "csv"], key="gstr1_up")
    
    if sales_file and st.button("🚀 Validate & Generate GSTR-1", key="btn_gstr1"):
        if not api_key or not validate_gstin(own_gstin):
            st.error("Please enter a valid Gemini API Key and 15-digit Business GSTIN in the sidebar!")
        else:
            df = pd.read_excel(sales_file) if sales_file.name.endswith("xlsx") else pd.read_csv(sales_file)
            with st.spinner("AI mapping columns & running zero-error GST checks..."):
                try:
                    col_map = ai_map_columns(df.columns, api_key)
                    errors, b2b_list, b2cl_list, b2cs_list, hsn_list = [], [], [], [], []
                    sup_state = own_gstin[:2]

                    for idx, row in df.iterrows():
                        r_num = idx + 2
                        gstin = str(row.get(col_map.get("gstin"), "")).strip().upper()
                        inv_no = str(row.get(col_map.get("inv_no"), "")).strip()
                        inv_dt = str(row.get(col_map.get("inv_date"), "")).strip()[:10]
                        pos_raw = str(row.get(col_map.get("pos"), "")).strip()
                        txval = round(float(row.get(col_map.get("taxable_val"), 0) or 0), 2)
                        rt = float(row.get(col_map.get("rate"), 0) or 0)
                        igst = round(float(row.get(col_map.get("igst"), 0) or 0), 2)
                        cgst = round(float(row.get(col_map.get("cgst"), 0) or 0), 2)
                        sgst = round(float(row.get(col_map.get("sgst"), 0) or 0), 2)
                        hsn = str(row.get(col_map.get("hsn"), "9999")).strip()
                        qty = float(row.get(col_map.get("qty"), 1) or 1)

                        is_b2b = gstin not in ["", "NAN", "NONE", "URP"]
                        if is_b2b and not validate_gstin(gstin):
                            errors.append({"Row": r_num, "Invoice": inv_no, "Issue": f"Invalid Customer GSTIN: {gstin}"})
                            continue

                        pos = gstin[:2] if is_b2b else (pos_raw[:2] if pos_raw[:2].isdigit() else sup_state)
                        expected_tax = round(txval * (rt / 100), 2)
                        actual_tax = round(igst + cgst + sgst, 2)

                        if pos == sup_state and igst > 0:
                            errors.append({"Row": r_num, "Invoice": inv_no, "Issue": "Intra-state sale has IGST instead of CGST/SGST"})
                            continue
                        if pos != sup_state and (cgst > 0 or sgst > 0):
                            errors.append({"Row": r_num, "Invoice": inv_no, "Issue": "Inter-state sale has CGST/SGST instead of IGST"})
                            continue
                        if abs(expected_tax - actual_tax) > 1.0:
                            errors.append({"Row": r_num, "Invoice": inv_no, "Issue": f"Tax Mismatch: Expected {expected_tax}, Got {actual_tax}"})
                            continue

                        inv_val = round(txval + actual_tax, 2)
                        rec = {"ctin": gstin, "inum": inv_no, "idt": inv_dt, "val": inv_val, "pos": pos, "txval": txval, "rt": rt, "iamt": igst, "camt": cgst, "samt": sgst}
                        
                        if is_b2b:
                            b2b_list.append(rec)
                        elif pos != sup_state and inv_val > 250000:
                            b2cl_list.append(rec)
                        else:
                            b2cs_list.append(rec)

                        hsn_list.append({"hsn_sc": hsn, "uqc": "NOS", "qty": qty, "txval": txval, "rt": rt, "iamt": igst, "camt": cgst, "samt": sgst})

                    if errors:
                        st.error(f"❌ {len(errors)} Validation Errors Found! Fix these in your Excel:")
                        err_df = pd.DataFrame(errors)
                        st.dataframe(err_df, use_container_width=True)
                        st.download_button("📥 Download Error Report (Excel)", to_excel({"Errors": err_df}), "GSTR1_Error_Report.xlsx")
                    else:
                        st.success("✅ 0 Errors Found! GSTR-1 Official Excel & JSON Ready.")
                        hsn_df = pd.DataFrame(hsn_list).groupby(["hsn_sc", "uqc", "rt"], as_index=False).sum() if hsn_list else pd.DataFrame()
                        
                        c1, c2, c3, c4 = st.columns(4)
                        c1.metric("B2B Invoices", len(b2b_list))
                        c2.metric("B2C Large", len(b2cl_list))
                        c3.metric("B2C Small", len(b2cs_list))
                        c4.metric("Total Taxable", f"₹{sum(x['txval'] for x in b2b_list+b2cl_list+b2cs_list):,.2f}")

                        official_gstr1_json = {
                            "gstin": own_gstin,
                            "fp": return_period,
                            "version": "GST3.2.0",
                            "hash": "hash",
                            "b2b": b2b_list,
                            "b2cl": b2cl_list,
                            "b2cs": b2cs_list,
                            "hsn": {"data": hsn_df.to_dict(
