import streamlit as st
import pandas as pd
import json
import re
import io
from PIL import Image
from google import genai
from google.genai import types

st.set_page_config(page_title="Zero-Error GST AI Suite", layout="wide")
st.title("🇮🇳 100% Free & Zero-Error Universal GST AI Suite (GSTR-1, 3B, 9 & 9C)")
st.caption("Supports Excel (.xlsx), CSV (.csv), Scanned/Digital PDF (.pdf) & Invoice Images (.jpg, .png)")

# Sidebar Settings
with st.sidebar:
    st.header("⚙️ Compliance Settings")
    api_key = st.text_input("Free Gemini API Key", type="password")
    own_gstin = st.text_input("Business GSTIN (15 Digits)", max_chars=15).upper()
    return_period = st.text_input("Return Period (MMYYYY / FY)", value="122026")
    st.info("💡 Upload Excel, CSV, PDF, or Invoice Photos — AI extracts & maps data automatically; Python enforces 100% GST math & validation.")

# Safe Number Converter
def safe_float(val, default=0.0):
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = re.sub(r"[^\d.\-]", "", str(val).strip())
    try:
        return float(s) if s else default
    except ValueError:
        return default

# Strict GSTIN Validator
def validate_gstin(gstin):
    if not isinstance(gstin, str):
        return False
    pattern = r"^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z]{1}[1-9A-Z]{1}Z[0-9A-Z]{1}$"
    return bool(re.match(pattern, gstin.strip().upper()))

# Universal AI Extractor (Handles Excel, CSV, PDF & Images!)
def extract_universal_data(uploaded_file, key):
    fname = uploaded_file.name.lower()
    client = genai.Client(api_key=key)

    # Case 1: Excel or CSV
    if fname.endswith((".xlsx", ".xls", ".csv")):
        df = pd.read_excel(uploaded_file) if fname.endswith((".xlsx", ".xls")) else pd.read_csv(uploaded_file)
        df = df.dropna(how="all")
        sample = df.head(2).astype(str).to_dict(orient="records")
        prompt = f"""
        Columns: {list(df.columns)}
        Sample rows: {sample}
        Map these columns to standard GST keys: ['gstin', 'party_name', 'inv_no', 'inv_date', 'pos', 'taxable_val', 'rate', 'igst', 'cgst', 'sgst', 'cess', 'hsn', 'qty'].
        Do NOT map date columns to 'rate' or 'taxable_val'. Return ONLY valid JSON mapping standard_key -> original_column_name (or null).
        """
        resp = client.models.generate_content(model="gemini-3.5-flash-lite", contents=prompt)
        col_map = json.loads(resp.text.replace("```json", "").replace("```", "").strip())

        records = []
        for idx, row in df.iterrows():
            rec = {"_row": idx + 2}
            for std_k, orig_c in col_map.items():
                val = row.get(orig_c) if orig_c and orig_c in df.columns else None
                rec[std_k] = None if pd.isna(val) else val
            records.append(rec)
        return records, col_map

    # Case 2: PDF or Image (JPG, PNG, WEBP)
    else:
        file_bytes = uploaded_file.getvalue()
        mime = "application/pdf" if fname.endswith(".pdf") else (
            "image/png" if fname.endswith(".png") else "image/jpeg"
        )
        prompt = """
        Extract ALL GST invoice line items or register rows from this PDF/Image.
        Return ONLY a valid JSON list of objects with these exact keys:
        [{"gstin": "", "party_name": "", "inv_no": "", "inv_date": "DD-MM-YYYY", "pos": "state_code_2_digits", "taxable_val": 0.0, "rate": 0.0, "igst": 0.0, "cgst": 0.0, "sgst": 0.0, "hsn": "", "qty": 1}]
        Use null or 0 if a field is not present. Do not include markdown formatting.
        """
        resp = client.models.generate_content(
            model="gemini-3.5-flash-lite",
            contents=[
                types.Part.from_bytes(data=file_bytes, mime_type=mime),
                prompt
            ]
        )
        extracted = json.loads(resp.text.replace("```json", "").replace("```", "").strip())
        if isinstance(extracted, dict):
            extracted = [extracted]
        for i, r in enumerate(extracted):
            r["_row"] = i + 1
        return extracted, {"source": f"AI Vision/PDF Extraction ({uploaded_file.name})"}

# Helper: Export multiple DataFrames to Formatted Excel
def to_excel(sheets_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        for sheet_name, df_data in sheets_dict.items():
            df_data.to_excel(writer, sheet_name=sheet_name[:31], index=False)
    return output.getvalue()

SUPPORTED_TYPES = ["xlsx", "xls", "csv", "pdf", "png", "jpg", "jpeg", "webp"]

# 4 Main Tabs
tab1, tab2, tab3, tab4 = st.tabs([
    "📄 GSTR-1 (Universal Review & JSON)",
    "📊 GSTR-3B & 2B Reconciliation",
    "📅 GSTR-9 (Annual Return)",
    "⚖️ GSTR-9C (Audit Reco)"
])

# ==================== TAB 1: GSTR-1 ====================
with tab1:
    st.subheader("GSTR-1 Preparation & Document Review (Excel / CSV / PDF / Image)")
    sales_files = st.file_uploader(
        "Upload Sales Register or Multiple Invoice PDFs/Images",
        type=SUPPORTED_TYPES,
        accept_multiple_files=True,
        key="gstr1_up"
    )
    
    if sales_files and st.button("🚀 Extract, Review & Generate GSTR-1", key="btn_gstr1"):
        if not api_key or not validate_gstin(own_gstin):
            st.error("Please enter a valid Gemini API Key and 15-digit Business GSTIN in the sidebar!")
        else:
            with st.spinner("Reading files (Excel/PDF/Images) & running zero-error GST checks..."):
                try:
                    all_records = []
                    for f in sales_files:
                        recs, info = extract_universal_data(f, api_key)
                        for r in recs:
                            r["_file"] = f.name
                        all_records.extend(recs)

                    errors, b2b_list, b2cl_list, b2cs_list, hsn_list = [], [], [], [], []
                    sup_state = own_gstin[:2]

                    for row in all_records:
                        r_num = f"{row.get('_file')} (Row {row.get('_row')})"
                        gstin = str(row.get("gstin") or "").strip().upper()
                        inv_no = str(row.get("inv_no") or "").strip()
                        inv_dt = str(row.get("inv_date") or "").strip()[:10]
                        pos_raw = str(row.get("pos") or "").strip()

                        txval = round(safe_float(row.get("taxable_val")), 2)
                        igst = round(safe_float(row.get("igst")), 2)
                        cgst = round(safe_float(row.get("cgst")), 2)
                        sgst = round(safe_float(row.get("sgst")), 2)
                        actual_tax = round(igst + cgst + sgst, 2)

                        rt_raw = safe_float(row.get("rate"), -1)
                        rt = rt_raw if rt_raw >= 0 else (round((actual_tax / txval) * 100, 2) if txval > 0 else 0.0)
                        hsn = str(row.get("hsn") or "9999").strip()
                        qty = safe_float(row.get("qty"), 1.0)

                        if txval == 0 and actual_tax == 0 and not inv_no:
                            continue

                        is_b2b = gstin not in ["", "NAN", "NONE", "URP", "UNREGISTERED", "NULL"]
                        if is_b2b and not validate_gstin(gstin):
                            errors.append({"Source": r_num, "Invoice": inv_no, "Issue": f"Invalid Customer GSTIN: {gstin}"})
                            continue

                        pos = gstin[:2] if is_b2b else (pos_raw[:2] if len(pos_raw) >= 2 and pos_raw[:2].isdigit() else sup_state)
                        expected_tax = round(txval * (rt / 100), 2)

                        if pos == sup_state and igst > 0:
                            errors.append({"Source": r_num, "Invoice": inv_no, "Issue": "Intra-state sale has IGST instead of CGST/SGST"})
                            continue
                        if pos != sup_state and (cgst > 0 or sgst > 0):
                            errors.append({"Source": r_num, "Invoice": inv_no, "Issue": "Inter-state sale has CGST/SGST instead of IGST"})
                            continue
                        if abs(expected_tax - actual_tax) > 1.0:
                            errors.append({"Source": r_num, "Invoice": inv_no, "Issue": f"Tax Mismatch: Expected {expected_tax}, Got {actual_tax}"})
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

                    with st.expander("🔍 Preview Extracted Raw Data"):
                        st.dataframe(pd.DataFrame(all_records), use_container_width=True)

                    if errors:
                        st.error(f"❌ {len(errors)} Compliance Errors Found! Review below:")
                        err_df = pd.DataFrame(errors)
                        st.dataframe(err_df, use_container_width=True)
                        st.download_button("📥 Download Error Report (Excel)", to_excel({"Errors": err_df}), "GSTR1_Error_Report.xlsx")
                    else:
                        st.success("✅ 0 Errors Found! All Documents Verified & GSTR-1 Ready.")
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
                            "hsn": {"data": hsn_df.to_dict(orient="records")} if not hsn_df.empty else {}
                        }

                        excel_bytes = to_excel({
                            "B2B": pd.DataFrame(b2b_list),
                            "B2CL": pd.DataFrame(b2cl_list),
                            "B2CS": pd.DataFrame(b2cs_list),
                            "HSN_Summary": hsn_df
                        })

                        col_d1, col_d2 = st.columns(2)
                        col_d1.download_button("📥 Download Official GSTR-1 JSON", json.dumps(official_gstr1_json, indent=2), f"GSTR1_{own_gstin}_{return_period}.json", "application/json")
                        col_d2.download_button("📥 Download Official GSTR-1 Excel", excel_bytes, f"GSTR1_Official_{own_gstin}_{return_period}.xlsx")
                except Exception as e:
                    st.error(f"Processing Error: {e}")

# ==================== TAB 2: GSTR-3B & 2B RECO ====================
with tab2:
    st.subheader("GSTR-3B Summary & Purchase vs GSTR-2B AI Reconciliation (Excel / PDF / Image)")
    col_u1, col_u2, col_u3 = st.columns(3)
    s_3b = col_u1.file_uploader("1. Sales (Excel/PDF/Img)", type=SUPPORTED_TYPES, key="s3b")
    p_3b = col_u2.file_uploader("2. Purchases (Excel/PDF/Img)", type=SUPPORTED_TYPES, key="p3b")
    g2b_file = col_u3.file_uploader("3. GSTR-2B (Excel/PDF)", type=SUPPORTED_TYPES, key="g2b")

    if s_3b and p_3b and st.button("🚀 Reconcile 2B & Generate GSTR-3B", key="btn_3b"):
        if not api_key:
            st.error("Enter Free Gemini API Key in sidebar!")
        else:
            with st.spinner("Extracting & reconciling Sales, Purchases & GSTR-2B..."):
                try:
                    recs_s, _ = extract_universal_data(s_3b, api_key)
                    recs_p, _ = extract_universal_data(p_3b, api_key)
                    df_s = pd.DataFrame(recs_s)
                    df_p = pd.DataFrame(recs_p)

                    out_tx = df_s["taxable_val"].apply(safe_float).sum() if "taxable_val" in df_s else 0
                    out_igst = df_s["igst"].apply(safe_float).sum() if "igst" in df_s else 0
                    out_cgst = df_s["cgst"].apply(safe_float).sum() if "cgst" in df_s else 0
                    out_sgst = df_s["sgst"].apply(safe_float).sum() if "sgst" in df_s else 0

                    in_igst = df_p["igst"].apply(safe_float).sum() if "igst" in df_p else 0
                    in_cgst = df_p["cgst"].apply(safe_float).sum() if "cgst" in df_p else 0
                    in_sgst = df_p["sgst"].apply(safe_float).sum() if "sgst" in df_p else 0

                    reco_df = pd.DataFrame({"Status": ["GSTR-2B file not uploaded - Showing Books ITC"]})
                    if g2b_file:
                        recs_2b, _ = extract_universal_data(g2b_file, api_key)
                        df_2b = pd.DataFrame(recs_2b)
                        p_clean = pd.DataFrame({
                            "GSTIN": df_p["gstin"].astype(str).str.upper().str.strip(),
                            "Inv_No": df_p["inv_no"].astype(str).str.upper().str.strip(),
                            "Books_Tax": df_p["igst"].apply(safe_float) + df_p["cgst"].apply(safe_float) + df_p["sgst"].apply(safe_float)
                        })
                        b2_clean = pd.DataFrame({
                            "GSTIN": df_2b["gstin"].astype(str).str.upper().str.strip(),
                            "Inv_No": df_2b["inv_no"].astype(str).str.upper().str.strip(),
                            "GSTR2B_Tax": df_2b["igst"].apply(safe_float) + df_2b["cgst"].apply(safe_float) + df_2b["sgst"].apply(safe_float)
                        })
                        reco_df = pd.merge(p_clean, b2_clean, on=["GSTIN", "Inv_No"], how="outer").fillna(0)
                        reco_df["Diff"] = round(reco_df["Books_Tax"] - reco_df["GSTR2B_Tax"], 2)
                        reco_df["Match_Status"] = reco_df.apply(
                            lambda r: "Exact Match" if abs(r["Diff"]) <= 1 else ("Missing in 2B" if r["GSTR2B_Tax"] == 0 else ("Missing in Books" if r["Books_Tax"] == 0 else "Amount Mismatch")), axis=1
                        )

                    summary_3b = pd.DataFrame([
                        {"Table": "3.1(a) Outward Taxable Supplies", "Taxable": round(out_tx, 2), "IGST": round(out_igst, 2), "CGST": round(out_cgst, 2), "SGST": round(out_sgst, 2)},
                        {"Table": "4(A)(5) All Other ITC (Books)", "Taxable": 0, "IGST": round(in_igst, 2), "CGST": round(in_cgst, 2), "SGST": round(in_sgst, 2)},
                        {"Table": "Net Tax Payable (Before Cash/Credit Set-off)", "Taxable": 0, "IGST": round(out_igst - in_igst, 2), "CGST": round(out_cgst - in_cgst, 2), "SGST": round(out_sgst - in_sgst, 2)}
                    ])

                    st.dataframe(summary_3b, use_container_width=True)
                    if g2b_file:
                        st.subheader("GSTR-2B vs Purchase Reconciliation")
                        st.dataframe(reco_df, use_container_width=True)

                    gstr3b_json = {"gstin": own_gstin, "ret_period": return_period, "sup_details": {"osup_det": {"txval": out_tx, "iamt": out_igst, "camt": out_cgst, "samt": out_sgst}}, "itc_elg": {"itc_avl": [{"ty": "OTH", "iamt": in_igst, "camt": in_cgst, "samt": in_sgst}]}}
                    
                    c_a, c_b = st.columns(2)
                    c_a.download_button("📥 Download GSTR-3B JSON", json.dumps(gstr3b_json, indent=2), f"GSTR3B_{own_gstin}_{return_period}.json")
                    c_b.download_button("📥 Download 3B & 2B Reco Excel", to_excel({"GSTR3B_Summary": summary_3b, "2B_Reco": reco_df}), f"GSTR3B_Reco_{own_gstin}.xlsx")
                except Exception as e:
                    st.error(f"Error: {e}")

# ==================== TAB 3: GSTR-9 (ANNUAL RETURN) ====================
with tab3:
    st.subheader("GSTR-9 Annual Return Consolidation & Verification")
    c9_1, c9_2 = st.columns(2)
    g1_yr = c9_1.number_input("Total Annual Turnover as per GSTR-1 (₹)", min_value=0.0, step=1000.0)
    bks_yr = c9_2.number_input("Total Annual Turnover as per Audited Books (₹)", min_value=0.0, step=1000.0)
    
    c9_3, c9_4 = st.columns(2)
    itc_3b = c9_3.number_input("Total ITC Claimed in GSTR-3B (Table 6A) (₹)", min_value=0.0, step=100.0)
    itc_2b = c9_4.number_input("Total ITC Available in GSTR-2B (Table 8A) (₹)", min_value=0.0, step=100.0)

    if st.button("🚀 Generate GSTR-9 Working & JSON", key="btn_9"):
        to_diff = round(bks_yr - g1_yr, 2)
        itc_diff = round(itc_2b - itc_3b, 2)
        g9_df = pd.DataFrame([
            {"GSTR-9 Table": "Table 4 & 5 - Annual Outward Turnover", "Books_Amount": bks_yr, "Portal_Amount": g1_yr, "Difference": to_diff, "Remark": "Matched" if to_diff == 0 else "Declare in Table 10/11 or Pay via DRC-03"},
            {"GSTR-9 Table": "Table 6 & 8 - Annual ITC Reconciliation", "Books_Amount": itc_3b, "Portal_Amount": itc_2b, "Difference": itc_diff, "Remark": "Matched" if itc_diff == 0 else ("Unclaimed ITC Lapsed" if itc_diff > 0 else "Excess ITC Reversal Required")}
        ])
        st.dataframe(g9_df, use_container_width=True)
        g9_json = {"gstin": own_gstin, "fp": return_period, "table4": {"tot_to": g1_yr}, "table8": {"itc_2a": itc_2b, "itc_3b": itc_3b, "diff": itc_diff}}
        col9_a, col9_b = st.columns(2)
        col9_a.download_button("📥 Download GSTR-9 JSON", json.dumps(g9_json, indent=2), f"GSTR9_{own_gstin}.json")
        col9_b.download_button("📥 Download GSTR-9 Working Excel", to_excel({"GSTR9_Summary": g9_df}), f"GSTR9_Working_{own_gstin}.xlsx")

# ==================== TAB 4: GSTR-9C (RECONCILIATION STATEMENT) ====================
with tab4:
    st.subheader("GSTR-9C Audited Financial Statements vs GSTR-9 Reconciliation")
    col9c_1, col9c_2 = st.columns(2)
    aud_to = col9c_1.number_input("Table 5A: Turnover as per Audited Financial Statements (₹)", min_value=0.0, step=1000.0)
    unbilled_beg = col9c_1.number_input("Table 5B: (+) Unbilled Revenue at Beginning of FY (₹)", min_value=0.0, step=100.0)
    unadj_adv_end = col9c_1.number_input("Table 5C: (+) Unadjusted Advances at End of FY (₹)", min_value=0.0, step=100.0)
    
    unbilled_end = col9c_2.number_input("Table 5G: (-) Unbilled Revenue at End of FY (₹)", min_value=0.0, step=100.0)
    unadj_adv_beg = col9c_2.number_input("Table 5H: (-) Unadjusted Advances at Beginning of FY (₹)", min_value=0.0, step=100.0)
    g9_declared_to = col9c_2.number_input("Table 5P: Annual Turnover Declared in GSTR-9 (₹)", min_value=0.0, step=1000.0)

    if st.button("🚀 Compute GSTR-9C Table 5 Reconciliation", key="btn_9c"):
        reconciled_to = round(aud_to + unbilled_beg + unadj_adv_end - unbilled_end - unadj_adv_beg, 2)
        unreconciled_diff = round(reconciled_to - g9_declared_to, 2)

        df_9c = pd.DataFrame([
            {"Particulars": "5A. Turnover as per Audited Financials", "Amount": aud_to},
            {"Particulars": "5B. (+) Unbilled Revenue (Opening)", "Amount": unbilled_beg},
            {"Particulars": "5C. (+) Unadjusted Advances (Closing)", "Amount": unadj_adv_end},
            {"Particulars": "5G. (-) Unbilled Revenue (Closing)", "Amount": -unbilled_end},
            {"Particulars": "5H. (-) Unadjusted Advances (Opening)", "Amount": -unadj_adv_beg},
            {"Particulars": "5O. Reconciled Annual Turnover", "Amount": reconciled_to},
            {"Particulars": "5P. Turnover Declared in GSTR-9", "Amount": g9_declared_to},
            {"Particulars": "5Q. Unreconciled Turnover Difference", "Amount": unreconciled_diff}
        ])
        st.dataframe(df_9c, use_container_width=True)
        if unreconciled_diff == 0:
            st.success("✅ Zero Unreconciled Difference! Ready for GSTR-9C Filing.")
        else:
            st.warning(f"⚠️ Unreconciled Difference of ₹{unreconciled_diff:,.2f} found — Reason must be disclosed in Table 6.")

        g9c_json = {"gstin": own_gstin, "fp": return_period, "table5": {"aud_to": aud_to, "rec_to": reconciled_to, "g9_to": g9_declared_to, "unrec_diff": unreconciled_diff}}
        c9c_a, c9c_b = st.columns(2)
        c9c_a.download_button("📥 Download GSTR-9C JSON", json.dumps(g9c_json, indent=2), f"GSTR9C_{own_gstin}.json")
        c9c_b.download_button("📥 Download GSTR-9C Reconciliation Excel", to_excel({"Table5_Reco": df_9c}), f"GSTR9C_Reco_{own_gstin}.xlsx")
