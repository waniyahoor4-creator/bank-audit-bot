import streamlit as st
import pandas as pd
import pypdf
import re
import io

st.set_page_config(page_title="Tax Audit Bot", layout="centered", initial_sidebar_state="collapsed")
st.title("📊 Custom Tax Audit Bot (Income vs Family Transfers)")
st.write("Meezan Bank ki PDF upload karein, family names filter karein aur final Excel report download karein.")

def clean_account_name(desc):
    desc = desc.upper()
    desc = desc.replace("MONEY RECEIVED FROM", "").replace("MONEY TRANSFERRED TO", "")
    desc = desc.replace("EASYPAISA", "").replace("JAZZCASH", "").replace("NAYAPAY", "").replace("SADAPAY", "")
    desc = re.sub(r'XXXX\d+|STAN\s*\(\d+\)|STAN\d+|\b\d{4,}\b', '', desc)
    desc = re.sub(r'[^A-Z\s]', '', desc)
    return re.sub(r'\s+', ' ', desc).strip()

def process_meezan_statement(raw_text, family_names_list):
    lines = raw_text.split('\n')
    transactions = []
    current_desc = []
    current_date = ""
    family_keywords = [name.upper().strip() for name in family_names_list if name.strip()]
    
    for line in lines:
        line = line.strip()
        if not line or any(k in line for k in ["Account Statement", "Booking Date", "Available Balance", "PAGE", "MEEZAN"]):
            continue
        date_match = re.search(r'\b\d{2}\s+[A-Za-z]{3}\s+\d{4}\b', line)
        amount_matches = re.findall(r'([-+])?\s*PKR\s*([\d,]+\.\d{2})', line)
        
        if date_match or amount_matches:
            if current_desc and len(amount_matches) > 0:
                desc_str = " ".join(current_desc).strip()
                sign = amount_matches[0][0]
                amt_str = amount_matches[0][1].replace(',', '')
                amount = float(amt_str)
                tx_type = "Debit"
                if sign == "+" or "Received" in desc_str or "Credit" in line:
                    tx_type = "Credit"
                elif sign == "-" or "Transferred" in desc_str or "Charges" in desc_str or "Withdrawal" in desc_str or "Debit" in line:
                    tx_type = "Debit"
                
                clean_name = clean_account_name(desc_str)
                tax_category = "Other Outflow"
                if tx_type == "Credit":
                    is_family = "RIZWAN" in clean_name or "SELF" in clean_name or "OWN ACCOUNT" in clean_name
                    for fam_name in family_keywords:
                        if fam_name and fam_name in clean_name:
                            is_family = True
                            break
                    tax_category = "Family / Personal Transfer (Non-Taxable)" if is_family else "Actual Income (Taxable)"
                else:
                    if "CHARGES" in desc_str.upper() or "TAX" in desc_str.upper() or "FED" in desc_str.upper():
                        tax_category = "Bank Charges & Taxes"
                    elif "WITHDRAWAL" in desc_str.upper():
                        tax_category = "Cash Withdrawal"
                    else:
                        tax_category = "Business/Personal Expense"
                    
                transactions.append({
                    "Date": current_date if current_date else date_match.group(0) if date_match else "N/A",
                    "Account Name": clean_name if clean_name else "BANK CHARGES",
                    "Type": tx_type,
                    "Amount (PKR)": amount,
                    "Tax Category": tax_category
                })
                current_desc = []
            if date_match:
                current_date = date_match.group(0)
                line = line.replace(current_date, "").strip()
            clean_line_text = re.sub(r'([-+])?\s*PKR\s*([\d,]+\.\d{2})', '', line).strip()
            if clean_line_text:
                current_desc.append(clean_line_text)
        else:
            current_desc.append(line)
            
    return pd.DataFrame(transactions) if transactions else None

# Sidebar Configuration
st.sidebar.header("⚙️ Tax Audit Settings")
family_input = st.sidebar.text_area("Family Names (Comma `,` se alag karein):", value="Saim Ziab, Iqra Ishaq")
family_list = family_input.split(",")

uploaded_file = st.file_uploader("Meezan Bank PDF Statement select karein", type=["pdf"])
pasted_text = st.text_area("Ya phir text yahan paste karein:")

df_result = None
if uploaded_file:
    pdf_reader = pypdf.PdfReader(uploaded_file)
    full_text = "".join([page.extract_text() + "\n" for page in pdf_reader.pages])
    df_result = process_meezan_statement(full_text, family_list)
elif pasted_text:
    df_result = process_meezan_statement(pasted_text, family_list)

if df_result is not None:
    st.success("Tax Audit Analysis Updated!")
    credits_df = df_result[df_result['Type'] == 'Credit']
    actual_income = credits_df[credits_df['Tax Category'] == 'Actual Income (Taxable)']['Amount (PKR)'].sum()
    family_transfer = credits_df[credits_df['Tax Category'] == 'Family / Personal Transfer (Non-Taxable)']['Amount (PKR)'].sum()
    
    # Mobile responsive columns
col1, col2 = st.columns([1, 1])
    col1.metric(label="💰 Total Actual Income (Taxable)", value=f"PKR {actual_income:,.2f}")
    col2.metric(label="🏠 Total Family Transfers (Non-Taxable)", value=f"PKR {family_transfer:,.2f}")
    
    st.markdown("---")
    
    # EXCEL GENERATION LOGIC FOR DOWNLOAD BUTTON
    inc_grouped = credits_df[credits_df['Tax Category'] == 'Actual Income (Taxable)'].groupby("Account Name")["Amount (PKR)"].agg(['sum', 'count']).reset_index().rename(columns={'sum': 'Total Income (PKR)', 'count': 'Transactions'})
    fam_grouped = credits_df[credits_df['Tax Category'] == 'Family / Personal Transfer (Non-Taxable)'].groupby("Account Name")["Amount (PKR)"].agg(['sum', 'count']).reset_index().rename(columns={'sum': 'Total Exempted (PKR)', 'count': 'Transactions'})
    
    # Create excel in memory buffer
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        inc_grouped.to_excel(writer, sheet_name='Actual Taxable Income', index=False)
        fam_grouped.to_excel(writer, sheet_name='Family Transfers Exempted', index=False)
        df_result.to_excel(writer, sheet_name='Full Audited Ledger', index=False)
    
    st.download_button(
        label="📥 Download Full Audit Report (Excel Document)",
        data=buffer.getvalue(),
        file_name="Bank_Statement_Tax_Audit_Report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    
    st.markdown("---")
    st.subheader("📋 Tax Declaration Breakdown")
    tab_inc, tab_fam = st.tabs(["💵 Actual Income Items", "👪 Family/Self Items"])
    with tab_inc:
        st.dataframe(inc_grouped.sort_values(by='Total Income (PKR)', ascending=False), use_container_width=True)
    with tab_fam:
        st.dataframe(fam_grouped.sort_values(by='Total Exempted (PKR)', ascending=False), use_container_width=True)
