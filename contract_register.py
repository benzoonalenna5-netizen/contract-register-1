import streamlit as st
import pandas as pd
import plotly.express as px
from datetime import datetime, timedelta
import os
import io

# --- PAGE CONFIG ---
st.set_page_config(page_title="Contract Register", layout="wide")
st.title("📑 Automated Contract Management Register")

# --- CONSTANTS ---
CSV_FILE = "contract_register.csv"
AUDIT_FILE = "audit_log.csv"

CONTRACT_STATUSES = ["Draft", "Active", "Expired", "Terminated", "Under Negotiation"]
COMPLIANCE_STATUSES = ["Compliant", "Non-Compliant", "Pending Review", "Exempted"]
BEE_STATUSES = ["Level 1", "Level 2", "Level 3", "Level 4", "Level 5", "Level 6", "Level 7", "Level 8", "Non-Compliant", "Exempted"]
RISK_LEVELS = ["Low", "Medium", "High", "Critical"]
CONTRACT_TYPES = ["Service", "Supply", "Lease", "Consultancy", "Partnership", "Other"]
YES_NO = ["Yes", "No"]

COLUMNS = [
    "ID", "Contract Number", "Counterparty", "Type of Contract", "Division",
    "Sub Division", "Purpose of Contract", "Contract Owner", "Contract Drafter",
    "Original Contract Filed", "Name of Signatory", "Date of Signature",
    "Commencement Date", "Expiry Date", "Indefinite/Renewable", "Value",
    "Counterparty Contact Person", "Company Reg Number", "Telephone Number",
    "Email Address", "Physical Address", "City", "Province", "Country",
    "Postal Code", "Contract Status", "Compliance Status", "Risk Level",
    "BEE Status", "BEE Expiry Date", "Comments"
]

# --- AUDIT LOG ---
def log_audit(action, details, user="System"):
    log_entry = {
        "Timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "User": user,
        "Action": action,
        "Details": details
    }
    if os.path.exists(AUDIT_FILE):
        log_df = pd.read_csv(AUDIT_FILE)
        log_df = pd.concat([log_df, pd.DataFrame([log_entry])], ignore_index=True)
    else:
        log_df = pd.DataFrame([log_entry])
    log_df.to_csv(AUDIT_FILE, index=False)

# --- DATA LAYER ---
def load_data():
    if os.path.exists(CSV_FILE):
        df = pd.read_csv(CSV_FILE)
        date_cols = ["Date of Signature", "Commencement Date", "Expiry Date", "Original Contract Filed", "BEE Expiry Date"]
        for col in date_cols:
            if col in df.columns:
                df[col] = pd.to_datetime(df[col], errors='coerce')
        for col in COLUMNS:
            if col not in df.columns and col != "ID":
                if col in ["Indefinite/Renewable"]:
                    df[col] = "No"
                elif col in ["Type of Contract"]:
                    df[col] = "Other"
                elif col in ["Purpose of Contract", "Company Reg Number", "City"]:
                    df[col] = ""
                elif col in ["BEE Expiry Date", "Original Contract Filed"]:
                    df[col] = pd.NaT
                else:
                    df[col] = None
        return df
    else:
        return create_template_data()

def create_template_data():
    data = {
        "ID": [1, 2, 3],
        "Contract Number": ["C-2024-001", "C-2024-002", "C-2024-003"],
        "Counterparty": ["Acme Supplies", "TechGlobal Inc", "FastShip"],
        "Type of Contract": ["Supply", "Service", "Lease"],
        "Division": ["Finance", "IT", "Operations"],
        "Sub Division": ["Procurement", "Software", "Logistics"],
        "Purpose of Contract": ["Office supplies", "Cloud migration", "Warehouse rental"],
        "Contract Owner": ["Sarah Johnson", "Mike Peters", "David Chen"],
        "Contract Drafter": ["John Doe", "Jane Smith", "Alice Ndou"],
        "Original Contract Filed": [datetime(2024,1,15), datetime(2024,5,20), datetime(2024,7,1)],
        "Name of Signatory": ["Robert Brown", "Lisa White", "Thabo Mbeki"],
        "Date of Signature": [datetime(2024,1,30), datetime(2024,5,25), datetime(2024,7,15)],
        "Commencement Date": [datetime(2024,2,1), datetime(2024,6,1), datetime(2024,8,1)],
        "Expiry Date": [datetime(2025,2,1), datetime(2024,12,31), datetime(2024,9,15)],
        "Indefinite/Renewable": ["No", "Yes", "No"],
        "Value": [150000.0, 75000.0, 200000.0],
        "Counterparty Contact Person": ["Alice Green", "Bob Black", "Carol White"],
        "Company Reg Number": ["1998/012345/07", "2005/987654/21", "2010/456789/12"],
        "Telephone Number": ["+27 82 123 4567", "+27 73 987 6543", "+27 79 555 2222"],
        "Email Address": ["alice@acme.com", "bob@techglobal.com", "carol@fastship.com"],
        "Physical Address": ["123 Main St", "45 Long St", "56 Church St"],
        "City": ["Johannesburg", "Cape Town", "Pretoria"],
        "Province": ["Gauteng", "Western Cape", "Gauteng"],
        "Country": ["South Africa", "South Africa", "South Africa"],
        "Postal Code": ["2001", "8001", "0001"],
        "Contract Status": ["Active", "Active", "Expired"],
        "Compliance Status": ["Compliant", "Pending Review", "Non-Compliant"],
        "Risk Level": ["Medium", "Low", "Critical"],
        "BEE Status": ["Level 2", "Level 4", "Level 1"],
        "BEE Expiry Date": [datetime(2025,6,30), datetime(2025,12,31), datetime(2024,12,31)],
        "Comments": ["Standard procurement", "Includes SLA", "Renewal needed"]
    }
    df = pd.DataFrame(data)
    save_data(df)
    log_audit("Template Created", "Initial template data loaded.")
    return df

def save_data(df):
    df_copy = df.copy()
    date_cols = ["Date of Signature", "Commencement Date", "Expiry Date", "Original Contract Filed", "BEE Expiry Date"]
    for col in date_cols:
        if col in df_copy.columns:
            df_copy[col] = df_copy[col].dt.strftime('%Y-%m-%d') if not df_copy[col].isna().all() else df_copy[col]
    df_copy.to_csv(CSV_FILE, index=False)

# --- EXCEL IMPORT / EXPORT ---
def generate_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_to_export = df.copy()
        date_cols = ["Date of Signature", "Commencement Date", "Expiry Date", "Original Contract Filed", "BEE Expiry Date"]
        for col in date_cols:
            if col in df_to_export.columns:
                df_to_export[col] = pd.to_datetime(df_to_export[col]).dt.strftime('%Y-%m-%d')
        if 'Value' in df_to_export.columns:
            df_to_export['Value'] = df_to_export['Value'].map(lambda x: f"R{x:,.2f}")
        df_to_export.to_excel(writer, sheet_name='Contract Register', index=False)
        worksheet = writer.sheets['Contract Register']
        for column in df_to_export:
            column_width = max(df_to_export[column].astype(str).map(len).max(), len(column))
            col_idx = df_to_export.columns.get_loc(column)
            worksheet.column_dimensions[chr(65 + col_idx)].width = min(column_width + 2, 50)
        if os.path.exists(AUDIT_FILE):
            audit_df = pd.read_csv(AUDIT_FILE)
            if not audit_df.empty:
                audit_df.to_excel(writer, sheet_name='Audit Log', index=False)
                audit_worksheet = writer.sheets['Audit Log']
                for column in audit_df:
                    col_width = max(audit_df[column].astype(str).map(len).max(), len(column))
                    col_idx = audit_df.columns.get_loc(column)
                    audit_worksheet.column_dimensions[chr(65 + col_idx)].width = min(col_width + 2, 50)
    return output.getvalue()

def load_from_excel(uploaded_file):
    df = pd.read_excel(uploaded_file, sheet_name='Contract Register', engine='openpyxl')
    date_cols = ["Date of Signature", "Commencement Date", "Expiry Date", "Original Contract Filed", "BEE Expiry Date"]
    for col in date_cols:
        if col in df.columns:
            df[col] = pd.to_datetime(df[col], errors='coerce')
    for col in COLUMNS:
        if col not in df.columns and col != "ID":
            if col in ["Indefinite/Renewable"]:
                df[col] = "No"
            elif col in ["Type of Contract"]:
                df[col] = "Other"
            elif col in ["Purpose of Contract", "Company Reg Number", "City"]:
                df[col] = ""
            elif col in ["BEE Expiry Date", "Original Contract Filed"]:
                df[col] = pd.NaT
            else:
                df[col] = None
    if 'ID' not in df.columns:
        df.insert(0, 'ID', range(1, len(df)+1))
    return df

def calculate_risk(row):
    today = datetime.today().date()
    base = 0
    if row['Contract Status'] in ['Expired', 'Terminated']:
        base += 2
    if row['Compliance Status'] == 'Non-Compliant':
        base += 1
    expiry_date = row['Expiry Date']
    if isinstance(expiry_date, pd.Timestamp):
        expiry_date = expiry_date.date()
    if row['Contract Status'] != 'Expired' and expiry_date and (expiry_date - today).days <= 30:
        base += 1
    if row['BEE Status'] == 'Non-Compliant':
        base += 1
    base = min(base, 3)
    risk_map = {0: "Low", 1: "Medium", 2: "High", 3: "Critical"}
    return risk_map[base]

def auto_calculate_all_risks(df):
    changes = []
    for idx, row in df.iterrows():
        new_risk = calculate_risk(row)
        old_risk = row['Risk Level']
        if old_risk != new_risk:
            df.at[idx, 'Risk Level'] = new_risk
            changes.append(f"ID {row['ID']} ({row['Counterparty']}): {old_risk} → {new_risk}")
    if changes:
        log_audit("Risk Auto-Calculated", f"Updated {len(changes)} contracts")
    return df, len(changes)

def suggest_risk(status, compliance, expiry_date, bee_status):
    dummy = pd.Series({
        'Contract Status': status,
        'Compliance Status': compliance,
        'Expiry Date': expiry_date,
        'BEE Status': bee_status
    })
    return calculate_risk(dummy)

def reset_to_template():
    if os.path.exists(CSV_FILE):
        os.remove(CSV_FILE)
    st.session_state.df = create_template_data()
    log_audit("Reset to Template", "All data wiped and template reloaded.")
    st.success("🔄 Register has been reset to the template.")
    st.rerun()

if 'df' not in st.session_state:
    st.session_state.df = load_data()

df = st.session_state.df
today = datetime.today().date()

# --- SIDEBAR ---
with st.sidebar:
    st.header("⚙️ Actions")
    if st.button("🔄 Reset to Template (Wipe Data)", use_container_width=True):
        reset_to_template()
    
    st.divider()
    if st.button("🧠 Auto-Calculate Risk Levels", use_container_width=True):
        updated_df, count = auto_calculate_all_risks(st.session_state.df)
        if count > 0:
            save_data(updated_df)
            st.session_state.df = updated_df
            st.success(f"✅ Recalculated risks for {count} contract(s).")
            st.rerun()
        else:
            st.info("No changes needed.")
    
    st.divider()
    st.header("📂 Import from Excel")
    uploaded_file = st.file_uploader("Upload an Excel file (.xlsx)", type=['xlsx'])
    if uploaded_file is not None:
        try:
            new_df = load_from_excel(uploaded_file)
            if st.checkbox("⚠️ Confirm: Replace all current data?", key="confirm_upload"):
                st.session_state.df = new_df
                save_data(new_df)
                log_audit("Excel Import", f"Imported {len(new_df)} records from Excel.")
                st.success(f"✅ Loaded {len(new_df)} contracts from Excel.")
                st.rerun()
        except Exception as e:
            st.error(f"Failed to read Excel: {str(e)}")
    
    st.divider()
    st.header("📧 Email Alerts")
    with st.expander("Configure SMTP"):
        st.info("Configure your email settings here.")
    
    st.divider()
    st.header("➕ Register New Contract")
    with st.form("add_form", clear_on_submit=True):
        col1, col2 = st.columns(2)
        with col1:
            contract_num = st.text_input("Contract Number")
            counterparty = st.text_input("Counterparty Name")
            type_contract = st.selectbox("Type of Contract", CONTRACT_TYPES)
            division = st.text_input("Division")
            sub_div = st.text_input("Sub Division")
            purpose = st.text_area("Purpose of Contract")
            owner = st.text_input("Contract Owner")
            drafter = st.text_input("Contract Drafter")
            original_filed = st.date_input("Original Contract Filed", value=datetime.today())
            signatory = st.text_input("Approved / Signed By")
            sig_date = st.date_input("Signature Date")
            commencement = st.date_input("Start / Commencement Date")
            expiry = st.date_input("Expiry / Termination Date")
            indefinite = st.selectbox("Indefinite / Renewable", YES_NO)
            value = st.number_input("Contract Value (ZAR)", min_value=0.0, step=1000.0, format="%.2f")
        with col2:
            cp_contact = st.text_input("Contact Name (Counterparty)")
            reg_num = st.text_input("Company Registration Number")
            cp_phone = st.text_input("Contact Number (Counterparty)")
            cp_email = st.text_input("Email Address")
            address = st.text_area("Physical Address")
            city = st.text_input("City")
            province = st.text_input("Province")
            country = st.text_input("Country")
            postal = st.text_input("Postal Code")
            status = st.selectbox("Contract Status", CONTRACT_STATUSES)
            compliance = st.selectbox("Level of Compliance", COMPLIANCE_STATUSES)
            bee_status = st.selectbox("BEE Status", BEE_STATUSES)
            bee_expiry = st.date_input("BEE Expiry Date")
            suggested_risk = suggest_risk(status, compliance, expiry, bee_status)
            risk_index = RISK_LEVELS.index(suggested_risk)
            risk = st.selectbox("Level of Risks (Auto-Suggested)", RISK_LEVELS, index=risk_index)
            comments = st.text_area("Comment on Status of Contract")
        submitted = st.form_submit_button("✅ Add to Register")
        if submitted:
            if not counterparty or not owner:
                st.error("Counterparty and Contract Owner are required.")
            else:
                new_id = df['ID'].max() + 1 if not df.empty else 1
                new_row = {
                    "ID": new_id,
                    "Contract Number": contract_num,
                    "Counterparty": counterparty,
                    "Type of Contract": type_contract,
                    "Division": division,
                    "Sub Division": sub_div,
                    "Purpose of Contract": purpose,
                    "Contract Owner": owner,
                    "Contract Drafter": drafter,
                    "Original Contract Filed": pd.to_datetime(original_filed),
                    "Name of Signatory": signatory,
                    "Date of Signature": pd.to_datetime(sig_date),
                    "Commencement Date": pd.to_datetime(commencement),
                    "Expiry Date": pd.to_datetime(expiry),
                    "Indefinite/Renewable": indefinite,
                    "Value": value,
                    "Counterparty Contact Person": cp_contact,
                    "Company Reg Number": reg_num,
                    "Telephone Number": cp_phone,
                    "Email Address": cp_email,
                    "Physical Address": address,
                    "City": city,
                    "Province": province,
                    "Country": country,
                    "Postal Code": postal,
                    "Contract Status": status,
                    "Compliance Status": compliance,
                    "Risk Level": risk,
                    "BEE Status": bee_status,
                    "BEE Expiry Date": pd.to_datetime(bee_expiry),
                    "Comments": comments
                }
                st.session_state.df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
                save_data(st.session_state.df)
                log_audit("Added", f"Added contract ID {new_id} for {counterparty}")
                st.success(f"Contract with {counterparty} added! (ID: {new_id})")
                st.rerun()
    st.caption("💾 Data auto-saved to 'contract_register.csv'")

# --- MAIN DASHBOARD ---
total = len(df)
active = len(df[df['Contract Status'] == 'Active'])
expired = len(df[df['Contract Status'] == 'Expired'])
pending_compliance = len(df[df['Compliance Status'] == 'Pending Review'])
high_risk = len(df[df['Risk Level'] == 'High'])
critical_risk = len(df[df['Risk Level'] == 'Critical'])
total_value = df['Value'].sum() if not df.empty else 0

c1, c2, c3, c4, c5, c6, c7 = st.columns(7)
c1.metric("📄 Total", total)
c2.metric("✅ Active", active)
c3.metric("⛔ Expired", expired, delta=-expired if expired>0 else 0)
c4.metric("💰 Total Value", f"R{total_value:,.2f}")
c5.metric("⚖️ Pending Compliance", pending_compliance)
c6.metric("🔴 High Risk", high_risk, delta="⚠️" if high_risk > 0 else None)
c7.metric("🔥 Critical", critical_risk, delta="🚨" if critical_risk > 0 else None)
st.divider()

try:
    expiry_soon = df[
        (pd.to_datetime(df['Expiry Date']).dt.date >= today) &
        (pd.to_datetime(df['Expiry Date']).dt.date <= today + timedelta(days=30)) &
        (df['Contract Status'] != 'Expired')
    ]
    if not expiry_soon.empty:
        st.warning(f"⚠️ {len(expiry_soon)} contract(s) expiring in the next 30 days!")
        st.dataframe(expiry_soon[['ID', 'Contract Number', 'Counterparty', 'Expiry Date', 'Risk Level']], use_container_width=True)
    else:
        st.success("✅ No contracts expiring in the next 30 days.")
except:
    pass
st.divider()

st.subheader("🔎 Filter Register")
f1, f2, f3, f4, f5, f6 = st.columns(6)
with f1:
    status_filter = st.multiselect("Contract Status", CONTRACT_STATUSES, default=CONTRACT_STATUSES)
with f2:
    compliance_filter = st.multiselect("Compliance", COMPLIANCE_STATUSES, default=COMPLIANCE_STATUSES)
with f3:
    risk_filter = st.multiselect("Risk Level", RISK_LEVELS, default=RISK_LEVELS)
with f4:
    bee_filter = st.multiselect("BEE Status", BEE_STATUSES, default=BEE_STATUSES)
with f5:
    type_filter = st.multiselect("Type of Contract", CONTRACT_TYPES, default=CONTRACT_TYPES)
with f6:
    search = st.text_input("🔍 Search (Counterparty/Division/Owner)")

filtered_df = df[
    (df['Contract Status'].isin(status_filter)) &
    (df['Compliance Status'].isin(compliance_filter)) &
    (df['Risk Level'].isin(risk_filter)) &
    (df['BEE Status'].isin(bee_filter)) &
    (df['Type of Contract'].isin(type_filter))
]
if search:
    filtered_df = filtered_df[
        filtered_df['Counterparty'].str.contains(search, case=False) |
        filtered_df['Division'].str.contains(search, case=False) |
        filtered_df['Contract Owner'].str.contains(search, case=False)
    ]
st.divider()

st.subheader("📈 Visual Analytics")
filtered_df_chart = filtered_df.copy()
if not filtered_df_chart.empty:
    col_chart1, col_chart2, col_chart3 = st.columns(3)
    with col_chart1:
        st.caption("💰 Value by Division")
        value_by_division = filtered_df_chart.groupby('Division')['Value'].sum().reset_index()
        fig_bar = px.bar(value_by_division, x='Division', y='Value', text_auto='.2s', color='Division')
        fig_bar.update_layout(showlegend=False, height=300)
        st.plotly_chart(fig_bar, use_container_width=True)
    with col_chart2:
        st.caption("📦 Value by Type of Contract")
        value_by_type = filtered_df_chart.groupby('Type of Contract')['Value'].sum().reset_index()
        fig_type = px.pie(value_by_type, values='Value', names='Type of Contract', hole=0.3)
        fig_type.update_layout(height=300)
        st.plotly_chart(fig_type, use_container_width=True)
    with col_chart3:
        st.caption("⚠️ Risk Level Breakdown")
        risk_counts = filtered_df_chart['Risk Level'].value_counts().reset_index()
        risk_counts.columns = ['Risk Level', 'Count']
        color_map = {"Low": "green", "Medium": "orange", "High": "red", "Critical": "darkred"}
        fig_risk = px.pie(risk_counts, values='Count', names='Risk Level', 
                          color='Risk Level', color_discrete_map=color_map, hole=0.3)
        fig_risk.update_layout(height=300)
        st.plotly_chart(fig_risk, use_container_width=True)
    st.caption("🏷️ BEE Status Distribution")
    bee_counts = filtered_df_chart['BEE Status'].value_counts().reset_index()
    bee_counts.columns = ['BEE Status', 'Count']
    fig_bee = px.pie(bee_counts, values='Count', names='BEE Status', hole=0.3, color_discrete_sequence=px.colors.qualitative.Set3)
    st.plotly_chart(fig_bee, use_container_width=True)
else:
    st.info("No data to display charts.")
st.divider()

st.subheader("📋 Read-Only View (Color-Coded by Status)")
display_df = filtered_df.copy()
if not display_df.empty:
    display_df['Days Remaining'] = (pd.to_datetime(display_df['Expiry Date']).dt.date - today).dt.days
    date_cols = ["Date of Signature", "Commencement Date", "Expiry Date", "Original Contract Filed", "BEE Expiry Date"]
    for col in date_cols:
        if col in display_df.columns:
            display_df[col] = pd.to_datetime(display_df[col]).dt.strftime('%Y-%m-%d')
    display_df['Value'] = display_df['Value'].map(lambda x: f"R{x:,.2f}")
    def highlight_status(row):
        status = row['Contract Status']
        color_map = {'Active': '#d4edda', 'Expired': '#f8d7da', 'Draft': '#fff3cd', 'Terminated': '#e2e3e5', 'Under Negotiation': '#cce5ff'}
        color = color_map.get(status, 'white')
        return ['background-color: {}'.format(color)] * len(row)
    styled_df = display_df.style.apply(highlight_status, axis=1).format({'Days Remaining': '{:.0f}'})
    st.dataframe(styled_df, use_container_width=True, height=500)
else:
    st.info("No contracts match the filters.")
st.divider()

st.subheader("✏️ Edit Register (Add/Delete/Modify rows here)")
editor_df = filtered_df.copy()
if not editor_df.empty:
    editor_df['Days Remaining'] = (pd.to_datetime(editor_df['Expiry Date']).dt.date - today).dt.days
    date_cols = ["Date of Signature", "Commencement Date", "Expiry Date", "Original Contract Filed", "BEE Expiry Date"]
    for col in date_cols:
        if col in editor_df.columns:
            editor_df[col] = pd.to_datetime(editor_df[col]).dt.strftime('%Y-%m-%d')
    edited_df = st.data_editor(
        editor_df,
        use_container_width=True,
        hide_index=True,
        disabled=['ID', 'Days Remaining'],
        num_rows="dynamic",
        column_config={
            "Contract Status": st.column_config.SelectboxColumn("Contract Status", options=CONTRACT_STATUSES),
            "Compliance Status": st.column_config.SelectboxColumn("Compliance Status", options=COMPLIANCE_STATUSES),
            "Risk Level": st.column_config.SelectboxColumn("Risk Level", options=RISK_LEVELS),
            "BEE Status": st.column_config.SelectboxColumn("BEE Status", options=BEE_STATUSES),
            "Type of Contract": st.column_config.SelectboxColumn("Type of Contract", options=CONTRACT_TYPES),
            "Indefinite/Renewable": st.column_config.SelectboxColumn("Indefinite/Renewable", options=YES_NO),
            "Value": st.column_config.NumberColumn("Value (ZAR)", format="R%.2f"),
            "Days Remaining": st.column_config.NumberColumn("Days Remaining", format="%d"),
        }
    )
    if not edited_df.equals(editor_df):
        displayed_ids = filtered_df['ID'].tolist()
        df_rest = df[~df['ID'].isin(displayed_ids)]
        for col in date_cols:
            if col in edited_df.columns:
                edited_df[col] = pd.to_datetime(edited_df[col])
        edited_df = edited_df.drop(columns=['Days Remaining'])
        new_df = pd.concat([df_rest, edited_df], ignore_index=True)
        if len(new_df) < len(df):
            log_audit("Deleted", f"Deleted rows. New count: {len(new_df)}")
        st.session_state.df = new_df
        save_data(st.session_state.df)
        log_audit("Updated", f"Edited records via data editor.")
        st.rerun()
else:
    st.info("No contracts match the current filters.")

st.subheader("📜 Audit Log")
if os.path.exists(AUDIT_FILE):
    audit_df = pd.read_csv(AUDIT_FILE)
    if not audit_df.empty:
        st.dataframe(audit_df.tail(20), use_container_width=True)
    else:
        st.info("No audit logs yet.")
else:
    st.info("No audit logs yet.")

# --- EXPORT SECTION ---
st.divider()
col_exp1, col_exp2, col_exp3 = st.columns(3)
with col_exp1:
    excel_data = generate_excel(df)
    st.download_button(
        label="📥 Download as Excel (.xlsx)",
        data=excel_data,
        file_name="contract_register_export.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
with col_exp2:
    st.download_button(
        label="📥 Download as CSV",
        data=df.to_csv(index=False),
        file_name="contract_register_export.csv",
        mime="text/csv"
    )
with col_exp3:
    st.write(f"**Last auto-saved:** {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")

st.caption("🔄 All changes auto-save. Use the **Edit Register** table to modify/delete rows.")