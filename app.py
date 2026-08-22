import json
import os
import sys
import streamlit as st
import pandas as pd
import datetime
import io

# File path fix for executable/local
if getattr(sys, 'frozen', False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

DATA_FILE = os.path.join(BASE_DIR, "a_enterprises_data.json")

# Data load function
def load_data():
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except:
            pass
    return {}

# Data save function
def save_data_to_file():
    data = {
        "customers": st.session_state.get("customers", []),
        "suppliers": st.session_state.get("suppliers", []),
        "transporters": st.session_state.get("transporters", []),
        "item_list": st.session_state.get("item_list", []),
        "aggregates": st.session_state.get("aggregates", []),
        "purchases": st.session_state.get("purchases", []),
        "sales": st.session_state.get("sales", []),
        "expenses": st.session_state.get("expenses", [])
    }
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=4)

saved_data = load_data()

# Page configuration & Professional Theme
st.set_page_config(page_title="A.A. Enterprises ERP", page_icon="🏗️", layout="wide")

# Custom Professional UI Styling (CSS) with Box Card Styling
st.markdown("""
    <style>
    .main { background-color: #f8f9fa; }
    .sidebar .sidebar-content { background-color: #1e293b; color: white; }
    h1, h2, h3 { color: #0f172a; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; }
    .stMetric { background-color: #ffffff; padding: 15px; border-radius: 8px; box-shadow: 0 2px 4px rgba(0,0,0,0.05); border-left: 4px solid #3b82f6; }
    .stButton>button { border-radius: 6px; font-weight: 600; }
    
    /* Custom Record Card Box */
    .record-card {
        background-color: #ffffff;
        border: 1px solid #cbd5e1;
        border-radius: 8px;
        padding: 15px 20px;
        margin-bottom: 12px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.05);
    }
    </style>
""", unsafe_allow_html=True)

# Initialize Session State safely
if 'customers' not in st.session_state or not isinstance(st.session_state.customers, list):
    st.session_state.customers = saved_data.get("customers", ["Aashish Traders", "Sai Roadlines", "Shree Ram Infra"])
if 'suppliers' not in st.session_state or not isinstance(st.session_state.suppliers, list):
    st.session_state.suppliers = saved_data.get("suppliers", ["UltraTech Cement", "Local Quarry Supplier", "Tata Steels"])
if 'transporters' not in st.session_state or not isinstance(st.session_state.transporters, list):
    st.session_state.transporters = saved_data.get("transporters", ["Sai Roadlines", "National Transport", "Express Cargo"])
if 'item_list' not in st.session_state or not isinstance(st.session_state.item_list, list):
    st.session_state.item_list = saved_data.get("item_list", ["Gravel / Aggregate", "Sand", "Cement", "Bitumen", "Dust"])
if 'aggregates' not in st.session_state:
    st.session_state.aggregates = saved_data.get("aggregates", [])
if 'purchases' not in st.session_state:
    st.session_state.purchases = saved_data.get("purchases", [])
if 'sales' not in st.session_state:
    st.session_state.sales = saved_data.get("sales", [])
if 'expenses' not in st.session_state:
    st.session_state.expenses = saved_data.get("expenses", [])

# Excel Converter Function
def convert_to_excel(df):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Sheet1')
    processed_data = output.getvalue()
    return processed_data

# Professional Sidebar Navigation
st.sidebar.markdown("## 🏗️ A.A. ENTERPRISES")
st.sidebar.markdown("<p style='color: #64748b; font-size: 13px;'>Weighbridge & ERP Management</p>", unsafe_allow_html=True)
st.sidebar.markdown("---")

menu = st.sidebar.radio(
    "Navigation Menu",
    [
        "🏠 Dashboard",
        "1. Aggregate Entry (Kanta)",
        "2. Purchase Invoice", 
        "3. Sales Invoice", 
        "4. Customers", 
        "5. Suppliers", 
        "6. Items", 
        "7. Purchase Register", 
        "8. Sales Register", 
        "9. Inventory", 
        "10. Reports",
        "11. Print Kanta Slip",
        "12. Print Sales Bill",
        "13. Print Purchase Bill",
        "14. Cash & Expense Book",
        "15. Transporter Tracking"
    ]
)

st.sidebar.markdown("---")
st.sidebar.markdown("<p style='font-size: 11px; color: #94a3b8; text-align: center;'>Professional Edition v2.3</p>", unsafe_allow_html=True)

# ==================== 0. DASHBOARD ====================
if menu == "🏠 Dashboard":
    st.title("📊 Executive Dashboard")
    st.markdown("Welcome to **A.A. Enterprises** management system. Here is a quick overview of your business operations.")
    st.markdown("---")
    
    total_p_val = sum([p.get('Total Amount', 0) for p in st.session_state.purchases])
    total_s_val = sum([s.get('Total Amount', 0) for s in st.session_state.sales])
    total_exp = sum([e.get('Amount', 0) for e in st.session_state.expenses])
    total_kanta = len(st.session_state.aggregates)
    net_margin = total_s_val - total_p_val - total_exp
    
    col1, col2, col3, col4 = st.columns(4)
    with col1:
        st.metric("Total Kanta Entries", f"{total_kanta}")
    with col2:
        st.metric("Total Purchases", f"₹ {total_p_val:,.2f}")
    with col3:
        st.metric("Total Sales", f"₹ {total_s_val:,.2f}")
    with col4:
        st.metric("Net Margin (After Exp.)", f"₹ {net_margin:,.2f}")
        
    st.markdown("---")
    c1, c2 = st.columns(2)
    with c1:
        st.subheader("📌 Quick Actions")
        st.info("Use the sidebar menu to manage Kanta entries, Invoices, Expenses, and Print slips.")
    with c2:
        st.subheader("💡 System Status")
        st.success("Database connected successfully. All records are safe.")

# ==================== 1. AGGREGATE ENTRY ====================
elif menu == "1. Aggregate Entry (Kanta)":
    st.header("⚖️ Aggregate Weighbridge Entry Form")
    st.markdown("Record weighbridge scale readings with complete transaction details.")
    
    with st.form("kanta_form", clear_on_submit=True):
        col1, col2 = st.columns(2)
        with col1:
            agg_date = st.date_input("Date", datetime.date.today())
            chalan_no = st.text_input("Chalan No")
            royalty_no = st.text_input("Royalty No")
            supplier = st.selectbox("Supplier Name", st.session_state.suppliers)
            transporter = st.selectbox("Transporter Name", st.session_state.transporters)
            vehicle_no = st.text_input("Vehicle No")
            
        with col2:
            material = st.selectbox("Material / Item", st.session_state.item_list)
            gross_wt = st.number_input("Gross Weight (Ton/Kg)", min_value=0.0, format="%.2f", step=0.01)
            tare_wt = st.number_input("Tare Weight (Ton/Kg)", min_value=0.0, format="%.2f", step=0.01)
            royalty_wt = st.number_input("Royalty Weight", min_value=0.0, format="%.2f", step=0.01)
            unloading = st.selectbox("Unloading Site / Party", st.session_state.customers)
            
        submit_kanta = st.form_submit_button("💾 Save Aggregate Entry", type="primary")
        
        if submit_kanta:
            if not chalan_no or not vehicle_no:
                st.error("⚠️ Kripya Chalan No aur Vehicle No zaroor bharein!")
            else:
                net_wt = gross_wt - tare_wt
                agg_record = {
                    "SR NO": len(st.session_state.aggregates) + 1,
                    "DATE": str(agg_date),
                    "CHALAN NO": chalan_no,
                    "ROYALTY NO": royalty_no,
                    "SUPPLIER": supplier,
                    "TRANSPORTER": transporter,
                    "VEHICLE NO": vehicle_no,
                    "MATERIAL": material,
                    "GROSS WT": gross_wt,
                    "TARE WT": tare_wt,
                    "NET WT": net_wt,
                    "ROYALTY WT": royalty_wt,
                    "UNLOADING": unloading
                }
                st.session_state.aggregates.append(agg_record)
                save_data_to_file()
                st.success("🎉 Aggregate Entry Saved Successfully!")
            
    st.markdown("---")
    st.subheader("📋 Aggregate Entries Log & Data Management")
    
    if len(st.session_state.aggregates) > 0:
        df_agg = pd.DataFrame(st.session_state.aggregates)
        st.dataframe(df_agg, width='stretch')
        
        c1, c2 = st.columns(2)
        with c1:
            st.download_button("📊 Download Aggregate Report as Excel", data=convert_to_excel(df_agg), file_name="Aggregate_Report.xlsx")
        with c2:
            if st.button("🖨️ Print Page"):
                st.markdown("<script>window.print();</script>", unsafe_allow_html=True)
    else:
        st.info("Abhi tak koi aggregate entry nahi ki gayi hai.")

# ==================== 2. PURCHASE INVOICE ====================
elif menu == "2. Purchase Invoice":
    st.header("📥 Purchase Invoice Entry")
    with st.form("purchase_form", clear_on_submit=True):
        col1, col2 = st.columns(2)
        with col1:
            p_date = st.date_input("Purchase Date", datetime.date.today())
            invoice_no = st.text_input("Invoice / Bill No")
            supplier = st.selectbox("Select Supplier", st.session_state.suppliers)
        with col2:
            item = st.selectbox("Select Item", st.session_state.item_list)
            qty = st.number_input("Quantity (Ton/Units)", min_value=0.0, step=0.1)
            rate = st.number_input("Rate per Unit (₹)", min_value=0.0, step=1.0)
            
        if st.form_submit_button("💾 Save Purchase Invoice", type="primary"):
            if not invoice_no:
                st.error("Kripya Invoice No daalein!")
            else:
                total_amount = qty * rate
                st.session_state.purchases.append({
                    "Date": str(p_date), "Invoice No": invoice_no, "Supplier": supplier,
                    "Item": item, "Qty": qty, "Rate": rate, "Total Amount": total_amount
                })
                save_data_to_file()
                st.success("🎉 Purchase Invoice Saved Successfully!")

# ==================== 3. SALES INVOICE ====================
elif menu == "3. Sales Invoice":
    st.header("📤 Sales Invoice Entry")
    with st.form("sales_form", clear_on_submit=True):
        col1, col2 = st.columns(2)
        with col1:
            s_date = st.date_input("Sales Date", datetime.date.today())
            bill_no = st.text_input("Sales Bill No / Chalan No")
            customer = st.selectbox("Select Customer", st.session_state.customers)
        with col2:
            item = st.selectbox("Select Item", st.session_state.item_list)
            qty = st.number_input("Quantity Sold", min_value=0.0, step=0.1)
            rate = st.number_input("Selling Rate per Unit (₹)", min_value=0.0, step=1.0)
            
        if st.form_submit_button("💾 Save Sales Invoice", type="primary"):
            if not bill_no:
                st.error("Kripya Bill No daalein!")
            else:
                total_amount = qty * rate
                st.session_state.sales.append({
                    "Date": str(s_date), "Bill No": bill_no, "Customer": customer,
                    "Item": item, "Qty": qty, "Rate": rate, "Total Amount": total_amount
                })
                save_data_to_file()
                st.success("🎉 Sales Invoice Saved Successfully!")

# ==================== 4. CUSTOMERS ====================
elif menu == "4. Customers":
    st.header("👥 Customer Management")
    new_cust = st.text_input("Add New Customer Name")
    if st.button("Add Customer", type="primary"):
        if new_cust and new_cust not in st.session_state.customers:
            st.session_state.customers.append(new_cust)
            save_data_to_file()
            st.success(f"Customer '{new_cust}' added!")
            st.rerun()

    st.subheader("Existing Customers List")
    df_c = pd.DataFrame({"Customer Name": st.session_state.customers})
    st.dataframe(df_c, width='stretch')
    
    c1, c2 = st.columns(2)
    with c1:
        st.download_button("📊 Download Customers as Excel", data=convert_to_excel(df_c), file_name="Customers.xlsx")
    with c2:
        if st.button("🖨️ Print Customers"):
            st.markdown("<script>window.print();</script>", unsafe_allow_html=True)

# ==================== 5. SUPPLIERS ====================
elif menu == "5. Suppliers":
    st.header("🏭 Supplier Management")
    new_supp = st.text_input("Add New Supplier Name")
    if st.button("Add Supplier", type="primary"):
        if new_supp and new_supp not in st.session_state.suppliers:
            st.session_state.suppliers.append(new_supp)
            save_data_to_file()
            st.success(f"Supplier '{new_supp}' added!")
            st.rerun()

    st.subheader("Existing Suppliers List")
    df_s = pd.DataFrame({"Supplier Name": st.session_state.suppliers})
    st.dataframe(df_s, width='stretch')
    
    c1, c2 = st.columns(2)
    with c1:
        st.download_button("📊 Download Suppliers as Excel", data=convert_to_excel(df_s), file_name="Suppliers.xlsx")
    with c2:
        if st.button("🖨️ Print Suppliers"):
            st.markdown("<script>window.print();</script>", unsafe_allow_html=True)

# ==================== 6. ITEMS ====================
elif menu == "6. Items":
    st.header("📦 Item / Material Master")
    new_item = st.text_input("Add New Item / Material Name")
    if st.button("Add Item", type="primary"):
        if new_item and new_item not in st.session_state.item_list:
            st.session_state.item_list.append(new_item)
            save_data_to_file()
            st.success(f"Item '{new_item}' added!")
            st.rerun()

    st.subheader("Existing Items List")
    df_i = pd.DataFrame({"Item Name": st.session_state.item_list})
    st.dataframe(df_i, width='stretch')
    
    c1, c2 = st.columns(2)
    with c1:
        st.download_button("📊 Download Items as Excel", data=convert_to_excel(df_i), file_name="Items.xlsx")
    with c2:
        if st.button("🖨️ Print Items"):
            st.markdown("<script>window.print();</script>", unsafe_allow_html=True)

# ==================== 7. PURCHASE REGISTER ====================
elif menu == "7. Purchase Register":
    st.header("📋 Purchase Register & Deletion")
    if len(st.session_state.purchases) > 0:
        total_p_val = sum([p.get('Total Amount', 0) for p in st.session_state.purchases])
        st.metric("Total Purchase Value", f"₹ {total_p_val:,.2f}")
        st.markdown("---")
        
        for i, entry in enumerate(st.session_state.purchases):
            # Box Card HTML Layout
            st.markdown(f"""
                <div class="record-card">
                    <b>Date:</b> {entry.get('Date')} &nbsp;|&nbsp; 
                    <b>Invoice:</b> {entry.get('Invoice No')} &nbsp;|&nbsp; 
                    <b>Supplier:</b> {entry.get('Supplier')} &nbsp;|&nbsp; 
                    <b>Item:</b> {entry.get('Item')} &nbsp;|&nbsp; 
                    <b>Qty:</b> {entry.get('Qty')} &nbsp;|&nbsp; 
                    <b style="color: #047857;">Amt: ₹ {entry.get('Total Amount'):,.2f}</b>
                </div>
            """, unsafe_allow_html=True)
            
            # Delete button right below/aligned
            if st.button("🗑️ Delete Entry", key=f"del_p_{i}"):
                del st.session_state.purchases[i]
                save_data_to_file()
                st.success("Purchase entry deleted successfully!")
                st.rerun()
            st.markdown("<br>", unsafe_allow_html=True)
            
        df_p = pd.DataFrame(st.session_state.purchases)
        c1, c2 = st.columns(2)
        with c1:
            st.download_button("📊 Download Purchase Register as Excel", data=convert_to_excel(df_p), file_name="Purchase_Register.xlsx")
        with c2:
            if st.button("🖨️ Print Purchase Register"):
                st.markdown("<script>window.print();</script>", unsafe_allow_html=True)
    else:
        st.warning("Abhi tak koi purchase entry nahi ki gayi hai.")

# ==================== 8. SALES REGISTER ====================
elif menu == "8. Sales Register":
    st.header("📋 Sales Register & Deletion")
    if len(st.session_state.sales) > 0:
        total_s_val = sum([s.get('Total Amount', 0) for s in st.session_state.sales])
        st.metric("Total Sales Value", f"₹ {total_s_val:,.2f}")
        st.markdown("---")
        
        for i, entry in enumerate(st.session_state.sales):
            # Box Card HTML Layout
            st.markdown(f"""
                <div class="record-card">
                    <b>Date:</b> {entry.get('Date')} &nbsp;|&nbsp; 
                    <b>Bill:</b> {entry.get('Bill No')} &nbsp;|&nbsp; 
                    <b>Customer:</b> {entry.get('Customer')} &nbsp;|&nbsp; 
                    <b>Item:</b> {entry.get('Item')} &nbsp;|&nbsp; 
                    <b>Qty:</b> {entry.get('Qty')} &nbsp;|&nbsp; 
                    <b style="color: #047857;">Amt: ₹ {entry.get('Total Amount'):,.2f}</b>
                </div>
            """, unsafe_allow_html=True)
            
            if st.button("🗑️ Delete Entry", key=f"del_s_{i}"):
                del st.session_state.sales[i]
                save_data_to_file()
                st.success("Sales entry deleted successfully!")
                st.rerun()
            st.markdown("<br>", unsafe_allow_html=True)
            
        df_s = pd.DataFrame(st.session_state.sales)
        c1, c2 = st.columns(2)
        with c1:
            st.download_button("📊 Download Sales Register as Excel", data=convert_to_excel(df_s), file_name="Sales_Register.xlsx")
        with c2:
            if st.button("🖨️ Print Sales Register"):
                st.markdown("<script>window.print();</script>", unsafe_allow_html=True)
    else:
        st.warning("Abhi tak koi sales entry nahi ki gayi hai.")

# ==================== 9. INVENTORY ====================
elif menu == "9. Inventory":
    st.header("📦 Live Inventory Stock Status")
    inv_data = []
    for item in st.session_state.item_list:
        total_p_qty = sum([p['Qty'] for p in st.session_state.purchases if p.get('Item') == item])
        total_s_qty = sum([s['Qty'] for s in st.session_state.sales if s.get('Item') == item])
        closing_stock = total_p_qty - total_s_qty
        inv_data.append({"Item Name": item, "Total Purchased": total_p_qty, "Total Sold": total_s_qty, "Closing Stock": closing_stock})
        
    df_inv = pd.DataFrame(inv_data)
    st.dataframe(df_inv, width='stretch')
    
    c1, c2 = st.columns(2)
    with c1:
        st.download_button("📊 Download Inventory Stock as Excel", data=convert_to_excel(df_inv), file_name="Inventory_Stock.xlsx")
    with c2:
        if st.button("🖨️ Print Inventory"):
            st.markdown("<script>window.print();</script>", unsafe_allow_html=True)

# ==================== 10. REPORTS ====================
elif menu == "10. Reports":
    st.header("📊 Detailed Business Reports")
    report_type = st.radio("Select Report Type:", ["Summary", "Party-wise Report", "Material-wise Report"])
    
    df_to_export = None
    
    if report_type == "Summary":
        total_p_val = sum([p.get('Total Amount', 0) for p in st.session_state.purchases])
        total_s_val = sum([s.get('Total Amount', 0) for s in st.session_state.sales])
        total_exp = sum([e.get('Amount', 0) for e in st.session_state.expenses])
        net_profit_loss = total_s_val - total_p_val - total_exp
        
        summary_data = {
            "Metric": ["Total Purchases", "Total Sales", "Total Expenses", "Net Trading Margin"],
            "Amount (₹)": [total_p_val, total_s_val, total_exp, net_profit_loss]
        }
        df_to_export = pd.DataFrame(summary_data)
        
        col1, col2, col3, col4 = st.columns(4)
        col1.metric("Total Purchases", f"₹ {total_p_val:,.2f}")
        col2.metric("Total Sales", f"₹ {total_s_val:,.2f}")
        col3.metric("Total Expenses", f"₹ {total_exp:,.2f}")
        col4.metric("Net Margin", f"₹ {net_profit_loss:,.2f}")
        
    elif report_type == "Party-wise Report":
        st.subheader("Party-wise Transaction Analysis")
        all_parties = list(set(st.session_state.customers + st.session_state.suppliers))
        if all_parties:
            selected_party = st.selectbox("Select Party:", all_parties)
            data = [s for s in st.session_state.sales if s.get('Customer') == selected_party] + \
                   [p for p in st.session_state.purchases if p.get('Supplier') == selected_party]
            
            if data:
                df_to_export = pd.DataFrame(data)
                st.dataframe(df_to_export, width='stretch')
            else:
                st.info(f"{selected_party} ke liye koi data nahi mila।")
        else:
            st.info("Pehle kuch customers ya suppliers add karein.")
            
    elif report_type == "Material-wise Report":
        st.subheader("Material-wise Analysis")
        if st.session_state.item_list:
            selected_material = st.selectbox("Select Material:", st.session_state.item_list)
            data = [s for s in st.session_state.sales if s.get('Item') == selected_material] + \
                   [p for p in st.session_state.purchases if p.get('Item') == selected_material]
            
            if data:
                df_to_export = pd.DataFrame(data)
                st.dataframe(df_to_export, width='stretch')
            else:
                st.info(f"{selected_material} ke liye koi data nahi mila।")
        else:
            st.info("Pehle kuch items add karein.")

    # Excel Download & Print Buttons for Reports
    if df_to_export is not None and not df_to_export.empty:
        st.markdown("---")
        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                "📊 Download Report as Excel", 
                data=convert_to_excel(df_to_export), 
                file_name=f"{report_type.replace(' ', '_')}_Report.xlsx"
            )
        with c2:
            if st.button("🖨️ Print Report"):
                st.markdown("<script>window.print();</script>", unsafe_allow_html=True)

# ==================== 11. PRINT KANTA SLIP ====================
elif menu == "11. Print Kanta Slip":
    st.header("⚖️ Print Weighbridge / Kanta Slip")
    if len(st.session_state.aggregates) > 0:
        kanta_options = [f"Chalan: {a.get('CHALAN NO')} | Vehicle: {a.get('VEHICLE NO')} | Date: {a.get('DATE')}" for a in st.session_state.aggregates]
        selected_kanta_str = st.selectbox("Select Kanta Entry to Print", kanta_options)
        selected_idx = kanta_options.index(selected_kanta_str)
        k_data = st.session_state.aggregates[selected_idx]
        
        kanta_html = f"""
        <div style="border: 2px solid #0f172a; padding: 25px; border-radius: 8px; font-family: Arial, sans-serif; background-color: #fff; color: #000;">
            <div style="text-align: center;">
                <h2 style="margin: 0; color: #0f172a;">A.A. ENTERPRISES</h2>
                <p style="margin: 3px 0; font-size: 13px; font-weight: bold;">WEIGHBRIDGE SLIP</p>
                <hr style="border: 1px solid #0f172a;">
            </div>
            <div style="display: flex; justify-content: space-between; margin-top: 15px; font-size: 14px;">
                <div>
                    <b>Chalan No:</b> {k_data.get('CHALAN NO')}<br>
                    <b>Royalty No:</b> {k_data.get('ROYALTY NO')}<br>
                    <b>Vehicle No:</b> {k_data.get('VEHICLE NO')}
                </div>
                <div style="text-align: right;">
                    <b>Date:</b> {k_data.get('DATE')}<br>
                    <b>Supplier:</b> {k_data.get('SUPPLIER')}<br>
                    <b>Transporter:</b> {k_data.get('TRANSPORTER')}
                </div>
            </div>
            <br>
            <table style="width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 14px;">
                <tr style="background-color: #f1f5f9; border-bottom: 2px solid #0f172a;">
                    <th style="padding: 10px; text-align: left; border: 1px solid #cbd5e1;">Material Description</th>
                    <th style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;">Gross Wt</th>
                    <th style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;">Tare Wt</th>
                    <th style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;">Net Wt</th>
                </tr>
                <tr>
                    <td style="padding: 10px; border: 1px solid #cbd5e1;">{k_data.get('MATERIAL')}</td>
                    <td style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;">{k_data.get('GROSS WT')}</td>
                    <td style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;">{k_data.get('TARE WT')}</td>
                    <td style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;"><b>{k_data.get('NET WT')}</b></td>
                </tr>
            </table>
            <p style="margin-top: 15px; font-size: 14px;"><b>Unloading Party / Site:</b> {k_data.get('UNLOADING')}<br><b>Royalty Weight:</b> {k_data.get('ROYALTY WT')}</p>
            <br><br>
            <div style="display: flex; justify-content: space-between; margin-top: 40px; font-size: 14px;">
                <div><p>Driver's Signature</p></div>
                <div style="text-align: right;"><p>Authorized Signatory</p></div>
            </div>
        </div>
        """
        st.markdown(kanta_html, unsafe_allow_html=True)
        if st.button("🖨️ Print Slip"):
            st.markdown("<script>window.print();</script>", unsafe_allow_html=True)
    else:
        st.warning("Print karne ke liye pehle koi Aggregate (Kanta) entry karein.")

# ==================== 12. PRINT SALES BILL ====================
elif menu == "12. Print Sales Bill":
    st.header("🖨️ Print Sales Invoice / Bill")
    if len(st.session_state.sales) > 0:
        bill_options = [s.get("Bill No") for s in st.session_state.sales]
        selected_bill = st.selectbox("Select Sales Bill No to Print", bill_options)
        bill_data = next((s for s in st.session_state.sales if s.get("Bill No") == selected_bill), None)
        
        if bill_data:
            invoice_html = f"""
            <div style="border: 2px solid #0f172a; padding: 25px; border-radius: 8px; font-family: Arial, sans-serif; background-color: #fff; color: #000;">
                <div style="text-align: center;">
                    <h2 style="margin: 0; color: #0f172a;">A.A. ENTERPRISES</h2>
                    <p style="margin: 3px 0; font-size: 13px; font-weight: bold;">SALES TAX INVOICE</p>
                    <hr style="border: 1px solid #0f172a;">
                </div>
                <div style="display: flex; justify-content: space-between; margin-top: 15px; font-size: 14px;">
                    <div>
                        <b>Bill No:</b> {bill_data.get('Bill No')}<br>
                        <b>Customer Name:</b> {bill_data.get('Customer')}
                    </div>
                    <div style="text-align: right;">
                        <b>Date:</b> {bill_data.get('Date')}
                    </div>
                </div>
                <br>
                <table style="width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 14px;">
                    <thead>
                        <tr style="background-color: #f1f5f9; border-bottom: 2px solid #0f172a;">
                            <th style="padding: 10px; text-align: left; border: 1px solid #cbd5e1;">Item / Material</th>
                            <th style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;">Quantity</th>
                            <th style="padding: 10px; text-align: right; border: 1px solid #cbd5e1;">Rate (₹)</th>
                            <th style="padding: 10px; text-align: right; border: 1px solid #cbd5e1;">Total Amount (₹)</th>
                        </tr>
                    </thead>
                    <tbody>
                        <tr>
                            <td style="padding: 10px; border: 1px solid #cbd5e1;">{bill_data.get('Item')}</td>
                            <td style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;">{bill_data.get('Qty')}</td>
                            <td style="padding: 10px; text-align: right; border: 1px solid #cbd5e1;">{bill_data.get('Rate'):,.2f}</td>
                            <td style="padding: 10px; text-align: right; border: 1px solid #cbd5e1;"><b>{bill_data.get('Total Amount'):,.2f}</b></td>
                        </tr>
                    </tbody>
                </table>
                <br>
                <div style="text-align: right; font-size: 16px; margin-top: 15px;">
                    <b>Grand Total: ₹ {bill_data.get('Total Amount'):,.2f}</b>
                </div>
                <br><br>
                <div style="display: flex; justify-content: space-between; margin-top: 40px; font-size: 14px;">
                    <div><p>Customer's Signature</p></div>
                    <div style="text-align: right;"><p>For A.A. Enterprises</p></div>
                </div>
            </div>
            """
            st.markdown(invoice_html, unsafe_allow_html=True)
            if st.button("🖨️ Print Sales Bill"):
                st.markdown("<script>window.print();</script>", unsafe_allow_html=True)
    else:
        st.warning("Print karne ke liye pehle koi Sales Invoice banayein.")

# ==================== 13. PRINT PURCHASE BILL ====================
elif menu == "13. Print Purchase Bill":
    st.header("🖨️ Print Purchase Invoice / Bill")
    if len(st.session_state.purchases) > 0:
        p_options = [p.get("Invoice No") for p in st.session_state.purchases]
        selected_p_bill = st.selectbox("Select Purchase Invoice No to Print", p_options)
        p_data = next((p for p in st.session_state.purchases if p.get("Invoice No") == selected_p_bill), None)
        
        if p_data:
            p_html = f"""
            <div style="border: 2px solid #0f172a; padding: 25px; border-radius: 8px; font-family: Arial, sans-serif; background-color: #fff; color: #000;">
                <div style="text-align: center;">
                    <h2 style="margin: 0; color: #0f172a;">A.A. ENTERPRISES</h2>
                    <p style="margin: 3px 0; font-size: 13px; font-weight: bold;">PURCHASE INVOICE / BILL</p>
                    <hr style="border: 1px solid #0f172a;">
                </div>
                <div style="display: flex; justify-content: space-between; margin-top: 15px; font-size: 14px;">
                    <div>
                        <b>Invoice No:</b> {p_data.get('Invoice No')}<br>
                        <b>Supplier Name:</b> {p_data.get('Supplier')}
                    </div>
                    <div style="text-align: right;">
                        <b>Date:</b> {p_data.get('Date')}
                    </div>
                </div>
                <br>
                <table style="width: 100%; border-collapse: collapse; margin-top: 10px; font-size: 14px;">
                    <thead>
                        <tr style="background-color: #f1f5f9; border-bottom: 2px solid #0f172a;">
                            <th style="padding: 10px; text-align: left; border: 1px solid #cbd5e1;">Item / Material</th>
                            <th style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;">Quantity</th>
                            <th style="padding: 10px; text-align: right; border: 1px solid #cbd5e1;">Rate (₹)</th>
                            <th style="padding: 10px; text-align: right; border: 1px solid #cbd5e1;">Total Amount (₹)</th>
                        </tr>
                    </thead>
                    <tbody>
                        <tr>
                            <td style="padding: 10px; border: 1px solid #cbd5e1;">{p_data.get('Item')}</td>
                            <td style="padding: 10px; text-align: center; border: 1px solid #cbd5e1;">{p_data.get('Qty')}</td>
                            <td style="padding: 10px; text-align: right; border: 1px solid #cbd5e1;">{p_data.get('Rate'):,.2f}</td>
                            <td style="padding: 10px; text-align: right; border: 1px solid #cbd5e1;"><b>{p_data.get('Total Amount'):,.2f}</b></td>
                        </tr>
                    </tbody>
                </table>
                <br>
                <div style="text-align: right; font-size: 16px; margin-top: 15px;">
                    <b>Grand Total: ₹ {p_data.get('Total Amount'):,.2f}</b>
                </div>
                <br><br>
                <div style="display: flex; justify-content: space-between; margin-top: 40px; font-size: 14px;">
                    <div><p>Supplier's Signature</p></div>
                    <div style="text-align: right;"><p>For A.A. Enterprises</p></div>
                </div>
            </div>
            """
            st.markdown(p_html, unsafe_allow_html=True)
            if st.button("🖨️ Print Purchase Bill"):
                st.markdown("<script>window.print();</script>", unsafe_allow_html=True)
    else:
        st.warning("Print karne ke liye pehle koi Purchase Invoice banayein.")

# ==================== 14. CASH & EXPENSE BOOK ====================
elif menu == "14. Cash & Expense Book":
    st.header("💸 Daily Cash & Expense Management")
    
    with st.form("expense_form", clear_on_submit=True):
        col1, col2 = st.columns(2)
        with col1:
            exp_date = st.date_input("Date", datetime.date.today())
            exp_title = st.text_input("Expense Description / Title (e.g., Diesel, Maintenance, Tea)")
        with col2:
            exp_amount = st.number_input("Amount (₹)", min_value=0.0, step=10.0)
            exp_category = st.selectbox("Category", ["Office Expense", "Vehicle Maintenance", "Diesel / Fuel", "Labor / Wages", "Other"])
            
        if st.form_submit_button("💾 Save Expense", type="primary"):
            if not exp_title:
                st.error("Kripya expense ka naam/description daalein!")
            else:
                st.session_state.expenses.append({
                    "Date": str(exp_date), "Description": exp_title, "Category": exp_category, "Amount": exp_amount
                })
                save_data_to_file()
                st.success("🎉 Expense Saved Successfully!")
                
    st.markdown("---")
    st.subheader("📋 Expense Log & Register")
    
    if len(st.session_state.expenses) > 0:
        total_exp_val = sum([e.get('Amount', 0) for e in st.session_state.expenses])
        st.metric("Total Expenses", f"₹ {total_exp_val:,.2f}")
        st.markdown("---")
        
        for i, entry in enumerate(st.session_state.expenses):
            # Box Card HTML Layout
            st.markdown(f"""
                <div class="record-card">
                    <b>Date:</b> {entry.get('Date')} &nbsp;|&nbsp; 
                    <b>Category:</b> {entry.get('Category')} &nbsp;|&nbsp; 
                    <b>Desc:</b> {entry.get('Description')} &nbsp;|&nbsp; 
                    <b style="color: #047857;">Amt: ₹ {entry.get('Amount'):,.2f}</b>
                </div>
            """, unsafe_allow_html=True)
            
            if st.button("🗑️ Delete Entry", key=f"del_exp_{i}"):
                del st.session_state.expenses[i]
                save_data_to_file()
                st.success("Expense deleted successfully!")
                st.rerun()
            st.markdown("<br>", unsafe_allow_html=True)
            
        df_exp = pd.DataFrame(st.session_state.expenses)
        c1, c2 = st.columns(2)
        with c1:
            st.download_button("📊 Download Expenses as Excel", data=convert_to_excel(df_exp), file_name="Expenses_Register.xlsx")
        with c2:
            if st.button("🖨️ Print Expenses"):
                st.markdown("<script>window.print();</script>", unsafe_allow_html=True)
    else:
        st.info("Abhi tak koi expense entry nahi ki gayi hai.")

# ==================== 15. TRANSPORTER TRACKING ====================
elif menu == "15. Transporter Tracking":
    st.header("🚛 Transporter Tracking & Summary")
    if len(st.session_state.aggregates) > 0:
        df_agg = pd.DataFrame(st.session_state.aggregates)
        selected_transporter = st.selectbox("Select Transporter:", st.session_state.transporters)
        
        trans_data = df_agg[df_agg['TRANSPORTER'] == selected_transporter]
        
        if not trans_data.empty:
            st.write(f"### Trips handled by {selected_transporter}")
            st.metric("Total Trips", len(trans_data))
            st.dataframe(trans_data, width='stretch')
            
            c1, c2 = st.columns(2)
            with c1:
                st.download_button(f"📊 Download {selected_transporter} Report", data=convert_to_excel(trans_data), file_name=f"{selected_transporter}_report.xlsx")
            with c2:
                if st.button("🖨️ Print Transporter Report"):
                    st.markdown("<script>window.print();</script>", unsafe_allow_html=True)
        else:
            st.info(f"'{selected_transporter}' ke liye abhi koi kanta trip entry nahi hai.")
    else:
        st.warning("Pehle kuch Aggregate (Kanta) entries karein taaki transporter tracking dekh sakein.")