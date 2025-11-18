import streamlit as st
from utils import create_new_excel, add_item_to_excel, update_summary
from datetime import date
import calendar
import pandas as pd

st.set_page_config(page_title="Home Manager", layout="centered")
st.title("🏠 Home Management App")

menu = ["New User", "Existing User"]
choice = st.sidebar.radio("Choose User Type", menu)

if choice == "New User":
    st.subheader("🆕 Create Your Home Management File")
    username = st.text_input("Enter your name or ID")

    if st.button("Create File") and username:
        file = create_new_excel(username)
        st.success(f"File created: {file}")
        

    st.markdown("---")
    st.subheader("➕ Add Item")
    item = st.text_input("Item Name")
    expiry = st.date_input("Expiry Date", value=date.today())
    warranty = st.date_input("Warranty End Date", value=date.today())
    
    month_names = list(calendar.month_name)[1:]  # ['January', 'February', ..., 'December']
    start_month = st.selectbox("Select your starting month", month_names)


    start_month_index = month_names.index(start_month)
    reordered_months = month_names[start_month_index:] + month_names[:start_month_index]

    
    


    jan = st.number_input("Expense", min_value=0.0, value=0.0)

    if st.button("Add Item to File"):
        if not username:
            st.warning("Please create your file first.")
        else:
            file = f"{username}_home_management.xlsx"
            row = {
                'Item': item,
                'Expiry Date': expiry,
                'Warranty End Date': warranty,
                'Jan': jan,
                **{m: 0.0 for m in ["Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]}
            }
            add_item_to_excel(file, row)
            update_summary(file)
            st.success(f"{item} added to your file.")

elif choice == "Existing User":
    st.subheader("📤 Upload Your File")
    uploaded_file = st.file_uploader("Upload your Excel file", type=["xlsx"])

if uploaded_file:
    xls = pd.ExcelFile(uploaded_file)

    # Access latest year data and summary
    sheet_names = xls.sheet_names
    summary_sheet = xls.parse("Summary")

    # Assuming the year sheets are named by year like "2024"
    year_sheets = [s for s in sheet_names if s.isnumeric()]
    latest_year_sheet = xls.parse(year_sheets[-1])

    # Total spend per item
    latest_year_sheet["Total"] = latest_year_sheet.iloc[:, 1:-1].sum(axis=1)

    # Top 5 most expensive items
    top_items = latest_year_sheet.sort_values(by="Total", ascending=False).head(5)

    st.subheader("Top 5 Items by Spend")
    st.bar_chart(top_items.set_index("Item")["Total"])

    # Expiry Alert
    # Expiry Alert
    summary_sheet['Expiry Date'] = pd.to_datetime(summary_sheet['Expiry Date'], errors='coerce')
    expiry_cutoff = pd.Timestamp.now() + pd.Timedelta(days=60)  # Add 60 days to the current date
    upcoming_expiry = summary_sheet[summary_sheet['Expiry Date'] < expiry_cutoff]
    
    st.subheader("Items Expiring Soon")
    if not upcoming_expiry.empty:
        st.dataframe(upcoming_expiry[["Item", "Expiry Date"]])
    else:
        st.success("No items expiring in the next 60 days.")
