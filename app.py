import streamlit as st
import openpyxl
from openpyxl import Workbook
from datetime import datetime
import os

EXCEL_FILE = "hotel_orders.xlsx"
ITEMS = {
    "1": ("Biriyani", 120),
    "2": ("Chilli Chicken", 150),
    "3": ("Fried Rice", 100),
    "4": ("Parotta", 20),
    "5": ("Chicken 65", 130)
}

# Excel file create pannu
def init_excel():
    if not os.path.exists(EXCEL_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Orders"
        ws.append(["ID", "Date", "Item No", "Item Name", "Qty", "Mode", "Price", "Total"])
        wb.create_sheet("Summary")
        wb.save(EXCEL_FILE)

def add_order(date, item_no, qty, mode):
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws = wb["Orders"]

    item_name, price = ITEMS[item_no]
    total = price * qty
    new_id = ws.max_row

    ws.append([new_id, date, item_no, item_name, qty, mode, price, total])
    wb.save(EXCEL_FILE)
    update_summary()
    return total

def update_summary():
    wb = openpyxl.load_workbook(EXCEL_FILE)
    ws_orders = wb["Orders"]
    ws_sum = wb["Summary"]

    ws_sum.delete_rows(1, ws_sum.max_row)
    ws_sum.append(["Item", "Swiggy", "Line", "Parcel", "Total Qty", "Total Value"])

    summary = {}
    for row in ws_orders.iter_rows(min_row=2, values_only=True):
        item = row[3]
        mode = row[5]
        qty = row[4]
        total = row[7]

        if item not in summary:
            summary[item] = {"Swiggy": 0, "Line": 0, "Parcel": 0, "Value": 0}

        if mode in summary[item]:
            summary[item][mode] += qty
        summary[item]["Value"] += total

    for item, data in summary.items():
        total_qty = data["Swiggy"] + data["Line"] + data["Parcel"]
        ws_sum.append([item, data["Swiggy"], data["Line"], data["Parcel"], total_qty, data["Value"]])

    wb.save(EXCEL_FILE)

# UI Start
st.set_page_config(page_title="Hotel Order Tracker", layout="wide")
st.title("🏨 Hotel Order Tracker")

init_excel()

# Add Order Section
with st.container():
    st.subheader("Add Order")
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        date = st.date_input("Date", datetime.now()).strftime("%d/%m/%Y")
    with col2:
        item_no = st.selectbox("Item", list(ITEMS.keys()), format_func=lambda x: f"{x} - {ITEMS[x][0]}")
    with col3:
        qty = st.number_input("Quantity", min_value=1, value=1)
    with col4:
        mode = st.selectbox("Mode", ["Swiggy", "Line", "Parcel"])

    if st.button("Add Order", type="primary"):
        total = add_order(date, item_no, qty, mode)
        st.success(f"Added! Total: ₹{total}")

# Filter and Table
st.subheader("Orders")
filter_date = st.date_input("Filter Date", value=None)
show_all = st.button("Show All")

wb = openpyxl.load_workbook(EXCEL_FILE)
ws = wb["Orders"]

data = []
total_sales = 0
for row in ws.iter_rows(min_row=2, values_only=True):
    if filter_date and row[1]!= filter_date.strftime("%d/%m/%Y"):
        continue
    data.append(row)
    total_sales += row[7]

st.dataframe(data, use_container_width=True,
             column_config={"0": "ID", "1": "Date", "2": "Item No", "3": "Item Name",
                           "4": "Qty", "5": "Mode", "6": "Price", "7": "Total"})

st.metric("Daily Total Sales", f"₹ {total_sales}")

# Download Excel
with open(EXCEL_FILE, "rb") as f:
    st.download_button("📥 Download Excel", f, file_name=EXCEL_FILE)
