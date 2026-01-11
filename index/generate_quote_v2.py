from docxtpl import DocxTemplate
import pandas as pd
from datetime import datetime
import os
import re

# =========================
# FILE PATHS
# =========================
BASE_PATH = r"D:\Data analytics corner\quote generation engine"
EXCEL_FILE = os.path.join(BASE_PATH, "input_data.xlsx")
TEMPLATE_FILE = os.path.join(BASE_PATH, "QUOTATION_IMA.docx")

# =========================
# VALIDATE FILES
# =========================
if not os.path.exists(EXCEL_FILE):
    raise FileNotFoundError(f"Excel file not found: {EXCEL_FILE}")

if not os.path.exists(TEMPLATE_FILE):
    raise FileNotFoundError(f"Template file not found: {TEMPLATE_FILE}")

# =========================
# LOAD EXCEL DATA
# =========================
data = pd.read_excel(EXCEL_FILE)

# Normalize column names
data.columns = (
    data.columns
    .str.strip()
    .str.replace(" ", "_")
    .str.lower()
)

required_columns = {"transport_mode", "item", "details"}
missing = required_columns - set(data.columns)
if missing:
    raise ValueError(f"Missing required columns in Excel: {missing}")

# Normalize Transport Mode values
data["transport_mode"] = (
    data["transport_mode"]
    .astype(str)
    .str.upper()
    .str.strip()
)

# =========================
# USER INPUTS
# =========================
print("\n--- QUOTATION GENERATOR ---\n")

client_name = input("Client Name: ").strip()
attention = input("Attention: ").strip()

date_input = input("Date (YYYY-MM-DD) [leave blank for today]: ").strip()
date = (
    datetime.strptime(date_input, "%Y-%m-%d").strftime("%d %B %Y")
    if date_input else datetime.today().strftime("%d %B %Y")
)

commodity = input("Commodity Type: ").strip()
transport_mode = input("Transport Mode (e.g. IMA, IMA_DG, IM4): ").strip().upper()

origin = input("Origin: ").strip()
destination = input("Destination: ").strip()

quantity = input("Quantity: ").strip()
dimensions = input("Dimensions (LxWxH): ").strip()
weight = input("Weight: ").strip()
volume = input("Volume: ").strip()
delivery_address = input("Delivery Address: ").strip()

# =========================
# FETCH CHARGES FOR TABLE
# =========================
# Select rows where input matches any transport_mode in Excel
# Handles "IMA", "IMA_DG", or combined "IMA,IMA_DG"
charges_df = data[
    data["transport_mode"].str.split(",").apply(lambda modes: transport_mode in [m.strip() for m in modes])
]

# Prepare the list of dicts for the table
if charges_df.empty:
    charges = [{"item": "NO CHARGES DEFINED", "details": "Please update input_data.xlsx"}]
else:
    charges = [{"item": str(row["item"]).strip(), "details": str(row["details"]).strip()} 
               for _, row in charges_df.iterrows()]

# =========================
# GENERATE DOCUMENT
# =========================
doc = DocxTemplate(TEMPLATE_FILE)

context = {
    "CLIENT_NAME": client_name,
    "ATTENTION": attention,
    "DATE": date,
    "ROUTE": f"{origin} to {destination}",
    "QUANTITY": quantity,
    "DIMENSIONS": dimensions,
    "WEIGHT": weight,
    "VOLUME": volume,
    "DELIVERY_ADDRESS": delivery_address,
    "charges": charges  # 👈 repeated table rows
}

doc.render(context)

output_file = os.path.join(
    BASE_PATH,
    f"Quotation_{client_name.replace(' ', '_')}_{datetime.today().strftime('%Y%m%d_%H%M')}.docx"
)

doc.save(output_file)

print("\n✅ Draft quotation generated successfully")
print(f"📄 File saved at: {output_file}")
