from docxtpl import DocxTemplate
from docx import Document
import pandas as pd
from datetime import datetime
import os

# =========================
# FILE PATHS
# =========================
BASE_PATH = r"D:\New folder\OneDrive - Freight Forwarders Kenya Ltd\Desktop\FF ICD LTD DATA\quote-tender generation"
out_folder = os.path.join(BASE_PATH, "Output")

EXCEL_FILE = os.path.join(BASE_PATH, "input_data_v3.xlsx")
TEMPLATE_FILE = os.path.join(BASE_PATH, "quotation templates", "normal", "IMA.docx")
PKGS_FILE = os.path.join(BASE_PATH, "packages.xlsx")

os.makedirs(out_folder, exist_ok=True)

# =========================
# LOAD EXCEL DATA (FORCE quote_id AS TEXT)
# =========================
quotes_df = pd.read_excel(EXCEL_FILE, sheet_name="quotations")

packages_df = pd.read_excel(
    PKGS_FILE,
    sheet_name="packages",
    dtype={"quote_id": str}  # 🔑 CRITICAL FIX
)

# Normalize column names
quotes_df.columns = quotes_df.columns.str.strip().str.replace(" ", "_").str.lower()
packages_df.columns = packages_df.columns.str.strip().str.replace(" ", "_").str.lower()

# =========================
# VALIDATE REQUIRED COLUMNS
# =========================
required_quote_cols = {"transport_mode", "item", "details"}
if missing := required_quote_cols - set(quotes_df.columns):
    raise ValueError(f"Missing required columns in quotations sheet: {missing}")

required_pkg_cols = {
    "quote_id", "package_no", "length", "width", "height",
    "unit", "quantity", "gross_weight_kg"
}
if missing := required_pkg_cols - set(packages_df.columns):
    raise ValueError(f"Missing required columns in packages sheet: {missing}")

# =========================
# NORMALIZE FIELDS
# =========================
quotes_df["transport_mode"] = quotes_df["transport_mode"].astype(str).str.upper().str.strip()

# 🔐 Normalize Quote IDs (Excel + Python safe)
packages_df["quote_id"] = (
    packages_df["quote_id"]
        .astype(str)
        .str.strip()
        .str.zfill(4)
)

# =========================
# UNIT CONVERSION
# =========================
def convert_to_cm(value: float, unit: str) -> float:
    unit = unit.lower().strip()
    if unit in ["cm", "centimeter", "centimeters"]:
        return value
    elif unit in ["mm", "millimeter", "millimeters"]:
        return value / 10
    elif unit in ["m", "meter", "meters"]:
        return value * 100
    elif unit in ["in", "inch", "inches"]:
        return value * 2.54
    elif unit in ["ft", "foot", "feet"]:
        return value * 30.48
    else:
        raise ValueError(f"Unknown dimension unit: {unit}")

# =========================
# USER INPUTS
# =========================
print("\n--- QUOTATION GENERATOR ---\n")

client_name = input("Client Name: ").strip()
attention = input("Attention: ").strip()
client_telephone = input("Client Telephone: ").strip()
client_email = input("Client Mail: ").strip()

date_input = input("Date (YYYY-MM-DD) [leave blank for today]: ").strip()
date_obj = datetime.strptime(date_input, "%Y-%m-%d") if date_input else datetime.today()

date = date_obj.strftime("%d %B %Y")
month_digit = date_obj.strftime("%m")
year = date_obj.strftime("%Y")

commodity = input("Commodity Type: ").strip()
transport_mode = input("Transport Mode (e.g. IMA, IMA_DG, IM4): ").strip().upper()
origin = input("Origin: ").strip()
destination = input("Destination: ").strip()
delivery_address = input("Delivery Address: ").strip()

# =========================
# SELECT PACKAGES (QUOTE ID SAFE)
# =========================
quote_id = input("Quote ID (to fetch packages): ").strip().zfill(4)

pkg_df = packages_df[packages_df["quote_id"] == quote_id].copy()

if pkg_df.empty:
    raise ValueError(f"No packages found for Quote ID {quote_id}")

# =========================
# CALCULATIONS
# =========================
volumes_cbm = []
dim_weights_kg = []

for idx, row in pkg_df.iterrows():
    L = convert_to_cm(row["length"], row["unit"])
    W = convert_to_cm(row["width"], row["unit"])
    H = convert_to_cm(row["height"], row["unit"])
    qty = row["quantity"]
    gross_wt = row["gross_weight_kg"]

    single_volume_cbm = (L * W * H) / 1_000_000
    total_volume_cbm = qty * single_volume_cbm
    dim_weight = qty * (L * W * H) / 6000
    chargeable = max(dim_weight, qty * gross_wt)

    pkg_df.at[idx, "volume_cbm"] = total_volume_cbm
    pkg_df.at[idx, "chargeable_weight_kg"] = chargeable
    pkg_df.at[idx, "total_gross_weight_kg"] = qty * gross_wt

    volumes_cbm.append(total_volume_cbm)
    dim_weights_kg.append(chargeable)

total_volume = sum(volumes_cbm)
total_chargeable_weight = sum(dim_weights_kg)
total_gross_weight = pkg_df["total_gross_weight_kg"].sum()

# =========================
# FETCH CHARGES
# =========================
charges_df = quotes_df[
    quotes_df["transport_mode"]
        .str.split(",")
        .apply(lambda modes: transport_mode in [m.strip() for m in modes])
]

charges = (
    [{
        "item": str(row["item"]).strip(),
        "details": str(row["details"]).strip()
    } for _, row in charges_df.iterrows()]
    if not charges_df.empty else
    [{
        "item": "NO CHARGES DEFINED",
        "details": "Please update the quotations sheet"
    }]
)

# =========================
# GENERATE DOCUMENT
# =========================
doc = DocxTemplate(TEMPLATE_FILE)

context = {
    "CLIENT_NAME": client_name,
    "ATTENTION": attention,
    "CLIENT_TELEPHONE": client_telephone,
    "CLIENT_EMAIL": client_email,
    "DATE": date,
    "MONTH_DIGIT": month_digit,
    "YEAR": year,
    "ROUTE": f"{origin} to {destination}",
    "COMMODITY": commodity,
    "DELIVERY_ADDRESS": delivery_address,
    "PACKAGES": len(pkg_df),
    "TOTAL_VOLUME": f"{total_volume:.3f} cbm",
    "G_WEIGHT": f"{total_gross_weight:.2f} kgs",
    "C_WEIGHT": f"{total_chargeable_weight:.2f} kgs",
    "charges": charges
}

doc.render(context)

temp_file = os.path.join(BASE_PATH, "temp.docx")
doc.save(temp_file)

# =========================
# CLEAN EMPTY TABLE ROWS
# =========================
docx = Document(temp_file)
for table in docx.tables:
    for i in reversed(range(len(table.rows))):
        if all(cell.text.strip() == "" for cell in table.rows[i].cells):
            table._tbl.remove(table.rows[i]._tr)

# =========================
# SAVE FINAL FILE
# =========================
safe_client = client_name[:10].replace(" ", "_")
output_file = os.path.join(
    out_folder,
    f"Quotation_{safe_client}_{datetime.today().strftime('%Y%m%d_%H%M')}.docx"
)

docx.save(output_file)
os.remove(temp_file)

print("\n✅ Draft quotation generated successfully")
print(f"📄 File saved at: {output_file}")
