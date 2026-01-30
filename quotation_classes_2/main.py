import os
import re
import pandas as pd
from datetime import datetime

from lcl_quote import LCLQuote
from cntr_quote import CNTRQuote  # type: ignore


# =====================================================
# PATHS
# =====================================================
BASE_PATH = r"D:\New folder\OneDrive - Freight Forwarders Kenya Ltd\Desktop\FF ICD LTD DATA\quote-tender generation"

OUT_FOLDER = os.path.join(BASE_PATH, "Output")
EXCEL_FILE = os.path.join(BASE_PATH, "input_data_v3.xlsx")
PKGS_FILE = os.path.join(BASE_PATH, "packages.xlsx")

LCL_TEMPLATES = os.path.join(BASE_PATH, "quotation templates", "normal")
CNTR_TEMPLATES = os.path.join(BASE_PATH, "quotation templates", "cntrs")

os.makedirs(OUT_FOLDER, exist_ok=True)


# =====================================================
# LOAD DATA
# =====================================================
quotes_df = pd.read_excel(EXCEL_FILE, sheet_name="quotations")
cntrs_df = pd.read_excel(EXCEL_FILE, sheet_name="CNTRS")

packages_df = pd.read_excel(PKGS_FILE, sheet_name="packages", dtype={"quote_id": str})
quote_details_df = pd.read_excel(PKGS_FILE, sheet_name="quote_details", dtype={"quote_id": str})


# =====================================================
# NORMALIZE COLUMNS
# =====================================================
for df in [quotes_df, cntrs_df, packages_df, quote_details_df]:
    df.columns = (
        df.columns
        .str.strip()
        .str.lower()
        .str.replace(" ", "_")
        .str.replace("’", "", regex=False)
        .str.replace("'", "", regex=False)
    )


# =====================================================
# NORMALIZE VALUES
# =====================================================
packages_df["quote_id"] = packages_df["quote_id"].str.zfill(4)
quote_details_df["quote_id"] = quote_details_df["quote_id"].str.zfill(4)

quotes_df["transport_mode"] = quotes_df["transport_mode"].astype(str).str.upper().str.strip()
cntrs_df["transport_mode"] = cntrs_df["transport_mode"].astype(str).str.upper().str.strip()


# =====================================================
# TRANSPORT MODE NORMALIZATION (🔥 FIX)
# =====================================================
TRANSPORT_MODE_MAP = {
    "IMR_20_40FT": "IMR_20_40FT",
    "IMR_20FT": "IMR_20FT",
    "IMR_40FT": "IMR_40FT",
}

def normalize_mode(mode: str) -> str:
    return TRANSPORT_MODE_MAP.get(mode, mode)


# =====================================================
# USER INPUT
# =====================================================
print("\n--- QUOTATION GENERATOR ---\n")
quote_id = input("Enter Quote ID: ").strip().zfill(4)


# =====================================================
# FETCH QUOTE DETAILS
# =====================================================
qd_df = quote_details_df[quote_details_df["quote_id"] == quote_id]

if qd_df.empty:
    raise ValueError(f"No quote details found for Quote ID {quote_id}")

qd = qd_df.iloc[0]
raw_transport_mode = qd.transport_mode.upper().strip()
transport_mode = normalize_mode(raw_transport_mode)


# =====================================================
# DATE HANDLING
# =====================================================
date_obj = pd.to_datetime(qd.get("quote_date"), errors="coerce")
if pd.isna(date_obj):
    date_obj = datetime.today()


# =====================================================
# DETERMINE QUOTE TYPE
# =====================================================
if re.search(r"(20|40)", raw_transport_mode):
    quote_type = "CNTR"
else:
    quote_type = "LCL"

print(f"▶ Quote Type detected: {quote_type}")
print(f"▶ Transport Mode (raw): {raw_transport_mode}")
print(f"▶ Transport Mode (normalized): {transport_mode}")


# =====================================================
# CNTR LOGIC
# =====================================================
if quote_type == "CNTR":

    charges = []

    cntrs_filtered = cntrs_df[
        cntrs_df["transport_mode"] == transport_mode
    ]

    if cntrs_filtered.empty:
        charges.append({
            "item": "NO CONTAINER CHARGES",
            "rate_20": "",
            "rate_40": "",
        })
    else:
        for _, r in cntrs_filtered.iterrows():

            rate_20 = str(r.get("rate_20", "")).strip() if pd.notna(r.get("rate_20")) else ""
            rate_40 = str(r.get("rate_40", "")).strip() if pd.notna(r.get("rate_40")) else ""

            # Skip rows with no rates at all
            if not rate_20 and not rate_40:
                continue

            charges.append({
                "item": r.get("description", ""),
                "rate_20": rate_20,
                "rate_40": rate_40,
            })

    generator = CNTRQuote(
        base_path=BASE_PATH,
        out_folder=OUT_FOLDER,
        templates_folder=CNTR_TEMPLATES
    )

    output = generator.generate(
        qd=qd,
        charges=charges,
        transport_mode=transport_mode,
        quote_id=quote_id,
        date_obj=date_obj
    )


# =====================================================
# LCL LOGIC
# =====================================================
else:

    pkg_df = packages_df[packages_df["quote_id"] == quote_id]

    if pkg_df.empty:
        raise ValueError("No packages found for this LCL quote")

    DIMENSIONS = "\n".join(
        f"{r.package_no}/{int(r.length)}x{int(r.width)}x{int(r.height)} {r.unit}"
        for _, r in pkg_df.sort_values("package_no").iterrows()
    )

    def to_cm(v, u):
        return {
            "cm": v,
            "mm": v / 10,
            "m": v * 100,
            "in": v * 2.54,
            "ft": v * 30.48
        }.get(str(u).lower(), v)

    pkg_df["l_cm"] = pkg_df.apply(lambda r: to_cm(r.length, r.unit), axis=1)
    pkg_df["w_cm"] = pkg_df.apply(lambda r: to_cm(r.width, r.unit), axis=1)
    pkg_df["h_cm"] = pkg_df.apply(lambda r: to_cm(r.height, r.unit), axis=1)

    pkg_df["volume_cbm"] = (pkg_df.l_cm * pkg_df.w_cm * pkg_df.h_cm / 1_000_000) * pkg_df.quantity
    pkg_df["dim_weight"] = (pkg_df.l_cm * pkg_df.w_cm * pkg_df.h_cm / 6000) * pkg_df.quantity
    pkg_df["gross_total"] = pkg_df.gross_weight_kg * pkg_df.quantity
    pkg_df["chargeable"] = pkg_df[["dim_weight", "gross_total"]].max(axis=1)

    TOTAL_VOLUME = pkg_df.volume_cbm.sum()
    TOTAL_GW = pkg_df.gross_total.sum()
    TOTAL_CW = pkg_df.chargeable.sum()

    lcl_charges_df = quotes_df[
        quotes_df["transport_mode"]
        .str.split(",")
        .apply(lambda m: raw_transport_mode in [x.strip() for x in m])
    ]

    charges = (
        [{"item": r["item"], "details": r["details"]} for _, r in lcl_charges_df.iterrows()]
        if not lcl_charges_df.empty else
        [{"item": "NO CHARGES DEFINED", "details": "Update quotations sheet"}]
    )

    generator = LCLQuote(
        base_path=BASE_PATH,
        out_folder=OUT_FOLDER,
        templates_folder=LCL_TEMPLATES
    )

    output = generator.generate(
        qd=qd,
        pkg_df=pkg_df,
        charges=charges,
        dims=DIMENSIONS,
        total_volume=TOTAL_VOLUME,
        total_gw=TOTAL_GW,
        total_cw=TOTAL_CW,
        transport_mode=raw_transport_mode,
        quote_id=quote_id,
        date_obj=date_obj
    )


# =====================================================
# DONE
# =====================================================
print("\n✅ Quotation generated successfully")
print(f"📄 {output}")
