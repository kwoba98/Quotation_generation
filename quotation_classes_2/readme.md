# 📦 Automated Freight Quotation Generator

A Python-based system for generating freight quotation documents (LCL & Container) by processing structured Excel inputs and dynamically rendering Word templates.

This tool automates the full quotation workflow — from raw data extraction to polished, client-ready documents.

---

## 🚀 Overview

This system eliminates manual quotation preparation by:

* Reading structured Excel data (quotes, packages, container rates)
* Applying logistics pricing logic (LCL & containerized shipments)
* Dynamically generating formatted `.docx` quotations using templates
* Automatically opening the final document for review

It supports **two major freight types**:

* 📦 **LCL (Less than Container Load)**
* 🚢 **CNTR (Full Container Load – 20FT / 40FT)**

---

## 🧠 Core Architecture

The system is modular and built around **two specialized engines**:

| Module      | Purpose                                |
| ----------- | -------------------------------------- |
| `main.py`   | Orchestrates the entire workflow       |
| `LCLQuote`  | Handles LCL quotation generation       |
| `CNTRQuote` | Handles container quotation generation |

---

## 📁 Project Structure

```
📁 quotation-generator/
│
├── main.py                 # Entry point (core workflow)
├── lcl_quote.py            # LCL quotation engine
├── cntr_quote.py           # Container quotation engine
│
├── 📂 quotation templates/
│   ├── normal/             # LCL templates
│   └── cntrs/              # Container templates
│
├── 📂 Output/              # Generated quotations
│
├── input_data_v3.xlsx      # Charges & container rates
├── packages.xlsx           # Package & quote details
│
└── README.md
```

---

## ⚙️ How the System Works

### 1. 📥 Data Loading

The system reads from two Excel sources:

* **`input_data_v3.xlsx`**

  * `quotations` → LCL charges
  * `CNTRS` → container rates

* **`packages.xlsx`**

  * `packages` → package-level details
  * `quote_details` → client & shipment info

---

### 2. 🧹 Data Normalization

All datasets undergo standardization:

* Column names cleaned:

  * lowercase
  * spaces → underscores
* Quote IDs normalized (zero-padded)
* Transport modes standardized

---

### 3. 🔍 Quote Identification

User inputs:

```bash
Enter Quote ID:
```

System:

* Fetches corresponding quote details
* Determines **quote type automatically**:

```python
if re.search(r"(20|40)", raw_transport_mode):
    quote_type = "CNTR"
else:
    quote_type = "LCL"
```

---

## 📦 LCL Processing Logic

### Package Handling

For LCL shipments, the system:

* Builds dimension strings like:

  ```
  1/120x80x60 cm
  2/100x70x50 cm
  ```

* Converts all units → **centimeters**

* Computes:

  * Volume (CBM)
  * Dimensional weight
  * Gross weight
  * Chargeable weight (max of DW vs GW)

---

### 📐 Volume Formula

---

### ⚖️ Chargeable Weight Logic

```
Chargeable Weight = max(Dimensional Weight, Gross Weight)
```

---

### Charges Extraction

* Filters LCL charges based on transport mode
* Supports multiple modes in a single cell (comma-separated)

Fallback:

```
NO CHARGES DEFINED
```

---

### 📄 Output

Generated via:

* `DocxTemplate` (dynamic templating)
* Context includes:

  * client info
  * shipment details
  * package summary
  * calculated weights & volume
  * charges list

---

## 🚢 Container (CNTR) Processing Logic

### Charge Extraction

* Filters container rates by transport mode
* Supports:

  * 20FT rates
  * 40FT rates

Skips empty rows automatically.

Fallback:

```
NO CONTAINER CHARGES
```

---

### 📄 Output Context Includes

* Client details
* Shipment info
* Container rates (20FT / 40FT)
* Quote metadata (date, ID)

---

## 📝 Document Generation Engine

Both LCL and CNTR:

1. Load `.docx` template
2. Inject dynamic data using `docxtpl`
3. Save temporary file
4. Clean empty table rows
5. Save final output
6. Auto-open document

---

## 🧼 Smart Table Cleanup

The system removes empty rows from Word tables:

```python
if all(c.text.strip() == "" for c in row.cells):
    remove row
```

This ensures:

* Clean formatting
* No blank pricing lines

---

## 📂 Output Format

Files are saved as:

```
Quotation_<QUOTE_ID>_<MODE>_<TIMESTAMP>.docx
```

Example:

```
Quotation_0001_IMR_20FT_20260318_1045.docx
```

---

## ▶️ Running the System

```bash
python main.py
```

Then input:

```
Enter Quote ID: 0001
```

---

## 📌 Key Features

* ✅ Automatic quote type detection (LCL vs CNTR)
* ✅ Dynamic Word document generation
* ✅ Excel-driven configuration
* ✅ Unit conversion & logistics calculations
* ✅ Chargeable weight optimization
* ✅ Template-based output system
* ✅ Clean document formatting (auto row removal)
* ✅ Auto-open generated files

---

## ⚠️ Dependencies

Install required libraries:

```bash
pip install pandas python-docx docxtpl openpyxl
```

---

## 📈 Business Value

* ⏱️ Reduces quotation time significantly
* 🎯 Eliminates pricing inconsistencies
* 📑 Standardizes client-facing documents
* 🔄 Scales for high-volume quotation requests

---

## 🔮 Future Enhancements

* Web interface (Flask / Streamlit)
* Database integration (PostgreSQL / SQL Server)
* Multi-currency support
* API-based rate retrieval
* PDF export with branding
* Logging & audit trail

---

## 👨‍💻 Author
Name: KWOBA FREDRICK
Email: kwobafredrick98@gmail.com

Developed as a logistics automation solution to optimize freight quotation workflows and improve operational efficiency.

---

## 💡 Notes

This system is designed for **real-world freight forwarding operations**, handling both:

* volumetric cargo calculations (LCL)
* structured container pricing (FCL)

---


