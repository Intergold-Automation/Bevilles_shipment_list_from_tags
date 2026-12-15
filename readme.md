
# 📦 Bevilles Shipment List From Tags

A simple web tool built with **Python** and **Streamlit** that automatically matches `(PO#, Style#)` pairs from a reference CSV file into a target Excel shipment workbook—filling in missing **Barcodes**, **Descriptions**, and **Unit Costs** while keeping all your existing Excel formatting, formulas, and macros intact.

🔗 **Live App:** [bevilles-shipment-list-from-tags.streamlit.app](https://bevilles-shipment-list-from-tags.streamlit.app/)

---

## 🎯 Overall Purpose

Manually looking up Purchase Orders (`PO#`) and Style numbers (`Style#`) across large CSV exports and copying details into a formatted shipment spreadsheet is slow and error-prone. 

This app automates the entire reconciliation process in seconds:
- **Zero Formatting Loss:** Updates your target Excel workbook (`.xlsx` or macro-enabled `.xlsm`) in place without breaking cell colors, borders, formulas, or VBA macros.
- **Smart Key Matching:** Cleans and standardizes `PO#` and `Style#` values (removing extra spaces, ignoring letter case, and fixing numbers like `12345.0` to `12345`) so valid matches aren't missed due to minor formatting differences.
- **Formula-Ready Numbers:** Automatically converts **Unit Cost** values into proper numbers so your Excel `SUM` or total formulas calculate immediately.
- **Clear Audit Trail:** Shows how many rows were matched, skips duplicate entries in the CSV, and lists any unmatched rows so you can review exceptions right away.

---

## 🔄 Flow of Information

Here is how data moves through the app from upload to download:

```text
┌─────────────────────────────┐      ┌─────────────────────────────┐
│   File A (Target Excel)     │      │   File B (Reference CSV)    │
│   .xlsx / .xlsm             │      │   .csv                      │
└──────────────┬──────────────┘      └──────────────┬──────────────┘
               │                                    │
               │ Select Target Sheet                │ 1. Read rows & clean text
               │ (Defaults to "Sheet1")             │ 2. Build PO_STYLE lookup map
               │                                    │ 3. Skip duplicate keys
               ▼                                    ▼
       ┌───────────────────────────────────────────────────┐
       │             Reconciliation Engine                 │
       │  • Reads (PO#, Style#) row-by-row from File A     │
       │  • Looks up matching PO_STYLE key in File B       │
       │  • Writes Barcode, Description & Unit Cost        │
       │  • Logs any rows without a match                  │
       └─────────────────────────┬─────────────────────────┘
                                 │
               ┌─────────────────┴─────────────────┐
               ▼                                   ▼
┌─────────────────────────────┐     ┌─────────────────────────────┐
│   Updated Excel Workbook    │     │   Summary & Exceptions      │
│   updated_<filename>.xlsx   │     │   • Match metrics           │
│   (Formatting preserved)    │     │   • Unmatched rows table    │
└─────────────────────────────┘     └─────────────────────────────┘

```

### Step-by-Step Breakdown

1. **Upload Files:** You upload **File A** (the shipment Excel sheet that needs updating) and **File B** (the raw CSV file containing the reference tag/product data), then pick which sheet tab in File A should be updated.
2. **Build Lookup Table (File B):** The app scans File B starting from the configured start row, creates a unique `PO_STYLE` key for every row, and stores its **Barcode**, **Description**, and numeric **Unit Cost** in memory. If the same `PO_STYLE` appears more than once in File B, the first entry is kept and duplicates are counted.
3. **Match & Write Data (File A):** The app reads File A row by row (automatically stopping if it encounters 25 empty rows in a row). Whenever a `PO_STYLE` key matches File B, it writes the values directly into the destination cells in File A.
4. **Download & Review:** You get four summary metrics (**Rows Checked**, **Matches Applied**, **Unmatched Rows**, and **File B Duplicates Skipped**), a one-click download button for the updated Excel file, and an on-screen table showing any rows that could not be matched.

---

## ⚙️ Default Column & Row Mapping

The app comes pre-configured for the standard shipment layout, though you can customize any row number or column letter inside the **"Column & Row Configurations"** dropdown in the app:

| Field | File A (Target Excel) | File B (Reference CSV) |
| --- | --- | --- |
| **Data Start Row** | Row `3` | Row `2` |
| **PO# Column** | Column `I` *(Read)* | Column `Y` *(Read)* |
| **Style# Column** | Column `J` *(Read)* | Column `AB` *(Read)* |
| **Barcode** | Column `K` *(Write)* | Column `AC` *(Read)* |
| **Description** | Column `L` *(Write)* | Column `AD` *(Read)* |
| **Unit Cost** | Column `F` *(Write)* | Column `AL` *(Read)* |

---

## 📁 Project Structure

```text
├── app.py           # Streamlit user interface, file uploaders, configuration inputs, and results dashboard
└── processor.py     # Core data cleaning, CSV lookup indexing, and Excel workbook updating logic

```

---

## 🚀 Running Locally

If you want to run this app on your own computer instead of using the hosted Streamlit link:

1. **Clone the repository:**
```bash
git clone <your-github-repo-url>
cd <your-repo-folder>

```


2. **Install the required packages:**
```bash
pip install streamlit openpyxl pandas

```


3. **Start the Streamlit app:**
```bash
streamlit run app.py

```




