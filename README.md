# excel-vba-toolkit

A collection of production-ready VBA modules for Excel, developed for administrative, industrial, and service-sector use cases in the Swiss professional context. These tools have been deployed in environments where Excel is the primary business application — automating repetitive data entry, standardising reporting, and producing client-facing documents with zero manual formatting.

---

## Modules

| File | Purpose |
|---|---|
| `ImportAndChart.bas` | Import tabular data from an external CSV, restructure it into a clean named table, and auto-generate a column chart |
| `QuoteGenerator.bas` | Interactive quote form: user fills fields, module computes line totals, VAT, and exports the sheet to PDF |

---

## Installation — How to import VBA modules into Excel

> **Requirements**: Microsoft Excel 2016 or later (Windows). Macros must be enabled.

### Step 1 — Enable the Developer tab (one-time setup)

1. Open Excel.
2. Go to **File → Options → Customize Ribbon**.
3. In the right-hand column, check **Developer**.
4. Click **OK**.

### Step 2 — Open the Visual Basic Editor

Press **Alt + F11**, or click **Developer → Visual Basic**.

### Step 3 — Import the `.bas` module files

1. In the VBA editor, right-click on your workbook name in the **Project Explorer** (left panel).
2. Choose **Import File…**
3. Navigate to the `.bas` file you downloaded and click **Open**.
4. Repeat for each module.

### Step 4 — Run a macro

- Press **Alt + F8** to open the macro list.
- Select the macro you want (e.g. `ImportDataAndBuildChart`) and click **Run**.
- Or assign macros to buttons on your worksheet via **Developer → Insert → Button (Form Control)**.

### Step 5 — Save as macro-enabled workbook

When saving, choose **Excel Macro-Enabled Workbook (*.xlsm)** to preserve your macros.

---

## Security Note

Excel will warn you about macros when opening a file. These modules contain no network calls, no shell execution, and no access to files outside the paths you configure in the constant block at the top of each module. Review the source before enabling macros in any workbook, as a general best practice.

---

## Customisation

Each module begins with a `'── CONFIGURATION ──` section at the top. Adapt the constants there (file paths, sheet names, company details, VAT rate) without touching the logic below. This keeps modifications safe and localised.

---

## License

MIT — free to adapt for your own organisation. Attribution appreciated.
