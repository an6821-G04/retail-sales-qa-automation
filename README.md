# Retail Sales Audit Studio — Multi-Store Sales Consolidation & Anomaly Workbench (v2.2)

A zero-code, 100% offline **Qt 6 (`PySide6`) Executive Desktop Workbench** designed for Regional Retail Operations & Sales Audit teams overseeing **50–60 retail outlets**. It automates weekly multi-workbook Excel/CSV consolidation, runs a **customizable 13-rule + Watchlist (`W1`) audit**, provides interactive **Anomaly Triage, Auditor Sign-Off & Per-Store Excel Dispatch Packs**, and exports a live-formula **Master Sales Excel Workbook**, an actionable **Anomaly Audit List**, and an executive **Weekly Management Review PowerPoint** in ~6.3 seconds.

---

## 1. Business Value & Core Design Guardrails

- **Efficiency Benchmark**: Compresses ~4 hours/week of repetitive workbook opening, header standardization, manual math verification, and slide creation down to **`<= 15 seconds` automated execution** (~6.3s on 60 stores / 60,048 rows).
- **Zero Silent Data Modification**: Raw store figures are **never** silently altered, overwritten, or deleted. Every consolidated row retains immutable lineage metadata (`Source_File`, `Source_Sheet`, `Original_Row_Num`, `Validation_Status`), while auditor review notes and dispositions are stored non-destructively alongside raw values.
- **Conflict-Safe Office Export**: Automatically detects if a previous `.xlsx` or `.pptx` report is open in Microsoft Office and saves to a clean versioned filename (`*_v2.xlsx`) instead of failing mid-run.

---

## 2. Four-View Executive Desktop Workbench

1. **Configure & Run (`Ctrl+R` to execute / stop)**:
   - Viewport-locked two-column executive grid (`ViewportLockedScrollArea` + `ElidedLabel` + uniform 5-column stage grid) guaranteeing zero layout jitter and zero right-edge clipping across High-DPI laptop and desktop monitors.
   - Drag-and-drop input/output folder cards with sub-20ms background pre-flight diagnostics and **Sample & Demo Data** onboarding modal.
   - **4-Level Per-Rule Escalation (`★ Highlight` / `● Error` / `▲ Warning` / `○ Ignored`)**, editable tolerances, **Custom Highlight & Watchlist Spotlight (`W1`)** (watched `Store_ID`s, watched `SKU_Code`s, max discount % cap, and high-value `$` materiality threshold), and portable **JSON Audit Policy (`Load...` / `Save...`)**.
2. **Executive Overview**:
   - 6 animated count-up KPI cards (surfacing escalated `★ Highlight` counts and total dollar financial exposure), interactive High-DPI vector charts (*Top 7 vs. Bottom 7 Outlets & 60-Store Pareto Curve* and *Mon–Sun Trading Rhythm & Category Mix*), and one-click Deliverable Launch Cards.
3. **Anomaly Triage, Auditor Sign-Off & Per-Store Dispatch Packs**:
   - Multi-facet filtering by Severity (`All` / `★ Highlighted` / `Errors` / `Warnings`), Rule (`R1`–`R9` + `W1`), Store, and keyword search, with quantified `Impact_Amount` (`$` financial exposure) on every finding.
   - Slide-in **Row Lineage & Governance Sign-Off Drawer**: inspect exact file/sheet/row lineage and preserved raw fields, save non-destructive **Review Dispositions** (`Pending Review`, `Escalated to Store`, `Verified / Approved Override`) and **Auditor Notes** directly to `Anomaly_Audit_List.xlsx`, copy store correction emails, or click **Export Per-Store Dispatch Packs** to generate privacy-isolated `{Store_ID}_{Store_Name}_Audit_Dispatch.xlsx` workbooks (`store_dispatches/`).
4. **Stores & Master Ledger**:
   - **60-Store Risk & Benchmark Matrix** comparing `Risk_Tier` (`PRIORITY ★`, `CRITICAL`, `ELEVATED`, `CLEAN`), Clean Sales, Pareto Share %, Financial Exposure (`$`), Discount Rate %, and Return Rate % across all outlets, plus a **Virtualized `O(1)` 60,000+ Row Master Ledger** and Execution Telemetry Log.
   - Toggle **Light / Dark Executive Theme** anytime (`Ctrl+T`).

---

## 3. Quick Start

### Option A: Standalone Windows Executable (Zero Python Setup)
Double-click `dist/SalesConsolidator.exe` (built via `.\.venv\Scripts\python.exe build_exe.py`).

### Option B: Launch Desktop Workbench from Source
```powershell
python -m venv .venv
.\.venv\Scripts\pip.exe install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

### Option C: Headless Command-Line Mode (CLI)
```powershell
.\.venv\Scripts\python.exe main.py --cli --input sample_data/input_stores --output sample_outputs --preset standard --highlight-rules R8 --watch-stores S015 --high-value 900 --export-dispatches
```

---

## 3A. Short User Guide

### How to Run the Program

1. Install Python 3.11 or newer and open PowerShell in the project root.
2. Create the virtual environment and install dependencies:
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\pip.exe install -r requirements.txt
   ```
3. Run the GUI:
   ```powershell
   .\.venv\Scripts\python.exe main.py
   ```
   In the GUI, choose an input folder, choose an output folder, then click **Configure & Run**.
4. Alternatively, run the CLI example:
   ```powershell
   .\.venv\Scripts\python.exe main.py --cli --input sample_data/input_stores --output sample_outputs --preset standard --highlight-rules R8 --watch-stores S015 --high-value 900 --export-dispatches
   ```

The GUI is recommended for first-time users. The CLI is useful for automated or repeated runs.

### Expected Input

- The input must be a folder. The program recursively scans that folder for `.xlsx`, `.xls`, and `.csv` files.
- Each store file should contain one row per transaction and the required canonical fields, including:
  - `Transaction_ID`
  - `Store_ID`
  - `Sale_Date`
  - `SKU_Code`
  - `Quantity`
  - `Unit_Price`
  - `Reported_Sales`
- `Store_Name`, `Category`, and `Discount` are optional or have defaults.
- Accepted aliases are listed in the Canonical Schema section below.
- The supplied sample input is:
  - `sample_data/input_stores/`
  - `sample_data/demo_structural/`
- Temporary Office lock files beginning with `~$` are ignored.

### Expected Output

The output folder is created automatically if it does not exist. The default output folder is `sample_outputs/`.

For a normal run, the program produces:

- `Master_Sales_Report_YYYYMMDD.xlsx`
  - Consolidated sales ledger and workbook outputs.
- `Anomaly_Audit_List_YYYYMMDD.xlsx`
  - Audit findings, rule severity, impact amount, source lineage, review disposition, and auditor notes.
- `Weekly_Management_Review_YYYYMMDD.pptx`
  - Executive management review presentation.

When `--export-dispatches` or the GUI dispatch option is used, the program also creates:

- `store_dispatches/`
- `{Store_ID}_{Store_Name}_Audit_Dispatch_YYYYMMDD.xlsx`
  - One privacy-isolated correction/dispatch workbook per flagged store.

If an existing Office file is open or a filename already exists, the program uses a clean versioned filename such as `*_v2.xlsx` or `*_v2.pptx` instead of overwriting the existing file.

### Generate the Supplied Sample Data

The repository includes a sample data generator. Run:

```powershell
.\.venv\Scripts\python.exe scripts/generate_synthetic_data.py --seed 42 --demo-structural
```

This creates synthetic store workbooks, structural demo files, and test data under `sample_data/`. The generated data is designed to be processed by the application and includes seeded audit anomalies.

### Verify the Program

```powershell
# Verify benchmark SLA and recall
.\.venv\Scripts\python.exe scripts/benchmark_pipeline.py

# Run automated tests
.\.venv\Scripts\pytest.exe tests/ -v
```

For a successful demo, the input folder should contain valid store files, the run should complete without errors, and the output folder should contain the three main deliverables above. If dispatch export is enabled, the `store_dispatches/` folder should also contain individual store workbooks.

---

## 4. Synthetic Benchmark & Automated Verification

```powershell
# Generate 60 store workbooks (~60,000 rows, 50 seeded errors) + structural demo
.\.venv\Scripts\python.exe scripts/generate_synthetic_data.py --seed 42 --demo-structural

# Verify <= 15s SLA and 100% recall against ground_truth_anomalies.csv
.\.venv\Scripts\python.exe scripts/benchmark_pipeline.py

# Run full pytest suite (layout stability, escalation/watchlist, ingestion, reports, recall, and Qt 6 UI flows)
.\.venv\Scripts\pytest.exe tests/ -v
```

---

## 5. Canonical Schema & Audit Rules (`R1`–`R9` + `W1`)

### Supported Store Aliases (Top-10 Row Auto-Header Detection)
| Canonical Field | Accepted Store Aliases | Required |
| :--- | :--- | :---: |
| `Transaction_ID` | `Txn_ID`, `Order ID`, `Receipt No`, `Invoice_No` | Yes |
| `Store_ID` | `Outlet_ID`, `Shop Code`, `Store_Code`, `Branch_ID` | Yes |
| `Store_Name` | `Outlet`, `Branch`, `Store` *(auto-enriched from filename/roster)* | No |
| `Sale_Date` | `Date`, `Transaction_Date`, `Order_Date` | Yes |
| `SKU_Code` | `Item_Code`, `Product_ID`, `Barcode`, `SKU` | Yes |
| `Category` | `Dept`, `Product_Line`, `Group` *(defaults to `Uncategorized`)* | No |
| `Quantity` | `Qty`, `Units`, `Sold_Qty` | Yes |
| `Unit_Price` | `Price`, `Selling_Price`, `Unit_Rate` | Yes |
| `Discount` | `Discount_Amt`, `Promo_Deduction` *(defaults to `0.00`)* | No |
| `Reported_Sales` | `Total_Amount`, `Net_Sales`, `Revenue`, `Sales_Amount` | Yes |

### Audit Rules & Custom Watchlist Spotlight
Each rule can be configured independently to **`HIGHLIGHT` (`★`)**, **`ERROR` (`●`)**, **`WARNING` (`▲`)**, or **`OFF` (`○`)**:
- **R1 (Default `ERROR`)**: Missing core columns (`Transaction_ID`, `Quantity`, `Unit_Price`, `Reported_Sales`, etc.) or corrupt workbook.
- **R2 (Default `ERROR`)**: Blank or non-numeric critical transaction fields.
- **R3 (Default `ERROR`)**: Intra-store and cross-store duplicate `Transaction_ID`s with first-seen file/row reference.
- **R4 (Default `ERROR`)**: Arithmetic mismatch `|(Quantity * Unit_Price - Discount) - Reported_Sales| > tolerance`.
- **R5 (Default `ERROR`)**: Impossible calendar dates (`2026-02-30`) or out-of-period dates.
- **R6 (Default `WARNING`)**: Unmarked negative values lacking a `Return/Refund` tag, or `Unit_Price = $0.00` giveaways.
- **R7 (Default `WARNING`)**: `Discount > Gross Amount` or SKU `Unit_Price` deviating `> +/- 30%` from chain weekly SKU median.
- **R8 (Default `WARNING`)**: Single-line `Quantity > 500` units or `> 10x` leave-one-out store/chain SKU average.
- **R9 (Default `ERROR`)**: Non-reporting outlets vs. `config/master_store_roster.csv`, empty workbooks, or zero-sales stores.
- **W1 (Optional `HIGHLIGHT` / `ERROR` / `WARNING`)**: Custom Watchlist & Materiality Spotlight for audited `Store_ID`s, `SKU_Code`s, custom discount % caps, or high-value transaction materiality thresholds.

### Tier 4 — Commercial Performance & Stability (`R10`–`R13`)
- **R10 Sales Underperformance / Drop (`Warning`)**: Current-week store/SKU sales vs rolling baseline median. Trigger when `(baseline_median - current)/baseline_median > drop_pct` or current value is below P10. Default window 8 weeks, min 4 history samples, drop 30%, P10 10%. Standard `Warning`; Strict `Error`; Errors Only `OFF`.
- **R11 Sales Volatility / Instability (`Warning`)**: Rolling store/SKU weekly CV and robust CV. Trigger when `CV = σ/μ` or `robust CV = 1.4826*MAD/median > threshold`. Default CV 35%, min 4 samples, positive weeks >=3, mean >0.1. Standard `Warning`; Strict `Error`; Errors Only `OFF`.
- **R12 Robust Statistical Outlier (`Warning`)**: Current-week store/SKU peer distribution. Trigger when `Modified Z = 0.6745*(x-median)/MAD > 3.5` or x falls outside Tukey fences `Q1-1.5*IQR` / `Q3+1.5*IQR`. Default peer min 8 and positive peers only. Standard `Warning`; Strict `Error`; Errors Only `OFF`.
- **R13 Pareto / Concentration Shift (`Warning`)**: Current-week top-20% store/SKU contribution share vs rolling baseline median. Trigger when absolute share change exceeds 10 percentage points. Default window 8 weeks, min 4 samples. Standard `Warning`; Strict `Error`; Errors Only `OFF`.

Tier 4 uses cold-start protection: insufficient history/peer samples produce no finding. Historical files spanning multiple weeks are required for R10/R11/R13; R12 uses current-week peer distribution.

### R5 Current Severity & Strict Close
Current source code and JSON define R5 (`Out-of-Period / Invalid Date`) as `ERROR` in Standard, Strict, and Errors Only. Therefore R5 is not currently `Ignored` in source. If the UI shows `Ignored`, it is likely a saved custom policy/old executable overriding source defaults. Strict Close already sets R5 to `ERROR`; a Strict preset should explicitly re-enable R5 from `OFF` to `ERROR`.

### W1 Upgrade Linkage
W1 Watch Stores / Watch SKUs / Max Disc % / High-Value $ remains active. Watched store/SKU rows are escalated to the configured W1 severity, including Tier 3/4 findings. Max Disc / High-Value conditions also add W1 to the same row when Tier 3/4 triggers.

