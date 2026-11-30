<div align="center">

# Nifffler — Power BI Migration Workbench

**Automated, browser-based Power BI (`.pbip`) migration for Synapse, Databricks, and Thin Reports — 100% local, zero installs.**

<br>

[![Launch Nifffler Workbench](https://img.shields.io/badge/▶_CLICK_TO_LAUNCH-Nifffler_Migration_Workbench-1D595C?style=for-the-badge)](https://itstechnicallymagic.github.io/nifffler/)

👉 **[Open Nifffler Migration Workbench in Browser →](https://itstechnicallymagic.github.io/nifffler/)**

</div>

---

## What is Nifffler?

**Nifffler** is a guided Power BI Project (`.pbip`) migration workbench that runs directly in **Microsoft Edge** or **Google Chrome** using WebAssembly (**Pyodide**). It scans your PBIP folder to discover data sources, parameters, and schemas, then safely rewrites your Power Query M, Native SQL, TMDL semantic model, and PBIR report visuals without your files ever leaving your computer.

### Key Capabilities
* **Two Migration Scopes:**
  * **Report + Semantic Model:** Full 6-step guided migration for **Synapse → Synapse** and **Synapse → Databricks** projects.
  * **Report Only (Thin Reports):** Fast-track mode that hops straight from **Step 1 (Setup)** to **Step 6 (Migrate)**, updating `.Report` visuals, filters, bookmarks, and report-level measures using the parent semantic model's `Metadata Log.xlsx`.
* **Built-In Discovery & SQL Helper:** Automatically inventories tables, connections, and parameters, and generates ready-to-run T-SQL / Unity Catalog schema comparison queries.
* **Mapping Studio & Validation:** Paste SQL results per table, drag-and-drop misaligned target columns, and resolve data type differences with inline `Yes / No` retention controls.
* **In-App Excel Viewers:** Inspect `Metadata Log.xlsx` and `Mapping Template.xlsx` directly inside the workbench with Excel-style multi-select column filters.
* **Safety First:** Creates automatic timestamped ZIP backups in `Migration/Backups/` and catches open Excel file locks gracefully.

---

## How It Works

```mermaid
flowchart TD
    A["Step 1: Setup<br>Select PBIP Root Folder and Scope"] --> B{"Migration Scope"}
    B -->|Report + Semantic Model| C["Step 2: Evaluate<br>Discover Sources, Connections, Parameters"]
    C --> D["Step 3: Mapping<br>Generate SQL and Complete Mapping Studio"]
    D --> E["Step 4: Validate<br>Align Columns and Resolve Data Types"]
    E --> F["Step 5: Final Review<br>Inspect Dry-Run Logs and Template"]
    F --> G["Step 6: Migrate<br>Create ZIP Backup and Apply Updates"]
    B -->|Report Only - Skips Steps 2 to 5| G
    G --> H["Complete<br>Review Final Metadata Log"]
```

---

## Expected Folder Structure

Save your Power BI file as `.pbip` inside a subfolder ending in **` Pbip`** before launching Nifffler:

```text
ReportName/                         <-- Select this Root Folder in Step 1
├── ReportName.pbix
├── Migration/                      <-- Auto-created (or parent Metadata Log.xlsx for Thin Reports)
│   ├── Backups/
│   ├── Mapping Template.xlsx
│   └── Metadata Log.xlsx
└── ReportName Pbip/
    ├── ReportName.pbip
    ├── ReportName.Report/
    └── ReportName.SemanticModel/   <-- Required for Report + Semantic Model only
```

---

## Repository Structure

```text
nifffler/
├── index.html                           # Main Workbench UI + Pyodide Bridge
└── engines/
    ├── pbi_migration_synapse.py         # Synapse → Synapse migration engine
    ├── pbi_migration_databricks.py      # Synapse → Databricks migration engine
    └── pbi_migration_thin_report.py     # Report Only (Thin Report) migration engine
```

---

## Requirements & Privacy

* **Browser:** Microsoft Edge or Google Chrome on desktop *(required for local folder read/write via the File System Access API)*.
* **Privacy:** All Python execution (`openpyxl`, `sqlglot`) runs 100% locally inside your browser tab. No PBIP files, SQL queries, or Excel workbooks are ever uploaded to a server.
* **Excel Tip:** If you edit `Mapping Template.xlsx` in desktop Microsoft Excel, save and close Excel before clicking Validate or Migrate so Nifffler can write updates cleanly.

## Try the Interactive Demo

Want to explore Nifffler before connecting a real Power BI project? **Demo Mode** is built right into the app. Launch the link above and click **✨ Demo Mode** in the top bar.

* Walk through the full 6-step workflow end to end with **no `.pbix` or `.pbip` files required**.
* Test both **Report + Semantic Model** and **Report Only** scopes, plus **Synapse → Synapse** and **Synapse → Databricks** paths.
* Try out the **SQL Helper**, **Mapping Studio** (with sample SQL paste), drag-and-drop column alignment in **Validate**, **Excel-style multi-select filters** in the log viewers, and **Light / Dark Mode**.

---
