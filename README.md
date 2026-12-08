<div align="center">

# Nifffler — Power BI Migration Workbench

**Automated, browser-based Power BI (`.pbip`) migration for Synapse, Databricks, and Thin Reports — 100% local, zero installs.**

<br>

[![Launch Nifffler Workbench](https://img.shields.io/badge/▶_CLICK_TO_LAUNCH-Nifffler_Migration_Workbench-1D595C?style=for-the-badge)](https://itstechnicallymagic.github.io/nifffler/)

👉 **[Open Nifffler Migration Workbench in Browser →](https://itstechnicallymagic.github.io/nifffler/)**

</div>

---
## Try the Interactive Demo

Want to explore Nifffler before connecting a real Power BI project? **Demo Mode** is built right into the app. Launch the link above and click **✨ Demo Mode** in the top bar.

* Walk through the full 6-step workflow end to end with **no `.pbix` or `.pbip` files required**.
* Test both **Report + Semantic Model** and **Report Only** scopes, plus **Synapse → Synapse** and **Synapse → Databricks** paths.
* Try out the **SQL Helper**, **Mapping Studio** (with sample SQL paste), drag-and-drop column alignment in **Validate**, **Excel-style multi-select filters** in the log viewers, and **Light / Dark Mode**.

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
flowchart LR
    A["Step 1: Setup<br>Folder & Scope"] --> B{"Scope"}
    B -->|Report + Semantic Model| C["Step 2: Evaluate<br>Discover Sources"]
    C --> D["Step 3: Mapping<br>SQL & Studio"]
    D --> E["Step 4: Validate<br>Align & Types"]
    E --> F["Step 5: Review<br>Dry-Run Logs"]
    F --> G["Step 6: Migrate<br>Backup & Apply"]
    B -->|Report Only| G
    G --> H["Done!<br>Final Log"]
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

---

## License & Copyright

**Copyright © 2026 Sanjana Putchala. All Rights Reserved.**

This repository and its contents are the sole intellectual property of the author. 

* **Personal & Educational Use:** Individuals are granted limited permission to view, download, and run this code strictly for personal learning, evaluation, or non-commercial experimentation.
* **No Commercial Use, Distribution, or Resale:** You may **not** sell, sublicense, redistribute, host publicly as your own, or use any part of this code for commercial, business, or organizational purposes without prior written permission from the copyright holder.

For commercial licensing or organizational use inquiries, please contact [[Sanjana Putchala]](https://www.linkedin.com/in/sanjanaputchala/).

