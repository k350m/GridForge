<div align="center">

# ⚡ GridForge

**Universal High-Speed Streaming Merger, Visual Filter Builder & `.XLSB` Exporter for Massive Excel Databases**

[![Build Status](https://shields.io)](../../actions)
[![Latest Release](https://shields.io)](../../releases/latest)
[![.NET 8.0](https://shields.io)](https://microsoft.com)
[![License: MIT](https://shields.io)](LICENSE)

*Bypass Excel's 1,048,576-row limit. Auto-detect column headers, pick filter values Excel-style, reshape columns, and consolidate multi-million-row `.xlsb` / `.xlsx` workbooks at 150,000+ rows/sec—with zero admin privileges.*

[📥 Download Latest Release (Windows x64)](../../releases/latest) • [✨ What's New in v5.0](#-whats-new-in-v50) • [🚀 Quick Start](#-quick-start)

</div>

---

## 📋 Overview

**GridForge** is a universal, zero-install Windows desktop utility built for engineers, project controls specialists, and data analysts working with massive multi-workbook Excel databases (`.xlsb`, `.xlsx`, `.xlsm`).

Instead of rigid hardcoded scripts or slow PowerQuery workflows that crash on large datasets, GridForge automatically inspects your workbook structure upon file selection—letting you **visually check which columns to keep**, **scan any column for unique values to include or exclude**, and **stream millions of rows into compact binary `.xlsb` workbooks** with automatic sheet splitting.

---

## ✨ What's New in v5.0

* 🔍 **Automatic Column Header Detection:** Selecting or dropping files automatically reads sheet names and parses real column headers (e.g., `[V] DESCRIPTION EN/RU`, `[L] COMPONENT TAG`) from your configured header row.
* ☑️ **Visual Column Selector (`Columns to Keep`):** Check or uncheck exact column names in a dedicated checklist panel instead of typing column letters manually.
* 🎯 **Excel-Style Value Scanner (`ValuePickerDialog`):** Click **"Scan Column & Pick Values..."** to scan up to 5,000 unique values across all selected workbooks with row counts, search instantly, and check items to **Exclude** or **Include Only** in one click.
* ⚙️ **Advanced Rule Operators:** Combine visual value picks with custom text rules (`ExcludeEquals`, `ExcludeContains`, `ExcludeStartsWith`, `IncludeEquals`, `IncludeContains`, `IncludeStartsWith`, `NotEmpty`, `IsEmpty`).
* 💾 **Reusable JSON Presets:** Save complex column selections and filter rules to `.json` presets and reload them anytime for recurring workflows.
* 📄 **Smart Auto-Sheet Splitting:** Prevents Excel row-limit overflows by automatically spawning `SheetName_1`, `SheetName_2`, etc., whenever a sheet reaches your configured threshold (default: **900,000 rows**), replicating frozen headers on every tab.
* 📦 **Native Binary `.XLSB` & `.XLSX` Export:** Converts consolidated outputs to lightweight binary `.xlsb` via background Excel COM automation (with automatic fallback to `.xlsx` if Office is not installed).
* 🌐 **Bilingual Interface (`EN` / `RU`):** Launches in **English** by default with an instant **`EN / RU`** toggle button for Russian localization.

---

## 🏗️ Data Processing Pipeline

```mermaid
flowchart LR
    A[Drag & Drop / Folder .xlsb .xlsx] -->|Auto-Scan| B[Detect Sheets & Column Headers]
    B -->|Checklist UI| C[Select Columns to Keep]
    C -->|Value Scanner & Rules| D{Passes Filter Rules?}
    D -->|No| E[Discard Row]
    D -->|Yes| F[Buffer 15k Rows]
    F -->|Threshold e.g. 900k| G[Auto-Split Worksheet]
    G -->|Background COM| H[Binary .XLSB / .XLSX]
```

---

## 🚀 Quick Start

1. Navigate to the **[Releases](../../releases/latest)** section on the right side of this repository.
2. Download **`GridForge-Windows-x64.zip`**.
3. Extract the archive to any folder *(no administrator rights or installation required)*.
4. Launch **`GridForge.exe`**.
5. **Select Files, Select Folder, or Drag & Drop** your Excel workbooks onto the window.
6. *(Optional)* Uncheck unwanted columns in the **Columns to Keep** panel on the left.
7. Click **`🔍 Scan Column & Pick Values to Include / Exclude...`** to pick values from any column, or add custom rules manually.
8. Click **`MERGE & EXPORT WORKBOOK`** — the output file is saved in your source directory and opens automatically.

---

## 🛠️ Building from Source

Every push to `main` triggers **GitHub Actions** (`.github/workflows/build.yml`) to compile and publish a self-contained portable Windows x64 release.

To build locally using the **.NET 8 SDK**:

```bash
git clone https://github.com
cd GridForge
dotnet publish GridForge.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=false -o ./publish
```

---

## 📄 License

Distributed under the **MIT License**. See [`LICENSE`](LICENSE) for more information.
