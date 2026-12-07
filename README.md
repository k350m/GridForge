<div align="center">

# ⚡ GridForge

**Universal High-Speed Streaming Merger, Dynamic Filter Engine & `.XLSB` Exporter for Massive Excel Databases**

[![Build Status](https://shields.io)](../../actions)
[![Latest Release](https://shields.io)](../../releases/latest)
[![.NET 8.0](https://shields.io)](https://microsoft.com)
[![License: MIT](https://shields.io)](LICENSE)

*Bypass Excel's 1,048,576-row ceiling. Stream, filter, reshape, and consolidate multi-million-row `.xlsb` and `.xlsx` workbooks at 150,000+ rows/sec—with zero admin privileges.*

[📥 Download Latest Release (Windows x64)](../../releases/latest) • [🎛️ Dynamic Filter Engine](#-dynamic-filter-engine) • [🚀 Quick Start](#-quick-start)

</div>

---

## 📋 Overview

**GridForge** is a universal, zero-install Windows desktop utility built for engineers, data analysts, and project controls teams dealing with massive multi-workbook Excel databases (`.xlsb`, `.xlsx`, `.xlsm`).

Instead of rigid hardcoded scripts or slow Excel PowerQuery pipelines that crash on large datasets, GridForge provides a **visual rule builder** and a **1 MB buffered streaming engine** that processes millions of rows with minimal RAM usage, automatically splits oversized outputs across multiple sheets, and exports directly to compact binary **`.xlsb`**.

---

## ✨ Key Capabilities

* 🚀 **High-Throughput Streaming Engine:** Reads binary `.xlsb` and XML `.xlsx` spreadsheets sequentially from disk with real-time `rows/sec` telemetry and instant cancellation support.
* 🎛️ **Dynamic Multi-Column Filter Builder:** Configure custom inclusion and exclusion rules on any column (`A`, `V`, `AG`, etc.) directly in the UI:
  * `ExcludeEquals` / `IncludeEquals` — exact case-insensitive match
  * `ExcludeContains` / `IncludeContains` — substring matching
  * `ExcludeStartsWith` / `IncludeStartsWith` — prefix matching
  * `NotEmpty` / `IsEmpty` — blank cell filtering
* 🎯 **Flexible Column Extraction & Lineage:** Export all columns or specify exact column letters and ranges (e.g., `A-D, L, S, T, W`), with an optional **`Source File`** traceability column appended automatically.
* 📄 **Smart Auto-Sheet Splitting:** Prevents Excel row-limit overflows by automatically spawning new sheets (`SheetName_1`, `SheetName_2`, ...) whenever a sheet reaches your configured threshold (default: **900,000 rows**), replicating frozen headers on every tab.
* 💾 **Reusable JSON Presets:** Save complex filter and column configurations to `.json` files and reload them in one click for recurring workflows (e.g., Structural Steel, Piping, Electrical, Instrumentation).
* 📦 **Native Binary `.XLSB` & `.XLSX` Export:** Converts consolidated outputs to lightweight binary `.xlsb` via background Excel COM automation (with automatic fallback to `.xlsx` if Office is not installed).
* 🖱️ **Drag & Drop + Folder Batching:** Drop multiple files directly onto the window or select an entire directory at once.
* 🌐 **Bilingual UI (`EN` / `RU`):** English default interface with an instant **`EN / RU`** toggle button.

---

## 🏗️ Data Processing Pipeline

```mermaid
flowchart LR
    A[Drag & Drop / Folder .xlsb .xlsx] -->|1 MB Stream Buffer| B[Target Sheet Selector]
    B -->|Preserve Rows 1..N| C[Header Cache]
    C -->|Dynamic Rule Engine| D{Passes Include & Exclude Rules?}
    D -->|No| E[Discard Row]
    D -->|Yes| F[Extract Selected Columns]
    F -->|Threshold e.g. 900k| G[Auto-Split Worksheet]
    G -->|Background COM| H[Binary .XLSB / .XLSX]
```

---

## 🚀 Quick Start

1. Open the **[Releases](../../releases/latest)** page on the right side of this repository.
2. Download **`GridForge-Windows-x64.zip`**.
3. Extract the archive to any folder *(no administrator rights or installation required)*.
4. Launch **`GridForge.exe`**.
5. **Select or Drag & Drop** your source Excel files (sheet names are auto-detected from the first file).
6. Adjust your **Filter Rules**, **Columns**, or **Row Limit** (or load a saved `.json` preset), and click **`MERGE & EXPORT WORKBOOK`**.

---

## 🛠️ Building from Source

Every push to `main` triggers **GitHub Actions** (`.github/workflows/build.yml`) to compile and publish a self-contained portable Windows x64 release.

To build locally with **.NET 8 SDK**:

```bash
git clone https://github.com
cd GridForge
dotnet publish GridForge.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=false -o ./publish
```

---

## 📄 License

Distributed under the **MIT License**. See [`LICENSE`](LICENSE) for more information.
