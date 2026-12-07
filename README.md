<div align="center">

<img src="logo.png" width="130" alt="GridForge Logo" />

# ⚡ GridForge

**Universal High-Speed Streaming Merger, Visual Filter Builder & `.XLSB` Exporter for Massive Excel Databases**

🌐 **English** | [Русский](README.ru.md) | [Türkçe](README.tr.md)

[![Build Status](https://shields.io)](../../actions)
[![Latest Release](https://shields.io)](../../releases/latest)
[![.NET 8.0](https://shields.io)](https://microsoft.com)
[![License: MIT](https://shields.io)](LICENSE)

*Bypass Excel's 1,048,576-row limit. Auto-detect column headers, pick filter values Excel-style, reshape columns, and consolidate multi-million-row `.xlsb` / `.xlsx` workbooks at 150,000+ rows/sec—with zero admin privileges.*

[📥 Download Program (Windows x64)](../../releases/latest) • [📖 Step-by-Step User Guide](#-step-by-step-user-guide-for-beginners) • [🌐 Bilingual UI](#-bilingual-interface-en--ru)

</div>

---

## 📋 Overview

**GridForge** is a universal, zero-install Windows desktop utility built for engineers, project controls specialists, and data analysts working with massive multi-workbook Excel databases (`.xlsb`, `.xlsx`, `.xlsm`).

Instead of rigid hardcoded scripts or slow PowerQuery workflows that crash on large datasets, GridForge automatically inspects your workbook structure upon file selection—letting you **visually check which columns to keep**, **scan any column for unique values to include or exclude**, and **stream millions of rows into compact binary `.xlsb` workbooks** with automatic sheet splitting.

<div align="center">
  <img src="screenshots/main_en.png" alt="GridForge English Interface" width="780" />
</div>

---

## 📖 Step-by-Step User Guide (For Beginners)

Follow these 7 simple steps from downloading the program to getting your final merged Excel file. No installation or administrator rights are required.

### Step 1: Download and Launch the Program
1. Look at the right side of this GitHub page and click on **[Releases](../../releases/latest)** (or click **[Download Program](../../releases/latest)** above).
2. Click on **`GridForge-Windows-x64.zip`** to download the archive to your computer.
3. Right-click the downloaded ZIP file and choose **Extract All...** (extract it to your Desktop or any folder).
4. Open the extracted folder and double-click **`GridForge.exe`** (the dark icon with the green beam).
5. *(Optional)* If you prefer Russian language, click the **`EN / RU`** button in the top-right corner of the program window.

---

### Step 2: Select Your Excel Files
In section **1. Source Workbooks** at the top of the window, do any of the following:
* **Method A (Drag & Drop):** Highlight your Excel files (`.xlsb`, `.xlsx`, `.xlsm`) in Windows Explorer and drag them directly onto the GridForge window.
* **Method B (Select Files):** Click the dark blue **`Select Files...`** button, hold `Ctrl` to select multiple files, and click **Open**.
* **Method C (Select Folder):** Click **`Select Folder...`** to automatically load all Excel files from a specific folder.

> **What happens next?** GridForge automatically reads the first file and loads all sheet names and column headers into the interface.

---

### Step 3: Check Sheet & Split Settings
In section **2. Sheet & Split Settings**:
1. **Sheet (`Sheet (blank=all)`):** Select the worksheet name you want to merge from the dropdown list (for example, `SteelStructureDATA`). Leave it blank if you want to merge every sheet in the files.
2. **Header Row (`Header Row`):** Set the row number where your column titles are located (default is **`4`**). All rows above and including this row will be treated as the frozen header.
3. **Max Rows/Sheet (`Max Rows/Sheet`):** Leave at **`900,000`** (default). Since Excel crashes above 1,048,576 rows, GridForge will automatically create a new tab (`SheetName_1`, `SheetName_2`, etc.) every 900,000 rows.
4. **`+ Source File` checkbox:** Check this box if you want GridForge to add an extra column at the end showing which file each row came from.

---

### Step 4: Choose Which Columns to Keep (Left Panel)
Look at section **3A. Columns to Keep** on the left:
* You will see a checklist of every column found in your file (e.g., `[A] TITUL`, `[L] COMPONENT TAG`, `[V] DESCRIPTION`).
* By default, **all columns are checked**.
* Simply **uncheck** any columns you do not need in your final file (removing unused columns makes the final file much smaller and faster).
* Use **`Select All`** or **`Unselect All`** buttons at the bottom if you only want to pick a few columns.

---

### Step 5: Filter Your Data (Right Panel)
Look at section **3B. Column Filter Rules** on the right. If you want to remove unwanted rows (like touch-up painting) or keep only specific items:

#### Easy Way (Excel-Style Checkboxes):
1. Click the wide blue button **`🔍 Scan Column & Pick Values to Include / Exclude...`**.
2. In the small popup window, pick the column you want to filter from the dropdown list and click **`Scan Column Values`**.
3. Wait 1–2 seconds while GridForge scans all files. A list of all unique values in that column will appear with checkboxes and row counts.
4. Use the search box at the top to find values quickly, and check the boxes next to the items you want to filter.
5. Click either:
   * Red button **`EXCLUDE Checked`** — to delete all rows containing the checked values.
   * Green button **`INCLUDE Only Checked`** — to keep *only* the rows containing the checked values and delete everything else.
6. The rules will automatically appear in the table! Repeat this for any other columns if needed.

#### Manual Way (Custom Text Rules):
* Click **`+ Add Rule`** at the bottom to add a blank row, pick a **Column**, choose an **Operator** (`ExcludeContains`, `IncludeStartsWith`, `NotEmpty`, `IsEmpty`, etc.), and type your filter text.
* To delete a rule, click on it and press **`- Remove`** (or **`Clear`** to wipe all rules).

---

### Step 6: Save Your Settings for Next Time (Optional)
* If you use the same column selection and filters regularly, click **`Save Preset`** and save a `.json` file on your PC.
* Next time you open GridForge, just click **`Load Preset`** to restore all your checkboxes and filters in 1 second.

---

### Step 7: Run and Get Your Merged File
1. At the bottom left, choose your output format:
   * **`.XLSB (Binary / Fast)`** *(Recommended)* — creates a compact, fast binary Excel workbook.
   * **`.XLSX (Standard)`** — creates a standard Excel workbook.
2. Keep **`Open output workbook after completion`** checked if you want Excel to open the file automatically when finished.
3. Click the big green **`MERGE & EXPORT WORKBOOK`** button.
4. Watch the progress bar and live `rows/sec` speed counter. When finished, your new file (`GridForge_Export_YYYY-MM-DD_HH-MM.xlsb`) will be saved in the **exact same folder as your source files**.

---

## ✨ Key Technical Features

* ⚡ **1 MB Buffered Streaming Engine:** Reads multi-gigabyte `.xlsb` and `.xlsx` spreadsheets sequentially without loading entire files into RAM.
* 📄 **Smart Auto-Sheet Splitting:** Duplicates frozen headers onto every new worksheet when splitting files larger than 900,000 rows.
* 📦 **Zero-Install Portable Architecture:** Self-contained `.NET 8` Windows build—runs from any folder or USB drive without administrator permissions.
* 🌐 **Bilingual Interface (`EN` / `RU`):** Instant one-click language switching between English and Russian.

---

## 🛠️ Building from Source

Every push to `main` triggers **GitHub Actions** (`.github/workflows/build.yml`) to generate the multi-size `app.ico` icon from `logo.png` and publish a portable Windows x64 release.

To build locally with **.NET 8 SDK**:

```bash
git clone https://github.com
cd GridForge
dotnet publish GridForge.csproj -c Release -r win-x64 --self-contained true -p:PublishSingleFile=false -o ./publish
```

---

## 📄 License

Distributed under the **MIT License**. See [`LICENSE`](LICENSE) for more information.
