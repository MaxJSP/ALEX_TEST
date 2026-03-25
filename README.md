# 📊 Risk Aggregation Tool – 12-Month Rolling Window

A lightweight Python desktop app that scans monthly Excel files and adds a **HIGHER_LEVEL_RISK_12M** column to each one, reflecting the highest risk level seen for each account over the past 12 months.

---

## What It Does

For every account in your monthly Excel files, the tool looks back over the last 12 months and keeps the **highest** risk level seen.

**Example:**

| Month | Account | Risk |
|-------|---------|------|
| January 2026 | A123 | LOW |
| March 2026 | A123 | HIGH |
| **Result** | **A123** | **HIGH** ← worst case wins |

A new column `HIGHER_LEVEL_RISK_12M` is added to each file.

---

## Requirements

- **Python 3.8+** → [Download at python.org](https://www.python.org/downloads/) *(tick "Add Python to PATH" during install)*

All other dependencies (`pandas`, `openpyxl`, `customtkinter`, `rich`, `python-dateutil`) are **installed automatically** on first run.

---

## How to Run

### GUI mode (default)
Double-click `aggregate_risk_12m.py` (or right-click → *Open with Python*).

A window opens. Fill in:

| Field | Description |
|-------|-------------|
| **Input folder** | Folder containing your monthly Excel files (sub-folders are scanned automatically) |
| **Output folder** | Where to save updated files. Leave **empty** to overwrite originals in-place |
| **Rolling window** | Number of past months to include (default: 12) |

Click **▶ Run** and watch the log.

### Command-line mode (no window)

```bash
python aggregate_risk_12m.py --no-gui
python aggregate_risk_12m.py --no-gui -i "C:\Data\CPTTRANS"
python aggregate_risk_12m.py --no-gui -i "C:\Data\CPTTRANS" -o "C:\Data\Output"
python aggregate_risk_12m.py --no-gui --months 6
```

---

## Build a Standalone Windows .exe

Double-click **`build_exe.bat`**.  
This uses PyInstaller to create `RiskAggregationTool.exe` on your Desktop — no Python required to run it.

---

## Reading the Log

| Colour | Meaning |
|--------|---------|
| 🟢 Teal | Success |
| 🟡 Yellow | Warning (file skipped, duplicate, etc.) |
| 🔴 Red | Error (file could not be read) |

The status bar at the bottom shows the final result:
- `✓ Completed successfully` – everything went fine
- `⚠ Finished with errors` – check the red lines in the log

---

## Supported File Name Patterns

The tool automatically recognises:

```
file_2026_02.xlsx
FIN - T - 01.2025.xlsx
FIN - T - 01.2025 REVU.xlsx
FIN - T -XXX_ up_02.xlsx   ← year is read from the parent folder name
```

---

## What Gets Skipped

- Files with no `Account ID` or `RISK_IND` column
- Temporary Excel files (starting with `~$`)
- Files outside the rolling window
- A month where two files exist with mismatched columns (conflict)

---

## License

MIT
