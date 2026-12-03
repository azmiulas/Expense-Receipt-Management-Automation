# 📊 Excel Receipt / Invoice Tracking & VAT Automation (VBA)

This project is an **Excel VBA (Macro)** automation tool designed to speed up monthly receipt, invoice, and expense data entry in Excel, minimize human entry errors, and dynamically manage table layout and focus.

## ✨ Features

* **📅 Smart Date Auto-Completion:** When you enter only the day number (e.g., `15`) into the `TARİH` (Date) column, the macro automatically detects the month and year from the Excel workbook's filename (e.g., `KASIM 2026.xlsm`) and formats it as `15112026`. If no date is found in the filename, it falls back to the current system month and year.
* **🏢 Turkish Character-Aware Company Auto-Complete:** Typing at least 2 characters in the `İŞLETME` (Business/Vendor) column searches both a predefined vendor list and previously entered rows, automatically completing the name with full Turkish uppercase character support (`İ, I, Ğ, Ü, Ş, Ö, Ç`).
* **➕ Automatic Row Insertion & Formatting:** Entering a value into any of the VAT columns (`1 KDV`, `10 KDV`, `20 KDV`) on the bottom row of the table automatically:
  * Inserts a new row directly below.
  * Copies cell formatting and `VERGİSİZ` (Tax-Excluded Amount) formulas to the new row, updating borders (dashed line for the completed row, solid line for the new active bottom row).
  * Moves the cursor directly to the `TARİH` cell of the newly created row.
* **🧮 Dynamic Total Recalculation:** Automatically updates `=SUM(...)` formulas in the `TOPLAM` (Total) row across all amount and VAT columns whenever data is modified or new rows are added.
* **🎯 Active Row Highlighting (Focus Mode):** Highlights the currently selected row within the data table in soft blue (`RGB(221, 235, 247)`) for easier visual tracking, automatically clearing highlights when switching sheets or closing the workbook.
* **🖥️ Distraction-Free Focused View:** Hides unused rows and columns outside the main table boundaries and disables gridlines upon opening the workbook or switching worksheets.
* **📖 Guide Sheet Protection:** Automatically detects worksheets containing `KILAVUZ`, `KLAVUZ`, or `KULLANIM` in their tab names and bypasses layout hiding and row highlighting macros on those sheets.

---

## 📋 Table Structure Requirements

For the macro to function properly, your worksheet must contain the following column headers (exact row and column positions are detected dynamically):

| Header Name | Description |
| :--- | :--- |
| `TARİH` | Starting column of the table. Data entries begin **2 rows below** the header row. |
| `İŞLETME` | Column where vendor/company names are entered. |
| `TOPLAM TUTAR` | Gross receipt/invoice total column. |
| `1 KDV` / `10 KDV` / `20 KDV` | VAT amount columns (triggers automatic new row insertion). |
| `VERGİSİZ` | Ending column of the table (contains the net/tax-excluded amount formula). |
| `TOPLAM` | Summary total row label located **2 rows below** the last data row. |

---

## 🚀 Installation

1. Open your Excel workbook and press **`Alt + F11`** to open the **VBA Editor (VBE)**.
2. In the **Project Explorer** pane on the left, double-click **`ThisWorkbook`** (or `BuÇalışmaKitabı` in Turkish Excel) under your workbook's project tree.
3. Copy the code from `ThisWorkbook.cls` in this repository (starting from `Option Explicit`, excluding the top `VERSION` and `Attribute` metadata lines) and paste it into the code window.
4. Save your workbook as a **Macro-Enabled Excel Workbook (`.xlsm`)**.
5. To get the most out of smart date completion, name your file using the `MONTH YEAR.xlsm` convention in Turkish (e.g., `ARALIK 2026.xlsm`).

---

## 🛠️ Customization

### Updating the Vendor List
You can add or edit predefined company names in the `firmaMetni` variable inside the `FirmaTamamla` function by separating each entry with a pipe (`|`) character:

```vb
firmaMetni = "COMPANY A|COMPANY B|COMPANY C"
```

---

## 📄 License

This project is open-source and free to use, modify, and distribute for personal or commercial purposes.
