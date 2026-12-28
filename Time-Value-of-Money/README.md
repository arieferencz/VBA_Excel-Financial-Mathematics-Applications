# VBA Excel — Time Value of Money

This repository shows us how we can utilize macros in Excel for application in finance and investments, organized into topic folders.

Each topic has 2 files, one for the VBA code and one for the final Excel spreadsheet.

- VBA code file, includes:
  - definition of the financial concept
  - formula or function used for the calculation
  - an example with a calculation
  - interpretation of the results
  - detailed list of the syntax used to build the macro
  - summary of steps required to build the macro
  - explanation for the code of each step
- Excel spreadsheet:
  - includes the output of the macro
  - list of parameters and its values used for the calculation

**NOTE:**
To resolve Excel's message "SECURITY RISK: Microsoft has blocked macros from running because the source of this file is untrusted", see the below options: 
  1) Close the workbook, right-click the file in **Windows File Explorer**, select **Properties**, check **Unblock** under **Security** on the **General** tab, and click **OK**.
  2) (**Trusted Locations**) Move the workbook into a dedicated folder, then in Excel go to **File** > **Options** > **Trust Center** > **Trust Center Settings** > **Trusted Locations** and add that folder (optionally including subfolders).
     
  4) Trust Center Macro Settings: Only adjust File > Options > Trust Center > Trust Center Settings > Macro Settings as a last resort. On [Microsoft Q&A] (https://learn.microsoft.com/en-us/answers/questions/5285381/how-do-i-unblock-macros-that-are-blocked-because-t) (see link below), commenters had mixed opinions: one suggested Enable all macros, while another strongly recommended keeping Disable all macros with notification for everyday safety.
    - (https://learn.microsoft.com/en-us/answers/questions/5285381/how-do-i-unblock-macros-that-are-blocked-because-t)

---

## 📋 Table of contents

- [Folder 1 — Time Value of Money](#folder-1--dates)

---

## 📁 Folder 1 — Future Value

| # | Topic | File | Description |
|---|---|---|---|
| 1 | [Calculating the Future Value for a single $100 deposit](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/modFutureValue) | VBA code | Uses the macros contained on module **modFutureValue** for this calculation |
| 1 | [Calculating the Future Value for a single $100 deposit](https://github.com/arieferencz/Financial-Mathematics-Applications-in-VBA/blob/main/Time-Value-of-Money/Future_Value_Single_%24100_Deposit.xlsx) | Excel Spreadsheet | Uses the formula **FV = X(1 + r)^n**, where r = annual interest rate, to calculate the future value of a single $100 deposit left in an account for n years |
| 2 | [Calculating the Future Value for a single $100 deposit at Three Different Interest Rates](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/modFV_ThreeRates) | VBA code | Uses the macros contained on module **modFV_ThreeRates** for this calculation |


---
