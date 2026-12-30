# VBA Excel — Financial Applications

This repository shows us how we can utilize macros in Excel for application in finance and investments, organized into topic folders.

Each topic has 2 files, one for the VBA code and one for the final Excel spreadsheet.

- **VBA code** file, includes:
  - definition of the financial concept
  - formula or function used for the calculation
  - an example with a calculation
  - interpretation of the results
  - detailed list of the syntax used to build the macro
  - summary of steps required to build the macro
  - explanation for the code of each step
- **Excel spreadsheet:**
  - includes the output of the macro

**NOTE:**
To resolve Excel's message "SECURITY RISK: Microsoft has blocked macros from running because the source of this file is untrusted", see the below options: 
  1) Close the workbook, right-click the file in **Windows File Explorer**, select **Properties**, check **Unblock** under **Security** on the **General** tab, and click **OK**.
  2) **Trusted Locations:** Move the workbook into a dedicated folder, then in Excel go to **File** > **Options** > **Trust Center** > **Trust Center Settings** > **Trusted Locations** and add that folder (optionally including subfolders).     
  3) **Trust Center Macro Settings:** Only adjust **File** > **Options** > **Trust Center** > **Trust Center Settings** > **Macro Settings** as a last resort.

---

## 📋 Table of contents

- [Folder 1 — Time Value of Money](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/tree/main/Time-Value-of-Money)
- [Folder 2 — Applications of Time Value of Money]
- [Folder 3 — Capital Budgeting]

---

## 📁 Folder 1 — Time Value of Money

| # | Topic | File Type |
|---|---|---|
| 1 | [Calculating the Future Value for a single $100 deposit at Three Different Interest Rates](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/1_modFV_ThreeRates) | VBA code |
| 1 | [Calculating the Future Value for a single $100 deposit at Three Different Interest Rates](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/1_FV_Three_Rates.xlsm) | Excel Spreadsheet |
| 2 | [Calculating the future value (FV) of two series of ten annual $100 deposits with different timing for the deposits](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/2_modFV_TimingOfDeposits) | VBA code |
| 2 | [Calculating the future value (FV) of two series of ten annual $100 deposits with different timing for the deposits](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/FV_TimingOfDeposits.xlsm) | Excel Spreadsheet |
| 3 | [Calculating the present value (PV) of $100 to be received in 3 years' time at Different Interest Rates](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/3_modPV_DiscountRateVaries) | VBA code |
| 3 | [Calculating the present value (PV) of $100 to be received in 3 years' time at Different Interest Rates](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/3_PV_DiscountRateVaries.xlsm) | Excel Spreadsheet |
| 4 | [Calculate the present value (PV) of a 5-year annuity of equal payments, using 3 methods (sum of discounted payments, Excel PV function, Excel NPV function)](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/4_modPV_Annuity_ThreeMethods) | VBA code |
| 4 | [Calculate the present value (PV) of a 5-year annuity of equal payments, using 3 methods (sum of discounted payments, Excel PV function, Excel NPV function)](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/4_PV_Annuity_ThreeMethods.xlsm) | Excel Spreadsheet |
| 5 | [Calculate the present value (PV) of a 5-year annuity of unequal payments, using 2 methods (sum of discounted payments, Excel NPV function)](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/5_modPV_Series_UnequalPayments) | VBA code |
| 5 | [Calculate the present value (PV) of a 5-year annuity of unequal payments, using 2 methods (sum of discounted payments, Excel NPV function)](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/5_PV_Series_UnequalPayments.xlsm) | Excel Spreadsheet |
| 6 | [Calculating the Net Present Value (NPV) of an investment, the Discount Rate that makes the NPV = 0, and the IRR that makes the NPV = 0 using the Bisection Method](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/6_modNPV_vs_DiscountRate_vs_IRR) | VBA code | 
| 6 | [Calculating the Net Present Value (NPV) of an investment, the Discount Rate that makes the NPV = 0, and the IRR that makes the NPV = 0 using the Bisection Method](https://github.com/arieferencz/VBA_Excel-Financial-Mathematics-Applications/blob/main/Time-Value-of-Money/6_NPV_vs_DiscountRate_vs_IRR.xlsm) | Excel Spreadsheet |

---

