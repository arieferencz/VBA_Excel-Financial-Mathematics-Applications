'==============================================================================
' MODULE: modFutureValue
' TOPIC:  Financial Mathematics - Time Value of Money - Future Value (FV)
' FILE:   Future_Value_Single_$100_Deposit.xlsx / .xlsm
'==============================================================================
'
' a) DEFINITION
' --------------
' Future Value (FV) is the value at a future date of a payment or payments
' made before this future date. The FV includes the interest earned on the
' payments.
' The FV of $X deposited today in an account paying r% interest annually and
' left in the account for n years is:
'
'       FV = X * (1 + r) ^ n
'
' b) EXAMPLE
' ----------
' Initial deposit (X)      = $100
' Interest rate (r)        = 6%
' Number of years (n)      = 2
' Account balance = B2*(1+B3)^B4 = 100*(1+0.06)^2 = $112.36
'
' The workbook table (rows 9 to 29) shows how the FV grows year by year, from
' Year 0 (=$100.00, no interest yet) through Year 20 (=$320.71).
'
' c) INTERPRETATION
' ------------------
' $106.00  -> FV after ONE year of the initial $100 deposit at 6% annual interest.
' $112.36  -> FV after TWO years of the initial $100 deposit at 6% annual interest.
' In general, each additional year compounds the previous balance by (1 + r),
' so the growth accelerates over time (compound interest, not simple interest).
'
'==============================================================================
' d) VBA CODE
'==============================================================================
'
' d.1) SYNTAX USED IN THIS MACRO
' --------------------------------
' - Worksheet references:      Sheets("FV_Single-$100-Deposit").Range("B3")
' - Reading/writing cell values: Range("B3").Value
' - Arithmetic operator:        ^  (exponentiation, used for (1+r)^n)
' - Cell locking with $ in formulas: $B$2, $B$3 (absolute references so the
'   formula copies correctly down every row of the table)
' - Application.Calculate:      forces Excel to recompute the table after a
'   spin button changes an input
' - ControlFormat.Value:        reads the current position of a Forms Spin
'   Button (a whole-number counter, not the % or year value itself)
' - Application.Caller:         inside a macro assigned to a Forms control,
'   returns the name of the control that triggered the macro
'
' d.2) SUMMARY OF STEPS TO BUILD THIS MACRO
' --------------------------------------------
' 1. Build the input cells (B2 initial deposit, B3 interest rate, B4 years)
'    and the FV formulas (B6 and the B9:B29 table) using normal Excel
'    formulas - no VBA is required for the table itself.
' 2. Open the VBA editor (Alt+F11), insert a Standard Module by right-clicking on
'    VBA Project "Future_Value_Single_$100_Deposit", and paste this code (modFutureValue).
' 3. Enable the Developer tab (File > Options > Customize Ribbon > check
'    "Developer").
' 4. Insert TWO Forms "Spin Button" controls (Developer > Insert > Form
'    Controls > Spin Button):
'       - Spin Button #1: controls the interest rate (B3), in 1% steps
'       - Spin Button #2: controls the number of years (B4), in 1-year steps
' 5. Right-click each Spin Button > Format Control > Control tab, and set:
'       - Spin Button #1:  Min=0, Max=100, Increment=1, Cell link=$H$3
'       - Spin Button #2:  Min=0, Max=50,  Increment=1, Cell link=$H$4
'    (H3/H4 are hidden helper cells that store a whole-number counter,
'    because native Spin Buttons cannot store % or decimal values directly.)
' 6. Right-click each Spin Button > Assign Macro, and link:
'       - Spin Button #1 -> UpdateInterestRate
'       - Spin Button #2 -> UpdateYears
' 7. Save the file as Macro-Enabled Workbook (.xlsm).
'
' d.3) EXPLANATION OF EACH STEP (see inline comments below)
'==============================================================================

Option Explicit

' Worksheet-level constants: change here if you rename the sheet/cells
Private Const SHEET_NAME As String = "FV_Single-$100-Deposit"
Private Const CELL_RATE As String = "B3"      ' Interest rate input cell
Private Const CELL_YEARS As String = "B4"     ' Number of years input cell
Private Const HELPER_RATE As String = "H3"    ' Hidden spin-button counter (rate, in whole %)
Private Const HELPER_YEARS As String = "H4"   ' Hidden spin-button counter (years)

'------------------------------------------------------------------------------
' Sub: UpdateInterestRate
' Assigned to the Interest Rate Spin Button.
' Reads the whole-number counter the Spin Button just wrote to H3 (e.g. 6, 7, 8),
' converts it to a percentage (divide by 100), and writes it into B3 in
' 1% increments, then forces the FV table to recalculate.
'------------------------------------------------------------------------------
Sub UpdateInterestRate()

    Dim ws As Worksheet
    Dim spinCounter As Long

    ' Step 1: point to the worksheet that holds the model
    Set ws = ThisWorkbook.Sheets(SHEET_NAME)

    ' Step 2: read the current position of the Spin Button (a whole number,
    ' already updated by Excel because it is linked to the helper cell)
    spinCounter = ws.Range(HELPER_RATE).Value

    ' Step 3: convert the whole-number counter into a 1%-increment rate
    ' and write it into the real interest-rate input cell (B3)
    ws.Range(CELL_RATE).Value = spinCounter / 100

    ' Step 4: force Excel to recalculate the FV table (B6 and B9:B29)
    ' immediately, so the change is visible without waiting for auto-calc
    Application.Calculate

End Sub

'------------------------------------------------------------------------------
' Sub: UpdateYears
' Assigned to the Number of Years Spin Button.
' Reads the whole-number counter from H4 and writes it directly into B4
' (years are already whole numbers, so no conversion is needed), then
' forces the FV table to recalculate.
'------------------------------------------------------------------------------
Sub UpdateYears()

    Dim ws As Worksheet
    Dim spinCounter As Long

    ' Step 1: point to the worksheet that holds the model
    Set ws = ThisWorkbook.Sheets(SHEET_NAME)

    ' Step 2: read the current position of the Spin Button
    spinCounter = ws.Range(HELPER_YEARS).Value

    ' Step 3: write the counter straight into the Number of Years input cell (B4)
    ws.Range(CELL_YEARS).Value = spinCounter

    ' Step 4: force Excel to recalculate the FV table
    Application.Calculate

End Sub

'------------------------------------------------------------------------------
' Sub: InitializeSpinButtons
' Optional helper: run this ONCE (F5 in the VBA editor) after you insert the
' spin buttons, so the hidden helper cells start in sync with B3 and B4.
' On Error GoTo protects against the macro failing if the sheet name or
' helper cells do not exist yet (e.g. before the spin buttons are inserted).
'------------------------------------------------------------------------------
Sub InitializeSpinButtons()

    Dim ws As Worksheet

    On Error GoTo InitError

    Set ws = ThisWorkbook.Sheets(SHEET_NAME)

    ' Sync the helper counters with the current values already in B3 and B4
    ws.Range(HELPER_RATE).Value = ws.Range(CELL_RATE).Value * 100   ' e.g. 0.06 -> 6
    ws.Range(HELPER_YEARS).Value = ws.Range(CELL_YEARS).Value       ' e.g. 2 -> 2

    MsgBox "Spin buttons initialized: rate=" & ws.Range(CELL_RATE).Value * 100 & _
           "%, years=" & ws.Range(CELL_YEARS).Value, vbInformation, "modFutureValue"

    Exit Sub

InitError:
    MsgBox "Could not initialize spin buttons. Check that the sheet is named '" & _
           SHEET_NAME & "' and that cells " & HELPER_RATE & " and " & HELPER_YEARS & _
           " exist.", vbExclamation, "modFutureValue"

End Sub
