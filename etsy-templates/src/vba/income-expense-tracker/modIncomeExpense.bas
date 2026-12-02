Attribute VB_Name = "modIncomeExpense"
Option Explicit

' ============================================================================
' Income & Expense Tracker macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Add Transaction: copies the quick-entry panel into the next empty row.
Public Sub AddTransaction()
    Dim d As Variant, cat As String, amt As Variant, r As Long
    d = N("tx_inDate").Value
    cat = CStr(N("tx_inCat").Value)
    amt = N("tx_inAmt").Value
    If Not IsDate(d) Then Notify "Enter a date.", True: Exit Sub
    If Application.WorksheetFunction.CountIf(N("cat_Names"), cat) = 0 Or Len(cat) = 0 Then
        Notify "Pick a category from the list (add new ones in Settings).", True: Exit Sub
    End If
    If Not IsNumeric(amt) Or Len(CStr(amt)) = 0 Then Notify "Enter an amount.", True: Exit Sub
    If amt <= 0 Then Notify "Enter a positive amount (the category decides income or expense).", True: Exit Sub
    If Year(d) <> N("ie_Year").Value Then
        If Not Confirm("This date is not in " & N("ie_Year").Value & ". Add it anyway?") Then Exit Sub
    End If
    r = AppendRow("tx_Data", Array(CDate(d), N("tx_inDesc").Value, cat, CDbl(amt), _
        N("tx_inAcct").Value, N("tx_inRcpt").Value, N("tx_inNotes").Value))
    If r = 0 Then Notify "The transaction list is full.", True: Exit Sub
    UnprotectSheet N("tx_Data").Worksheet
    N("tx_inDesc").ClearContents
    N("tx_inCat").ClearContents
    N("tx_inAmt").ClearContents
    N("tx_inNotes").ClearContents
    ProtectSheet N("tx_Data").Worksheet
    SafeSelect N("tx_inDesc")
End Sub

Public Sub ExportPL()
    ExportReport "P&L", "Profit and Loss " & N("ie_Year").Value & ".pdf"
End Sub

' Start New Year: archive copy, clear transactions, next year.
Public Sub StartNewYear()
    Dim yr As Long, p As String
    yr = N("ie_Year").Value
    If Not Confirm("Start " & (yr + 1) & "?" & vbCrLf & _
        "An archive copy of " & yr & " is saved first, then the transactions are cleared." & _
        vbCrLf & "Categories and accounts are kept.") Then Exit Sub
    p = PickSavePath("Income and Expenses " & yr & " (archive).xlsm", _
                     "Excel Macro-Enabled Workbook (*.xlsm), *.xlsm")
    If Len(p) = 0 Then
        If Not Confirm("No archive copy was saved. Continue anyway?") Then Exit Sub
    Else
        ThisWorkbook.SaveCopyAs p
    End If
    UnprotectSheet N("tx_Data").Worksheet
    N("tx_Data").ClearContents
    ProtectSheet N("tx_Data").Worksheet
    UnprotectSheet N("ie_Year").Worksheet
    N("ie_Year").Value = yr + 1
    ProtectSheet N("ie_Year").Worksheet
    Notify "Ready for " & (yr + 1) & "."
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example transactions? Categories are kept. This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Review your categories in Settings, then add transactions."
End Sub
