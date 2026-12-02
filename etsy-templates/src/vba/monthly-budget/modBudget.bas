Attribute VB_Name = "modBudget"
Option Explicit

' ============================================================================
' Monthly Budget macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

Private Function EnglishMonth(ByVal m As Long) As String
    ' Fixed English names (MonthName() would follow the PC's language).
    EnglishMonth = Choose(m, "January", "February", "March", "April", "May", "June", _
        "July", "August", "September", "October", "November", "December")
End Function

' Add Transaction: copies the quick-entry panel into the next empty row.
Public Sub AddTransaction()
    Dim ws As Worksheet, r As Long
    Dim d As Variant, cat As String, amt As Variant

    Set ws = ThisWorkbook.Worksheets("Transactions")
    d = N("tx_inDate").Value
    cat = CStr(N("tx_inCat").Value)
    amt = N("tx_inAmt").Value

    If Not IsDate(d) Then Notify "Enter a date.", True: Exit Sub
    If Len(cat) = 0 Then Notify "Pick a category.", True: Exit Sub
    If Application.WorksheetFunction.CountIf(N("cat_Names"), cat) = 0 Then
        Notify "'" & cat & "' is not a category in Setup.", True: Exit Sub
    End If
    If Not IsNumeric(amt) Or Len(CStr(amt)) = 0 Then Notify "Enter an amount.", True: Exit Sub
    If amt <= 0 Then Notify "Enter a positive amount (the category decides income vs. expense).", True: Exit Sub
    If Year(d) <> N("bud_Year").Value Then
        If Not Confirm("This date is not in the budget year (" & N("bud_Year").Value & _
                       "). It will not show in the totals. Add it anyway?") Then Exit Sub
    End If

    r = NextEmptyRow(N("tx_Date"))
    If r = 0 Then Notify "The transaction list is full.", True: Exit Sub

    UnprotectSheet ws
    ws.Cells(r, N("tx_Date").Column).Value = CDate(d)
    ws.Cells(r, N("tx_Date").Column + 1).Value = N("tx_inDesc").Value
    ws.Cells(r, N("tx_Cat").Column).Value = cat
    ws.Cells(r, N("tx_Amt").Column).Value = CDbl(amt)
    ws.Cells(r, N("tx_Amt").Column + 1).Value = N("tx_inNotes").Value
    ' clear the panel but keep the date for the next entry
    N("tx_inDesc").ClearContents
    N("tx_inCat").ClearContents
    N("tx_inAmt").ClearContents
    N("tx_inNotes").ClearContents
    ProtectSheet ws
    SafeSelect N("tx_inDesc")
End Sub

' Start New Month: next month in Month View; copies the plan if next month is empty.
Public Sub StartNewMonth()
    Dim m As Long, plan As Range, copied As Boolean
    m = N("dash_MonthNo").Value
    If m >= 12 Then
        Notify "December is the last month of this budget. Use 'Start New Year'.", True
        Exit Sub
    End If
    Set plan = N("plan_Grid")
    If Application.WorksheetFunction.CountA(plan.Columns(m + 1)) = 0 Then
        UnprotectSheet plan.Worksheet
        plan.Columns(m + 1).Value = plan.Columns(m).Value
        ProtectSheet plan.Worksheet
        copied = True
    End If
    UnprotectSheet N("dash_Month").Worksheet
    N("dash_Month").Value = EnglishMonth(m + 1)
    ProtectSheet N("dash_Month").Worksheet
    GoToSheet "Month View"
    If copied Then
        Notify "Now showing " & EnglishMonth(m + 1) & ". Its plan was copied from " & _
               EnglishMonth(m) & "; adjust it in Monthly Plan if needed."
    End If
End Sub

' Start New Year: archive copy, carry December balances, clear transactions.
Public Sub StartNewYear()
    Dim yr As Long, p As String, i As Long
    Dim remDec As Variant, types As Variant, roll As Variant, catNames As Variant

    yr = N("bud_Year").Value
    If Not Confirm("Start " & (yr + 1) & "?" & vbCrLf & vbCrLf & _
        "1. You choose where to save an archive copy of the " & yr & " budget." & vbCrLf & _
        "2. December's remaining balances (Rollover = Yes) become Opening Balances." & vbCrLf & _
        "3. All transactions are cleared. Categories and the plan are kept.") Then Exit Sub

    p = PickSavePath("Budget " & yr & " (archive).xlsm", _
                     "Excel Macro-Enabled Workbook (*.xlsm), *.xlsm")
    If Len(p) = 0 Then
        If Not Confirm("No archive copy was saved. Continue anyway?") Then Exit Sub
    Else
        ThisWorkbook.SaveCopyAs p
    End If

    Application.Calculate
    remDec = N("bt_RemDec").Value       ' read BEFORE clearing transactions
    types = N("cat_Types").Value
    roll = N("cat_Roll").Value
    catNames = N("cat_Names").Value

    UnprotectSheet N("cat_Open").Worksheet
    For i = 1 To UBound(catNames, 1)
        If Len(CStr(catNames(i, 1))) > 0 And types(i, 1) <> "Income" And roll(i, 1) = "Yes" _
           And IsNumeric(remDec(i, 1)) Then
            N("cat_Open").Cells(i, 1).Value = Round(remDec(i, 1), 2)
        Else
            N("cat_Open").Cells(i, 1).ClearContents
        End If
    Next i
    N("bud_Year").Value = yr + 1
    ProtectSheet N("cat_Open").Worksheet

    UnprotectSheet N("tx_Data").Worksheet
    N("tx_Data").ClearContents
    ProtectSheet N("tx_Data").Worksheet

    UnprotectSheet N("dash_Month").Worksheet
    N("dash_Month").Value = "January"
    ProtectSheet N("dash_Month").Worksheet
    GoToSheet "Month View"
    Notify "Welcome to " & (yr + 1) & "! Balances were carried over and transactions cleared."
End Sub

' Removes the example transactions, plan amounts and opening balances.
Public Sub ClearSampleData()
    If Not Confirm("Delete the example transactions, plan amounts and opening balances?" & _
                   vbCrLf & "Your categories are kept. This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Review your categories in Setup, then fill the Monthly Plan."
End Sub
