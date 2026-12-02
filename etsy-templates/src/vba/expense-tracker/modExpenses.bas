Attribute VB_Name = "modExpenses"
Option Explicit

' ============================================================================
' Expense Tracker macros. Uses helpers from modCommon.
' ============================================================================

' Add Expense: copies the quick-entry panel into the next empty row.
Public Sub AddExpense()
    Dim d As Variant, cat As String, amt As Variant, r As Long
    d = N("ex_inDate").Value
    cat = CStr(N("ex_inCat").Value)
    amt = N("ex_inAmt").Value
    If Not IsDate(d) Then Notify "Enter a date.", True: Exit Sub
    If Len(cat) = 0 Or Application.WorksheetFunction.CountIf(N("ex_Cats"), cat) = 0 Then
        Notify "Pick a category from the list.", True: Exit Sub
    End If
    If Not IsNumeric(amt) Or Len(CStr(amt)) = 0 Then Notify "Enter the amount.", True: Exit Sub
    If amt <= 0 Then Notify "Enter a positive amount.", True: Exit Sub
    r = AppendRow("ex_Data", Array(CDate(d), N("ex_inDesc").Value, cat, CDbl(amt), _
        N("ex_inMethod").Value, N("ex_inNote").Value))
    If r = 0 Then Notify "The expense list is full.", True: Exit Sub
    UnprotectSheet N("ex_Data").Worksheet
    N("ex_inDesc").ClearContents
    N("ex_inCat").ClearContents
    N("ex_inAmt").ClearContents
    N("ex_inNote").ClearContents
    ProtectSheet N("ex_Data").Worksheet
    SafeSelect N("ex_inDesc")
End Sub

Public Sub ExportMonth()
    ExportReport "Month View", "Expenses " & N("mv_Month").Value & " " & N("ex_Year").Value & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example expenses? Categories are kept. This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example expenses removed. Add your first expense with the quick-entry panel."
End Sub
