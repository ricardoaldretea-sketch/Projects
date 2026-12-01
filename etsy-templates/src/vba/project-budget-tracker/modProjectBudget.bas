Attribute VB_Name = "modProjectBudget"
Option Explicit

' ============================================================================
' Project Budget vs Actual macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Close Month: saves the status-month totals to History.
Public Sub CloseMonth()
    Dim k As Long, monthDate As Date, r As Long
    Application.Calculate
    k = N("bva_StatusNo").Value
    If k = 0 Then Notify "There are no actuals yet. Enter spending on the Actuals sheet.", True: Exit Sub
    monthDate = DateSerial(Year(N("bva_Start").Value), Month(N("bva_Start").Value) + k - 1, 1)
    If Application.WorksheetFunction.CountIf(N("hist_Data").Columns(2), monthDate) > 0 Then
        If Not Confirm(Format(monthDate, "mmmm yyyy") & " is already in History. Save again?") Then Exit Sub
    End If
    r = AppendRow("hist_Data", Array(Date, monthDate, N("sum_Budget").Value, N("sum_BTD").Value, _
        N("sum_ATD").Value, N("sum_VTD").Value, N("sum_FAC").Value, N("sum_VAC").Value, ""))
    If r = 0 Then Notify "History is full.", True: Exit Sub
    Notify Format(monthDate, "mmmm yyyy") & " saved to History."
End Sub

Public Sub ExportBudgetReport()
    ExportReport "Dashboard", N("bva_Project").Value & " - Budget Report " & _
                 Format(Date, "yyyy-mm-dd") & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example budget, actuals and history?" & vbCrLf & _
                   "This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Start with your categories on the Budget sheet."
End Sub
