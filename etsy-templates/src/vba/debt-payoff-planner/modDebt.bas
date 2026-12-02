Attribute VB_Name = "modDebt"
Option Explicit

' ============================================================================
' Debt Payoff Planner macros. All calculations are formulas; macros only
' export and clear. Uses helpers from modCommon.
' ============================================================================

' Export Plan: Dashboard + Payoff Order in one PDF.
Public Sub ExportDebtPlan()
    Dim p As String, msg As String, current As Worksheet
    p = PickSavePath("Debt-Free Plan " & Format(Date, "yyyy-mm-dd") & ".pdf", "PDF Files (*.pdf), *.pdf")
    If Len(p) = 0 Then Exit Sub
    If LCase$(Right$(p, 4)) <> ".pdf" Then p = p & ".pdf"
    Set current = ActiveSheet
    On Error GoTo Failed
    ThisWorkbook.Worksheets(Array("Dashboard", "Payoff Order")).Select
    ActiveSheet.ExportAsFixedFormat Type:=xlTypePDF, Filename:=p, Quality:=xlQualityStandard, _
        IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=Not gSilent
    current.Select
    Notify "Saved: " & p
    Exit Sub
Failed:
    msg = Err.Description
    Resume RestoreSheet
RestoreSheet:
    ' ungroup the sheets; ignore errors so the message below always shows
    On Error Resume Next
    current.Select
    On Error GoTo 0
    Notify "Could not save the PDF:" & vbCrLf & msg, True
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example debts? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example debts removed. Enter your debts and your monthly budget."
End Sub
