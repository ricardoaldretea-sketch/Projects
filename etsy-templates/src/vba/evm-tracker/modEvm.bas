Attribute VB_Name = "modEvm"
Option Explicit

' ============================================================================
' Earned Value Tracker macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Value of a cumulative column at the status period ("" if no actuals yet).
Private Function AtStatus(ByVal rangeName As String) As Variant
    Dim k As Long
    k = N("evm_StatusNo").Value
    If k = 0 Then AtStatus = "" Else AtStatus = N(rangeName).Cells(k, 1).Value
End Function

' Close Period: saves the status-period metrics and comment to History.
Public Sub ClosePeriod()
    Dim k As Long, r As Long, cpi As Variant, eac As Variant
    Application.Calculate
    k = N("evm_StatusNo").Value
    If k = 0 Then
        Notify "There are no actuals yet. Enter EV and AC on Plan & Actuals first.", True
        Exit Sub
    End If
    If Application.WorksheetFunction.CountIf(N("hist_Data").Columns(2), k) > 0 Then
        If Not Confirm("Period " & k & " is already in History. Save another snapshot?") Then Exit Sub
    End If
    cpi = AtStatus("evm_CPIs")
    If IsNumeric(cpi) And Len(CStr(cpi)) > 0 Then
        If cpi <> 0 Then eac = N("evm_BAC").Value / cpi Else eac = ""
    Else
        eac = ""
    End If
    r = AppendRow("hist_Data", Array(Date, k, N("evm_Date").Cells(k, 1).Value, _
        N("evm_BAC").Value, AtStatus("evm_cPV"), AtStatus("evm_cEV"), AtStatus("evm_cAC"), _
        cpi, AtStatus("evm_SPIs"), eac, N("evm_Comment").Cells(1, 1).Value))
    If r = 0 Then Notify "History is full.", True: Exit Sub
    Notify "Period " & k & " saved to History."
End Sub

Public Sub ExportEvmReport()
    ExportReport "Dashboard", N("evm_Project").Value & " - EVM Report " & _
                 Format(Date, "yyyy-mm-dd") & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example plan, actuals, control accounts and history?" & _
                   vbCrLf & "Settings are kept. This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Start by entering your planned value per period."
End Sub
