Attribute VB_Name = "modMilestones"
Option Explicit

' ============================================================================
' Milestone Tracker macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Take Snapshot: writes today's date and every forecast (or actual) date into the
' next empty column of the Trend sheet.
Public Sub TakeSnapshot()
    Dim hdr As Range, grid As Range, c As Long, i As Long
    Dim msNames As Variant, fc As Variant, act As Variant, col As Long
    Set hdr = N("tr_Dates")
    Set grid = N("tr_Grid")
    col = 0
    For c = 1 To hdr.Columns.Count
        If Len(CStr(hdr.Cells(1, c).Value)) = 0 Then col = c: Exit For
    Next c
    If col = 0 Then Notify "All snapshot columns are used. Clear the oldest ones first.", True: Exit Sub
    If col > 1 Then
        If hdr.Cells(1, col - 1).Value = Date Then
            If Not Confirm("There is already a snapshot for today. Add another one?") Then Exit Sub
        End If
    End If
    msNames = N("ms_Name").Value
    fc = N("ms_Fcst").Value
    act = N("ms_Act").Value
    UnprotectSheet hdr.Worksheet
    hdr.Cells(1, col).Value = Date
    For i = 1 To UBound(msNames, 1)
        If Len(CStr(msNames(i, 1))) > 0 Then
            If Len(CStr(act(i, 1))) > 0 Then
                grid.Cells(i, col).Value = act(i, 1)
            ElseIf Len(CStr(fc(i, 1))) > 0 Then
                grid.Cells(i, col).Value = fc(i, 1)
            End If
        End If
    Next i
    ProtectSheet hdr.Worksheet
    Notify "Snapshot " & col & " saved on the Trend sheet."
End Sub

' Set Baseline: fills empty baseline dates from the forecast. If every milestone
' already has a baseline, offers to re-baseline all of them.
Public Sub SetBaseline()
    Dim msNames As Variant, base As Variant, fc As Variant, i As Long, filled As Long
    Dim allSet As Boolean, ws As Worksheet
    msNames = N("ms_Name").Value
    base = N("ms_Base").Value
    fc = N("ms_Fcst").Value
    Set ws = N("ms_Base").Worksheet
    allSet = True
    For i = 1 To UBound(msNames, 1)
        If Len(CStr(msNames(i, 1))) > 0 And Len(CStr(base(i, 1))) = 0 And Len(CStr(fc(i, 1))) > 0 Then
            allSet = False
        End If
    Next i
    If allSet Then
        If Not Confirm("Every milestone already has a baseline." & vbCrLf & _
                       "Re-baseline ALL milestones to their current forecast?") Then Exit Sub
    End If
    UnprotectSheet ws
    For i = 1 To UBound(msNames, 1)
        If Len(CStr(msNames(i, 1))) > 0 And Len(CStr(fc(i, 1))) > 0 Then
            If allSet Or Len(CStr(base(i, 1))) = 0 Then
                N("ms_Base").Cells(i, 1).Value = fc(i, 1)
                filled = filled + 1
            End If
        End If
    Next i
    ProtectSheet ws
    Notify filled & " baseline date(s) set."
End Sub

Public Sub ExportMilestoneReport()
    ExportReport "Dashboard", N("ms_Project").Value & " - Milestones " & _
                 Format(Date, "yyyy-mm-dd") & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example milestones and snapshots? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Add your milestones with their baseline dates."
End Sub
