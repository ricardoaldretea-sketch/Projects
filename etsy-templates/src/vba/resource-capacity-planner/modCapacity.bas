Attribute VB_Name = "modCapacity"
Option Explicit

' ============================================================================
' Resource Capacity Planner macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Roll Forward 1 Week: the window starts one week later and every planned hour
' moves one column left, so each number stays on its own week.
Public Sub RollForward()
    Dim hrs As Range, v As Variant, i As Long, j As Long, nCols As Long
    If Not Confirm("Move the planning window one week ahead?" & vbCrLf & _
                   "The first week's hours drop off and a new empty week is added.") Then Exit Sub
    Set hrs = N("asg_Hours")
    v = hrs.Value
    nCols = UBound(v, 2)
    For i = 1 To UBound(v, 1)
        For j = 1 To nCols - 1
            v(i, j) = v(i, j + 1)
        Next j
        v(i, nCols) = Empty
    Next i
    UnprotectSheet hrs.Worksheet
    hrs.Value = v
    ProtectSheet hrs.Worksheet
    UnprotectSheet N("cap_Start").Worksheet
    N("cap_Start").Value = N("cap_Start").Value + 7
    ProtectSheet N("cap_Start").Worksheet
    Notify "The plan now starts on " & Format(N("cap_Start").Value, "mmm d, yyyy") & "."
End Sub

Public Sub ExportCapacityReport()
    ExportReport "Dashboard", "Capacity Report " & Format(Date, "yyyy-mm-dd") & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example team and assignments? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Start with your people on the Team sheet."
End Sub
