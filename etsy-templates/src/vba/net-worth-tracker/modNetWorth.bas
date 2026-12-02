Attribute VB_Name = "modNetWorth"
Option Explicit

' ============================================================================
' Net Worth Tracker macros. Uses helpers from modCommon.
' ============================================================================

' Take Snapshot: adds today's column and copies the previous balances.
Public Sub TakeSnapshot()
    Dim hdr As Range, grid As Range, c As Long, col As Long, ws As Worksheet
    Set hdr = N("nw_Dates")
    Set grid = N("nw_Grid")
    Set ws = hdr.Worksheet
    For c = 1 To hdr.Columns.Count
        If Len(CStr(hdr.Cells(1, c).Value)) = 0 Then col = c: Exit For
    Next c
    If col = 0 Then Notify "All snapshot columns are used. Start a new file or clear the oldest ones.", True: Exit Sub
    If col > 1 Then
        If Year(hdr.Cells(1, col - 1).Value) = Year(Date) And Month(hdr.Cells(1, col - 1).Value) = Month(Date) Then
            If Not Confirm("There is already a snapshot for this month. Add another one?") Then Exit Sub
        End If
    End If
    UnprotectSheet ws
    hdr.Cells(1, col).Value = Date
    If col > 1 Then grid.Columns(col).Value = grid.Columns(col - 1).Value
    ProtectSheet ws
    ws.Activate
    grid.Cells(1, col).Select
    Notify "Snapshot added with last month's balances. Update the ones that changed."
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example accounts and snapshots? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. List your accounts first."
End Sub
