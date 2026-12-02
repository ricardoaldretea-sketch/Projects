Attribute VB_Name = "modProjects"
Option Explicit

' ============================================================================
' Client & Project Tracker macros. Uses helpers from modCommon.
' ============================================================================

' Add Project: copies the quick-entry panel into the next empty row.
Public Sub AddProject()
    Dim nm As String, newId As Long, r As Long, ws As Worksheet
    nm = Trim$(CStr(N("pj_inName").Value))
    If Len(nm) = 0 Then Notify "Give the project a name.", True: Exit Sub
    If Len(CStr(N("pj_inClient").Value)) = 0 Then Notify "Pick a client.", True: Exit Sub
    newId = Application.WorksheetFunction.Max(N("pj_ID")) + 1
    If Application.WorksheetFunction.Max(N("ar_ID")) >= newId Then
        newId = Application.WorksheetFunction.Max(N("ar_ID")) + 1
    End If
    r = AppendRow("pj_Data", Array(newId, nm, N("pj_inClient").Value, N("pj_inType").Value, _
        N("pj_inStatus").Value, N("pj_inStart").Value, N("pj_inDeadline").Value, _
        N("pj_inFee").Value, 0, 0, ""))
    If r = 0 Then Notify "The project list is full. Archive finished projects first.", True: Exit Sub
    Set ws = N("pj_Data").Worksheet
    UnprotectSheet ws
    If Len(CStr(N("pj_inDeadline").Value)) = 0 Then ws.Cells(r, N("pj_Deadline").Column).ClearContents
    N("pj_inName").ClearContents
    N("pj_inType").ClearContents
    N("pj_inDeadline").ClearContents
    N("pj_inFee").ClearContents
    ProtectSheet ws
    Notify "Project " & newId & " added."
End Sub

' Mark Complete: the selected project becomes Completed and 100% done.
Public Sub MarkComplete()
    Dim ws As Worksheet, r As Long
    Set ws = N("pj_Data").Worksheet
    If Not ActiveSheet Is ws Then Notify "Select a project on the Projects sheet first.", True: Exit Sub
    r = ActiveCell.Row
    If Intersect(ws.Rows(r), N("pj_ID")) Is Nothing Then Notify "Select a cell in a project row.", True: Exit Sub
    If Len(CStr(ws.Cells(r, N("pj_ID").Column).Value)) = 0 Then Notify "That row is empty.", True: Exit Sub
    UnprotectSheet ws
    ws.Cells(r, N("pj_Status").Column).Value = "Completed"
    ws.Cells(r, N("pj_Progress").Column).Value = 1
    ProtectSheet ws
    Notify "'" & ws.Cells(r, N("pj_Name").Column).Value & "' marked as completed."
End Sub

' Archive Finished: moves Completed and Cancelled projects to the Archive sheet.
Public Sub ArchiveFinished()
    Dim moved As Long
    If Not Confirm("Move Completed and Cancelled projects to the Archive?") Then Exit Sub
    moved = ArchiveRows("pj_Data", 5, "Completed", "ar_Data")    ' column 5 = Status
    moved = moved + ArchiveRows("pj_Data", 5, "Cancelled", "ar_Data")
    Notify moved & " project(s) archived."
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example clients and projects? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Add your clients, then your projects."
End Sub
