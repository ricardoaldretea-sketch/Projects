Attribute VB_Name = "modGantt"
Option Explicit

' ============================================================================
' Gantt Chart Project Planner macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

Private Function GanttSheet() As Worksheet
    Set GanttSheet = ThisWorkbook.Worksheets("Gantt")
End Function

' True if row r is inside the task table.
Private Function IsTaskRow(ByVal r As Long) As Boolean
    Dim t As Range
    Set t = N("gantt_Task")
    IsTaskRow = (r >= t.Row And r <= t.Row + t.Rows.Count - 1)
End Function

' Add Task Below: inserts a row under the selected task with formulas and a new ID.
Public Sub AddTaskBelow()
    Dim ws As Worksheet, r As Long, lastRow As Long, newRow As Long, srcRow As Long
    Dim newId As Long, t As Range

    Set ws = GanttSheet()
    If Not ActiveSheet Is ws Then Notify "Select a task on the Gantt sheet first.", True: Exit Sub
    r = ActiveCell.Row
    If Not IsTaskRow(r) Then Notify "Select a cell in a task row first.", True: Exit Sub

    Set t = N("gantt_Task")
    lastRow = t.Row + t.Rows.Count - 1
    newId = Application.WorksheetFunction.Max(N("gantt_ID")) + 1

    Application.ScreenUpdating = False
    UnprotectSheet ws
    ' Inserting inside the table keeps every named range and formatting rule growing with it.
    If r = lastRow Then
        newRow = r: srcRow = r + 1
    Else
        newRow = r + 1: srcRow = r
    End If
    ws.Rows(newRow).Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove
    ws.Rows(srcRow).Copy ws.Rows(newRow)
    ' clear the inputs, keep the formulas
    Intersect(ws.Rows(newRow), N("gantt_Phase")).Resize(1, 6).ClearContents  ' Phase..After ID
    Intersect(ws.Rows(newRow), N("gantt_Pct")).ClearContents
    Intersect(ws.Rows(newRow), N("gantt_Task")).IndentLevel = 0
    Intersect(ws.Rows(newRow), N("gantt_ID")).Value = newId
    ' a new task usually belongs to the same phase and follows the selected task
    srcRow = r + IIf(newRow = r, 1, 0)      ' where the selected task is now
    Intersect(ws.Rows(newRow), N("gantt_Phase")).Value = ws.Cells(srcRow, N("gantt_Phase").Column).Value
    If Len(CStr(ws.Cells(srcRow, N("gantt_Task").Column).Value)) > 0 Then
        Intersect(ws.Rows(newRow), N("gantt_Pred")).Value = ws.Cells(srcRow, N("gantt_ID").Column).Value
    End If
    ProtectSheet ws
    Application.ScreenUpdating = True
    SafeSelect Intersect(ws.Rows(newRow), N("gantt_Task"))
End Sub

Private Sub ShiftIndent(ByVal delta As Integer)
    Dim c As Range, target As Range
    If Not ActiveSheet Is GanttSheet() Then Notify "Select task names on the Gantt sheet.", True: Exit Sub
    Set target = Intersect(Selection.EntireRow, N("gantt_Task"))
    If target Is Nothing Then Notify "Select one or more task rows first.", True: Exit Sub
    UnprotectSheet GanttSheet()
    For Each c In target.Cells
        c.IndentLevel = Application.WorksheetFunction.Max(0, _
                        Application.WorksheetFunction.Min(4, c.IndentLevel + delta))
    Next c
    ProtectSheet GanttSheet()
End Sub

Public Sub IndentTask()
    ShiftIndent 1
End Sub

Public Sub OutdentTask()
    ShiftIndent -1
End Sub

' Days / Weeks: switches the timeline scale.
Public Sub ToggleScale()
    Dim s As Range
    Set s = N("gantt_Scale")
    UnprotectSheet s.Worksheet
    If s.Value = "Weeks" Then s.Value = "Days" Else s.Value = "Weeks"
    ProtectSheet s.Worksheet
End Sub

' Go to Today: the timeline starts shortly before today.
Public Sub GoToToday()
    Dim s As Range
    Set s = N("gantt_TLStart")
    UnprotectSheet s.Worksheet
    If N("gantt_Scale").Value = "Weeks" Then s.Value = Date - 14 Else s.Value = Date - 7
    ProtectSheet s.Worksheet
    If ActiveSheet Is GanttSheet() Then ActiveWindow.ScrollColumn = 1
End Sub

' Export PDF: prints the used part of the Gantt (landscape, one page wide).
Public Sub ExportGanttPdf()
    Dim ws As Worksheet, c As Range, lastRow As Long, tl As Range, savedPath As String
    Set ws = GanttSheet()
    lastRow = N("gantt_Task").Row
    For Each c In N("gantt_Task").Cells
        If Len(CStr(c.Value)) > 0 Then lastRow = c.Row
    Next c
    Set tl = N("gantt_Timeline")
    UnprotectSheet ws
    ws.PageSetup.PrintArea = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow + 1, _
                             tl.Column + tl.Columns.Count - 1)).Address
    ProtectSheet ws
    If ExportSheetPdf(ws, N("gantt_Project").Value & " - Gantt.pdf", savedPath) Then
        Notify "Saved: " & savedPath
    End If
End Sub

' Removes the example project. Settings (phases, holidays) are kept.
Public Sub ClearSampleData()
    If Not Confirm("Delete the example tasks?" & vbCrLf & _
                   "Settings, phases and holidays are kept. This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    UnprotectSheet GanttSheet()
    N("gantt_Task").IndentLevel = 0
    ProtectSheet GanttSheet()
    UnprotectSheet N("gantt_TLStart").Worksheet
    N("gantt_TLStart").ClearContents
    ProtectSheet N("gantt_TLStart").Worksheet
    Notify "Example tasks removed. Enter your first task with an Earliest Start date."
End Sub
