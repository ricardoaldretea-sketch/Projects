Attribute VB_Name = "modBills"
Option Explicit

' ============================================================================
' Bill & Subscription Tracker macros. Uses helpers from modCommon.
' ============================================================================

' Mark Paid: moves the selected bill's next due date forward by its frequency.
Public Sub MarkPaid()
    Dim ws As Worksheet, r As Long, nextDue As Variant, freq As String, newDue As Date
    Set ws = N("bl_Name").Worksheet
    If Not ActiveSheet Is ws Then Notify "Select a bill on the Bills sheet first.", True: Exit Sub
    r = ActiveCell.Row
    If Intersect(ws.Rows(r), N("bl_Name")) Is Nothing Then Notify "Select a cell in a bill row.", True: Exit Sub
    If Len(CStr(ws.Cells(r, N("bl_Name").Column).Value)) = 0 Then Notify "That row is empty.", True: Exit Sub
    nextDue = ws.Cells(r, N("bl_Next").Column).Value
    freq = CStr(ws.Cells(r, N("bl_Freq").Column).Value)
    If Not IsDate(nextDue) Then Notify "This bill has no next due date.", True: Exit Sub
    Select Case freq
        Case "Weekly": newDue = DateAdd("ww", 1, nextDue)
        Case "Monthly": newDue = DateAdd("m", 1, nextDue)
        Case "Quarterly": newDue = DateAdd("m", 3, nextDue)
        Case "Yearly": newDue = DateAdd("yyyy", 1, nextDue)
        Case Else
            Notify "Set the frequency first (Weekly, Monthly, Quarterly or Yearly).", True: Exit Sub
    End Select
    UnprotectSheet ws
    ws.Cells(r, N("bl_Next").Column).Value = newDue
    ProtectSheet ws
    Notify ws.Cells(r, N("bl_Name").Column).Value & ": next due " & Format(newDue, "mmm d, yyyy") & "."
End Sub

Public Sub ExportCalendar()
    ExportReport "Calendar", "Bill Calendar " & Format(N("cal_Start").Value, "mmmm yyyy") & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example bills? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example bills removed. Add your bills with their next due dates."
End Sub
