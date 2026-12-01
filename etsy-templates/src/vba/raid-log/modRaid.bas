Attribute VB_Name = "modRaid"
Option Explicit

' ============================================================================
' RAID Log macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Add Entry: copies the entry panel into the next empty row of the Log.
Public Sub AddEntry()
    Dim typ As String, title As String, newId As Long, r As Long
    Dim p As Variant, imp As Variant

    typ = CStr(N("raid_inType").Value)
    title = Trim$(CStr(N("raid_inTitle").Value))
    p = N("raid_inProb").Value
    imp = N("raid_inImpact").Value
    If Len(typ) = 0 Then Notify "Pick a type (Risk, Assumption, Issue or Dependency).", True: Exit Sub
    If Len(title) = 0 Then Notify "Give the item a short title.", True: Exit Sub
    If (typ = "Risk" Or typ = "Issue") And (Len(CStr(p)) = 0 Or Len(CStr(imp)) = 0) Then
        If Not Confirm("Risks and issues are usually rated (Probability and Impact 1-5)." & _
                       vbCrLf & "Add it without a rating?") Then Exit Sub
    End If

    newId = Application.WorksheetFunction.Max(N("raid_ID")) + 1
    r = AppendRow("raid_Data", Array(newId, typ, title, N("raid_inDetail").Value, _
                  N("raid_inOwner").Value, Date, N("raid_inDue").Value, p, imp, "Open", "", Date))
    If r = 0 Then Notify "The Log is full. Archive closed items first.", True: Exit Sub

    ' blank cells must stay empty (not 0) so formulas treat them as "not rated"
    Dim ws As Worksheet
    Set ws = N("raid_Data").Worksheet
    UnprotectSheet ws
    If Len(CStr(p)) = 0 Then ws.Cells(r, N("raid_Prob").Column).ClearContents
    If Len(CStr(imp)) = 0 Then ws.Cells(r, N("raid_Impact").Column).ClearContents
    If Len(CStr(N("raid_inDue").Value)) = 0 Then ws.Cells(r, N("raid_Due").Column).ClearContents
    N("raid_inType").ClearContents
    N("raid_inTitle").ClearContents
    N("raid_inDetail").ClearContents
    N("raid_inOwner").ClearContents
    N("raid_inDue").ClearContents
    N("raid_inProb").ClearContents
    N("raid_inImpact").ClearContents
    ProtectSheet ws
    Notify "Item " & newId & " added."
End Sub

' Archive Closed: moves Closed items to the Archive sheet.
Public Sub ArchiveClosed()
    Dim moved As Long
    If Not Confirm("Move all Closed items to the Archive sheet?") Then Exit Sub
    moved = ArchiveRows("raid_Data", 10, "Closed", "arch_Data")   ' column 10 = Status
    Notify moved & " closed item(s) moved to the Archive."
End Sub

Public Sub ExportRaidReport()
    ExportReport "Dashboard", "RAID Report " & Format(Date, "yyyy-mm-dd") & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example items? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example items removed. Add your first item with the entry panel."
End Sub
