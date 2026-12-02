Attribute VB_Name = "modCrm"
Option Explicit

' ============================================================================
' CRM & Sales Pipeline macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Add Deal: copies the quick-entry panel into the next empty row of Deals.
Public Sub AddDeal()
    Dim deal As String, newId As Long, r As Long, ws As Worksheet
    deal = Trim$(CStr(N("dl_inDeal").Value))
    If Len(deal) = 0 Then Notify "Give the deal a name.", True: Exit Sub
    If Len(CStr(N("dl_inStage").Value)) = 0 Then Notify "Pick a stage.", True: Exit Sub
    newId = Application.WorksheetFunction.Max(N("dl_ID")) + 1
    If Application.WorksheetFunction.Max(N("ar_ID")) >= newId Then
        newId = Application.WorksheetFunction.Max(N("ar_ID")) + 1
    End If
    r = AppendRow("dl_Data", Array(newId, deal, N("dl_inContact").Value, N("dl_inOwner").Value, _
        N("dl_inStage").Value, N("dl_inValue").Value, N("dl_inClose").Value, _
        N("dl_inNext").Value, N("dl_inFollow").Value, Date))
    If r = 0 Then Notify "The Deals table is full. Archive closed deals first.", True: Exit Sub
    Set ws = N("dl_Data").Worksheet
    UnprotectSheet ws
    ' keep optional blanks truly empty (dates and value)
    If Len(CStr(N("dl_inValue").Value)) = 0 Then ws.Cells(r, N("dl_Value").Column).ClearContents
    If Len(CStr(N("dl_inClose").Value)) = 0 Then ws.Cells(r, N("dl_Close").Column).ClearContents
    If Len(CStr(N("dl_inFollow").Value)) = 0 Then ws.Cells(r, N("dl_Follow").Column).ClearContents
    N("dl_inDeal").ClearContents
    N("dl_inContact").ClearContents
    N("dl_inValue").ClearContents
    N("dl_inClose").ClearContents
    N("dl_inNext").ClearContents
    N("dl_inFollow").ClearContents
    ProtectSheet ws
    Notify "Deal " & newId & " added."
End Sub

Private Sub CloseSelected(ByVal outcome As String)
    Dim ws As Worksheet, r As Long
    Set ws = N("dl_Data").Worksheet
    If Not ActiveSheet Is ws Then Notify "Select a deal on the Deals sheet first.", True: Exit Sub
    r = ActiveCell.Row
    If Intersect(ws.Rows(r), N("dl_ID")) Is Nothing Then Notify "Select a cell in a deal row.", True: Exit Sub
    If Len(CStr(ws.Cells(r, N("dl_ID").Column).Value)) = 0 Then Notify "That row is empty.", True: Exit Sub
    UnprotectSheet ws
    ws.Cells(r, N("dl_Stage").Column).Value = outcome
    ws.Cells(r, N("dl_Close").Column).Value = Date
    ws.Cells(r, N("dl_Follow").Column).ClearContents
    ProtectSheet ws
    Notify "'" & ws.Cells(r, N("dl_Deal").Column).Value & "' marked " & outcome & "."
End Sub

Public Sub MarkWon()
    CloseSelected "Won"
End Sub

Public Sub MarkLost()
    CloseSelected "Lost"
End Sub

' Archive Closed: moves Won and Lost deals to the Archive sheet.
Public Sub ArchiveClosed()
    Dim moved As Long
    If Not Confirm("Move all Won and Lost deals to the Archive sheet?") Then Exit Sub
    moved = ArchiveRows("dl_Data", 5, "Won", "ar_Data")      ' column 5 = Stage
    moved = moved + ArchiveRows("dl_Data", 5, "Lost", "ar_Data")
    Notify moved & " closed deal(s) archived. They still count in win rate and revenue."
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example contacts and deals? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Add your contacts, then your deals."
End Sub
