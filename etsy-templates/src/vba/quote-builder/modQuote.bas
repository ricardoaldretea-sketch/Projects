Attribute VB_Name = "modQuote"
Option Explicit

' ============================================================================
' Quote & Estimate Builder macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Save Quote: log row + PDF + next number + clear form.
Public Sub SaveQuote()
    Dim qNo As String, r As Long, pdfPath As String, ws As Worksheet
    Application.Calculate
    qNo = CStr(N("q_No").Value)
    If Len(CStr(N("q_Client").Value)) = 0 Then Notify "Pick a client first.", True: Exit Sub
    If Not IsDate(N("q_Date").Value) Then Notify "Enter the quote date.", True: Exit Sub
    If Application.WorksheetFunction.Sum(N("q_Amounts")) <= 0 Then
        Notify "Add at least one item with a quantity.", True: Exit Sub
    End If
    If Application.WorksheetFunction.CountIf(N("lg_No"), qNo) > 0 Then
        Notify "Quote " & qNo & " is already in the log." & vbCrLf & _
               "Change 'Next quote number' in Settings.", True: Exit Sub
    End If
    If Not ExportSheetPdf(ThisWorkbook.Worksheets("Quote"), qNo & " - " & N("q_Client").Value & ".pdf", pdfPath) Then
        If Not Confirm("No PDF was saved. Record the quote in the log anyway?") Then Exit Sub
    End If
    r = AppendRow("lg_Data", Array(qNo, N("q_Date").Value, N("q_Client").Value, N("q_Valid").Value, _
        N("q_Subtotal").Value, N("q_Discount").Value, N("q_Tax").Value))
    If r = 0 Then Notify "The quotes log is full.", True: Exit Sub
    Set ws = N("lg_Data").Worksheet
    UnprotectSheet ws
    ws.Cells(r, N("lg_Status").Column - 1).Value = N("q_Cost").Value
    ws.Cells(r, N("lg_Status").Column).Value = "Sent"
    ProtectSheet ws
    UnprotectSheet N("qs_NextNo").Worksheet
    N("qs_NextNo").Value = N("qs_NextNo").Value + 1
    ProtectSheet N("qs_NextNo").Worksheet
    ClearQuoteForm
    If Len(pdfPath) > 0 Then
        Notify "Quote " & qNo & " saved to the log and as PDF:" & vbCrLf & pdfPath
    Else
        Notify "Quote " & qNo & " saved to the log."
    End If
End Sub

Public Sub NewQuote()
    If Not Confirm("Clear the quote form? Anything not saved will be lost.") Then Exit Sub
    ClearQuoteForm
End Sub

Private Sub ClearQuoteForm()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets("Quote")
    UnprotectSheet ws
    N("q_Client").MergeArea.ClearContents
    N("q_Items").ClearContents
    N("q_Qty").ClearContents
    N("q_Notes").MergeArea.ClearContents
    N("q_Project").MergeArea.ClearContents
    N("q_Discount").Value = 0
    N("q_Date").Value = Date
    ProtectSheet ws
End Sub

Private Sub CloseSelected(ByVal outcome As String)
    Dim ws As Worksheet, r As Long
    Set ws = N("lg_Data").Worksheet
    If Not ActiveSheet Is ws Then Notify "Select a quote on the Quotes Log first.", True: Exit Sub
    r = ActiveCell.Row
    If Intersect(ws.Rows(r), N("lg_No")) Is Nothing Then Notify "Select a cell in a quote row.", True: Exit Sub
    If Len(CStr(ws.Cells(r, N("lg_No").Column).Value)) = 0 Then Notify "That row is empty.", True: Exit Sub
    UnprotectSheet ws
    ws.Cells(r, N("lg_Status").Column).Value = outcome
    ws.Cells(r, N("lg_Status").Column + 1).Value = Date
    ProtectSheet ws
    Notify "Quote " & ws.Cells(r, N("lg_No").Column).Value & " marked " & outcome & "."
End Sub

Public Sub MarkAccepted()
    CloseSelected "Accepted"
End Sub

Public Sub MarkDeclined()
    CloseSelected "Declined"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example clients, price list and quotes?" & vbCrLf & _
                   "Settings are kept. This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    UnprotectSheet N("qs_NextNo").Worksheet
    N("qs_NextNo").Value = 1
    ProtectSheet N("qs_NextNo").Worksheet
    ClearQuoteForm
    Notify "Example data removed. Start with Settings, then your Price List and Clients."
End Sub
