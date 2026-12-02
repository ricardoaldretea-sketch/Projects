Attribute VB_Name = "modTime"
Option Explicit

' ============================================================================
' Freelance Time Tracker & Invoicer macros. Uses helpers from modCommon.
' ============================================================================

' Start Timer: stores the current time in the timer panel.
Public Sub StartTimer()
    If Len(CStr(N("tl_inClient").Value)) = 0 Then Notify "Pick the client first.", True: Exit Sub
    If Len(CStr(N("tl_inStart").Value)) > 0 Then
        If Not Confirm("A timer is already running since " & Format(N("tl_inStart").Value, "h:mm AM/PM") & _
                       ". Restart it from now?") Then Exit Sub
    End If
    UnprotectSheet N("tl_inStart").Worksheet
    N("tl_inStart").Value = Now
    ProtectSheet N("tl_inStart").Worksheet
    Notify "Timer started at " & Format(Now, "h:mm AM/PM") & "."
End Sub

' Stop Timer: adds the entry to the log with the start and end time.
Public Sub StopTimer()
    Dim st As Variant, en As Date, r As Long
    st = N("tl_inStart").Value
    If Not IsDate(st) Then Notify "The timer is not running. Click Start Timer first.", True: Exit Sub
    en = Now
    r = AppendRow("tl_Data", Array(DateValue(st), N("tl_inClient").Value, N("tl_inProject").Value, _
        N("tl_inTask").Value, TimeValue(st), TimeValue(en), "", "Yes", ""))
    If r = 0 Then Notify "The time log is full.", True: Exit Sub
    UnprotectSheet N("tl_inStart").Worksheet
    N("tl_inStart").ClearContents
    N("tl_inTask").ClearContents
    ProtectSheet N("tl_inStart").Worksheet
    Notify "Logged " & Format((en - st) * 24, "0.00") & " hours."
End Sub

' Save Invoice: PDF, mark hours as billed, register row, next number.
Public Sub SaveInvoice()
    Dim invNo As String, pdfPath As String, limit As Variant, keys As Variant, i As Long
    Dim tl As Worksheet, invCol As Long, marked As Long, lines As Long, r As Long
    Application.Calculate
    invNo = CStr(N("iv_No").Value)
    If Len(CStr(N("iv_Client").Value)) = 0 Then Notify "Pick a client first.", True: Exit Sub
    If N("iv_Total").Value <= 0 Then Notify "There are no unbilled hours for this client and period.", True: Exit Sub
    If Application.WorksheetFunction.CountIf(N("rg_No"), invNo) > 0 Then
        Notify "Invoice " & invNo & " is already in the register. Change 'Next invoice number'.", True: Exit Sub
    End If
    If Not ExportSheetPdf(ThisWorkbook.Worksheets("Invoice"), invNo & " - " & N("iv_Client").Value & ".pdf", pdfPath) Then
        If Not Confirm("No PDF was saved. Mark the hours as billed anyway?") Then Exit Sub
    End If
    ' the invoice shows the first N entries by date: mark exactly those
    lines = 25
    keys = N("tl_Rank").Value
    limit = Application.WorksheetFunction.Small(N("tl_Rank"), lines)
    Set tl = N("tl_Inv").Worksheet
    invCol = N("tl_Inv").Column
    UnprotectSheet tl
    For i = 1 To UBound(keys, 1)
        If keys(i, 1) < 1E+09 And keys(i, 1) <= limit Then
            tl.Cells(N("tl_Inv").Row + i - 1, invCol).Value = invNo
            marked = marked + 1
        End If
    Next i
    ProtectSheet tl
    r = AppendRow("rg_Data", Array(invNo, N("iv_Date").Value, N("iv_Client").Value, N("iv_Due").Value, _
        N("iv_Hours").Value, N("iv_Total").Value, "Unpaid", ""))
    UnprotectSheet N("ft_NextNo").Worksheet
    N("ft_NextNo").Value = N("ft_NextNo").Value + 1
    ProtectSheet N("ft_NextNo").Worksheet
    Notify "Invoice " & invNo & " saved. " & marked & " time entries marked as billed."
End Sub

' Mark Paid: on the Invoices sheet, marks the selected invoice as paid today.
Public Sub MarkPaid()
    Dim ws As Worksheet, r As Long
    Set ws = N("rg_Data").Worksheet
    If Not ActiveSheet Is ws Then Notify "Select an invoice on the Invoices sheet first.", True: Exit Sub
    r = ActiveCell.Row
    If Intersect(ws.Rows(r), N("rg_No")) Is Nothing Then Notify "Select a cell in an invoice row.", True: Exit Sub
    If Len(CStr(ws.Cells(r, N("rg_No").Column).Value)) = 0 Then Notify "That row is empty.", True: Exit Sub
    UnprotectSheet ws
    ws.Cells(r, N("rg_Status").Column).Value = "Paid"
    ws.Cells(r, N("rg_Status").Column + 1).Value = Date
    ProtectSheet ws
    Notify "Invoice " & ws.Cells(r, N("rg_No").Column).Value & " marked as paid."
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example clients, hours and invoices? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    UnprotectSheet N("ft_NextNo").Worksheet
    N("ft_NextNo").Value = 1
    ProtectSheet N("ft_NextNo").Worksheet
    Notify "Example data removed. Add your clients, then start tracking time."
End Sub
