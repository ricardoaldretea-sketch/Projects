Attribute VB_Name = "modInvoice"
Option Explicit

' ============================================================================
' Invoice Generator macros. All cells are addressed through named ranges
' (Formulas > Name Manager), so you can move things around safely.
' ============================================================================

' Save Invoice: register row + PDF + next number + clear form.
Public Sub SaveInvoice()
    Dim inv As Worksheet, reg As Worksheet
    Dim invNo As String, r As Long, pdfPath As String

    Set inv = ThisWorkbook.Worksheets("Invoice")
    Set reg = ThisWorkbook.Worksheets("Register")
    Application.Calculate
    invNo = CStr(N("inv_No").Value)

    ' --- checks
    If Len(CStr(N("inv_Customer").Value)) = 0 Then
        Notify "Pick a customer in BILL TO first.", True: Exit Sub
    End If
    If Not IsDate(N("inv_Date").Value) Then
        Notify "Enter the invoice date.", True: Exit Sub
    End If
    If Application.WorksheetFunction.Sum(N("inv_Amounts")) <= 0 Then
        Notify "Add at least one item with a quantity.", True: Exit Sub
    End If
    If Application.WorksheetFunction.CountIf(N("reg_No"), invNo) > 0 Then
        Notify "Invoice " & invNo & " is already in the Register." & vbCrLf & _
               "Change 'Next invoice number' in Settings.", True: Exit Sub
    End If
    r = NextEmptyRow(N("reg_No"))
    If r = 0 Then
        Notify "The Register is full. Archive old rows to make space.", True: Exit Sub
    End If

    ' --- PDF first, so a cancelled dialog does not consume the number
    If Not ExportSheetPdf(inv, invNo & " - " & N("inv_Customer").Value & ".pdf", pdfPath) Then
        If Not Confirm("No PDF was saved. Record the invoice in the Register anyway?") Then Exit Sub
    End If

    ' --- write the register row (values, not formulas)
    UnprotectSheet reg
    reg.Cells(r, 2).Value = invNo
    reg.Cells(r, 3).Value = N("inv_Date").Value
    reg.Cells(r, 4).Value = N("inv_Customer").Value
    reg.Cells(r, 5).Value = N("inv_Due").Value
    reg.Cells(r, 6).Value = N("inv_Subtotal").Value
    reg.Cells(r, 7).Value = N("inv_Discount").Value
    reg.Cells(r, 8).Value = N("inv_Tax").Value
    reg.Cells(r, 9).Value = N("inv_Shipping").Value
    reg.Cells(r, 11).Value = "Unpaid"
    ProtectSheet reg

    ' --- next number + fresh form
    UnprotectSheet ThisWorkbook.Worksheets("Settings")
    N("set_NextNo").Value = N("set_NextNo").Value + 1
    ProtectSheet ThisWorkbook.Worksheets("Settings")
    ClearInvoiceForm

    If Len(pdfPath) > 0 Then
        Notify "Invoice " & invNo & " saved to the Register and as PDF:" & vbCrLf & pdfPath
    Else
        Notify "Invoice " & invNo & " saved to the Register."
    End If
End Sub

' New Invoice: clears the form without saving anything.
Public Sub NewInvoice()
    If Not Confirm("Clear the invoice form? Anything not saved will be lost.") Then Exit Sub
    ClearInvoiceForm
End Sub

Private Sub ClearInvoiceForm()
    Dim inv As Worksheet
    Set inv = ThisWorkbook.Worksheets("Invoice")
    UnprotectSheet inv
    N("inv_Customer").MergeArea.ClearContents
    N("inv_Items").ClearContents
    N("inv_Qty").ClearContents
    N("inv_Notes").MergeArea.ClearContents
    N("inv_Discount").Value = 0
    N("inv_Shipping").Value = 0
    N("inv_Date").Value = Date
    ProtectSheet inv
End Sub

' Mark Paid: select any cell in an invoice row on the Register, then click.
Public Sub MarkPaid()
    Dim reg As Worksheet, r As Long
    Set reg = ThisWorkbook.Worksheets("Register")
    If Not ActiveSheet Is reg Then
        Notify "Go to the Register and select a cell in the invoice row first.", True: Exit Sub
    End If
    r = ActiveCell.Row
    If Intersect(reg.Rows(r), N("reg_No")) Is Nothing Then
        Notify "Select a cell inside an invoice row.", True: Exit Sub
    End If
    If Len(CStr(reg.Cells(r, 2).Value)) = 0 Then
        Notify "That row is empty.", True: Exit Sub
    End If
    UnprotectSheet reg
    reg.Cells(r, 11).Value = "Paid"
    reg.Cells(r, 12).Value = Date
    ProtectSheet reg
    Notify "Invoice " & reg.Cells(r, 2).Value & " marked as Paid."
End Sub

' Removes the example customers, items and invoices and resets numbering.
Public Sub ClearSampleData()
    If Not Confirm("Delete the example customers, items and invoices?" & vbCrLf & _
                   "Your Settings are kept. This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    UnprotectSheet ThisWorkbook.Worksheets("Settings")
    N("set_NextNo").Value = 1
    ProtectSheet ThisWorkbook.Worksheets("Settings")
    ClearInvoiceForm
    Notify "Example data removed. Start with Settings, then Customers and Items."
End Sub
