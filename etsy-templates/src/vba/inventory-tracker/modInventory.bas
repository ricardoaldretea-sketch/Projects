Attribute VB_Name = "modInventory"
Option Explicit

' ============================================================================
' Inventory Tracker macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Add Movement: copies the quick-entry panel into the Movements table.
Public Sub AddMovement()
    Dim ws As Worksheet, r As Long, sku As String, typ As String, qty As Variant, d As Variant
    Dim k As Variant, onHand As Variant

    Set ws = N("mv_Date").Worksheet
    d = N("mv_inDate").Value
    sku = Trim$(CStr(N("mv_inSKU").Value))
    typ = CStr(N("mv_inType").Value)
    qty = N("mv_inQty").Value

    If Not IsDate(d) Then Notify "Enter a date.", True: Exit Sub
    k = Application.Match(sku, N("pr_SKU"), 0)
    If IsError(k) Then Notify "SKU '" & sku & "' is not on the Products sheet.", True: Exit Sub
    If typ <> "In" And typ <> "Out" Then Notify "Choose In or Out.", True: Exit Sub
    If Not IsNumeric(qty) Or Len(CStr(qty)) = 0 Then Notify "Enter a quantity.", True: Exit Sub
    If qty <= 0 Then Notify "Enter a positive quantity.", True: Exit Sub
    If typ = "Out" Then
        onHand = N("pr_OnHand").Cells(k, 1).Value
        If IsNumeric(onHand) Then
            If qty > onHand Then
                If Not Confirm("Only " & onHand & " in stock. Record " & qty & " out anyway?") Then Exit Sub
            End If
        End If
    End If

    r = NextEmptyRow(N("mv_Date"))
    If r = 0 Then Notify "The Movements table is full.", True: Exit Sub
    UnprotectSheet ws
    ws.Cells(r, N("mv_Date").Column).Value = CDate(d)
    ws.Cells(r, N("mv_SKU").Column).Value = sku
    ws.Cells(r, N("mv_Type").Column).Value = typ
    ws.Cells(r, N("mv_Qty").Column).Value = CDbl(qty)
    ws.Cells(r, N("mv_Qty").Column + 1).Value = N("mv_inNote").Value
    N("mv_inSKU").ClearContents
    N("mv_inQty").ClearContents
    N("mv_inNote").ClearContents
    ProtectSheet ws
    SafeSelect N("mv_inSKU")
End Sub

Public Sub ExportReorderList()
    ExportReport "Reorder List", "Reorder List " & Format(Date, "yyyy-mm-dd") & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example products and movements? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Add your products first, then log movements."
End Sub
