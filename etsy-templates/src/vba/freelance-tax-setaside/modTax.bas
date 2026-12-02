Attribute VB_Name = "modTax"
Option Explicit

' ============================================================================
' Freelance Income & Tax Set-Aside macros. Uses helpers from modCommon.
' ============================================================================

' Add Transaction: copies the quick-entry panel into the next empty row.
Public Sub AddTransaction()
    Dim d As Variant, typ As String, amt As Variant, r As Long
    d = N("tx_inDate").Value
    typ = CStr(N("tx_inType").Value)
    amt = N("tx_inAmt").Value
    If Not IsDate(d) Then Notify "Enter a date.", True: Exit Sub
    If typ <> "Income" And typ <> "Expense" Then Notify "Choose Income or Expense.", True: Exit Sub
    If Not IsNumeric(amt) Or Len(CStr(amt)) = 0 Then Notify "Enter the amount.", True: Exit Sub
    If amt <= 0 Then Notify "Enter a positive amount.", True: Exit Sub
    r = AppendRow("tr_Data", Array(CDate(d), typ, N("tx_inWho").Value, N("tx_inDesc").Value, _
        CDbl(amt), N("tx_inRcpt").Value))
    If r = 0 Then Notify "The transaction list is full.", True: Exit Sub
    UnprotectSheet N("tr_Data").Worksheet
    N("tx_inWho").ClearContents
    N("tx_inDesc").ClearContents
    N("tx_inAmt").ClearContents
    N("tx_inRcpt").ClearContents
    ProtectSheet N("tr_Data").Worksheet
    If typ = "Income" Then
        Notify "Income added. Put " & Format(amt * N("tx_Rate").Value, "$#,##0.00") & " aside for taxes."
    End If
End Sub

' Set Aside Now: records a transfer equal to the current shortfall.
Public Sub SetAsideNow()
    Dim gap As Double, r As Long
    Application.Calculate
    gap = N("q_Target").Value - N("q_Aside").Value
    If gap <= 0 Then Notify "You are on target: nothing to set aside right now.": Exit Sub
    gap = Application.WorksheetFunction.Ceiling(gap, 1)
    If Not Confirm("Record a transfer of " & Format(gap, "$#,##0") & " to your tax savings?" & vbCrLf & _
                   "(Remember to make the real transfer at your bank.)") Then Exit Sub
    r = AppendRow("ta_Data", Array(Date, "Set aside", gap, "Catch-up transfer"))
    If r = 0 Then Notify "The tax account list is full.", True: Exit Sub
    Notify Format(gap, "$#,##0") & " recorded on the Tax Account sheet."
End Sub

Public Sub ExportQuarters()
    ExportReport "Quarters", "Tax Set-Aside " & N("tx_Year").Value & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example transactions and tax entries? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Check your set-aside % and due dates in Settings."
End Sub
