Attribute VB_Name = "modSavings"
Option Explicit

' ============================================================================
' Savings Goals Tracker macros. Uses helpers from modCommon.
' ============================================================================

' Add Deposit: copies the quick-entry panel into the Deposits table.
Public Sub AddDeposit()
    Dim d As Variant, goal As String, amt As Variant, r As Long
    d = N("dep_inDate").Value
    goal = CStr(N("dep_inGoal").Value)
    amt = N("dep_inAmt").Value
    If Not IsDate(d) Then Notify "Enter a date.", True: Exit Sub
    If Len(goal) = 0 Or Application.WorksheetFunction.CountIf(N("goal_Name"), goal) = 0 Then
        Notify "Pick a goal from the list.", True: Exit Sub
    End If
    If Not IsNumeric(amt) Or Len(CStr(amt)) = 0 Then Notify "Enter an amount (negative for a withdrawal).", True: Exit Sub
    If amt = 0 Then Notify "The amount cannot be zero.", True: Exit Sub
    r = AppendRow("dep_Data", Array(CDate(d), goal, CDbl(amt), N("dep_inNote").Value))
    If r = 0 Then Notify "The deposits list is full.", True: Exit Sub
    UnprotectSheet N("dep_Data").Worksheet
    N("dep_inAmt").ClearContents
    N("dep_inNote").ClearContents
    ProtectSheet N("dep_Data").Worksheet
    Notify Format(amt, "$#,##0.00") & " added to " & goal & "."
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example goals and deposits? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Add your first goal on the Goals sheet."
End Sub
