Attribute VB_Name = "modMileage"
Option Explicit

' ============================================================================
' Mileage Log macros. Cells are addressed through named ranges
' (Formulas > Name Manager). Uses helpers from modCommon.
' ============================================================================

' Latest odometer reading known for a vehicle (0 if none).
Private Function LastOdometer(ByVal vehicle As String) As Double
    Dim k As Variant
    Application.Calculate
    k = Application.Match(vehicle, N("mil_Vehicles"), 0)
    If IsError(k) Then Exit Function
    If IsNumeric(N("ys_LastOdo").Cells(k, 1).Value) Then LastOdometer = N("ys_LastOdo").Cells(k, 1).Value
End Function

' Add Trip: copies the quick-entry panel into the Trips table.
Public Sub AddTrip()
    Dim d As Variant, veh As String, purpose As String, o1 As Variant, o2 As Variant, mi As Variant
    Dim r As Long
    d = N("tp_inDate").Value
    veh = CStr(N("tp_inVehicle").Value)
    purpose = CStr(N("tp_inPurpose").Value)
    o1 = N("tp_inOdo1").Value
    o2 = N("tp_inOdo2").Value
    mi = N("tp_inMiles").Value
    If Not IsDate(d) Then Notify "Enter the trip date.", True: Exit Sub
    If Len(veh) = 0 Then Notify "Pick a vehicle.", True: Exit Sub
    If Len(purpose) = 0 Then Notify "Pick a purpose.", True: Exit Sub
    If Len(CStr(o2)) > 0 And Len(CStr(o1)) = 0 Then o1 = LastOdometer(veh)
    If Len(CStr(o2)) > 0 Then
        If CDbl(o2) < CDbl(o1) Then Notify "The ending odometer is lower than the start (" & o1 & ").", True: Exit Sub
    ElseIf Len(CStr(mi)) = 0 Then
        Notify "Enter the ending odometer or the miles.", True: Exit Sub
    End If
    If purpose = "Business" And Len(CStr(N("tp_inWhy").Value)) = 0 Then
        If Not Confirm("Business trips should have a description (who or why)." & vbCrLf & _
                       "Add it without one?") Then Exit Sub
    End If
    r = AppendRow("tp_Data", Array(CDate(d), veh, purpose, N("tp_inFrom").Value, N("tp_inTo").Value, _
        N("tp_inWhy").Value, o1, o2, mi, N("tp_inRound").Value))
    If r = 0 Then Notify "The trip log is full.", True: Exit Sub
    UnprotectSheet N("tp_Data").Worksheet
    N("tp_inFrom").ClearContents
    N("tp_inTo").ClearContents
    N("tp_inWhy").ClearContents
    N("tp_inOdo1").ClearContents
    N("tp_inOdo2").ClearContents
    N("tp_inMiles").ClearContents
    ProtectSheet N("tp_Data").Worksheet
End Sub

' Repeat Last Trip: logs the most recent trip again with today's date.
Public Sub RepeatLastTrip()
    Dim data As Range, last As Long, i As Long, v As Variant, dist As Double, r As Long
    Set data = N("tp_Data")
    v = data.Value
    For i = UBound(v, 1) To 1 Step -1
        If Len(CStr(v(i, 1))) > 0 Then last = i: Exit For
    Next i
    If last = 0 Then Notify "There is no trip to repeat yet.", True: Exit Sub
    If IsNumeric(v(last, 7)) And IsNumeric(v(last, 8)) And Len(CStr(v(last, 8))) > 0 Then
        dist = v(last, 8) - v(last, 7)
        v(last, 7) = LastOdometer(CStr(v(last, 2)))
        v(last, 8) = v(last, 7) + dist
    End If
    r = AppendRow("tp_Data", Array(Date, v(last, 2), v(last, 3), v(last, 4), v(last, 5), _
        v(last, 6), v(last, 7), v(last, 8), v(last, 9), v(last, 10)))
    If r = 0 Then Notify "The trip log is full.", True: Exit Sub
    Notify "Trip to " & v(last, 5) & " logged for today."
End Sub

' Start New Year: archive copy, carry odometers, clear trips.
Public Sub StartNewYear()
    Dim yr As Long, p As String, i As Long, lastOdo As Variant
    yr = N("mil_Year").Value
    If Not Confirm("Start " & (yr + 1) & "?" & vbCrLf & _
        "An archive copy of " & yr & " is saved first, then the trips are cleared.") Then Exit Sub
    p = PickSavePath("Mileage Log " & yr & " (archive).xlsm", _
                     "Excel Macro-Enabled Workbook (*.xlsm), *.xlsm")
    If Len(p) = 0 Then
        If Not Confirm("No archive copy was saved. Continue anyway?") Then Exit Sub
    Else
        ThisWorkbook.SaveCopyAs p
    End If
    Application.Calculate
    lastOdo = N("ys_LastOdo").Value
    UnprotectSheet N("mil_Year").Worksheet
    For i = 1 To UBound(lastOdo, 1)
        If IsNumeric(lastOdo(i, 1)) And Len(CStr(lastOdo(i, 1))) > 0 Then
            If lastOdo(i, 1) > 0 Then N("mil_StartOdo").Cells(i, 1).Value = lastOdo(i, 1)
        End If
    Next i
    N("mil_Year").Value = yr + 1
    ProtectSheet N("mil_Year").Worksheet
    UnprotectSheet N("tp_Data").Worksheet
    N("tp_Data").ClearContents
    ProtectSheet N("tp_Data").Worksheet
    Notify "Ready for " & (yr + 1) & ". Starting odometers were updated."
End Sub

Public Sub ExportMileageSummary()
    ExportReport "Year Summary", "Mileage Summary " & N("mil_Year").Value & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example trips? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example trips removed. Check the rates and vehicles in Settings first."
End Sub
