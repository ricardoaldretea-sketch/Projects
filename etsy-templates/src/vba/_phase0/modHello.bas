Attribute VB_Name = "modHello"
Option Explicit

' Phase 0 smoke test. Writes a greeting and a timestamp on the "Start" sheet.
' Safe by design: touches only cells inside this workbook.

Public Sub HelloWorld()
    With ThisWorkbook.Worksheets("Start")
        .Range("B4").Value = "Hello from VBA"
        .Range("B5").Value = Now
        .Range("B5").NumberFormat = "yyyy-mm-dd hh:mm:ss"
    End With
End Sub

' Returns a value so the Python test can check Application.Run round-trips.
Public Function HelloValue() As String
    HelloValue = "Hello from VBA"
End Function
