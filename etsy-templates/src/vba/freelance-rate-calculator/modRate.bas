Attribute VB_Name = "modRate"
Option Explicit

' ============================================================================
' Rate & Quote Calculator macros. All calculations are formulas; macros only
' export and clear. Uses helpers from modCommon.
' ============================================================================

Public Sub ExportQuote()
    ExportReport "Project Quote", "Quote - " & N("qt_Client").Value & " - " & _
                 N("qt_Project").Value & ".pdf"
End Sub

Public Sub ClearSampleData()
    If Not Confirm("Delete the example costs and quote phases? This cannot be undone.") Then Exit Sub
    ClearSampleRanges
    Notify "Example data removed. Enter your own costs and phases."
End Sub
