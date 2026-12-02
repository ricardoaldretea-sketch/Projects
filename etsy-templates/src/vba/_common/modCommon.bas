Attribute VB_Name = "modCommon"
Option Explicit

' ============================================================================
' Shared helpers used by every template in this collection.
'
' SAFETY: this code only reads and writes cells of THIS workbook and, when you
' ask it to, saves a PDF or a copy of this workbook where YOU choose. It never
' connects to the internet, never runs other programs and never deletes files.
' ============================================================================

' Test mode: lets automated tests run the macros without dialog boxes.
Public gSilent As Boolean
Public gTestDir As String

Public Sub SetTestMode(ByVal silent As Boolean, Optional ByVal testDir As String = "")
    gSilent = silent
    gTestDir = testDir
End Sub

' Shows a message unless running in test mode.
Public Sub Notify(ByVal msg As String, Optional ByVal isError As Boolean = False)
    If gSilent Then Exit Sub
    If isError Then
        MsgBox msg, vbExclamation, ThisWorkbook.Name
    Else
        MsgBox msg, vbInformation, ThisWorkbook.Name
    End If
End Sub

' Asks Yes/No. Always "Yes" in test mode.
Public Function Confirm(ByVal msg As String) As Boolean
    If gSilent Then
        Confirm = True
    Else
        Confirm = (MsgBox(msg, vbQuestion + vbYesNo, ThisWorkbook.Name) = vbYes)
    End If
End Function

' Returns the range behind a workbook-level name, e.g. N("inv_Customer").
Public Function N(ByVal rangeName As String) As Range
    Set N = ThisWorkbook.Names(rangeName).RefersToRange
End Function

' Sheets are protected WITHOUT a password. Macros unprotect, edit, re-protect.
Public Sub UnprotectSheet(ByVal ws As Worksheet)
    ws.Unprotect
End Sub

Public Sub ProtectSheet(ByVal ws As Worksheet)
    ws.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, _
        AllowFormattingCells:=True, AllowFormattingColumns:=True, _
        AllowFormattingRows:=True, AllowFiltering:=True
    ws.EnableSelection = xlNoRestrictions
End Sub

' First empty row in the first column of a range (0 if the range is full).
Public Function NextEmptyRow(ByVal firstCol As Range) As Long
    Dim c As Range
    For Each c In firstCol.Columns(1).Cells
        If Len(CStr(c.Value)) = 0 Then
            NextEmptyRow = c.Row
            Exit Function
        End If
    Next c
    NextEmptyRow = 0
End Function

' Removes characters Windows does not allow in file names.
Public Function SafeFileName(ByVal s As String) As String
    Dim bad As Variant, ch As Variant
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In bad
        s = Replace(s, ch, "-")
    Next ch
    SafeFileName = Trim$(s)
End Function

' Folder of this workbook (or Documents if it was never saved).
Public Function DefaultFolder() As String
    If Len(ThisWorkbook.Path) > 0 Then
        DefaultFolder = ThisWorkbook.Path
    Else
        DefaultFolder = CurDir$
    End If
End Function

' Asks where to save a file. Returns "" if the user cancels.
Public Function PickSavePath(ByVal defaultName As String, ByVal filterText As String) As String
    Dim f As Variant
    defaultName = SafeFileName(defaultName)
    If gSilent Then
        PickSavePath = gTestDir & Application.PathSeparator & defaultName
        Exit Function
    End If
    f = Application.GetSaveAsFilename( _
        InitialFileName:=DefaultFolder() & Application.PathSeparator & defaultName, _
        FileFilter:=filterText)
    If VarType(f) = vbBoolean Then
        PickSavePath = ""
    Else
        PickSavePath = CStr(f)
    End If
End Function

' Saves one sheet as PDF. Returns True on success.
Public Function ExportSheetPdf(ByVal ws As Worksheet, ByVal defaultName As String, _
                               Optional ByRef savedPath As String) As Boolean
    Dim p As String
    p = PickSavePath(defaultName, "PDF Files (*.pdf), *.pdf")
    If Len(p) = 0 Then Exit Function
    If LCase$(Right$(p, 4)) <> ".pdf" Then p = p & ".pdf"
    On Error GoTo Failed
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=p, Quality:=xlQualityStandard, _
        IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=Not gSilent
    savedPath = p
    ExportSheetPdf = True
    Exit Function
Failed:
    Notify "Could not save the PDF:" & vbCrLf & Err.Description, True
End Function

' Clears every range whose name starts with "smp_" (the example data).
Public Sub ClearSampleRanges()
    Dim nm As Name, rng As Range, ws As Worksheet
    For Each nm In ThisWorkbook.Names
        If LCase$(Left$(nm.Name, 4)) = "smp_" Then
            Set rng = nm.RefersToRange
            Set ws = rng.Worksheet
            UnprotectSheet ws
            rng.ClearContents
            ProtectSheet ws
        End If
    Next nm
End Sub

' Re-applies protection on every sheet (used after bulk edits).
Public Sub ProtectAll()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ProtectSheet ws
    Next ws
End Sub

' Writes one row of values into the first empty row of a named input range.
' Returns the sheet row used (0 if the range is full).
Public Function AppendRow(ByVal dataName As String, ByVal values As Variant) As Long
    Dim rng As Range, r As Long, i As Long
    Set rng = N(dataName)
    r = NextEmptyRow(rng.Columns(1))
    If r = 0 Then Exit Function
    UnprotectSheet rng.Worksheet
    For i = LBound(values) To UBound(values)
        rng.Worksheet.Cells(r, rng.Column + i - LBound(values)).Value = values(i)
    Next i
    ProtectSheet rng.Worksheet
    AppendRow = r
End Function

' Moves rows of a named input range whose column keyCol (1-based) equals keyValue
' into another named range with the same width (e.g. an Archive sheet), then closes
' the gaps. Only values move; formulas beside the ranges are untouched.
' Returns the number of rows moved.
Public Function ArchiveRows(ByVal dataName As String, ByVal keyCol As Long, _
                            ByVal keyValue As String, ByVal archiveName As String) As Long
    Dim src As Range, dst As Range, v As Variant, keep() As Variant
    Dim i As Long, j As Long, nKeep As Long, nMoved As Long, r As Long
    Set src = N(dataName)
    Set dst = N(archiveName)
    v = src.Value
    ReDim keep(1 To UBound(v, 1), 1 To UBound(v, 2))
    UnprotectSheet dst.Worksheet
    UnprotectSheet src.Worksheet
    For i = 1 To UBound(v, 1)
        If Len(CStr(v(i, 1))) > 0 Then
            r = 0
            If CStr(v(i, keyCol)) = keyValue Then r = NextEmptyRow(dst.Columns(1))
            If r > 0 Then   ' archive full (r = 0): the row simply stays where it is
                For j = 1 To UBound(v, 2)
                    dst.Worksheet.Cells(r, dst.Column + j - 1).Value = v(i, j)
                Next j
                nMoved = nMoved + 1
            Else
                nKeep = nKeep + 1
                For j = 1 To UBound(v, 2)
                    keep(nKeep, j) = v(i, j)
                Next j
            End If
        End If
    Next i
    src.ClearContents
    If nKeep > 0 Then src.Resize(nKeep).Value = keep
    ProtectSheet src.Worksheet
    ProtectSheet dst.Worksheet
    ArchiveRows = nMoved
End Function

' Exports any sheet as PDF and tells the user where it went.
Public Sub ExportReport(ByVal sheetName As String, ByVal fileName As String)
    Dim p As String
    If ExportSheetPdf(ThisWorkbook.Worksheets(sheetName), fileName, p) Then Notify "Saved: " & p
End Sub

Public Sub GoToSheet(ByVal sheetName As String)
    SafeSelect ThisWorkbook.Worksheets(sheetName).Range("A1")
End Sub

' Moves the cursor to a cell for convenience. Selecting fails when the sheet
' is not active or Excel is hidden, so errors are ignored and it is skipped in
' test mode: moving the cursor must never stop a macro.
Public Sub SafeSelect(ByVal target As Range)
    If gSilent Then Exit Sub
    On Error Resume Next
    target.Worksheet.Activate
    target.Select
    On Error GoTo 0
End Sub
