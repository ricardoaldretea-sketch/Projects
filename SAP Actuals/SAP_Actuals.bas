Option Explicit

' =====================================================================
'  SAP Actuals - runs YPSACTUALS, exports the result to Excel,
'  cleans the table and builds a pivot table.
'
'  Reads the "Actuals Input" sheet through named ranges:
'    ACT_Overview  Checkbox. TRUE = all projects in ONE SAP run and ONE file
'                  (overview, pivot by Project definition).
'                  FALSE = one SAP run and one file per row (detailed pivot).
'    ACT_Names     Show names of people charging? Yes/No (one-file-per-row mode)
'    ACT_From      Posting date from (optional)
'    ACT_To        Posting date to   (optional)
'    ACT_Folder    Export folder (blank = "SAP Actuals Exports" next to this file)
'    ACT_Projects  Project ID column. Next columns of each row:
'                  +1 WBS Element, +2 Network, +3 Activity  (optional)
'                  +4 Status, +5 Output File, +6 Last Update (written by the macro)
'
'  Buttons: RunActuals (Run in SAP), ClearStatus
' =====================================================================

Private Const APP_TITLE As String = "SAP Actuals"
Private Const TCODE As String = "YPSACTUALS"
Private Const DB_PROFILE As String = "ZPS000000001"   ' Database profile SAP asks for when YPSACTUALS starts
Private Const ST_OK As String = "Done"
Private Const ST_RUNNING As String = "In progress..."
Private Const DEFAULT_FOLDER As String = "SAP Actuals Exports"

' =====================================================================
'  Run button: the Overview checkbox decides the mode
' =====================================================================
Public Sub RunActuals()
    If IsChecked(NamedCell("ACT_Overview").Value) Then
        RunOverview
    Else
        RunEachRow
    End If
End Sub

' =====================================================================
'  Detailed: one SAP run and one file per row
' =====================================================================
Private Sub RunEachRow()
    Dim showNames As Boolean, folder As String, dFrom As String, dTo As String
    Dim rowCells As Collection, r As Variant, c As Range, prjs As Collection
    Dim prj As String, wbs As String, net As String, act As String
    Dim session As Object
    Dim n As Long, total As Long, okCount As Long, errCount As Long
    Dim fileBase As String, exported As String, saved As String, errTxt As String

    If Not ReadSettings(showNames, folder, dFrom, dTo) Then Exit Sub
    Set rowCells = CollectRows()
    If rowCells Is Nothing Then Exit Sub
    total = rowCells.Count

    If MsgBox("Detailed: one file per row" & vbCrLf & vbCrLf & _
              "Rows to run: " & total & vbCrLf & _
              "Show names: " & IIf(showNames, "Yes", "No") & vbCrLf & _
              "Posting dates: " & DateText(dFrom, dTo) & vbCrLf & _
              "Export folder: " & folder & vbCrLf & vbCrLf & _
              "SAP GUI must be open and logged in. Do not use SAP or Excel while it runs." & vbCrLf & _
              "Continue?", vbOKCancel + vbInformation, APP_TITLE) = vbCancel Then Exit Sub

    Set session = ConnectSAP()
    If session Is Nothing Then Exit Sub
    session.findById("wnd[0]").maximize

    On Error GoTo RowFailed
    For Each r In rowCells
        Set c = r
        prj = CleanVal(c.Value)
        wbs = CleanVal(c.Offset(0, 1).Value)
        net = CleanVal(c.Offset(0, 2).Value)
        act = CleanVal(c.Offset(0, 3).Value)
        n = n + 1
        Application.StatusBar = "SAP Actuals: row " & n & " of " & total & " (" & prj & ")"
        SetStatus c, ST_RUNNING, ""

        Set prjs = New Collection
        prjs.Add prj
        fileBase = SafeName(prj & IIf(wbs <> "", "_" & wbs, "") & IIf(net <> "", "_" & net, "") & _
                            IIf(act <> "", "_" & act, "") & DateTag(dFrom, dTo))
        exported = RunExport(session, prjs, wbs, net, act, dFrom, dTo, folder, fileBase)
        saved = BuildReport(exported, folder, fileBase, IIf(showNames, "NAMES", "WBS"), _
                            prj & IIf(wbs <> "", " / WBS " & wbs, "") & IIf(net <> "", " / Network " & net, "") & _
                            IIf(act <> "", " / Activity " & act, ""), dFrom, dTo)

        SetStatus c, ST_OK, saved
        okCount = okCount + 1
NextRow:
    Next r
    On Error GoTo 0

    ResetSAP session
    Application.StatusBar = False
    MsgBox "Finished." & vbCrLf & okCount & " done, " & errCount & " with error." & vbCrLf & vbCrLf & _
           "Files are in:" & vbCrLf & folder, _
           IIf(errCount = 0, vbInformation, vbExclamation) + vbSystemModal, APP_TITLE
    Exit Sub

RowFailed:
    errTxt = Err.Description
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    SetStatus c, "Error: " & errTxt, ""
    errCount = errCount + 1
    ResetSAP session
    Resume NextRow
End Sub

' =====================================================================
'  Overview: all projects in one SAP run and one file, pivot by project
' =====================================================================
Private Sub RunOverview()
    Dim showNames As Boolean, folder As String, dFrom As String, dTo As String
    Dim rowCells As Collection, r As Variant, c As Range
    Dim prjs As Collection, seen As String, prj As String, ignored As Boolean
    Dim session As Object, fileBase As String, exported As String, saved As String, errTxt As String

    If Not ReadSettings(showNames, folder, dFrom, dTo) Then Exit Sub
    Set rowCells = CollectRows()
    If rowCells Is Nothing Then Exit Sub

    Set prjs = New Collection
    seen = "|"
    For Each r In rowCells
        Set c = r
        prj = CleanVal(c.Value)
        If InStr(seen, "|" & prj & "|") = 0 Then
            seen = seen & prj & "|"
            prjs.Add prj
        End If
        If CleanVal(c.Offset(0, 1).Value) & CleanVal(c.Offset(0, 2).Value) & CleanVal(c.Offset(0, 3).Value) <> "" Then
            ignored = True
        End If
    Next r

    If MsgBox("Overview: all projects in one file" & vbCrLf & vbCrLf & _
              "Projects: " & prjs.Count & vbCrLf & _
              "Posting dates: " & DateText(dFrom, dTo) & vbCrLf & _
              "Export folder: " & folder & vbCrLf & _
              IIf(ignored, vbCrLf & "Note: WBS Element, Network and Activity are ignored in the overview." & vbCrLf & _
                           "Uncheck Overview to get one detailed file per row." & vbCrLf, "") & _
              vbCrLf & "SAP GUI must be open and logged in. Do not use SAP or Excel while it runs." & vbCrLf & _
              "Continue?", vbOKCancel + vbInformation, APP_TITLE) = vbCancel Then Exit Sub

    Set session = ConnectSAP()
    If session Is Nothing Then Exit Sub
    session.findById("wnd[0]").maximize

    On Error GoTo Failed
    Application.StatusBar = "SAP Actuals: " & prjs.Count & " projects together"
    For Each r In rowCells
        Set c = r
        SetStatus c, ST_RUNNING, ""
    Next r

    fileBase = SafeName("Projects (" & prjs.Count & ")" & DateTag(dFrom, dTo))
    exported = RunExport(session, prjs, "", "", "", dFrom, dTo, folder, fileBase)
    saved = BuildReport(exported, folder, fileBase, "PROJECT", prjs.Count & " projects", dFrom, dTo)

    For Each r In rowCells
        Set c = r
        SetStatus c, ST_OK & " (overview)", saved
    Next r
    On Error GoTo 0

    ResetSAP session
    Application.StatusBar = False
    MsgBox "Finished. " & prjs.Count & " projects in one file:" & vbCrLf & saved, _
           vbInformation + vbSystemModal, APP_TITLE
    Exit Sub

Failed:
    errTxt = Err.Description
    On Error Resume Next
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Application.StatusBar = False
    For Each r In rowCells
        Set c = r
        SetStatus c, "Error: " & errTxt, ""
    Next r
    ResetSAP session
    MsgBox "Stopped." & vbCrLf & "Reason: " & errTxt, vbCritical + vbSystemModal, APP_TITLE
End Sub

Public Sub ClearStatus()
    With NamedCell("ACT_Projects").Offset(0, 4).Resize(, 3)
        .ClearHyperlinks
        .ClearContents
    End With
End Sub

' =====================================================================
'  Input
' =====================================================================
Private Function ReadSettings(showNames As Boolean, folder As String, _
                              dFrom As String, dTo As String) As Boolean
    Dim namesTxt As String, vFrom As Variant, vTo As Variant

    namesTxt = UCase(Trim(CStr(NamedCell("ACT_Names").Value)))
    If namesTxt <> "YES" And namesTxt <> "NO" Then
        Warn "Select Yes or No in 'Show names of people charging?'.": Exit Function
    End If
    showNames = (namesTxt = "YES")

    vFrom = NamedCell("ACT_From").Value
    vTo = NamedCell("ACT_To").Value
    dFrom = SapDate(vFrom)
    dTo = SapDate(vTo)
    If dFrom = "" And dTo <> "" Then
        Warn "Enter the 'Posting date from' too (or clear 'Posting date to').": Exit Function
    End If
    If VarType(vFrom) = vbDate And VarType(vTo) = vbDate Then
        If vTo < vFrom Then Warn "'Posting date to' is before 'Posting date from'.": Exit Function
    End If

    folder = ExportFolder()
    If Not EnsureFolder(folder) Then
        Warn "The export folder does not exist and could not be created:" & vbCrLf & folder: Exit Function
    End If
    ReadSettings = True
End Function

' Valid rows (Project ID filled); Nothing if the list has a problem
Private Function CollectRows() As Collection
    Dim c As Range, found As Collection, key As String, seen As String
    Dim prj As String, wbs As String, net As String, act As String

    Set found = New Collection
    seen = "|"
    For Each c In NamedCell("ACT_Projects").Cells
        prj = CleanVal(c.Value)
        wbs = CleanVal(c.Offset(0, 1).Value)
        net = CleanVal(c.Offset(0, 2).Value)
        act = CleanVal(c.Offset(0, 3).Value)
        If prj = "" And (wbs <> "" Or net <> "" Or act <> "") Then
            c.Select
            Warn "Row " & c.Row & ": Project ID is required (also when WBS Element, Network or Activity is used).": Exit Function
        End If
        If prj <> "" Then
            key = prj & "/" & wbs & "/" & net & "/" & act
            If InStr(seen, "|" & key & "|") > 0 Then
                c.Select
                Warn "Row " & c.Row & " is duplicated (" & key & "). Please fix the list.": Exit Function
            End If
            seen = seen & key & "|"
            found.Add c
        End If
    Next c

    If found.Count = 0 Then
        Warn "There are no rows to run. Enter at least one Project ID.": Exit Function
    End If
    Set CollectRows = found
End Function

' =====================================================================
'  SAP: run YPSACTUALS and export the grid to <folder>\<fileBase>.xlsx
'  1 project  -> typed in the Project field
'  2+ projects -> pasted in the Project multiple selection
' =====================================================================
Private Function RunExport(ses As Object, prjs As Collection, wbs As String, net As String, act As String, _
                           dFrom As String, dTo As String, folder As String, fileBase As String) As String
    Dim fullPath As String, grid As Object, pathFld As Object, oneProj As Boolean

    fullPath = folder & "\" & fileBase & ".xlsx"
    RemoveOldFile fullPath
    oneProj = (prjs.Count = 1)

    ' --- Selection screen (blank fields are cleared so no saved values are used) ---
    ResetSAP ses
    ses.findById("wnd[0]/tbar[0]/okcd").Text = "/n" & TCODE
    ses.findById("wnd[0]").sendVKey 0
    EnterDbProfile ses
    If oneProj Then
        SetSelection ses, CStr(prjs(1)), wbs, net, act, dFrom, dTo, True
        ses.findById("wnd[0]").sendVKey 0
        SetSelection ses, CStr(prjs(1)), wbs, net, act, dFrom, dTo, True   ' SAP can refill fields after Enter
    Else
        PasteProjects ses, prjs          ' multiple selection button + upload from clipboard
        SetSelection ses, "", "", "", "", dFrom, dTo, False
        ses.findById("wnd[0]").sendVKey 0
        SetSelection ses, "", "", "", "", dFrom, dTo, False
    End If
    ses.findById("wnd[0]/tbar[1]/btn[8]").press

    ' Information pop-up after executing -> OK
    If ses.Children.Count > 1 Then ses.findById("wnd[1]").sendVKey 0

    Set grid = ses.findById("wnd[0]/usr/cntlGRID1/shellcont/shell", False)
    If grid Is Nothing Then
        Err.Raise vbObjectError + 10, , "No data in SAP. " & StatusBarText(ses)
    End If

    ' --- Export to spreadsheet ---
    grid.currentCellRow = -1
    grid.selectColumn "PSPNR"
    grid.contextMenu
    grid.selectContextMenuItem "&XXL"

    ' Format pop-up (only if it appears) -> OK
    If ses.findById("wnd[1]/usr/ctxtDY_FILENAME", False) Is Nothing Then
        ses.findById("wnd[1]/tbar[0]/btn[0]").press
    End If

    Set pathFld = ses.findById("wnd[1]/usr/ctxtDY_PATH", False)
    If pathFld Is Nothing Then
        ses.findById("wnd[1]/usr/ctxtDY_FILENAME").Text = fullPath
    Else
        pathFld.Text = folder & "\"
        ses.findById("wnd[1]/usr/ctxtDY_FILENAME").Text = fileBase & ".xlsx"
    End If
    ses.findById("wnd[1]/tbar[0]/btn[0]").press      ' Generate

    If ses.Children.Count > 1 Then
        Err.Raise vbObjectError + 11, , "SAP could not save the file. " & StatusBarText(ses)
    End If

    WaitForFile fullPath, 60
    RunExport = fullPath
End Function

Private Sub SetSelection(ses As Object, prj As String, wbs As String, net As String, act As String, _
                         dFrom As String, dTo As String, setProject As Boolean)
    If setProject Then ses.findById("wnd[0]/usr/ctxtCN_PROJN-LOW").Text = prj
    SetField ses, "CN_PROJN-HIGH", ""
    SetField ses, "CN_PSPNR-LOW", wbs
    SetField ses, "CN_PSPNR-HIGH", ""
    SetField ses, "CN_NETNR-LOW", net
    SetField ses, "CN_NETNR-HIGH", ""
    SetField ses, "CN_ACTVT-LOW", act
    SetField ses, "CN_ACTVT-HIGH", ""
    If dFrom <> "" And ses.findById("wnd[0]/usr/ctxtS_BUDAT-LOW", False) Is Nothing Then
        Err.Raise vbObjectError + 13, , "Posting date field (S_BUDAT) not found in " & TCODE & "."
    End If
    SetField ses, "S_BUDAT-LOW", dFrom
    SetField ses, "S_BUDAT-HIGH", dTo
End Sub

' "Database profile" pop-up shown when YPSACTUALS starts -> ZPS000000001 + Enter
Private Sub EnterDbProfile(ses As Object)
    Dim fld As Object
    Set fld = ses.findById("wnd[1]/usr/ctxtTCNT-PROF_DB", False)
    If Not fld Is Nothing Then
        fld.Text = DB_PROFILE
        ses.findById("wnd[1]").sendVKey 0
    End If
    If ses.findById("wnd[0]/usr/ctxtCN_PROJN-LOW", False) Is Nothing Then
        Err.Raise vbObjectError + 14, , TCODE & " selection screen did not open. " & StatusBarText(ses)
    End If
End Sub

' Project multiple selection (button next to Project): copies the Project IDs to the
' clipboard, presses "Upload from clipboard" and then "Copy" so ALL projects are used.
Private Sub PasteProjects(ses As Object, prjs As Collection)
    Dim btn As Object, tmp As Workbook, i As Long, errNum As Long, errDesc As String, firstPrj As String

    ' 1) Project list -> clipboard (one ID per line) through a temporary workbook
    Application.ScreenUpdating = False
    Set tmp = Workbooks.Add
    With tmp.Worksheets(1)
        .Columns(1).NumberFormat = "@"
        For i = 1 To prjs.Count
            .Cells(i, 1).Value = CStr(prjs(i))
        Next i
        .Range(.Cells(1, 1), .Cells(prjs.Count, 1)).Copy
    End With

    ' 2) SAP: multiple selection -> delete old entries -> upload from clipboard -> copy
    On Error Resume Next
    ses.findById("wnd[0]/usr/ctxtCN_PROJN-LOW").Text = ""
    Set btn = ses.findById("wnd[0]/usr/btn%_CN_PROJN_%_APP_%-VALU_PUSH", False)
    If btn Is Nothing Then Set btn = ses.findById("wnd[0]/usr/btn%CN_PROJN%APP%-VALU_PUSH", False)
    If btn Is Nothing Then
        Err.Raise vbObjectError + 12, , "Multiple selection button for Project not found."
    Else
        btn.press
        If Err.Number = 0 Then
            ses.findById("wnd[1]/tbar[0]/btn[16]").press      ' Delete entire selection (old values)
            Err.Clear
            ses.findById("wnd[1]/tbar[0]/btn[24]").press      ' Upload from clipboard
        End If
        If Err.Number = 0 Then ses.findById("wnd[1]/tbar[0]/btn[8]").press   ' Copy
    End If
    errNum = Err.Number: errDesc = Err.Description
    firstPrj = ses.findById("wnd[0]/usr/ctxtCN_PROJN-LOW").Text
    On Error GoTo 0

    Application.CutCopyMode = False
    tmp.Close SaveChanges:=False
    ThisWorkbook.Activate
    Application.ScreenUpdating = True

    If errNum <> 0 Then Err.Raise vbObjectError + 12, , "Could not paste the project list in SAP: " & errDesc
    If ses.Children.Count > 1 Then
        ses.findById("wnd[1]").sendVKey 12
        Err.Raise vbObjectError + 12, , "Project multiple selection did not close. " & StatusBarText(ses)
    End If
    If UCase(Trim(firstPrj)) <> UCase(CStr(prjs(1))) Then
        Err.Raise vbObjectError + 12, , "The project list was not pasted in SAP (Project field shows '" & firstPrj & "')."
    End If
End Sub

' =====================================================================
'  Excel: clean the exported table and build the pivot table
'  layout: "WBS"     WBS Element > WBS Description > Op description
'          "NAMES"   WBS Description > Op description > Last Name > First Name
'          "PROJECT" Project definition
' =====================================================================
Private Function BuildReport(filePath As String, folder As String, fileBase As String, layout As String, _
                             title As String, dFrom As String, dTo As String) As String
    Dim wb As Workbook, ws As Worksheet, pws As Worksheet
    Dim lastRow As Long, lastCol As Long, i As Long, valCol As Long
    Dim fVal As String, f1 As String, f2 As String, f3 As String, f4 As String
    Dim pc As PivotCache, pt As PivotTable, df As PivotField
    Dim srcAddr As String, savePath As String

    ' --- Open the export (SAP may have opened it already) ---
    Set wb = FindOpenWorkbook(filePath)
    If wb Is Nothing Then
        Application.Wait Now + TimeSerial(0, 0, 3)
        Set wb = FindOpenWorkbook(filePath)
    End If
    Application.DisplayAlerts = False
    If wb Is Nothing Then Set wb = Workbooks.Open(filePath, UpdateLinks:=0)
    Application.ScreenUpdating = False

    Set ws = wb.Worksheets(1)
    On Error Resume Next
    ws.Name = "Data"
    On Error GoTo 0

    ' --- Clean the table ---
    If Application.WorksheetFunction.CountA(ws.Cells) = 0 Then
        Err.Raise vbObjectError + 20, , "The exported file is empty."
    End If
    lastRow = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    lastCol = ws.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column

    For i = lastRow To 2 Step -1                         ' remove empty rows
        If Application.WorksheetFunction.CountA(ws.Rows(i)) = 0 Then ws.Rows(i).Delete
    Next i
    lastRow = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    If lastRow < 2 Then Err.Raise vbObjectError + 21, , "The exported file has no data rows."

    FixHeaders ws, lastCol                               ' no blank or repeated headers

    fVal = HeaderName(ws, lastCol, "Val/CO Curr")
    Select Case layout
        Case "NAMES"
            f1 = HeaderName(ws, lastCol, "WBS Description")
            f2 = HeaderName(ws, lastCol, "Op description")
            f3 = HeaderName(ws, lastCol, "Last Name")
            f4 = HeaderName(ws, lastCol, "First Name")
        Case "WBS"
            f1 = HeaderName(ws, lastCol, "WBS Element")
            f2 = HeaderName(ws, lastCol, "WBS Description")
            f3 = HeaderName(ws, lastCol, "Op description")
        Case Else
            f1 = HeaderName(ws, lastCol, "Project definition")
    End Select

    valCol = HeaderCol(ws, lastCol, fVal)
    ToNumbers ws.Range(ws.Cells(2, valCol), ws.Cells(lastRow, valCol))

    With ws
        If .AutoFilterMode Then .AutoFilterMode = False
        .Range(.Cells(1, 1), .Cells(lastRow, lastCol)).AutoFilter
        .Rows(1).Font.Bold = True
        .Columns(valCol).NumberFormat = "#,##0.00_);(#,##0.00)"
        .Range(.Cells(1, 1), .Cells(1, lastCol)).EntireColumn.AutoFit
    End With

    ' --- Pivot table ---
    Set pws = wb.Worksheets.Add(Before:=ws)
    On Error Resume Next
    pws.Name = "Pivot"
    On Error GoTo 0

    srcAddr = "'" & ws.Name & "'!" & ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol)).Address(True, True, xlR1C1)
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=srcAddr)
    Set pt = pc.CreatePivotTable(TableDestination:=pws.Range("A4"), TableName:="ActualsPivot")

    With pt
        .RowAxisLayout xlCompactRow
        .RepeatAllLabels xlRepeatLabels
        .DisplayErrorString = False
        .NullString = ""
        .PivotCache.RefreshOnFileOpen = False
    End With

    Select Case layout
        Case "NAMES"
            AddRowField pt, f1, 1
            AddRowField pt, f2, 2
            AddRowField pt, f3, 3
            AddRowField pt, f4, 4
            pt.PivotFields(f3).LayoutForm = xlTabular
            pt.PivotFields(f4).LayoutForm = xlTabular
            NoSubtotals pt.PivotFields(f1)
            NoSubtotals pt.PivotFields(f2)
            NoSubtotals pt.PivotFields(f3)
            HideBlank pt.PivotFields(f1)
        Case "WBS"
            AddRowField pt, f1, 1
            AddRowField pt, f2, 2
            AddRowField pt, f3, 3
            NoSubtotals pt.PivotFields(f1)
            HideBlank pt.PivotFields(f1)
        Case Else
            AddRowField pt, f1, 1
            HideBlank pt.PivotFields(f1)
    End Select

    Set df = pt.AddDataField(pt.PivotFields(fVal), "Sum of " & fVal, xlSum)
    df.NumberFormat = "$#,##0.00_);($#,##0.00)"

    With pws
        .Range("A1").Value = "SAP Actuals - " & title
        .Range("A1").Font.Bold = True
        .Range("A1").Font.Size = 14
        .Range("A2").Value = "Posting dates: " & DateText(dFrom, dTo) & "   |   YPSACTUALS export " & _
                             Format(Now, "mm/dd/yyyy hh:mm") & IIf(layout = "NAMES", "   |   with names", "")
        .Range("A2").Font.Italic = True
        .Columns("A:F").AutoFit
        .Activate
        .Range("A1").Select
    End With
    Application.ScreenUpdating = True

    ' --- Save (same file; if SAP keeps it locked, save a copy) ---
    savePath = filePath
    On Error Resume Next
    wb.SaveAs Filename:=savePath, FileFormat:=xlOpenXMLWorkbook
    If Err.Number <> 0 Or wb.ReadOnly Then
        Err.Clear
        savePath = folder & "\" & fileBase & " - Pivot.xlsx"
        RemoveOldFile savePath
        wb.SaveAs Filename:=savePath, FileFormat:=xlOpenXMLWorkbook
    End If
    If Err.Number <> 0 Then
        savePath = ""
        Err.Clear
    End If
    On Error GoTo 0
    Application.DisplayAlerts = True

    If savePath = "" Then Err.Raise vbObjectError + 22, , "Pivot created but the file could not be saved."
    BuildReport = savePath
End Function

Private Sub FixHeaders(ws As Worksheet, lastCol As Long)
    Dim j As Long, k As Long, h As String, used As String
    used = "|"
    For j = 1 To lastCol
        h = Trim(CStr(ws.Cells(1, j).Value))
        If h = "" Then h = "Column " & j
        If InStr(used, "|" & LCase(h) & "|") > 0 Then
            k = 2
            Do While InStr(used, "|" & LCase(h & " (" & k & ")") & "|") > 0
                k = k + 1
            Loop
            h = h & " (" & k & ")"
        End If
        used = used & LCase(h) & "|"
        ws.Cells(1, j).Value = h
    Next j
End Sub

Private Function HeaderCol(ws As Worksheet, lastCol As Long, wanted As String) As Long
    Dim j As Long
    For j = 1 To lastCol
        If LCase(Trim(CStr(ws.Cells(1, j).Value))) = LCase(wanted) Then HeaderCol = j: Exit Function
    Next j
End Function

Private Function HeaderName(ws As Worksheet, lastCol As Long, wanted As String) As String
    Dim j As Long
    j = HeaderCol(ws, lastCol, wanted)
    If j = 0 Then Err.Raise vbObjectError + 23, , "Column '" & wanted & "' not found in the SAP export (check the ALV layout)."
    HeaderName = CStr(ws.Cells(1, j).Value)
End Function

Private Sub ToNumbers(rng As Range)
    ' Amounts exported as text (e.g. "1,234.56-") -> numbers
    Dim cell As Range, s As String, neg As Boolean
    For Each cell In rng.Cells
        If VarType(cell.Value) = vbString Then
            s = Trim(cell.Value)
            neg = (Right(s, 1) = "-")
            If neg Then s = Left(s, Len(s) - 1)
            If s <> "" And IsNumeric(s) Then cell.Value = CDbl(s) * IIf(neg, -1, 1)
        End If
    Next cell
End Sub

Private Sub AddRowField(pt As PivotTable, fieldName As String, pos As Long)
    With pt.PivotFields(fieldName)
        .Orientation = xlRowField
        .Position = pos
    End With
End Sub

Private Sub NoSubtotals(pf As PivotField)
    pf.Subtotals = Array(False, False, False, False, False, False, False, False, False, False, False, False)
End Sub

Private Sub HideBlank(pf As PivotField)
    Dim pi As PivotItem
    On Error Resume Next
    For Each pi In pf.PivotItems
        If pi.Name = "(blank)" Or Trim(pi.Name) = "" Then pi.Visible = False
    Next pi
End Sub

' =====================================================================
'  Helpers
' =====================================================================
Private Function NamedCell(rangeName As String) As Range
    Set NamedCell = ThisWorkbook.Names(rangeName).RefersToRange
End Function

Private Sub Warn(msg As String)
    MsgBox msg, vbExclamation, APP_TITLE
End Sub

' Checkbox cell (TRUE/FALSE); also accepts Yes / X typed by hand
Private Function IsChecked(v As Variant) As Boolean
    Dim t As String
    If VarType(v) = vbBoolean Then
        IsChecked = v
    Else
        t = UCase(Trim(CStr(v)))
        IsChecked = (t = "TRUE" Or t = "YES" Or t = "X" Or t = "1" Or t = "VERDADERO")
    End If
End Function

Private Function CleanVal(v As Variant) As String
    CleanVal = UCase(Trim(CStr(v)))
End Function

' Date for the SAP field (mm/dd/yyyy); text is passed as typed
Private Function SapDate(v As Variant) As String
    If VarType(v) = vbDate Then
        SapDate = Format(v, "mm/dd/yyyy")
    Else
        SapDate = Trim(CStr(v))
    End If
End Function

Private Function DateText(dFrom As String, dTo As String) As String
    If dFrom = "" Then
        DateText = "all"
    ElseIf dTo = "" Then
        DateText = dFrom
    Else
        DateText = dFrom & " - " & dTo
    End If
End Function

Private Function DateTag(dFrom As String, dTo As String) As String
    If dFrom <> "" Then DateTag = " " & dFrom & IIf(dTo <> "", " to " & dTo, "")
End Function

Private Function ExportFolder() As String
    Dim f As String
    f = Trim(CStr(NamedCell("ACT_Folder").Value))
    If f = "" Then
        If LCase(Left(ThisWorkbook.Path, 4)) = "http" Or ThisWorkbook.Path = "" Then
            f = Environ("USERPROFILE") & "\Documents\" & DEFAULT_FOLDER     ' file opened from OneDrive/SharePoint
        Else
            f = ThisWorkbook.Path & "\" & DEFAULT_FOLDER
        End If
    End If
    Do While Right(f, 1) = "\"
        f = Left(f, Len(f) - 1)
    Loop
    ExportFolder = f
End Function

Private Function EnsureFolder(p As String) As Boolean
    On Error Resume Next
    If Dir(p, vbDirectory) = "" Then MkDir p
    EnsureFolder = (Dir(p, vbDirectory) <> "")
End Function

Private Function SafeName(s As String) As String
    Dim ch As Variant
    SafeName = s
    For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        SafeName = Replace(SafeName, ch, "-")
    Next ch
End Function

Private Sub SetStatus(c As Range, msg As String, filePath As String)
    c.Offset(0, 4).Value = msg
    c.Offset(0, 5).ClearHyperlinks
    c.Offset(0, 5).ClearContents
    If filePath <> "" Then
        c.Worksheet.Hyperlinks.Add Anchor:=c.Offset(0, 5), Address:=filePath, _
                                   TextToDisplay:=Mid(filePath, InStrRev(filePath, "\") + 1)
    End If
    c.Offset(0, 6).Value = Now
End Sub

Private Function FindOpenWorkbook(filePath As String) As Workbook
    Dim w As Workbook, fName As String
    fName = LCase(Mid(filePath, InStrRev(filePath, "\") + 1))
    For Each w In Application.Workbooks
        If LCase(w.FullName) = LCase(filePath) Or LCase(w.Name) = fName Then
            Set FindOpenWorkbook = w
            Exit Function
        End If
    Next w
End Function

Private Sub RemoveOldFile(filePath As String)
    Dim w As Workbook
    Set w = FindOpenWorkbook(filePath)
    If Not w Is Nothing Then w.Close SaveChanges:=False
    If Dir(filePath) <> "" Then
        On Error Resume Next
        Kill filePath
        On Error GoTo 0
        If Dir(filePath) <> "" Then
            Err.Raise vbObjectError + 30, , "Close this file first: " & filePath
        End If
    End If
End Sub

Private Sub WaitForFile(filePath As String, maxSeconds As Long)
    Dim limit As Date, lastSize As Long, fSize As Long
    limit = Now + TimeSerial(0, 0, maxSeconds)
    lastSize = -1
    Do
        If Dir(filePath) <> "" Then
            fSize = FileLen(filePath)
            If fSize > 0 And fSize = lastSize Then Exit Sub
            lastSize = fSize
        End If
        Application.Wait Now + TimeSerial(0, 0, 1)
        DoEvents
    Loop While Now < limit
    Err.Raise vbObjectError + 31, , "The exported file was not created: " & filePath
End Sub

Private Function ConnectSAP() As Object
    Dim SapGuiAuto As Object, sapApp As Object, conn As Object
    On Error Resume Next
    Set SapGuiAuto = GetObject("SAPGUI")
    If Not SapGuiAuto Is Nothing Then Set sapApp = SapGuiAuto.GetScriptingEngine
    If Not sapApp Is Nothing Then Set conn = sapApp.Children(0)
    If Not conn Is Nothing Then Set ConnectSAP = conn.Children(0)
    On Error GoTo 0
    If ConnectSAP Is Nothing Then
        Warn "Could not connect to SAP." & vbCrLf & _
             "Open SAP GUI, log in and make sure SAP GUI Scripting is enabled."
    End If
End Function

Private Sub ResetSAP(ses As Object)
    ' Closes any pop-up and goes back to the SAP start screen
    Dim i As Integer
    On Error Resume Next
    For i = 1 To 5
        If ses.Children.Count <= 1 Then Exit For
        ses.findById("wnd[" & (ses.Children.Count - 1) & "]").sendVKey 12
    Next i
    ses.findById("wnd[0]/tbar[0]/okcd").Text = "/n"
    ses.findById("wnd[0]").sendVKey 0
End Sub

Private Sub SetField(ses As Object, fieldName As String, txt As String)
    Dim fld As Object
    Set fld = ses.findById("wnd[0]/usr/ctxt" & fieldName, False)
    If Not fld Is Nothing Then fld.Text = txt
End Sub

Private Function StatusBarText(ses As Object) As String
    On Error Resume Next
    StatusBarText = ses.findById("wnd[0]/sbar").Text
End Function
