Option Explicit

' =====================================================================
'  SAP EAC Update - runs the EAC process in SAP for multiple projects
'
'  Reads the "SAP Input" sheet through named ranges:
'    SAP_Month     Reporting Month (period)        -> applies to ALL
'    SAP_Year      Reporting Year (reference only)
'    SAP_Version   Target Version (e.g. WI7)       -> applies to ALL
'    SAP_Beem      Do your program use BEEM? Yes/No -> applies to ALL
'    SAP_Date      Last Fiscal Day Month (BEEM = Yes only)
'    SAP_Projects  Project ID list (blank cells are skipped)
'  Columns G (SAP Status) and H (Last Update) are written by the macro.
'
'  Buttons:
'    RunSAP       runs the process and APPLIES changes in SAP
'    TestSAP      fills the SAP screens WITHOUT executing anything
'    ClearStatus  clears SAP Status and Last Update
' =====================================================================

Private Const ST_OK As String = "Completed"
Private Const ST_RUNNING As String = "In progress..."
Private Const APP_TITLE As String = "SAP EAC Update"

Public Sub RunSAP()
    RunProcess False
End Sub

Public Sub TestSAP()
    RunProcess True
End Sub

Public Sub ClearStatus()
    With ThisWorkbook.Names("SAP_Projects").RefersToRange
        .Offset(0, 4).Resize(, 2).ClearContents
    End With
End Sub

' =====================================================================
'  Main process
' =====================================================================
Private Sub RunProcess(ByVal testMode As Boolean)
    Dim period As String, version As String, beemTxt As String, fiscalDate As String
    Dim usesBeem As Boolean
    Dim list As Range, c As Range
    Dim projCells As Collection, cel As Variant
    Dim seen As String, id As String
    Dim completed As Long, skipDone As Boolean, resp As VbMsgBoxResult
    Dim session As Object
    Dim n As Long, total As Long, done As Long
    Dim current As Range, errTxt As String

    ' ---------- Read and validate input ----------
    period = Trim(CStr(NamedCell("SAP_Month").Value))
    version = UCase(Trim(CStr(NamedCell("SAP_Version").Value)))
    beemTxt = UCase(Trim(CStr(NamedCell("SAP_Beem").Value)))

    If period = "" Or Not IsNumeric(period) Then
        Warn "Reporting Month must be a number from 1 to 12.": Exit Sub
    End If
    If CLng(period) < 1 Or CLng(period) > 12 Then
        Warn "Reporting Month must be a number from 1 to 12.": Exit Sub
    End If
    If version = "" Then
        Warn "Target Version is missing (e.g. WI7).": Exit Sub
    End If
    If beemTxt <> "YES" And beemTxt <> "NO" Then
        Warn "Select Yes or No in 'Do your program use BEEM?'.": Exit Sub
    End If
    usesBeem = (beemTxt = "YES")

    If VarType(NamedCell("SAP_Date").Value) = vbDate Then
        fiscalDate = Format(NamedCell("SAP_Date").Value, "mm/dd/yyyy")
    Else
        fiscalDate = Trim(CStr(NamedCell("SAP_Date").Value))
    End If
    If usesBeem And fiscalDate = "" Then
        Warn "BEEM = Yes: 'Last Fiscal Day Month' is required.": Exit Sub
    End If

    ' ---------- Project list ----------
    Set list = NamedCell("SAP_Projects")
    Set projCells = New Collection
    seen = "|"
    For Each c In list.Cells
        id = UCase(Trim(CStr(c.Value)))
        If id <> "" Then
            If InStr(seen, "|" & id & "|") > 0 Then
                c.Select
                Warn "Project " & id & " is duplicated. Please fix the list.": Exit Sub
            End If
            seen = seen & id & "|"
            projCells.Add c
            If c.Offset(0, 4).Value = ST_OK Then completed = completed + 1
        End If
    Next c

    If projCells.Count = 0 Then
        Warn "There are no projects in the Project ID list.": Exit Sub
    End If

    ' ---------- Confirmations ----------
    If Not testMode And completed > 0 Then
        resp = MsgBox(completed & " project(s) are already '" & ST_OK & "'." & vbCrLf & vbCrLf & _
                      "Yes = skip them (resume where it stopped)" & vbCrLf & _
                      "No = run ALL projects again" & vbCrLf & _
                      "Cancel = do nothing", vbYesNoCancel + vbQuestion, APP_TITLE)
        If resp = vbCancel Then Exit Sub
        skipDone = (resp = vbYes)
        If Not skipDone Then ClearStatus
    End If

    total = projCells.Count
    If skipDone Then total = total - completed

    resp = MsgBox(IIf(testMode, "TEST MODE - nothing will be executed in SAP." & vbCrLf & vbCrLf, "") & _
                  "Projects to process: " & total & vbCrLf & _
                  "Reporting Month: " & period & vbCrLf & _
                  "Target Version: " & version & vbCrLf & _
                  "BEEM: " & IIf(usesBeem, "Yes (date " & fiscalDate & ")", "No") & vbCrLf & vbCrLf & _
                  "SAP must be open on the /DSN/010H menu tree." & vbCrLf & _
                  "Continue?", vbOKCancel + IIf(testMode, vbInformation, vbExclamation), _
                  IIf(testMode, APP_TITLE & " - TEST", APP_TITLE))
    If resp = vbCancel Then Exit Sub

    ' ---------- Connect to SAP ----------
    Set session = ConnectSAP()
    If session Is Nothing Then Exit Sub
    session.findById("wnd[0]").resizeWorkingPane 142, 25, False

    ' ---------- One loop per project ----------
    On Error GoTo Failed
    For Each cel In projCells
        Set current = cel
        id = UCase(Trim(CStr(current.Value)))
        If skipDone And current.Offset(0, 4).Value = ST_OK Then GoTo NextProject

        n = n + 1
        Application.StatusBar = IIf(testMode, "TEST ", "") & "SAP: project " & n & " of " & _
                                total & " (" & id & ")"
        If Not testMode Then SetStatus current, ST_RUNNING

        ProcessProject session, id, version, period, usesBeem, fiscalDate, testMode, _
                       "Project " & n & " of " & total & ": " & id

        If Not testMode Then SetStatus current, ST_OK
        done = done + 1
NextProject:
    Next cel
    On Error GoTo 0

    Application.StatusBar = False
    MsgBox IIf(testMode, "TEST finished. Nothing was applied in SAP." & vbCrLf, "Process finished." & vbCrLf) & _
           done & " project(s) " & IIf(testMode, "reviewed", "completed") & ".", _
           vbInformation + vbSystemModal, APP_TITLE
    Exit Sub

Failed:
    errTxt = Err.Description
    Application.StatusBar = False
    If Not testMode Then SetStatus current, "Error: " & errTxt
    MsgBox "Stopped at project " & id & " (" & n & " of " & total & ")." & vbCrLf & _
           "Reason: " & errTxt & vbCrLf & vbCrLf & _
           IIf(testMode, "Nothing was executed. ", "Projects marked 'Completed' were already applied. ") & _
           "Check SAP and go back to the menu tree with the Back button." & _
           IIf(testMode, "", vbCrLf & "When you run it again, choose 'Yes' to skip completed projects."), _
           vbCritical + vbSystemModal, APP_TITLE
End Sub

' =====================================================================
'  Process for ONE project. Starts and ends on the menu tree.
'  testMode = True -> fills the screens but does NOT execute (F8) or confirm.
' =====================================================================
Private Sub ProcessProject(ses As Object, project As String, version As String, _
                           period As String, usesBeem As Boolean, fiscalDate As String, _
                           testMode As Boolean, stepTitle As String)
    With ses
        ' --- 1) Copy Between Plans ---
        OpenNode ses, "F00045"
        ClearSelections ses
        .findById("wnd[0]/usr/ctxtCN_PROJN-LOW").Text = project
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/radP_STP2").Select
        .findById("wnd[0]/usr/ctxtP_ECVSN").SetFocus
        .findById("wnd[0]").sendVKey 4
        .findById("wnd[1]/usr/lbl[1,4]").SetFocus
        .findById("wnd[1]").sendVKey 2
        .findById("wnd[0]/usr/ctxtS_TGVSN-LOW").Text = version
        .findById("wnd[0]").sendVKey 0
        ExecuteStep ses, testMode, 1, stepTitle & vbCrLf & "1) Copy Between Plans" & vbCrLf & _
                    "Project: " & project & " / Target Version: " & version

        ' --- Report YPSDSNPMBKRPT ---
        RunReport ses, version
        .findById("wnd[0]/tbar[0]/btn[15]").press

        If Not testMode Then
            OpenNode ses, "F00043"
            GoBack ses, 1
        End If

        ' --- 2) Snapshot ---
        OpenNode ses, "F00044"
        SetProject ses, project
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtP_FUPER").Text = "100"
        .findById("wnd[0]/usr/ctxtP_PERIO").Text = period
        .findById("wnd[0]").sendVKey 0
        ExecuteStep ses, testMode, 2, stepTitle & vbCrLf & "2) Snapshot" & vbCrLf & _
                    "Factor: 100 / Period: " & period

        ' --- 3) EAC Creation ---
        OpenNode ses, "F00046"
        ClearSelections ses
        SetProject ses, project
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/radP_ETC4").Select
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtP_SNDAT").SetFocus
        .findById("wnd[0]").sendVKey 4
        .findById("wnd[1]").sendVKey 2
        .findById("wnd[0]").sendVKey 0

        If usesBeem Then
            ' ===== BEEM = YES: snapshot only =====
            ExecuteStep ses, testMode, 0, stepTitle & vbCrLf & "3) EAC Creation - BEEM Yes" & _
                        vbCrLf & "Snapshot only"

            ' --- 4) Copy Between Plans (Target Version -> EAC) ---
            OpenNode ses, "F00045"
            ClearSelections ses
            SetProject ses, project
            .findById("wnd[0]").sendVKey 0
            .findById("wnd[0]/usr/radP_STP2").Select
            .findById("wnd[0]/usr/ctxtP_ECVSN").Text = version
            .findById("wnd[0]/usr/ctxtS_TGVSN-LOW").Text = "EAC"
            .findById("wnd[0]").sendVKey 0
            .findById("wnd[0]/usr/chkP_SADJ").Selected = False
            .findById("wnd[0]/usr/radP_SNOACT").Select
            .findById("wnd[0]/usr/ctxtP_FRDAT").Text = fiscalDate
            .findById("wnd[0]").sendVKey 0
            ExecuteStep ses, testMode, 0, stepTitle & vbCrLf & "4) Copy Between Plans (" & version & _
                        " -> EAC) - BEEM Yes" & vbCrLf & "Date: " & fiscalDate
        Else
            ' ===== BEEM = NO: EAC version + Hold future plan =====
            .findById("wnd[0]/usr/radP_ETC4").SetFocus
            .findById("wnd[0]/usr/radP_ETC4").Select
            .findById("wnd[0]/usr/ctxtP_ECVSN1").SetFocus
            .findById("wnd[0]").sendVKey 4
            .findById("wnd[1]/usr/lbl[1,4]").SetFocus
            .findById("wnd[1]").sendVKey 2
            .findById("wnd[0]/usr/chkP_HOLD").Selected = True
            .findById("wnd[0]/usr/chkP_HOLD").SetFocus
            ExecuteStep ses, testMode, 0, stepTitle & vbCrLf & "3) EAC Creation - BEEM No" & _
                        vbCrLf & "EAC version + Hold future plan"
        End If

        ' --- Final report YPSDSNPMBKRPT ---
        RunReport ses, version
        .findById("wnd[0]/tbar[0]/btn[15]").press
    End With
End Sub

' Executes (F8) the current screen and goes back to the menu tree.
' confirm: 0 = no pop-up, 1 = always press "Yes", 2 = press "Yes" only if it appears.
' In test mode it does NOT execute: shows what was filled and goes back once.
Private Sub ExecuteStep(ses As Object, testMode As Boolean, confirm As Integer, msg As String)
    If testMode Then
        PauseTest msg
        GoBack ses, 1
    Else
        ses.findById("wnd[0]/tbar[1]/btn[8]").press
        If confirm = 1 Then ses.findById("wnd[1]/usr/btnBUTTON_1").press
        If confirm = 2 Then ConfirmPopup ses
        GoBack ses, 2
    End If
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

Private Sub SetStatus(cell As Range, msg As String)
    If cell Is Nothing Then Exit Sub
    cell.Offset(0, 4).Value = msg
    cell.Offset(0, 5).Value = Now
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

Private Sub PauseTest(msg As String)
    If MsgBox(msg & vbCrLf & vbCrLf & "Check SAP." & vbCrLf & _
              "OK = continue   /   Cancel = stop", _
              vbOKCancel + vbInformation + vbSystemModal, "TEST MODE") = vbCancel Then
        Err.Raise vbObjectError + 1, , "Stopped by user"
    End If
End Sub

Private Sub OpenNode(ses As Object, node As String)
    With ses.findById("wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell")
        .selectedNode = node
        .doubleClickNode node
    End With
End Sub

Private Sub ClearSelections(ses As Object)
    ' Clears WBS, Network/order and Activity left over from other users
    With ses
        .findById("wnd[0]/usr/ctxtCN_PSPNR-LOW").Text = ""
        .findById("wnd[0]/usr/ctxtCN_NETNR-LOW").Text = ""
        .findById("wnd[0]/usr/ctxtCN_ACTVT-LOW").Text = ""
    End With
End Sub

Private Sub SetProject(ses As Object, project As String)
    ' Writes the project only if the screen has a Project field
    Dim fld As Object
    Set fld = ses.findById("wnd[0]/usr/ctxtCN_PROJN-LOW", False)
    If Not fld Is Nothing Then fld.Text = project
End Sub

Private Sub GoBack(ses As Object, times As Integer)
    Dim i As Integer
    For i = 1 To times
        ses.findById("wnd[0]/tbar[0]/btn[15]").press
    Next i
End Sub

Private Sub ConfirmPopup(ses As Object)
    Application.Wait Now + TimeSerial(0, 0, 1)
    If ses.Children.Count > 1 Then
        ses.findById("wnd[1]/usr/btnBUTTON_1").press
    End If
End Sub

Private Sub RunReport(ses As Object, version As String)
    With ses
        .findById("wnd[0]/tbar[0]/okcd").Text = "YPSDSNPMBKRPT"
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtPAR_07").Text = version
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/tbar[1]/btn[8]").press
        .findById("wnd[0]/usr/cntlCONTAINER/shellcont/shell/shellcont[1]/shell/shellcont[1]/shell/shellcont[1]/shell").topNode = "          2"
        .findById("wnd[0]/tbar[0]/btn[15]").press
        .findById("wnd[1]/usr/btnSPOP-OPTION1").press
    End With
End Sub
