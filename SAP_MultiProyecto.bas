Option Explicit

' =====================================================================
'  Macro1 - Repite el proceso SAP para cada proyecto escrito en C2:C17
'
'  Hoja "Sheet2":
'    A2       Periodo (ej. 10)               -> aplica a TODOS los proyectos
'    C2:C17   Project IDs (EC-XXXXXX)        -> 1 a 16 proyectos; las celdas
'                                               vacias se saltan
'    D2       Target version (ej. WI7)       -> aplica a TODOS
'    E2       Beem: Yes / No                 -> aplica a TODOS
'    F2       Fecha (solo si Beem = Yes)     -> aplica a TODOS
'
'  Antes de correrla: SAP debe estar en la pantalla del arbol de nodos
'  (/DSN/010H), igual que con la macro de un solo proyecto.
' =====================================================================

Private Const PRIMERA_FILA As Long = 2
Private Const ULTIMA_FILA As Long = 17

Sub Macro1()
    Dim SapGuiAuto As Object, sapApp As Object
    Dim connection As Object, session As Object
    Dim version As String, periodo As String
    Dim usaBeem As Boolean, fechaColor As String
    Dim proyectos As Collection, proyecto As Variant
    Dim fila As Long, valor As String
    Dim hechos As String, actual As String, n As Long

    ' ---------- Leer datos del Excel ----------
    Set proyectos = New Collection
    With ThisWorkbook.Sheets("Sheet2")
        periodo = Trim(.Range("A2").Value)
        version = Trim(.Range("D2").Value)
        usaBeem = (UCase(Trim(.Range("E2").Value)) = "YES")

        If VarType(.Range("F2").Value) = vbDate Then
            fechaColor = Format(.Range("F2").Value, "mm/dd/yyyy")
        Else
            fechaColor = Trim(.Range("F2").Value)
        End If

        ' Solo las celdas de C2:C17 que tengan algo escrito
        For fila = PRIMERA_FILA To ULTIMA_FILA
            valor = Trim(CStr(.Cells(fila, "C").Value))
            If valor <> "" Then proyectos.Add valor
        Next fila
    End With

    If proyectos.Count = 0 Then
        MsgBox "No hay proyectos en C2:C17.", vbExclamation
        Exit Sub
    End If

    If usaBeem And fechaColor = "" Then
        MsgBox "Beem = Yes pero F2 (fecha) esta vacia.", vbExclamation
        Exit Sub
    End If

    ' ---------- Conectar a SAP ----------
    Set SapGuiAuto = GetObject("SAPGUI")
    Set sapApp = SapGuiAuto.GetScriptingEngine
    Set connection = sapApp.Children(0)
    Set session = connection.Children(0)

    session.findById("wnd[0]").resizeWorkingPane 142, 25, False

    ' ---------- Un ciclo por proyecto ----------
    On Error GoTo FalloProyecto
    For Each proyecto In proyectos
        actual = CStr(proyecto)
        n = n + 1
        ThisWorkbook.Application.StatusBar = "SAP: proyecto " & n & " de " & _
                                             proyectos.Count & " (" & actual & ")"

        ProcesarProyecto session, actual, version, periodo, usaBeem, fechaColor

        hechos = hechos & vbCrLf & "  " & actual
    Next proyecto
    On Error GoTo 0

    ThisWorkbook.Application.StatusBar = False
    MsgBox "Proceso terminado (" & proyectos.Count & " proyecto(s), Beem = " & _
           IIf(usaBeem, "Yes", "No") & "):" & hechos, vbInformation
    Exit Sub

FalloProyecto:
    ThisWorkbook.Application.StatusBar = False
    MsgBox "Se detuvo en el proyecto " & actual & " (" & n & " de " & proyectos.Count & ")." & _
           vbCrLf & "Error: " & Err.Description & vbCrLf & vbCrLf & _
           "Terminados:" & IIf(hechos = "", " ninguno", hechos) & vbCrLf & vbCrLf & _
           "Revisa SAP, regresa al arbol de nodos y borra de C los proyectos ya terminados " & _
           "antes de volver a correr la macro.", vbCritical
End Sub

' =====================================================================
'  Proceso completo para UN proyecto (es el mismo que tenias antes)
'  Empieza y termina en la pantalla del arbol de nodos.
' =====================================================================
Private Sub ProcesarProyecto(session As Object, proyecto As String, version As String, _
                             periodo As String, usaBeem As Boolean, fechaColor As String)
    With session
        ' --- Copy Between Plans (/DSN/010H nodo F00045) ---
        AbrirNodo session, "F00045"
        LimpiarSelecciones session
        .findById("wnd[0]/usr/ctxtCN_PROJN-LOW").Text = proyecto
        .findById("wnd[0]").sendVKey 0

        ' EAC Plan + version EAC (F4, fila 4)
        .findById("wnd[0]/usr/radP_STP2").Select
        .findById("wnd[0]/usr/ctxtP_ECVSN").SetFocus
        .findById("wnd[0]").sendVKey 4
        .findById("wnd[1]/usr/lbl[1,4]").SetFocus
        .findById("wnd[1]").sendVKey 2

        ' Target version (desde D2)
        .findById("wnd[0]/usr/ctxtS_TGVSN-LOW").Text = version

        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/tbar[1]/btn[8]").press
        .findById("wnd[1]/usr/btnBUTTON_1").press
        Atras session, 2

        ' --- Reporte ---
        EjecutarReporte session, version
        .findById("wnd[0]/tbar[0]/btn[15]").press

        ' --- Nodo F00043 ---
        AbrirNodo session, "F00043"
        Atras session, 1

        ' --- /DSN/010C Nodo F00044 (periodo / factor / snapshot) ---
        AbrirNodo session, "F00044"
        PonerProyecto session, proyecto   ' por si la pantalla tiene campo de proyecto
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtP_FUPER").Text = "100"
        .findById("wnd[0]/usr/ctxtP_PERIO").Text = periodo
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/tbar[1]/btn[8]").press
        ConfirmarPopup session
        Atras session, 2

        ' --- /DSN/010G Nodo F00046 (EAC Creation) ---
        AbrirNodo session, "F00046"
        LimpiarSelecciones session
        PonerProyecto session, proyecto
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/radP_ETC4").Select

        ' Snapshot: F4
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtP_SNDAT").SetFocus
        .findById("wnd[0]").sendVKey 4
        .findById("wnd[1]").sendVKey 2
        .findById("wnd[0]").sendVKey 0

        If usaBeem Then
            ' ===== RUTA BEEM = YES =====
            .findById("wnd[0]/tbar[1]/btn[8]").press
            Atras session, 2

            ' --- Copy Between Plans otra vez (nodo F00045), al reves ---
            AbrirNodo session, "F00045"
            LimpiarSelecciones session
            PonerProyecto session, proyecto
            .findById("wnd[0]").sendVKey 0
            .findById("wnd[0]/usr/radP_STP2").Select

            ' EAC Version = target version (D2) / Target Version = EAC
            .findById("wnd[0]/usr/ctxtP_ECVSN").Text = version
            .findById("wnd[0]/usr/ctxtS_TGVSN-LOW").Text = "EAC"
            .findById("wnd[0]").sendVKey 0

            ' Sin Adjustments, y "No Actuals or Commitments"
            .findById("wnd[0]/usr/chkP_SADJ").Selected = False
            .findById("wnd[0]/usr/radP_SNOACT").Select

            ' Fecha desde F2
            .findById("wnd[0]/usr/ctxtP_FRDAT").Text = fechaColor
            .findById("wnd[0]").sendVKey 0

            .findById("wnd[0]/tbar[1]/btn[8]").press
            Atras session, 2
        Else
            ' ===== RUTA BEEM = NO =====
            .findById("wnd[0]/usr/radP_ETC4").SetFocus
            .findById("wnd[0]/usr/radP_ETC4").Select
            .findById("wnd[0]/usr/ctxtP_ECVSN1").SetFocus
            .findById("wnd[0]").sendVKey 4
            .findById("wnd[1]/usr/lbl[1,4]").SetFocus
            .findById("wnd[1]").sendVKey 2
            .findById("wnd[0]/usr/chkP_HOLD").Selected = True
            .findById("wnd[0]/usr/chkP_HOLD").SetFocus
            .findById("wnd[0]/tbar[1]/btn[8]").press
            Atras session, 2
        End If

        ' --- Reporte final ---
        EjecutarReporte session, version
        .findById("wnd[0]/tbar[0]/btn[15]").press
    End With
End Sub

Private Sub AbrirNodo(ses As Object, nodo As String)
    With ses.findById("wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell")
        .selectedNode = nodo
        .doubleClickNode nodo
    End With
End Sub

Private Sub LimpiarSelecciones(ses As Object)
    ' Borra WBS, Network/order y Activity que otra persona dejo guardados
    With ses
        .findById("wnd[0]/usr/ctxtCN_PSPNR-LOW").Text = ""
        .findById("wnd[0]/usr/ctxtCN_NETNR-LOW").Text = ""
        .findById("wnd[0]/usr/ctxtCN_ACTVT-LOW").Text = ""
    End With
End Sub

Private Sub PonerProyecto(ses As Object, proyecto As String)
    ' Escribe el proyecto actual si la pantalla tiene el campo Project.
    ' Si la pantalla no lo tiene, no hace nada (antes se dependia de que
    ' SAP "recordara" el proyecto; con varios proyectos es mas seguro ponerlo).
    Dim campo As Object
    Set campo = ses.findById("wnd[0]/usr/ctxtCN_PROJN-LOW", False)
    If Not campo Is Nothing Then campo.Text = proyecto
End Sub

Private Sub Atras(ses As Object, veces As Integer)
    Dim i As Integer
    For i = 1 To veces
        ses.findById("wnd[0]/tbar[0]/btn[15]").press
    Next i
End Sub

Private Sub ConfirmarPopup(ses As Object)
    ' Pausa corta para dar tiempo a que SAP muestre el pop-up
    Application.Wait Now + TimeSerial(0, 0, 1)
    ' Si hay una ventana emergente (wnd[1]), pulsa el boton "Si"
    If ses.Children.Count > 1 Then
        ses.findById("wnd[1]/usr/btnBUTTON_1").press
    End If
End Sub

Private Sub EjecutarReporte(ses As Object, version As String)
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
