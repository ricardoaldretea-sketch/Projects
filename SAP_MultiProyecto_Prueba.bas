' =====================================================================
'  Macro1_Prueba - MODO PRUEBA (NO aplica cambios en SAP)
'
'  Hace el mismo recorrido que Macro1 para cada proyecto de C2:C17,
'  llena todos los campos, pero:
'    - NO presiona Ejecutar (F8) en Copy Between Plans, F00044 ni F00046
'    - NO confirma pop-ups de "Si"
'    - NO abre el nodo F00043
'  En cada pantalla se detiene con un mensaje para que revises lo llenado.
'  Aceptar = sigue / Cancelar = detiene la macro.
'
'  Los reportes YPSDSNPMBKRPT si se corren porque solo consultan.
' =====================================================================

Sub Macro1_Prueba()
    Dim SapGuiAuto As Object, sapApp As Object
    Dim connection As Object, session As Object
    Dim version As String, periodo As String
    Dim usaBeem As Boolean, fechaColor As String
    Dim proyectos As Collection, proyecto As Variant
    Dim fila As Long, valor As String
    Dim hechos As String, actual As String, n As Long
    Const PRIMERA_FILA As Long = 2
    Const ULTIMA_FILA As Long = 17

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

    MsgBox "MODO PRUEBA: no se ejecutara nada en SAP." & vbCrLf & vbCrLf & _
           "Proyectos: " & proyectos.Count & vbCrLf & _
           "Periodo: " & periodo & vbCrLf & _
           "Version: " & version & vbCrLf & _
           "Beem: " & IIf(usaBeem, "Yes (fecha " & fechaColor & ")", "No"), _
           vbInformation + vbSystemModal, "MODO PRUEBA"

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
        Application.StatusBar = "PRUEBA SAP: proyecto " & n & " de " & _
                                proyectos.Count & " (" & actual & ")"

        ProcesarProyectoPrueba session, actual, version, periodo, usaBeem, fechaColor, _
                               "Proyecto " & n & " de " & proyectos.Count & ": " & actual

        hechos = hechos & vbCrLf & "  " & actual
    Next proyecto
    On Error GoTo 0

    Application.StatusBar = False
    MsgBox "PRUEBA terminada, no se aplico nada (" & proyectos.Count & " proyecto(s), Beem = " & _
           IIf(usaBeem, "Yes", "No") & "):" & hechos, vbInformation + vbSystemModal
    Exit Sub

FalloProyecto:
    Application.StatusBar = False
    MsgBox "PRUEBA detenida en el proyecto " & actual & " (" & n & " de " & proyectos.Count & ")." & _
           vbCrLf & "Motivo: " & Err.Description & vbCrLf & vbCrLf & _
           "Revisados:" & IIf(hechos = "", " ninguno", hechos) & vbCrLf & vbCrLf & _
           "No se ejecuto nada. Regresa SAP al arbol de nodos con el boton Atras.", vbCritical + vbSystemModal
End Sub

' =====================================================================
'  Recorrido de UN proyecto, sin ejecutar.
'  Como no se ejecuta, desde cada pantalla de seleccion solo se
'  regresa 1 vez (en la version real son 2: resultado -> seleccion -> arbol).
' =====================================================================
Private Sub ProcesarProyectoPrueba(session As Object, proyecto As String, version As String, _
                                   periodo As String, usaBeem As Boolean, fechaColor As String, _
                                   titulo As String)
    With session
        ' --- Copy Between Plans (/DSN/010H nodo F00045) ---
        AbrirNodo_P session, "F00045"
        LimpiarSelecciones_P session
        .findById("wnd[0]/usr/ctxtCN_PROJN-LOW").Text = proyecto
        .findById("wnd[0]").sendVKey 0

        .findById("wnd[0]/usr/radP_STP2").Select
        .findById("wnd[0]/usr/ctxtP_ECVSN").SetFocus
        .findById("wnd[0]").sendVKey 4
        .findById("wnd[1]/usr/lbl[1,4]").SetFocus
        .findById("wnd[1]").sendVKey 2

        .findById("wnd[0]/usr/ctxtS_TGVSN-LOW").Text = version
        .findById("wnd[0]").sendVKey 0
        ' (sin Ejecutar F8 y sin confirmar pop-up)
        Pausa titulo & vbCrLf & "1) Copy Between Plans (F00045)" & vbCrLf & _
              "Proyecto: " & proyecto & " / Target version: " & version
        Atras_P session, 1

        ' --- Reporte (solo consulta) ---
        EjecutarReporte_P session, version
        .findById("wnd[0]/tbar[0]/btn[15]").press

        ' --- Nodo F00043: se omite en modo prueba ---

        ' --- /DSN/010C Nodo F00044 ---
        AbrirNodo_P session, "F00044"
        PonerProyecto_P session, proyecto
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtP_FUPER").Text = "100"
        .findById("wnd[0]/usr/ctxtP_PERIO").Text = periodo
        .findById("wnd[0]").sendVKey 0
        ' (sin Ejecutar F8 y sin confirmar pop-up)
        Pausa titulo & vbCrLf & "2) Snapshot (F00044)" & vbCrLf & _
              "Factor: 100 / Periodo: " & periodo
        Atras_P session, 1

        ' --- /DSN/010G Nodo F00046 (EAC Creation) ---
        AbrirNodo_P session, "F00046"
        LimpiarSelecciones_P session
        PonerProyecto_P session, proyecto
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/radP_ETC4").Select

        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtP_SNDAT").SetFocus
        .findById("wnd[0]").sendVKey 4
        .findById("wnd[1]").sendVKey 2
        .findById("wnd[0]").sendVKey 0

        If usaBeem Then
            ' ===== RUTA BEEM = YES =====
            ' (sin Ejecutar F8)
            Pausa titulo & vbCrLf & "3) EAC Creation (F00046) - Beem YES" & vbCrLf & _
                  "Solo snapshot"
            Atras_P session, 1

            ' --- Copy Between Plans al reves (F00045) ---
            AbrirNodo_P session, "F00045"
            LimpiarSelecciones_P session
            PonerProyecto_P session, proyecto
            .findById("wnd[0]").sendVKey 0
            .findById("wnd[0]/usr/radP_STP2").Select

            .findById("wnd[0]/usr/ctxtP_ECVSN").Text = version
            .findById("wnd[0]/usr/ctxtS_TGVSN-LOW").Text = "EAC"
            .findById("wnd[0]").sendVKey 0

            .findById("wnd[0]/usr/chkP_SADJ").Selected = False
            .findById("wnd[0]/usr/radP_SNOACT").Select

            .findById("wnd[0]/usr/ctxtP_FRDAT").Text = fechaColor
            .findById("wnd[0]").sendVKey 0
            ' (sin Ejecutar F8)
            Pausa titulo & vbCrLf & "4) Copy Between Plans al reves (F00045) - Beem YES" & vbCrLf & _
                  "EAC version: " & version & " / Target: EAC / Fecha: " & fechaColor
            Atras_P session, 1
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
            ' (sin Ejecutar F8)
            Pausa titulo & vbCrLf & "3) EAC Creation (F00046) - Beem NO" & vbCrLf & _
                  "Version EAC (F4 fila 4) + Hold future plan"
            Atras_P session, 1
        End If

        ' --- Reporte final (solo consulta) ---
        EjecutarReporte_P session, version
        .findById("wnd[0]/tbar[0]/btn[15]").press
    End With
End Sub

Private Sub Pausa(texto As String)
    ' Deja ver la pantalla de SAP ya llenada antes de regresar
    If MsgBox(texto & vbCrLf & vbCrLf & "Revisa SAP." & vbCrLf & _
              "Aceptar = seguir   /   Cancelar = detener", _
              vbOKCancel + vbInformation + vbSystemModal, "MODO PRUEBA") = vbCancel Then
        Err.Raise vbObjectError + 1, , "Detenido por el usuario"
    End If
End Sub

Private Sub AbrirNodo_P(ses As Object, nodo As String)
    With ses.findById("wnd[0]/usr/cntlIMAGE_CONTAINER/shellcont/shell/shellcont[0]/shell")
        .selectedNode = nodo
        .doubleClickNode nodo
    End With
End Sub

Private Sub LimpiarSelecciones_P(ses As Object)
    With ses
        .findById("wnd[0]/usr/ctxtCN_PSPNR-LOW").Text = ""
        .findById("wnd[0]/usr/ctxtCN_NETNR-LOW").Text = ""
        .findById("wnd[0]/usr/ctxtCN_ACTVT-LOW").Text = ""
    End With
End Sub

Private Sub PonerProyecto_P(ses As Object, proyecto As String)
    Dim campo As Object
    Set campo = ses.findById("wnd[0]/usr/ctxtCN_PROJN-LOW", False)
    If Not campo Is Nothing Then campo.Text = proyecto
End Sub

Private Sub Atras_P(ses As Object, veces As Integer)
    Dim i As Integer
    For i = 1 To veces
        ses.findById("wnd[0]/tbar[0]/btn[15]").press
    Next i
End Sub

Private Sub EjecutarReporte_P(ses As Object, version As String)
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
