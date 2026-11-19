Option Explicit

' =====================================================================
'  SAP EAC Update - proceso para varios proyectos
'
'  Lee los datos de la hoja "Datos SAP" por medio de nombres de rango:
'    SAP_Mes        Reporting Month (periodo)      -> aplica a TODOS
'    SAP_Anio       Reporting Year (informativo)
'    SAP_Version    Target Version (ej. WI7)       -> aplica a TODOS
'    SAP_Beem       Do your program use BEEM? Yes/No -> aplica a TODOS
'    SAP_Fecha      Last Fiscal Day Month (solo BEEM = Yes)
'    SAP_Proyectos  Lista de Project IDs (se saltan las celdas vacias)
'  La columna de Status (G) y la de fecha/hora (H) las escribe la macro.
'
'  Botones:
'    EjecutarSAP    corre el proceso y APLICA cambios en SAP
'    PruebaSAP      recorre y llena las pantallas SIN ejecutar nada
'    LimpiarEstado  borra Status y fecha/hora
' =====================================================================

Private Const ST_OK As String = "Completado"
Private Const ST_PROCESO As String = "En proceso..."

Public Sub EjecutarSAP()
    CorrerProceso False
End Sub

Public Sub PruebaSAP()
    CorrerProceso True
End Sub

Public Sub LimpiarEstado()
    With ThisWorkbook.Names("SAP_Proyectos").RefersToRange
        .Offset(0, 4).Resize(, 2).ClearContents
    End With
End Sub

' =====================================================================
'  Proceso principal
' =====================================================================
Private Sub CorrerProceso(ByVal prueba As Boolean)
    Dim periodo As String, version As String, beemTxt As String, fecha As String
    Dim usaBeem As Boolean
    Dim lista As Range, c As Range
    Dim celdas As Collection, cel As Variant
    Dim vistos As String, id As String
    Dim completados As Long, saltar As Boolean, resp As VbMsgBoxResult
    Dim session As Object
    Dim n As Long, total As Long, hechos As Long
    Dim actual As Range, txtErr As String

    ' ---------- Leer y validar datos ----------
    periodo = Trim(CStr(Rango("SAP_Mes").Value))
    version = UCase(Trim(CStr(Rango("SAP_Version").Value)))
    beemTxt = UCase(Trim(CStr(Rango("SAP_Beem").Value)))

    If Not IsNumeric(periodo) Or periodo = "" Then
        Aviso "Reporting Month debe ser un numero del 1 al 12.": Exit Sub
    End If
    If CLng(periodo) < 1 Or CLng(periodo) > 12 Then
        Aviso "Reporting Month debe ser un numero del 1 al 12.": Exit Sub
    End If
    If version = "" Then
        Aviso "Falta la Target Version (ej. WI7).": Exit Sub
    End If
    If beemTxt <> "YES" And beemTxt <> "NO" Then
        Aviso "En 'Do your program use BEEM?' selecciona Yes o No.": Exit Sub
    End If
    usaBeem = (beemTxt = "YES")

    If VarType(Rango("SAP_Fecha").Value) = vbDate Then
        fecha = Format(Rango("SAP_Fecha").Value, "mm/dd/yyyy")
    Else
        fecha = Trim(CStr(Rango("SAP_Fecha").Value))
    End If
    If usaBeem And fecha = "" Then
        Aviso "BEEM = Yes: falta 'Last Fiscal Day Month'.": Exit Sub
    End If

    ' ---------- Lista de proyectos ----------
    Set lista = Rango("SAP_Proyectos")
    Set celdas = New Collection
    vistos = "|"
    For Each c In lista.Cells
        id = UCase(Trim(CStr(c.Value)))
        If id <> "" Then
            If InStr(vistos, "|" & id & "|") > 0 Then
                c.Select
                Aviso "El proyecto " & id & " esta repetido. Corrige la lista.": Exit Sub
            End If
            vistos = vistos & id & "|"
            celdas.Add c
            If c.Offset(0, 4).Value = ST_OK Then completados = completados + 1
        End If
    Next c

    If celdas.Count = 0 Then
        Aviso "No hay proyectos en la lista (columna Project ID).": Exit Sub
    End If

    ' ---------- Confirmaciones ----------
    If Not prueba And completados > 0 Then
        resp = MsgBox(completados & " proyecto(s) ya dicen '" & ST_OK & "'." & vbCrLf & vbCrLf & _
                      "Si  = saltarlos (continuar donde se quedo)" & vbCrLf & _
                      "No  = correr TODOS otra vez" & vbCrLf & _
                      "Cancelar = no hacer nada", vbYesNoCancel + vbQuestion, "SAP EAC Update")
        If resp = vbCancel Then Exit Sub
        saltar = (resp = vbYes)
        If Not saltar Then LimpiarEstado
    End If

    total = celdas.Count
    If saltar Then total = total - completados

    resp = MsgBox(IIf(prueba, "MODO PRUEBA - no se ejecuta nada en SAP." & vbCrLf & vbCrLf, "") & _
                  "Proyectos a procesar: " & total & vbCrLf & _
                  "Reporting Month: " & periodo & vbCrLf & _
                  "Target Version: " & version & vbCrLf & _
                  "BEEM: " & IIf(usaBeem, "Yes (fecha " & fecha & ")", "No") & vbCrLf & vbCrLf & _
                  "SAP debe estar abierto en el arbol de nodos (/DSN/010H)." & vbCrLf & _
                  "Continuar?", vbOKCancel + IIf(prueba, vbInformation, vbExclamation), _
                  IIf(prueba, "SAP EAC Update - PRUEBA", "SAP EAC Update"))
    If resp = vbCancel Then Exit Sub

    ' ---------- Conectar a SAP ----------
    Set session = ConectarSAP()
    If session Is Nothing Then Exit Sub
    session.findById("wnd[0]").resizeWorkingPane 142, 25, False

    ' ---------- Un ciclo por proyecto ----------
    On Error GoTo Fallo
    For Each cel In celdas
        Set actual = cel
        id = UCase(Trim(CStr(actual.Value)))
        If saltar And actual.Offset(0, 4).Value = ST_OK Then GoTo Siguiente

        n = n + 1
        Application.StatusBar = IIf(prueba, "PRUEBA ", "") & "SAP: proyecto " & n & " de " & _
                                total & " (" & id & ")"
        If Not prueba Then PonerEstado actual, ST_PROCESO

        ProcesarProyecto session, id, version, periodo, usaBeem, fecha, prueba, _
                         "Proyecto " & n & " de " & total & ": " & id

        If Not prueba Then PonerEstado actual, ST_OK
        hechos = hechos + 1
Siguiente:
    Next cel
    On Error GoTo 0

    Application.StatusBar = False
    MsgBox IIf(prueba, "PRUEBA terminada. No se aplico nada en SAP." & vbCrLf, "Proceso terminado." & vbCrLf) & _
           hechos & " proyecto(s) " & IIf(prueba, "revisados", "completados") & ".", _
           vbInformation + vbSystemModal, "SAP EAC Update"
    Exit Sub

Fallo:
    txtErr = Err.Description
    Application.StatusBar = False
    If Not prueba Then PonerEstado actual, "Error: " & txtErr
    MsgBox "Se detuvo en el proyecto " & id & " (" & n & " de " & total & ")." & vbCrLf & _
           "Motivo: " & txtErr & vbCrLf & vbCrLf & _
           IIf(prueba, "No se ejecuto nada. ", "Los proyectos 'Completado' ya quedaron aplicados. ") & _
           "Revisa SAP y regresa al arbol de nodos con el boton Atras." & _
           IIf(prueba, "", vbCrLf & "Al volver a correr, elige 'Si' para saltar los completados."), _
           vbCritical + vbSystemModal, "SAP EAC Update"
End Sub

' =====================================================================
'  Proceso de UN proyecto. Empieza y termina en el arbol de nodos.
'  prueba = True -> llena las pantallas pero NO ejecuta (F8) ni confirma.
' =====================================================================
Private Sub ProcesarProyecto(ses As Object, proyecto As String, version As String, _
                             periodo As String, usaBeem As Boolean, fecha As String, _
                             prueba As Boolean, titulo As String)
    With ses
        ' --- 1) Copy Between Plans (/DSN/010H nodo F00045) ---
        AbrirNodo ses, "F00045"
        LimpiarSelecciones ses
        .findById("wnd[0]/usr/ctxtCN_PROJN-LOW").Text = proyecto
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/radP_STP2").Select
        .findById("wnd[0]/usr/ctxtP_ECVSN").SetFocus
        .findById("wnd[0]").sendVKey 4
        .findById("wnd[1]/usr/lbl[1,4]").SetFocus
        .findById("wnd[1]").sendVKey 2
        .findById("wnd[0]/usr/ctxtS_TGVSN-LOW").Text = version
        .findById("wnd[0]").sendVKey 0
        EjecutarPaso ses, prueba, 1, titulo & vbCrLf & "1) Copy Between Plans (F00045)" & vbCrLf & _
                     "Proyecto: " & proyecto & " / Target version: " & version

        ' --- Reporte ---
        EjecutarReporte ses, version
        .findById("wnd[0]/tbar[0]/btn[15]").press

        ' --- Nodo F00043 ---
        If Not prueba Then
            AbrirNodo ses, "F00043"
            Atras ses, 1
        End If

        ' --- 2) /DSN/010C Nodo F00044 (periodo / factor / snapshot) ---
        AbrirNodo ses, "F00044"
        PonerProyecto ses, proyecto
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtP_FUPER").Text = "100"
        .findById("wnd[0]/usr/ctxtP_PERIO").Text = periodo
        .findById("wnd[0]").sendVKey 0
        EjecutarPaso ses, prueba, 2, titulo & vbCrLf & "2) Snapshot (F00044)" & vbCrLf & _
                     "Factor: 100 / Periodo: " & periodo

        ' --- 3) /DSN/010G Nodo F00046 (EAC Creation) ---
        AbrirNodo ses, "F00046"
        LimpiarSelecciones ses
        PonerProyecto ses, proyecto
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/radP_ETC4").Select
        .findById("wnd[0]").sendVKey 0
        .findById("wnd[0]/usr/ctxtP_SNDAT").SetFocus
        .findById("wnd[0]").sendVKey 4
        .findById("wnd[1]").sendVKey 2
        .findById("wnd[0]").sendVKey 0

        If usaBeem Then
            ' ===== BEEM = YES: solo snapshot =====
            EjecutarPaso ses, prueba, 0, titulo & vbCrLf & "3) EAC Creation (F00046) - BEEM Yes" & _
                         vbCrLf & "Solo snapshot"

            ' --- 4) Copy Between Plans al reves (F00045) ---
            AbrirNodo ses, "F00045"
            LimpiarSelecciones ses
            PonerProyecto ses, proyecto
            .findById("wnd[0]").sendVKey 0
            .findById("wnd[0]/usr/radP_STP2").Select
            .findById("wnd[0]/usr/ctxtP_ECVSN").Text = version
            .findById("wnd[0]/usr/ctxtS_TGVSN-LOW").Text = "EAC"
            .findById("wnd[0]").sendVKey 0
            .findById("wnd[0]/usr/chkP_SADJ").Selected = False
            .findById("wnd[0]/usr/radP_SNOACT").Select
            .findById("wnd[0]/usr/ctxtP_FRDAT").Text = fecha
            .findById("wnd[0]").sendVKey 0
            EjecutarPaso ses, prueba, 0, titulo & vbCrLf & "4) Copy Between Plans al reves - BEEM Yes" & _
                         vbCrLf & "EAC version: " & version & " / Target: EAC / Fecha: " & fecha
        Else
            ' ===== BEEM = NO: version EAC + Hold future plan =====
            .findById("wnd[0]/usr/radP_ETC4").SetFocus
            .findById("wnd[0]/usr/radP_ETC4").Select
            .findById("wnd[0]/usr/ctxtP_ECVSN1").SetFocus
            .findById("wnd[0]").sendVKey 4
            .findById("wnd[1]/usr/lbl[1,4]").SetFocus
            .findById("wnd[1]").sendVKey 2
            .findById("wnd[0]/usr/chkP_HOLD").Selected = True
            .findById("wnd[0]/usr/chkP_HOLD").SetFocus
            EjecutarPaso ses, prueba, 0, titulo & vbCrLf & "3) EAC Creation (F00046) - BEEM No" & _
                         vbCrLf & "Version EAC (F4 fila 4) + Hold future plan"
        End If

        ' --- Reporte final ---
        EjecutarReporte ses, version
        .findById("wnd[0]/tbar[0]/btn[15]").press
    End With
End Sub

' Ejecuta (F8) la pantalla actual y regresa al arbol.
' confirmar: 0 = sin pop-up, 1 = siempre pulsa "Si", 2 = pulsa "Si" solo si aparece.
' En modo prueba NO ejecuta: muestra lo llenado y regresa 1 vez.
Private Sub EjecutarPaso(ses As Object, prueba As Boolean, confirmar As Integer, texto As String)
    If prueba Then
        Pausa texto
        Atras ses, 1
    Else
        ses.findById("wnd[0]/tbar[1]/btn[8]").press
        If confirmar = 1 Then ses.findById("wnd[1]/usr/btnBUTTON_1").press
        If confirmar = 2 Then ConfirmarPopup ses
        Atras ses, 2
    End If
End Sub

' =====================================================================
'  Utilerias
' =====================================================================
Private Function Rango(nombre As String) As Range
    Set Rango = ThisWorkbook.Names(nombre).RefersToRange
End Function

Private Sub Aviso(texto As String)
    MsgBox texto, vbExclamation, "SAP EAC Update"
End Sub

Private Sub PonerEstado(celda As Range, texto As String)
    If celda Is Nothing Then Exit Sub
    celda.Offset(0, 4).Value = texto
    celda.Offset(0, 5).Value = Now
End Sub

Private Function ConectarSAP() As Object
    Dim SapGuiAuto As Object, sapApp As Object, conn As Object
    On Error Resume Next
    Set SapGuiAuto = GetObject("SAPGUI")
    If Not SapGuiAuto Is Nothing Then Set sapApp = SapGuiAuto.GetScriptingEngine
    If Not sapApp Is Nothing Then Set conn = sapApp.Children(0)
    If Not conn Is Nothing Then Set ConectarSAP = conn.Children(0)
    On Error GoTo 0
    If ConectarSAP Is Nothing Then
        Aviso "No se pudo conectar a SAP." & vbCrLf & _
              "Abre SAP GUI, inicia sesion y verifica que SAP GUI Scripting este habilitado."
    End If
End Function

Private Sub Pausa(texto As String)
    If MsgBox(texto & vbCrLf & vbCrLf & "Revisa SAP." & vbCrLf & _
              "Aceptar = seguir   /   Cancelar = detener", _
              vbOKCancel + vbInformation + vbSystemModal, "MODO PRUEBA") = vbCancel Then
        Err.Raise vbObjectError + 1, , "Detenido por el usuario"
    End If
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
    ' Escribe el proyecto si la pantalla tiene el campo Project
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
    Application.Wait Now + TimeSerial(0, 0, 1)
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
