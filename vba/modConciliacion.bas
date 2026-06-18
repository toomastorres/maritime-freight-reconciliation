Attribute VB_Name = "modConciliacion"
Option Explicit

' ============================================================================
' modConciliacion - Motor de conciliacion (matching)
' Sistema Conciliador Maritimo v2.0
'
' Logica:
'   1. Agrupa facturas Napoles por Shipment_ID (suma neta con notas de credito)
'   2. Agrupa cobros USD por Shipment_ID (excluye demurrage)
'   3. Cruza y clasifica en 4 escenarios
'   4. Calcula diferencias ROE para facturas EUR
'   5. Actualiza semaforos del Dashboard
' ============================================================================

' Diccionario simulado con Collection (VBA no tiene Dictionary nativo sin referencia)
' Cada item es: "montoNapoles|montoEUR|roeMatriz|filaIndices"

Public Sub EJECUTAR_CONCILIACION()
    Dim tblMaestra As ListObject
    Dim tblCobrados As ListObject
    Dim i As Long
    Dim totalMatched As Long
    Dim totalError As Long
    Dim totalPartial As Long
    Dim totalFaltaFact As Long

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error GoTo ErrorHandler

    Set tblMaestra = GetTabla(TABLA_MAESTRA)
    Set tblCobrados = GetTabla(TABLA_COBRADOS)

    If tblMaestra Is Nothing Or tblCobrados Is Nothing Then
        MsgBox "No se encontraron las tablas necesarias.", vbCritical
        GoTo Cleanup
    End If

    If tblMaestra.DataBodyRange Is Nothing Then
        MsgBox "BASE_MAESTRA esta vacia. Importe facturas primero.", vbInformation
        GoTo Cleanup
    End If

    If tblCobrados.DataBodyRange Is Nothing Then
        MsgBox "BASE_COBRADOS esta vacia. Importe cobrados primero.", vbInformation
        GoTo Cleanup
    End If

    ' Obtener ROE Agencia de PARAMETROS
    Dim roeAgencia As Double
    roeAgencia = ObtenerROEAgencia()

    ' ========================================================================
    ' PASO 1: Construir diccionario de cobrados por Shipment_ID
    ' Solo USD, excluyendo demurrage
    ' ========================================================================
    Dim dictCobrados As Object
    Set dictCobrados = CreateObject("Scripting.Dictionary")

    Dim colShipCob As Range
    Set colShipCob = tblCobrados.ListColumns("Shipment_ID").DataBodyRange

    For i = 1 To tblCobrados.ListRows.Count
        Dim shipCob As String
        Dim currCob As String
        Dim esDem As Boolean
        Dim montoCob As Double

        shipCob = CStr(tblCobrados.ListColumns("Shipment_ID").DataBodyRange.Cells(i, 1).Value)
        currCob = UCase(CStr(tblCobrados.ListColumns("Currency_Cobrado").DataBodyRange.Cells(i, 1).Value))
        esDem = CBool(tblCobrados.ListColumns("Es_Demurrage").DataBodyRange.Cells(i, 1).Value)

        ' Solo USD, no demurrage
        If currCob = "USD" And Not esDem Then
            montoCob = CDbl(tblCobrados.ListColumns("Monto_Original").DataBodyRange.Cells(i, 1).Value)

            If dictCobrados.Exists(shipCob) Then
                dictCobrados(shipCob) = CDbl(dictCobrados(shipCob)) + montoCob
            Else
                dictCobrados.Add shipCob, montoCob
            End If
        End If
    Next i

    ' ========================================================================
    ' PASO 2: Recorrer BASE_MAESTRA y hacer matching
    ' ========================================================================
    Dim shipmentsNapolesVistos As Object
    Set shipmentsNapolesVistos = CreateObject("Scripting.Dictionary")

    totalMatched = 0
    totalError = 0
    totalPartial = 0
    totalFaltaFact = 0

    For i = 1 To tblMaestra.ListRows.Count
        Dim shipMaestra As String
        Dim montoUSD As Double
        Dim montoEUR As Variant
        Dim roeMatrizVal As Variant
        Dim viajeCerrado As String

        shipMaestra = CStr(tblMaestra.ListColumns("Shipment_ID").DataBodyRange.Cells(i, 1).Value)
        montoUSD = CDbl(tblMaestra.ListColumns("Monto_USD").DataBodyRange.Cells(i, 1).Value)
        montoEUR = tblMaestra.ListColumns("Monto_EUR_Original").DataBodyRange.Cells(i, 1).Value
        roeMatrizVal = tblMaestra.ListColumns("ROE_Matriz").DataBodyRange.Cells(i, 1).Value
        viajeCerrado = CStr(tblMaestra.ListColumns("Viaje_Cerrado").DataBodyRange.Cells(i, 1).Value)

        ' Saltar viajes cerrados
        If UCase(viajeCerrado) = "SI" Then GoTo NextMaestra

        ' Registrar shipment como visto
        shipmentsNapolesVistos(shipMaestra) = True

        ' Buscar en cobrados
        If dictCobrados.Exists(shipMaestra) Then
            Dim montoCobrado As Double
            Dim diferencia As Double

            montoCobrado = CDbl(dictCobrados(shipMaestra))
            diferencia = montoUSD - montoCobrado

            ' Escribir resultado
            tblMaestra.ListColumns("Monto_Cobrado_USD").DataBodyRange.Cells(i, 1).Value = montoCobrado
            tblMaestra.ListColumns("Diferencia_Monto").DataBodyRange.Cells(i, 1).Value = diferencia

            If Abs(diferencia) <= TOLERANCIA_MONTO Then
                ' MATCHED
                tblMaestra.ListColumns("Cobrado_Match_Status").DataBodyRange.Cells(i, 1).Value = MATCH_OK
                tblMaestra.ListColumns("Estado_Operativo").DataBodyRange.Cells(i, 1).Value = ESTADO_NORMAL
                totalMatched = totalMatched + 1
            Else
                ' PARTIAL - diferencia de importes (Escenario 3)
                tblMaestra.ListColumns("Cobrado_Match_Status").DataBodyRange.Cells(i, 1).Value = MATCH_PARTIAL
                tblMaestra.ListColumns("Estado_Operativo").DataBodyRange.Cells(i, 1).Value = ESTADO_INCONVENIENTE
                totalPartial = totalPartial + 1
            End If
        Else
            ' ERROR - Napoles facturo algo que no cobramos (Escenario 1)
            tblMaestra.ListColumns("Cobrado_Match_Status").DataBodyRange.Cells(i, 1).Value = MATCH_ERROR
            tblMaestra.ListColumns("Estado_Operativo").DataBodyRange.Cells(i, 1).Value = ESTADO_ERROR
            tblMaestra.ListColumns("Monto_Cobrado_USD").DataBodyRange.Cells(i, 1).Value = 0
            tblMaestra.ListColumns("Diferencia_Monto").DataBodyRange.Cells(i, 1).Value = montoUSD
            totalError = totalError + 1
        End If

        ' ====================================================================
        ' PASO 3: Calcular diferencia ROE (Escenario 4)
        ' ====================================================================
        If Not IsEmpty(montoEUR) And IsNumeric(montoEUR) And CDbl(montoEUR) <> 0 Then
            If roeAgencia > 0 Then
                Dim eurVal As Double
                Dim roeIt As Double
                Dim difROE As Double

                eurVal = CDbl(montoEUR)
                roeIt = CDbl(roeMatrizVal)

                ' Diferencia = EUR * (ROE_Agencia - ROE_Matriz)
                difROE = eurVal * (roeAgencia - roeIt)

                tblMaestra.ListColumns("ROE_Agencia").DataBodyRange.Cells(i, 1).Value = roeAgencia
                tblMaestra.ListColumns("Diferencia_ROE_USD").DataBodyRange.Cells(i, 1).Value = Round(difROE, 2)

                If difROE > TOLERANCIA_ROE Then
                    tblMaestra.ListColumns("Direccion_Diferencia").DataBodyRange.Cells(i, 1).Value = DIR_FAVOR_NUESTRO
                ElseIf difROE < -TOLERANCIA_ROE Then
                    tblMaestra.ListColumns("Direccion_Diferencia").DataBodyRange.Cells(i, 1).Value = DIR_FAVOR_NAPOLES
                Else
                    tblMaestra.ListColumns("Direccion_Diferencia").DataBodyRange.Cells(i, 1).Value = DIR_NEUTRO
                End If
            End If
        End If

NextMaestra:
    Next i

    ' ========================================================================
    ' PASO 4: Detectar cobros sin factura (Escenario 2)
    ' ========================================================================
    Dim shipKey As Variant
    For Each shipKey In dictCobrados.Keys
        If Not shipmentsNapolesVistos.Exists(CStr(shipKey)) Then
            ' Este shipment esta cobrado pero no tiene factura de Napoles
            CrearPlaceholderFaltaFactura tblMaestra, CStr(shipKey), CDbl(dictCobrados(CStr(shipKey)))
            totalFaltaFact = totalFaltaFact + 1
        End If
    Next shipKey

    ' ========================================================================
    ' PASO 5: Actualizar semaforos
    ' ========================================================================
    ActualizarSemaforos

    ' Log y mensaje
    EscribirLog "CONCILIACION", "", _
        "OK:" & totalMatched & " ERR:" & totalError & " PARC:" & totalPartial & _
        " FALTA:" & totalFaltaFact, "OK"

    MsgBox "Conciliacion completada:" & vbCrLf & _
           "  Matched: " & totalMatched & vbCrLf & _
           "  Error (factura sin cobro): " & totalError & vbCrLf & _
           "  Diferencia de importes: " & totalPartial & vbCrLf & _
           "  Cobrados sin factura: " & totalFaltaFact, _
           vbInformation, "Resultado Conciliacion"

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    RefrescarPivots
    Exit Sub

ErrorHandler:
    MsgBox "Error en conciliacion: " & Err.Description, vbCritical, "Error"
    EscribirLog "CONCILIACION", "", "ERROR: " & Err.Description, "ERROR"
    Resume Cleanup
End Sub


Private Sub CrearPlaceholderFaltaFactura(tbl As ListObject, shipmentID As String, montoCobrado As Double)
    ' Crea una fila placeholder para cobros sin factura de Napoles
    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add

    With newRow.Range
        .Cells(1, 1).Value = "PROV"                              ' ID_Factura
        .Cells(1, 3).Value = shipmentID                           ' Shipment_ID
        .Cells(1, 6).Value = 0                                     ' Monto_USD (no hay factura)
        .Cells(1, 12).Value = ESTADO_FALTA_FACTURA                ' Estado_Operativo
        .Cells(1, 13).Value = "Cobrado sin factura Napoles"       ' Observaciones
        .Cells(1, 14).Value = "NO"                                 ' Viaje_Cerrado
        .Cells(1, 21).Value = ESTADO_COBRADO_SIN_FAC              ' Cobrado_Match_Status
        .Cells(1, 22).Value = montoCobrado                         ' Monto_Cobrado_USD
        .Cells(1, 23).Value = -montoCobrado                        ' Diferencia_Monto
        .Cells(1, 28).Value = Now                                  ' Fecha_Import
    End With
End Sub


Private Function ObtenerROEAgencia() As Double
    ' Intenta obtener el ROE de la tabla de parametros
    ' Si no hay, pide al usuario
    Dim tblROE As ListObject
    Dim roeVal As Double

    On Error Resume Next
    Set tblROE = ThisWorkbook.Sheets(HOJA_PARAMETROS).ListObjects(TABLA_ROE)

    If Not tblROE Is Nothing Then
        If Not tblROE.DataBodyRange Is Nothing Then
            roeVal = CDbl(tblROE.ListColumns("ROE_Agencia").DataBodyRange.Cells(1, 1).Value)
            If roeVal > 0 Then
                ObtenerROEAgencia = roeVal
                Exit Function
            End If
        End If
    End If
    On Error GoTo 0

    ' Preguntar al usuario
    Dim input_ As String
    input_ = InputBox("Ingrese el Tipo de Cambio Agencia (EUR/USD) para facturas en EUR:" & vbCrLf & _
                      "Ejemplo: 1.19" & vbCrLf & _
                      "(Dejar vacio si no hay facturas EUR)", _
                      "ROE Agencia", "")

    If Len(Trim(input_)) = 0 Then
        ObtenerROEAgencia = 0
    Else
        On Error Resume Next
        ObtenerROEAgencia = CDbl(Replace(input_, ",", "."))
        On Error GoTo 0
    End If
End Function


Public Sub ActualizarSemaforos()
    ' Actualiza los indicadores de semaforo en el DASHBOARD
    Dim ws As Worksheet
    Dim tbl As ListObject

    On Error GoTo ErrorSem
    Set ws = ThisWorkbook.Sheets(HOJA_DASHBOARD)
    Set tbl = GetTabla(TABLA_MAESTRA)

    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    ' Obtener viajes activos unicos (Viaje_Final donde Viaje_Cerrado <> "SI")
    Dim dictViajes As Object
    Set dictViajes = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 1 To tbl.ListRows.Count
        Dim vFinal As String
        Dim vCerrado As String
        vFinal = CStr(tbl.ListColumns("Viaje_Final").DataBodyRange.Cells(i, 1).Value)
        vCerrado = CStr(tbl.ListColumns("Viaje_Cerrado").DataBodyRange.Cells(i, 1).Value)

        If Len(vFinal) > 0 And UCase(vCerrado) <> "SI" Then
            dictViajes(vFinal) = True
        End If
    Next i

    ' Limpiar area de semaforos (B10:G30)
    ws.Range("B10:G30").ClearContents

    ' Headers de semaforo
    ws.Cells(9, 2).Value = "Viaje Arribo"
    ws.Cells(9, 3).Value = "Estado"
    ws.Cells(9, 4).Value = "Matched"
    ws.Cells(9, 5).Value = "Errores"
    ws.Cells(9, 6).Value = "Parcial"
    ws.Cells(9, 7).Value = "Pend.Buque"

    Dim fila As Long
    fila = 10

    Dim vKey As Variant
    For Each vKey In dictViajes.Keys
        Dim viaje As String
        viaje = CStr(vKey)

        ' Contar estados para este viaje
        Dim cntOK As Long, cntErr As Long, cntParcial As Long, cntPendBuque As Long

        cntOK = ContarPorViajeYStatus(tbl, viaje, MATCH_OK)
        cntErr = ContarPorViajeYStatus(tbl, viaje, MATCH_ERROR)
        cntParcial = ContarPorViajeYStatus(tbl, viaje, MATCH_PARTIAL)
        cntPendBuque = ContarTrasbordosPorViaje(tbl, viaje)

        ' Determinar color del semaforo
        Dim semaforo As String
        If cntErr > 0 Then
            semaforo = "ROJO"
        ElseIf cntParcial > 0 Or cntPendBuque > 0 Then
            semaforo = "AMARILLO"
        Else
            semaforo = "VERDE"
        End If

        ' Escribir fila
        ws.Cells(fila, 2).Value = viaje
        ws.Cells(fila, 3).Value = semaforo
        ws.Cells(fila, 4).Value = cntOK
        ws.Cells(fila, 5).Value = cntErr
        ws.Cells(fila, 6).Value = cntParcial
        ws.Cells(fila, 7).Value = cntPendBuque

        ' Colorear celda de estado
        Select Case semaforo
            Case "VERDE"
                ws.Cells(fila, 3).Interior.Color = RGB(146, 208, 80)
            Case "AMARILLO"
                ws.Cells(fila, 3).Interior.Color = RGB(255, 255, 0)
            Case "ROJO"
                ws.Cells(fila, 3).Interior.Color = RGB(255, 0, 0)
                ws.Cells(fila, 3).Font.Color = RGB(255, 255, 255)
        End Select

        fila = fila + 1
    Next vKey

    ' Contadores globales en la parte superior
    ws.Cells(2, 2).Value = "TRASBORDOS SIN ASIGNAR:"
    ws.Cells(2, 4).Value = ContarTrasbordosPendientes()
    ws.Cells(3, 2).Value = "FACTURAS EN DISPUTA:"
    ws.Cells(3, 4).Value = ContarEnTabla(tbl, "Cobrado_Match_Status", MATCH_ERROR) + _
                            ContarEnTabla(tbl, "Cobrado_Match_Status", MATCH_PARTIAL)
    ws.Cells(4, 2).Value = "COBRADOS SIN FACTURA:"
    ws.Cells(4, 4).Value = ContarEnTabla(tbl, "Estado_Operativo", ESTADO_FALTA_FACTURA)

    ' Colorear contadores
    If CLng(ws.Cells(2, 4).Value) > 0 Then ws.Cells(2, 4).Interior.Color = RGB(255, 255, 0)
    If CLng(ws.Cells(3, 4).Value) > 0 Then ws.Cells(3, 4).Interior.Color = RGB(255, 0, 0)
    If CLng(ws.Cells(4, 4).Value) > 0 Then ws.Cells(4, 4).Interior.Color = RGB(255, 255, 0)

    Exit Sub
ErrorSem:
    Debug.Print "Error actualizando semaforos: " & Err.Description
End Sub


Private Function ContarPorViajeYStatus(tbl As ListObject, viaje As String, status As String) As Long
    On Error GoTo Cero
    Dim rngViaje As Range
    Dim rngStatus As Range

    Set rngViaje = tbl.ListColumns("Viaje_Final").DataBodyRange
    Set rngStatus = tbl.ListColumns("Cobrado_Match_Status").DataBodyRange

    ContarPorViajeYStatus = Application.WorksheetFunction.CountIfs( _
        rngViaje, viaje, rngStatus, status)
    Exit Function
Cero:
    ContarPorViajeYStatus = 0
End Function


Private Function ContarTrasbordosPorViaje(tbl As ListObject, viaje As String) As Long
    On Error GoTo Cero
    Dim rngViaje As Range
    Dim rngTipo As Range
    Dim rngBuque As Range

    Set rngViaje = tbl.ListColumns("Viaje_Final").DataBodyRange
    Set rngTipo = tbl.ListColumns("Tipo_Viaje").DataBodyRange
    Set rngBuque = tbl.ListColumns("Buque_Final").DataBodyRange

    ' Contar trasbordos de este viaje con buque vacio
    ' No se puede hacer con CountIfs para "" facilmente, hacerlo manual
    Dim i As Long
    Dim cnt As Long
    cnt = 0

    For i = 1 To tbl.ListRows.Count
        If CStr(rngViaje.Cells(i, 1).Value) = viaje And _
           CStr(rngTipo.Cells(i, 1).Value) = "Trasbordo" And _
           Len(Trim(CStr(rngBuque.Cells(i, 1).Value))) = 0 Then
            cnt = cnt + 1
        End If
    Next i

    ContarTrasbordosPorViaje = cnt
    Exit Function
Cero:
    ContarTrasbordosPorViaje = 0
End Function
