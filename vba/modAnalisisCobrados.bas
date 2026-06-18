Attribute VB_Name = "modAnalisisCobrados"
Option Explicit

' ============================================================================
' modAnalisisCobrados - Generacion del Analisis de Cobrados
' Sistema Conciliador Maritimo v2.0
'
' Flujo:
'   1. Lee BASE_FLETES (lo que se DEBE cobrar)
'   2. Cruza contra BASE_COBRADOS (lo que realmente se COBRO) por Shipment_ID
'   3. Desglosa por tipo de cargo (TOLL, THC, SWP, etc.)
'   4. Si monto difiere del esperado -> toma el real y marca DIFERENCIA
'   5. Si no hay cobro -> marca NO_COBRADO
'   6. Genera ANALISIS_COBRADOS con desglose completo
'   7. Genera archivo Excel con formato Analisis de Cobrados
' ============================================================================

Public Sub GENERAR_ANALISIS_COBRADOS()
    Dim tblFletes As ListObject
    Dim tblCobrados As ListObject
    Dim tblAnalisis As ListObject

    On Error GoTo ErrorHandler

    Set tblFletes = GetTabla("TablaFletes")
    Set tblCobrados = GetTabla(TABLA_COBRADOS)
    Set tblAnalisis = GetTabla("TablaAnalisis")

    If tblFletes Is Nothing Or tblFletes.DataBodyRange Is Nothing Then
        MsgBox "BASE_FLETES esta vacia. Importe fletes primero.", vbExclamation
        Exit Sub
    End If

    If tblCobrados Is Nothing Or tblCobrados.DataBodyRange Is Nothing Then
        MsgBox "BASE_COBRADOS esta vacia. Importe cobrados primero.", vbExclamation
        Exit Sub
    End If

    If tblAnalisis Is Nothing Then
        MsgBox "No se encontro la tabla TablaAnalisis.", vbCritical
        Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' Pedir viaje a analizar
    Dim viaje As String
    viaje = InputBox("Ingrese el viaje a analizar (ej: GBA0126):", _
                     "Analisis de Cobrados", "")
    If Len(Trim(viaje)) = 0 Then GoTo Cleanup
    viaje = UCase(Trim(viaje))

    ' ========================================================================
    ' PASO 1: Construir diccionario de cobrados por Shipment_ID + ChargeType
    ' CORRECCIÓN ERROR 2: Manejar correctamente cargos INDIVIDUALES vs AGREGADOS
    ' Cargos individuales: TOLL, THC, SWP, BAF
    ' Cargos agregados: COLLECT_USD/EUR, PREPAID (residuo de otros cargos)
    ' ========================================================================
    Dim dictCobrados As Object
    Set dictCobrados = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 1 To tblCobrados.ListRows.Count
        Dim shipCob As String
        Dim chargeDesc As String
        Dim currCob As String
        Dim montoCob As Double
        Dim esDem As Boolean
        Dim chargeType As String

        shipCob = CStr(tblCobrados.ListColumns("Shipment_ID").DataBodyRange.Cells(i, 1).Value)
        chargeDesc = UCase(CStr(tblCobrados.ListColumns("Charge_Description").DataBodyRange.Cells(i, 1).Value))
        currCob = UCase(CStr(tblCobrados.ListColumns("Currency_Cobrado").DataBodyRange.Cells(i, 1).Value))
        esDem = CBool(tblCobrados.ListColumns("Es_Demurrage").DataBodyRange.Cells(i, 1).Value)

        ' Solo USD, no demurrage
        If currCob <> "USD" Or esDem Then GoTo NextCob

        montoCob = CDbl(tblCobrados.ListColumns("Monto_Original").DataBodyRange.Cells(i, 1).Value)

        ' Clasificar tipo de cargo
        chargeType = ClasificarCargo(chargeDesc)
        If chargeType = "OTRO" Then GoTo NextCob  ' Ignorar cargos no relevantes

        ' Clave: Shipment_ID + "|" + ChargeType
        Dim clave As String
        clave = shipCob & "|" & chargeType

        If dictCobrados.Exists(clave) Then
            dictCobrados(clave) = CDbl(dictCobrados(clave)) + montoCob
        Else
            dictCobrados.Add clave, montoCob
        End If

        ' Tambien acumular total por shipment (para calcular residuo)
        Dim claveTot As String
        claveTot = shipCob & "|TOTAL"
        If dictCobrados.Exists(claveTot) Then
            dictCobrados(claveTot) = CDbl(dictCobrados(claveTot)) + montoCob
        Else
            dictCobrados.Add claveTot, montoCob
        End If

NextCob:
    Next i

    ' ========================================================================
    ' PASO 2: Limpiar analisis anterior y generar nuevo
    ' ========================================================================
    LimpiarTablaAnalisis tblAnalisis

    Dim totalBLs As Long
    Dim totalCobrados As Long
    Dim totalDiferencias As Long
    Dim totalNoCobrados As Long

    totalBLs = 0
    totalCobrados = 0
    totalDiferencias = 0
    totalNoCobrados = 0

    ' ========================================================================
    ' PASO 3: Recorrer BASE_FLETES y generar desglose
    ' ========================================================================
    For i = 1 To tblFletes.ListRows.Count
        Dim viajeFletes As String
        viajeFletes = CStr(tblFletes.ListColumns("Viaje").DataBodyRange.Cells(i, 1).Value)
        If UCase(viajeFletes) <> viaje Then GoTo NextFlete

        Dim shipFlete As String
        Dim bound As String
        Dim ptoOrigen As String
        Dim ptoDestino As String

        shipFlete = CStr(tblFletes.ListColumns("Shipment_ID").DataBodyRange.Cells(i, 1).Value)
        bound = CStr(tblFletes.ListColumns("Bound").DataBodyRange.Cells(i, 1).Value)
        ptoOrigen = CStr(tblFletes.ListColumns("Puerto_Origen").DataBodyRange.Cells(i, 1).Value)
        ptoDestino = CStr(tblFletes.ListColumns("Puerto_Destino").DataBodyRange.Cells(i, 1).Value)

        totalBLs = totalBLs + 1

        ' Determinar puertos segun bound
        Dim ptoArg As String
        Dim ptoExt As String
        If bound = "INWARD" Then
            ptoArg = ptoDestino   ' Zarate
            ptoExt = ptoOrigen    ' Antwerp
        Else
            ptoArg = ptoOrigen    ' Zarate
            ptoExt = ptoDestino   ' Antwerp
        End If

        ' Obtener buque del viaje
        Dim buque As String
        buque = Left(viaje, Len(viaje) - 4)  ' GBA0126 -> GBA
        If Len(buque) < 2 Then buque = viaje

        ' Generar filas de detalle por tipo de cargo
        ' CORRECCIÓN ERROR 2: Separar cargos INDIVIDUALES (TOLL, THC, SWP, BAF) de AGREGADOS (Collect, Prepaid)
        Dim totalRealCobrado As Double
        totalRealCobrado = 0

        ' Acumuladores para cargos individuales real cobrados
        Dim tollCobradoReal As Double, thcCobradoReal As Double, swpCobradoReal As Double, bafCobradoReal As Double
        tollCobradoReal = ObtenerCobrado(dictCobrados, shipFlete, "TOLL")
        thcCobradoReal = ObtenerCobrado(dictCobrados, shipFlete, "THC")
        swpCobradoReal = ObtenerCobrado(dictCobrados, shipFlete, "SWP")
        bafCobradoReal = ObtenerCobrado(dictCobrados, shipFlete, "BAF")

        ' TOLL (solo IMPO)
        If bound = "INWARD" Then
            Dim tollEsperado As Double
            tollEsperado = CDbl(tblFletes.ListColumns("Toll_USD").DataBodyRange.Cells(i, 1).Value)
            If tollEsperado <> 0 Then
                InsertarFilaAnalisis tblAnalisis, shipFlete, bound, viaje, buque, _
                    ptoArg, ptoExt, "TOLL", "USD", tollEsperado, tollCobradoReal
                totalRealCobrado = totalRealCobrado + tollCobradoReal
            End If
        End If

        ' THC (ambos)
        Dim thc20 As Double
        Dim thc40 As Double
        thc20 = CDbl(tblFletes.ListColumns("THC_20_USD").DataBodyRange.Cells(i, 1).Value)
        thc40 = CDbl(tblFletes.ListColumns("THC_40_USD").DataBodyRange.Cells(i, 1).Value)
        Dim thcTotal As Double
        thcTotal = thc20 + thc40
        If thcTotal <> 0 Then
            InsertarFilaAnalisis tblAnalisis, shipFlete, bound, viaje, buque, _
                ptoArg, ptoExt, "THC", "USD", thcTotal, thcCobradoReal
            totalRealCobrado = totalRealCobrado + thcCobradoReal
        End If

        ' SWP (ambos)
        Dim swpEsperado As Double
        swpEsperado = CDbl(tblFletes.ListColumns("SWP_USD").DataBodyRange.Cells(i, 1).Value)
        If swpEsperado <> 0 Then
            InsertarFilaAnalisis tblAnalisis, shipFlete, bound, viaje, buque, _
                ptoArg, ptoExt, "SWP", "USD", swpEsperado, swpCobradoReal
            totalRealCobrado = totalRealCobrado + swpCobradoReal
        End If

        ' BAF (solo IMPO)
        If bound = "INWARD" Then
            Dim bafEsperado As Double
            bafEsperado = CDbl(tblFletes.ListColumns("BAF_USD").DataBodyRange.Cells(i, 1).Value)
            If bafEsperado <> 0 Then
                InsertarFilaAnalisis tblAnalisis, shipFlete, bound, viaje, buque, _
                    ptoArg, ptoExt, "BAF", "USD", bafEsperado, bafCobradoReal
                totalRealCobrado = totalRealCobrado + bafCobradoReal
            End If
        End If

        ' COLLECT (AGREGADO = residuo de lo cobrado que no es TOLL/THC/SWP/BAF)
        ' Para IMPO: USD_Collect + EUR_Collect (en USD)
        If bound = "INWARD" Then
            Dim totalCobradoReal As Double
            totalCobradoReal = ObtenerCobrado(dictCobrados, shipFlete, "TOTAL")

            ' Residuo = Total - (TOLL + THC + SWP + BAF)
            Dim residuoCobrado As Double
            residuoCobrado = totalCobradoReal - (tollCobradoReal + thcCobradoReal + swpCobradoReal + bafCobradoReal)
            If residuoCobrado < 0 Then residuoCobrado = 0  ' No puede ser negativo

            ' Esperado: USD_Collect + EUR_Collect (convertir EUR a USD con ROE)
            Dim usdCollectEsp As Double
            Dim eurCollectEsp As Double
            usdCollectEsp = CDbl(tblFletes.ListColumns("USD_Collect").DataBodyRange.Cells(i, 1).Value)
            eurCollectEsp = CDbl(tblFletes.ListColumns("EUR_Collect").DataBodyRange.Cells(i, 1).Value)

            ' Por ahora, tratar EUR_Collect como 1:1 a USD (se refinara con ROE en analisis)
            Dim collectEsperado As Double
            collectEsperado = usdCollectEsp + eurCollectEsp

            If collectEsperado <> 0 Or residuoCobrado <> 0 Then
                InsertarFilaAnalisis tblAnalisis, shipFlete, bound, viaje, buque, _
                    ptoArg, ptoExt, "COLLECT", "USD", collectEsperado, residuoCobrado
                totalRealCobrado = totalRealCobrado + residuoCobrado
            End If
        End If

        ' PREPAID (AGREGADO, solo EXPO = residuo de lo cobrado que no es THC/SWP)
        If bound = "OUTWARD" Then
            Dim totalCobradoExpo As Double
            totalCobradoExpo = ObtenerCobrado(dictCobrados, shipFlete, "TOTAL")

            ' Residuo EXPO = Total - (THC + SWP)
            Dim residuoExpo As Double
            residuoExpo = totalCobradoExpo - (thcCobradoReal + swpCobradoReal)
            If residuoExpo < 0 Then residuoExpo = 0

            ' Esperado: USD_Prepaid
            Dim usdPrepaidEsp As Double
            usdPrepaidEsp = CDbl(tblFletes.ListColumns("USD_Prepaid").DataBodyRange.Cells(i, 1).Value)

            If usdPrepaidEsp <> 0 Or residuoExpo <> 0 Then
                InsertarFilaAnalisis tblAnalisis, shipFlete, bound, viaje, buque, _
                    ptoArg, ptoExt, "PREPAID", "USD", usdPrepaidEsp, residuoExpo
                totalRealCobrado = totalRealCobrado + residuoExpo
            End If
        End If

        ' ====================================================================
        ' PASO 4: Actualizar Estado_Cobro en BASE_FLETES
        ' ====================================================================
        Dim totalEsperado As Double
        totalEsperado = CDbl(tblFletes.ListColumns("Total_Por_Cobrar_USD").DataBodyRange.Cells(i, 1).Value)

        tblFletes.ListColumns("Monto_Real_Cobrado").DataBodyRange.Cells(i, 1).Value = totalRealCobrado
        tblFletes.ListColumns("Diferencia_Cobro").DataBodyRange.Cells(i, 1).Value = totalEsperado - totalRealCobrado

        If totalRealCobrado = 0 Then
            tblFletes.ListColumns("Estado_Cobro").DataBodyRange.Cells(i, 1).Value = "NO_COBRADO"
            totalNoCobrados = totalNoCobrados + 1
        ElseIf Abs(totalEsperado - totalRealCobrado) <= TOLERANCIA_MONTO Then
            tblFletes.ListColumns("Estado_Cobro").DataBodyRange.Cells(i, 1).Value = "COBRADO"
            totalCobrados = totalCobrados + 1
        Else
            tblFletes.ListColumns("Estado_Cobro").DataBodyRange.Cells(i, 1).Value = "DIFERENCIA"
            totalDiferencias = totalDiferencias + 1
        End If

NextFlete:
    Next i

    ' ========================================================================
    ' PASO 5: Generar archivo de salida
    ' ========================================================================
    GenerarArchivoAnalisis viaje, tblAnalisis

    EscribirLog "ANALISIS_COBRADOS", viaje, _
        "BLs:" & totalBLs & " OK:" & totalCobrados & " DIF:" & totalDiferencias & _
        " NC:" & totalNoCobrados, "OK"

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    If totalBLs > 0 Then
        MsgBox "Analisis de Cobrados completado:" & vbCrLf & _
               "  Viaje: " & viaje & vbCrLf & _
               "  Total BLs: " & totalBLs & vbCrLf & _
               "  Cobrados OK: " & totalCobrados & vbCrLf & _
               "  Con diferencia: " & totalDiferencias & vbCrLf & _
               "  No cobrados: " & totalNoCobrados, _
               vbInformation, "Resultado"
    End If
    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "Error en analisis: " & Err.Description, vbCritical
    EscribirLog "ANALISIS_COBRADOS", viaje, "ERROR: " & Err.Description, "ERROR"
End Sub


' ============================================================================
' Funciones auxiliares
' ============================================================================

Private Function ClasificarCargo(ByVal desc As String) As String
    ' Clasifica la descripcion del cargo del CSV en tipo estandar
    desc = UCase(desc)

    If InStr(desc, "TOLL") > 0 Then
        ClasificarCargo = "TOLL"
    ElseIf InStr(desc, "THC") > 0 Then
        ClasificarCargo = "THC"
    ElseIf InStr(desc, "SWEEP") > 0 Or InStr(desc, "SWP") > 0 Then
        ClasificarCargo = "SWP"
    ElseIf InStr(desc, "BAF") > 0 Or InStr(desc, "BUNKER") > 0 Then
        ClasificarCargo = "BAF"
    ElseIf InStr(desc, "COLLECT") > 0 Then
        ' Distinguir USD vs EUR collect por contexto
        If InStr(desc, "EUR") > 0 Then
            ClasificarCargo = "COLLECT_EUR"
        Else
            ClasificarCargo = "COLLECT_USD"
        End If
    ElseIf InStr(desc, "PREPAID") > 0 Or InStr(desc, "FLETE") > 0 Or InStr(desc, "FREIGHT") > 0 Then
        ClasificarCargo = "PREPAID"
    Else
        ClasificarCargo = "OTRO"
    End If
End Function


Private Function ObtenerCobrado(dictCob As Object, shipID As String, chargeType As String) As Double
    Dim clave As String
    clave = shipID & "|" & chargeType
    If dictCob.Exists(clave) Then
        ObtenerCobrado = CDbl(dictCob(clave))
    Else
        ObtenerCobrado = 0
    End If
End Function


Private Sub InsertarFilaAnalisis(tbl As ListObject, shipID As String, bound As String, _
    viaje As String, buque As String, ptoArg As String, ptoExt As String, _
    chargeType As String, curr As String, montoEsperado As Double, montoCobrado As Double)

    Dim newRow As ListRow
    Set newRow = tbl.ListRows.Add

    Dim roe As Double
    Dim usdAmount As Double

    If curr = "EUR" Then
        roe = 1  ' Se completara manualmente o con TablaROE
        usdAmount = montoCobrado  ' Se usa el cobrado si existe
    Else
        roe = 1
        usdAmount = IIf(montoCobrado <> 0, montoCobrado, montoEsperado)
    End If

    With newRow.Range
        .Cells(1, 1).Value = shipID                      ' Shipment_ID
        .Cells(1, 2).Value = bound                        ' Bound
        .Cells(1, 3).Value = viaje                        ' Viaje
        .Cells(1, 4).Value = buque                        ' Buque
        .Cells(1, 5).Value = ptoArg                       ' Puerto_Arg
        .Cells(1, 6).Value = ptoExt                       ' Puerto_Ext
        .Cells(1, 7).Value = chargeType                   ' Charge_Type
        .Cells(1, 8).Value = curr                         ' Currency
        .Cells(1, 9).Value = montoEsperado                ' Monto_Esperado
        .Cells(1, 10).Value = montoCobrado                ' Monto_Cobrado
        .Cells(1, 11).Value = montoEsperado - montoCobrado ' Diferencia
        .Cells(1, 12).Value = roe                         ' ROE
        .Cells(1, 13).Value = usdAmount                   ' USD_Amount
    End With
End Sub


Private Sub LimpiarTablaAnalisis(tbl As ListObject)
    ' Elimina todas las filas de datos existentes
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    Dim i As Long
    For i = tbl.ListRows.Count To 1 Step -1
        tbl.ListRows(i).Delete
    Next i

    ' Agregar fila placeholder vacia
    tbl.ListRows.Add
End Sub


Private Sub GenerarArchivoAnalisis(viaje As String, tblAnalisis As ListObject)
    ' Genera archivo Excel con formato del Analisis de Cobrados de referencia
    Dim wbOutput As Workbook
    Dim wsOutput As Worksheet

    Set wbOutput = Workbooks.Add
    Set wsOutput = wbOutput.Sheets(1)
    wsOutput.Name = "Analisis"

    ' Header
    wsOutput.Cells(1, 1).Value = "Company"
    wsOutput.Cells(1, 2).Value = "Vessel"
    wsOutput.Cells(1, 3).Value = "Voy"
    wsOutput.Cells(1, 4).Value = "Bound"
    wsOutput.Cells(1, 5).Value = "Argentinian Port"
    wsOutput.Cells(1, 6).Value = "Foreign Port"
    wsOutput.Cells(1, 7).Value = "B/L"
    wsOutput.Cells(1, 8).Value = "CHARGE"
    wsOutput.Cells(1, 9).Value = "CURRENCY"
    wsOutput.Cells(1, 10).Value = "AMOUNT"
    wsOutput.Cells(1, 11).Value = "ROE"
    wsOutput.Cells(1, 12).Value = "US$_AMOUNT"

    ' Estilo header
    Dim c As Long
    For c = 1 To 12
        With wsOutput.Cells(1, c)
            .Font.Bold = True
            .Font.Name = "Arial"
            .Font.Size = 9
            .Interior.Color = RGB(217, 225, 242)
        End With
    Next c

    ' Formatear viaje como "01/26" desde "GBA0126"
    Dim viajeCorto As String
    If Len(viaje) >= 7 Then
        viajeCorto = Mid(viaje, 4, 2) & "/" & Mid(viaje, 6, 2)
    Else
        viajeCorto = viaje
    End If

    Dim buqueNombre As String
    buqueNombre = "GRANDE " & MapearCodigoBuque(Left(viaje, 3))

    ' Datos - primero INWARD, luego OUTWARD
    Dim filaOut As Long
    filaOut = 2

    ' INWARD
    filaOut = EscribirBound(wsOutput, tblAnalisis, filaOut, "INWARD", buqueNombre, viajeCorto)

    ' Fila separadora
    filaOut = filaOut + 1

    ' OUTWARD
    filaOut = EscribirBound(wsOutput, tblAnalisis, filaOut, "OUTWARD", buqueNombre, viajeCorto)

    ' Ajustar anchos
    wsOutput.Columns("A").ColumnWidth = 28
    wsOutput.Columns("B").ColumnWidth = 22
    wsOutput.Columns("C").ColumnWidth = 8
    wsOutput.Columns("D").ColumnWidth = 10
    wsOutput.Columns("E").ColumnWidth = 16
    wsOutput.Columns("F").ColumnWidth = 16
    wsOutput.Columns("G").ColumnWidth = 16
    wsOutput.Columns("H").ColumnWidth = 10
    wsOutput.Columns("I").ColumnWidth = 10
    wsOutput.Columns("J").ColumnWidth = 14
    wsOutput.Columns("K").ColumnWidth = 8
    wsOutput.Columns("L").ColumnWidth = 14

    ' Guardar
    Dim rutaSalida As String
    rutaSalida = GetRutaSalidas()
    CrearCarpetaSiNoExiste rutaSalida

    Dim nombreArchivo As String
    nombreArchivo = "Analisis_Cobrados_" & viaje & "_" & GetTimestamp() & ".xlsx"

    Application.DisplayAlerts = False
    wbOutput.SaveAs rutaSalida & nombreArchivo, xlOpenXMLWorkbook
    Application.DisplayAlerts = True

    MsgBox "Archivo generado: " & nombreArchivo, vbInformation
End Sub


Private Function EscribirBound(ws As Worksheet, tblAnalisis As ListObject, _
    filaInicio As Long, bound As String, buqueNombre As String, viajeCorto As String) As Long

    Dim fila As Long
    fila = filaInicio
    Dim i As Long

    If tblAnalisis.DataBodyRange Is Nothing Then
        EscribirBound = fila
        Exit Function
    End If

    For i = 1 To tblAnalisis.ListRows.Count
        If CStr(tblAnalisis.ListColumns("Bound").DataBodyRange.Cells(i, 1).Value) = bound Then
            ws.Cells(fila, 1).Value = "ATLANTIC LINES S.P.A."
            ws.Cells(fila, 2).Value = buqueNombre
            ws.Cells(fila, 3).Value = viajeCorto
            ws.Cells(fila, 4).Value = bound
            ws.Cells(fila, 5).Value = CStr(tblAnalisis.ListColumns("Puerto_Arg").DataBodyRange.Cells(i, 1).Value)
            ws.Cells(fila, 6).Value = CStr(tblAnalisis.ListColumns("Puerto_Ext").DataBodyRange.Cells(i, 1).Value)
            ws.Cells(fila, 7).Value = CStr(tblAnalisis.ListColumns("Shipment_ID").DataBodyRange.Cells(i, 1).Value)
            ws.Cells(fila, 8).Value = CStr(tblAnalisis.ListColumns("Charge_Type").DataBodyRange.Cells(i, 1).Value)
            ws.Cells(fila, 9).Value = CStr(tblAnalisis.ListColumns("Currency").DataBodyRange.Cells(i, 1).Value)

            ' Usar monto cobrado si existe, sino el esperado
            Dim montoCob As Double
            Dim montoEsp As Double
            montoCob = CDbl(tblAnalisis.ListColumns("Monto_Cobrado").DataBodyRange.Cells(i, 1).Value)
            montoEsp = CDbl(tblAnalisis.ListColumns("Monto_Esperado").DataBodyRange.Cells(i, 1).Value)

            ws.Cells(fila, 10).Value = IIf(montoCob <> 0, montoCob, montoEsp)
            ws.Cells(fila, 10).NumberFormat = "#,##0.00"
            ws.Cells(fila, 11).Value = CDbl(tblAnalisis.ListColumns("ROE").DataBodyRange.Cells(i, 1).Value)
            ws.Cells(fila, 12).Value = CDbl(tblAnalisis.ListColumns("USD_Amount").DataBodyRange.Cells(i, 1).Value)
            ws.Cells(fila, 12).NumberFormat = "#,##0.00"

            fila = fila + 1
        End If
    Next i

    EscribirBound = fila
End Function


Private Function MapearCodigoBuque(ByVal codigo As String) As String
    Select Case UCase(codigo)
        Case "GBA": MapearCodigoBuque = "BS. AS."
        Case "GNI": MapearCodigoBuque = "NIGERIA"
        Case "GHA": MapearCodigoBuque = "HALIFAX"
        Case "GRS": MapearCodigoBuque = "ROMA"
        Case "GFR": MapearCodigoBuque = "FLORIDA"
        Case "GTX": MapearCodigoBuque = "TEXAS"
        Case "GSL": MapearCodigoBuque = "SAN LORENZO"
        Case "GTL": MapearCodigoBuque = "TORINO"
        Case "GCB": MapearCodigoBuque = "CAMEROON"
        Case Else: MapearCodigoBuque = codigo
    End Select
End Function
