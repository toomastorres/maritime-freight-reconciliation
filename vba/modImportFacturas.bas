Attribute VB_Name = "modImportFacturas"
Option Explicit

' ============================================================================
' modImportFacturas - Importacion de facturas XLSX de Napoles
' Sistema Conciliador Maritimo v2.0
'
' Flujo:
'   1. Escanea 01_Entrada_XLSX por archivos .xlsx
'   2. Parsea filename: {BuqueViaje}_{NroFactura}.xlsx
'   3. Lee datos del XLSX (Sail Dt, POL, POD, Shipment#, etc.)
'   4. Detecta EUR/USD, notas de credito, trasbordos
'   5. Inserta en BASE_MAESTRA (TablaMaestra)
'   6. Mueve archivo procesado a 02_Procesados con timestamp
' ============================================================================

Public Sub IMPORTAR_FACTURAS()
    Dim rutaEntrada As String
    Dim rutaProcesados As String
    Dim archivo As String
    Dim totalImportados As Long
    Dim totalArchivos As Long
    Dim trasbordosPendientes As Collection

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error GoTo ErrorHandler

    rutaEntrada = GetRutaEntrada()
    rutaProcesados = GetRutaProcesados()

    ' Verificar que existan las carpetas
    CrearCarpetaSiNoExiste rutaEntrada
    CrearCarpetaSiNoExiste rutaProcesados

    ' Buscar archivos XLSX en carpeta de entrada
    archivo = Dir(rutaEntrada & "*.xlsx")
    If archivo = "" Then
        MsgBox "No se encontraron archivos XLSX en:" & vbCrLf & rutaEntrada, _
               vbInformation, "Sin archivos"
        GoTo Cleanup
    End If

    Set trasbordosPendientes = New Collection
    totalImportados = 0
    totalArchivos = 0

    ' Procesar cada archivo
    Do While archivo <> ""
        Dim resultado As Long
        resultado = ProcesarArchivoNapoles(rutaEntrada & archivo, trasbordosPendientes)

        If resultado > 0 Then
            ' Mover a procesados con timestamp
            Dim nuevoNombre As String
            nuevoNombre = GetTimestamp() & "_" & archivo
            Name rutaEntrada & archivo As rutaProcesados & nuevoNombre
            totalImportados = totalImportados + resultado
            totalArchivos = totalArchivos + 1
        ElseIf resultado = -1 Then
            ' Formato invalido - no mover
            MsgBox "Formato de filename invalido: " & archivo & vbCrLf & _
                   "Formato esperado: {BuqueViaje}_{NroFactura}.xlsx" & vbCrLf & _
                   "Ejemplo: ATL0126_006000070000000001.xlsx", _
                   vbExclamation, "Error de formato"
        End If
        ' resultado = 0 significa que todos eran duplicados

        archivo = Dir()
    Loop

    ' Registrar en log
    EscribirLog "IMPORT_FACTURAS", "", _
        totalArchivos & " archivos, " & totalImportados & " registros", "OK"

    ' Si hay trasbordos pendientes, ofrecer asignar buque
    If trasbordosPendientes.Count > 0 Then
        Dim resp As VbMsgBoxResult
        resp = MsgBox("Se detectaron " & trasbordosPendientes.Count & " trasbordos." & vbCrLf & _
                      "Desea asignar el buque de arribo ahora?", _
                      vbYesNo + vbQuestion, "Trasbordos detectados")
        If resp = vbYes Then
            AsignarTrasbordosPendientes
        End If
    End If

    MsgBox "Importacion completada:" & vbCrLf & _
           "  Archivos procesados: " & totalArchivos & vbCrLf & _
           "  Registros importados: " & totalImportados & vbCrLf & _
           "  Trasbordos detectados: " & trasbordosPendientes.Count, _
           vbInformation, "Resultado"

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    RefrescarPivots
    Exit Sub

ErrorHandler:
    MsgBox "Error en importacion: " & Err.Description, vbCritical, "Error"
    EscribirLog "IMPORT_FACTURAS", "", "ERROR: " & Err.Description, "ERROR"
    Resume Cleanup
End Sub


Private Function ProcesarArchivoNapoles(ByVal rutaCompleta As String, _
    ByRef trasbordos As Collection) As Long
    ' Retorna: cantidad de registros importados, -1 si formato invalido, 0 si duplicados

    Dim filename As String
    Dim parsed As Variant
    Dim wbSource As Workbook
    Dim wsSource As Worksheet
    Dim tblMaestra As ListObject
    Dim fila As Long
    Dim ultimaFila As Long
    Dim importados As Long

    filename = Dir(rutaCompleta)
    parsed = ParseNaplesFilename(filename)

    If IsEmpty(parsed) Then
        ProcesarArchivoNapoles = -1
        Exit Function
    End If

    Dim viajeMatriz As String
    Dim codigoBuque As String
    Dim nroViaje As String
    Dim invoiceFullNumber As String

    viajeMatriz = parsed(0)          ' ATL0126
    codigoBuque = parsed(1)          ' GTX
    nroViaje = parsed(2)             ' 0126
    invoiceFullNumber = parsed(3)    ' 006000070000000001

    ' Obtener tabla maestra
    Set tblMaestra = GetTabla(TABLA_MAESTRA)
    If tblMaestra Is Nothing Then
        MsgBox "No se encontro la tabla " & TABLA_MAESTRA, vbCritical
        ProcesarArchivoNapoles = 0
        Exit Function
    End If

    ' Abrir archivo fuente en modo read-only
    Application.DisplayAlerts = False
    Set wbSource = Workbooks.Open(rutaCompleta, ReadOnly:=True, UpdateLinks:=0)
    Application.DisplayAlerts = True
    Set wsSource = wbSource.Sheets(1)

    ' Validar estructura: fila 1 debe tener headers esperados
    If Not ValidarEstructuraXLSX(wsSource) Then
        wbSource.Close SaveChanges:=False
        MsgBox "Estructura inesperada en: " & filename, vbExclamation
        ProcesarArchivoNapoles = 0
        Exit Function
    End If

    ' Determinar ultima fila con datos
    ultimaFila = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row
    importados = 0

    ' Procesar cada fila de datos (fila 2 en adelante)
    For fila = 2 To ultimaFila
        ' Leer campos del XLSX de Napoles
        Dim sailDate As Variant
        Dim pol As String
        Dim pod As String
        Dim invoiceNum As Variant
        Dim invDate As Variant
        Dim shipmentID As String
        Dim cvNumber As String
        Dim tariffAmt As Double
        Dim tariffCurr As String
        Dim invoiceAmt As Double
        Dim invoiceCurr As String

        sailDate = wsSource.Cells(fila, 1).Value       ' A: Sail Dt
        pol = Trim(CStr(wsSource.Cells(fila, 2).Value)) ' B: POL
        pod = Trim(CStr(wsSource.Cells(fila, 3).Value)) ' C: POD
        ' D: Agent Name (no usamos)
        ' E: ID# (no usamos)
        invoiceNum = wsSource.Cells(fila, 6).Value      ' F: Invoice#
        invDate = wsSource.Cells(fila, 7).Value          ' G: Inv. Date
        shipmentID = Trim(CStr(wsSource.Cells(fila, 8).Value))  ' H: Shipment#
        cvNumber = Trim(CStr(wsSource.Cells(fila, 9).Value))    ' I: CV#

        ' Manejar valores numericos
        On Error Resume Next
        tariffAmt = CDbl(wsSource.Cells(fila, 10).Value)   ' J: Tariff Amt.
        tariffCurr = Trim(CStr(wsSource.Cells(fila, 11).Value)) ' K: Tariff Curr
        invoiceAmt = CDbl(wsSource.Cells(fila, 12).Value)  ' L: Invoice Amt.
        invoiceCurr = Trim(CStr(wsSource.Cells(fila, 13).Value)) ' M: Invoice Curr
        On Error GoTo 0

        ' Saltar filas vacias
        If Len(shipmentID) = 0 Then GoTo NextRow

        ' Normalizar Shipment ID
        shipmentID = NormalizarShipmentID(shipmentID)

        ' Verificar duplicados
        If EsDuplicado(tblMaestra, invoiceFullNumber, shipmentID) Then
            GoTo NextRow
        End If

        ' Calcular campos derivados
        Dim montoUSD As Double
        Dim montoEUR As Double
        Dim roeMatriz As Double
        Dim esTrasbordo As Boolean
        Dim tipoViaje As String
        Dim esNotaCredito As Boolean

        montoUSD = invoiceAmt
        montoEUR = 0
        roeMatriz = 0

        ' Detectar conversion EUR -> USD
        If UCase(tariffCurr) = "EUR" And UCase(invoiceCurr) = "USD" Then
            montoEUR = tariffAmt
            If montoEUR <> 0 Then
                roeMatriz = montoUSD / montoEUR
            End If
        End If

        ' Detectar nota de credito
        esNotaCredito = (montoUSD < 0)

        ' Detectar trasbordo
        esTrasbordo = modUtilidades.EsTrasbordo(pol, pod)
        If esTrasbordo Then
            tipoViaje = "Trasbordo"
        Else
            tipoViaje = "Directo"
        End If

        ' Insertar en TablaMaestra
        Dim newRow As ListRow
        Set newRow = tblMaestra.ListRows.Add

        With newRow.Range
            ' Columnas existentes (A:N)
            .Cells(1, 1).Value = CLng(Right(invoiceFullNumber, 7))  ' ID_Factura (corto)
            .Cells(1, 2).Value = invDate                             ' Fecha_Emision
            .Cells(1, 3).Value = shipmentID                          ' Shipment_ID
            .Cells(1, 4).Value = UCase(pol)                          ' POL
            .Cells(1, 5).Value = UCase(pod)                          ' POD
            .Cells(1, 6).Value = montoUSD                            ' Monto_USD
            .Cells(1, 7).Value = IIf(montoEUR <> 0, "EUR " & Format(montoEUR, "#,##0.00"), "") ' Texto_EUR_Original
            .Cells(1, 8).Value = viajeMatriz                         ' Viaje_Matriz

            .Cells(1, 9).Value = tipoViaje                           ' Tipo_Viaje

            ' Buque_Final y Viaje_Final
            If tipoViaje = "Directo" Then
                .Cells(1, 10).Value = codigoBuque                    ' Buque_Final = codigo buque
                .Cells(1, 11).Value = viajeMatriz                    ' Viaje_Final = viaje completo
            Else
                .Cells(1, 10).Value = ""                              ' Pendiente asignacion
                .Cells(1, 11).Value = ""
            End If

            .Cells(1, 12).Value = ESTADO_NORMAL                     ' Estado_Operativo
            .Cells(1, 13).Value = ""                                  ' Observaciones
            .Cells(1, 14).Value = "NO"                                ' Viaje_Cerrado

            ' Columnas nuevas (O:AB)
            .Cells(1, 15).Value = invoiceFullNumber                   ' Invoice_Full_Number
            .Cells(1, 16).Value = sailDate                            ' Sail_Date
            .Cells(1, 17).Value = cvNumber                            ' CV_Number
            .Cells(1, 18).Value = IIf(montoEUR <> 0, montoEUR, "")  ' Monto_EUR_Original
            .Cells(1, 19).Value = UCase(tariffCurr)                  ' Tariff_Currency
            .Cells(1, 20).Value = IIf(roeMatriz <> 0, roeMatriz, "") ' ROE_Matriz
            .Cells(1, 21).Value = MATCH_UNMATCHED                    ' Cobrado_Match_Status
            .Cells(1, 22).Value = 0                                   ' Monto_Cobrado_USD
            .Cells(1, 23).Value = 0                                   ' Diferencia_Monto
            .Cells(1, 24).Value = ""                                  ' ROE_Agencia
            .Cells(1, 25).Value = ""                                  ' Diferencia_ROE_USD
            .Cells(1, 26).Value = ""                                  ' Direccion_Diferencia
            .Cells(1, 27).Value = esNotaCredito                       ' Es_Nota_Credito
            .Cells(1, 28).Value = Now                                 ' Fecha_Import
        End With

        importados = importados + 1

        ' Registrar trasbordo pendiente
        If esTrasbordo Then
            trasbordos.Add shipmentID & "|" & pol & "|" & pod & "|" & viajeMatriz
        End If

NextRow:
    Next fila

    wbSource.Close SaveChanges:=False
    ProcesarArchivoNapoles = importados
End Function


Private Function ValidarEstructuraXLSX(ws As Worksheet) As Boolean
    ' Verifica que las columnas clave esten presentes
    Dim h1 As String, h6 As String, h8 As String

    h1 = Trim(CStr(ws.Cells(1, 1).Value))   ' Sail Dt
    h6 = Trim(CStr(ws.Cells(1, 6).Value))   ' Invoice#
    h8 = Trim(CStr(ws.Cells(1, 8).Value))   ' Shipment#

    ValidarEstructuraXLSX = (InStr(1, h1, "Sail", vbTextCompare) > 0) And _
                             (InStr(1, h6, "Invoice", vbTextCompare) > 0) And _
                             (InStr(1, h8, "Shipment", vbTextCompare) > 0)
End Function


Private Function EsDuplicado(tbl As ListObject, invoiceFullNum As String, shipmentID As String) As Boolean
    ' Verifica si ya existe la combinacion Invoice_Full_Number + Shipment_ID
    Dim colInv As Range
    Dim colShip As Range
    Dim i As Long

    EsDuplicado = False

    On Error GoTo NoDup
    Set colInv = tbl.ListColumns("Invoice_Full_Number").DataBodyRange
    Set colShip = tbl.ListColumns("Shipment_ID").DataBodyRange

    If colInv Is Nothing Then Exit Function

    For i = 1 To colInv.Rows.Count
        If CStr(colInv.Cells(i, 1).Value) = invoiceFullNum And _
           CStr(colShip.Cells(i, 1).Value) = shipmentID Then
            EsDuplicado = True
            Exit Function
        End If
    Next i

NoDup:
End Function
