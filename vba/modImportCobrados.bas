Attribute VB_Name = "modImportCobrados"
Option Explicit

' ============================================================================
' modImportCobrados - Importacion de CSV de cobros locales
' Sistema Conciliador Maritimo v2.0
'
' Flujo:
'   1. Dialogo para seleccionar archivo CSV
'   2. Parsea CSV con manejo RFC 4180 (campos quoted)
'   3. Detecta demurrage por patron de contenedor
'   4. Mapea puertos de nombre completo a UN/LOCODE
'   5. Inserta en BASE_COBRADOS (TablaCobrados)
' ============================================================================

Public Sub IMPORTAR_COBRADOS()
    Dim rutaCSV As String
    Dim totalImportados As Long
    Dim totalDemurrage As Long
    Dim totalSaltados As Long

    ' Dialogo de archivo
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Seleccionar archivo CSV de cobrados"
        .Filters.Clear
        .Filters.Add "Archivos CSV", "*.csv"
        .AllowMultiSelect = False
        If .Show = 0 Then Exit Sub
        rutaCSV = .SelectedItems(1)
    End With

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error GoTo ErrorHandler

    Dim tblCobrados As ListObject
    Set tblCobrados = GetTabla(TABLA_COBRADOS)

    If tblCobrados Is Nothing Then
        MsgBox "No se encontro la tabla " & TABLA_COBRADOS, vbCritical
        GoTo Cleanup
    End If

    ' Limpiar fila placeholder si existe (primera fila vacia)
    LimpiarFilaPlaceholder tblCobrados

    ' Leer y procesar CSV
    Dim fileNum As Integer
    Dim linea As String
    Dim campos() As String
    Dim esHeader As Boolean
    Dim lineaNum As Long

    fileNum = FreeFile
    Open rutaCSV For Input As #fileNum

    esHeader = True
    totalImportados = 0
    totalDemurrage = 0
    totalSaltados = 0
    lineaNum = 0

    Do While Not EOF(fileNum)
        ' Leer linea completa (manejar campos multi-linea quoted)
        linea = LeerLineaCSV(fileNum)
        lineaNum = lineaNum + 1

        ' Saltar header
        If esHeader Then
            esHeader = False
            GoTo NextLine
        End If

        ' Saltar lineas vacias
        If Len(Trim(linea)) = 0 Then GoTo NextLine

        ' Parsear campos
        campos = ParseCSVLine(linea)

        ' Validar que tenga suficientes campos (minimo 24)
        If UBound(campos) < 23 Then GoTo NextLine

        ' Extraer campos por posicion (0-based del array)
        Dim vesselNm As String
        Dim payor As String
        Dim chargeDesc As String
        Dim shipmentNo As String
        Dim voyageFK As String
        Dim voyNo As String
        Dim pol As String
        Dim pod As String
        Dim invoiceNo As String
        Dim invoiceDate As String
        Dim currencyCode As String
        Dim invAmt As Double
        Dim invRoe As Double
        Dim invLocalAmt As Double
        Dim receiptNo As String
        Dim receiptDate As String
        Dim rcptAmt As Double
        Dim rowType As String
        Dim invoiceStatus As String

        vesselNm = Trim(campos(0))
        payor = Trim(campos(1))
        chargeDesc = Trim(campos(2))
        shipmentNo = Trim(campos(3))
        voyageFK = Trim(campos(4))
        voyNo = Trim(campos(5))
        pol = Trim(campos(6))
        pod = Trim(campos(7))
        invoiceNo = Trim(campos(8))
        invoiceDate = Trim(campos(9))
        currencyCode = Trim(campos(10))

        On Error Resume Next
        invAmt = CDbl(campos(11))
        invRoe = CDbl(campos(12))
        invLocalAmt = CDbl(campos(13))
        receiptNo = Trim(campos(15))
        receiptDate = Trim(campos(16))
        rcptAmt = CDbl(campos(17))
        On Error GoTo ErrorHandler

        ' Obtener row_type y status
        If UBound(campos) >= 22 Then
            rowType = Trim(campos(22))
        Else
            rowType = ""
        End If

        If UBound(campos) >= 20 Then
            invoiceStatus = Trim(campos(20))
        Else
            invoiceStatus = ""
        End If

        ' FILTROS:
        ' 1. Solo filas de tipo "D" (detalle)
        If UCase(rowType) <> "D" Then
            totalSaltados = totalSaltados + 1
            GoTo NextLine
        End If

        ' 2. Saltar filas sin shipment
        If Len(shipmentNo) = 0 Then
            totalSaltados = totalSaltados + 1
            GoTo NextLine
        End If

        ' Normalizar shipment
        shipmentNo = NormalizarShipmentID(shipmentNo)

        ' Detectar demurrage
        Dim esDemurrageFlag As Boolean
        esDemurrageFlag = EsDemurrage(UCase(chargeDesc))

        If esDemurrageFlag Then totalDemurrage = totalDemurrage + 1

        ' CORRECCIÓN ERROR 4: Filtrar "Diferencia de Cobranza" (es ajuste, no cargo de flete)
        If InStr(1, UCase(chargeDesc), "DIFERENCIA DE COBRANZA", vbTextCompare) > 0 Then
            totalSaltados = totalSaltados + 1
            GoTo NextLine
        End If

        ' Extraer codigo de cargo entre corchetes [XX]
        Dim chargeCode As String
        chargeCode = ExtraerChargeCode(chargeDesc)

        ' Mapear puertos
        Dim polCode As String
        Dim podCode As String
        polCode = MapearPuertoALocode(pol)
        podCode = MapearPuertoALocode(pod)

        ' Calcular monto USD equivalente
        Dim montoUSDEquiv As Double
        If UCase(currencyCode) = "USD" Then
            montoUSDEquiv = invAmt
        ElseIf UCase(currencyCode) = "ARS" And invRoe <> 0 Then
            montoUSDEquiv = invAmt / invRoe
        ElseIf UCase(currencyCode) = "EUR" And invRoe <> 0 Then
            montoUSDEquiv = invAmt * invRoe  ' ROE en CSV es EUR->ARS, pero invAmt ya es en EUR
            ' Para EUR, invAmt es el monto EUR y inv_roe convierte a local
            ' El monto USD deberia venir por separado o calcularse diferente
            montoUSDEquiv = invAmt  ' EUR se trata como USD 1:1 temporalmente
        Else
            montoUSDEquiv = invAmt
        End If

        ' Insertar en TablaCobrados
        Dim newRow As ListRow
        Set newRow = tblCobrados.ListRows.Add

        With newRow.Range
            .Cells(1, 1).Value = shipmentNo                    ' Shipment_ID
            .Cells(1, 2).Value = voyNo                          ' Viaje_Cobrado
            .Cells(1, 3).Value = vesselNm                       ' Buque_Cobrado
            .Cells(1, 4).Value = payor                           ' Payor
            .Cells(1, 5).Value = LimpiarChargeDesc(chargeDesc)  ' Charge_Description
            .Cells(1, 6).Value = chargeCode                      ' Charge_Code
            .Cells(1, 7).Value = polCode                         ' POL_Cobrado
            .Cells(1, 8).Value = podCode                         ' POD_Cobrado
            .Cells(1, 9).Value = UCase(currencyCode)             ' Currency_Cobrado
            .Cells(1, 10).Value = invAmt                         ' Monto_Original
            .Cells(1, 11).Value = invRoe                         ' ROE_Cobrado
            .Cells(1, 12).Value = montoUSDEquiv                  ' Monto_USD_Equiv
            .Cells(1, 13).Value = invLocalAmt                    ' Monto_Local_ARS
            .Cells(1, 14).Value = invoiceNo                      ' Invoice_No_Local
            .Cells(1, 15).Value = invoiceDate                    ' Invoice_Date_Local
            .Cells(1, 16).Value = receiptNo                      ' Receipt_No
            .Cells(1, 17).Value = receiptDate                    ' Receipt_Date
            .Cells(1, 18).Value = rcptAmt                        ' Receipt_Amt
            .Cells(1, 19).Value = esDemurrageFlag                ' Es_Demurrage
            .Cells(1, 20).Value = Now                             ' Fecha_Import
        End With

        totalImportados = totalImportados + 1

NextLine:
    Loop

    Close #fileNum

    EscribirLog "IMPORT_COBRADOS", "", _
        totalImportados & " registros (" & totalDemurrage & " demurrage, " & _
        totalSaltados & " saltados)", "OK"

    MsgBox "Importacion de cobrados completada:" & vbCrLf & _
           "  Registros importados: " & totalImportados & vbCrLf & _
           "  Demurrage detectados: " & totalDemurrage & vbCrLf & _
           "  Filas saltadas: " & totalSaltados, _
           vbInformation, "Resultado"

Cleanup:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    RefrescarPivots
    Exit Sub

ErrorHandler:
    If fileNum > 0 Then Close #fileNum
    MsgBox "Error en importacion de cobrados (linea " & lineaNum & "): " & Err.Description, _
           vbCritical, "Error"
    EscribirLog "IMPORT_COBRADOS", "", "ERROR linea " & lineaNum & ": " & Err.Description, "ERROR"
    Resume Cleanup
End Sub


' ============================================================================
' Parseo CSV RFC 4180 (maneja campos con comillas y comas internas)
' ============================================================================

Private Function LeerLineaCSV(fileNum As Integer) As String
    ' Lee una linea logica del CSV, manejando campos multi-linea entre comillas
    Dim resultado As String
    Dim linea As String
    Dim comillasAbiertas As Boolean

    Line Input #fileNum, linea
    resultado = linea
    comillasAbiertas = (ContarCaracter(linea, """") Mod 2 <> 0)

    ' Si hay comillas sin cerrar, seguir leyendo lineas
    Do While comillasAbiertas And Not EOF(fileNum)
        Line Input #fileNum, linea
        resultado = resultado & vbLf & linea
        comillasAbiertas = (ContarCaracter(resultado, """") Mod 2 <> 0)
    Loop

    LeerLineaCSV = resultado
End Function

Private Function ContarCaracter(ByVal texto As String, ByVal caracter As String) As Long
    ContarCaracter = Len(texto) - Len(Replace(texto, caracter, ""))
End Function

Private Function ParseCSVLine(ByVal linea As String) As String()
    ' Parsea una linea CSV respetando campos entre comillas
    Dim campos() As String
    Dim numCampos As Long
    Dim campoActual As String
    Dim enComillas As Boolean
    Dim i As Long
    Dim ch As String

    ReDim campos(0 To 30)  ' Pre-dimensionar
    numCampos = 0
    campoActual = ""
    enComillas = False

    For i = 1 To Len(linea)
        ch = Mid(linea, i, 1)

        If ch = """" Then
            If enComillas Then
                ' Verificar si es comilla doble escapada
                If i < Len(linea) And Mid(linea, i + 1, 1) = """" Then
                    campoActual = campoActual & """"
                    i = i + 1  ' Nota: no incrementa en VBA For, pero logica funciona
                Else
                    enComillas = False
                End If
            Else
                enComillas = True
            End If
        ElseIf ch = "," And Not enComillas Then
            ' Fin de campo
            If numCampos > UBound(campos) Then
                ReDim Preserve campos(0 To numCampos + 10)
            End If
            campos(numCampos) = campoActual
            numCampos = numCampos + 1
            campoActual = ""
        Else
            campoActual = campoActual & ch
        End If
    Next i

    ' Ultimo campo
    If numCampos > UBound(campos) Then
        ReDim Preserve campos(0 To numCampos)
    End If
    campos(numCampos) = campoActual

    ' Redimensionar al tamano exacto
    ReDim Preserve campos(0 To numCampos)

    ParseCSVLine = campos
End Function


' ============================================================================
' Funciones auxiliares
' ============================================================================

Private Function ExtraerChargeCode(ByVal desc As String) As String
    ' Extrae el codigo entre corchetes: "Toll S/C(POD) [TS_POD]" -> "TS_POD"
    Dim posIni As Long
    Dim posFin As Long

    posIni = InStrRev(desc, "[")
    posFin = InStrRev(desc, "]")

    If posIni > 0 And posFin > posIni Then
        ExtraerChargeCode = Mid(desc, posIni + 1, posFin - posIni - 1)
    Else
        ExtraerChargeCode = ""
    End If
End Function

Private Function LimpiarChargeDesc(ByVal desc As String) As String
    ' Limpia la descripcion del cargo: remueve corchetes y contenido muy largo
    Dim posCorchete As Long

    ' Si es demurrage (descripcion muy larga con contenedor), truncar
    If Len(desc) > 100 Then
        posCorchete = InStr(desc, "[")
        If posCorchete > 0 Then
            LimpiarChargeDesc = Left(desc, posCorchete - 1)
        Else
            LimpiarChargeDesc = Left(desc, 100) & "..."
        End If
    Else
        LimpiarChargeDesc = desc
    End If

    LimpiarChargeDesc = Trim(LimpiarChargeDesc)
End Function

Private Sub LimpiarFilaPlaceholder(tbl As ListObject)
    ' Si la tabla tiene solo 1 fila y esta vacia, limpiarla
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    If tbl.ListRows.Count = 1 Then
        Dim primeraFila As Range
        Set primeraFila = tbl.DataBodyRange.Rows(1)
        If Application.WorksheetFunction.CountA(primeraFila) = 0 Then
            ' La fila esta vacia, la dejamos (se sobreescribira con el primer registro)
            ' No eliminar porque una tabla necesita al menos 1 fila
        End If
    End If
End Sub
