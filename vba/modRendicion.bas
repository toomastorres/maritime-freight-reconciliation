Attribute VB_Name = "modRendicion"
Option Explicit

' ============================================================================
' modRendicion - Generacion de rendicion por Viaje de Arribo
' Sistema Conciliador Maritimo v2.0
'
' CLAVE: La rendicion se agrupa por Viaje_Final (buque de arribo),
' NO por Viaje_Matriz. Una rendicion puede incluir facturas de
' multiples viajes de Napoles que llegaron en el mismo buque.
' ============================================================================

Public Sub GENERAR_RENDICION()
    Dim tblMaestra As ListObject
    Dim viajeArribo As String
    Dim roeAgencia As Double
    Dim wsPlantilla As Worksheet

    On Error GoTo ErrorHandler

    Set tblMaestra = GetTabla(TABLA_MAESTRA)
    If tblMaestra Is Nothing Or tblMaestra.DataBodyRange Is Nothing Then
        MsgBox "BASE_MAESTRA esta vacia.", vbExclamation
        Exit Sub
    End If

    ' Pedir viaje de arribo
    viajeArribo = PedirViajeArribo(tblMaestra)
    If Len(viajeArribo) = 0 Then Exit Sub

    ' Verificar si hay facturas EUR para pedir ROE
    Dim tieneEUR As Boolean
    tieneEUR = TieneFacturasEUR(tblMaestra, viajeArribo)

    roeAgencia = 0
    If tieneEUR Then
        Dim inputROE As String
        inputROE = InputBox("El viaje " & viajeArribo & " tiene facturas en EUR." & vbCrLf & _
                           "Ingrese el Tipo de Cambio Agencia (EUR/USD):" & vbCrLf & _
                           "Ejemplo: 1.19", _
                           "ROE Agencia", "")
        If Len(Trim(inputROE)) > 0 Then
            roeAgencia = CDbl(Replace(inputROE, ",", "."))
        End If
    End If

    Application.ScreenUpdating = False

    ' Crear nuevo workbook desde plantilla
    Dim wbOutput As Workbook
    Set wsPlantilla = ThisWorkbook.Sheets(HOJA_PLANTILLA)
    wsPlantilla.Copy  ' Crea un nuevo workbook con la copia
    Set wbOutput = ActiveWorkbook
    Dim wsOutput As Worksheet
    Set wsOutput = wbOutput.Sheets(1)
    wsOutput.Name = Left(viajeArribo, 31)  ' Nombre de hoja (max 31 chars)

    ' Llenar header
    wsOutput.Cells(1, 2).Value = "ATLANTIC MARITIME AGENCY S.A"
    wsOutput.Cells(3, 2).Value = viajeArribo
    If roeAgencia > 0 Then
        wsOutput.Cells(3, 5).Value = roeAgencia
    End If

    ' Headers de detalle (fila 6)
    wsOutput.Cells(6, 1).Value = Chr(78) & Chr(176) & " FACTURA"  ' N° FACTURA
    wsOutput.Cells(6, 2).Value = "FECHA"
    wsOutput.Cells(6, 3).Value = "SHIPMENT (BL)"
    wsOutput.Cells(6, 4).Value = "POL"
    wsOutput.Cells(6, 5).Value = "POD"
    wsOutput.Cells(6, 6).Value = "MONTO (USD)"
    wsOutput.Cells(6, 7).Value = "MONTO ORIG. (EUR)"
    wsOutput.Cells(6, 8).Value = "ROE MATRIZ"
    wsOutput.Cells(6, 9).Value = "DIFERENCIA USD"

    ' Estilo headers
    Dim c As Long
    For c = 1 To 9
        With wsOutput.Cells(6, c)
            .Font.Bold = True
            .Font.Name = "Arial"
            .Font.Size = 9
            .Interior.Color = RGB(217, 225, 242)
        End With
    Next c

    ' Llenar detalle: todas las facturas donde Viaje_Final = viajeArribo
    Dim filaOutput As Long
    filaOutput = 7

    Dim totalUSD As Double
    Dim totalEUR As Double
    Dim totalDifROE As Double
    totalUSD = 0
    totalEUR = 0
    totalDifROE = 0

    Dim i As Long
    For i = 1 To tblMaestra.ListRows.Count
        Dim vjFinal As String
        Dim vjCerrado As String

        vjFinal = CStr(tblMaestra.ListColumns("Viaje_Final").DataBodyRange.Cells(i, 1).Value)
        vjCerrado = CStr(tblMaestra.ListColumns("Viaje_Cerrado").DataBodyRange.Cells(i, 1).Value)

        If vjFinal = viajeArribo And UCase(vjCerrado) <> "SI" Then
            Dim idFactura As Variant
            Dim fechaEmision As Variant
            Dim shipment As String
            Dim pol As String
            Dim pod As String
            Dim montoUSD As Double
            Dim montoEUR As Variant
            Dim roeMatriz As Variant
            Dim difROE As Double

            idFactura = tblMaestra.ListColumns("ID_Factura").DataBodyRange.Cells(i, 1).Value
            fechaEmision = tblMaestra.ListColumns("Fecha_Emision").DataBodyRange.Cells(i, 1).Value
            shipment = CStr(tblMaestra.ListColumns("Shipment_ID").DataBodyRange.Cells(i, 1).Value)
            pol = CStr(tblMaestra.ListColumns("POL").DataBodyRange.Cells(i, 1).Value)
            pod = CStr(tblMaestra.ListColumns("POD").DataBodyRange.Cells(i, 1).Value)
            montoUSD = CDbl(tblMaestra.ListColumns("Monto_USD").DataBodyRange.Cells(i, 1).Value)
            montoEUR = tblMaestra.ListColumns("Monto_EUR_Original").DataBodyRange.Cells(i, 1).Value
            roeMatriz = tblMaestra.ListColumns("ROE_Matriz").DataBodyRange.Cells(i, 1).Value

            ' Escribir fila
            wsOutput.Cells(filaOutput, 1).Value = idFactura
            wsOutput.Cells(filaOutput, 2).Value = fechaEmision
            wsOutput.Cells(filaOutput, 2).NumberFormat = "yyyy-mm-dd"
            wsOutput.Cells(filaOutput, 3).Value = shipment
            wsOutput.Cells(filaOutput, 4).Value = pol
            wsOutput.Cells(filaOutput, 5).Value = pod
            wsOutput.Cells(filaOutput, 6).Value = montoUSD
            wsOutput.Cells(filaOutput, 6).NumberFormat = "#,##0.00"

            totalUSD = totalUSD + montoUSD

            ' EUR y ROE
            If Not IsEmpty(montoEUR) And IsNumeric(montoEUR) And CDbl(montoEUR) <> 0 Then
                wsOutput.Cells(filaOutput, 7).Value = CDbl(montoEUR)
                wsOutput.Cells(filaOutput, 7).NumberFormat = "#,##0.00"
                totalEUR = totalEUR + CDbl(montoEUR)

                If Not IsEmpty(roeMatriz) And IsNumeric(roeMatriz) Then
                    wsOutput.Cells(filaOutput, 8).Value = CDbl(roeMatriz)
                    wsOutput.Cells(filaOutput, 8).NumberFormat = "#,##0.0000"
                End If

                ' Calcular diferencia ROE por linea
                If roeAgencia > 0 Then
                    difROE = CDbl(montoEUR) * roeAgencia - montoUSD
                    wsOutput.Cells(filaOutput, 9).Value = Round(difROE, 4)
                    wsOutput.Cells(filaOutput, 9).NumberFormat = "#,##0.0000"
                    totalDifROE = totalDifROE + difROE
                End If
            End If

            filaOutput = filaOutput + 1
        End If
    Next i

    ' Fila vacia
    filaOutput = filaOutput + 1

    ' TOTALES
    wsOutput.Cells(filaOutput, 4).Value = "TOTALES:"
    wsOutput.Cells(filaOutput, 4).Font.Bold = True
    wsOutput.Cells(filaOutput, 6).Value = totalUSD
    wsOutput.Cells(filaOutput, 6).NumberFormat = "#,##0.00"
    wsOutput.Cells(filaOutput, 6).Font.Bold = True

    If totalEUR <> 0 Then
        wsOutput.Cells(filaOutput, 7).Value = totalEUR
        wsOutput.Cells(filaOutput, 7).NumberFormat = "#,##0.00"
        wsOutput.Cells(filaOutput, 7).Font.Bold = True

        wsOutput.Cells(filaOutput, 9).Value = Round(totalDifROE, 4)
        wsOutput.Cells(filaOutput, 9).NumberFormat = "#,##0.0000"
        wsOutput.Cells(filaOutput, 9).Font.Bold = True
    End If

    filaOutput = filaOutput + 2

    ' DIFERENCIA DE ROE (si aplica)
    If roeAgencia > 0 And totalDifROE <> 0 Then
        wsOutput.Cells(filaOutput, 4).Value = "DIFERENCIA DE ROE:"
        wsOutput.Cells(filaOutput, 4).Font.Bold = True
        wsOutput.Cells(filaOutput, 5).Value = Round(Abs(totalDifROE), 4)
        wsOutput.Cells(filaOutput, 5).NumberFormat = "#,##0.0000"

        If totalDifROE > 0 Then
            wsOutput.Cells(filaOutput, 6).Value = DIR_FAVOR_NUESTRO
        Else
            wsOutput.Cells(filaOutput, 6).Value = DIR_FAVOR_NAPOLES
        End If
        wsOutput.Cells(filaOutput, 6).Font.Bold = True
    End If

    ' Ajustar anchos
    wsOutput.Columns("A").ColumnWidth = 12
    wsOutput.Columns("B").ColumnWidth = 14
    wsOutput.Columns("C").ColumnWidth = 16
    wsOutput.Columns("D").ColumnWidth = 10
    wsOutput.Columns("E").ColumnWidth = 10
    wsOutput.Columns("F").ColumnWidth = 16
    wsOutput.Columns("G").ColumnWidth = 18
    wsOutput.Columns("H").ColumnWidth = 12
    wsOutput.Columns("I").ColumnWidth = 16

    ' Guardar
    Dim rutaSalida As String
    rutaSalida = GetRutaSalidas()
    CrearCarpetaSiNoExiste rutaSalida

    Dim nombreArchivo As String
    nombreArchivo = "Rendicion_" & viajeArribo & "_" & GetTimestamp() & ".xlsx"

    Application.DisplayAlerts = False
    wbOutput.SaveAs rutaSalida & nombreArchivo, xlOpenXMLWorkbook
    Application.DisplayAlerts = True

    Application.ScreenUpdating = True

    EscribirLog "GENERAR_RENDICION", viajeArribo, nombreArchivo, "OK"

    MsgBox "Rendicion generada exitosamente:" & vbCrLf & _
           nombreArchivo & vbCrLf & vbCrLf & _
           "Total USD: " & Format(totalUSD, "#,##0.00") & vbCrLf & _
           IIf(totalEUR <> 0, "Total EUR: " & Format(totalEUR, "#,##0.00") & vbCrLf, "") & _
           IIf(totalDifROE <> 0, "Dif. ROE: " & Format(Abs(totalDifROE), "#,##0.0000") & _
               " " & IIf(totalDifROE > 0, DIR_FAVOR_NUESTRO, DIR_FAVOR_NAPOLES), ""), _
           vbInformation, "Rendicion Generada"

    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    MsgBox "Error generando rendicion: " & Err.Description, vbCritical
    EscribirLog "GENERAR_RENDICION", viajeArribo, "ERROR: " & Err.Description, "ERROR"
End Sub


Private Function PedirViajeArribo(tbl As ListObject) As String
    ' Obtiene lista de viajes activos y pide seleccion
    Dim dictViajes As Object
    Set dictViajes = CreateObject("Scripting.Dictionary")

    Dim i As Long
    For i = 1 To tbl.ListRows.Count
        Dim vj As String
        Dim vc As String
        vj = CStr(tbl.ListColumns("Viaje_Final").DataBodyRange.Cells(i, 1).Value)
        vc = CStr(tbl.ListColumns("Viaje_Cerrado").DataBodyRange.Cells(i, 1).Value)

        If Len(vj) > 0 And UCase(vc) <> "SI" Then
            dictViajes(vj) = True
        End If
    Next i

    If dictViajes.Count = 0 Then
        MsgBox "No hay viajes activos para rendir.", vbInformation
        PedirViajeArribo = ""
        Exit Function
    End If

    ' Construir lista
    Dim lista As String
    Dim vKey As Variant
    For Each vKey In dictViajes.Keys
        lista = lista & CStr(vKey) & vbCrLf
    Next vKey

    Dim input_ As String
    input_ = InputBox("Viajes de arribo activos:" & vbCrLf & lista & vbCrLf & _
                      "Ingrese el viaje a rendir:", _
                      "Seleccionar Viaje", "")

    PedirViajeArribo = UCase(Trim(input_))
End Function


Private Function TieneFacturasEUR(tbl As ListObject, viajeArribo As String) As Boolean
    Dim i As Long
    TieneFacturasEUR = False

    For i = 1 To tbl.ListRows.Count
        If CStr(tbl.ListColumns("Viaje_Final").DataBodyRange.Cells(i, 1).Value) = viajeArribo Then
            Dim montoEUR As Variant
            montoEUR = tbl.ListColumns("Monto_EUR_Original").DataBodyRange.Cells(i, 1).Value
            If Not IsEmpty(montoEUR) And IsNumeric(montoEUR) And CDbl(montoEUR) <> 0 Then
                TieneFacturasEUR = True
                Exit Function
            End If
        End If
    Next i
End Function
