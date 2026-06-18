Attribute VB_Name = "modCierreViaje"
Option Explicit

' ============================================================================
' modCierreViaje - Cierre de viaje por Viaje de Arribo
' Sistema Conciliador Maritimo v2.0
'
' Valida que todos los shipments esten resueltos y mueve filas
' de BASE_MAESTRA a REGISTRO_CERRADOS.
' ============================================================================

Public Sub CERRAR_VIAJE()
    Dim tblMaestra As ListObject
    Dim viajeArribo As String

    On Error GoTo ErrorHandler

    Set tblMaestra = GetTabla(TABLA_MAESTRA)
    If tblMaestra Is Nothing Or tblMaestra.DataBodyRange Is Nothing Then
        MsgBox "BASE_MAESTRA esta vacia.", vbExclamation
        Exit Sub
    End If

    ' Pedir viaje
    viajeArribo = PedirViajeCerrar(tblMaestra)
    If Len(viajeArribo) = 0 Then Exit Sub

    ' ====================================================================
    ' VALIDACIONES previas al cierre
    ' ====================================================================
    Dim problemas As String
    problemas = ValidarViajePrevioAlCierre(tblMaestra, viajeArribo)

    If Len(problemas) > 0 Then
        Dim resp As VbMsgBoxResult
        resp = MsgBox("ADVERTENCIAS para " & viajeArribo & ":" & vbCrLf & vbCrLf & _
                      problemas & vbCrLf & _
                      "Desea cerrar el viaje de todas formas?", _
                      vbYesNo + vbExclamation, "Advertencias de cierre")
        If resp = vbNo Then Exit Sub
    Else
        resp = MsgBox("El viaje " & viajeArribo & " esta listo para cerrar." & vbCrLf & _
                      "Todos los shipments estan conciliados." & vbCrLf & vbCrLf & _
                      "Confirma el cierre?", _
                      vbYesNo + vbQuestion, "Confirmar cierre")
        If resp = vbNo Then Exit Sub
    End If

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    ' ====================================================================
    ' MOVER filas a REGISTRO_CERRADOS
    ' ====================================================================
    Dim wsCerrados As Worksheet
    Set wsCerrados = ThisWorkbook.Sheets(HOJA_CERRADOS)

    Dim ultimaFilaCerrados As Long
    ultimaFilaCerrados = wsCerrados.Cells(wsCerrados.Rows.Count, 1).End(xlUp).Row

    ' Si la fila 1 es header y fila 2 esta vacia, empezar en 2
    If ultimaFilaCerrados = 1 And Len(CStr(wsCerrados.Cells(1, 1).Value)) > 0 Then
        ultimaFilaCerrados = 1  ' Despues del header
    End If

    Dim totalMovidos As Long
    totalMovidos = 0

    ' Recorrer de abajo hacia arriba para poder eliminar filas
    Dim i As Long
    For i = tblMaestra.ListRows.Count To 1 Step -1
        Dim vjFinal As String
        vjFinal = CStr(tblMaestra.ListColumns("Viaje_Final").DataBodyRange.Cells(i, 1).Value)

        If vjFinal = viajeArribo Then
            ' Marcar como cerrado
            tblMaestra.ListColumns("Viaje_Cerrado").DataBodyRange.Cells(i, 1).Value = "SI"

            ' Copiar fila a REGISTRO_CERRADOS
            ultimaFilaCerrados = ultimaFilaCerrados + 1
            Dim colCount As Long
            colCount = tblMaestra.ListColumns.Count

            ' Copiar solo las columnas originales (A:N = 14 cols, que es lo que tiene REGISTRO_CERRADOS)
            Dim colMax As Long
            colMax = 14  ' Columnas originales de REGISTRO_CERRADOS
            If colCount < colMax Then colMax = colCount

            Dim j As Long
            For j = 1 To colMax
                wsCerrados.Cells(ultimaFilaCerrados, j).Value = _
                    tblMaestra.DataBodyRange.Cells(i, j).Value
            Next j

            ' Eliminar de BASE_MAESTRA
            tblMaestra.ListRows(i).Delete

            totalMovidos = totalMovidos + 1
        End If
    Next i

    EscribirLog "CERRAR_VIAJE", viajeArribo, totalMovidos & " shipments cerrados", "OK"

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    ' Actualizar semaforos
    ActualizarSemaforos

    MsgBox "Viaje " & viajeArribo & " cerrado exitosamente." & vbCrLf & _
           totalMovidos & " registros movidos a REGISTRO_CERRADOS.", _
           vbInformation, "Cierre completado"

    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "Error cerrando viaje: " & Err.Description, vbCritical
    EscribirLog "CERRAR_VIAJE", viajeArribo, "ERROR: " & Err.Description, "ERROR"
End Sub


Private Function ValidarViajePrevioAlCierre(tbl As ListObject, viaje As String) As String
    ' Retorna string con problemas encontrados (vacio si todo OK)
    Dim problemas As String
    Dim i As Long

    Dim cntError As Long
    Dim cntPartial As Long
    Dim cntUnmatched As Long
    Dim cntFaltaFact As Long
    Dim cntPendBuque As Long

    cntError = 0
    cntPartial = 0
    cntUnmatched = 0
    cntFaltaFact = 0
    cntPendBuque = 0

    For i = 1 To tbl.ListRows.Count
        If CStr(tbl.ListColumns("Viaje_Final").DataBodyRange.Cells(i, 1).Value) = viaje Then
            Dim matchStatus As String
            Dim estadoOp As String
            Dim tipoViaje As String
            Dim buqueFinal As String

            matchStatus = CStr(tbl.ListColumns("Cobrado_Match_Status").DataBodyRange.Cells(i, 1).Value)
            estadoOp = CStr(tbl.ListColumns("Estado_Operativo").DataBodyRange.Cells(i, 1).Value)
            tipoViaje = CStr(tbl.ListColumns("Tipo_Viaje").DataBodyRange.Cells(i, 1).Value)
            buqueFinal = CStr(tbl.ListColumns("Buque_Final").DataBodyRange.Cells(i, 1).Value)

            Select Case matchStatus
                Case MATCH_ERROR: cntError = cntError + 1
                Case MATCH_PARTIAL: cntPartial = cntPartial + 1
                Case MATCH_UNMATCHED: cntUnmatched = cntUnmatched + 1
            End Select

            If estadoOp = ESTADO_FALTA_FACTURA Then cntFaltaFact = cntFaltaFact + 1
            If tipoViaje = "Trasbordo" And Len(Trim(buqueFinal)) = 0 Then cntPendBuque = cntPendBuque + 1
        End If
    Next i

    If cntError > 0 Then problemas = problemas & "- " & cntError & " factura(s) con ERROR pendiente" & vbCrLf
    If cntPartial > 0 Then problemas = problemas & "- " & cntPartial & " factura(s) con diferencia de importes" & vbCrLf
    If cntUnmatched > 0 Then problemas = problemas & "- " & cntUnmatched & " factura(s) sin conciliar" & vbCrLf
    If cntFaltaFact > 0 Then problemas = problemas & "- " & cntFaltaFact & " cobro(s) sin factura de Napoles" & vbCrLf
    If cntPendBuque > 0 Then problemas = problemas & "- " & cntPendBuque & " trasbordo(s) sin buque asignado" & vbCrLf

    ValidarViajePrevioAlCierre = problemas
End Function


Private Function PedirViajeCerrar(tbl As ListObject) As String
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
        MsgBox "No hay viajes activos para cerrar.", vbInformation
        PedirViajeCerrar = ""
        Exit Function
    End If

    Dim lista As String
    Dim vKey As Variant
    For Each vKey In dictViajes.Keys
        lista = lista & CStr(vKey) & vbCrLf
    Next vKey

    PedirViajeCerrar = UCase(Trim(InputBox( _
        "Viajes activos:" & vbCrLf & lista & vbCrLf & _
        "Ingrese el viaje a cerrar:", "Cerrar Viaje", "")))
End Function
