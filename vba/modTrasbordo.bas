Attribute VB_Name = "modTrasbordo"
Option Explicit

' ============================================================================
' modTrasbordo - Gestion de trasbordos y asignacion de buque de arribo
' Sistema Conciliador Maritimo v2.0
'
' Nota: Como no podemos crear UserForms como archivos .bas, este modulo usa
' InputBox para la asignacion. Si se desea un formulario mas sofisticado,
' crear un UserForm (frmTrasbordo) en el editor VBA directamente.
' ============================================================================

Public Sub AsignarTrasbordosPendientes()
    ' Recorre todos los trasbordos sin buque asignado y pide al usuario
    Dim tbl As ListObject
    Dim i As Long
    Dim totalPendientes As Long
    Dim totalAsignados As Long

    Set tbl = GetTabla(TABLA_MAESTRA)
    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub

    totalPendientes = 0
    totalAsignados = 0

    For i = 1 To tbl.ListRows.Count
        Dim tipoViaje As String
        Dim buqueFinal As String

        tipoViaje = CStr(tbl.ListColumns("Tipo_Viaje").DataBodyRange.Cells(i, 1).Value)
        buqueFinal = CStr(tbl.ListColumns("Buque_Final").DataBodyRange.Cells(i, 1).Value)

        If tipoViaje = "Trasbordo" And Len(Trim(buqueFinal)) = 0 Then
            totalPendientes = totalPendientes + 1

            ' Obtener info del shipment
            Dim shipment As String
            Dim pol As String
            Dim pod As String
            Dim viajeMatriz As String

            shipment = CStr(tbl.ListColumns("Shipment_ID").DataBodyRange.Cells(i, 1).Value)
            pol = CStr(tbl.ListColumns("POL").DataBodyRange.Cells(i, 1).Value)
            pod = CStr(tbl.ListColumns("POD").DataBodyRange.Cells(i, 1).Value)
            viajeMatriz = CStr(tbl.ListColumns("Viaje_Matriz").DataBodyRange.Cells(i, 1).Value)

            ' Mostrar dialogo de asignacion
            Dim asignado As Boolean
            asignado = DialogoAsignarBuque(tbl, i, shipment, pol, pod, viajeMatriz)

            If asignado Then
                totalAsignados = totalAsignados + 1
            Else
                ' Si el usuario cancela, preguntar si quiere seguir
                If totalPendientes - totalAsignados > 1 Then
                    Dim resp As VbMsgBoxResult
                    resp = MsgBox("Quedan " & (ContarTrasbordosPendientes() - totalAsignados) & _
                                  " trasbordos sin asignar." & vbCrLf & _
                                  "Desea continuar asignando?", _
                                  vbYesNo + vbQuestion, "Continuar?")
                    If resp = vbNo Then Exit For
                End If
            End If
        End If
    Next i

    If totalAsignados > 0 Then
        EscribirLog "ASIGNAR_TRASBORDOS", "", _
            totalAsignados & " de " & totalPendientes & " asignados", "OK"
    End If

    MsgBox "Asignacion completada:" & vbCrLf & _
           "  Trasbordos pendientes: " & totalPendientes & vbCrLf & _
           "  Asignados ahora: " & totalAsignados & vbCrLf & _
           "  Restantes: " & ContarTrasbordosPendientes(), _
           vbInformation, "Resultado"
End Sub


Private Function DialogoAsignarBuque(tbl As ListObject, filaIdx As Long, _
    shipment As String, pol As String, pod As String, viajeMatriz As String) As Boolean
    ' Muestra dialogo para asignar buque de arribo
    ' Retorna True si se asigno exitosamente

    Dim msg As String
    Dim buqueInput As String
    Dim viajeInput As String

    ' Construir lista de buques de la flota
    Dim flotaList As String
    flotaList = ObtenerListaFlota()

    msg = "TRASBORDO DETECTADO" & vbCrLf & vbCrLf & _
          "Shipment: " & shipment & vbCrLf & _
          "POL: " & pol & "  ->  POD: " & pod & vbCrLf & _
          "Viaje Napoles: " & viajeMatriz & vbCrLf & vbCrLf & _
          "Flota disponible: " & flotaList & vbCrLf & vbCrLf & _
          "Ingrese el codigo del BUQUE DE ARRIBO (ej: GBA, GTX, GNI):" & vbCrLf & _
          "(Cancelar para asignar despues)"

    buqueInput = InputBox(msg, "Asignar Buque de Arribo", "")

    If Len(Trim(buqueInput)) = 0 Then
        DialogoAsignarBuque = False
        Exit Function
    End If

    buqueInput = UCase(Trim(buqueInput))

    ' Pedir numero de viaje
    viajeInput = InputBox("Ingrese el VIAJE DE ARRIBO completo (ej: GBA0226, ATL0126):" & vbCrLf & _
                          "O solo el numero (ej: 0226) y se concatenara con " & buqueInput, _
                          "Viaje de Arribo", buqueInput & "0126")

    If Len(Trim(viajeInput)) = 0 Then
        DialogoAsignarBuque = False
        Exit Function
    End If

    viajeInput = UCase(Trim(viajeInput))

    ' Si solo ingreso numeros, concatenar con buque
    If IsNumeric(viajeInput) Then
        viajeInput = buqueInput & viajeInput
    End If

    ' Asignar a la tabla
    tbl.ListColumns("Buque_Final").DataBodyRange.Cells(filaIdx, 1).Value = buqueInput
    tbl.ListColumns("Viaje_Final").DataBodyRange.Cells(filaIdx, 1).Value = viajeInput

    DialogoAsignarBuque = True
End Function


Public Function ContarTrasbordosPendientes() As Long
    ' Cuenta trasbordos sin buque asignado
    Dim tbl As ListObject
    Set tbl = GetTabla(TABLA_MAESTRA)

    If tbl Is Nothing Then
        ContarTrasbordosPendientes = 0
        Exit Function
    End If

    ContarTrasbordosPendientes = ContarEnTabla2Crit(tbl, _
        "Tipo_Viaje", "Trasbordo", "Buque_Final", "")
End Function


Public Sub ReasignarBuque()
    ' Permite reasignar el buque de arribo para un shipment especifico
    Dim shipmentID As String
    Dim tbl As ListObject
    Dim colShip As Range
    Dim celda As Range

    shipmentID = InputBox("Ingrese el Shipment ID a reasignar:", "Reasignar Buque")
    If Len(Trim(shipmentID)) = 0 Then Exit Sub

    shipmentID = NormalizarShipmentID(Trim(shipmentID))

    Set tbl = GetTabla(TABLA_MAESTRA)
    If tbl Is Nothing Then Exit Sub

    Set colShip = tbl.ListColumns("Shipment_ID").DataBodyRange
    Set celda = colShip.Find(What:=shipmentID, LookIn:=xlValues, LookAt:=xlWhole)

    If celda Is Nothing Then
        MsgBox "Shipment no encontrado: " & shipmentID, vbExclamation
        Exit Sub
    End If

    Dim filaIdx As Long
    filaIdx = celda.Row - tbl.DataBodyRange.Row + 1

    Dim pol As String
    Dim pod As String
    Dim viajeMatriz As String
    Dim buqueActual As String
    Dim viajeActual As String

    pol = CStr(tbl.ListColumns("POL").DataBodyRange.Cells(filaIdx, 1).Value)
    pod = CStr(tbl.ListColumns("POD").DataBodyRange.Cells(filaIdx, 1).Value)
    viajeMatriz = CStr(tbl.ListColumns("Viaje_Matriz").DataBodyRange.Cells(filaIdx, 1).Value)
    buqueActual = CStr(tbl.ListColumns("Buque_Final").DataBodyRange.Cells(filaIdx, 1).Value)
    viajeActual = CStr(tbl.ListColumns("Viaje_Final").DataBodyRange.Cells(filaIdx, 1).Value)

    Dim msg As String
    msg = "Shipment: " & shipmentID & vbCrLf & _
          "Ruta: " & pol & " -> " & pod & vbCrLf & _
          "Viaje Napoles: " & viajeMatriz & vbCrLf & _
          "Buque actual: " & IIf(Len(buqueActual) > 0, buqueActual & " (" & viajeActual & ")", "(sin asignar)") & vbCrLf & vbCrLf & _
          "Nuevo buque de arribo (ej: GBA):"

    Dim nuevoBuque As String
    nuevoBuque = InputBox(msg, "Reasignar Buque", buqueActual)
    If Len(Trim(nuevoBuque)) = 0 Then Exit Sub

    nuevoBuque = UCase(Trim(nuevoBuque))

    Dim nuevoViaje As String
    nuevoViaje = InputBox("Nuevo viaje de arribo:", "Reasignar Viaje", _
                          IIf(Len(viajeActual) > 0, viajeActual, nuevoBuque & "0126"))
    If Len(Trim(nuevoViaje)) = 0 Then Exit Sub

    nuevoViaje = UCase(Trim(nuevoViaje))
    If IsNumeric(nuevoViaje) Then nuevoViaje = nuevoBuque & nuevoViaje

    ' Guardar valores anteriores en observaciones para trazabilidad
    Dim obsActual As String
    obsActual = CStr(tbl.ListColumns("Observaciones").DataBodyRange.Cells(filaIdx, 1).Value)
    If Len(buqueActual) > 0 Then
        obsActual = obsActual & IIf(Len(obsActual) > 0, " | ", "") & _
                    "Reasignado " & Format(Now, "dd/mm/yyyy") & ": " & _
                    buqueActual & "(" & viajeActual & ") -> " & nuevoBuque & "(" & nuevoViaje & ")"
    End If

    tbl.ListColumns("Buque_Final").DataBodyRange.Cells(filaIdx, 1).Value = nuevoBuque
    tbl.ListColumns("Viaje_Final").DataBodyRange.Cells(filaIdx, 1).Value = nuevoViaje
    tbl.ListColumns("Observaciones").DataBodyRange.Cells(filaIdx, 1).Value = obsActual

    EscribirLog "REASIGNAR_BUQUE", nuevoViaje, _
        "Shipment " & shipmentID & " reasignado a " & nuevoBuque, "OK"

    MsgBox "Buque reasignado exitosamente." & vbCrLf & _
           shipmentID & " -> " & nuevoBuque & " (" & nuevoViaje & ")", _
           vbInformation, "Reasignacion"
End Sub


Private Function ObtenerListaFlota() As String
    ' Obtiene la lista de buques de la flota como texto
    Dim ws As Worksheet
    Dim i As Long
    Dim resultado As String

    On Error GoTo UsarDefault
    Set ws = ThisWorkbook.Sheets(HOJA_PARAMETROS)

    Dim tbl As ListObject
    Set tbl = ws.ListObjects("Tabla1")

    If tbl.DataBodyRange Is Nothing Then GoTo UsarDefault

    For i = 1 To tbl.ListRows.Count
        If Len(resultado) > 0 Then resultado = resultado & ", "
        resultado = resultado & CStr(tbl.ListColumns("Flota Local").DataBodyRange.Cells(i, 1).Value)
    Next i

    ObtenerListaFlota = resultado
    Exit Function

UsarDefault:
    ObtenerListaFlota = "GBA, GNI, GHA, GRS, GFR, GTX"
End Function
