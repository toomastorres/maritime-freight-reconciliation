Attribute VB_Name = "modUtilidades"
Option Explicit

' ============================================================================
' modUtilidades - Funciones compartidas del sistema
' Sistema Conciliador Maritimo v2.0
' ============================================================================

' --- Busqueda en ListObject ---

Public Function ExisteEnTabla(tbl As ListObject, colName As String, valor As Variant) As Boolean
    Dim col As ListColumn
    Dim celda As Range

    On Error GoTo NoExiste
    Set col = tbl.ListColumns(colName)
    Set celda = col.DataBodyRange.Find(What:=CStr(valor), LookIn:=xlValues, LookAt:=xlWhole)
    ExisteEnTabla = Not celda Is Nothing
    Exit Function

NoExiste:
    ExisteEnTabla = False
End Function

Public Function BuscarEnTabla(tbl As ListObject, colBuscar As String, valor As Variant, colRetorno As String) As Variant
    Dim colB As ListColumn
    Dim colR As ListColumn
    Dim celda As Range
    Dim filaIdx As Long

    On Error GoTo NoEncontrado
    Set colB = tbl.ListColumns(colBuscar)
    Set colR = tbl.ListColumns(colRetorno)

    Set celda = colB.DataBodyRange.Find(What:=CStr(valor), LookIn:=xlValues, LookAt:=xlWhole)
    If celda Is Nothing Then GoTo NoEncontrado

    filaIdx = celda.Row - tbl.DataBodyRange.Row + 1
    BuscarEnTabla = colR.DataBodyRange.Cells(filaIdx, 1).Value
    Exit Function

NoEncontrado:
    BuscarEnTabla = ""
End Function

Public Function ContarEnTabla(tbl As ListObject, colName As String, valor As Variant) As Long
    Dim col As ListColumn

    On Error GoTo Cero
    Set col = tbl.ListColumns(colName)

    If col.DataBodyRange Is Nothing Then
        ContarEnTabla = 0
        Exit Function
    End If

    ContarEnTabla = Application.WorksheetFunction.CountIf(col.DataBodyRange, CStr(valor))
    Exit Function

Cero:
    ContarEnTabla = 0
End Function

Public Function ContarEnTabla2Crit(tbl As ListObject, _
    col1Name As String, val1 As Variant, _
    col2Name As String, val2 As Variant) As Long

    Dim rng1 As Range, rng2 As Range

    On Error GoTo Cero
    Set rng1 = tbl.ListColumns(col1Name).DataBodyRange
    Set rng2 = tbl.ListColumns(col2Name).DataBodyRange

    If rng1 Is Nothing Then GoTo Cero

    ContarEnTabla2Crit = Application.WorksheetFunction.CountIfs( _
        rng1, CStr(val1), rng2, CStr(val2))
    Exit Function

Cero:
    ContarEnTabla2Crit = 0
End Function

' --- Normalizacion de datos ---

Public Function NormalizarShipmentID(ByVal raw As String) As String
    ' Normaliza formatos como "S328668746" a "S3-28668746"
    raw = Trim(raw)
    If Len(raw) = 0 Then
        NormalizarShipmentID = ""
        Exit Function
    End If

    ' Si ya tiene guion, devolver tal cual
    If InStr(raw, "-") > 0 Then
        NormalizarShipmentID = raw
        Exit Function
    End If

    ' Si empieza con "S3" sin guion, insertar guion despues de "S3"
    If Left(UCase(raw), 2) = "S3" And Len(raw) > 2 Then
        NormalizarShipmentID = "S3-" & Mid(raw, 3)
    Else
        NormalizarShipmentID = raw
    End If
End Function

Public Function ParseEURText(ByVal texto As String) As Double
    ' Parsea textos como "EUR 6546,82" o "EU 8.754,17" a Double
    Dim limpio As String

    If Len(Trim(texto)) = 0 Then
        ParseEURText = 0
        Exit Function
    End If

    limpio = Trim(texto)

    ' Remover prefijos de moneda
    limpio = Replace(limpio, "EUR ", "")
    limpio = Replace(limpio, "EU ", "")
    limpio = Replace(limpio, "EUR", "")
    limpio = Replace(limpio, "EU", "")
    limpio = Trim(limpio)

    ' Manejar formato europeo: 8.754,17 -> 8754.17
    ' Primero remover puntos de miles
    limpio = Replace(limpio, ".", "")
    ' Luego reemplazar coma decimal por punto
    limpio = Replace(limpio, ",", ".")

    On Error GoTo ErrorParseo
    ParseEURText = CDbl(limpio)
    Exit Function

ErrorParseo:
    ParseEURText = 0
End Function

' --- Mapeo de puertos ---

Public Function MapearPuertoALocode(ByVal nombreCompleto As String) As String
    ' Busca en TablaPuertos el UN/LOCODE correspondiente al nombre completo
    Dim ws As Worksheet
    Dim tbl As ListObject

    On Error GoTo NoEncontrado
    Set ws = ThisWorkbook.Sheets(HOJA_PARAMETROS)
    Set tbl = ws.ListObjects(TABLA_PUERTOS)

    Dim resultado As Variant
    resultado = BuscarEnTabla(tbl, "NombreCompleto", UCase(Trim(nombreCompleto)), "UNLOCODE")

    If Len(CStr(resultado)) > 0 Then
        MapearPuertoALocode = CStr(resultado)
    Else
        MapearPuertoALocode = UCase(Trim(nombreCompleto))
    End If
    Exit Function

NoEncontrado:
    MapearPuertoALocode = UCase(Trim(nombreCompleto))
End Function

Public Function MapearLocodeANombre(ByVal locode As String) As String
    Dim ws As Worksheet
    Dim tbl As ListObject

    On Error GoTo NoEncontrado
    Set ws = ThisWorkbook.Sheets(HOJA_PARAMETROS)
    Set tbl = ws.ListObjects(TABLA_PUERTOS)

    Dim resultado As Variant
    resultado = BuscarEnTabla(tbl, "UNLOCODE", UCase(Trim(locode)), "NombreCompleto")

    If Len(CStr(resultado)) > 0 Then
        MapearLocodeANombre = CStr(resultado)
    Else
        MapearLocodeANombre = UCase(Trim(locode))
    End If
    Exit Function

NoEncontrado:
    MapearLocodeANombre = UCase(Trim(locode))
End Function

' --- Deteccion de demurrage ---

Public Function EsDemurrage(ByVal descripcion As String) As Boolean
    ' Detecta si un cargo es demurrage de contenedor
    ' Patron: 4 letras seguidas de 7 digitos (ej: ACLU1204380)
    Dim i As Long
    Dim ch As String
    Dim letraCount As Long
    Dim digitCount As Long

    EsDemurrage = False
    If Len(descripcion) < 11 Then Exit Function

    For i = 1 To Len(descripcion) - 10
        letraCount = 0
        digitCount = 0

        ' Verificar 4 letras consecutivas
        Dim j As Long
        For j = 0 To 3
            ch = Mid(descripcion, i + j, 1)
            If ch >= "A" And ch <= "Z" Then
                letraCount = letraCount + 1
            Else
                Exit For
            End If
        Next j

        If letraCount = 4 Then
            ' Verificar 7 digitos consecutivos
            For j = 4 To 10
                ch = Mid(descripcion, i + j, 1)
                If ch >= "0" And ch <= "9" Then
                    digitCount = digitCount + 1
                Else
                    Exit For
                End If
            Next j

            If digitCount = 7 Then
                EsDemurrage = True
                Exit Function
            End If
        End If
    Next i
End Function

' --- Parseo de filename de Napoles ---

Public Function ParseNaplesFilename(ByVal filename As String) As Variant
    ' Parsea "ATL0126_006000070000000001.xlsx" en:
    ' Array(0) = Codigo buque+viaje (ATL0126)
    ' Array(1) = Codigo buque (GTX)
    ' Array(2) = Numero viaje (0126)
    ' Array(3) = Numero factura completo (006000070000000001)
    ' Retorna Empty si formato invalido

    Dim baseName As String
    Dim parts() As String
    Dim resultado(0 To 3) As String

    ' Remover extension
    baseName = Replace(filename, ".xlsx", "", , , vbTextCompare)
    baseName = Replace(baseName, ".xls", "", , , vbTextCompare)

    ' Separar por underscore
    If InStr(baseName, "_") = 0 Then
        ParseNaplesFilename = Empty
        Exit Function
    End If

    parts = Split(baseName, "_", 2)

    If UBound(parts) < 1 Then
        ParseNaplesFilename = Empty
        Exit Function
    End If

    Dim viajeCode As String
    viajeCode = Trim(parts(0))

    If Len(viajeCode) < 4 Then
        ParseNaplesFilename = Empty
        Exit Function
    End If

    resultado(0) = viajeCode                          ' ATL0126
    resultado(1) = Left(viajeCode, 3)                 ' GTX
    resultado(2) = Mid(viajeCode, 4)                  ' 0126
    resultado(3) = Trim(parts(1))                     ' 006000070000000001

    ParseNaplesFilename = resultado
End Function

' --- Deteccion de trasbordo ---

Public Function EsTrasbordo(ByVal pol As String, ByVal pod As String) As Boolean
    ' Un shipment es trasbordo (importacion) cuando:
    ' - POD es un puerto argentino (la carga LLEGA a Argentina)
    ' - POL NO es un puerto argentino (la carga NO SALE de Argentina)
    EsTrasbordo = (EsPuertoArgentino(pod) And Not EsPuertoArgentino(pol))
End Function

' --- Log de operaciones ---

Public Sub EscribirLog(ByVal operacion As String, ByVal viaje As String, _
    ByVal detalle As String, ByVal resultado As String)

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim newRow As ListRow

    On Error GoTo ErrorLog
    Set ws = ThisWorkbook.Sheets(HOJA_LOG)
    Set tbl = ws.ListObjects(TABLA_LOG)

    Set newRow = tbl.ListRows.Add
    With newRow.Range
        .Cells(1, 1).Value = Now
        .Cells(1, 2).Value = Environ("USERNAME")
        .Cells(1, 3).Value = operacion
        .Cells(1, 4).Value = viaje
        .Cells(1, 5).Value = detalle
        .Cells(1, 6).Value = resultado
    End With
    Exit Sub

ErrorLog:
    ' Silenciar errores de log para no interrumpir flujo principal
    Debug.Print "Error escribiendo log: " & Err.Description
End Sub

' --- Refresco de dashboard ---

Public Sub RefrescarPivots()
    Dim ws As Worksheet
    Dim pt As PivotTable

    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(HOJA_DASHBOARD)
    For Each pt In ws.PivotTables
        pt.RefreshTable
    Next pt
    On Error GoTo 0
End Sub

' --- Obtener tabla por nombre ---

Public Function GetTabla(ByVal nombreTabla As String) As ListObject
    Dim ws As Worksheet
    Dim tbl As ListObject

    For Each ws In ThisWorkbook.Worksheets
        For Each tbl In ws.ListObjects
            If tbl.Name = nombreTabla Then
                Set GetTabla = tbl
                Exit Function
            End If
        Next tbl
    Next ws

    Set GetTabla = Nothing
End Function

' --- Ultima fila con datos ---

Public Function UltimaFilaTabla(tbl As ListObject) As Long
    If tbl.DataBodyRange Is Nothing Then
        UltimaFilaTabla = 0
    Else
        UltimaFilaTabla = tbl.DataBodyRange.Rows.Count
    End If
End Function

' --- Sumar columna con filtro ---

Public Function SumarConFiltro(tbl As ListObject, colSuma As String, _
    colFiltro As String, valFiltro As Variant) As Double

    Dim rngSuma As Range, rngFiltro As Range

    On Error GoTo Cero
    Set rngSuma = tbl.ListColumns(colSuma).DataBodyRange
    Set rngFiltro = tbl.ListColumns(colFiltro).DataBodyRange

    If rngSuma Is Nothing Then GoTo Cero

    SumarConFiltro = Application.WorksheetFunction.SumIf(rngFiltro, CStr(valFiltro), rngSuma)
    Exit Function

Cero:
    SumarConFiltro = 0
End Function

' --- Validar que exista una hoja ---

Public Function ExisteHoja(ByVal nombreHoja As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Sheets(nombreHoja)
    ExisteHoja = Not ws Is Nothing
    On Error GoTo 0
End Function

' --- Crear carpeta si no existe ---

Public Sub CrearCarpetaSiNoExiste(ByVal ruta As String)
    If Dir(ruta, vbDirectory) = "" Then
        MkDir ruta
    End If
End Sub
