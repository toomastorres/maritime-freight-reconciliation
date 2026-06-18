Attribute VB_Name = "modImportFletes"
Option Explicit

' ============================================================================
' modImportFletes - Importacion de Fletes Impo/Expo (XLSX)
' Sistema Conciliador Maritimo v2.0
'
' Estructura Fletes Impo (hoja ZARATE):
'   Fila 2: PUERTO: {nombre}, info containers
'   Fila 3: Headers nivel 1: B/L, CARGA, PESO, DTN, TOLL, THC, _, SWP, DOLARES, _, EURO, _, _, _
'   Fila 4: Headers nivel 2: _, _, _, _, _, 20', 40', _, PREPAID, COLLECT, PREPAID, COLLECT, BAF, COMM
'   Fila 5+: Datos
'   Columnas Impo: A=BL, C=Carga, D=Peso, E=DTN, F=Toll, G=THC20, H=THC40, I=SWP,
'                  J=USD_Prepaid, K=USD_Collect, L=EUR_Prepaid, M=EUR_Collect, N=BAF, O=COMM
'   Cobrar IMPO: Toll(F) + THC20(G) + THC40(H) + SWP(I) + USD_Collect(K) + EUR_Collect(M) + BAF(N)
'
' Estructura Fletes Expo (hoja ZARATE):
'   Fila 2: PUERTO: ZARATE
'   Fila 3-5: Headers multi-nivel
'   Fila 6+: Datos
'   Columnas Expo: A=Destino, B=BL, C=Carga, D=THC20, E=THC40, F=SWP, G=ENS, H=USD_Prepaid,
'                  I=USD/EUR_Collect, S=TOLL_RORO
'   Cobrar EXPO: THC20(D) + THC40(E) + SWP(F) + USD_Prepaid(H)
' ============================================================================

Public Sub IMPORTAR_FLETES()
    Dim rutaArchivo As String
    Dim tipoFletes As String

    ' Dialogo de archivo
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Seleccionar archivo de Fletes (Impo o Expo)"
        .Filters.Clear
        .Filters.Add "Archivos Excel", "*.xlsx;*.xls"
        .AllowMultiSelect = False
        If .Show = 0 Then Exit Sub
        rutaArchivo = .SelectedItems(1)
    End With

    ' Detectar tipo por nombre de archivo
    Dim nombreArchivo As String
    nombreArchivo = UCase(Dir(rutaArchivo))

    If InStr(nombreArchivo, "IMPO") > 0 Then
        tipoFletes = "IMPO"
    ElseIf InStr(nombreArchivo, "EXPO") > 0 Then
        tipoFletes = "EXPO"
    Else
        ' Preguntar al usuario
        Dim resp As VbMsgBoxResult
        resp = MsgBox("No se pudo detectar el tipo de fletes." & vbCrLf & _
                      "Es un archivo de IMPORTACION?", _
                      vbYesNoCancel + vbQuestion, "Tipo de Fletes")
        Select Case resp
            Case vbYes: tipoFletes = "IMPO"
            Case vbNo: tipoFletes = "EXPO"
            Case Else: Exit Sub
        End Select
    End If

    ' Pedir codigo de viaje
    Dim codigoViaje As String
    codigoViaje = InputBox("Ingrese el codigo de viaje (ej: GBA0126):", _
                           "Codigo de Viaje", "")
    If Len(Trim(codigoViaje)) = 0 Then Exit Sub
    codigoViaje = UCase(Trim(codigoViaje))

    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual

    On Error GoTo ErrorHandler

    Dim totalImportados As Long

    If tipoFletes = "IMPO" Then
        totalImportados = ProcesarFletesImpo(rutaArchivo, codigoViaje)
    Else
        totalImportados = ProcesarFletesExpo(rutaArchivo, codigoViaje)
    End If

    EscribirLog "IMPORT_FLETES", codigoViaje, _
        tipoFletes & ": " & totalImportados & " BLs importados", "OK"

    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic

    MsgBox "Importacion de Fletes " & tipoFletes & " completada:" & vbCrLf & _
           "  Viaje: " & codigoViaje & vbCrLf & _
           "  BLs importados: " & totalImportados, _
           vbInformation, "Resultado"
    Exit Sub

ErrorHandler:
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    MsgBox "Error importando fletes: " & Err.Description, vbCritical
    EscribirLog "IMPORT_FLETES", codigoViaje, "ERROR: " & Err.Description, "ERROR"
End Sub


Private Function ProcesarFletesImpo(ByVal rutaArchivo As String, ByVal viaje As String) As Long
    Dim wbSource As Workbook
    Dim wsSource As Worksheet
    Dim tblFletes As ListObject
    Dim fila As Long
    Dim importados As Long
    Dim puertoOrigen As String

    Application.DisplayAlerts = False
    Set wbSource = Workbooks.Open(rutaArchivo, ReadOnly:=True, UpdateLinks:=0)
    Application.DisplayAlerts = True

    ' Buscar hoja ZARATE (o la primera)
    Set wsSource = wbSource.Sheets(1)

    ' Obtener puerto de origen de fila 2
    puertoOrigen = Trim(CStr(wsSource.Cells(2, 3).Value))  ' C2 = nombre puerto
    If Len(puertoOrigen) = 0 Then puertoOrigen = "ANTWERP"

    Set tblFletes = GetTabla("TablaFletes")
    If tblFletes Is Nothing Then
        wbSource.Close SaveChanges:=False
        MsgBox "No se encontro TablaFletes", vbCritical
        ProcesarFletesImpo = 0
        Exit Function
    End If

    LimpiarFilaPlaceholderFletes tblFletes

    importados = 0
    Dim ultimaFila As Long
    ultimaFila = wsSource.Cells(wsSource.Rows.Count, 1).End(xlUp).Row

    ' Datos empiezan en fila 5
    For fila = 5 To ultimaFila
        Dim bl As String
        bl = Trim(CStr(wsSource.Cells(fila, 1).Value))  ' A = B/L

        ' Saltar filas vacias o filas de totales
        If Len(bl) = 0 Then GoTo NextImpo
        If Not (Left(UCase(bl), 1) = "S") Then GoTo NextImpo

        ' Normalizar BL
        bl = NormalizarShipmentID(bl)

        ' Leer cargos
        Dim carga As String
        Dim peso As Variant
        Dim toll As Double
        Dim thc20 As Double
        Dim thc40 As Double
        Dim swp As Double
        Dim usdCollect As Double
        Dim eurCollect As Double
        Dim baf As Double

        carga = Trim(CStr(wsSource.Cells(fila, 3).Value))   ' C = Carga
        peso = wsSource.Cells(fila, 4).Value                  ' D = Peso

        toll = SafeDouble(wsSource.Cells(fila, 6).Value)      ' F = Toll
        thc20 = SafeDouble(wsSource.Cells(fila, 7).Value)     ' G = THC 20'
        thc40 = SafeDouble(wsSource.Cells(fila, 8).Value)     ' H = THC 40'
        swp = SafeDouble(wsSource.Cells(fila, 9).Value)       ' I = SWP
        ' J = USD Prepaid (NO cobrar)
        usdCollect = SafeDouble(wsSource.Cells(fila, 11).Value) ' K = USD Collect
        ' L = EUR Prepaid (NO cobrar)
        eurCollect = ParseEURField(wsSource.Cells(fila, 13).Value) ' M = EUR Collect
        baf = SafeDouble(wsSource.Cells(fila, 14).Value)      ' N = BAF

        ' Calcular total por cobrar IMPO
        Dim totalPorCobrar As Double
        totalPorCobrar = toll + thc20 + thc40 + swp + usdCollect + baf
        ' EUR Collect se suma como USD (se convierte al hacer analisis con ROE)
        ' Por ahora guardamos EUR aparte

        ' CORRECCIÓN ERROR 3: Omitir filas con todos los cargos en cero
        ' Si total_cargos = 0 y no hay cobro, no tiene sentido incluir
        Dim totalConEUR As Double
        totalConEUR = totalPorCobrar + eurCollect
        If totalConEUR = 0 Then GoTo NextImpo

        ' Insertar en TablaFletes
        Dim newRow As ListRow
        Set newRow = tblFletes.ListRows.Add

        With newRow.Range
            .Cells(1, 1).Value = bl                      ' Shipment_ID
            .Cells(1, 2).Value = "INWARD"                ' Bound
            .Cells(1, 3).Value = viaje                   ' Viaje
            .Cells(1, 4).Value = carga                   ' Carga_Desc
            .Cells(1, 5).Value = SafeDouble(peso)        ' Peso
            .Cells(1, 6).Value = puertoOrigen            ' Puerto_Origen
            .Cells(1, 7).Value = "ZARATE"                ' Puerto_Destino
            .Cells(1, 8).Value = toll                    ' Toll_USD
            .Cells(1, 9).Value = thc20                   ' THC_20_USD
            .Cells(1, 10).Value = thc40                  ' THC_40_USD
            .Cells(1, 11).Value = swp                    ' SWP_USD
            .Cells(1, 12).Value = usdCollect             ' USD_Collect
            .Cells(1, 13).Value = eurCollect             ' EUR_Collect
            .Cells(1, 14).Value = baf                    ' BAF_USD
            .Cells(1, 15).Value = 0                      ' USD_Prepaid (N/A para Impo)
            .Cells(1, 16).Value = totalPorCobrar         ' Total_Por_Cobrar_USD
            .Cells(1, 17).Value = "PENDIENTE"            ' Estado_Cobro
            .Cells(1, 18).Value = 0                      ' Monto_Real_Cobrado
            .Cells(1, 19).Value = 0                      ' Diferencia_Cobro
            .Cells(1, 20).Value = Now                    ' Fecha_Import
        End With

        importados = importados + 1

NextImpo:
    Next fila

    wbSource.Close SaveChanges:=False
    ProcesarFletesImpo = importados
End Function


Private Function ProcesarFletesExpo(ByVal rutaArchivo As String, ByVal viaje As String) As Long
    Dim wbSource As Workbook
    Dim wsSource As Worksheet
    Dim tblFletes As ListObject
    Dim fila As Long
    Dim importados As Long
    Dim destinoActual As String

    Application.DisplayAlerts = False
    Set wbSource = Workbooks.Open(rutaArchivo, ReadOnly:=True, UpdateLinks:=0)
    Application.DisplayAlerts = True

    Set wsSource = wbSource.Sheets(1)

    Set tblFletes = GetTabla("TablaFletes")
    If tblFletes Is Nothing Then
        wbSource.Close SaveChanges:=False
        MsgBox "No se encontro TablaFletes", vbCritical
        ProcesarFletesExpo = 0
        Exit Function
    End If

    LimpiarFilaPlaceholderFletes tblFletes

    importados = 0
    destinoActual = ""

    Dim ultimaFila As Long
    ultimaFila = wsSource.Cells(wsSource.Rows.Count, 2).End(xlUp).Row  ' Col B para BL

    ' Datos empiezan en fila 6
    For fila = 6 To ultimaFila
        ' Leer destino (carry forward: si esta vacio, mantener el anterior)
        Dim destCell As String
        destCell = Trim(CStr(wsSource.Cells(fila, 1).Value))  ' A = Destino
        If Len(destCell) > 0 And destCell <> "TOTALES" And destCell <> "TOTAL" Then
            destinoActual = destCell
        End If

        Dim bl As String
        bl = Trim(CStr(wsSource.Cells(fila, 2).Value))  ' B = B/L

        ' Saltar filas vacias, totales, o comillas
        If Len(bl) = 0 Then GoTo NextExpo
        If bl = """""""" Or bl = """""" Or bl = Chr(34) & Chr(34) Then GoTo NextExpo
        If Not (Left(UCase(bl), 1) = "S") Then GoTo NextExpo

        ' Normalizar BL
        bl = NormalizarShipmentID(bl)

        ' Leer cargos EXPO
        Dim carga As String
        Dim thc20 As Double
        Dim thc40 As Double
        Dim swp As Double
        Dim usdPrepaid As Double

        carga = Trim(CStr(wsSource.Cells(fila, 3).Value))   ' C = Carga
        thc20 = SafeDouble(wsSource.Cells(fila, 4).Value)    ' D = THC 20'
        thc40 = SafeDouble(wsSource.Cells(fila, 5).Value)    ' E = THC 40'
        swp = SafeDouble(wsSource.Cells(fila, 6).Value)      ' F = SWP
        ' G = ENS (NO cobrar)
        usdPrepaid = SafeDouble(wsSource.Cells(fila, 8).Value) ' H = USD Prepaid
        ' I = Collect (NO cobrar en Expo)
        ' K-O = Comisiones (se rinden aparte)
        ' S = TOLL RORO (NO cobrar en Expo)

        ' Calcular total por cobrar EXPO
        Dim totalPorCobrar As Double
        totalPorCobrar = thc20 + thc40 + swp + usdPrepaid

        ' Saltar si todo es cero (fila sin cargos relevantes)
        If totalPorCobrar = 0 Then GoTo NextExpo

        ' Insertar en TablaFletes
        Dim newRow As ListRow
        Set newRow = tblFletes.ListRows.Add

        With newRow.Range
            .Cells(1, 1).Value = bl                      ' Shipment_ID
            .Cells(1, 2).Value = "OUTWARD"               ' Bound
            .Cells(1, 3).Value = viaje                   ' Viaje
            .Cells(1, 4).Value = carga                   ' Carga_Desc
            .Cells(1, 5).Value = 0                       ' Peso (no viene en Expo)
            .Cells(1, 6).Value = "ZARATE"                ' Puerto_Origen (Expo sale de Arg)
            .Cells(1, 7).Value = destinoActual           ' Puerto_Destino
            .Cells(1, 8).Value = 0                       ' Toll_USD (N/A Expo)
            .Cells(1, 9).Value = thc20                   ' THC_20_USD
            .Cells(1, 10).Value = thc40                  ' THC_40_USD
            .Cells(1, 11).Value = swp                    ' SWP_USD
            .Cells(1, 12).Value = 0                      ' USD_Collect (N/A Expo)
            .Cells(1, 13).Value = 0                      ' EUR_Collect (N/A Expo)
            .Cells(1, 14).Value = 0                      ' BAF_USD (N/A Expo)
            .Cells(1, 15).Value = usdPrepaid             ' USD_Prepaid
            .Cells(1, 16).Value = totalPorCobrar         ' Total_Por_Cobrar_USD
            .Cells(1, 17).Value = "PENDIENTE"            ' Estado_Cobro
            .Cells(1, 18).Value = 0                      ' Monto_Real_Cobrado
            .Cells(1, 19).Value = 0                      ' Diferencia_Cobro
            .Cells(1, 20).Value = Now                    ' Fecha_Import
        End With

        importados = importados + 1

NextExpo:
    Next fila

    wbSource.Close SaveChanges:=False
    ProcesarFletesExpo = importados
End Function


' ============================================================================
' Funciones auxiliares
' ============================================================================

Private Function SafeDouble(ByVal v As Variant) As Double
    ' Convierte a Double de forma segura, retorna 0 si no es numerico
    ' Maneja tanto formato US (1,895.00) como europeo (1.895,00)
    On Error GoTo ReturnZero
    If IsEmpty(v) Or IsNull(v) Then GoTo ReturnZero
    If IsNumeric(v) Then
        SafeDouble = CDbl(v)
        Exit Function
    End If

    ' Intentar parsear texto
    Dim s As String
    s = Trim(CStr(v))
    If Len(s) = 0 Or s = " " Then GoTo ReturnZero

    ' CORRECCIÓN ERROR 1: Manejo correcto de separadores de miles y decimales
    ' El rightmost (ultimo) de comma/period es siempre el decimal separator
    Dim lastComma As Long, lastPeriod As Long
    lastComma = InStrRev(s, ",")
    lastPeriod = InStrRev(s, ".")

    If lastComma > lastPeriod Then
        ' Comma es el rightmost → es decimal (formato europeo: 1.895,00)
        s = Replace(s, ".", "")      ' Remover periodo (thousands)
        s = Replace(s, ",", ".")     ' Convertir coma decimal a periodo
    Else
        ' Period es el rightmost (o solo existe period) → es decimal (formato US: 1,895.00)
        s = Replace(s, ",", "")      ' Remover coma (thousands)
        ' Period se queda como decimal separator
    End If

    If IsNumeric(s) Then
        SafeDouble = CDbl(s)
        Exit Function
    End If

ReturnZero:
    SafeDouble = 0
End Function


Private Function ParseEURField(ByVal v As Variant) As Double
    ' Parsea campos EUR que pueden ser numeros o texto como "EUR 2.790,00" o "0,00"
    ' CORRECCIÓN ERROR 1: Manejo correcto de separadores de miles y decimales
    On Error GoTo ReturnZero
    If IsEmpty(v) Or IsNull(v) Then GoTo ReturnZero

    If IsNumeric(v) Then
        ParseEURField = CDbl(v)
        Exit Function
    End If

    Dim s As String
    s = Trim(CStr(v))
    If Len(s) = 0 Then GoTo ReturnZero

    ' Remover prefijo EUR
    s = Replace(s, "EUR ", "", , , vbTextCompare)
    s = Replace(s, "EUR", "", , , vbTextCompare)
    s = Trim(s)

    If Len(s) = 0 Then GoTo ReturnZero

    ' Manejo correcto de separadores: el rightmost es siempre decimal
    Dim lastComma As Long, lastPeriod As Long
    lastComma = InStrRev(s, ",")
    lastPeriod = InStrRev(s, ".")

    If lastComma > lastPeriod Then
        ' Comma es decimal (formato europeo: 2.790,00)
        s = Replace(s, ".", "")
        s = Replace(s, ",", ".")
    Else
        ' Period es decimal (formato US: 2,790.00)
        s = Replace(s, ",", "")
    End If

    If IsNumeric(s) Then
        ParseEURField = CDbl(s)
        Exit Function
    End If

ReturnZero:
    ParseEURField = 0
End Function


Private Sub LimpiarFilaPlaceholderFletes(tbl As ListObject)
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    If tbl.ListRows.Count = 1 Then
        If Application.WorksheetFunction.CountA(tbl.DataBodyRange.Rows(1)) = 0 Then
            ' Fila vacia placeholder - se dejara y la primera insercion la sobreescribira
        End If
    End If
End Sub
