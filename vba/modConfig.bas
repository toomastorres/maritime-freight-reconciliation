Attribute VB_Name = "modConfig"
Option Explicit

' ============================================================================
' modConfig - Constantes y configuracion del sistema
' Sistema Conciliador Maritimo v2.0
' ============================================================================

' --- Rutas relativas (desde ThisWorkbook.Path) ---
Public Const CARPETA_ENTRADA As String = "01_Entrada_XLSX"
Public Const CARPETA_PROCESADOS As String = "02_Procesados"
Public Const CARPETA_SALIDAS As String = "03_Salidas_Rendiciones"

' --- Nombres de hojas ---
Public Const HOJA_DASHBOARD As String = "DASHBOARD"
Public Const HOJA_MAESTRA As String = "BASE_MAESTRA"
Public Const HOJA_COBRADOS As String = "BASE_COBRADOS"
Public Const HOJA_PARAMETROS As String = "PARAMETROS"
Public Const HOJA_CERRADOS As String = "REGISTRO_CERRADOS"
Public Const HOJA_PLANTILLA As String = "PLANTILLA_RENDICION"
Public Const HOJA_LOG As String = "LOG_OPERACIONES"

' --- Nombres de tablas (ListObjects) ---
Public Const TABLA_MAESTRA As String = "TablaMaestra"
Public Const TABLA_COBRADOS As String = "TablaCobrados"
Public Const TABLA_PUERTOS As String = "TablaPuertos"
Public Const TABLA_ROE As String = "TablaROE"
Public Const TABLA_FLOTA As String = "TablaFlota"
Public Const TABLA_ESTADOS As String = "TablaEstados"
Public Const TABLA_LOG As String = "TablaLog"
Public Const TABLA_FLETES As String = "TablaFletes"
Public Const TABLA_ANALISIS As String = "TablaAnalisis"

' --- Nombres de hojas nuevas ---
Public Const HOJA_FLETES As String = "BASE_FLETES"
Public Const HOJA_ANALISIS As String = "ANALISIS_COBRADOS"

' --- Estados de cobro (BASE_FLETES) ---
Public Const COBRO_PENDIENTE As String = "PENDIENTE"
Public Const COBRO_OK As String = "COBRADO"
Public Const COBRO_DIFERENCIA As String = "DIFERENCIA"
Public Const COBRO_NO_COBRADO As String = "NO_COBRADO"

' --- Tolerancias ---
Public Const TOLERANCIA_MONTO As Double = 0.5     ' USD - diferencia aceptable en matching
Public Const TOLERANCIA_ROE As Double = 0.001      ' Diferencia minima de ROE para reportar

' --- Patrones ---
Public Const PATRON_DEMURRAGE As String = "[A-Z][A-Z][A-Z][A-Z][0-9][0-9][0-9][0-9][0-9][0-9][0-9]"
Public Const PATRON_FILENAME As String = "*_*.xlsx"

' --- Formato timestamp ---
Public Const FORMATO_TIMESTAMP As String = "yyyymmdd_hhmmss"

' --- Puertos argentinos (para deteccion de trasbordos) ---
Public Const PUERTOS_ARGENTINOS As String = "ARZAE,ARBUE,ARROS,ARSFN,ARBHI,ARMDQ"

' --- Estados operativos ---
Public Const ESTADO_NORMAL As String = "Normal"
Public Const ESTADO_INCONVENIENTE As String = "Con Inconveniente"
Public Const ESTADO_ERROR As String = "Error/Pend.Anulacion"
Public Const ESTADO_FALTA_FACTURA As String = "Falta Factura Origen"
Public Const ESTADO_COBRADO_SIN_FAC As String = "Cobrado Sin Factura"

' --- Match status ---
Public Const MATCH_OK As String = "MATCHED"
Public Const MATCH_PARTIAL As String = "PARTIAL"
Public Const MATCH_ERROR As String = "ERROR"
Public Const MATCH_UNMATCHED As String = "UNMATCHED"

' --- Direccion diferencia ROE ---
Public Const DIR_FAVOR_NAPOLES As String = "A FAVOR NAPOLES"
Public Const DIR_FAVOR_NUESTRO As String = "A FAVOR NUESTRO"
Public Const DIR_NEUTRO As String = "NEUTRO"

' ============================================================================
' Funciones de utilidad de configuracion
' ============================================================================

Public Function GetBasePath() As String
    GetBasePath = ThisWorkbook.Path & "\"
End Function

Public Function GetRutaEntrada() As String
    GetRutaEntrada = GetBasePath() & CARPETA_ENTRADA & "\"
End Function

Public Function GetRutaProcesados() As String
    GetRutaProcesados = GetBasePath() & CARPETA_PROCESADOS & "\"
End Function

Public Function GetRutaSalidas() As String
    GetRutaSalidas = GetBasePath() & CARPETA_SALIDAS & "\"
End Function

Public Function GetTimestamp() As String
    GetTimestamp = Format(Now, FORMATO_TIMESTAMP)
End Function

Public Function EsPuertoArgentino(ByVal codigoPuerto As String) As Boolean
    EsPuertoArgentino = (InStr(1, PUERTOS_ARGENTINOS, UCase(Trim(codigoPuerto)), vbTextCompare) > 0)
End Function
