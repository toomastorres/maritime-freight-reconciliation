"""
Setup script para reestructurar Conciliador_Maritimo_v1.xlsm -> v2.xlsm
Agrega columnas a BASE_MAESTRA, crea BASE_COBRADOS, extiende PARAMETROS, crea LOG_OPERACIONES.

INSTRUCCIONES:
  1. Cerrar el archivo Excel antes de ejecutar
  2. Ejecutar: python setup_workbook_v2.py
  3. El resultado sera Conciliador_Maritimo_v2.xlsm (no sobreescribe v1)
"""

from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableColumn
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import shutil
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SRC = os.path.join(BASE_DIR, "Conciliador_Maritimo_v1.xlsm")
DST = os.path.join(BASE_DIR, "Conciliador_Maritimo_v2.xlsm")

# Estilos
HEADER_FONT = Font(name="Arial", bold=True, size=10, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="2F5496")
DATA_FONT = Font(name="Arial", size=10)
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)

def style_header(ws, row, col_start, col_end):
    for c in range(col_start, col_end + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = THIN_BORDER


# ============================================================================
# 1. EXTENDER BASE_MAESTRA
# ============================================================================
def extender_base_maestra(wb):
    ws = wb["BASE_MAESTRA"]

    # Columnas existentes: A=ID_Factura ... N=Viaje_Cerrado (14 cols)
    # Nuevas columnas a agregar despues de N (col 14)
    nuevas_cols = [
        "Invoice_Full_Number",   # O (15)
        "Sail_Date",             # P (16)
        "CV_Number",             # Q (17)
        "Monto_EUR_Original",    # R (18)
        "Tariff_Currency",       # S (19)
        "ROE_Matriz",            # T (20)
        "Cobrado_Match_Status",  # U (21)
        "Monto_Cobrado_USD",     # V (22)
        "Diferencia_Monto",      # W (23)
        "ROE_Agencia",           # X (24)
        "Diferencia_ROE_USD",    # Y (25)
        "Direccion_Diferencia",  # Z (26)
        "Es_Nota_Credito",       # AA (27)
        "Fecha_Import",          # AB (28)
    ]

    col_start = 15  # Column O
    for i, col_name in enumerate(nuevas_cols):
        col_idx = col_start + i
        ws.cell(row=1, column=col_idx, value=col_name)

    # Copiar datos existentes a las nuevas columnas para filas con datos
    max_row = ws.max_row
    for row in range(2, max_row + 1):
        for i in range(len(nuevas_cols)):
            col_idx = col_start + i
            cell = ws.cell(row=row, column=col_idx)
            if cell.value is None:
                cell.value = None  # Mantener vacio

    # Eliminar la tabla existente y recrearla con el rango ampliado
    old_table = ws.tables.get("TablaMaestra")
    if old_table:
        del ws.tables["TablaMaestra"]

    last_col = col_start + len(nuevas_cols) - 1
    # Determinar ultima fila con datos (minimo fila 2 para tabla valida)
    data_last_row = max(ws.max_row, 2)

    table_ref = f"A1:{get_column_letter(last_col)}{data_last_row}"
    new_table = Table(displayName="TablaMaestra", ref=table_ref)
    new_table.tableStyleInfo = None  # Se puede definir estilo despues

    # Agregar columnas a la definicion de tabla
    all_cols = []
    for c in range(1, last_col + 1):
        col_name = ws.cell(row=1, column=c).value
        tc = TableColumn(id=c, name=col_name)
        all_cols.append(tc)
    new_table.tableColumns = all_cols

    ws.add_table(new_table)

    # Estilizar headers nuevos
    style_header(ws, 1, col_start, last_col)
    # Re-estilizar headers existentes tambien
    style_header(ws, 1, 1, 14)

    # Ajustar ancho de columnas
    anchos = {
        "A": 12, "B": 14, "C": 16, "D": 8, "E": 8, "F": 14,
        "G": 18, "H": 12, "I": 12, "J": 10, "K": 10, "L": 20,
        "M": 25, "N": 14, "O": 22, "P": 14, "Q": 12, "R": 18,
        "S": 14, "T": 12, "U": 18, "V": 16, "W": 16, "X": 12,
        "Y": 16, "Z": 20, "AA": 14, "AB": 18
    }
    for col_letter, width in anchos.items():
        ws.column_dimensions[col_letter].width = width

    print(f"  BASE_MAESTRA extendida: {table_ref} ({last_col} columnas)")


# ============================================================================
# 2. CREAR BASE_COBRADOS
# ============================================================================
def crear_base_cobrados(wb):
    if "BASE_COBRADOS" in wb.sheetnames:
        print("  BASE_COBRADOS ya existe, saltando...")
        return

    ws = wb.create_sheet("BASE_COBRADOS", 2)  # Insertar despues de BASE_MAESTRA

    headers = [
        "Shipment_ID",          # A
        "Viaje_Cobrado",        # B
        "Buque_Cobrado",        # C
        "Payor",                # D
        "Charge_Description",   # E
        "Charge_Code",          # F
        "POL_Cobrado",          # G
        "POD_Cobrado",          # H
        "Currency_Cobrado",     # I
        "Monto_Original",       # J
        "ROE_Cobrado",          # K
        "Monto_USD_Equiv",      # L
        "Monto_Local_ARS",      # M
        "Invoice_No_Local",     # N
        "Invoice_Date_Local",   # O
        "Receipt_No",           # P
        "Receipt_Date",         # Q
        "Receipt_Amt",          # R
        "Es_Demurrage",         # S
        "Fecha_Import",         # T
    ]

    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)

    # Fila 2 vacia para que la tabla tenga al menos 1 fila de datos
    for i in range(1, len(headers) + 1):
        ws.cell(row=2, column=i, value=None)

    last_col = len(headers)
    table_ref = f"A1:{get_column_letter(last_col)}2"
    tbl = Table(displayName="TablaCobrados", ref=table_ref)
    cols = []
    for i, h in enumerate(headers, 1):
        cols.append(TableColumn(id=i, name=h))
    tbl.tableColumns = cols
    ws.add_table(tbl)

    style_header(ws, 1, 1, last_col)

    anchos_cobrados = {
        "A": 16, "B": 14, "C": 22, "D": 30, "E": 25, "F": 12,
        "G": 10, "H": 10, "I": 10, "J": 14, "K": 10, "L": 14,
        "M": 16, "N": 18, "O": 14, "P": 12, "Q": 14, "R": 14,
        "S": 12, "T": 18
    }
    for col_letter, width in anchos_cobrados.items():
        ws.column_dimensions[col_letter].width = width

    print(f"  BASE_COBRADOS creada: {table_ref} ({last_col} columnas)")


# ============================================================================
# 3. EXTENDER PARAMETROS (TablaPuertos, TablaROE, TablaConfig)
# ============================================================================
def extender_parametros(wb):
    ws = wb["PARAMETROS"]

    # --- Agregar estados faltantes a Tabla2 ---
    # Estados existentes estan en C1:C4 (header + 3 valores)
    estados_nuevos = ["Error/Pend.Anulacion", "Cobrado Sin Factura"]
    fila_estado = 5  # Despues de los 3 existentes
    for est in estados_nuevos:
        # Verificar si ya existe
        existe = False
        for r in range(2, fila_estado):
            if ws.cell(row=r, column=3).value == est:
                existe = True
                break
        if not existe:
            ws.cell(row=fila_estado, column=3, value=est)
            fila_estado += 1

    # Actualizar tabla Tabla2 si existe
    if "Tabla2" in ws.tables:
        del ws.tables["Tabla2"]
    tbl2 = Table(displayName="Tabla2", ref=f"C1:C{fila_estado - 1}")
    tbl2.tableColumns = [TableColumn(id=1, name="Estados")]
    ws.add_table(tbl2)

    # --- TablaPuertos (columnas G:H) ---
    puertos = [
        ("UNLOCODE", "NombreCompleto"),  # Header
        ("ARZAE", "ZARATE"),
        ("ARBUE", "BUENOS AIRES"),
        ("BEANR", "ANTWERP"),
        ("CNTAC", "TAICANG PORT"),
        ("NGLOS", "LAGOS"),
        ("NGTIN", "LAGOS TIN CAN"),
        ("GBTIL", "TILBURY"),
        ("GBLIV", "LIVERPOOL"),
        ("PTLEI", "LEIXOES"),
        ("MACAS", "CASABLANCA"),
        ("DEHAM", "HAMBURG"),
        ("NLRTM", "ROTTERDAM"),
        ("BRPNG", "PARANAGUA"),
        ("UYMVD", "MONTEVIDEO"),
        ("TRGEM", "GEMLIK"),
        ("ITGOA", "GENOVA"),
        ("ITSAL", "SALERNO"),
        ("ESVAL", "VALENCIA"),
        ("ESBIO", "BILBAO"),
        ("SEWVN", "WALLHAMN"),
        ("FIHEL", "HELSINKI"),
        ("GHTEM", "TEMA"),
        ("CNNGB", "NINGBO PORT"),
        ("BRSSZ", "SANTOS"),
        ("NGAPP", "LAGOS APAPA"),
        ("NGLTN", "LAGOS TIN CAN"),
    ]

    for i, (code, nombre) in enumerate(puertos):
        row = i + 1  # Empezar en fila 1
        ws.cell(row=row, column=7, value=code)     # G
        ws.cell(row=row, column=8, value=nombre)    # H

    last_row_puertos = len(puertos)
    if "TablaPuertos" in ws.tables:
        del ws.tables["TablaPuertos"]
    tbl_p = Table(displayName="TablaPuertos", ref=f"G1:H{last_row_puertos}")
    tbl_p.tableColumns = [
        TableColumn(id=1, name="UNLOCODE"),
        TableColumn(id=2, name="NombreCompleto"),
    ]
    ws.add_table(tbl_p)
    style_header(ws, 1, 7, 8)

    # --- TablaROE (columnas J:L) ---
    roe_headers = ["Viaje_Arribo", "ROE_Agencia", "Fecha_ROE"]
    for i, h in enumerate(roe_headers):
        ws.cell(row=1, column=10 + i, value=h)  # J, K, L
    # Fila 2 vacia para tabla valida
    for i in range(3):
        ws.cell(row=2, column=10 + i, value=None)

    if "TablaROE" in ws.tables:
        del ws.tables["TablaROE"]
    tbl_roe = Table(displayName="TablaROE", ref="J1:L2")
    tbl_roe.tableColumns = [
        TableColumn(id=1, name="Viaje_Arribo"),
        TableColumn(id=2, name="ROE_Agencia"),
        TableColumn(id=3, name="Fecha_ROE"),
    ]
    ws.add_table(tbl_roe)
    style_header(ws, 1, 10, 12)

    # Ajustar anchos
    ws.column_dimensions["G"].width = 12
    ws.column_dimensions["H"].width = 22
    ws.column_dimensions["J"].width = 14
    ws.column_dimensions["K"].width = 14
    ws.column_dimensions["L"].width = 14

    print("  PARAMETROS extendido: TablaPuertos, TablaROE, Estados actualizados")


# ============================================================================
# 4. CREAR LOG_OPERACIONES
# ============================================================================
def crear_log_operaciones(wb):
    if "LOG_OPERACIONES" in wb.sheetnames:
        print("  LOG_OPERACIONES ya existe, saltando...")
        return

    ws = wb.create_sheet("LOG_OPERACIONES")

    headers = ["Timestamp", "Usuario", "Operacion", "Viaje", "Detalle", "Resultado"]

    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)
    # Fila 2 vacia
    for i in range(1, len(headers) + 1):
        ws.cell(row=2, column=i, value=None)

    tbl = Table(displayName="TablaLog", ref="A1:F2")
    tbl.tableColumns = [TableColumn(id=i+1, name=h) for i, h in enumerate(headers)]
    ws.add_table(tbl)

    style_header(ws, 1, 1, len(headers))

    ws.column_dimensions["A"].width = 20
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 50
    ws.column_dimensions["F"].width = 16

    print("  LOG_OPERACIONES creado")


# ============================================================================
# MAIN
# ============================================================================
def main():
    print(f"Abriendo: {SRC}")
    if not os.path.exists(SRC):
        print(f"ERROR: No se encontro {SRC}")
        return

    # Copiar archivo primero para no modificar original
    shutil.copy2(SRC, DST)
    print(f"Copiado a: {DST}")

    wb = load_workbook(DST, keep_vba=True)

    print("\n--- Extendiendo BASE_MAESTRA ---")
    extender_base_maestra(wb)

    print("\n--- Creando BASE_COBRADOS ---")
    crear_base_cobrados(wb)

    print("\n--- Extendiendo PARAMETROS ---")
    extender_parametros(wb)

    print("\n--- Creando LOG_OPERACIONES ---")
    crear_log_operaciones(wb)

    # Guardar
    wb.save(DST)
    print(f"\nGuardado exitosamente: {DST}")
    print("\nPROXIMOS PASOS:")
    print("  1. Abrir Conciliador_Maritimo_v2.xlsm en Excel")
    print("  2. Alt+F11 para abrir el editor VBA")
    print("  3. Importar los modulos .bas desde VBA_Modules/")
    print("     (Archivo > Importar archivo... para cada .bas)")
    print("  4. Si existe Modulo1 viejo, eliminarlo")


if __name__ == "__main__":
    main()
