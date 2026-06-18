"""
Setup script para crear hojas BASE_FLETES y ANALISIS_COBRADOS en el workbook v2.

INSTRUCCIONES:
  1. Cerrar Excel antes de ejecutar
  2. python setup_fletes_sheets.py
"""

from openpyxl import load_workbook
from openpyxl.worksheet.table import Table, TableColumn
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
WB_PATH = os.path.join(BASE_DIR, "Conciliador_Maritimo_v2.xlsm")

HEADER_FONT = Font(name="Arial", bold=True, size=10, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="2F5496")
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


def crear_base_fletes(wb):
    if "BASE_FLETES" in wb.sheetnames:
        print("  BASE_FLETES ya existe, saltando...")
        return

    ws = wb.create_sheet("BASE_FLETES", 3)  # Despues de BASE_COBRADOS

    headers = [
        "Shipment_ID",        # A
        "Bound",              # B  INWARD/OUTWARD
        "Viaje",              # C
        "Carga_Desc",         # D
        "Peso",               # E
        "Puerto_Origen",      # F
        "Puerto_Destino",     # G
        "Toll_USD",           # H
        "THC_20_USD",         # I
        "THC_40_USD",         # J
        "SWP_USD",            # K
        "USD_Collect",        # L
        "EUR_Collect",        # M
        "BAF_USD",            # N
        "USD_Prepaid",        # O
        "Total_Por_Cobrar_USD",  # P
        "Estado_Cobro",       # Q
        "Monto_Real_Cobrado", # R
        "Diferencia_Cobro",   # S
        "Fecha_Import",       # T
    ]

    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)
    for i in range(1, len(headers) + 1):
        ws.cell(row=2, column=i, value=None)

    last_col = len(headers)
    tbl = Table(displayName="TablaFletes", ref=f"A1:{get_column_letter(last_col)}2")
    cols = [TableColumn(id=i, name=h) for i, h in enumerate(headers, 1)]
    tbl.tableColumns = cols
    ws.add_table(tbl)
    style_header(ws, 1, 1, last_col)

    anchos = {
        "A": 16, "B": 10, "C": 12, "D": 30, "E": 10,
        "F": 14, "G": 14, "H": 12, "I": 12, "J": 12,
        "K": 10, "L": 14, "M": 14, "N": 10, "O": 14,
        "P": 18, "Q": 16, "R": 18, "S": 16, "T": 18,
    }
    for col_letter, width in anchos.items():
        ws.column_dimensions[col_letter].width = width

    print(f"  BASE_FLETES creada ({last_col} columnas)")


def crear_analisis_cobrados(wb):
    if "ANALISIS_COBRADOS" in wb.sheetnames:
        print("  ANALISIS_COBRADOS ya existe, saltando...")
        return

    ws = wb.create_sheet("ANALISIS_COBRADOS", 4)

    headers = [
        "Shipment_ID",    # A
        "Bound",          # B
        "Viaje",          # C
        "Buque",          # D
        "Puerto_Arg",     # E
        "Puerto_Ext",     # F
        "Charge_Type",    # G
        "Currency",       # H
        "Monto_Esperado", # I
        "Monto_Cobrado",  # J
        "Diferencia",     # K
        "ROE",            # L
        "USD_Amount",     # M
    ]

    for i, h in enumerate(headers, 1):
        ws.cell(row=1, column=i, value=h)
    for i in range(1, len(headers) + 1):
        ws.cell(row=2, column=i, value=None)

    last_col = len(headers)
    tbl = Table(displayName="TablaAnalisis", ref=f"A1:{get_column_letter(last_col)}2")
    cols = [TableColumn(id=i, name=h) for i, h in enumerate(headers, 1)]
    tbl.tableColumns = cols
    ws.add_table(tbl)
    style_header(ws, 1, 1, last_col)

    anchos = {
        "A": 16, "B": 10, "C": 12, "D": 22, "E": 14,
        "F": 14, "G": 12, "H": 10, "I": 16, "J": 16,
        "K": 14, "L": 10, "M": 14,
    }
    for col_letter, width in anchos.items():
        ws.column_dimensions[col_letter].width = width

    print(f"  ANALISIS_COBRADOS creada ({last_col} columnas)")


def main():
    print(f"Abriendo: {WB_PATH}")
    wb = load_workbook(WB_PATH, keep_vba=True)

    print("\n--- Creando BASE_FLETES ---")
    crear_base_fletes(wb)

    print("\n--- Creando ANALISIS_COBRADOS ---")
    crear_analisis_cobrados(wb)

    wb.save(WB_PATH)
    print(f"\nGuardado: {WB_PATH}")


if __name__ == "__main__":
    main()
