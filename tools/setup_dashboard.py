"""
Setup script para configurar el DASHBOARD del Conciliador Maritimo v2.
Agrega estructura visual, placeholders para semaforos y encabezados.

INSTRUCCIONES:
  1. Ejecutar DESPUES de setup_workbook_v2.py
  2. python setup_dashboard.py
  3. Los botones se deben crear manualmente en Excel (ver INSTRUCCIONES.md)
"""

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
WB_PATH = os.path.join(BASE_DIR, "Conciliador_Maritimo_v2.xlsm")

HEADER_FONT = Font(name="Arial", bold=True, size=11, color="FFFFFF")
HEADER_FILL = PatternFill("solid", fgColor="2F5496")
TITLE_FONT = Font(name="Arial", bold=True, size=14, color="2F5496")
SUBTITLE_FONT = Font(name="Arial", bold=True, size=11, color="2F5496")
COUNTER_FONT = Font(name="Arial", bold=True, size=12)
LABEL_FONT = Font(name="Arial", size=11)
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin")
)


def setup_dashboard(wb):
    ws = wb["DASHBOARD"]

    # Limpiar contenido existente (desmerge primero)
    for merge in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merge))
    for row in ws.iter_rows(min_row=1, max_row=40, max_col=10):
        for cell in row:
            cell.value = None
            cell.fill = PatternFill()
            cell.font = Font()
            cell.border = Border()

    # ========================================================================
    # TITULO
    # ========================================================================
    ws.merge_cells("B1:G1")
    ws["B1"].value = "CONCILIADOR MARITIMO - DASHBOARD"
    ws["B1"].font = TITLE_FONT
    ws["B1"].alignment = Alignment(horizontal="center")

    # ========================================================================
    # CONTADORES GLOBALES (filas 3-5)
    # ========================================================================
    contadores = [
        ("B3", "TRASBORDOS SIN ASIGNAR:", "D3"),
        ("B4", "FACTURAS EN DISPUTA:", "D4"),
        ("B5", "COBRADOS SIN FACTURA:", "D5"),
        ("B6", "BLs PENDIENTES DE COBRO:", "D6"),
    ]

    for label_cell, label_text, value_cell in contadores:
        ws[label_cell].value = label_text
        ws[label_cell].font = LABEL_FONT
        ws[value_cell].value = 0
        ws[value_cell].font = COUNTER_FONT
        ws[value_cell].alignment = Alignment(horizontal="center")
        ws[value_cell].border = THIN_BORDER

    # ========================================================================
    # AREA DE BOTONES (fila 7) - placeholder, se crean manualmente en Excel
    # ========================================================================
    ws["B8"].value = "[BTN] Importar Fletes"
    ws["C8"].value = "[BTN] Importar Facturas"
    ws["D8"].value = "[BTN] Importar Cobrados"
    ws["E8"].value = "[BTN] Conciliar"
    ws["F8"].value = "[BTN] Generar Analisis"
    ws["G8"].value = "[BTN] Generar Rendicion"
    ws["H8"].value = "[BTN] Cerrar Viaje"

    for c in range(2, 9):
        cell = ws.cell(row=7, column=c)
        cell.font = Font(name="Arial", bold=True, size=9, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="4472C4")
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER

    # ========================================================================
    # SEMAFOROS POR VIAJE (filas 10+)
    # ========================================================================
    sem_headers = ["Viaje Arribo", "Estado", "Matched", "Errores", "Parcial", "Pend.Buque", "Pend.Cobro"]
    for i, h in enumerate(sem_headers):
        cell = ws.cell(row=10, column=2 + i)
        cell.value = h
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center")
        cell.border = THIN_BORDER

    # Placeholder: "(Los semaforos se actualizan al ejecutar la conciliacion)"
    ws.merge_cells("B11:H11")
    ws["B11"].value = "(Ejecute la conciliacion para ver los semaforos)"
    ws["B11"].font = Font(name="Arial", italic=True, size=10, color="808080")
    ws["B11"].alignment = Alignment(horizontal="center")

    # ========================================================================
    # ANCHOS DE COLUMNAS
    # ========================================================================
    ws.column_dimensions["A"].width = 2
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 14
    ws.column_dimensions["F"].width = 14
    ws.column_dimensions["G"].width = 14
    ws.column_dimensions["H"].width = 16

    # ========================================================================
    # INSTRUCCIONES PARA BOTONES (fila 25+)
    # ========================================================================
    ws["B26"].value = "INSTRUCCIONES PARA CREAR BOTONES:"
    ws["B26"].font = Font(name="Arial", bold=True, size=10, color="808080")
    ws["B27"].value = "1. Insertar > Formas > Rectangulo redondeado sobre cada placeholder [BTN]"
    ws["B27"].font = Font(name="Arial", size=9, color="808080")
    ws["B28"].value = "2. Click derecho > Asignar macro > Seleccionar la macro correspondiente:"
    ws["B28"].font = Font(name="Arial", size=9, color="808080")

    macros = [
        "   Importar Fletes    -> IMPORTAR_FLETES",
        "   Importar Facturas  -> IMPORTAR_FACTURAS",
        "   Importar Cobrados  -> IMPORTAR_COBRADOS",
        "   Conciliar          -> EJECUTAR_CONCILIACION",
        "   Generar Analisis   -> GENERAR_ANALISIS_COBRADOS",
        "   Generar Rendicion  -> GENERAR_RENDICION",
        "   Cerrar Viaje       -> CERRAR_VIAJE",
    ]
    for idx, m in enumerate(macros):
        ws.cell(row=29 + idx, column=2).value = m
        ws.cell(row=29 + idx, column=2).font = Font(name="Consolas", size=9, color="808080")

    print("  DASHBOARD configurado")


def main():
    print(f"Abriendo: {WB_PATH}")
    wb = load_workbook(WB_PATH, keep_vba=True)

    print("\n--- Configurando DASHBOARD ---")
    setup_dashboard(wb)

    wb.save(WB_PATH)
    print(f"\nGuardado: {WB_PATH}")


if __name__ == "__main__":
    main()
