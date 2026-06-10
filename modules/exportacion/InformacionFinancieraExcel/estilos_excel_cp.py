# modules/exportacion/estilos_excel.py
from openpyxl.styles import Font, PatternFill, Alignment
from numbers import Number

# === Estilos reutilizables (Calibri, colores solicitados) ===
font_normal = Font(name="Calibri", size=10)
font_normal_ff = Font(name="Calibri", size=10.5)
font_normal_11 = Font(name="Calibri", size=11)
font_subtotal = Font(name="Calibri", size=10.5, bold=True, color="FE2840")
font_total = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
font_total_12 = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
fill_total = PatternFill(start_color="FE2840", end_color="FE2840", fill_type="solid")
font_azul_11 = Font(name="Calibri", size=11, bold=True, color="1F497D")

def estilo_tabla(ws, row_idx, col_range, font, fill=None):
    for col in col_range:
        cell = ws.cell(row=row_idx, column=col)
        cell.font = font
        if fill:
            cell.fill = fill

# def aplicar_estilo_tabla(ws, row_idx, col_range):
#     for col in col_range:
#         ws.cell(row=row_idx, column=col).font = font_normal

# def aplicar_estilo_subtotal(ws, row_idx, col_range):
#     for col in col_range:
#         ws.cell(row=row_idx, column=col).font = font_subtotal

# def aplicar_estilo_total(ws, row_idx, col_range):
#     for col in col_range:
#         cell = ws.cell(row=row_idx, column=col)
#         cell.font = font_total
#         cell.fill = fill_total
        
def centrar_columnas(ws, start_row, end_row, cols):
    """
    Centra horizontalmente TODAS las celdas de las columnas indicadas
    entre start_row y end_row (ideal para columnas de porcentajes).
    """
    align_center = Alignment(horizontal="center")
    for c in cols:
        for r in range(start_row, end_row + 1):
            ws.cell(row=r, column=c).alignment = align_center

def formato_separador_numerico(ws, start_row, end_row, cols):
    """
    Aplicar formato separador de miles sin decimales a columnas indicadas.
    Reconoce tipos numéricos incluyendo numpy (via numbers.Number).
    """
    for c in cols:
        for r in range(start_row, end_row + 1):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell.value, Number):
                cell.number_format = '#,##0'
                
