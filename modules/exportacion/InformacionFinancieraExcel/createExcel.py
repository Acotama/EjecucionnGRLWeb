# -*- coding: utf-8 -*-
import sys
import os
import datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

# Asegurar acceso a módulos de hojas
sys.path.insert(0, './modules/exportacion/InformacionFinancieraExcel/hojas')

from modules.exportacion.InformacionFinancieraExcel.hojas.hoja1 import process_hoja1
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja2 import process_hoja2
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja3 import process_hoja3
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja4 import process_hoja4
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja5 import process_hoja5
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja6 import process_hoja6
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja7 import process_hoja7
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja8 import process_hoja8
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja9 import process_hoja9
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja10 import process_hoja10
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja11 import process_hoja11
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja12 import process_hoja12
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja14 import process_hoja14
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja15 import process_hoja15
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja16 import process_hoja16
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja17 import process_hoja17
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja18 import process_hoja18
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja19 import process_hoja19
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja20 import process_hoja20
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja21 import process_hoja21
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja22 import process_hoja22
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja23 import process_hoja23
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja24 import process_hoja24
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja25 import process_hoja25
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja26 import process_hoja26
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja27 import process_hoja27
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja28 import process_hoja28
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja29 import process_hoja29
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja30 import process_hoja30
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja31 import process_hoja31
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja32 import process_hoja32
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja33 import process_hoja33
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja34 import process_hoja34
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja35 import process_hoja35
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja36 import process_hoja36
from modules.exportacion.InformacionFinancieraExcel.hojas.hoja37 import process_hoja37


def create_excel(anio, output_file=None, col_width_cm: float = 3.0):
    """
    Genera el Excel con las hojas 1 a 29.
    Si no se pasa `output_file`, guarda en ./exports/{anio}/formato_final_YYYY-MM-DD.xlsx
    """
    wb = Workbook()

    # Hoja 1
    ws1 = wb.active
    ws1.title = "Pliego 463"; process_hoja1(ws1, anio)
    ws2 = wb.create_sheet(title="463 Generica"); process_hoja2(ws2, anio)
    ws3 = wb.create_sheet(title="463 Fuente"); process_hoja3(ws3, anio)
    ws4 = wb.create_sheet(title="463 Fuente RO"); process_hoja4(ws4, anio)
    ws5 = wb.create_sheet(title="463 Fuente RD F-C"); process_hoja5(ws5, anio)
    ws6 = wb.create_sheet(title="463 Categoria"); process_hoja6(ws6, anio)
    ws7 = wb.create_sheet(title="1027 Generica"); process_hoja7(ws7, anio)
    ws8 = wb.create_sheet(title="1027 Fuente"); process_hoja8(ws8, anio)
    ws9 = wb.create_sheet(title="1027 Fuente RO"); process_hoja9(ws9, anio)
    ws10 = wb.create_sheet(title="1027 Fuente RD F-C"); process_hoja10(ws10, anio)
    ws12 = wb.create_sheet(title="1228 Generica"); process_hoja12(ws12, anio)
    ws14 = wb.create_sheet(title="1228 Fuente"); process_hoja14(ws14, anio)
    ws15 = wb.create_sheet(title="1228 Fuente RO"); process_hoja15(ws15, anio)
    ws16 = wb.create_sheet(title="1228 Fuente RD F-C"); process_hoja16(ws16, anio)
    ws11 = wb.create_sheet(title="1325 Generica"); process_hoja11(ws11, anio)
    ws17 = wb.create_sheet(title="1325 Fuente"); process_hoja17(ws17, anio)
    ws18 = wb.create_sheet(title="1325 Fuente RO"); process_hoja18(ws18, anio)
    ws19 = wb.create_sheet(title="1325 Fuente RD F-C"); process_hoja19(ws19, anio)
    ws22 = wb.create_sheet(title="UE Educacion"); process_hoja22(ws22, anio)
    ws20 = wb.create_sheet(title="Educacion Generica"); process_hoja20(ws20, anio)
    ws27 = wb.create_sheet(title="Educacion Fuente"); process_hoja27(ws27, anio)
    ws28 = wb.create_sheet(title="Educacion Fuente RO"); process_hoja28(ws28, anio)
    ws29 = wb.create_sheet(title="Educacion Fuente RD F-C"); process_hoja29(ws29, anio)
    ws23 = wb.create_sheet(title="UE Salud"); process_hoja23(ws23, anio)
    ws21 = wb.create_sheet(title="Salud Generica"); process_hoja21(ws21, anio)
    ws24 = wb.create_sheet(title="Salud Fuente"); process_hoja24(ws24, anio)
    ws25 = wb.create_sheet(title="Salud Fuente RO"); process_hoja25(ws25, anio)
    ws26 = wb.create_sheet(title="Salud Fuente RD F-C"); process_hoja26(ws26, anio)
    ws27 = wb.create_sheet(title="463 Generica Inversion"); process_hoja30(ws27, anio)
    ws28 = wb.create_sheet(title="463 Fuente Inversion"); process_hoja31(ws28, anio)
    ws29 = wb.create_sheet(title="463 Fuente RO Inversion"); process_hoja32(ws29, anio)
    ws30 = wb.create_sheet(title="463 Fuente RD F-C Inversion"); process_hoja33(ws30, anio)
    ws31 = wb.create_sheet(title="463 Lista de Inversion RO"); process_hoja34(ws31, anio)
    ws32 = wb.create_sheet(title="Inversion por Sector"); process_hoja35(ws32, anio)
    ws33 = wb.create_sheet(title="Inversion por Provincia"); process_hoja36(ws33, anio)
    ws34 = wb.create_sheet(title="Inversion por Gerencia"); process_hoja37(ws34, anio)

    # Ajustar ancho de columnas en todas las hojas (parametro en cm)
    def _set_columns_width_cm(ws, cm=20.0):
        pixels = (cm / 2.54) * 96.0  # cm -> pulgadas -> píxeles (96dpi)
        width_units = max(1, round(pixels / 7.0))  # ~7 px por unidad de Excel
        for col in range(1, ws.max_column + 1):
            ws.column_dimensions[get_column_letter(col)].width = width_units

    for sheet in wb.worksheets:
        _set_columns_width_cm(sheet, col_width_cm)

    # Ruta por defecto por año
    if output_file is None:
        fecha = datetime.datetime.now().date()
        out_dir = f"./exports/{anio}"
        # Guardar con nombre 'formato_final_YYYY-MM-DD.xlsx' dentro de la carpeta del año
        output_file = os.path.join(out_dir, f"{fecha}.xlsx")

    os.makedirs(os.path.dirname(output_file), exist_ok=True)
    wb.save(output_file)
    print(f"Archivo Excel exportado correctamente: {output_file}")


if __name__ == "__main__":
    create_excel(2025, col_width_cm=5.0)

