import os
import pandas as pd
from bs4 import BeautifulSoup
from modules.exportacion.InformacionFinancieraExcel import estilos_excel_cp as estilos

from .hoja22 import _leer_tabla_pliego_ejecutora, _extraer_df_desde_tabla


def process_hoja23(ws, anio):
    """
    Pliego Ejecutora filtrado para SALUD (1285..1292, 1404) con totales.
    """
    table = _leer_tabla_pliego_ejecutora(anio)
    if table is None:
        return
    df = _extraer_df_desde_tabla(table)

    cod_salud = {"1285", "1286", "1287", "1288", "1289", "1290", "1291", "1292", "1404"}
    sub = df[df["CodigoSuffix"].isin(cod_salud)].copy()
    if sub.empty:
        ws.append(["SALUD - SIN DATOS"])
        return

    ws.append(["UNIDADES EJECUTORAS - SALUD", "PIA", "PIM", "CERTIFICADO", "%", "DEVENGADO", "%"])

    total_pia = total_pim = total_cert = total_dev = 0
    for _, row in sub.iterrows():
        p_cert = f"{(row['Certificado']/row['PIM'])*100:.2f}%" if row["PIM"] else "0%"
        p_dev = f"{(row['Devengado']/row['PIM'])*100:.2f}%" if row["PIM"] else "0%"
        ws.append([row["Nombre"], row["PIA"], row["PIM"], row["Certificado"], p_cert, row["Devengado"], p_dev])
        total_pia += row["PIA"]; total_pim += row["PIM"]; total_cert += row["Certificado"]; total_dev += row["Devengado"]

    ws.append(["TOTAL SALUD", total_pia, total_pim, total_cert,
               f"{(total_cert/total_pim)*100:.2f}%" if total_pim else "0%",
               total_dev, f"{(total_dev/total_pim)*100:.2f}%" if total_pim else "0%"])

    # Estilos tipo Hoja 6: Calibri 10.5 general, TOTAL blanco con fondo rojo, separadores y % centrados
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if val == "TOTAL SALUD":
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_total, fill=estilos.fill_total)
        else:
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_normal_ff)

    estilos.formato_separador_numerico(ws, 1, ws.max_row, [2, 3, 4, 6])
    estilos.centrar_columnas(ws, 1, ws.max_row, [5, 7])

    print("Hoja 23 (Salud - Pliego Ejecutora) generada.")
