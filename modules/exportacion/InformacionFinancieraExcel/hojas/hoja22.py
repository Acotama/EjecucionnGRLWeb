import os
import pandas as pd
from bs4 import BeautifulSoup
from modules.exportacion.InformacionFinancieraExcel import estilos_excel_cp as estilos


def _leer_tabla_pliego_ejecutora(anio):
    directory = f"./downloads/{anio}/Pliego_Ejecutora"
    if not os.path.exists(directory):
        print(f"No existe el directorio: {directory}")
        return None
    files = [os.path.join(directory, f) for f in os.listdir(directory) if f.endswith(".html")]
    if not files:
        print(f"No se encontraron archivos HTML en {directory}")
        return None
    latest_file = max(files, key=os.path.getctime)
    with open(latest_file, "r", encoding="latin-1", errors="replace") as f:
        soup = BeautifulSoup(f, "html.parser")
    table = soup.find("table", class_="Data")
    if table is None:
        print("No se encontró la tabla de datos en el HTML.")
        return None
    return table


def _extraer_df_desde_tabla(table):
    rows = table.find_all("tr")
    data = []
    for row in rows:
        cols = row.find_all("td")
        if len(cols) >= 7:
            raw0 = cols[0].text.strip()
            if ":" in raw0:
                codigo_text = raw0.split(":")[0].strip()
                nombre = raw0.split(":")[1].strip()
            else:
                codigo_text = raw0
                nombre = raw0

            # Tomar el sufijo de ejecutora cuando venga como '307-1187'
            codigo_suffix = codigo_text.split("-")[-1].strip()

            def to_int(s):
                s = s.strip()
                return int(s.replace(",", "")) if s else 0

            pia = to_int(cols[1].text)
            pim = to_int(cols[2].text)
            certificado = to_int(cols[3].text)
            devengado = to_int(cols[6].text)

            data.append({
                "Codigo": codigo_text,
                "CodigoSuffix": codigo_suffix,
                "Nombre": nombre,
                "PIA": pia,
                "PIM": pim,
                "Certificado": certificado,
                "Devengado": devengado,
            })
    return pd.DataFrame(data)


def process_hoja22(ws, anio):
    """
    Pliego Ejecutora filtrado para EDUCACION (1181..1190) con totales.
    """
    table = _leer_tabla_pliego_ejecutora(anio)
    if table is None:
        return
    df = _extraer_df_desde_tabla(table)

    cod_educacion = {"1181", "1182", "1183", "1184", "1185", "1186", "1187", "1188", "1189", "1190"}
    sub = df[df["CodigoSuffix"].isin(cod_educacion)].copy()
    if sub.empty:
        ws.append(["EDUCACION - SIN DATOS"])
        return

    # Orden personalizado para educación: 301..309 y 300 al final
    order_educacion = ['301', '302', '303', '304', '305', '306', '307', '308', '309', '300']
    _pos = {k: i for i, k in enumerate(order_educacion)}
    # Prefijo de 3 dígitos de la unidad ejecutora (antes del guion)
    sub['__pref'] = sub['Codigo'].str.split('-').str[0].str.strip().str[:3]
    sub['__k'] = sub['__pref'].map(_pos)
    sub = sub.sort_values(['__k', 'Codigo']).drop(columns=['__pref', '__k'])

    ws.append(["UNIDADES EJECUTORAS - EDUCACION", "PIA", "PIM", "CERTIFICADO", "%", "DEVENGADO", "%"])

    total_pia = total_pim = total_cert = total_dev = 0
    for _, row in sub.iterrows():
        p_cert = f"{(row['Certificado']/row['PIM'])*100:.2f}%" if row["PIM"] else "0%"
        p_dev = f"{(row['Devengado']/row['PIM'])*100:.2f}%" if row["PIM"] else "0%"
        ws.append([row["Nombre"], row["PIA"], row["PIM"], row["Certificado"], p_cert, row["Devengado"], p_dev])
        total_pia += row["PIA"]; total_pim += row["PIM"]; total_cert += row["Certificado"]; total_dev += row["Devengado"]

    ws.append(["TOTAL EDUCACION", total_pia, total_pim, total_cert,
               f"{(total_cert/total_pim)*100:.2f}%" if total_pim else "0%",
               total_dev, f"{(total_dev/total_pim)*100:.2f}%" if total_pim else "0%"])

    # Estilos tipo Hoja 6: Calibri 10.5 general, TOTAL blanco con fondo rojo, separadores y % centrados
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if isinstance(val, str) and val.upper().startswith("TOTAL"):
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_total, fill=estilos.fill_total)
        else:
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_normal_ff)
    estilos.formato_separador_numerico(ws, 1, ws.max_row, [2, 3, 4, 6])
    estilos.centrar_columnas(ws, 1, ws.max_row, [5, 7])
    print("Hoja 22 (EDUCACION - Pliego Ejecutora) generada.")




