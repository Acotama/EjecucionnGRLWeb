import os
import pandas as pd
from bs4 import BeautifulSoup
from modules.exportacion.InformacionFinancieraExcel import estilos_excel_cp as estilos
from modules.tools.datos import  extraer_fila_por_codigo

def process_hoja32(ws, anio):
    """ Procesa los datos de la Generica de Gasto y los organiza en la hoja de Excel. """

    # Ruta de la carpeta donde están los archivos HTML
    directory = f"./downloads/{anio}/FuenteFinanciamiento/RO/Inversion"
    
    # Obtener el archivo más reciente
    files = [os.path.join(directory, f) for f in os.listdir(directory) if f.endswith(".html")]
    if not files:
        print(f"No se encontraron archivos HTML en {directory}")
        return

    latest_file = max(files, key=os.path.getctime)
    print(f"Usando el archivo más reciente: {latest_file}")

    # Leer el contenido HTML
    with open(latest_file, "r", encoding="latin-1", errors="replace") as f:
        soup = BeautifulSoup(f, "html.parser")

    # Encontrar la tabla con la clase 'Data'
    table = soup.find("table", class_="Data")
    if table is None:
        print("No se encontró la tabla de datos en el HTML.")
        return

    # Extraer los datos de la tabla
    rows = table.find_all("tr")
    data = []
    for row in rows:
        cols = row.find_all("td")
        if len(cols) >= 5:  # Asegurarse de que hay suficientes columnas
            concepto = cols[0].text.strip().split(":")[0]  # Código de la categoría
            nombre = cols[0].text.strip().split(":")[1] if ":" in cols[0].text.strip() else cols[0].text.strip()
            pia = int(cols[1].text.strip().replace(",", "")) if cols[1].text.strip() else 0
            pim = int(cols[2].text.strip().replace(",", "")) if cols[2].text.strip() else 0
            certificado = int(cols[3].text.strip().replace(",", "")) if cols[3].text.strip() else 0
            devengado = int(cols[6].text.strip().replace(",", "")) if cols[6].text.strip() else 0
            
            data.append({
                "Código": concepto,
                "Nombre": nombre,
                "PIA": pia,
                "PIM": pim,
                "Certificado": certificado,
                "Devengado": devengado
            })

    df = pd.DataFrame(data)

    # Definir categorías y agrupar datos
    categorias = {
        "GASTOS CORRIENTES": ["5-21", "5-22", "5-23", "5-24","5-25"],
        "GASTOS DE CAPITAL": ["6-24", "6-26"],
        "SERVICIO DE LA DEUDA": ["7-28"]
    }

    # Procesar cada categoría
    ws.append(["GENERICA DE GASTO", "PIA", "PIM", "CERTIFICADO", "%", "DEVENGADO", "%"])
    # Se obtiene el total de la fila FF código "1"
    total_pia, total_pim, total_certificado, total_devengado = 0, 0, 0, 0
    fila_ff = extraer_fila_por_codigo(f"./downloads/{anio}/FuenteFinanciamiento/Inversion", "1")
    if fila_ff:
        total_pia = int(fila_ff.get("PIA", 0))
        total_pim = int(fila_ff.get("PIM", 0))
        total_certificado = int(fila_ff.get("Certificado", 0))
        total_devengado = int(fila_ff.get("Devengado", 0))

    for categoria, codigos in categorias.items():
        subset = df[df["Código"].isin(codigos)]
        if not subset.empty:
            suma_pia = subset["PIA"].sum()
            suma_pim = subset["PIM"].sum()
            suma_certificado = subset["Certificado"].sum()
            suma_devengado = subset["Devengado"].sum()
            
            ws.append([categoria, suma_pia, suma_pim, suma_certificado, f"{(suma_certificado / suma_pim) * 100:.2f}%" if suma_pim else "0%",
                       suma_devengado, f"{(suma_devengado / suma_pim) * 100:.2f}%" if suma_pim else "0%"])
            
            for _, row in subset.iterrows():
                ws.append([row["Nombre"], row["PIA"], row["PIM"], row["Certificado"],
                           f"{(row['Certificado'] / row['PIM']) * 100:.2f}%" if row["PIM"] else "0%",
                           row["Devengado"], f"{(row['Devengado'] / row['PIM']) * 100:.2f}%" if row["PIM"] else "0%"])

            # total_pia += suma_pia
            # total_pim += suma_pim
            # total_certificado += suma_certificado
            # total_devengado += suma_devengado

    # Agregar el total general
    ws.append(["TOTAL", total_pia, total_pim, total_certificado, f"{(total_certificado / total_pim) * 100:.2f}%" if total_pim else "0%",
               total_devengado, f"{(total_devengado / total_pim) * 100:.2f}%" if total_pim else "0%"])

    # Estilos como hoja 2: categorías, detalle y TOTAL
    categorias_keys = ["GASTOS CORRIENTES", "GASTOS DE CAPITAL", "SERVICIO DE LA DEUDA"]
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if val == "TOTAL":
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_total, fill=estilos.fill_total)
        elif val in categorias_keys:
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_subtotal)
        else:
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_normal)
    # Separadores de miles (B,C,D,F) y centrar % (E,G)
    estilos.formato_separador_numerico(ws, 1, ws.max_row, [2,3,4,6])
    estilos.centrar_columnas(ws, 1, ws.max_row, [5,7])

    print("Hoja 4 generada con estilos.")
