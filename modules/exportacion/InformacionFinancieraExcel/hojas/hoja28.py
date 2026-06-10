import os
from bs4 import BeautifulSoup
from modules.exportacion.InformacionFinancieraExcel import estilos_excel_cp as estilos
from modules.tools.datos import  extraer_fila_por_codigo_UEI

def process_hoja28(ws, anio):
    """
    Educacion RO: agrupa por GENÉRICA DE GASTO (como hoja 18) sumando los valores de
    las carpetas por sector en downloads/{anio}/FuenteFinanciamiento/RO/Educacion/{1285..1404}.
    """

    sectores = [
        "1181", "1182", "1183", "1184", "1185", "1186", "1187", "1188", "1189", "1190"
    ]

    agregados = {}  # codigo generica -> {nombre,pia,pim,cert,dev}

    def get_latest_file(directory: str):
        if not os.path.exists(directory):
            return None
        files = [os.path.join(directory, f) for f in os.listdir(directory) if f.endswith(".html")]
        return max(files, key=os.path.getctime) if files else None

    def extract_from_file(file_path: str):
        with open(file_path, "r", encoding="latin-1", errors="replace") as f:
            soup = BeautifulSoup(f, "html.parser")
        table = soup.find("table", class_="Data")
        if not table:
            return
        for tr in table.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) < 7:
                continue
            raw = tds[0].get_text(strip=True)
            if ":" not in raw:
                continue
            codigo = raw.split(":")[0].strip()
            nombre = raw.split(":")[1].strip()
            try:
                pia = int(tds[1].get_text(strip=True).replace(",", "")) if tds[1].text.strip() else 0
                pim = int(tds[2].get_text(strip=True).replace(",", "")) if tds[2].text.strip() else 0
                cert = int(tds[3].get_text(strip=True).replace(",", "")) if tds[3].text.strip() else 0
                dev = int(tds[6].get_text(strip=True).replace(",", "")) if len(tds) > 6 and tds[6].text.strip() else 0
            except Exception:
                continue

            if codigo not in agregados:
                agregados[codigo] = {"nombre": nombre, "pia": 0, "pim": 0, "cert": 0, "dev": 0}
            agregados[codigo]["pia"] += pia
            agregados[codigo]["pim"] += pim
            agregados[codigo]["cert"] += cert
            agregados[codigo]["dev"] += dev

    base_dir = f"./downloads/{anio}/FuenteFinanciamiento/RO/Educacion"
    for s in sectores:
        latest = get_latest_file(os.path.join(base_dir, s))
        if latest:
            extract_from_file(latest)
        else:
            print(f"Sin HTML en {base_dir}/{s}")

    categorias = {
        "GASTOS CORRIENTES": ["5-21", "5-22", "5-23", "5-24", "5-25"],
        "GASTOS DE CAPITAL": ["6-24", "6-26"],
        "SERVICIO DE LA DEUDA": ["7-28"],
    }

    ws.append(["GENERICA DE GASTO RO - EDUCACION", "PIA", "PIM", "CERTIFICADO", "%", "DEVENGADO", "%"])

    total_pia = total_pim = total_cert = total_dev = 0
    for nombre_cat, lista_cod in categorias.items():
        presentes = [c for c in lista_cod if c in agregados]
        if not presentes:
            continue
        suma_pia = sum(agregados[c]["pia"] for c in presentes)
        suma_pim = sum(agregados[c]["pim"] for c in presentes)
        suma_cert = sum(agregados[c]["cert"] for c in presentes)
        suma_dev = sum(agregados[c]["dev"] for c in presentes)

        ws.append([
            nombre_cat,
            suma_pia,
            suma_pim,
            suma_cert,
            f"{(suma_cert / suma_pim) * 100:.2f}%" if suma_pim else "0%",
            suma_dev,
            f"{(suma_dev / suma_pim) * 100:.2f}%" if suma_pim else "0%",
        ])

        for c in presentes:
            d = agregados[c]
            ws.append([
                d["nombre"], d["pia"], d["pim"], d["cert"],
                f"{(d['cert']/d['pim'])*100:.2f}%" if d["pim"] else "0%",
                d["dev"], f"{(d['dev']/d['pim'])*100:.2f}%" if d["pim"] else "0%",
            ])

        # total_pia += suma_pia
        # total_pim += suma_pim
        # total_cert += suma_cert
        # total_dev += suma_dev
        
    # Se obtiene el total de la fila FF código "1"
    total_pia, total_pim, total_cert, total_dev = 0, 0, 0, 0
    fila_ff = extraer_fila_por_codigo_UEI(f"./downloads/{anio}/FuenteFinanciamiento/Educacion", "1",sectores)
    if fila_ff:
        row = next(iter(fila_ff.values()), {})  # toma la primera (y única) fila
        total_pia  = int(row.get('PIA', 0) or 0)
        total_pim  = int(row.get('PIM', 0) or 0)
        total_cert = int(row.get('Certificado', 0) or 0)
        total_dev  = int(row.get('Devengado', 0) or 0)

    ws.append(["TOTAL EDUCACION RO", total_pia, total_pim, total_cert,
               f"{(total_cert/total_pim)*100:.2f}%" if total_pim else "0%",
               total_dev, f"{(total_dev/total_pim)*100:.2f}%" if total_pim else "0%"])

    categorias_keys = ["GASTOS CORRIENTES", "GASTOS DE CAPITAL", "SERVICIO DE LA DEUDA"]
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if isinstance(val, str) and val.upper().startswith("TOTAL"):
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_total, fill=estilos.fill_total)
        elif val in categorias_keys:
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_subtotal)
        else:
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_normal)
    estilos.formato_separador_numerico(ws, 1, ws.max_row, [2, 3, 4, 6])
    estilos.centrar_columnas(ws, 1, ws.max_row, [5, 7])

    print("Hoja 25 (Educacion RO - Genérica de Gasto) generada.")
