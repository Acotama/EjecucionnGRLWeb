import os
from bs4 import BeautifulSoup
from modules.exportacion.InformacionFinancieraExcel import estilos_excel_cp as estilos


def process_hoja27(ws, anio):
    """
    Educacion: agrupa por Fuente de Financiamiento sumando los valores de
    las carpetas por sector en downloads/{anio}/FuenteFinanciamiento/Educacion/{1285..1404}.
    """

    sectores = [
        "1181", "1182", "1183", "1184", "1185", "1186", "1187", "1188", "1189", "1190"
    ]

    agregados = {}  # clave=codigo -> {nombre,pia,pim,cert,dev}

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
            pia = int(tds[1].get_text(strip=True).replace(",", "")) if tds[1].text.strip() else 0
            pim = int(tds[2].get_text(strip=True).replace(",", "")) if tds[2].text.strip() else 0
            cert = int(tds[3].get_text(strip=True).replace(",", "")) if tds[3].text.strip() else 0
            dev = int(tds[6].get_text(strip=True).replace(",", "")) if len(tds) > 6 and tds[6].text.strip() else 0

            if codigo not in agregados:
                agregados[codigo] = {"nombre": nombre, "pia": 0, "pim": 0, "cert": 0, "dev": 0}
            agregados[codigo]["pia"] += pia
            agregados[codigo]["pim"] += pim
            agregados[codigo]["cert"] += cert
            agregados[codigo]["dev"] += dev

    base_dir = f"./downloads/{anio}/FuenteFinanciamiento/Educacion"
    for s in sectores:
        latest = get_latest_file(os.path.join(base_dir, s))
        if latest:
            extract_from_file(latest)
        else:
            print(f"Sin HTML en {base_dir}/{s}")

    ws.append(["FUENTE DE FINANCIAMIENTO - EDUCACION", "PIA", "PIM", "CERTIFICADO", "%", "DEVENGADO", "%"])

    total_pia = total_pim = total_cert = total_dev = 0
    for codigo, datos in agregados.items():
        p_cert = f"{(datos['cert']/datos['pim'])*100:.2f}%" if datos["pim"] else "0%"
        p_dev = f"{(datos['dev']/datos['pim'])*100:.2f}%" if datos["pim"] else "0%"
        ws.append([datos["nombre"], datos["pia"], datos["pim"], datos["cert"], p_cert, datos["dev"], p_dev])
        total_pia += datos["pia"]; total_pim += datos["pim"]; total_cert += datos["cert"]; total_dev += datos["dev"]

    ws.append(["TOTAL EDUCACION", total_pia, total_pim, total_cert,
               f"{(total_cert/total_pim)*100:.2f}%" if total_pim else "0%",
               total_dev, f"{(total_dev/total_pim)*100:.2f}%" if total_pim else "0%"])

    # Estilo tipo Hoja 6
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if val == "TOTAL EDUCACION":
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_total_12, fill=estilos.fill_total)
        else:
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_normal_11)
    estilos.formato_separador_numerico(ws, 1, ws.max_row, [2, 3, 4, 6])
    estilos.centrar_columnas(ws, 1, ws.max_row, [5, 7])

    print("Hoja 24 (Educacion - Fuente de Financiamiento) generada.")

