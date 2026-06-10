import os
from bs4 import BeautifulSoup
from modules.exportacion.InformacionFinancieraExcel import estilos_excel_cp as estilos


def process_hoja20(ws, anio):
    """
    Educación: agrupa la Genérica de Gasto sumando los valores de los
    HTML locales por sector en `downloads/{anio}/GenericaGasto/Educacion/{1181..1190}`.
    Genera subtotales por categoría y detalle por genérica.
    """

    sectores = [
        "1181", "1182", "1183", "1184", "1185",
        "1186", "1187", "1188", "1189", "1190",
    ]

    # Acumulador por código de genérica
    agregados = {}  # codigo -> {nombre, pia, pim, certificado, devengado}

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
            codigo = raw.split(":")[0].strip()  # ej: 5-21
            nombre = raw.split(":")[1].strip()
            try:
                pia = int(tds[1].get_text(strip=True).replace(",", "")) if tds[1].text.strip() else 0
                pim = int(tds[2].get_text(strip=True).replace(",", "")) if tds[2].text.strip() else 0
                certificado = int(tds[3].get_text(strip=True).replace(",", "")) if tds[3].text.strip() else 0
                dev = int(tds[6].get_text(strip=True).replace(",", "")) if tds[6].text.strip() else 0
            except Exception:
                continue

            if codigo not in agregados:
                agregados[codigo] = {"nombre": nombre, "pia": 0, "pim": 0, "cert": 0, "dev": 0}
            agregados[codigo]["pia"] += pia
            agregados[codigo]["pim"] += pim
            agregados[codigo]["cert"] += certificado
            agregados[codigo]["dev"] += dev

    # Recorrer carpetas por sector y acumular
    base_dir = f"./downloads/{anio}/GenericaGasto/Educacion"
    for s in sectores:
        latest = get_latest_file(os.path.join(base_dir, s))
        if latest:
            extract_from_file(latest)
        else:
            print(f"Sin HTML en {base_dir}/{s}")

    # Definir categorías y su orden
    categorias = {
        "GASTOS CORRIENTES": ["5-21", "5-22", "5-23", "5-24", "5-25"],
        "GASTOS DE CAPITAL": ["6-24", "6-26"],
        "SERVICIO DE LA DEUDA": ["7-28"],
    }

    # Encabezado
    ws.append(["GENERICA DE GASTO - EDUCACION", "PIA", "PIM", "CERTIFICADO", "%", "DEVENGADO", "%"])

    total_pia = total_pim = total_cert = total_dev = 0

    for nombre_cat, lista_cod in categorias.items():
        # Filtrar los códigos presentes
        presentes = [c for c in lista_cod if c in agregados]
        if not presentes:
            continue

        suma_pia = sum(agregados[c]["pia"] for c in presentes)
        suma_pim = sum(agregados[c]["pim"] for c in presentes)
        suma_cert = sum(agregados[c]["cert"] for c in presentes)
        suma_dev = sum(agregados[c]["dev"] for c in presentes)

        # Subtotal por categoría
        ws.append([
            nombre_cat,
            suma_pia,
            suma_pim,
            suma_cert,
            f"{(suma_cert / suma_pim) * 100:.2f}%" if suma_pim else "0%",
            suma_dev,
            f"{(suma_dev / suma_pim) * 100:.2f}%" if suma_pim else "0%",
        ])

        # Detalle por genérica
        for c in presentes:
            dato = agregados[c]
            ws.append([
                dato["nombre"],
                dato["pia"],
                dato["pim"],
                dato["cert"],
                f"{(dato['cert'] / dato['pim']) * 100:.2f}%" if dato["pim"] else "0%",
                dato["dev"],
                f"{(dato['dev'] / dato['pim']) * 100:.2f}%" if dato["pim"] else "0%",
            ])

        total_pia += suma_pia
        total_pim += suma_pim
        total_cert += suma_cert
        total_dev += suma_dev

    # Total general
    ws.append([
        "TOTAL EDUCACION",
        total_pia,
        total_pim,
        total_cert,
        f"{(total_cert / total_pim) * 100:.2f}%" if total_pim else "0%",
        total_dev,
        f"{(total_dev / total_pim) * 100:.2f}%" if total_pim else "0%",
    ])

    # Estilos como hoja 2: categor�as en rojo, detalle normal y TOTAL resaltado
    categorias_keys = ["GASTOS CORRIENTES", "GASTOS DE CAPITAL", "SERVICIO DE LA DEUDA"]
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if isinstance(val, str) and val.upper().startswith("TOTAL"):
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_total, fill=estilos.fill_total)
        elif val in categorias_keys:
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_subtotal)
        else:
            estilos.estilo_tabla(ws, r, range(1, 8), estilos.font_normal)

    # Separadores de miles solo en columnas num�ricas (no %): B,C,D,F
    estilos.formato_separador_numerico(ws, 1, ws.max_row, [2, 3, 4, 6])
    estilos.centrar_columnas(ws, 1, ws.max_row, [5, 7])

    print("Hoja 20 (Educacion) generada exitosamente.")


# Ya no usamos consultas en l�nea: todo se agrega desde HTMLs locales.
