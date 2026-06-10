import os
import pandas as pd
from bs4 import BeautifulSoup
from modules.exportacion.InformacionFinancieraExcel import estilos_excel_cp as estilos
from modules.tools.datos import  extraer_fila_por_codigo


def process_hoja33(ws, anio):
    """
    Recursos Determinados (RD) por Genérica, separando FONCOR y CANON.
    Aplica estilos tipo hoja 2, con títulos de fondo en Calibri 11 azul.
    """

    base_dir = f"./downloads/{anio}/FuenteFinanciamiento/RD"
    canon_dir = os.path.join(base_dir, "Canon/Inversion")
    foncor_dir = os.path.join(base_dir, "Foncor/Inversion")

    def get_latest_file(directory):
        if not os.path.exists(directory):
            print(f"No se encontró la carpeta: {directory}")
            return None
        files = [os.path.join(directory, f) for f in os.listdir(directory) if f.endswith(".html")]
        return max(files, key=os.path.getctime) if files else None

    canon_file = get_latest_file(canon_dir)
    foncor_file = get_latest_file(foncor_dir)
    if not canon_file or not foncor_file:
        print("No se encontraron ambos archivos necesarios (Canon y Foncor).")
        return

    def extract_data(file_path):
        with open(file_path, "r", encoding="utf-8", errors="replace") as f:
            soup = BeautifulSoup(f, "html.parser")
        table = soup.find("table", class_="Data")
        if not table:
            return pd.DataFrame()
        rows = table.find_all("tr")
        data = []
        for row in rows:
            cols = row.find_all("td")
            if len(cols) >= 7:
                codigo = cols[0].text.strip().split(":")[0]
                nombre = cols[0].text.strip().split(":")[1] if ":" in cols[0].text.strip() else cols[0].text.strip()
                pia = int(cols[1].text.strip().replace(",", "")) if cols[1].text.strip() else 0
                pim = int(cols[2].text.strip().replace(",", "")) if cols[2].text.strip() else 0
                certificado = int(cols[3].text.strip().replace(",", "")) if cols[3].text.strip() else 0
                devengado = int(cols[6].text.strip().replace(",", "")) if cols[6].text.strip() else 0
                data.append({
                    "Codigo": codigo,
                    "Nombre": nombre,
                    "PIA": pia,
                    "PIM": pim,
                    "Certificado": certificado,
                    "Devengado": devengado,
                })
        return pd.DataFrame(data)

    df_foncor = extract_data(foncor_file)
    df_canon = extract_data(canon_file)

    categorias = {
        "GASTOS CORRIENTES": ["5-21", "5-22", "5-23", "5-24", "5-25"],
        "GASTOS DE CAPITAL": ["6-24", "6-26"],
        "SERVICIO DE LA DEUDA": ["7-28"],
    }

    ws.append([
        "FUENTE DE FINANCIAMIENTO RD (FONCOR - CANON Y SOBREGANON) / GENERICA DE GASTO",
        "PIA",
        "PIM",
        "CERTIFICADO",
        "%",
        "DEVENGADO",
        "%",
    ])
    # Encabezado con fondo rojo y letra blanca
    estilos.estilo_tabla(ws, 1, range(1, 8), estilos.font_total, fill=estilos.fill_total)

    def process_fund(df, title):
        if df.empty:
            return 0, 0, 0, 0
        # Totales del fondo en la fila de título (azul)
        all_codes = sum(categorias.values(), [])
        df_total = df[df["Codigo"].isin(all_codes)] if not df.empty else pd.DataFrame()
        total_pia = int(df_total["PIA"].sum()) if not df_total.empty else 0
        total_pim = int(df_total["PIM"].sum()) if not df_total.empty else 0
        total_certificado = int(df_total["Certificado"].sum()) if not df_total.empty else 0
        total_devengado = int(df_total["Devengado"].sum()) if not df_total.empty else 0
        ws.append([
            title,
            total_pia,
            total_pim,
            total_certificado,
            f"{(total_certificado / total_pim) * 100:.2f}%" if total_pim else "0%",
            total_devengado,
            f"{(total_devengado / total_pim) * 100:.2f}%" if total_pim else "0%",
        ])
        estilos.estilo_tabla(ws, ws.max_row, range(1, 8), estilos.font_azul_11)
        for categoria, codigos in categorias.items():
            subset = df[df["Codigo"].isin(codigos)]
            if subset.empty:
                continue
            suma_pia = subset["PIA"].sum()
            suma_pim = subset["PIM"].sum()
            suma_certificado = subset["Certificado"].sum()
            suma_devengado = subset["Devengado"].sum()
            ws.append([
                categoria,
                suma_pia,
                suma_pim,
                suma_certificado,
                f"{(suma_certificado / suma_pim) * 100:.2f}%" if suma_pim else "0%",
                suma_devengado,
                f"{(suma_devengado / suma_pim) * 100:.2f}%" if suma_pim else "0%",
            ])
            estilos.estilo_tabla(ws, ws.max_row, range(1, 8), estilos.font_subtotal)
            for _, row in subset.iterrows():
                ws.append([
                    row["Nombre"],
                    row["PIA"],
                    row["PIM"],
                    row["Certificado"],
                    f"{(row['Certificado'] / row['PIM']) * 100:.2f}%" if row["PIM"] else "0%",
                    row["Devengado"],
                    f"{(row['Devengado'] / row['PIM']) * 100:.2f}%" if row["PIM"] else "0%",
                ])
                estilos.estilo_tabla(ws, ws.max_row, range(1, 8), estilos.font_normal)
            # No acumular a los totales del fondo (ya calculados en la fila azul)
        # Ya no se imprime "TOTAL <FONDO>"; solo se retorna para el total final RD
        return total_pia, total_pim, total_certificado, total_devengado

    foncor_pia, foncor_pim, foncor_certificado, foncor_devengado = process_fund(
        df_foncor, "FONDO DE COMPENSACIÓN REGIONAL - FONCOR"
    )
    canon_pia, canon_pim, canon_certificado, canon_devengado = process_fund(
        df_canon,
        "CANON Y SOBREGANON, REGALÍAS, RENTA DE ADUANAS Y PARTICIPACIONES",
    )

    # total_pia = foncor_pia + canon_pia
    # total_pim = foncor_pim + canon_pim
    # total_certificado = foncor_certificado + canon_certificado
    # total_devengado = foncor_devengado + canon_devengado
    
    # Se obtiene el total de la fila FF código "1"
    total_pia, total_pim, total_certificado, total_devengado = 0, 0, 0, 0
    fila_ff = extraer_fila_por_codigo(f"./downloads/{anio}/FuenteFinanciamiento/Inversion", "5")
    if fila_ff:
        total_pia = int(fila_ff.get("PIA", 0))
        total_pim = int(fila_ff.get("PIM", 0))
        total_certificado = int(fila_ff.get("Certificado", 0))
        total_devengado = int(fila_ff.get("Devengado", 0))

    ws.append([
        "TOTAL - RECURSOS DETERMINADOS",
        total_pia,
        total_pim,
        total_certificado,
        f"{(total_certificado / total_pim) * 100:.2f}%" if total_pim else "0%",
        total_devengado,
        f"{(total_devengado / total_pim) * 100:.2f}%" if total_pim else "0%",
    ])
    estilos.estilo_tabla(ws, ws.max_row, range(1, 8), estilos.font_total, fill=estilos.fill_total)

    estilos.formato_separador_numerico(ws, 1, ws.max_row, [2, 3, 4, 6])
    estilos.centrar_columnas(ws, 1, ws.max_row, [5, 7])
    print("Hoja 5 generada exitosamente.")
