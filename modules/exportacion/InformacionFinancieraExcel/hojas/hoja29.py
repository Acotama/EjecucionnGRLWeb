import os
import pandas as pd
from bs4 import BeautifulSoup
from modules.exportacion.InformacionFinancieraExcel import estilos_excel_cp as estilos
from modules.tools.datos import  extraer_fila_por_codigo_UEI

def process_hoja29(ws, anio):
    """
    Educacion RD por sectores: agrega por GENÉRICA (como hoja 19) leyendo los
    archivos más recientes en RD/Foncor/Educacion/{sector} y RD/Canon/Educacion/{sector}.
    """
    sectores = ["1181", "1182", "1183", "1184", "1185", "1186", "1187", "1188", "1189", "1190"]
    base_foncor = f"./downloads/{anio}/FuenteFinanciamiento/RD/Foncor/Educacion"
    base_canon = f"./downloads/{anio}/FuenteFinanciamiento/RD/Canon/Educacion"

    def latest_html(path):
        if not os.path.exists(path):
            return None
        files = [os.path.join(path, f) for f in os.listdir(path) if f.endswith(".html")]
        return max(files, key=os.path.getctime) if files else None

    def extract_df(file_path):
        if not file_path:
            return pd.DataFrame()
        with open(file_path, "r", encoding="latin-1", errors="replace") as f:
            soup = BeautifulSoup(f, "html.parser")
        table = soup.find("table", class_="Data")
        if table is None:
            return pd.DataFrame()
        rows = []
        for tr in table.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) < 7:
                continue
            raw = tds[0].get_text(strip=True)
            if ":" not in raw:
                continue
            codigo = raw.split(":")[0].strip()
            nombre = raw.split(":")[1].strip()
            def to_int(cell):
                txt = cell.get_text(strip=True) if hasattr(cell, 'get_text') else str(cell)
                return int(txt.replace(',', '')) if txt else 0
            pia = to_int(tds[1]); pim = to_int(tds[2]); cert = to_int(tds[3])
            dev = to_int(tds[6]) if len(tds) > 6 else 0
            rows.append({'Codigo': codigo,'Nombre': nombre,'PIA': pia,'PIM': pim,'Certificado': cert,'Devengado': dev})
        return pd.DataFrame(rows)

    df_foncor_list, df_canon_list = [], []
    for s in sectores:
        df_foncor_list.append(extract_df(latest_html(os.path.join(base_foncor, s))))
        df_canon_list.append(extract_df(latest_html(os.path.join(base_canon, s))))

    def group_df(dfs):
        df = pd.concat(dfs, ignore_index=True) if dfs else pd.DataFrame()
        if df.empty:
            return df
        return df.groupby(['Codigo','Nombre'], as_index=False).sum(numeric_only=True)

    df_foncor = group_df(df_foncor_list)
    df_canon = group_df(df_canon_list)

    categorias = {
        'GASTOS CORRIENTES': ["5-21", "5-22", "5-23", "5-24", "5-25"],
        'GASTOS DE CAPITAL': ["6-24", "6-26"],
        'SERVICIO DE LA DEUDA': ["7-28"],
    }

    ws.append(["FUENTE DE FINANCIAMIENTO RD (FONCOR - CANON Y SOBREGANON) / GENERICA DE GASTO",
               "PIA","PIM","CERTIFICADO","%","DEVENGADO","%"])

    def render_fondo(df, title):
        if df.empty:
            return 0,0,0,0
        mask = sum(categorias.values(), [])
        df_total = df[df['Codigo'].isin(mask)]
        tpia = int(df_total['PIA'].sum()); tpim = int(df_total['PIM'].sum())
        tcert = int(df_total['Certificado'].sum()); tdev = int(df_total['Devengado'].sum())
        ws.append([title, tpia, tpim, tcert, f"{(tcert/tpim)*100:.2f}%" if tpim else "0%", tdev, f"{(tdev/tpim)*100:.2f}%" if tpim else "0%"])
        estilos.estilo_tabla(ws, ws.max_row, range(1,8), estilos.font_azul_11)
        for nombre_cat, cods in categorias.items():
            subset = df[df['Codigo'].isin(cods)]
            if subset.empty:
                continue
            suma = subset[['PIA','PIM','Certificado','Devengado']].sum(numeric_only=True)
            ws.append([nombre_cat, int(suma['PIA']), int(suma['PIM']), int(suma['Certificado']),
                       f"{(suma['Certificado']/suma['PIM'])*100:.2f}%" if suma['PIM'] else "0%",
                       int(suma['Devengado']), f"{(suma['Devengado']/suma['PIM'])*100:.2f}%" if suma['PIM'] else "0%"])
            estilos.estilo_tabla(ws, ws.max_row, range(1,8), estilos.font_subtotal)
            for _, r in subset.iterrows():
                ws.append([r['Nombre'], int(r['PIA']), int(r['PIM']), int(r['Certificado']),
                           f"{(r['Certificado']/r['PIM'])*100:.2f}%" if r['PIM'] else "0%",
                           int(r['Devengado']), f"{(r['Devengado']/r['PIM'])*100:.2f}%" if r['PIM'] else "0%"])
                estilos.estilo_tabla(ws, ws.max_row, range(1,8), estilos.font_normal)
        return tpia, tpim, tcert, tdev

    fon_pia, fon_pim, fon_cert, fon_dev = render_fondo(df_foncor, "FONDO DE COMPENSACIÓN REGIONAL - FONCOR")
    can_pia, can_pim, can_cert, can_dev = render_fondo(df_canon, "CANON Y SOBREGANON, REGALÍAS, RENTA DE ADUANAS Y PARTICIPACIONES")

   # Se obtiene el total de la fila FF código "1"
    total_pia, total_pim, total_cert, total_dev = 0, 0, 0, 0
    fila_ff = extraer_fila_por_codigo_UEI(f"./downloads/{anio}/FuenteFinanciamiento/Educacion", "5",sectores)
    if fila_ff:
        row = next(iter(fila_ff.values()), {})  # toma la primera (y única) fila
        total_pia  = int(row.get('PIA', 0) or 0)
        total_pim  = int(row.get('PIM', 0) or 0)
        total_cert = int(row.get('Certificado', 0) or 0)
        total_dev  = int(row.get('Devengado', 0) or 0)
        
    # ws.append(["TOTAL - RECURSOS DETERMINADOS", fon_pia+can_pia, fon_pim+can_pim, fon_cert+can_cert,
    #            f"{((fon_cert+can_cert)/(fon_pim+can_pim))*100:.2f}%" if (fon_pim+can_pim) else "0%",
    #            fon_dev+can_dev, f"{((fon_dev+can_dev)/(fon_pim+can_pim))*100:.2f}%" if (fon_pim+can_pim) else "0%"])
    
    ws.append(["TOTAL - RECURSOS DETERMINADOS", total_pia, total_pim, total_cert,
               f"{(total_cert/total_pim)*100:.2f}%" if total_pim else "0%",
               total_dev, f"{(total_dev/total_pim)*100:.2f}%" if total_pim else "0%"])
     
    estilos.estilo_tabla(ws, ws.max_row, range(1,8), estilos.font_total, fill=estilos.fill_total)

    estilos.formato_separador_numerico(ws, 1, ws.max_row, [2,3,4,6])
    estilos.centrar_columnas(ws, 1, ws.max_row, [5,7])
    print("Hoja 26 (Educacion RD por sectores) generada.")
