import os
import pandas as pd
from openpyxl.styles import Font, PatternFill, Alignment


def process_hoja1(ws, anio):
    """ Procesa los datos de la hoja 1 con formato personalizado y agrega un TOTAL. """

    # Ruta al directorio
    directory = f"./downloads/{anio}/Pliego_Ejecutora"
    files = [os.path.join(directory, f) for f in os.listdir(directory) if f.endswith(".html")]
    if not files:
        print(f"No se encontró archivo en {directory}")
        return
    latest_file = max(files, key=os.path.getctime)

    # Leer tabla con clase "Data"
    df_list = pd.read_html(latest_file, attrs={'class': 'Data'})
    if not df_list:
        print("No se encontraron tablas con clase 'Data'.")
        return
    df = df_list[0].iloc[:, [0, 1, 2]]
    df.columns = ['Unidad Ejecutora', 'PIA', 'PIM']
    df = df.copy()
    df[['PIA', 'PIM']] = (
        df[['PIA', 'PIM']].astype(str).replace(',', '', regex=True).astype(float)
    )

    # Definir grupos y órdenes
    pref = df['Unidad Ejecutora'].str.strip().str[:3]
    order_primary = ['001', '100', '002']
    order_salud = [f"{i:03d}" for i in range(400, 409)]  # 400..408
    order_educacion = ['301', '302', '303', '304', '305', '306', '307', '308', '309', '300']  # 300 al final

    # Subconjuntos
    df_salud = df[pref.isin(order_salud)].copy()
    df_educacion = df[pref.isin(order_educacion)].copy()

    # Totales para separadores
    total_salud = df_salud[['PIA', 'PIM']].sum().to_dict()
    total_educacion = df_educacion[['PIA', 'PIM']].sum().to_dict()

    # Orden específico por bloques (sin tocar estilos)
    # Primarios 001 -> 100 -> 002
    _pos_primary = {k: i for i, k in enumerate(order_primary)}
    df_primary = df[pref.isin(order_primary)].copy()
    df_primary['_k'] = df_primary['Unidad Ejecutora'].str[:3].map(_pos_primary)
    df_primary = df_primary.sort_values(['_k', 'Unidad Ejecutora']).drop(columns=['_k'])

    # Salud 400..408 ascendente
    df_salud = df_salud.sort_values('Unidad Ejecutora')

    # Educación con 300 al final
    _pos_edu = {k: i for i, k in enumerate(order_educacion)}
    df_educacion['_k'] = df_educacion['Unidad Ejecutora'].str[:3].map(_pos_edu)
    df_educacion = df_educacion.sort_values(['_k', 'Unidad Ejecutora']).drop(columns=['_k'])

    # Construir DataFrame final con separadores y totales
    df_ordered = pd.concat([
        df_primary,
        pd.DataFrame([{'Unidad Ejecutora': 'SALUD', 'PIA': total_salud['PIA'], 'PIM': total_salud['PIM']}]),
        df_salud,
        pd.DataFrame([{'Unidad Ejecutora': 'EDUCACIÓN', 'PIA': total_educacion['PIA'], 'PIM': total_educacion['PIM']}]),
        df_educacion
    ], ignore_index=True)

    # === ESTILOS === (se mantienen sin cambios)
    font_normal = Font(size=9)
    font_negrita_rojo = Font(size=10, bold=True, color="FF0000")
    font_total_blanco = Font(size=10.5, bold=True, color="FFFFFF")
    fill_total_rojo = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")

    # Agregar encabezados
    ws.append(["UNIDADES EJECUTORAS", "PIA", "PIM"])
    for col in range(1, 4):
        ws.cell(row=1, column=col).font = font_normal

    # Agregar datos con estilo
    for idx, row in enumerate(df_ordered.itertuples(index=False), start=2):
        unidad = row[0]
        ws.append([unidad, row[1], row[2]])

        for col in range(1, 4):
            cell = ws.cell(row=idx, column=col)

            # Formato de texto
            if unidad in ['SALUD', 'EDUCACIÓN']:
                cell.font = font_negrita_rojo
            else:
                cell.font = font_normal

            # Formato numérico en PIA y PIM
            if col in [2, 3] and isinstance(cell.value, (int, float)):
                cell.number_format = '#,##0'  # separador de miles sin decimales
                cell.alignment = Alignment(horizontal="right")

    # === AGREGAR TOTAL GENERAL (excluyendo subtotales) ===
    df_totales = df_ordered[~df_ordered['Unidad Ejecutora'].isin(['SALUD', 'EDUCACIÓN'])]
    total_pia = df_totales['PIA'].sum()
    total_pim = df_totales['PIM'].sum()

    ws.append(["TOTAL", total_pia, total_pim])
    row_idx = ws.max_row
    for col in range(1, 4):
        cell = ws.cell(row=row_idx, column=col)
        cell.font = font_total_blanco
        cell.fill = fill_total_rojo
        if col in [2, 3]:
            cell.number_format = '#,##0'
            cell.alignment = Alignment(horizontal="right")

    print(f"Hoja 1 procesada con datos de {latest_file}")

