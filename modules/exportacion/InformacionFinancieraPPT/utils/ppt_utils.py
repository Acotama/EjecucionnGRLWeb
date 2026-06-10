from pptx import Presentation
import pandas as pd

def _replace_in_paragraph_preserve_style(p, mapping: dict):
    """Reemplaza marcadores en un párrafo.
    Si un marcador está dividido en varios runs, concatena el texto,
    realiza los reemplazos y escribe el resultado en el primer run,
    limpiando los restantes para preservar estilos base del primer run.
    """
    # Concatenar texto de todos los runs
    full_text = "".join(run.text for run in p.runs) if p.runs else p.text
    if not full_text:
        return
    new_text = full_text
    for k, v in mapping.items():
        if k in new_text:
            new_text = new_text.replace(k, str(v))

    # Si no cambió nada, salir
    if new_text == full_text:
        return

    # Escribir en el primer run, vaciar los demás, preservando estilo
    if p.runs:
        p.runs[0].text = new_text
        for r in p.runs[1:]:
            r.text = ""
    else:
        p.text = new_text

def replace_markers_in_shape(shape, mapping: dict):
    if not getattr(shape, "has_text_frame", False):
        return
    tf = shape.text_frame
    for p in tf.paragraphs:
        _replace_in_paragraph_preserve_style(p, mapping)

def replace_markers_in_slide(slide, mapping: dict):
    for shp in slide.shapes:
        replace_markers_in_shape(shp, mapping)

def set_cell_text_preserve_style(cell, value, clear_extra_runs: bool = True):
    """
    Escribe texto en una celda preservando el estilo.
    - Nunca usa p0.text ni cell.text (para no resetear runs/estilos).
    - Si hay runs, escribe en el primero y opcionalmente limpia los demás.
    - Si no hay runs, crea uno nuevo en el primer párrafo.
    """
    tf = cell.text_frame
    # Asegura al menos un párrafo y un run sin alterar estilos del párrafo
    if not tf.paragraphs:
        p = tf.add_paragraph()
        r = p.add_run()
        r.text = str(value)
        return

    p0 = tf.paragraphs[0]
    if p0.runs:
        r0 = p0.runs[0]
        r0.text = str(value)
        if clear_extra_runs:
            for r in p0.runs[1:]:
                r.text = ""
        return

    # Sin runs en el párrafo: crear uno nuevo y escribir
    r = p0.add_run()
    r.text = str(value)

# Versiones "safe" que evitan p.text para no perder estilos
def _replace_in_paragraph_preserve_style_safe(p, mapping: dict):
    full_text = "".join(run.text for run in p.runs) if p.runs else p.text
    if not full_text:
        return
    new_text = full_text
    for k, v in mapping.items():
        if k in new_text:
            new_text = new_text.replace(k, str(v))
    if new_text == full_text:
        return
    if p.runs:
        p.runs[0].text = new_text
        for r in p.runs[1:]:
            r.text = ""
    else:
        try:
            p.text = ""
        except Exception:
            pass
        run = p.add_run()
        run.text = new_text

def replace_markers_in_shape_safe(shape, mapping: dict):
    if not getattr(shape, "has_text_frame", False):
        return
    tf = shape.text_frame
    for p in tf.paragraphs:
        _replace_in_paragraph_preserve_style_safe(p, mapping)

def replace_markers_in_slide_safe(slide, mapping: dict):
    for shp in slide.shapes:
        replace_markers_in_shape_safe(shp, mapping)

# Modo ESTRICTO: no crear ni eliminar runs; distribuir texto sobre runs existentes
def _distribute_text_over_existing_runs(paragraph, new_text: str):
    runs = list(paragraph.runs)
    if not runs:
        return False  # no se escribe para no alterar estilos
    new_text = str(new_text)
    # Longitudes actuales de los runs
    lengths = [len(r.text or "") for r in runs]
    total_len = sum(lengths)
    if total_len == 0:
        # Si todos estaban vacíos, reparte todo en el primer run sin crear ni borrar
        runs[0].text = new_text
        for r in runs[1:]:
            r.text = ""
        return True
    pos = 0
    for i, r in enumerate(runs):
        seg_len = lengths[i]
        if i == len(runs) - 1:
            # Último run: lleva el resto
            r.text = new_text[pos:]
        else:
            r.text = new_text[pos:pos + seg_len]
            pos += seg_len
    return True

def set_cell_text_keep_runs(cell, value) -> bool:
    """
    Escribe texto en la celda SIN crear ni eliminar runs.
    - Si la celda no tiene párrafos o el primero no tiene runs, no escribe (devuelve False).
    - Si tiene runs, distribuye el texto entre los runs existentes preservando sus estilos.
    """
    tf = cell.text_frame
    if not tf.paragraphs:
        return False
    p0 = tf.paragraphs[0]
    return _distribute_text_over_existing_runs(p0, str(value))

def replace_markers_in_slide_keep_runs(slide, mapping: dict):
    for shp in slide.shapes:
        if not getattr(shp, "has_text_frame", False):
            continue
        tf = shp.text_frame
        for p in tf.paragraphs:
            # Aplicar reemplazos sobre texto concatenado
            original = "".join(run.text for run in p.runs) if p.runs else p.text
            if not original:
                continue
            new_text = original
            for k, v in mapping.items():
                if k in new_text:
                    new_text = new_text.replace(k, str(v))
            if new_text == original:
                continue
            # Escribir sin crear ni eliminar runs
            _distribute_text_over_existing_runs(p, new_text)

# === Reemplazo de etiquetas en la DIAPOSITIVA 1 (solo texto) ===
def _build_mapping_from_data(data) -> dict:
    """
    Acepta data en varios formatos y devuelve un mapping {'{{CLAVE}}': valor}:
    - dict: { 'PIA': 123, 'PIM': 456, 'FECHA': '01/11/2025' }
    - lista de tuplas: [('PIA', 123), ('PIM', 456)]
    - lista de dicts: [{'clave': 'PIA', 'valor': 123}, ...]
    """
    mapping = {}
    if isinstance(data, dict):
        items = list(data.items())
    elif isinstance(data, list):
        items = []
        for it in data:
            if isinstance(it, tuple) and len(it) == 2:
                items.append(it)
            elif isinstance(it, dict) and 'clave' in it and 'valor' in it:
                items.append((it['clave'], it['valor']))
    else:
        items = []

    for k, v in items:
        mapping[f"{{{{{k}}}}}"] = str(v)
    return mapping

def millones_str(value, usar_punto=False, redondear=False) -> str:
    """
    Convierte 'value' a millones (entero) y lo formatea con separador de miles.
    - redondear=False usa piso (floor). redondear=True usa round.
    - usar_punto=True devuelve '2.105' en vez de '2,105'.
    """
    val = pd.to_numeric(value, errors="coerce")
    if pd.isna(val):
        millones = 0
    else:
        millones = int(round(val / 1_000_000)) if redondear else int(val // 1_000_000)
    s = f"{millones:,}"
    return s.replace(",", ".") if usar_punto else s

def millones_str_df(df, row=-1, col=1, usar_punto=False, redondear=False) -> str:
    """
    Toma df.iloc[row, col], lo pasa a millones y lo formatea.
    """
    return millones_str(df.iloc[row, col], usar_punto=usar_punto, redondear=redondear)

# === Relleno de tablas en diapositivas ===
def render_table(
    prs, 
    df, 
    table_name, 
    slide_index, 
    start_col: int = 1, 
    start_row: int = 1, 
    df_col_start: int = 1,
    df_row_start: int = 0,
    max_cols: int | None = None, 
    end_rows: int | None = None,
    max_rows: int | None = None,
    ):
    
    """
    Llena una tabla nombrada dentro de la diapositiva indicada.
    - table_name: nombre del shape de la tabla en la plantilla (panel Selección)
    - slide_index: índice de diapositiva (por defecto 1)
    - start_col: columna inicial en la tabla (por defecto 1)
    - start_row: fila inicial en la tabla (por defecto 1)
    - max_cols: tope de columnas de datos a escribir (opcional)
    - max_rows: tope de filas a escribir desde el DataFrame (opcional, preferido)
    - end_rows: alias de max_rows para compatibilidad
    - df_col_start: índice de la columna inicial del DataFrame (por defecto 1)
    - df_row_start: índice de la fila inicial del DataFrame desde la cual leer datos (por defecto 0)
    
    """
    slide = prs.slides[slide_index]
    print(f"[D1] Diapositiva {slide_index}: buscando tabla '{table_name}'...")
    target = None
    for shp in slide.shapes:
        if getattr(shp, "name", None) == table_name and getattr(shp, "has_table", False):
            target = shp.table
            break
    if target is None:
        disponibles = [shp.name for shp in slide.shapes if getattr(shp, "has_table", False)]
        print(f"[D1] Tabla no encontrada. Tablas disponibles: {disponibles}")
        raise ValueError(
            f"No se encontró una tabla llamada '{table_name}' en la diapositiva {slide_index}"
        )
    else:
        print(f"[D1] Tabla '{table_name}' encontrada: cols={len(target.columns)}, rows={len(target.rows)}")

    # Fila inicial parametrizada vía start_row

    # Columna inicial del DataFrame parametrizada vía df_col_start

    # Limitar por capacidad real de la tabla/df y respetar límites opcionales
    base_max_cols = min(len(df.columns) - df_col_start, len(target.columns) - start_col)
    
    if max_cols is not None:
        max_cols = max(0, min(int(max_cols), base_max_cols))
    else:
        max_cols = base_max_cols

    # Capacidad de filas: desde df_row_start y respetando capacidad de la tabla
    rows_to_write = min(len(df) - df_row_start, len(target.rows) - start_row)
    
    _rows_cap = max_rows if max_rows is not None else end_rows
    if _rows_cap is not None:
        rows_to_write = max(0, min(rows_to_write, int(_rows_cap)))
    if max_cols <= 0 or rows_to_write <= 0:
        return  # nada que escribir o sin espacio en tabla

    def _fmt_miles_sin_decimales(v):
        try:
            n = int(round(float(v)))
            # Formatear con separador de miles y forzar '.' como separador
            return f"{n:,}".replace(",", ".")
        except Exception:
            return v

    for i in range(rows_to_write):
        for j in range(max_cols):
            val = df.iloc[df_row_start + i, df_col_start + j]
            val = _fmt_miles_sin_decimales(val)
            cell = target.cell(start_row + i, start_col + j)
            # 1) Modo estricto: no crea ni elimina runs (no toca estilos)
            ok = set_cell_text_keep_runs(cell, val)
            # 2) Fallback: si la celda no tenía runs, escribe sin alterar formato del párrafo/celda
            if not ok:
                set_cell_text_preserve_style(cell, val, clear_extra_runs=False)
                
# === Relleno de texto en diapositivas ===
def render_text(prs, data, slide_index):
    """
    Reemplaza etiquetas como {{PIA}}, {{PIM}}, {{FECHA}} en la diapositiva indicada.
    - data: dict o lista de pares (clave, valor).
    - slide_index: índice de diapositiva (0 por defecto).
    """
    mapping = _build_mapping_from_data(data)
    slide = prs.slides[slide_index]
    replace_markers_in_slide_keep_runs(slide, mapping)
