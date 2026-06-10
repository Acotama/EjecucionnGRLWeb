import pandas as pd

def cargar_df_html(path_html: str = "reporte.html"):
    """Lee la primera tabla de un HTML a DataFrame y normaliza columnas básicas."""
    tablas = pd.read_html(path_html)
    df = tablas[0]
    df.columns = [str(c).strip() for c in df.columns]
    if "Devengado" in df.columns:
        df["Devengado"] = pd.to_numeric(df["Devengado"], errors="coerce").fillna(0)
    return df


def cargar_excel(path_xlsx: str, sheets: list | None = None) -> dict:
    """
    Carga un Excel con varias hojas y devuelve un dict {nombre_hoja: DataFrame}.
    - Si 'sheets' es None, carga todas las hojas.
    - Normaliza encabezados y, si existe, convierte 'Devengado' a numérico.
    """
    if sheets is None:
        raw = pd.read_excel(path_xlsx, sheet_name=None)
    else:
        raw = pd.read_excel(path_xlsx, sheet_name=sheets)
        if not isinstance(raw, dict):
            raw = {sheets[0] if sheets else "Hoja1": raw}

    out: dict[str, pd.DataFrame] = {}
    for name, df in raw.items():
        df = df.copy()
        df.columns = [str(c).strip() for c in df.columns]
        if "Devengado" in df.columns:
            df["Devengado"] = pd.to_numeric(df["Devengado"], errors="coerce").fillna(0)
        out[name] = df
    return out

