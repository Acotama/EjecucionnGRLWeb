import os
import sys
import re
import datetime
from importlib import import_module
from pathlib import Path
from pptx import Presentation

# Base dir and project root
BASE_DIR = os.path.dirname(__file__)
if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)
PROJECT_ROOT = os.path.dirname(os.path.dirname(os.path.dirname(BASE_DIR)))

from utils.datos import cargar_excel
from utils.contexto import set_fecha_ayer_larga


def _latest_excel_in_exports(year: int | None = None) -> str:
    y = str(year or datetime.datetime.now().year)
    dir1 = os.path.join(PROJECT_ROOT, "exports", y)
    exports_dir = dir1
    if not os.path.isdir(exports_dir):
        raise FileNotFoundError(f"No existe el directorio de exportacion: {exports_dir}")
    candidates = [
        os.path.join(exports_dir, f)
        for f in os.listdir(exports_dir)
        if f.lower().endswith((".xlsx", ".xlsm"))
    ]
    if not candidates:
        raise FileNotFoundError(f"No se encontraron archivos Excel en {exports_dir}")
    return max(candidates, key=os.path.getmtime)


def _resolve_plantilla_path(plantilla_path: str | None, year: int | None) -> str:
    if plantilla_path and os.path.exists(plantilla_path):
        return plantilla_path
    y = str(year or datetime.datetime.now().year)
    candidates = [
        os.path.join(PROJECT_ROOT, "exports", y, "plantilla", "plantilla.pptx"),
        os.path.join(PROJECT_ROOT, "exports", y, "plantilla.pptx"),
        os.path.join(BASE_DIR, "plantilla.pptx"),
        os.path.join(BASE_DIR, "Plantilla.pptx"),
    ]
    for p in candidates:
        if os.path.exists(p):
            return p
    raise FileNotFoundError("No se encontro la plantilla en rutas conocidas")


def load_slide_runners() -> list:
    """Discover run_from_df in diapositivas/diapositivaN.py ordered by N."""
    dir_path = Path(BASE_DIR) / "diapositivas"
    patt = re.compile(r"diapositiva(\d+)$")
    runners: list[tuple[int, callable]] = []
    for p in dir_path.glob("diapositiva*.py"):
        m = patt.match(p.stem)
        if not m:
            continue
        n = int(m.group(1))
        mod = import_module(f"diapositivas.{p.stem}")
        fn = getattr(mod, "run_from_df", None)
        if callable(fn):
            runners.append((n, fn))
    runners.sort(key=lambda t: t[0])
    return [fn for _, fn in runners]


# Default mapping of Excel sheet names (from createExcel.py)
DEFAULT_SHEETS_MAP = [
    "Pliego 463",
    "463 Generica",
    "463 Fuente",
    "463 Fuente RO",
    "463 Fuente RD F-C",
    "463 Categoria",
    "463 Categoria",
    "1027 Generica",
    "1027 Fuente",
    "1027 Fuente RO",
    "1027 Fuente RD F-C",
    "1228 Generica",
    "1228 Fuente",
    "1228 Fuente RO",
    "1228 Fuente RD F-C",
    "1325 Generica",
    "1325 Fuente",
    "1325 Fuente RO",
    "1325 Fuente RD F-C",
    "UE Educacion",
    "Educacion Generica",
    "Educacion Fuente",
    "Educacion Fuente RO",
    "Educacion Fuente RD F-C",
    "UE Salud",
    "Salud Generica",
    "Salud Fuente",
    "Salud Fuente RO",
    "Salud Fuente RD F-C",
    "Inversion por Sector",
    "Inversion por Gerencia",
    "Inversion por Provincia",
]


def resolve_sheet_names(sheets: dict, sheets_map: dict | list | None, count: int) -> list:
    names = list(sheets.keys())
    result: list[str | None] = []
    if isinstance(sheets_map, dict):
        for i in range(count):
            result.append(sheets_map.get(i, names[i] if i < len(names) else None))
    elif isinstance(sheets_map, list):
        for i in range(count):
            result.append(sheets_map[i] if i < len(sheets_map) else (names[i] if i < len(names) else None))
    else:
        for i in range(count):
            result.append(names[i] if i < len(names) else None)
    return result


def create_ppt(
    plantilla_path: str | None = None,
    salida_path: str | None = None,
    excel_path: str | None = None,
    sheets_map: dict | list | None = None,
    anio: int | None = None,
):
    if excel_path is None:
        excel_path = _latest_excel_in_exports(year=anio)

    plantilla_path = _resolve_plantilla_path(plantilla_path, anio)

    fecha = datetime.datetime.now().date()
    anio = anio or datetime.datetime.now().year
    
    salida_path = salida_path or os.path.join(PROJECT_ROOT, "exports", str(anio), f"{fecha}.pptx")
    os.makedirs(os.path.dirname(salida_path), exist_ok=True)

    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"No se encuentra el Excel: {excel_path}")
    if not os.path.exists(plantilla_path):
        raise FileNotFoundError(f"No se encuentra la plantilla: {plantilla_path}")

    prs = Presentation(plantilla_path)
    set_fecha_ayer_larga()

    sheets = cargar_excel(excel_path)
    runners = load_slide_runners()
    if not runners:
        raise RuntimeError("No se encontraron runners en la carpeta 'diapositivas'.")

    if sheets_map is None:
        sheets_map = DEFAULT_SHEETS_MAP
    sheet_names = resolve_sheet_names(sheets, sheets_map, len(runners))

    start_index = 2
    for idx, (runner, sheet_name) in enumerate(zip(runners, sheet_names), start=start_index):
        df = sheets.get(sheet_name) if sheet_name else None
        if df is None:
            raise ValueError(f"No hay DataFrame para la diapositiva {idx - start_index + 1} (hoja='{sheet_name}').")
        print(f"Procesando diapositiva {idx - start_index + 1} con hoja '{sheet_name}'...")
        runner(prs, df, slide_index=idx)

    prs.save(salida_path)
    print("OK. PowerPoint generado con estilos conservados:", salida_path)

