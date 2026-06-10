import datetime
import sys
from pathlib import Path

from django.conf import settings


BASE_DIR = Path(settings.BASE_DIR)


def _ensure_legacy_paths():
    legacy_paths = [
        BASE_DIR / "modules" / "decorator",
        BASE_DIR / "modules" / "downloader",
        BASE_DIR / "modules" / "requester",
        BASE_DIR / "modules" / "tools",
        BASE_DIR / "modules" / "reader",
        BASE_DIR / "modules" / "exportacion" / "InformacionFinancieraExcel",
        BASE_DIR / "modules" / "exportacion" / "InformacionFinancieraPPT",
    ]
    for path in legacy_paths:
        value = str(path)
        if value not in sys.path:
            sys.path.insert(0, value)


def _today_name(extension):
    return f"{datetime.datetime.now().date()}.{extension}"


def run_downloads(anio, pliego):
    _ensure_legacy_paths()
    import downloader

    jobs = [
        downloader.pliego_ejecutora,
        downloader.GenericaGasto,
        downloader.FuenteFinanciamiento,
        downloader.FuenteFinanciamientoRO,
        downloader.FuenteFinanciamientoRD,
        downloader.FuenteFinanciamientoRDCanon,
        downloader.FuenteFinanciamientoRDFoncor,
        downloader.FuenteFinanciamientoCategoriaPresupuestal,
        downloader.GenericaGastoRegionLima,
        downloader.FuenteFinanciamientoRegionLima,
        downloader.FuenteFinanciamientoRORegionLima,
        downloader.FuenteFinanciamientoRDRegionLima,
        downloader.FuenteFinanciamientoRDCanonRegionLima,
        downloader.FuenteFinanciamientoRDFoncorRegionLima,
        downloader.GenericaGastoLimaSur,
        downloader.FuenteFinanciamientoLimaSur,
        downloader.FuenteFinanciamientoROLimaSur,
        downloader.FuenteFinanciamientoRDLimaSur,
        downloader.FuenteFinanciamientoRDCanonLimaSur,
        downloader.FuenteFinanciamientoRDFoncorLimaSur,
        downloader.GenericaGastoAgricultura,
        downloader.FuenteFinanciamientoAgricultura,
        downloader.FuenteFinanciamientoROAgricultura,
        downloader.FuenteFinanciamientoRDAgricultura,
        downloader.FuenteFinanciamientoRDCanonAgricultura,
        downloader.FuenteFinanciamientoRDFoncorAgricultura,
        downloader.GenericaGastoEducacion,
        downloader.FuenteFinanciamientoEducacion,
        downloader.FuenteFinanciamientoROEducacion,
        downloader.FuenteFinanciamientoRDEducacion,
        downloader.FuenteFinanciamientoRDCanonEducacion,
        downloader.FuenteFinanciamientoRDFoncorEducacion,
        downloader.GenericaGastoSalud,
        downloader.FuenteFinanciamientoSalud,
        downloader.FuenteFinanciamientoROSalud,
        downloader.FuenteFinanciamientoRDSalud,
        downloader.FuenteFinanciamientoRDCanonSalud,
        downloader.FuenteFinanciamientoRDFoncorSalud,
        downloader.GenericaGastoInversion,
        downloader.FuenteFinanciamientoInversion,
        downloader.FuenteFinanciamientoROInversion,
        downloader.FuenteFinanciamientoRDInversion,
        downloader.FuenteFinanciamientoRDCanonInversion,
        downloader.FuenteFinanciamientoRDFoncorInversion,
        downloader.ProyectosDeInversionRO,
    ]
    if hasattr(downloader, "ProyectosDeInversion"):
        jobs.append(downloader.ProyectosDeInversion)

    for job in jobs:
        job(anio, pliego)


def generate_excel(anio):
    _ensure_legacy_paths()
    import createExcel

    output_path = BASE_DIR / "exports" / str(anio) / _today_name("xlsx")
    createExcel.create_excel(anio=anio, output_file=str(output_path))
    return output_path


def generate_ppt(anio):
    _ensure_legacy_paths()
    import crearPPT

    output_path = BASE_DIR / "exports" / str(anio) / _today_name("pptx")
    crearPPT.create_ppt(anio=anio, salida_path=str(output_path))
    return output_path


def latest_report(anio, extension):
    directory = BASE_DIR / "exports" / str(anio)
    if not directory.exists():
        return None
    candidates = list(directory.glob(f"*.{extension}"))
    if not candidates:
        return None
    return max(candidates, key=lambda path: path.stat().st_mtime)
