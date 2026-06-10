from collections import defaultdict

import requests

from modules.exportacion.InformacionFinancieraExcel import estilos_excel_cp as estilos


API_URL = "https://inversiones.regionlima.gob.pe/api/exportar-proyectos"
SECTOR_ORDER = [
    "TRANSPORTE",
    "EDUCACION",
    "AGROPECUARIA",
    "SANEAMIENTO",
    "OTROS SECTORES",
    "SALUD",
    "ORDEN PUBLICO Y SEGURIDAD",
    "SIN DATOS",
]


def _to_float(value):
    if value is None:
        return 0.0
    text = str(value).strip().replace(",", "")
    if not text:
        return 0.0
    try:
        return float(text)
    except ValueError:
        return 0.0


def _load_proyectos_api(anio):
    resp = requests.get(
        API_URL,
        params={"anio": anio},
        headers={"Accept": "application/json"},
        timeout=60,
    )
    resp.raise_for_status()
    payload = resp.json()
    return payload.get("gob_reg", [])


def _normalize_sector(value):
    sector = (value or "").strip().upper()
    if not sector:
        return "SIN DATOS"
    if sector in {"EDUCACION", "EDUCACIÓN"}:
        return "EDUCACION"
    if sector in {"TRANSPORTE", "AGROPECUARIA", "SANEAMIENTO", "SALUD"}:
        return sector
    if sector in {"ORDEN PUBLICO Y SEGURIDAD", "ORDEN PÚBLICO Y SEGURIDAD"}:
        return "ORDEN PUBLICO Y SEGURIDAD"
    return "OTROS SECTORES"


def _group_records(records, key, normalizer=None, order=None):
    grouped = defaultdict(lambda: {
        "PIA": 0.0,
        "PIM": 0.0,
        "Certificacion": 0.0,
        "Devengado": 0.0,
        "Cantidad": 0,
    })

    for item in records:
        group_name = normalizer(item.get(key)) if normalizer else (item.get(key) or "").strip() or "SIN DATOS"
        row = grouped[group_name]
        row["PIA"] += _to_float(item.get("pia_dia"))
        row["PIM"] += _to_float(item.get("pim_dia"))
        row["Certificacion"] += _to_float(item.get("certificacion_dia"))
        row["Devengado"] += _to_float(item.get("dev_dia"))
        row["Cantidad"] += 1

    if order:
        order_map = {name: index for index, name in enumerate(order)}
        return sorted(grouped.items(), key=lambda item: order_map.get(item[0], len(order_map)))
    return sorted(grouped.items(), key=lambda item: item[1]["PIM"], reverse=True)


def _write_grouped_sheet(ws, anio, group_key, group_title, sheet_label, normalizer=None, order=None):
    records = _load_proyectos_api(anio)

    ws.append([
        group_title,
        "CANTIDAD",
        "PIA",
        "PIM",
        "CERTIFICACION",
        "% CERTIFICACION",
        "DEVENGADO",
        "% DEVENGADO",
    ])
    estilos.estilo_tabla(ws, 1, range(1, 9), estilos.font_total, fill=estilos.fill_total)

    total_count = 0
    total_pia = 0.0
    total_pim = 0.0
    total_certificacion = 0.0
    total_devengado = 0.0

    for group_name, values in _group_records(records, group_key, normalizer=normalizer, order=order):
        porcentaje_certificacion = values["Certificacion"] / values["PIM"] if values["PIM"] else 0
        porcentaje_devengado = values["Devengado"] / values["PIM"] if values["PIM"] else 0

        ws.append([
            group_name,
            values["Cantidad"],
            values["PIA"],
            values["PIM"],
            values["Certificacion"],
            porcentaje_certificacion,
            values["Devengado"],
            porcentaje_devengado,
        ])

        total_count += values["Cantidad"]
        total_pia += values["PIA"]
        total_pim += values["PIM"]
        total_certificacion += values["Certificacion"]
        total_devengado += values["Devengado"]

    total_porcentaje_certificacion = total_certificacion / total_pim if total_pim else 0
    total_porcentaje_devengado = total_devengado / total_pim if total_pim else 0
    ws.append([
        "TOTAL",
        total_count,
        total_pia,
        total_pim,
        total_certificacion,
        total_porcentaje_certificacion,
        total_devengado,
        total_porcentaje_devengado,
    ])

    for row in range(2, ws.max_row + 1):
        value = ws.cell(row=row, column=1).value
        if value == "TOTAL":
            estilos.estilo_tabla(ws, row, range(1, 9), estilos.font_total, fill=estilos.fill_total)
        else:
            estilos.estilo_tabla(ws, row, range(1, 9), estilos.font_normal_ff)

    estilos.formato_separador_numerico(ws, 1, ws.max_row, [2, 3, 4, 5, 7])
    estilos.centrar_columnas(ws, 1, ws.max_row, [2, 6, 8])
    for row in range(2, ws.max_row + 1):
        ws.cell(row=row, column=6).number_format = "0.00%"
        ws.cell(row=row, column=8).number_format = "0.00%"

    print(f"{sheet_label} generada con {len(records)} proyectos.")


def process_hoja35(ws, anio):
    _write_grouped_sheet(
        ws,
        anio,
        "sector",
        "SECTOR",
        "Hoja 35 por sector",
        normalizer=_normalize_sector,
        order=SECTOR_ORDER,
    )


def process_hoja36(ws, anio):
    _write_grouped_sheet(ws, anio, "nom_prov", "PROVINCIA", "Hoja 36 por provincia")


def process_hoja37(ws, anio):
    _write_grouped_sheet(ws, anio, "ger_direc", "GERENCIA", "Hoja 37 por gerencia")
