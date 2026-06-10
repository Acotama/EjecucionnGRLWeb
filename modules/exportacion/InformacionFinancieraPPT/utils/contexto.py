import datetime

FECHA: str | None = None


def set_fecha(value: str) -> None:
    global FECHA
    FECHA = value


def get_fecha(default: str | None = None) -> str | None:
    return FECHA or default


_MESES = [
    "enero", "febrero", "marzo", "abril", "mayo", "junio",
    "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre",
]


def fecha_larga(fecha: datetime.date | None = None, prefijo: str = "Al ") -> str:
    """
    Devuelve una fecha con el formato: 'Al 31 de octubre del 2025'.
    Si no se pasa fecha, usa la fecha actual.
    """
    d = fecha or datetime.date.today()
    mes = _MESES[d.month - 1]
    return f"{prefijo}{d.day} de {mes} del {d.year}"


def set_fecha_hoy_larga(prefijo: str = "Al ") -> None:
    """Fija FECHA con la fecha de hoy en formato largo español."""
    set_fecha(fecha_larga(prefijo=prefijo))


def set_fecha_ayer_larga(prefijo: str = "Al ") -> None:
    """Fija FECHA con la fecha de ayer en formato largo español."""
    ayer = datetime.date.today() - datetime.timedelta(days=1)
    set_fecha(fecha_larga(ayer, prefijo=prefijo))
