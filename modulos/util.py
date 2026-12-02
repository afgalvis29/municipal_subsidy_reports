import re
from pathlib import Path

from .fechas import MESES, mes_menos


def ruta_libre(ruta):
    """Si ya existe, nombre_2, nombre_3... (nunca se pisa nada)."""
    ruta, n, nueva = Path(ruta), 2, Path(ruta)
    while nueva.exists():
        nueva = ruta.with_name(f"{ruta.stem}_{n}{ruta.suffix}")
        n += 1
    return nueva


def carpetas_mes(base):
    return sorted([c for c in Path(base).iterdir() if c.is_dir() and re.fullmatch(r"\d{4}", c.name)],
                  key=lambda c: c.name)


def periodo_de_carpeta(nombre, rezago):
    """'2607' -> servicio (2026, 7), emisión (2026, 9)"""
    servicio = (2000 + int(nombre[:2]), int(nombre[2:]))
    emision = mes_menos(*servicio, -rezago)
    return servicio, emision


def texto_mes(anio, mes):
    return f"{MESES[mes - 1]} {anio}"


def estratos_subsidiados(filas_b):
    """Estratos residenciales con subsidio (valor negativo): para la observación de la factura."""
    return sorted({int(e) for c, e, _, _, _, s in filas_b if c == "RESIDENCIAL" and s < 0
                   and isinstance(e, (int, float))})


def lista_y(nums):
    nums = [str(n) for n in nums]
    return nums[0] if len(nums) == 1 else ", ".join(nums[:-1]) + " Y " + nums[-1]
