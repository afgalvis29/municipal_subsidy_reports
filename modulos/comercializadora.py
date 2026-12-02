"""Lee el REPORTE FACTURACION la Empresa de Comercializadora y arma las filas del reporte por conceptos."""
import re
from collections import Counter
from pathlib import Path

from openpyxl import load_workbook

from .fechas import aamm, mes_menos

COLUMNAS = ["FECHA_CORTE", "MUNCIPIO", "IDU", "NOMBRE", "DIRECCION", "D_CLASE_SERVICIO", "ESTRATO", "COSTO FIJO",
            "COSTO VARIABLE ", "COSTO APROVECHAMIENTO", "VR FACT TARIFA PLENA", "VALOR SUB CONTRIBUCIÓN",
            "VR TOTAL FACT"]          # iguales a la plantilla (incluido "MUNCIPIO" y el espacio de "COSTO VARIABLE ")


def archivo_mas_reciente(carpeta):
    """El .xlsx más reciente de la carpeta comercializadora (por fecha de modificación; ignora los temporales ~$)."""
    archivos = [a for a in Path(carpeta).glob("*.xls*") if not a.name.startswith("~$")]
    if not archivos:
        raise RuntimeError(f"No hay ningún Excel en {carpeta}")
    return max(archivos, key=lambda a: a.stat().st_mtime)


def periodo(ws):
    """'DESDE 01-09-2026 HASTA 30-09-2026 ...' (fila 4) -> (2026, 9)"""
    for fila in ws.iter_rows(min_row=1, max_row=6, max_col=1, values_only=True):
        m = re.search(r"DESDE\s+\d{1,2}-(\d{1,2})-(\d{4})", str(fila[0] or ""))
        if m:
            return int(m.group(2)), int(m.group(1))
    raise RuntimeError(f"No encontré el periodo 'DESDE dd-mm-aaaa' en la hoja {ws.title}")


def leer(ruta, municipios, cfg):
    """-> {municipio: {"emision": (2026, 9), "filas": [...], "encabezados": [...], "crudas": [...]}}"""
    wb = load_workbook(ruta, read_only=True, data_only=True)
    out = {}
    for m in municipios:
        hoja = next((h for h in wb.sheetnames if h.strip().upper() == m), None)
        if not hoja:
            raise RuntimeError(f"El reporte de Comercializadora no tiene la hoja {m} (tiene: {', '.join(wb.sheetnames)})")
        ws = wb[hoja]
        emision = periodo(ws)
        filas = list(ws.iter_rows(values_only=True))
        i_enc = next(i for i, f in enumerate(filas[:15]) if f and f[0] == "CODIGO")
        enc = [str(x).strip() if x is not None else "" for x in filas[i_enc]]
        datos = [dict(zip(enc, f)) for f in filas[i_enc + 1:] if f and f[0] not in (None, "")]
        faltan = [c for c in ["CODIGO", "NOMBRE", "DIR_FISICA", "ASEO_CLS", "ASEO_NIVEL", cfg.CPTO_COSTO_FIJO,
                              cfg.CPTO_COSTO_VARIABLE] + cfg.CPTOS_SUB_CONTRIBUCION if c not in enc]
        if faltan:
            raise RuntimeError(f"Al reporte de Comercializadora ({m}) le faltan columnas: {', '.join(faltan)}")
        out[m] = {"emision": emision, "encabezados": enc, "crudas": datos}
    wb.close()
    return out


def num(v):
    try:
        return float(v or 0)
    except (TypeError, ValueError):
        return 0.0


def entero(v):
    v = num(v)
    return int(v) if v == int(v) else v


def construir(crudas, municipio, fecha_corte, cfg):
    """Filas del reporte por conceptos + lista de validaciones (lo raro que una persona debe mirar)."""
    filas, alertas = [], []
    for r in crudas:
        cls = str(r.get("ASEO_CLS") or "").strip().upper()
        clase = cfg.CLASES.get(cls, cls)
        estrato = r.get("ASEO_NIVEL")
        cf, cv = entero(r[cfg.CPTO_COSTO_FIJO]), entero(r[cfg.CPTO_COSTO_VARIABLE])
        sub = entero(sum(num(r[c]) for c in cfg.CPTOS_SUB_CONTRIBUCION))
        f = {"FECHA_CORTE": int(fecha_corte), "MUNCIPIO": municipio, "IDU": r["CODIGO"], "NOMBRE": r["NOMBRE"],
             "DIRECCION": r["DIR_FISICA"], "D_CLASE_SERVICIO": clase, "ESTRATO": estrato, "COSTO FIJO": cf,
             "COSTO VARIABLE ": cv, "COSTO APROVECHAMIENTO": 0, "VALOR SUB CONTRIBUCIÓN": sub}

        def alerta(regla, accion=""):
            alertas.append({"IDU": r["CODIGO"], "NOMBRE": r["NOMBRE"], "ASEO_CLS": cls, "ESTRATO": estrato,
                            "COSTO FIJO": cf, "COSTO VARIABLE": cv, "VALOR SUB CONTRIBUCIÓN": sub,
                            "Regla": regla, "Qué hizo la herramienta": accion or "Nada: revísalo tú"})

        if cls not in cfg.CLASES:
            alerta(f"ASEO_CLS '{cls}' no está en la lista de clases (config.py)")
        if clase == "OFICIAL" and sub != 0:
            alerta("OFICIAL con subsidio/contribución (un oficial no debería tenerlo)")
        es_res = f["D_CLASE_SERVICIO"] == "RESIDENCIAL"
        try:
            e = int(estrato)
        except (TypeError, ValueError):
            e = None
            alerta(f"Estrato no numérico: {estrato}")
        if es_res and e in (1, 2, 3) and sub > 0:
            alerta(f"Residencial estrato {e} con CONTRIBUCIÓN (debería ser subsidio o 0)")
        if es_res and e == 4 and sub != 0:
            alerta("Residencial estrato 4 con subsidio/contribución (debería ser 0)")
        if ((es_res and e in (5, 6)) or f["D_CLASE_SERVICIO"] in ("COMERCIAL", "INDUSTRIAL")) and sub < 0:
            alerta("Debería aportar CONTRIBUCIÓN pero tiene SUBSIDIO")
        if cf <= 0 or cv <= 0:
            alerta("Costo fijo o variable en 0 o negativo")
        filas.append(f)
    for idu, n in Counter(f["IDU"] for f in filas).items():
        if n > 1:
            alertas.append({"IDU": idu, "Regla": f"IDU repetido {n} veces en el reporte de Comercializadora",
                            "Qué hizo la herramienta": "Nada: revísalo tú"})
    return filas, alertas


def fecha_corte(emision, cfg):
    anio, mes = mes_menos(*emision, cfg.MESES_REZAGO)
    return aamm(anio, mes), (anio, mes)
