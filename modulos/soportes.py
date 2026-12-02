"""Encuentra los documentos de soporte y revisa que estén vigentes."""
import re
import unicodedata
from datetime import date, datetime, timedelta
from pathlib import Path

from .fechas import MESES

MESES_SIN_TILDE = [unicodedata.normalize("NFKD", m).encode("ascii", "ignore").decode() for m in MESES]
ALIAS_MES = {"setiembre": 9}                     # así escribe el banco "septiembre"
NUM_PALABRA = {"uno": 1, "dos": 2, "tres": 3, "cuatro": 4, "cinco": 5, "seis": 6, "siete": 7, "ocho": 8,
               "nueve": 9, "diez": 10, "once": 11, "doce": 12, "trece": 13, "catorce": 14, "quince": 15}


def sin_tildes(t):
    return unicodedata.normalize("NFKD", str(t)).encode("ascii", "ignore").decode().lower()


def texto_pdf(ruta):
    try:
        import pdfplumber
        with pdfplumber.open(ruta) as pdf:
            return "\n".join((p.extract_text() or "") for p in pdf.pages[:3])
    except Exception:
        return ""


def _metadata_pdf(ruta):
    """Fecha de creación guardada dentro del PDF (D:20260901...)."""
    try:
        import pdfplumber
        with pdfplumber.open(ruta) as pdf:
            m = re.match(r"D:(\d{4})(\d{2})(\d{2})", str(pdf.metadata.get("CreationDate", "")))
            if m:
                return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except Exception:
        pass
    return None


def _num_mes(nombre):
    nombre = sin_tildes(nombre)
    if nombre in ALIAS_MES:
        return ALIAS_MES[nombre]
    return MESES_SIN_TILDE.index(nombre) + 1


def _fecha_en_texto(t):
    """Busca la fecha de expedición en el texto (ya sin tildes y en minúscula)."""
    t = re.sub(r"\s+", " ", t)
    meses = "|".join(MESES_SIN_TILDE + list(ALIAS_MES))
    patrones_dma = [
        rf"fecha expedicion:? (\d{{1,2}}) de ({meses}) de (\d{{4}})",                 # Cámara de Comercio
        rf"a los (\d{{1,2}}) dias del mes de ({meses}) de (\d{{4}})",                 # Junta Central de Contadores
        rf"expide hoy (\d{{1,2}}) de ({meses}) de (\d{{4}})",                         # certificación bancaria
        rf"se expide .{{0,60}}?\((\d{{1,2}})\) del mes de ({meses}) de (\d{{4}})",     # revisor fiscal: "once (11) del mes de"
    ]
    for patron in patrones_dma:
        for m in re.finditer(patron, t):
            try:
                return date(int(m.group(3)), _num_mes(m.group(2)), int(m.group(1)))
            except ValueError:
                continue
    m = re.search(r"fecha generacion documento pdf:? (\d{2})-(\d{2})-(\d{4})", t)                  # RUT de la DIAN
    if m:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    m = re.search(r"fecha: (\d{4})\.(\d{2})\.(\d{2})", t)                                         # firma digital
    if m:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    # Último recurso: la fecha "d de mes de aaaa" MÁS RECIENTE del texto (las viejas suelen ser leyes o matrículas)
    fechas = []
    for m in re.finditer(rf"(\d{{1,2}}) de ({meses}) de (\d{{4}})", t):
        try:
            fechas.append(date(int(m.group(3)), _num_mes(m.group(2)), int(m.group(1))))
        except ValueError:
            pass
    return max(fechas) if fechas else None


def fecha_documento(ruta):
    """Fecha de expedición -> (fecha, de dónde salió).
    Orden: texto del PDF, nombre del archivo (03.08.26), fecha guardada en el PDF y, por último, la del archivo."""
    if ruta.suffix.lower() == ".pdf":
        f = _fecha_en_texto(sin_tildes(texto_pdf(ruta)))
        if f:
            return f, "texto del PDF"
    m = re.match(r"(\d{2})\.(\d{2})\.(\d{2})", ruta.name)                        # "03.08.26 Camara..."
    if m:
        try:
            return date(2000 + int(m.group(3)), int(m.group(2)), int(m.group(1))), "nombre del archivo"
        except ValueError:
            pass
    if ruta.suffix.lower() == ".pdf":
        f = _metadata_pdf(ruta)
        if f:
            return f, "fecha guardada en el PDF"
    return datetime.fromtimestamp(ruta.stat().st_mtime).date(), "fecha del archivo (puede no ser la real)"


def _patron(p):
    """Palabras cortas (rut, jcc) deben ir completas; las largas pueden ser el comienzo (bancari -> bancaria)."""
    p = re.escape(p)
    return rf"(^|[^a-z]){p}([^a-z]|$)" if len(p) <= 3 else rf"(^|[^a-z]){p}"


def candidatos(carpeta, palabras, excluir=()):
    carpeta = Path(carpeta)
    if not carpeta.exists():
        return []
    out = []
    for a in carpeta.iterdir():
        n = sin_tildes(a.name)
        if a.is_file() and not a.name.startswith("~$") and any(re.search(_patron(p), n) for p in palabras) \
                and not any(x in n for x in excluir):
            out.append(a)
    return out


def buscar(carpeta, palabras, excluir=()):
    """El archivo más reciente cuyo nombre tenga alguna de las palabras."""
    cands = candidatos(carpeta, palabras, excluir)
    return max(cands, key=lambda a: a.stat().st_mtime) if cands else None


def estado(carpeta, lista, hoy=None, aviso_dias=7):
    """Revisa cada documento de `lista` [(texto, palabras, dias)] en `carpeta`.
    De varios archivos del mismo tipo usa el de fecha de expedición MÁS NUEVA.
    -> lista de dicts: texto, ruta, fecha, origen, vence, dias_restantes, estado (OK / POR VENCER / VENCIDO /
       FALTA / NO VENCE) y aviso."""
    hoy = hoy or date.today()
    out = []
    for texto, palabras, dias in lista:
        d = {"texto": texto, "ruta": None, "fecha": None, "origen": "", "vence": None, "dias_restantes": None,
             "estado": "FALTA", "aviso": f"FALTA: no hay archivo en {Path(carpeta).name}"}
        cands = candidatos(carpeta, palabras)
        if cands:
            fechados = [(fecha_documento(a), a) for a in cands]
            (f, origen), ruta = max(fechados, key=lambda x: (x[0][0], x[1].stat().st_mtime))
            d.update(ruta=ruta, fecha=f, origen=origen, aviso="")
            if not dias:
                d["estado"] = "NO VENCE"
            else:
                vence = f + timedelta(days=dias)
                resta = (vence - hoy).days
                d.update(vence=vence, dias_restantes=resta)
                if resta < 0:
                    d["estado"] = "VENCIDO"
                    d["aviso"] = (f"VENCIDO: expedido {f:%d/%m/%Y} ({origen}), vigencia {dias} días "
                                  f"(venció el {vence:%d/%m/%Y}). Pide uno nuevo.")
                elif resta <= aviso_dias:
                    d["estado"] = "POR VENCER"
                    d["aviso"] = f"POR VENCER: vence el {vence:%d/%m/%Y} (en {resta} días)."
                else:
                    d["estado"] = "OK"
        out.append(d)
    return out


def revisar(cfg, hoy=None):
    """Para el paso 4 -> lista de (texto, ruta o None, aviso). Solo avisa lo FALTANTE o VENCIDO."""
    out = []
    for d in estado(cfg.CARPETA_SOPORTES, cfg.SOPORTES, hoy, getattr(cfg, "AVISO_DIAS", 7)):
        aviso = d["aviso"] if d["estado"] in ("FALTA", "VENCIDO") else ""
        out.append((d["texto"], d["ruta"], aviso))
    return out


def factura(carpeta, municipio, valor):
    """Factura de Contabilidad (PDF con 'factura' y el municipio en el nombre). -> (ruta, numero SMAL, aviso)"""
    cands = [a for a in Path(carpeta).glob("*.pdf") if "factura" in sin_tildes(a.name)
             and sin_tildes(municipio) in sin_tildes(a.name)] if Path(carpeta).exists() else []
    r = max(cands, key=lambda a: a.stat().st_mtime) if cands else None
    if not r:
        return None, "", f"FALTA la factura de {municipio.title()} (PDF con 'Factura' y '{municipio.title()}' en el nombre)"
    t = texto_pdf(r)
    m = re.search(r"SMAL\s*(\d+)", r.name, re.I) or re.search(r"SMAL\s*(\d+)", t)
    numero = f"SMAL{m.group(1)}" if m else ""
    aviso = "" if numero else "no encontré el número SMAL de la factura"
    if t:
        v = f"{round(valor):,}"
        if v not in t and v.replace(",", ".") not in t:
            aviso = (aviso + "; " if aviso else "") + f"el valor {v} NO aparece en la factura: compáralo"
    return r, numero, aviso


def oficio_firmado(carpeta, municipio):
    cands = [a for a in Path(carpeta).glob("*.pdf") if "oficio" in sin_tildes(a.name)
             and sin_tildes(municipio) in sin_tildes(a.name)] if Path(carpeta).exists() else []
    return max(cands, key=lambda a: a.stat().st_mtime) if cands else None
