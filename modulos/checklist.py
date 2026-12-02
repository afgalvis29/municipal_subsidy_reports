"""CHECKLIST del mes (igual que el de Subsidios Regional A): qué está, qué falta y de dónde sale cada documento.

Lee la carpeta del mes (ej. 2608), su subcarpeta 'regional' y la carpeta de soportes. No cambia nada:
solo muestra y guarda el checklist en Excel en <mes>\\_herramienta\\checklist_<fecha>.xlsx.
"""
import json
from datetime import datetime
from pathlib import Path

from . import soportes as SOP
from .fechas import MESES
from .util import periodo_de_carpeta

# De dónde sale cada soporte (texto de config.SOPORTES -> quién lo da)
FUENTE_SOPORTE = {
    "Certificado de aportes de seguridad social y parafiscales": "contabilidad (Contabilidad / Contabilidad) — CADA MES → opción S",
    "Certificado Junta central de Contadores": "Radicación — cada 3 meses → opción S",
    "Tarjeta profesional": "ya está (no vence)",
    "Cedula de Ciudadanía": "ya está (no vence)",
    "Certificación Bancaria": "Contabilidad / Contabilidad (banco) → opción S",
    "RUT - la Empresa": "Radicación o Contabilidad → opción S",
    "CAMARA DE COMERCIO- la Empresa": "Radicación o Contabilidad → opción S",
}


NOMBRE_CORTO = {
    "Certificado de aportes de seguridad social y parafiscales": "Seguridad social y parafiscales (del mes)",
    "Certificado Junta central de Contadores": "Junta Central de Contadores del revisor",
    "Tarjeta profesional": "Tarjeta profesional del revisor",
    "Cedula de Ciudadanía": "Cédula del revisor",
    "Certificación Bancaria": "Certificación bancaria (banco)",
    "RUT - la Empresa": "RUT la Empresa SM",
    "CAMARA DE COMERCIO- la Empresa": "Cámara de Comercio la Empresa SM",
}


def _archivos(carpeta, patron, excluir=("~$",)):
    carpeta = Path(carpeta)
    if not carpeta.exists():
        return []
    return sorted([a for a in carpeta.glob(patron) if a.is_file() and not any(x in a.name for x in excluir)
                   and "manual" not in a.name.lower()], key=lambda a: a.stat().st_mtime)


def revisar(cfg, carpeta, imprimir=True):
    """-> (filas para Excel, faltan_para_oficios, faltan_para_regional)"""
    carpeta = Path(carpeta)
    reg = carpeta / cfg.SUBCARPETA_REGIONAL
    servicio, emision = periodo_de_carpeta(carpeta.name, cfg.MESES_REZAGO)
    aamm_e = f"{emision[0] % 100:02d}{emision[1]:02d}"
    filas, f_oficios, f_regional = [], [], []

    def linea(grupo, desc, hay, fuente, archivo="", estado=None, lista=None):
        est = estado or ("OK" if hay else "FALTA")
        filas.append({"Grupo": grupo, "Qué": desc, "Estado": est, "Archivo": archivo, "De dónde sale": fuente})
        ok = est in ("OK", "NO VENCE")
        if not ok and lista is not None:
            lista.append(f"{desc}{'' if est == 'FALTA' else ' (' + est + ')'}  ← {fuente}")
        if imprimir:
            marca = "✓" if ok else ("!" if est in ("POR VENCER", "VENCIDO") else " ")
            extra = "" if ok else f"{'' if est == 'FALTA' else est + ' '}← {fuente}"
            print(f"  [{marca}] {desc:<58} {extra}")

    def titulo(t):
        if imprimir:
            print(f"\n {t}")

    # 1. Insumo
    titulo(f"1. INSUMO (reporte de Comercializadora de {MESES[emision[1] - 1]})")
    comercializadora = _archivos(carpeta, "REPORTE FACTURACION*.xlsx")
    linea("Insumo", f"Reporte de facturación Comercializadora (emisión {aamm_e})", comercializadora,
          "correo de Comercializadora → regional_b\\datos\\comercializadora → opción 1", comercializadora[-1].name if comercializadora else "", lista=f_oficios)

    # 2. Lo que hace la herramienta
    titulo("2. LO QUE HACE LA HERRAMIENTA")
    resumen = {}
    rj = carpeta / "_resumen_oficios.json"
    if rj.exists():
        try:
            resumen = json.loads(rj.read_text(encoding="utf-8"))
        except Exception:
            resumen = {}
    for m in cfg.MUNICIPIOS:
        x = _archivos(carpeta, f"Reporte x Conceptos*{m.title()}*.xlsx")
        linea("Herramienta", f"Reporte x Conceptos {m.title()} (Excel, revisar Validaciones)", x,
              "opción 1", x[-1].name if x else "", lista=f_oficios)
    for m in cfg.MUNICIPIOS:
        etiqueta = "MUNICIPIO1" if m == "MUNICIPIO1" else m.title()
        x = _archivos(carpeta, f"Oficio Remisorio*Sub {etiqueta}*.docx")
        valor = resumen.get(m, {}).get("valor_texto", "")
        linea("Herramienta", f"Oficio remisorio {m.title()} (Word){' ' + valor if valor else ''}", x,
              "opción 2 (pide el GC) → opción 3 lo manda a firmar", x[-1].name if x else "", lista=f_regional)

    # 3. Lo que devuelven Contabilidad y Gerente
    titulo(f"3. LO QUE TE DEVUELVEN (déjalo en {carpeta.name}\\{cfg.SUBCARPETA_REGIONAL})")
    for m in cfg.MUNICIPIOS:
        valor = resumen.get(m, {}).get("valor", 0)
        fac, numero, aviso = SOP.factura(reg, m, valor) if reg.exists() else (None, "", "")
        est = "FALTA" if not fac else ("REVISAR" if aviso else "OK")
        linea("Devuelven", f"Factura {m.title()} {numero}".strip() + (f" — {aviso}" if fac and aviso else ""), fac,
              "Contabilidad (con el valor del oficio) → PDF con 'Factura' y el municipio", fac.name if fac else "",
              estado=est, lista=f_regional)
    for m in cfg.MUNICIPIOS:
        ofi = SOP.oficio_firmado(reg, m) if reg.exists() else None
        linea("Devuelven", f"Oficio remisorio {m.title()} FIRMADO (PDF)", ofi,
              "Gerente firma → PDF con 'Oficio' y el municipio", ofi.name if ofi else "", lista=f_regional)

    # 4. Soportes
    titulo(f"4. SOPORTES (carpeta {Path(cfg.CARPETA_SOPORTES).name}; se usa el más nuevo de cada uno)")
    for d in SOP.estado(cfg.CARPETA_SOPORTES, cfg.SOPORTES, aviso_dias=getattr(cfg, "AVISO_DIAS", 7)):
        vence = f" (vence {d['vence']:%d/%m/%Y})" if d.get("vence") else ""
        linea("Soportes", f"{NOMBRE_CORTO.get(d['texto'], d['texto'][:40])}{vence}", d["ruta"], FUENTE_SOPORTE.get(d["texto"], "opción S"),
              d["ruta"].name if d["ruta"] else "", estado=d["estado"], lista=f_regional)

    # 5. Lo que arma la herramienta al final
    titulo("5. AL FINAL (opción 4)")
    for m in cfg.MUNICIPIOS:
        x = _archivos(reg, f"Reporte x Conceptos*{m.title()}*.xlsx")
        linea("Final", f"Excel limpio para la regional {m.title()} (se quema en CD)", x,
              "opción 4 lo crea solo", x[-1].name if x else "")
    return filas, f_oficios, f_regional


def mostrar(cfg, carpeta):
    """Imprime el checklist, el resumen de qué falta y guarda el Excel."""
    carpeta = Path(carpeta)
    servicio, emision = periodo_de_carpeta(carpeta.name, cfg.MESES_REZAGO)
    print(f"\nCHECKLIST {carpeta.name}  ·  servicio {MESES[servicio[1] - 1]} {servicio[0]}  ·  "
          f"emisión Comercializadora {MESES[emision[1] - 1]} {emision[0]}")
    filas, f_ofi, f_reg = revisar(cfg, carpeta)
    try:
        from openpyxl import Workbook                    # (sin pandas: esta herramienta no lo instala)
        sal = carpeta / "_herramienta"
        sal.mkdir(exist_ok=True)
        ruta = sal / f"checklist_{datetime.now():%Y-%m-%d_%H%M}.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "Checklist"
        cols = ["Grupo", "Qué", "Estado", "Archivo", "De dónde sale"]
        ws.append(cols)
        for f in filas:
            ws.append([f[c] for c in cols])
        for letra, ancho in zip("ABCDE", (12, 60, 12, 55, 70)):
            ws.column_dimensions[letra].width = ancho
        wb.save(ruta)
        print(f"\nChecklist en Excel: {ruta}")
    except Exception as e:
        print(f"\n(no pude guardar el Excel del checklist: {e})")
    print("\n" + "-" * 74)
    if not f_ofi and not f_reg:
        print("✅ No falta nada: el paquete está completo (opción 4).")
    else:
        if f_ofi:
            print("❌ FALTA para hacer los oficios (opción 2):")
            for x in f_ofi:
                print(f"     - {x}")
        else:
            print("✅ Ya está lo necesario para los oficios (opción 2).")
        if f_reg:
            print("⏳ Falta para el correo a la regional (opción 4):")
            for x in f_reg:
                print(f"     - {x}")
    print("-" * 74)
