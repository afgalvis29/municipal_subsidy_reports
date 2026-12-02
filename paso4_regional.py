"""PASO 4 — Correo a la REGIONAL (uno por municipio): "Factura subsidios Municipio1 - Servicio julio emisión septiembre".

Se corre cuando Contabilidad ya entregó las facturas y Gerente firmó los oficios.
Antes de correrlo deja:
  - En la carpeta del mes, subcarpeta "regional" (ej. 2607\\regional\\):
        la factura de Contabilidad en PDF      -> con "Factura" y el municipio en el nombre (Factura SMAL2691 - MUNICIPIO1.pdf)
        el oficio FIRMADO en PDF        -> con "Oficio" y el municipio en el nombre
  - En subsidio_contribucion_regional_b\\soportes_regional\\ los 7 documentos (se usa el más reciente de cada tipo):
        seguridad social (cada mes), Junta Central de Contadores (3 meses), tarjeta profesional, cédula,
        certificación bancaria, RUT y Cámara de Comercio.
La herramienta:
  1. Revisa que esté todo y que nada esté vencido (te avisa).
  2. Lee el número SMAL de la factura y comprueba que el valor coincida con el del balance.
  3. Pone en "regional" una copia LIMPIA del Reporte x Conceptos (solo la hoja de datos, sin Balance/Validaciones).
  4. Deja ABIERTO el borrador con la lista numerada y los 10 adjuntos. Tú lo revisas y le das Enviar.
"""
import json
import sys

from openpyxl import Workbook, load_workbook

import config as cfg
from modulos import correo, soportes
from modulos.fechas import MESES
from modulos.util import carpetas_mes, periodo_de_carpeta, ruta_libre

F = "font-family:Aptos,Calibri,sans-serif;font-size:11pt"


def excel_limpio(origen, destino, municipio):
    """Solo la hoja de datos, con valores (sin fórmulas ni hojas internas)."""
    src = load_workbook(origen, data_only=True)
    ws = next((h for h in src.worksheets if h.title.strip().upper() == municipio), src.worksheets[0])
    filas = list(ws.iter_rows(values_only=True))
    enc = [str(x or "").strip().upper() for x in filas[0]]
    i = {n: enc.index(n) for n in enc}
    wb = Workbook()
    out = wb.active
    out.title = ws.title
    out.append(list(filas[0]))
    for f in filas[1:]:
        f = list(f)
        if f[i["IDU"]] in (None, ""):
            continue
        num = lambda k: f[i[k]] or 0
        if f[i["VR FACT TARIFA PLENA"]] is None:              # el archivo no se abrió en Excel: se calcula
            f[i["VR FACT TARIFA PLENA"]] = num("COSTO FIJO") + num("COSTO VARIABLE") + num("COSTO APROVECHAMIENTO")
        if f[i["VR TOTAL FACT"]] is None:
            f[i["VR TOTAL FACT"]] = f[i["VR FACT TARIFA PLENA"]] + num("VALOR SUB CONTRIBUCIÓN")
        out.append(f)
    for col, dim in ws.column_dimensions.items():
        out.column_dimensions[col].width = dim.width
    for fila in out.iter_rows(min_row=2, min_col=8, max_col=13):
        for c in fila:
            c.number_format = '"$"\\ #,##0.00;[Red]\\-"$"\\ #,##0.00'
    wb.save(destino)


def main():
    print("=" * 70)
    print(" SUBSIDIOS Y CONTRIBUCIONES REGIONAL_B — PASO 4: correo a la regional")
    print("=" * 70)
    meses = carpetas_mes(cfg.BASE)
    if not meses:
        sys.exit("❌ No hay carpetas de mes.")
    nombre = input(f"Carpeta del mes (Enter = {meses[-1].name}): ").strip() or meses[-1].name
    carpeta = cfg.BASE / nombre
    reg = carpeta / cfg.SUBCARPETA_REGIONAL
    reg.mkdir(exist_ok=True)
    cfg.CARPETA_SOPORTES.mkdir(exist_ok=True)
    resumen_f = carpeta / "_resumen_oficios.json"
    if not resumen_f.exists():
        sys.exit("❌ No encontré _resumen_oficios.json: corre primero el PASO 2.")
    resumen = json.loads(resumen_f.read_text(encoding="utf-8"))
    servicio, emision = periodo_de_carpeta(nombre, cfg.MESES_REZAGO)
    mes_s, mes_e = MESES[servicio[1] - 1], MESES[emision[1] - 1]
    aamm_e = f"{emision[0] % 100:02d}{emision[1]:02d}"

    print("\nDocumentos de soporte (carpeta soportes_regional):")
    docs = soportes.revisar(cfg)
    problemas = 0
    for texto, ruta, aviso in docs:
        print(f"  {'⚠' if aviso else '✅'} {texto}: {ruta.name if ruta else '-'}" + (f"\n     {aviso}" if aviso else ""))
        problemas += bool(aviso)

    elegidos = input(f"\n¿Municipio? (Enter = todos: {', '.join(m.title() for m in resumen)}): ").strip().upper()
    for m in [x for x in resumen if not elegidos or x.startswith(elegidos)]:
        print(f"\n--- {m}")
        valor = resumen[m]["valor"]
        fac, numero, aviso_f = soportes.factura(reg, m, valor)
        ofi = soportes.oficio_firmado(reg, m)
        print(f"  {'⚠' if aviso_f else '✅'} Factura: {fac.name if fac else '-'} {numero}" + (f"\n     {aviso_f}" if aviso_f else ""))
        print(f"  {'✅' if ofi else '⚠'} Oficio firmado: {ofi.name if ofi else 'FALTA (PDF con Oficio y el municipio en ' + reg.name + ')'}")
        excels = [a for a in carpeta.glob(f"Reporte x Conceptos*{m.title()}*.xlsx")
                  if not a.name.startswith("~$") and "manual" not in a.name.lower()]
        limpio = None
        if excels:
            origen = max(excels, key=lambda a: a.stat().st_mtime)
            limpio = ruta_libre(reg / f"Reporte x Conceptos Subsidio Contribución {m.title()} EMISIÓN {aamm_e}.xlsx")
            excel_limpio(origen, limpio, m)
            print(f"  ✅ Excel para la regional (solo datos): {limpio.name}")
        else:
            print("  ⚠ No encontré el Reporte x Conceptos del municipio")
        faltan = (not fac) + (not ofi) + (not limpio) + problemas + bool(aviso_f)
        if faltan and input(f"  Hay {faltan} cosa(s) por revisar. ¿Armar el borrador igual? (s/n): ").strip().lower() != "s":
            continue

        d = {t: r for t, r, _ in docs}
        texto_val = f"{correo.pesos_corto(valor).replace('.', ',')}"     # $12,345,678 como en el correo de ejemplo
        items = [(f"Factura de venta {numero} por valor de {texto_val}".replace("  ", " "), fac),
                 ("Oficio remisorio", ofi)]
        items += [(t, d.get(t)) for t, _, _ in cfg.SOPORTES[:5]]
        items += [(f"Reporte x Conceptos Subsidio Contribución {m.title()} EMISIÓN {aamm_e}", limpio)]
        items += [(t, d.get(t)) for t, _, _ in cfg.SOPORTES[5:]]
        p = lambda t: f"<p style='{F};margin:0'>{t}</p>"
        vacio = p("&nbsp;")
        html = ("<div>" + p(cfg.REGIONAL_SALUDO) + vacio
                + p(f"Dando continuidad a la radicación de la factura de subsidios de {m.title()}, a continuación, "
                    f"les comparto la factura del servicio de {mes_s} con emisión de {mes_e}:") + vacio
                + "<ol style='margin-top:0'>" + "".join(f"<li style='{F}'>{t}</li>" for t, _ in items) + "</ol>"
                + vacio + p("<b>@NOMBRE DEL FIRMANTE</b> por favor validar si se requieren soportes operativos")
                + vacio + p("Recuerden que el archivo de Excel se debe quemar en un CD.") + vacio
                + p("Muchas Gracias") + vacio + p("Atentamente:") + vacio + "</div>")
        asunto = cfg.REGIONAL_ASUNTO.format(municipio=m.title(), mes_servicio=mes_s, mes_emision=mes_e)
        adjuntos = [r for _, r in items if r]
        (reg / f"_vista_previa_{m.lower()}.html").write_text(
            f"<html><body><p><b>De:</b> {cfg.CUENTA_CORREO}<br><b>Para:</b> {'; '.join(cfg.REGIONAL_PARA)}<br>"
            f"<b>CC:</b> {'; '.join(cfg.REGIONAL_CC)}<br><b>Asunto:</b> {asunto}<br><b>Adjuntos:</b> "
            f"{', '.join(a.name for a in adjuntos)}</p><hr>{html}</body></html>", encoding="utf-8")
        correo.crear_borrador(cfg.CUENTA_CORREO, cfg.REGIONAL_PARA, cfg.REGIONAL_CC, asunto, html, adjuntos)
        print(f"  ✅ Borrador abierto: '{asunto}' ({len(adjuntos)} adjuntos)")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(f"\n❌ {e}")
        sys.exit(1)
