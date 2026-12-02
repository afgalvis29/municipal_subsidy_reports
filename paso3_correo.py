"""PASO 3 — Borrador del correo final "FACTURACIÓN BSC REGIONAL_B 2609".

Sale desde analista@empresa.com a Gerente, Contabilidad, Contabilidad y Contabilidad (CC Jefe, ,
Analista anterior). Lleva por municipio: valor a cobrar, observación para la factura y la tabla del balance, y la
solicitud de firma a Gerente. ADJUNTA SOLO LOS WORD de los oficios.
Usa lo que dejó el paso 2 (_resumen_oficios.json) y el Word más reciente de cada municipio en la carpeta del mes.
El correo queda ABIERTO en borrador: lo revisas y le das Enviar tú.
"""
import json
import sys

import config as cfg
from modulos import correo
from modulos.fechas import MESES
from modulos.util import carpetas_mes, periodo_de_carpeta


def main():
    print("=" * 70)
    print(" SUBSIDIOS Y CONTRIBUCIONES REGIONAL_B — PASO 3: correo final (borrador)")
    print("=" * 70)
    meses = carpetas_mes(cfg.BASE)
    if not meses:
        sys.exit("❌ No hay carpetas de mes. Corre primero los pasos 1 y 2.")
    nombre = input(f"Carpeta del mes (Enter = {meses[-1].name}): ").strip() or meses[-1].name
    carpeta = cfg.BASE / nombre
    archivo = carpeta / "_resumen_oficios.json"
    if not archivo.exists():
        sys.exit(f"❌ No encontré {archivo.name} en {nombre}. Corre primero el PASO 2.")
    resumen = json.loads(archivo.read_text(encoding="utf-8"))
    servicio, emision = periodo_de_carpeta(nombre, cfg.MESES_REZAGO)

    adjuntos = []
    for m in resumen:
        etiqueta = "MUNICIPIO1" if m == "MUNICIPIO1" else m.title()
        words = [a for a in carpeta.glob(f"Oficio Remisorio*Sub {etiqueta}*.docx") if not a.name.startswith("~$") and "manual" not in a.name.lower()]
        if not words:
            sys.exit(f"❌ No encontré el Word del oficio de {m} en {nombre}.")
        w = max(words, key=lambda a: a.stat().st_mtime)
        adjuntos.append(w)
        print(f"  📎 {w.name}")
        try:
            import docx
            if "GC-____" in "\n".join(p.text for p in docx.Document(w).paragraphs):
                print(f"     ⚠ El oficio de {m} todavía NO tiene radicado (GC-____). Complétalo antes de enviar.")
        except Exception:
            pass
        print(f"     Valor: {correo.pesos_corto(resumen[m]['valor'])} | Observación: {resumen[m]['observacion']}")

    asunto = cfg.ASUNTO.format(emision=f"{emision[0] % 100:02d}{emision[1]:02d}")
    html = correo.cuerpo(resumen, MESES[servicio[1] - 1], MESES[emision[1] - 1], emision[0])
    (carpeta / "_vista_previa_correo.html").write_text(
        f"<html><body><p><b>De:</b> {cfg.CUENTA_CORREO}<br><b>Para:</b> {'; '.join(cfg.PARA)}<br><b>CC:</b> "
        f"{'; '.join(cfg.CC)}<br><b>Asunto:</b> {asunto}<br><b>Adjuntos:</b> {', '.join(a.name for a in adjuntos)}"
        f"</p><hr>{html}</body></html>", encoding="utf-8")
    correo.crear_borrador(cfg.CUENTA_CORREO, cfg.PARA, cfg.CC, asunto, html, adjuntos)
    print(f"\n✅ Borrador abierto: '{asunto}'. Revísalo y dale Enviar.")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(f"\n❌ {e}")
        sys.exit(1)
