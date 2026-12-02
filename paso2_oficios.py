"""PASO 2 — Oficios remisorios (Word y PDF) desde los Excel YA REVISADOS.

1. Toma la carpeta del mes más reciente (o la que digas) y en ella el Reporte x Conceptos de cada municipio
   (el más reciente, por si guardaste una versión corregida).
2. Calcula el balance desde la hoja de datos (respeta tus correcciones).
3. Te pide el radicado (GC-2026-xxxx) de cada oficio. Si no lo tienes, Enter: queda resaltado en amarillo.
4. Llena la plantilla del municipio: radicado, fecha de hoy en letras, Asunto (mes del servicio), periodo,
   mes de facturación Comercializadora, valor (total del balance) y la TABLA del balance en vez de la imagen.
5. Guarda el Word (y el PDF) en la carpeta del mes. Nunca pisa un archivo.
6. Te muestra el valor a cobrar y la observación para la factura de cada municipio.
"""
import json
import sys
from datetime import date
from pathlib import Path

import config as cfg
from modulos import oficio, reporte_excel
from modulos.fechas import MESES, ultimo_dia
from modulos.oficio import pesos
from modulos.util import carpetas_mes, estratos_subsidiados, lista_y, periodo_de_carpeta, ruta_libre, texto_mes

AQUI = Path(__file__).parent


def main():
    print("=" * 70)
    print(" SUBSIDIOS Y CONTRIBUCIONES REGIONAL_B — PASO 2: oficios remisorios")
    print("=" * 70)
    meses = carpetas_mes(cfg.BASE)
    if not meses:
        sys.exit("❌ No hay carpetas de mes (ej. 2607). Corre primero el PASO 1.")
    nombre = input(f"Carpeta del mes (Enter = {meses[-1].name}): ").strip() or meses[-1].name
    carpeta = cfg.BASE / nombre
    if not carpeta.is_dir():
        sys.exit(f"❌ No existe la carpeta {carpeta}")
    servicio, emision = periodo_de_carpeta(nombre, cfg.MESES_REZAGO)
    print(f"Servicio: {texto_mes(*servicio)} | Facturación Comercializadora: {texto_mes(*emision)}")

    resumen = {}
    for m in cfg.MUNICIPIOS:
        excels = [a for a in carpeta.glob(f"Reporte x Conceptos*{m.title()}*.xlsx") if not a.name.startswith("~$") and "manual" not in a.name.lower()]
        if not excels:
            print(f"\n⚠ {m}: no encontré su 'Reporte x Conceptos' en {nombre}. Se salta.")
            continue
        excel = max(excels, key=lambda a: a.stat().st_mtime)
        filas_b, total = reporte_excel.balance(reporte_excel.leer(excel, m))
        print(f"\n--- {m}  (desde {excel.name})")
        for c, e, n, cf, cv, s in filas_b + [total]:
            print(f"   {c:<12}{str(e):>5}{n:>6}{pesos(cf):>18}{pesos(cv):>18}{pesos(s):>20}")
        radicado = input(f"   Radicado del oficio de {m} (ej. GC-2026-0000; Enter = después): ").strip().upper()
        plantilla = AQUI / "plantillas" / f"oficio_{m}.docx"
        etiqueta = "MUNICIPIO1" if m == "MUNICIPIO1" else m.title()
        destino = ruta_libre(carpeta / (f"Oficio Remisorio {radicado} Sub {etiqueta}.docx" if radicado
                                        else f"Oficio Remisorio Sub {etiqueta} {nombre}.docx"))
        avisos = oficio.llenar(plantilla, destino, radicado=radicado, hoy=date.today(), servicio=servicio,
                               emision=emision, filas_b=filas_b, total=total, proyecto=cfg.PROYECTO)
        print(f"   📄 {destino.name}")
        for a in avisos:
            print(f"   ⚠ {a}")
        if cfg.GENERAR_PDF:
            try:
                oficio.a_pdf(destino, destino.with_suffix(".pdf"))
                print(f"   📄 {destino.with_suffix('.pdf').name}")
            except Exception as e:
                print(f"   ⚠ No pude crear el PDF ({e}). Ábrelo en Word y guárdalo como PDF.")
        est = estratos_subsidiados(filas_b)
        mes = MESES[servicio[1] - 1].upper()
        obs = (f"SUBSIDIOS CORRESPONDIENTES AL SERVICIO PRESTADO DEL 1 AL {ultimo_dia(*servicio)} DE {mes} "
               f"{servicio[0]} PARA USUARIOS DE SERVICIO DE LOS ESTRATOS {lista_y(est)}") if est else ""
        resumen[m] = {"valor": abs(total[5]), "valor_texto": pesos(abs(total[5])), "observacion": obs,
                      "radicado": radicado, "oficio": destino.name, "excel": excel.name,
                      "balance": [list(map(lambda x: x if not isinstance(x, float) else round(x, 2), f))
                                  for f in filas_b + [total]]}
        print(f"   💰 Valor a cobrar: {pesos(abs(total[5]))}")
        print(f"   📝 Observación: {obs}")

    (carpeta / "_resumen_oficios.json").write_text(json.dumps(resumen, ensure_ascii=False, indent=1),
                                                  encoding="utf-8")
    print(f"\n✅ Oficios listos en la carpeta {nombre}. Revísalos antes de enviarlos a firma.")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(f"\n❌ {e}")
        sys.exit(1)
