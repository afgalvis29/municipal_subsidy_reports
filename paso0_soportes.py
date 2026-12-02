"""SOPORTES — Revisa los documentos de Regional A y Regional B y pide SOLO lo que falta (a Contabilidad, Contabilidad y Radicación).

Se puede correr cuando quieras (no necesita el reporte de Comercializadora ni nada más). Lo ideal: el primer día hábil del mes,
para que los documentos lleguen antes de armar los cobros.

  1. Mira las dos carpetas de soportes:
       Regional B: regional_b\\subsidio_contribucion\\soportes_regional\\
       Regional A:  regional_a\\subsidio_contribucion\\soportes\\
  2. De cada documento toma el archivo MÁS NUEVO y lee su fecha de expedición dentro del PDF.
  3. Te muestra cuáles están OK, POR VENCER, VENCIDOS o FALTAN.
  4. Si hay algo que pedir, deja ABIERTO en Outlook un borrador de solicitud con lo que falta de cada empresa.
     Nunca lo envía: lo revisas y le das Enviar tú.

Cuando te lleguen los documentos nuevos, solo déjalos en la carpeta que corresponde (no hace falta borrar los viejos).
"""
import sys
from datetime import date, timedelta

import config as cfg
from modulos import correo, soportes
from modulos.fechas import MESES

F = "font-family:Aptos,Calibri,sans-serif;font-size:11pt"
ICONO = {"OK": "✅", "NO VENCE": "✅", "POR VENCER": "🟡", "VENCIDO": "❌", "FALTA": "❌"}
DIAS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]


def siguiente_habil(d):
    d += timedelta(days=1)
    while d.weekday() >= 5:                       # sábado o domingo (los festivos no los conoce)
        d += timedelta(days=1)
    return d


def mostrar(titulo, carpeta, docs):
    print(f"\n{titulo}\n  Carpeta: {carpeta}")
    for d in docs:
        nombre = d["ruta"].name if d["ruta"] else "-"
        detalle = ""
        if d["fecha"]:
            detalle = f"expedido {d['fecha']:%d/%m/%Y}"
            if d["vence"]:
                detalle += f" · vence {d['vence']:%d/%m/%Y}"
            if "puede no ser" in d["origen"]:
                detalle += " (fecha del archivo: revísala)"
        print(f"  {ICONO[d['estado']]} {d['estado']:<10} {d['texto']}\n       {nombre}  {detalle}")


def por_pedir(docs):
    no_pedir = set(getattr(cfg, "NO_PEDIR", []))
    return [d for d in docs if d["estado"] in ("FALTA", "VENCIDO", "POR VENCER") and d["texto"] not in no_pedir]


def nombre_solicitud(d, mes):
    t = getattr(cfg, "NOMBRE_EN_SOLICITUD", {}).get(d["texto"], d["texto"]).format(mes=mes)
    if d["estado"] == "POR VENCER":
        t += f" (el que tengo vence el {d['vence']:%d/%m/%Y})"
    return t


def main():
    print("=" * 70)
    print(" SOPORTES DE SUBSIDIOS — revisión de vigencias (Regional A y Regional B)")
    print("=" * 70)
    hoy = date.today()
    aviso = getattr(cfg, "AVISO_DIAS", 7)
    cfg.CARPETA_SOPORTES.mkdir(parents=True, exist_ok=True)
    cfg.CARPETA_SOPORTES_REGIONAL_A.mkdir(parents=True, exist_ok=True)

    empresas = [
        (cfg.EMPRESA_REGIONAL_A, cfg.CARPETA_SOPORTES_REGIONAL_A,
         soportes.estado(cfg.CARPETA_SOPORTES_REGIONAL_A, cfg.SOPORTES_REGIONAL_A, hoy, aviso)),
        (cfg.EMPRESA_REGIONAL_B, cfg.CARPETA_SOPORTES,
         soportes.estado(cfg.CARPETA_SOPORTES, cfg.SOPORTES, hoy, aviso)),
    ]
    for titulo, carpeta, docs in empresas:
        mostrar(titulo, carpeta, docs)

    # Mes que se cobra = mes anterior a hoy (en noviembre se cobra octubre)
    anio, mes_n = (hoy.year, hoy.month - 1) if hoy.month > 1 else (hoy.year - 1, 12)
    mes = MESES[mes_n - 1]
    pedir = [(t, por_pedir(docs)) for t, _, docs in empresas]
    pedir = [(t, ds) for t, ds in pedir if ds]
    if not pedir:
        print("\n✅ Todo está vigente. No hay nada que pedir.")
        return
    total = sum(len(ds) for _, ds in pedir)
    print(f"\nHay {total} documento(s) por pedir.")
    if input(f"¿Armo el borrador a {', '.join(cfg.SOPORTES_PARA)}? (s/n): ").strip().lower() != "s":
        return

    limite = siguiente_habil(hoy)
    vigentes = [d for _, _, docs in empresas for d in docs if d["estado"] == "OK" and d["vence"]]
    p = lambda t: f"<p style='{F};margin:0'>{t}</p>"
    vacio = p("&nbsp;")
    partes = [p(getattr(cfg, "SOPORTES_SALUDO", "Buen día:")), vacio,
              p(f"Estoy preparando el cobro de subsidios y contribuciones de {mes} de {anio} para Regional A y Regional B. "
                "Para armar los paquetes necesito, por favor, los siguientes soportes:"), vacio]
    for titulo, ds in pedir:
        partes += [p(f"<b>{titulo}</b>"),
                   "<ol style='margin-top:0'>" + "".join(f"<li style='{F}'>{nombre_solicitud(d, mes)}</li>"
                                                         for d in ds) + "</ol>"]
    if vigentes:
        partes += [p("Estos siguen vigentes, así que no hace falta enviarlos por ahora: "
                     + "; ".join(f"{getattr(cfg, 'NOMBRE_EN_SOLICITUD', {}).get(d['texto'], d['texto']).format(mes=mes)}"
                                 f" (hasta el {d['vence']:%d/%m/%Y})" for d in vigentes) + "."), vacio]
    partes += [p("Como los tiempos del cobro son ajustados, les agradecería mucho si me los pueden enviar a más tardar "
                 f"el {DIAS[limite.weekday()]} {limite.day} de {MESES[limite.month - 1]}."), vacio,
               p("Muchas gracias."), vacio, p("Cordialmente,"), vacio]
    html = "<div>" + "".join(partes) + "</div>"
    asunto = cfg.SOPORTES_ASUNTO.format(mes=mes, anio=anio)

    previa = cfg.BASE / f"_solicitud_soportes_{hoy:%Y-%m-%d}.html"
    previa.write_text(f"<html><body><p><b>De:</b> {cfg.CUENTA_CORREO}<br><b>Para:</b> {'; '.join(cfg.SOPORTES_PARA)}"
                      f"<br><b>CC:</b> {'; '.join(cfg.SOPORTES_CC)}<br><b>Asunto:</b> {asunto}</p><hr>{html}"
                      f"</body></html>", encoding="utf-8")
    try:
        correo.crear_borrador(cfg.CUENTA_CORREO, cfg.SOPORTES_PARA, cfg.SOPORTES_CC, asunto, html, [])
        print(f"\n✅ Borrador abierto: '{asunto}'. Revísalo y dale Enviar.")
    except Exception as e:
        print(f"\n⚠ No pude crear el borrador en Outlook ({e}).\n  Copia el texto de: {previa}")


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(f"\n❌ {e}")
        sys.exit(1)
