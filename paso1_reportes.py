"""PASO 1 — Del reporte de Comercializadora a los Excel por municipio.

1. Toma el Excel MÁS RECIENTE de la carpeta comercializadora.
2. Lee el periodo ("DESDE 01-09-2026...") = mes de facturación Comercializadora (emisión 2609).
   Le resta 2 meses = mes del servicio = FECHA_CORTE = carpeta del mes (2607). La crea si no existe.
3. Guarda en esa carpeta una copia del reporte de Comercializadora.
4. Por cada municipio arma "Reporte x Conceptos Subsidio Contribución <Municipio> EMISIÓN 2609.xlsx":
     hoja <MUNICIPIO>: FECHA_CORTE, MUNCIPIO, IDU, NOMBRE, DIRECCION, D_CLASE_SERVICIO (RES->RESIDENCIAL...),
                       ESTRATO (ASEO_NIVEL), COSTO FIJO (873), COSTO VARIABLE (874), APROVECHAMIENTO 0,
                       TARIFA PLENA = fijo + variable, SUB CONTRIBUCIÓN = 707 + 708, TOTAL = plena + sub
     hoja Balance:     lo mismo que la tabla dinámica (con fórmulas)
     hoja Validaciones: filas que se ven raras, para tu revisión (NO se cambian solas)
     hoja Info:        de dónde salió
Nunca pisa un archivo: si ya existe, crea uno nuevo con _2, _3...

Después: abre los Excel, revisa la hoja Validaciones y el Balance, corrige lo que haga falta, guarda,
y corre el PASO 2 (oficios).
"""
import shutil
import sys
from datetime import datetime

import config as cfg
from modulos import comercializadora, reporte_excel
from modulos.oficio import pesos
from modulos.util import ruta_libre, texto_mes


def main():
    print("=" * 70)
    print(" SUBSIDIOS Y CONTRIBUCIONES REGIONAL_B — PASO 1: reportes por conceptos")
    print("=" * 70)
    archivo = comercializadora.archivo_mas_reciente(cfg.CARPETA_Comercializadora)
    print(f"Reporte Comercializadora (el más reciente): {archivo.name}")
    datos = comercializadora.leer(archivo, cfg.MUNICIPIOS, cfg)
    emisiones = {d["emision"] for d in datos.values()}
    if len(emisiones) > 1:
        sys.exit(f"❌ Las hojas del reporte traen periodos distintos: {emisiones}. Revisa el archivo de Comercializadora.")
    emision = emisiones.pop()
    fecha_corte, servicio = comercializadora.fecha_corte(emision, cfg)
    emision_aamm = f"{emision[0] % 100:02d}{emision[1]:02d}"
    print(f"Facturación Comercializadora: {texto_mes(*emision)}  ->  servicio de {texto_mes(*servicio)}  ->  carpeta {fecha_corte}")

    carpeta = cfg.BASE / fecha_corte
    carpeta.mkdir(exist_ok=True)
    (carpeta / cfg.SUBCARPETA_REGIONAL).mkdir(exist_ok=True)     # aquí irán facturas y oficios firmados
    cfg.CARPETA_SOPORTES.mkdir(exist_ok=True)                     # aquí van los 7 soportes
    copia = carpeta / archivo.name
    if not copia.exists():
        shutil.copy2(archivo, copia)
        print(f"Copia del reporte Comercializadora en la carpeta {fecha_corte}")

    for m in cfg.MUNICIPIOS:
        d = datos[m]
        filas, alertas = comercializadora.construir(d["crudas"], m, fecha_corte, cfg)
        ruta = ruta_libre(carpeta / cfg.NOMBRE_REPORTE.format(municipio=m.title(), emision=emision_aamm))
        info = {"archivo_comercializadora": archivo.name, "emision_texto": texto_mes(*emision), "fecha_corte": fecha_corte,
                "servicio_texto": texto_mes(*servicio), "generado": datetime.now().strftime("%d/%m/%Y %H:%M")}
        reporte_excel.escribir(ruta, m, filas, alertas, info)
        filas_b, total = reporte_excel.balance(filas)
        print(f"\n--- {m}: {len(filas)} usuarios -> {ruta.name}")
        print(f"   {'CLASE':<12}{'ESTR':>5}{'CANT':>6}{'COSTO FIJO':>18}{'COSTO VARIABLE':>18}{'SUB CONTRIBUCIÓN':>20}")
        for c, e, n, cf, cv, s in filas_b + [total]:
            print(f"   {c:<12}{str(e):>5}{n:>6}{pesos(cf):>18}{pesos(cv):>18}{pesos(s):>20}")
        for a in alertas:
            print(f"   ⚠ IDU {a['IDU']} ({a.get('NOMBRE', '')}): {a['Regla']}")
        if alertas:
            print(f"   -> {len(alertas)} filas para revisar (hoja Validaciones). La herramienta no las cambió.")

    print(f"\n✅ Listo. Revisa los Excel en la carpeta {fecha_corte} y luego corre el PASO 2 (oficios).")
    from modulos import checklist                      # igual que Regional A: al crear el mes, muestra qué falta
    checklist.mostrar(cfg, carpeta)


if __name__ == "__main__":
    try:
        main()
    except SystemExit:
        raise
    except Exception as e:
        print(f"\n❌ {e}")
        sys.exit(1)
