"""CHECKLIST: qué documentos tengo y cuáles me faltan para el mes (igual que el de Subsidios Regional A)."""
import sys

import config as cfg
from modulos import checklist
from modulos.util import carpetas_mes


def main():
    print("=" * 70)
    print(" SUBSIDIOS Y CONTRIBUCIONES REGIONAL_B — CHECKLIST del mes")
    print("=" * 70)
    meses = carpetas_mes(cfg.BASE)
    if not meses:
        sys.exit("❌ No hay carpetas de mes: corre primero la opción 1 (con el reporte de Comercializadora en regional_b\\datos\\comercializadora).")
    nombre = input(f"Carpeta del mes (Enter = {meses[-1].name}): ").strip() or meses[-1].name
    carpeta = cfg.BASE / nombre
    if not carpeta.exists():
        sys.exit(f"❌ No existe la carpeta {nombre}.")
    checklist.mostrar(cfg, carpeta)


if __name__ == "__main__":
    main()
