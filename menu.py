"""Menú: SUBSIDIOS Y CONTRIBUCIONES REGIONAL_B."""
import runpy
import sys
from pathlib import Path

AQUI = Path(__file__).parent
OPCIONES = [
    ("C", "CHECKLIST - Qué documentos tengo y cuáles me faltan (córrelo cuando quieras)", "paso_checklist.py"),
    ("S", "SOPORTES - Revisar vigencias (Regional A y Regional B) y pedir lo que falta (Contabilidad, Contabilidad, Radicación)", "paso0_soportes.py"),
    ("1", "PASO 1 - Reportes por conceptos (Municipio1 y Municipio2) desde el Excel de Comercializadora", "paso1_reportes.py"),
    ("2", "PASO 2 - Oficios remisorios Word/PDF (después de revisar los Excel)", "paso2_oficios.py"),
    ("3", "PASO 3 - Borrador del correo final (Word adjuntos para firma de Gerente)", "paso3_correo.py"),
    ("4", "PASO 4 - Correo a la regional (factura + oficio firmado + soportes)", "paso4_regional.py"),
]


def preparar_carpetas():
    """Crea las carpetas de trabajo si no existen (así las ves desde el primer día)."""
    import config as cfg
    from modulos.util import carpetas_mes
    for c in (cfg.CARPETA_Comercializadora, cfg.CARPETA_SOPORTES, getattr(cfg, "CARPETA_SOPORTES_REGIONAL_A", cfg.CARPETA_SOPORTES)):
        c.mkdir(parents=True, exist_ok=True)
    for mes in carpetas_mes(cfg.BASE):
        (mes / cfg.SUBCARPETA_REGIONAL).mkdir(exist_ok=True)


def main():
    preparar_carpetas()
    while True:
        print("\n" + "=" * 70 + "\n SUBSIDIOS Y CONTRIBUCIONES REGIONAL_B\n" + "=" * 70)
        for k, t, _ in OPCIONES:
            print(f"  {k}. {t}")
        print("\n  Orden del mes: S → 1 → C → (revisar Excel) → 2 → 3 → (facturas y firmados a <mes>\\regional) → C → 4")
        print("  0. Salir")
        op = input("\n¿Qué quieres correr? ").strip().upper()
        if op == "0":
            return
        script = next((s for k, _, s in OPCIONES if k == op), None)
        if not script:
            print("Opción no válida.")
            continue
        try:
            runpy.run_path(str(AQUI / script), run_name="__main__")
        except SystemExit:
            pass
        input("\n(Enter para volver al menú)")


if __name__ == "__main__":
    sys.path.insert(0, str(AQUI))
    main()
