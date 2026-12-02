# ============================================================
# CONFIGURACIÓN — SUBSIDIOS Y CONTRIBUCIONES REGIONAL_B (BSC)
# ============================================================
from pathlib import Path

# --- Dónde está cada cosa (sirve con la estructura NUEVA de carpetas y con la VIEJA) ---------------
def _raiz_onedrive():
    """La carpeta OneDrive de la empresa: se busca hacia arriba desde esta herramienta (sirve en cualquier PC)."""
    for p in Path(__file__).resolve().parents:
        if p.name.lower().startswith("onedrive"):
            return p
    return Path(r"C:\Users\usuario\OneDrive - Empresa")


def elegir(*opciones):
    """La primera carpeta/archivo que exista (primero la ubicación nueva, luego la vieja). Si ninguna existe: la nueva."""
    for o in opciones:
        if Path(o).exists():
            return Path(o)
    return Path(opciones[0])


RAIZ = _raiz_onedrive()                       # ...\OneDrive - Empresa

# La herramienta vive en regional_b\herramientas\auto_subsidios_regional_b; el trabajo en regional_b\subsidio_contribucion
BASE = elegir(RAIZ / "regional_b" / "subsidio_contribucion", RAIZ / "Facturacion" / "subsidio_contribucion_regional_b")
# Aquí llega el REPORTE FACTURACION la Empresa de Comercializadora (un solo lugar para los datos): regional_b\datos\comercializadora
CARPETA_Comercializadora = elegir(RAIZ / "regional_b" / "datos" / "comercializadora", BASE / "comercializadora")
CARPETA_SOPORTES = BASE / "soportes_regional"  # los 7 documentos de soporte (paso 4)
SUBCARPETA_REGIONAL = "regional"               # dentro de la carpeta del mes: facturas de Contabilidad y oficios FIRMADOS
# La carpeta del mes (ej. 2607) se crea sola en BASE.

# Comercializadora factura con 2 meses de rezago: reporte de SEPTIEMBRE (emisión 2609) = servicio de JULIO (carpeta 2607)
MESES_REZAGO = 2

MUNICIPIOS = ["MUNICIPIO1", "MUNICIPIO2"]          # = nombre de la hoja en el reporte de Comercializadora

# Nombre del Excel que se genera por municipio ({municipio} = Municipio1 / Municipio2, {emision} = 2609)
NOMBRE_REPORTE = "Reporte x Conceptos Subsidio Contribución {municipio} EMISIÓN {emision}.xlsx"

# ASEO_CLS del reporte de Comercializadora -> D_CLASE_SERVICIO
CLASES = {"RES": "RESIDENCIAL", "COM": "COMERCIAL", "OFI": "OFICIAL", "IND": "INDUSTRIAL"}

# Conceptos de Comercializadora
CPTO_COSTO_FIJO = "CPTO_873"
CPTO_COSTO_VARIABLE = "CPTO_874"
CPTOS_SUB_CONTRIBUCION = ["CPTO_707", "CPTO_708"]      # 707 SUBSIDIO SERVICIO + 708 CONTRIBUCION SERVICIO
# (873 CARGO FIJO SERVICIO, 874 CARGO VARIABLE SERVICIO. Ningún otro concepto entra en los cálculos.)

# La herramienta NO cambia ninguna fila: copia los datos tal cual. Las correcciones (ej. un OFICIAL con
# subsidio) las haces tú en el Excel antes del paso 2; la hoja Validaciones solo te las señala.

# --- Oficio remisorio (paso 2) ---
# Plantillas: plantillas\oficio_MUNICIPIO1.docx y oficio_MUNICIPIO2.docx (si cambia el representante de la entidad, cámbialo ahí)
PROYECTO = "Proyecto: Analista – Profesional Comercial Senior."
GENERAR_PDF = True                             # además del Word, guarda el PDF (usa Word de tu PC)

# --- Correo final (paso 3): sale desde tu cuenta, con los Word adjuntos para la firma de Gerente ---
CUENTA_CORREO = "analista@empresa.com"
PARA = ["contacto2@empresa.com", "contabilidad@empresa.com", "contacto3@empresa.com",
        "contabilidad2@empresa.com"]
CC = ["jefe@empresa.com", "contacto1@empresa.com"]   # 09-11-2026: se quitó a Analista anterior (ya no está en el cargo)
ASUNTO = "FACTURACIÓN BSC REGIONAL_B {emision}"          # {emision} = 2609 (mes de facturación Comercializadora)

# --- Correo a la REGIONAL (paso 4): uno por municipio, cuando ya tienes la factura y el oficio firmado ---
REGIONAL_PARA = ["firmante@empresa.com", "desarrollo@empresa.com"]
REGIONAL_CC = ["jefe@empresa.com", "contacto5@empresa.com", "contacto2@empresa.com",
               "contacto3@empresa.com", "contacto1@empresa.com"]
REGIONAL_SALUDO = "Buen día Firmante"
REGIONAL_ASUNTO = "Factura subsidios {municipio} - Servicio {mes_servicio} emisión {mes_emision}"

# Documentos de soporte: déjalos en  subsidio_contribucion_regional_b\soportes_regional\
# (cuando te den uno nuevo, solo agrégalo: la herramienta usa el MÁS RECIENTE de cada tipo).
# (texto en el correo, palabras para reconocer el archivo, días de vigencia o None si no vence)
SOPORTES = [
    ("Certificado de aportes de seguridad social y parafiscales", ["ssocial", "seguridad social", "aportes"], 31),
    ("Certificado Junta central de Contadores", ["junta central", "jcc", "antecedentes"], 90),
    ("Tarjeta profesional", ["tarjeta"], None),
    ("Cedula de Ciudadanía", ["cedula"], None),
    ("Certificación Bancaria", ["bancari"], 30),
    ("RUT - la Empresa", ["rut"], 30),
    ("CAMARA DE COMERCIO- la Empresa", ["camara", "comercio"], 30),
]


# ============================================================
# REVISIÓN DE SOPORTES Y CORREO DE SOLICITUD (opción S del menú)
# ============================================================
# Revisa los soportes de las DOS empresas y arma un borrador pidiendo SOLO lo que falta, está vencido o por vencer.
# Regional B usa CARPETA_SOPORTES y SOPORTES (arriba). Regional A usa esta carpeta y esta lista:
CARPETA_SOPORTES_REGIONAL_A = elegir(RAIZ / "regional_a" / "subsidio_contribucion" / "soportes")
# Lista tomada del oficio remisorio de septiembre (GC-2026-0000), que repite lo que exige la Auditoría externa:
#   "Certificado de cámara de comercio actualizado y RUT" · "Certificación bancaria inferior a dos (2) meses de expedición"
SOPORTES_REGIONAL_A = [
    ("Certificado de Cámara de Comercio actualizado", ["camara", "comercio"], 30),          # ❓ 30 días = regla usual
    ("RUT actualizado", ["rut"], 30),                                                       # ❓ 30 días = regla usual
    ("Certificación bancaria de la cuenta centralizadora (banco – fondo de solidaridad)",
     ["bancari", "centralizadora", "banco"], 60),                                       # oficio: menos de 2 meses
]
EMPRESA_REGIONAL_B = "la Empresa (Regional B – NIT 900.000.000-0)"
EMPRESA_REGIONAL_A = "la Empresa (Regional A – NIT 900.000.000-0)"

# Se avisa "POR VENCER" cuando faltan estos días o menos
AVISO_DIAS = 7
# Lo que NO se pide aunque falte (no vence y ya lo tienes siempre): se puede vaciar la lista
NO_PEDIR = ["Tarjeta profesional", "Cedula de Ciudadanía"]

# 04-11-2026: Contabilidad indicó que estos soportes se piden directamente a Contabilidad
SOPORTES_PARA = ["contabilidad2@empresa.com", "contabilidad3@empresa.com", "radicacion@empresa.com"]
SOPORTES_CC = []
SOPORTES_SALUDO = "Buen día, Analista, Contabilidad y Radicación:"
SOPORTES_ASUNTO = "Solicitud de soportes – Cobro de subsidios y contribuciones {mes} {anio} (Regional A y Regional B)"
# Cómo se nombra cada documento de Regional B en el correo a Radicación y Contabilidad ({mes} = mes que se cobra)
NOMBRE_EN_SOLICITUD = {
    "Certificado de aportes de seguridad social y parafiscales":
        "Certificación del revisor fiscal del pago de seguridad social y parafiscales del mes de {mes}",
    "Certificado Junta central de Contadores": "Certificado de la Junta Central de Contadores del revisor fiscal",
    "Tarjeta profesional": "Tarjeta profesional del revisor fiscal",
    "Cedula de Ciudadanía": "Cédula de ciudadanía del revisor fiscal",
    "Certificación Bancaria": "Certificación bancaria actualizada",
    "RUT - la Empresa": "RUT actualizado",
    "CAMARA DE COMERCIO- la Empresa": "Certificado de Cámara de Comercio actualizado",
}
