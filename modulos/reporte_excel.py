"""Excel 'Reporte x Conceptos Subsidio Contribución <Municipio> EMISIÓN <aamm>.xlsx' y su lectura en el paso 2."""
from collections import defaultdict

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .comercializadora import COLUMNAS

MONEDA = '"$"\\ #,##0.00;[Red]\\-"$"\\ #,##0.00'
AZUL = PatternFill("solid", start_color="4472C4")
AZUL_CLARO = PatternFill("solid", start_color="DCE6F1")
AMARILLO = PatternFill("solid", start_color="FFF2CC")
BLANCO_B = Font(name="Aptos Narrow", bold=True, color="FFFFFF")
NEGRITA = Font(name="Aptos Narrow", bold=True)
NORMAL = Font(name="Aptos Narrow")
ANCHOS = [13, 11, 9, 32, 34, 19, 9, 13, 17, 23, 22, 24, 15]
ORDEN_CLASE = ["COMERCIAL", "INDUSTRIAL", "OFICIAL", "RESIDENCIAL"]


def balance(filas):
    """Lo mismo que la tabla dinámica: por clase y estrato -> cantidad, costo fijo, variable, sub contribución."""
    g = defaultdict(lambda: [0, 0, 0, 0])
    for f in filas:
        k = (f["D_CLASE_SERVICIO"], f["ESTRATO"])
        g[k][0] += 1
        g[k][1] += f["COSTO FIJO"] or 0
        g[k][2] += f["COSTO VARIABLE "] or 0
        g[k][3] += f["VALOR SUB CONTRIBUCIÓN"] or 0
    orden = lambda k: (ORDEN_CLASE.index(k[0]) if k[0] in ORDEN_CLASE else 99, str(k[0]),
                       k[1] if isinstance(k[1], (int, float)) else 999, str(k[1]))
    filas_b = [(c, e, *g[(c, e)]) for c, e in sorted(g, key=orden)]
    total = ("TOTAL", "", *[sum(x[i] for x in filas_b) for i in range(2, 6)])
    return filas_b, total


def _encabezado(ws, fila, textos):
    for j, t in enumerate(textos, 1):
        c = ws.cell(fila, j, t)
        c.font, c.fill = BLANCO_B, AZUL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def escribir(ruta, municipio, filas, alertas, info):
    wb = Workbook()
    ws = wb.active
    ws.title = municipio
    _encabezado(ws, 1, COLUMNAS)
    for i, f in enumerate(filas, 2):
        for j, col in enumerate(COLUMNAS, 1):
            if col == "VR FACT TARIFA PLENA":
                v = f"=H{i}+I{i}+J{i}"
            elif col == "VR TOTAL FACT":
                v = f"=K{i}+L{i}"
            else:
                v = f[col]
            c = ws.cell(i, j, v)
            c.font = NORMAL
            if j >= 8:
                c.number_format = MONEDA
    for j, w in enumerate(ANCHOS, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:M{len(filas) + 1}"

    # --- Balance (lo mismo que la tabla dinámica, con fórmulas: si editas una fila, se actualiza) ---
    b = wb.create_sheet("Balance")
    b["A1"] = f"Balance subsidios y contribuciones {municipio} — servicio {info['servicio_texto']} " \
              f"(facturación Comercializadora {info['emision_texto']})"
    b["A1"].font = Font(name="Aptos Narrow", bold=True, size=12)
    b["A2"] = ("Se calcula con fórmulas sobre la hoja de datos. Si cambias la clase o el estrato de una fila allá, "
               "este cuadro cambia solo. El paso 2 vuelve a calcularlo desde los datos para el oficio.")
    b["A2"].font = Font(name="Aptos Narrow", italic=True, color="808080")
    enc = ["D_CLASE_SERVICIO", "ESTRATO", "CANTIDAD", "COSTO FIJO", "COSTO VARIABLE", "VALOR SUB CONTRIBUCIÓN"]
    _encabezado(b, 4, enc)
    filas_b, _ = balance(filas)
    h = f"'{municipio}'!"
    r = 5
    for clase, estrato, *_ in filas_b:
        b.cell(r, 1, clase).font = NEGRITA
        b.cell(r, 1).fill = AZUL_CLARO
        b.cell(r, 2, estrato)
        crit = f'{h}$F:$F,$A{r},{h}$G:$G,$B{r}'
        b.cell(r, 3, f"=COUNTIFS({crit})")
        b.cell(r, 4, f"=SUMIFS({h}$H:$H,{crit})")
        b.cell(r, 5, f"=SUMIFS({h}$I:$I,{crit})")
        b.cell(r, 6, f"=SUMIFS({h}$L:$L,{crit})")
        r += 1
    b.cell(r, 1, "TOTAL").font = NEGRITA
    for j, col in ((3, "C"), (4, "D"), (5, "E"), (6, "F")):
        b.cell(r, j, f"=SUM({col}5:{col}{r - 1})").font = NEGRITA
    b.cell(r + 1, 1, "Control: filas del reporte").font = Font(name="Aptos Narrow", italic=True, color="808080")
    b.cell(r + 1, 3, f"=COUNTA({h}$C:$C)-1")
    b.cell(r + 2, 1, "Control: suma VALOR SUB CONTRIBUCIÓN de todas las filas").font = \
        Font(name="Aptos Narrow", italic=True, color="808080")
    b.cell(r + 2, 6, f"=SUM({h}$L:$L)")
    linea = Side(style="medium", color="4472C4")
    for fila_c in b.iter_rows(min_row=5, max_row=r + 2, min_col=1, max_col=6):
        for c in fila_c:
            if c.column >= 4:
                c.number_format = MONEDA
            if c.row == r:
                c.border = Border(top=linea, bottom=linea)
    for j, w in enumerate([20, 10, 11, 18, 18, 24], 1):
        b.column_dimensions[get_column_letter(j)].width = w

    # --- Validaciones ---
    v = wb.create_sheet("Validaciones")
    cols = ["IDU", "NOMBRE", "ASEO_CLS", "ESTRATO", "COSTO FIJO", "COSTO VARIABLE", "VALOR SUB CONTRIBUCIÓN",
            "Regla", "Qué hizo la herramienta"]
    _encabezado(v, 1, cols)
    for i, a in enumerate(alertas, 2):
        for j, col in enumerate(cols, 1):
            c = v.cell(i, j, a.get(col))
            if 5 <= j <= 7:
                c.number_format = MONEDA
            if a.get("Qué hizo la herramienta", "").startswith("Nada"):
                c.fill = AMARILLO
    if not alertas:
        v["A2"] = "Sin novedades: ninguna fila rompe las reglas."
    for j, w in enumerate([10, 32, 10, 9, 14, 16, 22, 55, 38], 1):
        v.column_dimensions[get_column_letter(j)].width = w

    # --- Info ---
    o = wb.create_sheet("Info")
    datos = [("Archivo Comercializadora", info["archivo_comercializadora"]), ("Facturación Comercializadora (emisión)", info["emision_texto"]),
             ("Servicio prestado (FECHA_CORTE)", f"{info['servicio_texto']} ({info['fecha_corte']})"),
             ("Generado", info["generado"])]
    for i, (k, val) in enumerate(datos, 1):
        o.cell(i, 1, k).font = NEGRITA
        c = o.cell(i, 2, val)
        if isinstance(val, (int, float)):
            c.number_format = MONEDA
    o.column_dimensions["A"].width = 50
    o.column_dimensions["B"].width = 60
    wb.save(ruta)


def leer(ruta, municipio):
    """Paso 2: lee la hoja de datos (como la dejaste después de revisarla) -> filas para el balance."""
    wb = load_workbook(ruta, read_only=True, data_only=True)
    hoja = next((h for h in wb.sheetnames if h.strip().upper() == municipio), wb.sheetnames[0])
    filas = list(wb[hoja].iter_rows(values_only=True))
    wb.close()
    enc = [str(x).strip().upper() if x is not None else "" for x in filas[0]]

    def i(nombre):
        return enc.index(nombre)
    ic, ie, inu = i("D_CLASE_SERVICIO"), i("ESTRATO"), i("IDU")
    ifi, iva, isu = i("COSTO FIJO"), i("COSTO VARIABLE"), i("VALOR SUB CONTRIBUCIÓN")
    out = []
    for f in filas[1:]:
        if f[inu] in (None, ""):
            continue
        out.append({"D_CLASE_SERVICIO": str(f[ic] or "").strip().upper(), "ESTRATO": f[ie],
                    "COSTO FIJO": f[ifi] or 0, "COSTO VARIABLE ": f[iva] or 0, "VALOR SUB CONTRIBUCIÓN": f[isu] or 0})
    return out
