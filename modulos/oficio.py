"""Llena el oficio remisorio (Word) a partir de la plantilla del municipio.

Cambia solo lo que cambia cada mes (lo que estaba resaltado en amarillo):
  Radicado, fecha del oficio, mes del Asunto, periodo del servicio, mes de facturación Comercializadora, valor,
  y reemplaza la imagen del balance por una TABLA de Word (se puede editar si hace falta).
"""
import copy

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

ANCHOS_CM = [3.0, 1.6, 1.8, 3.0, 3.0, 3.4]   # = 15,8 cm (ancho útil de la hoja)

from .fechas import MESES, fecha_oficio, ultimo_dia


def pesos(v):
    """-12345678 -> '-$ 12.345.678,00' (formato colombiano)"""
    t = f"{abs(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("-" if v < 0 else "") + "$ " + t


def _texto(p, texto, resaltar=False):
    """Deja el párrafo con UN solo run (con el formato del primero) y ese texto."""
    runs = p.runs
    if not runs:
        p.add_run(texto)
        return p.runs[0]
    for r in runs[1:]:
        r._r.getparent().remove(r._r)
    runs[0].text = texto
    if resaltar:
        runs[0].font.highlight_color = WD_COLOR_INDEX.YELLOW
    return runs[0]


def _run_como(p, modelo, texto, bold=None):
    r = copy.deepcopy(modelo._r)
    p._p.append(r)
    nuevo = p.runs[-1]
    nuevo.text = texto
    if bold is not None:
        nuevo.bold = bold
    return nuevo


def _sombra(celda, color):
    tcPr = celda._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color)
    tcPr.append(shd)


def _bordes(tabla, color="8EA9DB"):
    tblPr = tabla._tbl.tblPr
    b = OxmlElement("w:tblBorders")
    for lado in ("top", "left", "bottom", "right", "insideH", "insideV"):
        e = OxmlElement(f"w:{lado}")
        e.set(qn("w:val"), "single")
        e.set(qn("w:sz"), "4")
        e.set(qn("w:color"), color)
        b.append(e)
    tblPr.append(b)


def _tabla_balance(doc, filas_b, total, fuente):
    enc = ["D_CLASE_SERVICIO", "ESTRATO", "CANTIDAD", "COSTO FIJO", "COSTO VARIABLE", "VALOR SUB CONTRIBUCIÓN"]
    t = doc.add_table(rows=1, cols=len(enc))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    _bordes(t)

    def poner(celda, texto, bold=False, color=None, derecha=False, blanco=False):
        p = celda.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        if derecha:
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        r = p.add_run(texto)
        r.font.size = Pt(8)
        r.font.name = fuente
        r.bold = bold
        if blanco:
            r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        elif color:
            r.font.color.rgb = color
    t.autofit = False
    lay = OxmlElement("w:tblLayout")
    lay.set(qn("w:type"), "fixed")
    t._tbl.tblPr.append(lay)
    for j, e in enumerate(enc):
        poner(t.rows[0].cells[j], e, bold=True, blanco=True)
        _sombra(t.rows[0].cells[j], "4472C4")
    rojo = RGBColor(0xFF, 0x00, 0x00)
    for fila in list(filas_b) + [total]:
        clase, estrato, cant, cf, cv, sub = fila
        es_total = clase == "TOTAL"
        c = t.add_row().cells
        poner(c[0], str(clase), bold=True)
        if not es_total:
            _sombra(c[0], "DCE6F1")
        es_num = isinstance(estrato, (int, float))
        poner(c[1], "" if estrato is None else str(int(estrato) if es_num else estrato), derecha=es_num)
        poner(c[2], f"{int(cant)}", bold=es_total, derecha=True)
        poner(c[3], pesos(cf), bold=es_total, derecha=True)
        poner(c[4], pesos(cv), bold=es_total, derecha=True)
        poner(c[5], pesos(sub), bold=es_total, derecha=True, color=rojo if sub < 0 else None)
    for fila in t.rows:                       # anchos fijos (cm) para que los valores no se partan
        for celda, ancho in zip(fila.cells, ANCHOS_CM):
            celda.width = Cm(ancho)
    for col, ancho in zip(t.columns, ANCHOS_CM):
        col.width = Cm(ancho)
    return t


def llenar(plantilla, destino, *, radicado, hoy, servicio, emision, filas_b, total, proyecto):
    """servicio = (2026, 7)  emision = (2026, 9). Devuelve lista de avisos (lo que no encontró en la plantilla)."""
    doc = Document(plantilla)
    avisos = []
    s_anio, s_mes = servicio
    mes_s, mes_e = MESES[s_mes - 1], MESES[emision[1] - 1]
    valor = abs(total[5])
    hecho = set()
    for p in doc.paragraphs:
        txt = p.text.strip()
        if txt.startswith("Radicado:"):
            r = _texto(p, "Radicado: ")
            _run_como(p, r, radicado or "GC-____-____")
            if not radicado:
                p.runs[-1].font.highlight_color = WD_COLOR_INDEX.YELLOW
            hecho.add("radicado")
        elif txt.startswith("Regional B,"):
            _texto(p, f"Regional B, {fecha_oficio(hoy)}")
            hecho.add("fecha")
        elif txt.startswith("Por medio de la presente"):
            r = _texto(p, "Por medio de la presente, nos permitimos remitir la factura de cobro correspondiente al "
                          "balance de subsidios y aportes solidarios del servicio público de servicio, correspondiente al "
                          f"período comprendido entre el 1 de {mes_s} y el {ultimo_dia(s_anio, s_mes)} de {mes_s} de "
                          f"{s_anio}. Con facturación emitida en el mes de {mes_e} {emision[0]}, por valor de ")
            r.bold = False
            _run_como(p, r, pesos(valor), bold=True)
            hecho.add("valor")
        elif txt.startswith("Proyecto:") and proyecto:
            _texto(p, proyecto)
    for t in doc.tables:
        for fila in t.rows:
            for c in fila.cells:
                if c.text.strip().startswith("Balance de Subsidios"):
                    _texto(c.paragraphs[0], f"Balance de Subsidios y Aportes Solidarios – {mes_s.upper()} {s_anio}")
                    hecho.add("asunto")

    # tabla del balance: va donde estaba la imagen, debajo de "El detalle del balance..."
    parrafos = doc.paragraphs
    i_ancla = next((i for i, p in enumerate(parrafos) if p.text.strip().startswith("El detalle del balance")), None)
    if i_ancla is None:
        avisos.append("No encontré 'El detalle del balance...': la tabla quedó al final del documento")
        ancla = parrafos[-1]
    else:
        ancla = parrafos[i_ancla]
        for p in parrafos[i_ancla + 1:]:             # quitar la imagen vieja (hasta "Atentamente")
            if p.text.strip().startswith("Atentamente"):
                break
            if p._p.xpath(".//w:drawing") or p._p.xpath(".//w:pict"):
                p._p.getparent().remove(p._p)
                hecho.add("imagen")
    fuente = next((r.font.name for p in parrafos for r in p.runs if r.font.name), None) or "Tahoma"
    tabla = _tabla_balance(doc, filas_b, total, fuente)
    vacio = OxmlElement("w:p")
    ancla._p.addnext(vacio)
    vacio.addnext(tabla._tbl)
    for k, nombre in (("radicado", "Radicado"), ("fecha", "fecha"), ("valor", "párrafo del valor"),
                      ("asunto", "Asunto")):
        if k not in hecho:
            avisos.append(f"No encontré el {nombre} en la plantilla: revísalo a mano")
    doc.save(destino)
    return avisos


def a_pdf(docx, pdf):
    """Word de tu PC -> PDF. Si falla, solo avisa (el Word ya quedó)."""
    import win32com.client
    word = win32com.client.DispatchEx("Word.Application")
    word.Visible = False
    try:
        d = word.Documents.Open(str(docx), ReadOnly=True)
        d.SaveAs2(str(pdf), FileFormat=17)
        d.Close(False)
    finally:
        word.Quit()
