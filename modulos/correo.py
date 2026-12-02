"""Cuerpo del correo final (HTML, igual al de Facturación) y borrador en Outlook."""
from html import escape

F = "font-family:Aptos,Calibri,sans-serif;font-size:11pt"
CELDA = "border:1px solid #8EA9DB;padding:1px 6px;white-space:nowrap;font-family:Aptos Narrow,Calibri,sans-serif;font-size:10pt"


def pesos_corto(v):
    """12345678 -> '$12.345.678' (como en el correo)"""
    return ("-" if v < 0 else "") + "$" + f"{abs(round(v)):,}".replace(",", ".")


def pesos_tabla(v):
    t = f"{abs(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return ("-" if v < 0 else "") + "$ " + t


def tabla(balance):
    enc = ["D_CLASE_SERVICIO", "ESTRATO", "CANTIDAD", "COSTO FIJO", "COSTO VARIABLE", "VALOR SUB CONTRIBUCIÓN"]
    h = "".join(f"<th style='{CELDA};background:#4472C4;color:white;text-align:left'>{e}</th>" for e in enc)
    filas = []
    for clase, estrato, cant, cf, cv, sub in balance:
        total = clase == "TOTAL"
        b = "font-weight:bold;" if total else ""
        rojo = "color:red;" if sub < 0 else ""
        fondo = "" if total else "background:#DCE6F1;"
        filas.append(
            f"<tr><td style='{CELDA};{b}{fondo}font-weight:bold'>{escape(str(clase))}</td>"
            f"<td style='{CELDA};text-align:right'>{'' if estrato in (None, '') else estrato}</td>"
            f"<td style='{CELDA};{b}text-align:right'>{cant}</td>"
            f"<td style='{CELDA};{b}text-align:right'>{pesos_tabla(cf)}</td>"
            f"<td style='{CELDA};{b}text-align:right'>{pesos_tabla(cv)}</td>"
            f"<td style='{CELDA};{b}{rojo}text-align:right'>{pesos_tabla(sub)}</td></tr>")
    return f"<table style='border-collapse:collapse'><tr>{h}</tr>{''.join(filas)}</table>"


def cuerpo(resumen, mes_servicio, mes_emision, anio_emision):
    p = lambda t: f"<p style='{F};margin:0'>{t}</p>"
    vacio = p("&nbsp;")
    partes = [p("Cordial saludo, Estimada Contabilidad."), vacio,
              p(f"Agradezco su gestión y apoyo con la emisión de la factura de subsidios de Regional B para el servicio "
                f"prestado en {mes_servicio} emisión de factura Comercializadora {mes_emision} {anio_emision % 100:02d}:"), vacio]
    for m, r in resumen.items():
        partes += [p(f"<b>Municipio de {m.title()}</b>"), vacio,
                   p(f"Valor a cobrar: <b>{pesos_corto(r['valor'])}</b>"), vacio,
                   p(f"En la observación indicar: {escape(r['observacion'])}"), vacio,
                   tabla(r["balance"]), vacio, vacio]
    partes += [p("Estimado Dr. <b>Gerente </b>, agradezco su colaboración y gestión con la firma de los "
                 "oficios remisorios para el cobro de los valores anteriormente referenciados."), vacio,
               p("Cordialmente,"), vacio]
    return "<div>" + "".join(partes) + "</div>"


def crear_borrador(cuenta, para, cc, asunto, html, adjuntos):
    """Crea el correo desde `cuenta`, lo deja en Borradores y lo ABRE. Nunca lo envía."""
    import win32com.client
    app = win32com.client.Dispatch("Outlook.Application")
    ns = app.GetNamespace("MAPI")
    mail = app.CreateItem(0)
    for c in ns.Accounts:
        if (c.SmtpAddress or "").lower() == cuenta.lower():
            try:
                mail.SendUsingAccount = c
            except Exception:
                mail._oleobj_.Invoke(*(64209, 0, 8, 0, c))
            break
    mail.To = "; ".join(para)
    mail.CC = "; ".join(cc)
    mail.Subject = asunto
    mail.Display()                                   # Outlook pone tu firma
    actual = mail.HTMLBody
    pos = actual.lower().find("<body")
    pos = actual.find(">", pos) + 1 if pos >= 0 else 0
    mail.HTMLBody = actual[:pos] + html + actual[pos:]
    for a in adjuntos:
        mail.Attachments.Add(str(a))
    mail.Save()
    return mail
