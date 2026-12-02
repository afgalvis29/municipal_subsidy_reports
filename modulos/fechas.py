"""Fechas y números en letras para el oficio."""
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
         "noviembre", "diciembre"]
_UNI = ["cero", "uno", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", "nueve", "diez", "once", "doce",
        "trece", "catorce", "quince", "dieciséis", "diecisiete", "dieciocho", "diecinueve", "veinte", "veintiuno",
        "veintidós", "veintitrés", "veinticuatro", "veinticinco", "veintiséis", "veintisiete", "veintiocho",
        "veintinueve"]
_DEC = {3: "treinta", 4: "cuarenta", 5: "cincuenta", 6: "sesenta", 7: "setenta", 8: "ochenta", 9: "noventa"}
_CEN = {1: "ciento", 2: "doscientos", 3: "trescientos", 4: "cuatrocientos", 5: "quinientos", 6: "seiscientos",
        7: "setecientos", 8: "ochocientos", 9: "novecientos"}


def letras(n):
    """0..9999 en letras: 11 -> 'once', 2026 -> 'dos mil veintiséis'."""
    if n < 30:
        return _UNI[n]
    if n < 100:
        d, u = divmod(n, 10)
        return _DEC[d] + (f" y {_UNI[u]}" if u else "")
    if n < 1000:
        c, r = divmod(n, 100)
        if n == 100:
            return "cien"
        return _CEN[c] + (f" {letras(r)}" if r else "")
    m, r = divmod(n, 1000)
    return ("mil" if m == 1 else f"{letras(m)} mil") + (f" {letras(r)}" if r else "")


def fecha_oficio(d):
    """13/10/2026 -> 'trece (13) de octubre de dos mil veintiséis (2026)'"""
    return f"{letras(d.day)} ({d.day}) de {MESES[d.month - 1]} de {letras(d.year)} ({d.year})"


def mes_menos(anio, mes, n):
    total = anio * 12 + (mes - 1) - n
    return total // 12, total % 12 + 1


def ultimo_dia(anio, mes):
    import calendar
    return calendar.monthrange(anio, mes)[1]


def aamm(anio, mes):
    return f"{anio % 100:02d}{mes:02d}"
