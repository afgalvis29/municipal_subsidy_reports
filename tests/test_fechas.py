"""Fechas del oficio y periodos con rezago de facturación."""
import datetime as dt

from modulos import fechas as F


def test_fecha_del_oficio_en_letras():
    assert F.fecha_oficio(dt.date(2026, 11, 13)) == "trece (13) de noviembre de dos mil veintiséis (2026)"


def test_rezago_de_dos_meses_cruza_el_anio():
    assert F.mes_menos(2026, 1, 2) == (2025, 11)


def test_ultimo_dia_bisiesto_y_aamm():
    assert F.ultimo_dia(2028, 2) == 29
    assert F.aamm(2026, 7) == "2607"
