"""Tests del conversor Mis Comprobantes Emitidos → Libro IVA Ventas (JP). Datos inventados."""
from __future__ import annotations

import io
from datetime import datetime

import pandas as pd
import xlrd
from openpyxl import Workbook

from src import ventas_jp as V

ENCAB = ["Fecha", "Tipo", "Punto de Venta", "Número Desde", "Número Hasta", "Cód. Autorización",
         "Tipo Doc. Receptor", "Nro. Doc. Receptor", "Denominación Receptor", "Tipo Cambio", "Moneda",
         "Imp. Neto Gravado IVA 0%", "Neto Grav. IVA 0%", "Neto Gravado Total", "Neto No Gravado",
         "Op. Exentas", "Otros Tributos", "Total IVA", "Imp. Total"]


def _cuit(base10: str) -> str:
    suma = sum(int(x) * p for x, p in zip(base10, (5, 4, 3, 2, 7, 6, 5, 4, 3, 2)))
    dv = 11 - suma % 11
    dv = 0 if dv == 11 else 9 if dv == 10 else dv
    return base10 + str(dv)


CUIT_OK = _cuit("3071234567")
CUIT_MAL = CUIT_OK[:10] + str((int(CUIT_OK[10]) + 1) % 10)


def _fila(fecha, tipo, pv, nro, tdoc, ndoc, razon, neto, iva, total, tc=1, nng=0, exe=0, neto0=0):
    d = dict.fromkeys(ENCAB, None)
    d.update({"Fecha": fecha, "Tipo": tipo, "Punto de Venta": pv, "Número Desde": nro, "Número Hasta": nro,
              "Tipo Doc. Receptor": tdoc, "Nro. Doc. Receptor": ndoc, "Denominación Receptor": razon,
              "Tipo Cambio": tc, "Moneda": "$", "Neto Grav. IVA 0%": neto0, "Neto Gravado Total": neto,
              "Neto No Gravado": nng, "Op. Exentas": exe, "Total IVA": iva, "Imp. Total": total})
    return [d[h] for h in ENCAB]


def _xlsx(filas, titulo=True) -> bytes:
    wb = Workbook()
    ws = wb.active
    if titulo:
        ws.append([f"Mis Comprobantes Emitidos - CUIT {CUIT_OK}"])
    ws.append(ENCAB)
    for f in filas:
        ws.append(f)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


FILAS = [
    _fila(datetime(2026, 11, 5), "6 - Factura B", 3, 20, "DNI", "30111222", "", 1000, 210, 1210),
    _fila(datetime(2026, 11, 3), "1 - Factura A", 3, 15, "CUIT", CUIT_OK, "CLIENTE UNO SA", 1000, 210, 1210),
    _fila("02/11/2026", "3 - Nota de Crédito A", 3, 4, "CUIT", CUIT_OK, "CLIENTE UNO SA", 100, 21, 121),
    # nota de débito sin IVA: el neto al 0 % ya está en Neto Gravado Total (no duplicar)
    _fila(datetime(2026, 11, 3), "2 - Nota de Débito A", 3, 2, "CUIT", CUIT_MAL, "", 500, 0, 500, neto0=500),
    # factura en dólares
    _fila(datetime(2026, 11, 10), "1 - Factura A", 4, 1, "CUIT", CUIT_OK, "CLIENTE UNO SA", 100, 21, 121, tc=1000),
    _fila(datetime(2026, 11, 11), "6 - Factura B", 3, 21, "CUIT", "20111222333", "MONOTRIBUTISTA", 50, 10.5, 60.5),
    _fila(datetime(2026, 11, 12), "6 - Factura B", 3, 22, "Sin identificar", "0", "", 10, 2.1, 12.1),
    _fila(datetime(2026, 11, 12), "11 - Factura C", 5, 1, "DNI", "1", "X", 10, 0, 10),
    _fila(datetime(2026, 11, 13), "11 - Factura C", 5, 2, "DNI", "1", "X", 10, 0, 10),
    # descuadre a propósito
    _fila(datetime(2026, 11, 14), "8 - Nota de Crédito B", 3, 1, "DNI", "30111222", "PERSONA", 100, 21, 130),
    [None] * len(ENCAB),
]


def test_lee_con_y_sin_titulo():
    assert len(V.leer_mis_comprobantes(_xlsx(FILAS))) == 10
    assert len(V.leer_mis_comprobantes(_xlsx(FILAS, titulo=False))) == 10


def test_conversion_y_avisos():
    salida, av = V.convertir(V.leer_mis_comprobantes(_xlsx(FILAS)))
    assert len(salida) == 8
    assert av["no_exportados"] == {"11 - Factura C": 2}
    # orden: fecha, Tipo Com, número
    assert list(salida["Fecha"])[:3] == ["02/11/2026", "03/11/2026", "03/11/2026"]
    assert list(salida["Tipo Com"])[1:3] == [5, 9]
    nd = salida[salida["Tipo Com"] == 9].iloc[0]
    assert (nd["S/IVA"], nd["IVA"], nd["TOTAL"]) == (500, 0, 500)          # sin duplicar el 0 %
    assert nd["Razon social"] == f"SIN NOMBRE CUIT {CUIT_MAL}" and nd["Sit"] == "RI"
    usd = salida[(salida["PV"] == 4)].iloc[0]
    assert (usd["S/IVA"], usd["IVA"], usd["TOTAL"]) == (100000, 21000, 121000)
    nc = salida[salida["Tipo Com"] == 6].iloc[0]
    assert nc["TOTAL"] == 121                                             # NC en positivo
    fb = salida[salida["Tipo Com"] == 7].set_index("Nº")
    assert fb.loc[20, "Razon social"] == "CONSUMIDOR FINAL" and fb.loc[20, "Sit"] == "CF"
    assert fb.loc[21, "Sit"] == "M" and fb.loc[21, "Razon social"] == "MONOTRIBUTISTA"
    assert fb.loc[22, "Sit"] == "CF" and fb.loc[22, "CUIT"] == 0
    assert [a["Nº"] for a in av["sin_nombre"]] == [2]
    assert [a["CUIT"] for a in av["cuit_invalido"]] == [CUIT_MAL]
    assert [a["Nº"] for a in av["descuadre"]] == [1] and av["descuadre"][0]["Diferencia"] == -9


def test_tabla_editable():
    tabla = V.TABLA_TIPOS.copy()
    tabla.loc[len(tabla)] = {"codigo_arca": 11, "comprobante": "Factura C", "tipo_com": 99, "sigla": "FC",
                             "letra": "B"}
    salida, av = V.convertir(V.leer_mis_comprobantes(_xlsx(FILAS)), tabla)
    assert (salida["Tipo Com"] == 99).sum() == 2 and not av["no_exportados"]


def test_xls_formato_exacto():
    salida, _ = V.convertir(V.leer_mis_comprobantes(_xlsx(FILAS)))
    anio, mes = V.mes_predominante(salida)
    assert (anio, mes) == (2026, 11)
    assert V.nombre_archivo(anio, mes) == "Libro IVA Ventas 11-2026.xls"
    datos = V.escribir_xls(salida, anio, mes)
    assert datos[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"           # Excel 97-2003 (OLE)
    wb = xlrd.open_workbook(file_contents=datos)
    assert wb.sheet_names() == ["FISCAL_A"]
    sh = wb.sheet_by_index(0)
    assert sh.cell_value(0, 0) == "FACT. FISCAL A MES DE NOV 2026"
    assert sh.row_values(1) == V.SALIDA
    assert sh.nrows == 2 + len(salida)
    assert sh.cell_type(2, 0) == xlrd.XL_CELL_TEXT and sh.cell_value(2, 0) == "02/11/2026"
    for col in (1, 2, 5, 6, 7, 8, 9):
        assert sh.cell_type(2, col) == xlrd.XL_CELL_NUMBER


def test_varios_archivos_y_resumen():
    oct_ = [_fila(datetime(2026, 10, 1), "1 - Factura A", 3, 1, "CUIT", CUIT_OK, "CLIENTE UNO SA", 10, 2.1, 12.1)]
    r = V.procesar_archivos([("nov.xlsx", _xlsx(FILAS)), ("oct.xlsx", _xlsx(oct_)), ("roto.xlsx", b"no")])
    assert set(k for k in r["meses"] if isinstance(k[0], int)) == {(2026, 11), (2026, 10)}
    assert [n for n, _ in r["errores"]] == ["roto.xlsx"]
    res = V.resumen(r["meses"][(2026, 11)]["salida"]).set_index("Comprobante")
    assert res.loc["FB", "Cantidad"] == 3 and res.loc["NCA", "Cantidad"] == 1
    # total con NC restando: 1210 + 121000 + 500 + 1210 + 60.5 + 12.1 − 121 − 130
    assert res.loc["Total (NC restan)", "TOTAL"] == round(1210 + 121000 + 500 + 1210 + 60.5 + 12.1 - 121 - 130, 2)
    import zipfile
    z = zipfile.ZipFile(io.BytesIO(V.zip_meses(r["meses"])))
    assert sorted(z.namelist()) == ["Libro IVA Ventas 10-2026.xls", "Libro IVA Ventas 11-2026.xls"]


def test_cuit_valido():
    assert V.cuit_valido(CUIT_OK) and not V.cuit_valido(CUIT_MAL)
    assert V.cuit_valido(f"{CUIT_OK[:2]}-{CUIT_OK[2:10]}-{CUIT_OK[10]}")
    assert not V.cuit_valido("123")
