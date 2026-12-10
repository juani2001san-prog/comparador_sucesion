"""Salida en Excel de los estados contables, lista para imprimir y presentar.

- exportar_excel(b): carátula, estados (comparativos si hay ejercicio anterior), notas y
  anexos. Sin controles ni papeles de trabajo. Totales con fórmulas.
- exportar_papeles_trabajo(b): controles y hoja de trabajo, para uso interno del estudio.

Basado en salida_excel.py del prototipo de Oregui; se agregan la columna del ejercicio
anterior, el Estado de Flujo de Efectivo, el Anexo I completo desde el cuadro de
amortizaciones, la nota de impuesto a las ganancias y los anexos de moneda extranjera
y costo de ventas.
"""
from __future__ import annotations

import io
import re
import unicodedata

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.page import PageMargins

TOL = 1.0
FUENTE = "Arial"
NUM = '#,##0;(#,##0);"-"'
F = lambda **k: Font(name=FUENTE, size=k.pop("size", 10), **k)  # noqa: E731
FINA = Side(style="thin")
DOBLE = Side(style="double")
ANCHO_TEXTO = 58
ANCHO_NUM = 18


# ---------------------------------------------------------------- utilidades
def _f(b, clave, defecto="(completar)"):
    return b.ficha.get(clave) or defecto


def _cols_comp(b):
    """Encabezados de importes: actual y, si hay comparativo, anterior."""
    return (b.cierre, b.cierre_anterior or "Ejercicio anterior") if b.anterior is not None else (b.cierre,)


def _hoja(wb, titulo, b, subtitulo, columnas=("Actual",), ancho_texto=ANCHO_TEXTO):
    ws = wb.create_sheet(titulo)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = ancho_texto
    for i, _ in enumerate(columnas):
        ws.column_dimensions[L(2 + i)].width = ANCHO_NUM
    ult = L(1 + len(columnas))
    ws.merge_cells(f"A1:{ult}1"); ws["A1"] = b.sociedad
    ws["A1"].font = F(bold=True, size=12); ws["A1"].alignment = Alignment(horizontal="center")
    ws.merge_cells(f"A2:{ult}2"); ws["A2"] = subtitulo
    ws["A2"].font = F(bold=True); ws["A2"].alignment = Alignment(horizontal="center")
    ws.merge_cells(f"A3:{ult}3")
    ws["A3"] = f"Ejercicio económico iniciado el {_f(b, 'inicio')} y finalizado el {b.cierre}"
    ws["A3"].alignment = Alignment(horizontal="center"); ws["A3"].font = F()
    ws.merge_cells(f"A4:{ult}4")
    comp = " - comparativo con el ejercicio anterior" if b.anterior is not None else ""
    ws["A4"] = f"Cifras expresadas en pesos en moneda homogénea del {b.cierre}{comp}"
    ws["A4"].alignment = Alignment(horizontal="center"); ws["A4"].font = F(italic=True, size=9)
    for i, c in enumerate(columnas):
        cel = ws.cell(6, 2 + i, c)
        cel.font = F(bold=True); cel.alignment = Alignment(horizontal="right", wrap_text=True)
        cel.border = Border(bottom=FINA)
    # impresión
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait" if len(columnas) <= 2 else "landscape"
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins = PageMargins(left=0.7, right=0.7, top=0.8, bottom=0.9)
    ws.print_options.horizontalCentered = True
    ws.oddFooter.left.text = f"Véase nuestro informe de fecha {_f(b, 'informe')}"
    ws.oddFooter.left.size = 8
    ws.oddFooter.right.text = "Página &P de &N"
    ws.oddFooter.right.size = 8
    ws.print_title_rows = "1:6"
    return ws


def _txt(ws, fila, texto, bold=False, sangria=0, italic=False):
    c = ws.cell(fila, 1, texto)
    c.font = F(bold=bold, italic=italic)
    c.alignment = Alignment(indent=sangria, wrap_text=True, vertical="top")
    return c


def _num(ws, fila, col, valor, bold=False, arriba=False, total=False):
    c = ws.cell(fila, col, valor)
    c.number_format = NUM; c.font = F(bold=bold)
    if arriba or total:
        c.border = Border(top=FINA, bottom=DOBLE if total else None)
    return c


def _parrafo(ws, fila, texto, ncols=1):
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=1 + ncols)
    _txt(ws, fila, texto)
    ws.row_dimensions[fila].height = 15 * (len(texto) // 95 + 1)
    return fila + 1


def _firmas(ws, fila, ncols=1, b=None):
    fila += 3
    ws.cell(fila, 1, "_______________________________").font = F()
    ws.cell(fila + 1, 1, b.ficha.get("cargo_firmante") or "Socio Gerente" if b else "Socio Gerente").font = F(size=9)
    col = 1 + ncols
    ws.cell(fila, col, "______________________").font = F()
    ws.cell(fila, col).alignment = Alignment(horizontal="right")
    ws.cell(fila + 1, col, "Contador Público").font = F(size=9)
    ws.cell(fila + 1, col).alignment = Alignment(horizontal="right")


def _norm(t):
    t = unicodedata.normalize("NFKD", str(t).lower())
    t = "".join(ch for ch in t if not unicodedata.combining(ch))
    return {w[:5] for w in re.split(r"[^a-z]+", t) if len(w) > 3}


def _r(v):
    return round(float(v)) if v is not None else 0


# ---------------------------------------------------------------- hojas
def _caratula(wb, b):
    ws = wb.create_sheet("Carátula")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 34; ws.column_dimensions["B"].width = 60
    ws.merge_cells("A3:B3"); ws["A3"] = b.sociedad
    ws["A3"].font = F(bold=True, size=16); ws["A3"].alignment = Alignment(horizontal="center")
    ws.merge_cells("A5:B5"); ws["A5"] = "ESTADOS CONTABLES"
    ws["A5"].font = F(bold=True, size=13); ws["A5"].alignment = Alignment(horizontal="center")
    ws.merge_cells("A6:B6")
    ws["A6"] = f"Ejercicio económico N° {_f(b, 'ejercicio_n')} iniciado el {_f(b, 'inicio')} y finalizado el {b.cierre}"
    ws["A6"].alignment = Alignment(horizontal="center"); ws["A6"].font = F()
    ws.merge_cells("A7:B7"); ws["A7"] = "Presentados en forma comparativa con el ejercicio anterior"
    ws["A7"].alignment = Alignment(horizontal="center"); ws["A7"].font = F(italic=True)
    datos = [
        ("Domicilio legal", _f(b, "domicilio")),
        ("Actividad principal", _f(b, "actividad")),
        ("CUIT", _f(b, "cuit")),
        ("Inscripción en DPPJ / Registro Público", _f(b, "inscripcion")),
        ("Fecha de vencimiento del contrato social", _f(b, "vencimiento")),
        ("Capital suscripto e integrado", _f(b, "capital")),
        ("Clasificación según RT 54", f"Entidad {_f(b, 'tamano')}"),
        ("Unidad de medida", f"Moneda homogénea del {b.cierre}"),
    ]
    for i, (k, v) in enumerate(datos):
        ws.cell(10 + 2 * i, 1, k).font = F(bold=True)
        c = ws.cell(10 + 2 * i, 2, v); c.font = F(); c.alignment = Alignment(wrap_text=True)
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
    ws.print_options.horizontalCentered = True


def _esp(wb, b):
    cols = _cols_comp(b)
    nc = len(cols)
    ws = _hoja(wb, "Situación patrimonial", b, "ESTADO DE SITUACIÓN PATRIMONIAL", cols)
    esp = b.esp()
    if b.anterior is not None:
        esp["anterior"] = esp["codigo"].map(b.anterior.esp().set_index("codigo")["importe"]).fillna(0.0)
    else:
        esp["anterior"] = 0.0
    esp = esp[(esp["importe"].abs() > TOL) | (esp["anterior"].abs() > TOL)]
    fila, refs = 8, {}
    nota = {r: i + 3 for i, r in enumerate(_rubros_con_nota(b))}
    for bloque, grupos in [("ACTIVO", ["ACTIVO CORRIENTE", "ACTIVO NO CORRIENTE"]),
                           ("PASIVO", ["PASIVO CORRIENTE", "PASIVO NO CORRIENTE"])]:
        _txt(ws, fila, bloque, bold=True); fila += 1
        subt = []
        for g in grupos:
            d = esp[esp["grupo"] == g]
            if d.empty:
                continue
            _txt(ws, fila, g.capitalize(), bold=True, sangria=1); fila += 1
            ini = fila
            for r in d.itertuples():
                ref = f" (Nota {nota[r.codigo]})" if r.codigo in nota else ""
                if r.codigo == "ANC_BIENES_USO":
                    ref = " (Anexo I)"
                _txt(ws, fila, f"{r.rubro}{ref}", sangria=2)
                _num(ws, fila, 2, _r(r.importe))
                if nc > 1:
                    _num(ws, fila, 3, _r(r.anterior))
                fila += 1
            _txt(ws, fila, f"Total del {g.lower()}", sangria=1)
            for j in range(nc):
                col = L(2 + j)
                _num(ws, fila, 2 + j, f"=SUM({col}{ini}:{col}{fila-1})", arriba=True)
            subt.append(fila); fila += 2
        _txt(ws, fila, f"Total del {bloque.lower()}", bold=True)
        for j in range(nc):
            col = L(2 + j)
            _num(ws, fila, 2 + j, "=" + ("+".join(f"{col}{s}" for s in subt) or "0"), bold=True, total=True)
        refs[bloque] = fila; fila += 2
    _txt(ws, fila, "PATRIMONIO NETO (según estado respectivo)", bold=True)
    _num(ws, fila, 2, "='Evolución PN'!F13", bold=True)
    if nc > 1:
        _num(ws, fila, 3, "='Evolución PN'!G13", bold=True)
    refs["PN"] = fila; fila += 2
    _txt(ws, fila, "Total del pasivo y patrimonio neto", bold=True)
    for j in range(nc):
        col = L(2 + j)
        _num(ws, fila, 2 + j, f"={col}{refs['PASIVO']}+{col}{refs['PN']}", bold=True, total=True)
    fila += 2
    _txt(ws, fila, "Las notas y anexos que se acompañan son parte integrante de este estado.", italic=True)
    _firmas(ws, fila, nc, b)


def er_lineas(b) -> dict:
    """Importes de cada línea del estado de resultados (los que van al Excel).
    La suma de todas es el resultado del ejercicio."""
    e = b.er().set_index("codigo")["importe"]
    cu = b.cuentas
    g = cu[cu["rubro"] == "RES_GASTOS"]
    con_funcion = g[g["funcion"].isin(["COM", "ADM"])]
    com = -float(con_funcion.loc[con_funcion["funcion"] == "COM", "final"].sum())
    adm = -float(con_funcion.loc[con_funcion["funcion"] == "ADM", "final"].sum())
    # gastos sin función ADM/COM (o con FIN) quedan en "otros" para que el estado cierre
    resto_gastos = float(e["RES_GASTOS"]) - com - adm
    return {"ventas": float(e["RES_VENTAS"]), "costo": float(e["RES_COSTO"]), "com": com, "adm": adm,
            "otros": float(e["RES_OTROS"]) + resto_gastos, "financieros": float(e["RES_FINANCIEROS"]),
            "ganancias": float(e["RES_GANANCIAS"])}


def _er(wb, b):
    cols = _cols_comp(b)
    nc = len(cols)
    ws = _hoja(wb, "Resultados", b, "ESTADO DE RESULTADOS", cols)
    bals = [b] + ([b.anterior] if b.anterior is not None else [])
    lin = [er_lineas(x) for x in bals]
    fila = 8

    def linea(texto, valores, bold=False, arriba=False, total=False):
        nonlocal fila
        _txt(ws, fila, texto, bold=bold)
        for j, v in enumerate(valores):
            if callable(v):
                v = v(L(2 + j))
            _num(ws, fila, 2 + j, v, bold=bold, arriba=arriba, total=total)
        fila += 1
        return fila - 1

    costo = "Costo de los bienes vendidos y servicios prestados" + (" (Anexo IV)" if b.anterior is not None else "")
    v = linea("Ventas netas de bienes y servicios", [_r(x["ventas"]) for x in lin])
    c = linea(costo, [_r(x["costo"]) for x in lin])
    gb = linea("Ganancia bruta", [lambda k: f"={k}{v}+{k}{c}"] * nc, bold=True, arriba=True); fila += 1
    com = linea("Gastos de comercialización (Anexo II)", [_r(x["com"]) for x in lin])
    adm = linea("Gastos de administración (Anexo II)", [_r(x["adm"]) for x in lin])
    otr = linea("Otros ingresos y egresos", [_r(x["otros"]) for x in lin])
    fin = linea("Resultados financieros y por tenencia, incluido el RECPAM", [_r(x["financieros"]) for x in lin])
    ai = linea("Ganancia antes del impuesto a las ganancias",
               [lambda k: f"={k}{gb}+{k}{com}+{k}{adm}+{k}{otr}+{k}{fin}"] * nc, bold=True, arriba=True)
    ig = linea("Impuesto a las ganancias", [_r(x["ganancias"]) for x in lin])
    fila += 1
    linea("Ganancia (pérdida) del ejercicio", [lambda k: f"={k}{ai}+{k}{ig}"] * nc, bold=True, total=True)
    fila += 1
    _txt(ws, fila, "Las notas y anexos que se acompañan son parte integrante de este estado.", italic=True)
    _firmas(ws, fila, nc, b)


def _pn(wb, b):
    cols = ["Capital social", "Ajuste de capital", "Reservas", "Resultados no asignados", "Total"]
    if b.anterior is not None:
        cols.append("Total ejercicio anterior")
    ws = _hoja(wb, "Evolución PN", b, "ESTADO DE EVOLUCIÓN DEL PATRIMONIO NETO", tuple(cols), ancho_texto=46)
    for i in range(len(cols)):
        ws.column_dimensions[L(2 + i)].width = 17
    ws.row_dimensions[6].height = 30
    m = b.pn_movimientos()
    filas = [("Saldos al inicio del ejercicio", m["inicio"], True),
             ("Distribución de resultados y otros movimientos aprobados por asamblea", m["movimientos"], False),
             ("Ganancia (pérdida) del ejercicio", [0, 0, 0, m["resultado"]], False)]
    ant = None
    if b.anterior is not None:
        ma = b.anterior.pn_movimientos()
        ant = [sum(ma["inicio"]), sum(ma["movimientos"]), ma["resultado"]]
    fila = 7
    for i, (texto, vals, bold) in enumerate(filas):
        _txt(ws, fila, texto, bold=bold)
        for j, v in enumerate(vals):
            _num(ws, fila, 2 + j, _r(v), bold=bold)
        _num(ws, fila, 6, f"=SUM(B{fila}:E{fila})", bold=bold)
        if ant is not None:
            _num(ws, fila, 7, _r(ant[i]), bold=bold)
        fila += 1
    _txt(ws, 13, "Saldos al cierre del ejercicio", bold=True)
    for j, col in enumerate("BCDEFG"[:len(cols)]):
        _num(ws, 13, 2 + j, f"=SUM({col}7:{col}9)", bold=True, total=True)
    _txt(ws, 15, "Las notas y anexos que se acompañan son parte integrante de este estado.", italic=True)
    _firmas(ws, 15, ncols=len(cols), b=b)


# rubros que componen cada parte del flujo de efectivo (método indirecto)
_EFE_OPERATIVAS = [("ACT_CRED_VENTAS", "créditos por ventas"), ("ACT_OTROS_CRED", "otros créditos"),
                   ("ANC_OTROS_CRED", "otros créditos no corrientes"), ("ACT_BIENES_CAMBIO", "bienes de cambio"),
                   ("PAS_DEUDAS_COM", "deudas comerciales"), ("PAS_REMUN", "remuneraciones y cargas sociales"),
                   ("PAS_CARGAS_FISC", "cargas fiscales"), ("PAS_OTRAS_DEUDAS", "otras deudas")]
_EFE_INVERSION = [("ACT_INVERSIONES", "Inversiones"), ("ANC_INVERSIONES", "Inversiones no corrientes"),
                  ("ANC_INTANGIBLES", "Activos intangibles")]
_EFE_FINANCIACION = [("PAS_PRESTAMOS", "Préstamos"), ("PNC_DEUDAS", "Deudas no corrientes")]


def flujo_efectivo(b) -> dict | None:
    """Estado de flujo de efectivo (método indirecto) a partir de los dos balances.
    Efectivo = Caja y bancos. Por la ecuación patrimonial, la suma de las tres actividades
    es igual a la variación del efectivo."""
    if b.anterior is None:
        return None
    a = b.anterior
    d = lambda cod: b.total_rubro(cod) - a.total_rubro(cod)  # noqa: E731  (variación en saldo deudor)
    amort = b.amortizacion_resultados()
    if b.cuadro_bu is not None and len(b.cuadro_bu) > 0:
        amort = float(b.cuadro_bu["amort_ejercicio"].sum())
    ta, tb = a.totales(), b.totales()
    oper = [("Ganancia (pérdida) del ejercicio", tb["resultado"])]
    if abs(amort) > TOL:
        oper.append(("Más: amortización de bienes de uso", amort))
    for cod, nom in _EFE_OPERATIVAS:
        v = -d(cod)
        if abs(v) > TOL:
            oper.append((f"{'(Aumento) disminución' if cod.startswith(('ACT', 'ANC')) else 'Aumento (disminución)'} de {nom}", v))
    inv = []
    v = -(d("ANC_BIENES_USO") + amort)
    if abs(v) > TOL:
        inv.append(("Pagos por compras de bienes de uso (neto de bajas)", v))
    for cod, nom in _EFE_INVERSION:
        v = -d(cod)
        if abs(v) > TOL:
            inv.append((f"{nom} (aumento) disminución", v))
    fin = []
    for cod, nom in _EFE_FINANCIACION:
        v = -d(cod)
        if abs(v) > TOL:
            fin.append((f"{nom} aumento (disminución)", v))
    v = tb["pn"] - (ta["pn"] + ta["resultado"])
    if abs(v) > TOL:
        fin.append(("Aportes (distribuciones) de los socios y otros movimientos del PN", v))
    return {"inicio": a.total_rubro("ACT_CAJA"), "cierre": b.total_rubro("ACT_CAJA"),
            "operativas": oper, "inversion": inv, "financiacion": fin}


def _efe(wb, b):
    efe = flujo_efectivo(b)
    if efe is None:
        return
    ws = _hoja(wb, "Flujo de efectivo", b, "ESTADO DE FLUJO DE EFECTIVO (método indirecto)", (b.cierre,))
    fila = 8
    _txt(ws, fila, "VARIACIÓN DEL EFECTIVO", bold=True); fila += 1
    _txt(ws, fila, "Efectivo al inicio del ejercicio", sangria=1); _num(ws, fila, 2, _r(efe["inicio"])); f_ini = fila; fila += 1
    _txt(ws, fila, "Efectivo al cierre del ejercicio", sangria=1); _num(ws, fila, 2, _r(efe["cierre"])); f_cie = fila; fila += 1
    _txt(ws, fila, "Aumento (disminución) neta del efectivo", bold=True)
    _num(ws, fila, 2, f"=B{f_cie}-B{f_ini}", bold=True, arriba=True); fila += 2
    _txt(ws, fila, "CAUSAS DE LAS VARIACIONES DEL EFECTIVO", bold=True); fila += 1
    subt = []
    for titulo, items in [("Actividades operativas", efe["operativas"]),
                          ("Actividades de inversión", efe["inversion"]),
                          ("Actividades de financiación", efe["financiacion"])]:
        _txt(ws, fila, titulo, bold=True, sangria=1); fila += 1
        ini = fila
        for texto, v in items:
            _txt(ws, fila, texto, sangria=2); _num(ws, fila, 2, _r(v)); fila += 1
        _txt(ws, fila, f"Flujo neto de efectivo generado por (utilizado en) las {titulo.lower()}", sangria=1)
        _num(ws, fila, 2, f"=SUM(B{ini}:B{fila-1})" if fila > ini else 0, arriba=True)
        subt.append(fila); fila += 2
    _txt(ws, fila, "Aumento (disminución) neta del efectivo", bold=True)
    _num(ws, fila, 2, "=" + "+".join(f"B{s}" for s in subt), bold=True, total=True); fila += 2
    _txt(ws, fila, "Se considera efectivo a caja y bancos (los descubiertos bancarios se exponen como préstamos).",
         italic=True)
    _firmas(ws, fila, 1, b)


def _rubros_con_nota(b):
    orden = []
    for _, r in b.rubros.iterrows():
        if r["grupo"] == "RESULTADOS" or r["codigo"] == "ANC_BIENES_USO":
            continue
        tiene = (b.cuentas[(b.cuentas["rubro"] == r["codigo"]) & (b.cuentas["final"].abs() > TOL)]).shape[0] > 0
        if not tiene and b.anterior is not None:
            ca = b.anterior.cuentas
            tiene = ca[(ca["rubro"] == r["codigo"]) & (ca["final"].abs() > TOL)].shape[0] > 0
        if tiene:
            orden.append(r["codigo"])
    return orden


def _nombre(cuentas, cta):
    fila = cuentas.loc[cuentas["cuenta"] == cta]
    if fila.empty:
        return str(cta)
    col = "nombre_nota" if "nombre_nota" in cuentas.columns else "detalle"
    return fila.iloc[0][col] or fila.iloc[0]["detalle"]


def _notas(wb, b):
    cols = _cols_comp(b)
    nc = len(cols)
    ws = _hoja(wb, "Notas", b, "NOTAS A LOS ESTADOS CONTABLES", cols)
    fila = 8
    dispensa = b.ficha.get("dispensa_jg660")
    textos = [
        ("NOTA 1 - BASES DE PREPARACIÓN",
         f"Los presentes estados contables fueron preparados de acuerdo con la Resolución Técnica N° 54 "
         f"de la FACPCE (Norma Unificada Argentina de Contabilidad, texto ordenado según RT 56, 59 y 62), "
         f"aprobada por el Consejo Profesional de Ciencias Económicas de la Provincia de Buenos Aires "
         f"mediante Resoluciones CD 3944, 3986 y 4064. La entidad se clasifica como entidad {_f(b, 'tamano')} "
         f"según los parámetros de la Interpretación N° 18. Las cifras se expresan en moneda homogénea del "
         f"{b.cierre}, aplicando la RT 6 (Res. CD 3519 y MD 2883) y los índices publicados por la FACPCE."
         + (" Las cifras del ejercicio anterior se presentan reexpresadas en moneda de cierre."
            if b.anterior is not None else "")),
        ("NOTA 2 - PRIMERA APLICACIÓN DE LA RT 54",
         "Este es el primer ejercicio en que la entidad aplica la RT 54. "
         + ("La entidad hizo uso de la dispensa prevista en la Resolución JG FACPCE 660/26 respecto de la "
            "modificación de la información comparativa. " if dispensa else
            "(Completar: efectos de la adopción sobre el patrimonio neto al inicio y sobre las cifras "
            "comparativas.) ")),
    ]
    for titulo, cuerpo in textos:
        _txt(ws, fila, titulo, bold=True); fila += 1
        fila = _parrafo(ws, fila, cuerpo, nc) + 1
    n = 3
    for cod in _rubros_con_nota(b):
        rub = b.rubros.set_index("codigo").loc[cod]
        signo = 1 if rub["grupo"].startswith("ACTIVO") else -1
        act = b.cuentas[(b.cuentas["rubro"] == cod) & (b.cuentas["final"].abs() > TOL)]
        ctas = list(act["cuenta"])
        ant = None
        if b.anterior is not None:
            ca = b.anterior.cuentas
            ant = ca[ca["rubro"] == cod].groupby("cuenta")["final"].sum()
            ctas = sorted(set(ctas) | set(ant[ant.abs() > TOL].index))
        _txt(ws, fila, f"NOTA {n} - {rub['rubro'].upper()} ({rub['grupo'].lower()})", bold=True); fila += 1
        ini = fila
        for cta in ctas:
            nom = _nombre(b.cuentas, cta)
            if nom == str(cta) and b.anterior is not None:
                nom = _nombre(b.anterior.cuentas, cta)
            _txt(ws, fila, nom, sangria=1)
            v = b.cuentas.loc[(b.cuentas["cuenta"] == cta) & (b.cuentas["rubro"] == cod), "final"].sum()
            _num(ws, fila, 2, _r(signo * v))
            if ant is not None:
                _num(ws, fila, 3, _r(signo * ant.get(cta, 0.0)))
            fila += 1
        _txt(ws, fila, "Total", bold=True)
        for j in range(nc):
            col = L(2 + j)
            _num(ws, fila, 2 + j, f"=SUM({col}{ini}:{col}{fila-1})", bold=True, total=True)
        fila += 2
        n += 1
    # impuesto a las ganancias
    _txt(ws, fila, f"NOTA {n} - IMPUESTO A LAS GANANCIAS", bold=True); fila += 1
    n += 1
    imp = b.impuesto
    if imp:
        fila = _parrafo(ws, fila, "El cargo por impuesto a las ganancias se determinó aplicando la escala "
                                  "de alícuotas vigente para sociedades sobre el resultado impositivo estimado, "
                                  "según el siguiente detalle:", nc)
        ini = fila
        for texto, v in [("Resultado contable antes del impuesto", imp["resultado_contable"]),
                         ("Ajuste por inflación impositivo", imp["ajuste_inflacion"]),
                         ("Honorarios de directores / gerentes", -imp["honorarios_directores"]),
                         ("Otros ajustes", imp.get("otros_ajustes", 0.0))]:
            if abs(v) > TOL or texto.startswith("Resultado"):
                _txt(ws, fila, texto, sangria=1); _num(ws, fila, 2, _r(v)); fila += 1
        _txt(ws, fila, "Resultado impositivo estimado", bold=True)
        _num(ws, fila, 2, f"=SUM(B{ini}:B{fila-1})", bold=True, arriba=True); fila += 1
        _txt(ws, fila, "Impuesto determinado", bold=True)
        _num(ws, fila, 2, _r(imp["impuesto"]), bold=True, total=True); fila += 2
    else:
        fila = _parrafo(ws, fila, "El cargo por impuesto a las ganancias del ejercicio se expone en el "
                                  "estado de resultados y se determinó por el método del impuesto corriente "
                                  "(completar el detalle).", nc) + 1
    _txt(ws, fila, f"NOTA {n} - HECHOS POSTERIORES AL CIERRE", bold=True); fila += 1
    fila = _parrafo(ws, fila, b.ficha.get("hechos_posteriores") or
                    "No existen hechos ocurridos entre la fecha de cierre del ejercicio y la fecha de emisión de "
                    "los presentes estados contables que puedan modificar significativamente la situación "
                    "patrimonial ni los resultados del ejercicio.", nc)


def _anexo_bu(wb, b):
    cuadro = b.cuadro_bu
    if cuadro is None or len(cuadro) == 0:
        return _anexo_bu_simple(wb, b)
    cols = ["Valor de origen al inicio", "Altas", "Bajas", "Valor de origen al cierre",
            "Amort. acumulada al inicio", "Bajas de amort.", "Amort. del ejercicio",
            "Amort. acumulada al cierre", "Valor residual al cierre"]
    if b.anterior is not None:
        cols.append("Valor residual ejercicio anterior")
    ws = _hoja(wb, "Anexo I Bienes de uso", b, "ANEXO I - BIENES DE USO", tuple(cols), ancho_texto=34)
    ws.row_dimensions[6].height = 42
    for i in range(len(cols)):
        ws.column_dimensions[L(2 + i)].width = 15
    fila = ini = 7
    for r in cuadro.itertuples():
        _txt(ws, fila, str(r.bien))
        _num(ws, fila, 2, _r(r.valor_origen_inicio)); _num(ws, fila, 3, _r(r.altas)); _num(ws, fila, 4, _r(r.bajas))
        _num(ws, fila, 5, f"=B{fila}+C{fila}-D{fila}")
        _num(ws, fila, 6, _r(r.amort_acum_inicio)); _num(ws, fila, 7, _r(r.amort_bajas))
        _num(ws, fila, 8, _r(r.amort_ejercicio))
        _num(ws, fila, 9, f"=F{fila}-G{fila}+H{fila}")
        _num(ws, fila, 10, f"=E{fila}-I{fila}")
        if b.anterior is not None:
            _num(ws, fila, 11, f"=B{fila}-F{fila}")
        fila += 1
    _txt(ws, fila, "Totales", bold=True)
    for j in range(len(cols)):
        col = L(2 + j)
        _num(ws, fila, 2 + j, f"=SUM({col}{ini}:{col}{fila-1})", bold=True, total=True)


def _anexo_bu_simple(wb, b):
    cols = ("Valor de origen al cierre", "Amortización acumulada al cierre", "Valor residual al cierre")
    ws = _hoja(wb, "Anexo I Bienes de uso", b, "ANEXO I - BIENES DE USO", cols, ancho_texto=40)
    ws.row_dimensions[6].height = 30
    d = b.cuentas[b.cuentas["rubro"] == "ANC_BIENES_USO"]
    es_amort = d["detalle"].str.contains("amort", case=False)
    origen, amort = d[~es_amort], d[es_amort]
    acum = {o.cuenta: 0.0 for o in origen.itertuples()}
    for a in amort.itertuples():
        pal = _norm(a.detalle) - {"amort", "acumu", "amori"}
        mejor = max(origen.itertuples(), key=lambda o: len(_norm(o.detalle) & pal), default=None)
        if mejor is not None:
            acum[mejor.cuenta] += a.final
    fila = 7
    ini = fila
    for o in origen.itertuples():
        if abs(o.final) < TOL and abs(acum[o.cuenta]) < TOL:
            continue
        _txt(ws, fila, o.nombre_nota if hasattr(o, "nombre_nota") else o.detalle)
        _num(ws, fila, 2, _r(o.final)); _num(ws, fila, 3, _r(-acum[o.cuenta]))
        _num(ws, fila, 4, f"=B{fila}-C{fila}"); fila += 1
    _txt(ws, fila, "Totales", bold=True)
    for j, col in enumerate("BCD"):
        _num(ws, fila, 2 + j, f"=SUM({col}{ini}:{col}{fila-1})", bold=True, total=True)
    fila += 2
    _txt(ws, fila, "(Completar con el cuadro de amortizaciones: valores al inicio, altas, bajas y "
                   "amortización del ejercicio.)", italic=True)


def _anexo_gastos(wb, b):
    cols = ["Gastos de administración", "Gastos de comercialización", "Gastos de financiación", "Total"]
    if b.anterior is not None:
        cols.append("Total ejercicio anterior")
    ws = _hoja(wb, "Anexo II Gastos", b,
               "ANEXO II - INFORMACIÓN REQUERIDA POR EL ART. 64 INC. b) DE LA LEY 19.550", tuple(cols), ancho_texto=40)
    ws.row_dimensions[6].height = 30
    ws.page_setup.fitToHeight = 1
    t = b.anexo_gastos()
    ta = b.anterior.anexo_gastos()["TOTAL"] if b.anterior is not None else None
    idx = list(t.index)
    if ta is not None:
        idx += [i for i in ta.index if i not in t.index]
    fila = ini = 7
    for det in idx:
        _txt(ws, fila, det)
        for j, c in enumerate(["ADM", "COM", "FIN"]):
            _num(ws, fila, 2 + j, _r(t.loc[det, c]) if det in t.index else 0)
        _num(ws, fila, 5, f"=SUM(B{fila}:D{fila})")
        if ta is not None:
            _num(ws, fila, 6, _r(ta.get(det, 0.0)))
        fila += 1
    _txt(ws, fila, "Totales", bold=True)
    for j in range(len(cols)):
        col = L(2 + j)
        _num(ws, fila, 2 + j, f"=SUM({col}{ini}:{col}{fila-1})", bold=True, total=True)


def _anexo_me(wb, b):
    me = b.moneda_extranjera
    if me is None or len(me) == 0:
        return
    cols = ("Clase y monto de la moneda extranjera", "Cotización", "Importe en pesos")
    ws = _hoja(wb, "Anexo III Moneda extranjera", b, "ANEXO III - ACTIVOS Y PASIVOS EN MONEDA EXTRANJERA",
               cols, ancho_texto=40)
    ws.row_dimensions[6].height = 30
    fila = 8
    for titulo, pref in [("ACTIVO", ("ACT_", "ANC_")), ("PASIVO", ("PAS_", "PNC_"))]:
        d = me[me["rubro"].astype(str).str.startswith(pref)]
        if d.empty:
            continue
        signo = 1 if titulo == "ACTIVO" else -1
        _txt(ws, fila, titulo, bold=True); fila += 1
        ini = fila
        for r in d.itertuples():
            _txt(ws, fila, r.detalle, sangria=1)
            c = ws.cell(fila, 2, f"{r.moneda} {signo * r.importe_me:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."))
            c.font = F(); c.alignment = Alignment(horizontal="right")
            c = ws.cell(fila, 3, float(r.cotizacion)); c.number_format = "#,##0.00"; c.font = F()
            _num(ws, fila, 4, _r(signo * r.valuacion)); fila += 1
        _txt(ws, fila, f"Total del {titulo.lower()} en moneda extranjera", bold=True)
        _num(ws, fila, 4, f"=SUM(D{ini}:D{fila-1})", bold=True, total=True); fila += 2


def _anexo_costo(wb, b):
    if b.anterior is None:
        return
    cols = _cols_comp(b)
    ws = _hoja(wb, "Anexo IV Costo de ventas", b, "ANEXO IV - COSTO DE LOS BIENES VENDIDOS Y SERVICIOS PRESTADOS",
               cols, ancho_texto=50)
    ei = b.anterior.total_rubro("ACT_BIENES_CAMBIO")
    ef = b.total_rubro("ACT_BIENES_CAMBIO")
    cmv = b.total_rubro("RES_COSTO")
    compras = cmv + ef - ei
    _txt(ws, 8, "Existencia al inicio del ejercicio"); _num(ws, 8, 2, _r(ei))
    _txt(ws, 9, "Compras y costos de producción del ejercicio"); _num(ws, 9, 2, _r(compras))
    _txt(ws, 10, "Existencia al cierre del ejercicio"); _num(ws, 10, 2, -_r(ef))
    _txt(ws, 11, "Costo de los bienes vendidos y servicios prestados", bold=True)
    _num(ws, 11, 2, "=SUM(B8:B10)", bold=True, total=True)
    _txt(ws, 13, "Las compras surgen por diferencia; incluyen el resultado por tenencia de bienes de cambio "
                 "cuando no se expone por separado.", italic=True)


def exportar_excel(b) -> bytes:
    wb = Workbook()
    wb.remove(wb.active)
    _caratula(wb, b)
    _esp(wb, b)
    _er(wb, b)
    _pn(wb, b)
    _efe(wb, b)
    _notas(wb, b)
    _anexo_bu(wb, b)
    _anexo_gastos(wb, b)
    _anexo_me(wb, b)
    _anexo_costo(wb, b)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


# ---------------------------------------------------------------- uso interno
def exportar_papeles_trabajo(b) -> bytes:
    wb = Workbook()
    ws = wb.active; ws.title = "Controles"
    ws["A1"] = f"Controles - {b.sociedad} - cierre {b.cierre}"; ws["A1"].font = F(bold=True, size=12)
    ws.column_dimensions["A"].width = 70; ws.column_dimensions["B"].width = 10; ws.column_dimensions["C"].width = 90
    for i, c in enumerate(b.controles, 3):
        ws.cell(i, 1, c["control"]); ws.cell(i, 2, "OK" if c["ok"] else "REVISAR")
        ws.cell(i, 2).font = F(bold=True, color="007A33" if c["ok"] else "C00000")
        ws.cell(i, 3, c["detalle"])
    ws = wb.create_sheet("Hoja de trabajo")
    cols = ["cuenta", "detalle", "historico", "ajuste_rt6", "ajustado", "asientos", "final", "rubro", "funcion"]
    for i, c in enumerate(cols, 1):
        ws.cell(1, i, c).font = F(bold=True)
    for r, fila in enumerate(b.cuentas[cols].itertuples(index=False), 2):
        for i, v in enumerate(fila, 1):
            cel = ws.cell(r, i, v)
            if 3 <= i <= 7:
                cel.number_format = '#,##0.00;(#,##0.00);"-"'
    ws.column_dimensions["B"].width = 38
    for col in "CDEFG":
        ws.column_dimensions[col].width = 18
    if b.asientos is not None and len(b.asientos) > 0:
        ws = wb.create_sheet("Asientos de ajuste")
        acols = ["cuenta", "detalle", "debe", "haber", "motivo"]
        for i, c in enumerate(acols, 1):
            ws.cell(1, i, c).font = F(bold=True)
        for r, fila in enumerate(b.asientos[acols].itertuples(index=False), 2):
            for i, v in enumerate(fila, 1):
                cel = ws.cell(r, i, v)
                if i in (3, 4):
                    cel.number_format = '#,##0.00;(#,##0.00);"-"'
        ws.column_dimensions["B"].width = 38; ws.column_dimensions["E"].width = 60
        for col in "CD":
            ws.column_dimensions[col].width = 18
    if b.cuadro_bu is not None and len(b.cuadro_bu) > 0:
        ws = wb.create_sheet("Cuadro bienes de uso")
        for i, c in enumerate(b.cuadro_bu.columns, 1):
            ws.cell(1, i, c).font = F(bold=True)
        for r, fila in enumerate(b.cuadro_bu.itertuples(index=False), 2):
            for i, v in enumerate(fila, 1):
                ws.cell(r, i, v)
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
