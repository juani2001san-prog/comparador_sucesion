"""Lectura del cuadro de amortizaciones (Anexo de bienes de uso) tal como lo arma el estudio
en Excel, y control contra los saldos de JWin.

Formato esperado (el de Oregui, pero se reconocen variantes por el texto de los encabezados):

    fila de grupos:   VALOR DE ORIGEN | AMORTIZACIONES | RESOLUCIÓN TÉCNICA Nº 6
    fila de títulos:  DETALLE | Valor al Inicio | Aumentos | Bajas | Valor Final | Anteriores |
                      Bajas del Ejercicio | del Ejercicio | Totales | VALOR NETO |
                      Valor Original | Amort del Ejercicio | Amortización Acumulada | VALOR NETO
    filas de bienes hasta la fila TOTALES.

Las columnas sin grupo de RT 6 son valores históricos. Si hay columnas de RT 6 (valores
ajustados), el anexo se arma con esas: valor de origen y amortización acumulada al cierre
ajustados, amortización del ejercicio ajustada; los valores al inicio se obtienen por
diferencia. Las altas y bajas se toman de las columnas históricas.
"""
from __future__ import annotations

import io
import re
from dataclasses import dataclass

import pandas as pd

from .ajustes import COLS_CUADRO, _vida_util
from .motor import TOL, _normalizar

PAT_DETALLE = r"^(detalle|bien(es)?|rubro|concepto|descripcion|cuenta)\b"
PAT_HOJA = r"amortiz|bienes de uso|bs de uso|bs uso|anexo a|anexo i\b"
PAT_GRUPO_RT6 = r"resolucion tecnica|\brt\b|\brt ?6\b|ajust|reexpres|homogen"
PAT_GRUPO_AMORT = r"amortiz"
PAT_GRUPO_ORIGEN = r"origen|valores? de origen|costo"


@dataclass
class Grilla:
    nombre: str
    valores: list          # filas x columnas (valores ya calculados)
    grupos: dict           # (fila, col) -> texto del grupo de una celda combinada


def _grillas(datos: bytes) -> list[Grilla]:
    """Todas las hojas del libro como grillas de valores, con las celdas combinadas expandidas."""
    out = []
    if datos[:2] == b"PK":
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(datos), data_only=True)
        for ws in wb.worksheets:
            vals = [[c for c in fila] for fila in ws.iter_rows(values_only=True)]
            grupos = {}
            for rng in ws.merged_cells.ranges:
                v = ws.cell(rng.min_row, rng.min_col).value
                for r in range(rng.min_row, rng.max_row + 1):
                    for c in range(rng.min_col, rng.max_col + 1):
                        grupos[(r - 1, c - 1)] = v
            out.append(Grilla(ws.title, vals, grupos))
    else:
        import xlrd
        wb = xlrd.open_workbook(file_contents=datos, formatting_info=True)
        for sh in wb.sheets():
            vals = [sh.row_values(r) for r in range(sh.nrows)]
            grupos = {}
            for r0, r1, c0, c1 in sh.merged_cells:
                v = sh.cell_value(r0, c0)
                for r in range(r0, r1):
                    for c in range(c0, c1):
                        grupos[(r, c)] = v
            out.append(Grilla(sh.name, vals, grupos))
    return out


def _txt(v) -> str:
    return _normalizar(v) if v not in (None, "") else ""


def _num(v) -> float | None:
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        t = str(v).strip().replace(".", "").replace(",", ".")
        return float(t)
    except ValueError:
        return None


def _ar(v: float) -> str:
    return f"{v:,.0f}".replace(",", ".")


def _fila_titulos(g: Grilla) -> int | None:
    for i, fila in enumerate(g.valores[:40]):
        textos = [_txt(v) for v in fila]
        if any(re.search(PAT_DETALLE, t) for t in textos) and \
                sum(bool(re.search(r"inicio|origen|anterior|ejercicio|neto|final", t)) for t in textos) >= 2:
            return i
    return None


def hojas_candidatas(datos: bytes) -> list[str]:
    """Hojas que parecen un cuadro de amortizaciones (primero las que lo dicen en el nombre)."""
    gs = [g for g in _grillas(datos) if _fila_titulos(g) is not None]
    return [g.nombre for g in sorted(gs, key=lambda g: not re.search(PAT_HOJA, _txt(g.nombre)))]


def _columnas(g: Grilla, fila: int) -> dict:
    """Asigna un rol a cada columna según su título y el grupo (celda combinada de arriba)."""
    titulos = g.valores[fila]
    roles = {}
    for c, v in enumerate(titulos):
        t = _txt(v)
        if not t:
            continue
        grupo = ""
        for f in range(fila - 1, max(fila - 4, -1), -1):
            gv = g.grupos.get((f, c))
            if gv is None and f < len(g.valores) and c < len(g.valores[f]):
                gv = g.valores[f][c]
            if gv not in (None, ""):
                grupo = _txt(gv)
                break
        grupo = grupo.replace(" ", "")  # "V A L O R   D E   O R I G E N" -> "valordeorigen"
        if re.search(PAT_DETALLE, t) and "detalle" not in roles:
            roles["detalle"] = c
            continue
        rt6 = bool(re.search(PAT_GRUPO_RT6, grupo)) or bool(re.search(r"resoluciontecnica|rt6|ajust", grupo))
        amort = "amortiz" in grupo or "amort" in t
        if rt6:
            if re.search(r"ejercicio", t):
                rol = "rt6_amort_ejercicio"
            elif re.search(r"acumul|amort", t):
                rol = "rt6_amort_acumulada"
            elif re.search(r"neto|residual", t):
                rol = "rt6_neto"
            elif re.search(r"origen|original|valor", t):
                rol = "rt6_valor_origen"
            else:
                continue
        elif re.search(r"neto|residual", t):
            rol = "neto"
        elif amort:
            if re.search(r"baja", t):
                rol = "amort_bajas"
            elif re.search(r"anterior|inicio", t):
                rol = "amort_inicio"
            elif re.search(r"ejercicio", t):
                rol = "amort_ejercicio"
            elif re.search(r"total|acumul|cierre|final", t):
                rol = "amort_cierre"
            else:
                continue
        else:
            if re.search(r"inicio", t):
                rol = "inicio"
            elif re.search(r"aument|alta|mejora|adquisic|incorpor|compra", t):
                rol = "altas"
            elif re.search(r"baja", t):
                rol = "bajas"
            elif re.search(r"final|cierre", t):
                rol = "origen_cierre"
            elif re.search(r"vida", t):
                rol = "vida_util"
            else:
                continue
        roles.setdefault(rol, c)
    return roles


def leer_cuadro_amortizaciones(archivo, hoja: str | None = None) -> tuple[pd.DataFrame, dict]:
    """Lee el cuadro de amortizaciones de una planilla del estudio.

    Devuelve (cuadro con las columnas de ``ajustes.COLS_CUADRO`` en moneda de cierre,
    info) donde info dice qué hoja se leyó, si tenía columnas de RT 6 y qué columnas
    se reconocieron."""
    datos = archivo.getvalue() if hasattr(archivo, "getvalue") else (
        archivo if isinstance(archivo, (bytes, bytearray)) else open(archivo, "rb").read())
    grillas = {g.nombre: g for g in _grillas(bytes(datos))}
    if hoja is None:
        cand = hojas_candidatas(bytes(datos))
        if not cand:
            raise ValueError("No se encontró ninguna hoja con un cuadro de amortizaciones "
                             "(se busca una fila de títulos con 'Detalle' y 'Valor al inicio').")
        hoja = cand[0]
    g = grillas[hoja]
    fila = _fila_titulos(g)
    if fila is None:
        raise ValueError(f"La hoja '{hoja}' no tiene la fila de títulos del cuadro.")
    roles = _columnas(g, fila)
    if "detalle" not in roles:
        raise ValueError("No se encontró la columna 'Detalle'.")
    tiene_rt6 = "rt6_valor_origen" in roles

    def val(fila_vals, rol):
        c = roles.get(rol)
        return _num(fila_vals[c]) if c is not None and c < len(fila_vals) else None

    filas, vidas = [], []
    for fv in g.valores[fila + 1:]:
        if not fv or roles["detalle"] >= len(fv):
            continue
        nombre = fv[roles["detalle"]]
        if nombre in (None, "") or not str(nombre).strip():
            continue
        if re.search(r"^total", _txt(nombre)):
            break
        nums = {r: val(fv, r) for r in roles if r != "detalle"}
        if all(v is None for v in nums.values()):
            continue
        aac = 0.0
        z = lambda r: nums.get(r) or 0.0  # noqa: E731
        inicio, altas, bajas = z("inicio"), z("altas"), z("bajas")
        origen_cierre = nums.get("origen_cierre")
        if origen_cierre is None:
            origen_cierre = inicio + altas - bajas
        am_ini, am_bajas, am_ej = z("amort_inicio"), z("amort_bajas"), nums.get("amort_ejercicio")
        if am_ej is None:
            am_ej = z("amort_cierre") - am_ini + am_bajas if "amort_cierre" in nums else 0.0
        if tiene_rt6:
            voc = z("rt6_valor_origen")
            if nums.get("rt6_amort_acumulada") is not None:
                aac = z("rt6_amort_acumulada")
            elif nums.get("rt6_neto") is not None:
                aac = voc - z("rt6_neto")
            else:
                aac = 0.0
            # amortización del ejercicio ajustada: la de la planilla, o la histórica en proporción
            if nums.get("rt6_amort_ejercicio") is not None:
                ae = z("rt6_amort_ejercicio")
            else:
                ae = am_ej * (voc / origen_cierre) if origen_cierre else am_ej
            voi = voc - altas + bajas
            aai = aac - ae + am_bajas
        else:
            voc, voi, ae = origen_cierre, inicio, am_ej
            aai = am_ini
        if nums.get("vida_util") is not None:
            vida, como = nums["vida_util"], "de la planilla"
        elif am_ej > TOL and origen_cierre > TOL:   # de los valores históricos
            vida = round(origen_cierre / am_ej)
            como = f"calculada: valor {_ar(origen_cierre)} / amortización del año {_ar(am_ej)}"
        elif ae > TOL and voc > TOL:
            vida = round(voc / ae)
            como = f"calculada: valor ajustado {_ar(voc)} / amortización del año {_ar(ae)}"
        else:
            vida = _vida_util(str(nombre))
            como = "supuesta por el nombre (ya está totalmente amortizado o no tiene amortización)"
        if nums.get("vida_util") is None and (vida > 50 or vida < 2) and not (aac >= voc - TOL if tiene_rt6 else False):
            como += " ⚠ revisar: puede mezclar bienes que no se amortizan (ej. terreno)"
        vidas.append({"bien": str(nombre).strip(), "vida_util_anios": vida,
                      "como": como})
        filas.append({"bien": str(nombre).strip(), "cuenta_origen": 0, "cuenta_amort": 0,
                      "valor_origen_inicio": round(voi, 2), "altas": round(altas, 2), "bajas": round(bajas, 2),
                      "amort_acum_inicio": round(aai, 2), "amort_bajas": round(am_bajas, 2),
                      "vida_util_anios": vida, "amort_ejercicio_manual": round(ae, 2)})
    if not filas:
        raise ValueError(f"La hoja '{hoja}' no tiene filas de bienes debajo de los títulos.")
    info = {"hoja": hoja, "rt6": tiene_rt6, "columnas": sorted(roles), "vidas": pd.DataFrame(vidas)}
    return pd.DataFrame(filas, columns=COLS_CUADRO), info


def controlar_contra_jwin(cuadro: pd.DataFrame, cuentas: pd.DataFrame) -> dict:
    """Compara los totales del cuadro (ya completado con ajustes.cuadro_bienes_uso) con las
    cuentas de bienes de uso del balance: valor de origen y amortización acumulada al cierre."""
    bu = cuentas[cuentas["rubro"] == "ANC_BIENES_USO"]
    es_amort = bu["detalle"].str.contains("amort", case=False)
    jw_origen = float(bu.loc[~es_amort, "final"].sum())
    jw_amort = float(-bu.loc[es_amort, "final"].sum())
    cu_origen = float(cuadro["valor_origen_cierre"].sum())
    cu_amort = float(cuadro["amort_acum_cierre"].sum())
    return {"origen_cuadro": cu_origen, "origen_jwin": jw_origen, "dif_origen": cu_origen - jw_origen,
            "amort_cuadro": cu_amort, "amort_jwin": jw_amort, "dif_amort": cu_amort - jw_amort,
            "ok": abs(cu_origen - jw_origen) < TOL and abs(cu_amort - jw_amort) < TOL}
