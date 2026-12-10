"""Ajustes de cierre: cada función arma un asiento (cuenta, detalle, debe, haber, motivo)
que después se suma a la tabla de asientos del balance. Si un ajuste ya está registrado
en JWin no hace falta usarlo.

- Impuesto a las ganancias (escala editable) y honorarios de directores.
- Inventario: comparar el Excel de stock con bienes de cambio.
- Bienes de uso: cuadro de amortizaciones y amortización del ejercicio.
- Deudores y acreedores: separar saldos de un listado de clientes (no compensar).
- Moneda extranjera: valuar las cuentas en u$s a la cotización de cierre.
"""
from __future__ import annotations

import io
import re

import pandas as pd

from .motor import TOL, _normalizar

COLS_ASIENTO = ["cuenta", "detalle", "debe", "haber", "motivo"]


def _asiento(filas: list[dict]) -> pd.DataFrame:
    df = pd.DataFrame(filas, columns=COLS_ASIENTO)
    df["debe"] = df["debe"].astype(float).round(2)
    df["haber"] = df["haber"].astype(float).round(2)
    return df[(df["debe"].abs() > 0) | (df["haber"].abs() > 0)].reset_index(drop=True)


def _linea(cuenta, detalle, importe, motivo):
    """Una línea de asiento: importe positivo va al debe, negativo al haber."""
    return {"cuenta": int(cuenta), "detalle": detalle, "debe": max(importe, 0.0),
            "haber": max(-importe, 0.0), "motivo": motivo}


def balanceado(asientos: pd.DataFrame) -> tuple[bool, float]:
    if asientos is None or len(asientos) == 0:
        return True, 0.0
    d = pd.to_numeric(asientos["debe"], errors="coerce").fillna(0).sum()
    h = pd.to_numeric(asientos["haber"], errors="coerce").fillna(0).sum()
    return abs(d - h) < TOL, float(d - h)


def leer_tabla(archivo) -> pd.DataFrame:
    """Lee un Excel o CSV subido (detecta xlsx/xls/csv por el contenido)."""
    datos = archivo.getvalue() if hasattr(archivo, "getvalue") else archivo
    if datos[:2] == b"PK":
        return pd.read_excel(io.BytesIO(datos), engine="openpyxl")
    if datos[:4] == b"\xd0\xcf\x11\xe0":
        return pd.read_excel(io.BytesIO(datos), engine="xlrd")
    for enc in ("utf-8-sig", "latin-1"):
        try:
            return pd.read_csv(io.BytesIO(datos), sep=None, engine="python", encoding=enc)
        except Exception:  # noqa: BLE001
            continue
    raise ValueError("No se pudo leer el archivo (se espera Excel o CSV)")


def _columna(df: pd.DataFrame, patrones: str) -> str | None:
    for c in df.columns:
        if re.search(patrones, _normalizar(c)):
            return c
    return None


def _num(s: pd.Series) -> pd.Series:
    """Convierte números que pueden venir como texto con formato argentino (1.234,56)."""
    if s.dtype.kind in "if":
        return s.fillna(0.0).astype(float)
    t = s.astype(str).str.strip().str.replace(r"[^\d,.\-()]", "", regex=True)
    neg = t.str.startswith("(") & t.str.endswith(")")
    t = t.str.strip("()")
    ar = t.str.contains(",") & (t.str.rfind(",") > t.str.rfind("."))
    t = t.where(~ar, t.str.replace(".", "", regex=False).str.replace(",", ".", regex=False))
    v = pd.to_numeric(t.str.replace(",", "", regex=False), errors="coerce").fillna(0.0)
    return v.where(~neg, -v)


# ---------------------------------------------------------------- impuesto a las ganancias
# Escala para sociedades (art. 73 LIG, montos actualizados por ARCA). Es editable en la
# pantalla: verificar los importes vigentes para el ejercicio antes de usarla.
ESCALA_GANANCIAS_DEFECTO = pd.DataFrame([
    {"desde": 0.00,             "hasta": 101_679_575.26,   "fijo": 0.00,           "alicuota": 25.0},
    {"desde": 101_679_575.26,   "hasta": 1_016_795_752.60, "fijo": 25_419_893.82,  "alicuota": 30.0},
    {"desde": 1_016_795_752.60, "hasta": None,             "fijo": 299_954_747.02, "alicuota": 35.0},
])


def impuesto_por_escala(base: float, escala: pd.DataFrame) -> tuple[float, dict]:
    if base <= 0:
        return 0.0, {}
    e = escala.copy()
    e["desde"] = pd.to_numeric(e["desde"], errors="coerce").fillna(0.0)
    e["hasta"] = pd.to_numeric(e["hasta"], errors="coerce")
    e = e.sort_values("desde")
    tramo = e[(e["desde"] <= base) & (e["hasta"].isna() | (e["hasta"] > base))]
    t = (tramo if not tramo.empty else e.tail(1)).iloc[0]
    imp = float(t["fijo"]) + (base - float(t["desde"])) * float(t["alicuota"]) / 100
    return round(imp, 2), {"desde": float(t["desde"]), "fijo": float(t["fijo"]), "alicuota": float(t["alicuota"])}


def calcular_ganancias(resultado_antes_impuesto: float, ajuste_inflacion_impositivo: float,
                       honorarios_directores: float, escala: pd.DataFrame,
                       otros_ajustes: float = 0.0, anticipos_retenciones: float = 0.0) -> dict:
    """Resultado contable antes del impuesto ± ajuste por inflación impositivo
    − honorarios de directores ± otros ajustes = base imponible -> escala."""
    base = (resultado_antes_impuesto + ajuste_inflacion_impositivo
            - honorarios_directores + otros_ajustes)
    imp, tramo = impuesto_por_escala(base, escala)
    return {"resultado_contable": resultado_antes_impuesto,
            "ajuste_inflacion": ajuste_inflacion_impositivo,
            "honorarios_directores": honorarios_directores, "otros_ajustes": otros_ajustes,
            "base_imponible": base, "impuesto": imp, "tramo": tramo,
            "anticipos_retenciones": anticipos_retenciones,
            "saldo_a_pagar": imp - anticipos_retenciones}


def asiento_ganancias(impuesto: float, ya_registrado: float, cuenta_gasto: int, cuenta_pasivo: int,
                      detalle_gasto="Impuesto a las ganancias",
                      detalle_pasivo="Impuesto a las ganancias a pagar") -> pd.DataFrame:
    dif = round(impuesto - ya_registrado, 2)
    if abs(dif) < TOL:
        return _asiento([])
    m = "Impuesto a las ganancias del ejercicio"
    return _asiento([_linea(cuenta_gasto, detalle_gasto, dif, m),
                     _linea(cuenta_pasivo, detalle_pasivo, -dif, m)])


def asiento_honorarios(importe: float, cuenta_gasto: int, cuenta_pasivo: int) -> pd.DataFrame:
    if abs(importe) < TOL:
        return _asiento([])
    m = "Honorarios de directores / gerentes"
    return _asiento([_linea(cuenta_gasto, "Honorarios directores", importe, m),
                     _linea(cuenta_pasivo, "Honorarios a pagar", -importe, m)])


# ---------------------------------------------------------------- inventario
def leer_inventario(archivo) -> pd.DataFrame:
    """Excel de stock con descripción, cantidad, precio y total (si falta el total se calcula)."""
    df = leer_tabla(archivo)
    desc = _columna(df, r"descrip|detalle|articulo|producto|item")
    cant = _columna(df, r"cant")
    prec = _columna(df, r"precio|costo unit|unitario|valor unit")
    tot = _columna(df, r"total|importe")
    out = pd.DataFrame({
        "descripcion": df[desc].astype(str) if desc else df.iloc[:, 0].astype(str),
        "cantidad": _num(df[cant]) if cant else 0.0,
        "precio": _num(df[prec]) if prec else 0.0,
    })
    out["total"] = _num(df[tot]) if tot else out["cantidad"] * out["precio"]
    out = out[(out["total"].abs() > 0) & ~out["descripcion"].str.lower().str.contains("^total")]
    return out.reset_index(drop=True)


def comparar_inventario(inventario: pd.DataFrame, saldo_bienes_cambio: float) -> dict:
    total = float(inventario["total"].sum())
    return {"inventario": total, "contabilidad": saldo_bienes_cambio, "diferencia": total - saldo_bienes_cambio}


def asiento_inventario(diferencia: float, cuenta_bienes_cambio: int, cuenta_costo: int) -> pd.DataFrame:
    """Lleva bienes de cambio al inventario; la diferencia va a costo de ventas."""
    if abs(diferencia) < TOL:
        return _asiento([])
    m = "Ajuste de bienes de cambio a inventario"
    return _asiento([_linea(cuenta_bienes_cambio, "Bienes de cambio", diferencia, m),
                     _linea(cuenta_costo, "Costo de ventas", -diferencia, m)])


# ---------------------------------------------------------------- bienes de uso
COLS_CUADRO = ["bien", "cuenta_origen", "cuenta_amort", "valor_origen_inicio", "altas", "bajas",
               "amort_acum_inicio", "amort_bajas", "vida_util_anios", "amort_ejercicio_manual"]

VIDA_UTIL = [("terreno", 0), ("inmueble|edific|galpon|mejora|construcc", 50), ("rodado|camion|vehicul|camioneta", 5),
             ("tractor|maquinari|herramient|equipo|instalac|silo", 10), ("mueble|util", 10),
             ("comput|informat|software", 3), ("reproductor", 5)]


def _vida_util(detalle: str) -> int:
    n = _normalizar(detalle)
    for pat, v in VIDA_UTIL:
        if re.search(pat, n):
            return v
    return 10


def cuadro_bienes_uso(cuadro: pd.DataFrame) -> pd.DataFrame:
    """Completa el cuadro: valor de origen al cierre, amortización del ejercicio (año de alta
    completo, lineal, sin pasarse del valor amortizable), acumulada y valor residual."""
    c = cuadro.copy()
    for col in COLS_CUADRO:
        if col not in c.columns:
            c[col] = "" if col == "bien" else (None if col == "amort_ejercicio_manual" else 0)
    c = c[c["bien"].astype(str).str.strip().ne("") & c["bien"].notna()].copy()
    for col in ["valor_origen_inicio", "altas", "bajas", "amort_acum_inicio", "amort_bajas", "vida_util_anios"]:
        c[col] = pd.to_numeric(c[col], errors="coerce").fillna(0.0)
    for col in ["cuenta_origen", "cuenta_amort"]:
        c[col] = pd.to_numeric(c[col], errors="coerce").fillna(0).astype("int64")
    c["amort_ejercicio_manual"] = pd.to_numeric(c["amort_ejercicio_manual"], errors="coerce")
    c["valor_origen_cierre"] = c["valor_origen_inicio"] + c["altas"] - c["bajas"]
    amortizable = (c["valor_origen_cierre"] - (c["amort_acum_inicio"] - c["amort_bajas"])).clip(lower=0)
    anual = (c["valor_origen_cierre"] / c["vida_util_anios"].where(c["vida_util_anios"] > 0)).fillna(0.0)
    calculada = pd.concat([anual, amortizable], axis=1).min(axis=1).round(2)
    # si la amortización vino de la planilla del estudio (o se escribió a mano), manda esa
    c["amort_ejercicio"] = c["amort_ejercicio_manual"].fillna(calculada).round(2)
    c["amort_acum_cierre"] = c["amort_acum_inicio"] - c["amort_bajas"] + c["amort_ejercicio"]
    c["valor_residual"] = c["valor_origen_cierre"] - c["amort_acum_cierre"]
    return c.reset_index(drop=True)


def proponer_cuadro(cuentas: pd.DataFrame, cuadro_anterior: pd.DataFrame | None = None,
                    coeficiente: float = 1.0) -> pd.DataFrame:
    """Propone el cuadro del ejercicio.

    - Con el cuadro del año anterior: valores al cierre anterior (× coeficiente de
      reexpresión) pasan a ser los de inicio; altas = debe de la cuenta de origen en JWin.
    - Sin cuadro anterior: una fila por cuenta de origen de bienes de uso; valor al inicio
      = saldo final − altas; amortización acumulada al inicio = saldo de la cuenta de
      amortización que más se parece por nombre (revisar)."""
    bu = cuentas[cuentas["rubro"] == "ANC_BIENES_USO"]
    es_amort = bu["detalle"].str.contains("amort", case=False)
    origen, amort = bu[~es_amort], bu[es_amort]
    debe = dict(zip(origen["cuenta"], origen.get("debe_hist", pd.Series(0.0, index=origen.index))))

    if cuadro_anterior is not None and len(cuadro_anterior) > 0:
        ant = cuadro_bienes_uso(cuadro_anterior)
        filas = []
        for r in ant.itertuples():
            filas.append({"bien": r.bien, "cuenta_origen": r.cuenta_origen, "cuenta_amort": r.cuenta_amort,
                          "valor_origen_inicio": round(r.valor_origen_cierre * coeficiente, 2),
                          "altas": 0.0, "bajas": 0.0,
                          "amort_acum_inicio": round(r.amort_acum_cierre * coeficiente, 2),
                          "amort_bajas": 0.0, "vida_util_anios": r.vida_util_anios})
        df = pd.DataFrame(filas, columns=COLS_CUADRO)
        # altas: debe de la cuenta de origen, en la primera fila de esa cuenta
        for cta, d in debe.items():
            idx = df.index[df["cuenta_origen"] == cta]
            if len(idx):
                df.loc[idx[0], "altas"] = round(float(d), 2)
            elif abs(d) > TOL:
                det = origen.loc[origen["cuenta"] == cta, "detalle"].iloc[0]
                df.loc[len(df)] = {"bien": f"Altas {det}", "cuenta_origen": cta, "cuenta_amort": 0,
                                   "valor_origen_inicio": 0.0, "altas": round(float(d), 2), "bajas": 0.0,
                                   "amort_acum_inicio": 0.0, "amort_bajas": 0.0,
                                   "vida_util_anios": _vida_util(det)}
        return df

    def palabras(t):
        return {w[:5] for w in re.split(r"[^a-z]+", _normalizar(t)) if len(w) > 3}

    match = {}
    for a in amort.itertuples():
        pal = palabras(a.detalle) - {"amort", "acumu", "amori"}
        mejor = max(origen.itertuples(), key=lambda o: len(palabras(o.detalle) & pal), default=None)
        if mejor is not None:
            match.setdefault(mejor.cuenta, []).append(a)
    filas = []
    for o in origen.itertuples():
        if abs(o.final) < TOL:
            continue
        alta = round(float(debe.get(o.cuenta, 0.0)), 2)
        am = match.get(o.cuenta, [])
        filas.append({"bien": o.detalle, "cuenta_origen": o.cuenta,
                      "cuenta_amort": am[0].cuenta if am else 0,
                      "valor_origen_inicio": round(o.final - alta, 2), "altas": alta, "bajas": 0.0,
                      "amort_acum_inicio": round(-sum(a.final for a in am), 2), "amort_bajas": 0.0,
                      "vida_util_anios": _vida_util(o.detalle)})
    return pd.DataFrame(filas, columns=COLS_CUADRO)


def asiento_amortizacion(cuadro: pd.DataFrame, cuenta_gasto: int, ya_registrada: float = 0.0) -> pd.DataFrame:
    """Amortización del ejercicio: debe gasto, haber cada cuenta de amortización acumulada.
    Si ya hay amortización registrada en JWin (``ya_registrada``) solo se ajusta la diferencia,
    prorrateada."""
    c = cuadro_bienes_uso(cuadro)
    total = float(c["amort_ejercicio"].sum())
    dif = total - ya_registrada
    if abs(dif) < TOL or total == 0:
        return _asiento([])
    m = "Amortización de bienes de uso del ejercicio"
    filas = [_linea(cuenta_gasto, "Amortización bienes de uso", dif, m)]
    por_cuenta = c[c["amort_ejercicio"] > 0].groupby("cuenta_amort")["amort_ejercicio"].sum()
    acumulado = 0.0
    for i, (cta, v) in enumerate(por_cuenta.items()):
        imp = round(dif * v / total, 2) if i < len(por_cuenta) - 1 else round(dif - acumulado, 2)
        acumulado += imp
        filas.append(_linea(cta, "Amortización acumulada", -imp, m))
    return _asiento(filas)


# ---------------------------------------------------------------- deudores y acreedores
def leer_saldos_clientes(archivo) -> pd.DataFrame:
    """Listado de saldos de clientes (Mantis/JWin): nombre y saldo (o debe/haber)."""
    df = leer_tabla(archivo)
    nom = _columna(df, r"nombre|cliente|razon|detalle|descrip|cuenta")
    sal = _columna(df, r"^saldo|saldo$|saldo final|saldo actual")
    if sal is not None:
        saldo = _num(df[sal])
    else:
        de, ha = _columna(df, r"debe|deudor"), _columna(df, r"haber|acreedor")
        if de is None or ha is None:
            raise ValueError("No se encontró una columna 'Saldo' (ni Debe/Haber) en el listado")
        saldo = _num(df[de]) - _num(df[ha])
    out = pd.DataFrame({"nombre": df[nom].astype(str) if nom else df.iloc[:, 0].astype(str), "saldo": saldo})
    out = out[(out["saldo"].abs() > 0) & ~out["nombre"].str.lower().str.contains("^total")]
    return out.reset_index(drop=True)


def separar_saldos(listado: pd.DataFrame) -> dict:
    deud = listado[listado["saldo"] > 0]
    acre = listado[listado["saldo"] < 0]
    return {"deudores": float(deud["saldo"].sum()), "acreedores": float(-acre["saldo"].sum()),
            "neto": float(listado["saldo"].sum()), "n_deudores": len(deud), "n_acreedores": len(acre)}


def asiento_separar_acreedores(acreedores: float, cuenta_cc: int, cuenta_acreedores: int,
                               ya_separado: float = 0.0) -> pd.DataFrame:
    """No compensar: los saldos acreedores de la cuenta corriente pasan a un pasivo."""
    imp = round(acreedores - ya_separado, 2)
    if abs(imp) < TOL:
        return _asiento([])
    m = "Separar saldos acreedores de clientes (no compensar)"
    return _asiento([_linea(cuenta_cc, "Cuentas corrientes", imp, m),
                     _linea(cuenta_acreedores, "Acreedores varios", -imp, m)])


# ---------------------------------------------------------------- moneda extranjera
PATRON_ME = r"u\$s|usd|dolar|dólar|euro|moneda extranjera"


def cuentas_moneda_extranjera(cuentas: pd.DataFrame) -> pd.DataFrame:
    m = cuentas["detalle"].str.contains(PATRON_ME, case=False, regex=True) & (cuentas["final"].abs() > TOL)
    return cuentas.loc[m, ["cuenta", "detalle", "rubro", "final"]].reset_index(drop=True)


def valuar_moneda_extranjera(tabla: pd.DataFrame, cotizacion: float) -> pd.DataFrame:
    """tabla: cuenta, detalle, rubro, final (saldo en pesos), importe_me (en moneda extranjera,
    con signo), moneda. Devuelve la valuación al cierre y la diferencia a registrar."""
    t = tabla.copy()
    t["importe_me"] = pd.to_numeric(t.get("importe_me", 0), errors="coerce").fillna(0.0)
    if "moneda" not in t.columns:
        t["moneda"] = "u$s"
    t["cotizacion"] = float(cotizacion or 0)
    t["valuacion"] = (t["importe_me"] * t["cotizacion"]).round(2)
    t["diferencia"] = (t["valuacion"] - t["final"]).round(2)
    return t


def asiento_moneda_extranjera(valuada: pd.DataFrame, cuenta_dif_cambio: int) -> pd.DataFrame:
    v = valuada[valuada["diferencia"].abs() >= TOL]
    if v.empty:
        return _asiento([])
    m = "Valuación de moneda extranjera al tipo de cambio de cierre"
    filas = [_linea(r.cuenta, r.detalle, r.diferencia, m) for r in v.itertuples()]
    filas.append(_linea(cuenta_dif_cambio, "Diferencia de cambio", -float(v["diferencia"].sum()), m))
    return _asiento(filas)
