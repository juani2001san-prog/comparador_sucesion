"""Generador de estados contables uniformes (RT 54) a partir de los exports de JWin.

Basado en el motor probado con los datos de Oregui (cierre 31/08/2026) (balance_rt54.py).
La lógica contable (lectura, combinación histórico + RT 6, asientos, mapeo por
rangos, ESP/ER/anexo de gastos) se mantiene igual. Agregados respecto del original:

- ``mapear`` deja también ``rubro_base`` (rubro antes de reclasificar por saldo
  contrario) y ``nombre_nota`` (nombre editable con que la cuenta sale en notas).
- Comparativo: ``Balance.anterior`` (otro Balance, reexpresado con ``reexpresar``).
- Controles 5 (PN inicio = PN cierre anterior), 6 (pasivo con saldo deudor) y
  8 (amortización vs anexo), y la marca ``bloqueante`` en cada control.

Entradas:
  - Bal-Jwin: balance de sumas y saldos histórico (Cuenta, Detalle, Saldo Ant, Debe, Haber, Saldo)
  - Ajxinfldelej: ajuste por inflación del ejercicio, mismo formato
  - mapeo: rangos de códigos -> rubro (y rubro si el saldo es contrario)
  - rubros.csv: lista de rubros uniformes y su orden
  - ajustes (opcional): asientos de ajuste/reclasificación (cuenta, detalle, debe, haber, motivo)

Convención: saldo positivo = deudor, negativo = acreedor.
"""
from __future__ import annotations

import io
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

AQUI = Path(__file__).parent
TOL = 1.0  # tolerancia de controles, en pesos

COLUMNAS_MAPEO = ["desde", "hasta", "rubro", "rubro_si_contrario", "funcion", "detalle", "nombre_nota"]
FUNCIONES = ["", "ADM", "COM", "FIN"]


# ---------------------------------------------------------------- lectura
def leer_export_jwin(origen) -> pd.DataFrame:
    """Lee un export de JWin (aunque diga .xls suele ser .xlsx) y devuelve sus cuentas,
    con la columna ``imputable`` marcada."""
    if isinstance(origen, (bytes, bytearray)):
        datos = bytes(origen)
    elif hasattr(origen, "getvalue"):
        datos = origen.getvalue()
    elif hasattr(origen, "read"):
        datos = origen.read()
    else:
        datos = Path(origen).read_bytes()
    motor = "openpyxl" if datos[:2] == b"PK" else "xlrd"
    df = pd.read_excel(io.BytesIO(datos), engine=motor, header=0)
    df = df.iloc[:, :6]
    df.columns = ["cuenta", "detalle", "saldo_ant", "debe", "haber", "saldo"]
    df = df[pd.to_numeric(df["cuenta"], errors="coerce").notna()].copy()
    df["cuenta"] = df["cuenta"].astype("int64")
    df["detalle"] = df["detalle"].astype(str).str.strip()
    for c in ["saldo_ant", "debe", "haber", "saldo"]:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0.0)
    df["imputable"] = marcar_imputables(df)
    return df.reset_index(drop=True)


def marcar_imputables(df: pd.DataFrame) -> list[bool]:
    """En JWin los títulos son X00000000, XX0000000 y XXX000000, pero un código XXX000000
    puede ser cuenta (ej. 611000000 Costo de Ventas). Un XXX000000 es título solo si su
    debe y saldo coinciden con la suma de las cuentas que empiezan con esos 3 dígitos."""
    codigos = df["cuenta"].tolist()
    res = []
    for c, debe, saldo in zip(df["cuenta"], df["debe"], df["saldo"]):
        if c % 1_000_000 != 0 or c < 100_000_000:
            res.append(True); continue
        if c % 10_000_000 == 0:   # niveles 1 y 2: siempre títulos si tienen cuentas debajo
            res.append(not any(o != c and str(o)[0] == str(c)[0] for o in codigos)); continue
        hijos = df[(df["cuenta"] != c) & (df["cuenta"] // 1_000_000 == c // 1_000_000)]
        es_titulo = (not hijos.empty and abs(hijos["debe"].sum() - debe) < TOL
                     and abs(hijos["saldo"].sum() - saldo) < TOL)
        res.append(not es_titulo)
    return res


def combinar(hist: pd.DataFrame, ajuste: pd.DataFrame | None) -> pd.DataFrame:
    """Saldo ajustado = saldo histórico (Bal-Jwin) + saldo del ajuste RT 6 (Ajxinfldelej)."""
    base = hist[hist["imputable"]][["cuenta", "detalle", "saldo", "debe", "haber"]].rename(
        columns={"saldo": "historico", "debe": "debe_hist", "haber": "haber_hist"})
    if ajuste is not None:
        aj = ajuste[["cuenta", "saldo"]].rename(columns={"saldo": "ajuste_rt6"})
        base = base.merge(aj, on="cuenta", how="left")
    else:
        base["ajuste_rt6"] = 0.0
    base["ajuste_rt6"] = base["ajuste_rt6"].fillna(0.0)
    base["ajustado"] = base["historico"] + base["ajuste_rt6"]
    return base


def normalizar_asientos(ajustes: pd.DataFrame | None) -> pd.DataFrame:
    """Deja una tabla de asientos con columnas cuenta, detalle, debe, haber, motivo
    (descarta filas vacías). Acepta lo que devuelve un st.data_editor."""
    cols = ["cuenta", "detalle", "debe", "haber", "motivo"]
    if ajustes is None or len(ajustes) == 0:
        return pd.DataFrame(columns=cols)
    a = ajustes.copy()
    for c in cols:
        if c not in a.columns:
            a[c] = "" if c in ("detalle", "motivo") else 0.0
    a["cuenta"] = pd.to_numeric(a["cuenta"], errors="coerce")
    a = a[a["cuenta"].notna()].copy()
    a["cuenta"] = a["cuenta"].astype("int64")
    a["debe"] = pd.to_numeric(a["debe"], errors="coerce").fillna(0.0)
    a["haber"] = pd.to_numeric(a["haber"], errors="coerce").fillna(0.0)
    a["detalle"] = a["detalle"].fillna("").astype(str)
    a["motivo"] = a["motivo"].fillna("").astype(str)
    a = a[(a["debe"].abs() > 0) | (a["haber"].abs() > 0)]
    return a[cols].reset_index(drop=True)


def aplicar_ajustes(saldos: pd.DataFrame, ajustes: pd.DataFrame | None) -> pd.DataFrame:
    s = saldos.copy()
    s["asientos"] = 0.0
    ajustes = normalizar_asientos(ajustes)
    if ajustes.empty:
        s["final"] = s["ajustado"]
        return s
    a = ajustes.copy()
    a["neto"] = a["debe"].fillna(0) - a["haber"].fillna(0)
    agg = a.groupby("cuenta").agg(neto=("neto", "sum"), detalle=("detalle", "first")).reset_index()
    nuevas = agg[~agg["cuenta"].isin(s["cuenta"])]
    if not nuevas.empty:
        s = pd.concat([s, pd.DataFrame({"cuenta": nuevas["cuenta"], "detalle": nuevas["detalle"],
                                        "historico": 0.0, "debe_hist": 0.0, "haber_hist": 0.0,
                                        "ajuste_rt6": 0.0, "ajustado": 0.0,
                                        "asientos": 0.0})], ignore_index=True)
    s = s.merge(agg[["cuenta", "neto"]], on="cuenta", how="left")
    s["asientos"] = s["neto"].fillna(0.0)
    s = s.drop(columns="neto")
    s["final"] = s["ajustado"] + s["asientos"]
    return s.sort_values("cuenta").reset_index(drop=True)


# ---------------------------------------------------------------- mapeo
def cargar_rubros() -> pd.DataFrame:
    return pd.read_csv(AQUI / "rubros.csv").sort_values("orden").reset_index(drop=True)


def preparar_mapeo(m: pd.DataFrame) -> pd.DataFrame:
    """Normaliza un mapeo (leído de CSV, de Supabase o de un data_editor)."""
    m = m.copy()
    for c in COLUMNAS_MAPEO:
        if c not in m.columns:
            m[c] = ""
    m["desde"] = pd.to_numeric(m["desde"], errors="coerce")
    m["hasta"] = pd.to_numeric(m["hasta"], errors="coerce").fillna(m["desde"])
    m = m[m["desde"].notna()].copy()
    m["desde"] = m["desde"].astype("int64"); m["hasta"] = m["hasta"].astype("int64")
    for c in ["rubro", "rubro_si_contrario", "funcion", "detalle", "nombre_nota"]:
        m[c] = m[c].fillna("").astype(str).replace({"nan": "", "None": ""})
    m["ancho"] = m["hasta"] - m["desde"]
    return m.sort_values(["ancho", "desde"]).reset_index(drop=True)  # el rango más chico gana


def cargar_mapeo(path) -> pd.DataFrame:
    m = pd.read_csv(path, dtype={"rubro_si_contrario": str, "funcion": str, "nombre_nota": str})
    return preparar_mapeo(m)


def mapeo_a_csv(m: pd.DataFrame) -> bytes:
    m = preparar_mapeo(m)
    return m[COLUMNAS_MAPEO].sort_values(["desde", "hasta"]).to_csv(index=False).encode("utf-8")


def _fila_mapeo(mapeo: pd.DataFrame, c: int):
    fila = mapeo[(mapeo["desde"] <= c) & (mapeo["hasta"] >= c)]
    return None if fila.empty else fila.iloc[0]


def mapear(saldos: pd.DataFrame, mapeo: pd.DataFrame) -> pd.DataFrame:
    mapeo = preparar_mapeo(mapeo)
    s = saldos.copy()
    rubros, bases, funciones, nombres = [], [], [], []
    for c, v, det in zip(s["cuenta"], s["final"], s["detalle"]):
        f = _fila_mapeo(mapeo, c)
        if f is None:
            rubros.append("SIN_MAPEAR"); bases.append("SIN_MAPEAR"); funciones.append(""); nombres.append(det)
            continue
        r = f["rubro"]
        bases.append(r)
        # saldo contrario a su naturaleza: activo acreedor o pasivo deudor -> se reclasifica
        contrario = (v < -TOL) if str(c)[0] == "1" else (v > TOL) if str(c)[0] == "2" else False
        if contrario and f["rubro_si_contrario"]:
            r = f["rubro_si_contrario"]
        rubros.append(r); funciones.append(f["funcion"])
        # el nombre para notas solo aplica si la fila es de esa cuenta puntual
        nombres.append(f["nombre_nota"] if f["nombre_nota"] and f["desde"] == f["hasta"] == c else det)
    s["rubro"] = rubros
    s["rubro_base"] = bases
    s["funcion"] = funciones
    s["nombre_nota"] = nombres
    return s


def _normalizar(txt: str) -> str:
    t = unicodedata.normalize("NFKD", str(txt).lower())
    t = "".join(ch for ch in t if not unicodedata.combining(ch))
    return " ".join(t.replace(".", "").replace("`", " ").split())


CONTRARIOS = {"ACT_CAJA": "PAS_PRESTAMOS", "ACT_CRED_VENTAS": "PAS_DEUDAS_COM",
              "ACT_OTROS_CRED": "PAS_OTRAS_DEUDAS", "PAS_CARGAS_FISC": "ACT_OTROS_CRED",
              "PAS_OTRAS_DEUDAS": "ACT_OTROS_CRED"}


def sugerir_mapeo(cuentas: pd.DataFrame, reglas_path=AQUI / "reglas_nombres.csv") -> pd.DataFrame:
    """Propone rubro y función para un plan de cuentas que no se conoce, leyendo el nombre
    de cada cuenta y el primer dígito del código (1 activo, 2 pasivo, 3 PN, 4 ingresos,
    5 egresos, 6 costos). Devuelve una tabla para revisar y guardar como mapeo de la sociedad."""
    reglas = pd.read_csv(reglas_path, dtype=str).fillna("")
    filas = []
    for c, det in zip(cuentas["cuenta"], cuentas["detalle"]):
        grupo, nombre = str(c)[0], _normalizar(det)
        elegida = None
        for r in reglas[reglas["grupo"] == grupo].itertuples():
            if not r.palabras or re.search(r.palabras, nombre):
                elegida = r; break
        rubro = elegida.rubro if elegida is not None else "SIN_MAPEAR"
        # si un activo puede quedar acreedor (bancos, cuentas corrientes) se ofrece el rubro contrario
        filas.append({"desde": int(c), "hasta": int(c), "rubro": rubro,
                      "rubro_si_contrario": CONTRARIOS.get(rubro, ""),
                      "funcion": elegida.funcion if elegida is not None else "", "detalle": det,
                      "nombre_nota": "",
                      "por_defecto": elegida is not None and not elegida.palabras})
    return pd.DataFrame(filas)


def cuentas_sin_mapeo(cuentas: pd.DataFrame, mapeo: pd.DataFrame | None) -> pd.DataFrame:
    """Cuentas (imputables) que no caen en ningún rango del mapeo guardado."""
    if mapeo is None or len(mapeo) == 0:
        return cuentas.copy()
    m = preparar_mapeo(mapeo)
    mask = [_fila_mapeo(m, c) is None for c in cuentas["cuenta"]]
    return cuentas[mask].copy()


def completar_mapeo(cuentas: pd.DataFrame, mapeo: pd.DataFrame | None) -> pd.DataFrame:
    """Mapeo guardado + sugerencias solo para las cuentas nuevas. Devuelve columnas de
    COLUMNAS_MAPEO más ``por_defecto`` y ``nueva``."""
    nuevas = cuentas_sin_mapeo(cuentas, mapeo)
    sug = sugerir_mapeo(nuevas) if not nuevas.empty else pd.DataFrame(columns=COLUMNAS_MAPEO + ["por_defecto"])
    sug["nueva"] = True
    if mapeo is None or len(mapeo) == 0:
        return sug.reset_index(drop=True)
    base = preparar_mapeo(mapeo)[COLUMNAS_MAPEO].copy()
    base["por_defecto"] = False
    base["nueva"] = False
    out = pd.concat([base, sug], ignore_index=True)
    return out.sort_values(["desde", "hasta"]).reset_index(drop=True)


def mapeo_con_cuentas_de_asientos(mapeo: pd.DataFrame, asientos: pd.DataFrame | None):
    """Si los asientos usan cuentas que no están en el plan (ni en el mapeo), les propone
    rubro con ``sugerir_mapeo``. Devuelve (mapeo ampliado, filas agregadas)."""
    a = normalizar_asientos(asientos)
    if a.empty:
        return mapeo, pd.DataFrame(columns=COLUMNAS_MAPEO)
    ctas = a.groupby("cuenta", as_index=False)["detalle"].first()
    nuevas = cuentas_sin_mapeo(ctas, mapeo)
    if nuevas.empty:
        return mapeo, pd.DataFrame(columns=COLUMNAS_MAPEO)
    sug = sugerir_mapeo(nuevas)[COLUMNAS_MAPEO]
    return preparar_mapeo(pd.concat([mapeo, sug], ignore_index=True))[COLUMNAS_MAPEO], sug


# ---------------------------------------------------------------- estados
@dataclass
class Balance:
    sociedad: str
    cierre: str
    cuentas: pd.DataFrame
    rubros: pd.DataFrame
    controles: list = field(default_factory=list)
    ficha: dict = field(default_factory=dict)
    anterior: "Balance | None" = None
    cierre_anterior: str = ""
    cuadro_bu: pd.DataFrame | None = None       # cuadro de amortizaciones (ver ajustes.cuadro_bienes_uso)
    moneda_extranjera: pd.DataFrame | None = None  # ver ajustes.valuar_moneda_extranjera
    impuesto: dict | None = None                 # ver ajustes.calcular_ganancias
    asientos: pd.DataFrame | None = None         # asientos de ajuste aplicados

    def total_rubro(self, codigo: str) -> float:
        return float(self.cuentas.loc[self.cuentas["rubro"] == codigo, "final"].sum())

    def esp(self) -> pd.DataFrame:
        filas = []
        for _, r in self.rubros.iterrows():
            if r["grupo"] == "RESULTADOS":
                continue
            v = self.total_rubro(r["codigo"])
            signo = 1 if r["grupo"].startswith("ACTIVO") else -1
            filas.append({"grupo": r["grupo"], "rubro": r["rubro"], "codigo": r["codigo"], "importe": signo * v})
        return pd.DataFrame(filas)

    def er(self) -> pd.DataFrame:
        filas = []
        for _, r in self.rubros[self.rubros["grupo"] == "RESULTADOS"].iterrows():
            filas.append({"rubro": r["rubro"], "codigo": r["codigo"], "importe": -self.total_rubro(r["codigo"])})
        return pd.DataFrame(filas)

    def totales(self) -> dict:
        esp = self.esp()
        return {
            "activo": float(esp.loc[esp["grupo"].str.startswith("ACTIVO"), "importe"].sum()),
            "pasivo": float(esp.loc[esp["grupo"].str.startswith("PASIVO"), "importe"].sum()),
            "pn": float(esp.loc[esp["grupo"] == "PATRIMONIO NETO", "importe"].sum()),
            "resultado": float(self.er()["importe"].sum()),
        }

    def pn_movimientos(self) -> dict:
        """Saldos de PN al inicio, movimientos y cierre por componente (como en el EEPN)."""
        cods = ["PN_CAPITAL", "PN_AJUSTE_CAPITAL", "PN_RESERVAS", "PN_RNA"]
        cu = self.cuentas
        cierre = [float(-cu.loc[cu["rubro"] == c, "final"].sum()) for c in cods]
        # movimientos del ejercicio registrados en las cuentas de PN (valores históricos)
        mov = [float(-(cu.loc[cu["rubro"] == c, "debe_hist"].sum() - cu.loc[cu["rubro"] == c, "haber_hist"].sum()))
               for c in cods]
        inicio = [x - m for x, m in zip(cierre, mov)]
        return {"codigos": cods, "inicio": inicio, "movimientos": mov, "cierre": cierre,
                "resultado": self.totales()["resultado"]}

    def anexo_gastos(self) -> pd.DataFrame:
        g = self.cuentas[self.cuentas["rubro"].isin(["RES_GASTOS", "RES_FINANCIEROS"]) & (self.cuentas["final"] > 0)]
        g = g[(g["funcion"] != "") & ~g["detalle"].map(_normalizar).str.contains("recpam|tenencia|diferencia de cambio")]
        idx = "nombre_nota" if "nombre_nota" in g.columns else "detalle"
        t = g.pivot_table(index=idx, columns="funcion", values="final", aggfunc="sum", fill_value=0.0)
        t.index.name = "detalle"
        for c in ["ADM", "COM", "FIN"]:
            if c not in t.columns:
                t[c] = 0.0
        t = t[["ADM", "COM", "FIN"]]
        t["TOTAL"] = t.sum(axis=1)
        return t.sort_values("TOTAL", ascending=False)

    def amortizacion_resultados(self) -> float:
        """Amortizaciones cargadas a resultados (cuentas de gasto/costo con 'amortiz' en el nombre)."""
        cu = self.cuentas
        m = cu["rubro"].str.startswith("RES_") & cu["detalle"].map(_normalizar).str.contains("amortiz")
        return float(cu.loc[m, "final"].sum())


def reexpresar(b: Balance, coeficiente: float) -> Balance:
    """Reexpresa un balance del ejercicio anterior a moneda de cierre del actual."""
    if not coeficiente or coeficiente == 1:
        return b
    cu = b.cuentas.copy()
    for c in ["historico", "debe_hist", "haber_hist", "ajuste_rt6", "ajustado", "asientos", "final"]:
        if c in cu.columns:
            cu[c] = cu[c] * coeficiente
    return Balance(b.sociedad, b.cierre, cu, b.rubros, b.controles, b.ficha)


CONTROLES_BLOQUEANTES = 5


def correr_controles(b: Balance, hist: pd.DataFrame, ajuste: pd.DataFrame | None,
                     anteriores: tuple | None = None) -> list:
    """Controles de pantalla. Los cinco primeros (``bloqueante=True``) impiden la descarga."""
    c = []

    def ok(nombre, cond, detalle="", bloqueante=False):
        c.append({"control": nombre, "ok": bool(cond), "detalle": detalle, "bloqueante": bloqueante})

    # 1. sumas iguales en los exports
    exports = [("histórico", hist), ("ajuste RT 6", ajuste)]
    if anteriores:
        exports += [("histórico anterior", anteriores[0]), ("ajuste RT 6 anterior", anteriores[1])]
    for nom, df in exports:
        if df is None:
            continue
        dif = df.loc[df["imputable"], "debe"].sum() - df.loc[df["imputable"], "haber"].sum()
        ok(f"Debe = Haber ({nom})", abs(dif) < TOL, f"diferencia {dif:,.2f}", True)
    # 2. todas mapeadas
    sin = b.cuentas[(b.cuentas["rubro"] == "SIN_MAPEAR") & (b.cuentas["final"].abs() > TOL)]
    ok("Todas las cuentas con saldo tienen rubro", sin.empty,
       ", ".join(f"{r.cuenta} {r.detalle}" for r in sin.itertuples()), True)
    # 3. ecuación patrimonial (con el resultado del ejercicio dentro del PN), en los dos ejercicios
    for etiqueta, bal in [("actual", b), ("anterior", b.anterior)]:
        if bal is None:
            continue
        t = bal.totales()
        dif = t["activo"] - t["pasivo"] - t["pn"] - t["resultado"]
        ok(f"Activo = Pasivo + PN + resultado del ejercicio ({etiqueta})", abs(dif) < TOL,
           f"A {t['activo']:,.2f} | P {t['pasivo']:,.2f} | PN {t['pn']:,.2f} | Res {t['resultado']:,.2f}"
           f" | dif {dif:,.2f}", True)
    # 4. asientos de ajuste balanceados
    ok("Asientos de ajuste balanceados", abs(b.cuentas["asientos"].sum()) < TOL,
       f"diferencia {b.cuentas['asientos'].sum():,.2f}", True)
    # 5. PN al inicio = PN al cierre anterior
    if b.anterior is not None:
        ini = sum(b.pn_movimientos()["inicio"])
        ta = b.anterior.totales()
        cierre_ant = ta["pn"] + ta["resultado"]
        ok("PN al inicio = PN al cierre del ejercicio anterior", abs(ini - cierre_ant) < TOL,
           f"inicio {ini:,.2f} | cierre anterior {cierre_ant:,.2f} | dif {ini - cierre_ant:,.2f}", True)
    # 6. alertas de saldos con signo contrario a su naturaleza
    cu = b.cuentas
    rar = cu[(cu["rubro"].str.startswith(("ACT_", "ANC_"))) & (cu["final"] < -TOL)
             & ~cu["detalle"].str.contains("Amort", case=False)]
    ok("Sin cuentas de activo con saldo acreedor", rar.empty,
       ", ".join(f"{r.detalle} {r.final:,.0f}" for r in rar.itertuples()))
    rar = cu[(cu["rubro"].str.startswith(("PAS_", "PNC_"))) & (cu["final"] > TOL)]
    ok("Sin cuentas de pasivo con saldo deudor", rar.empty,
       ", ".join(f"{r.detalle} {r.final:,.0f}" for r in rar.itertuples()))
    # 7. cuentas en moneda extranjera
    me = cu[cu["detalle"].str.contains(r"u\$s|dolar|dólar|euro", case=False, regex=True)
            & (cu["final"].abs() > TOL)]
    valuada = b.moneda_extranjera is not None and len(b.moneda_extranjera) > 0
    ok("Cuentas en moneda extranjera valuadas al tipo de cambio de cierre", me.empty or valuada,
       ("Valuadas en el paso de ajustes. " if valuada else "") +
       ", ".join(f"{r.detalle} {r.final:,.2f}" for r in me.itertuples()))
    # 8. amortización en resultados vs anexo de bienes de uso, y cuadro vs saldos de JWin
    if b.cuadro_bu is not None and len(b.cuadro_bu) > 0:
        from .cuadro_amortizaciones import controlar_contra_jwin
        k = controlar_contra_jwin(b.cuadro_bu, cu)
        ok("Cuadro de amortizaciones = saldos de bienes de uso en JWin", k["ok"],
           f"valor de origen: cuadro {k['origen_cuadro']:,.2f} | JWin {k['origen_jwin']:,.2f} | "
           f"dif {k['dif_origen']:,.2f} — amort. acumulada: cuadro {k['amort_cuadro']:,.2f} | "
           f"JWin {k['amort_jwin']:,.2f} | dif {k['dif_amort']:,.2f}")
        anexo = float(b.cuadro_bu["amort_ejercicio"].sum())
        res = b.amortizacion_resultados()
        ok("Amortización del ejercicio en resultados = anexo de bienes de uso", abs(anexo - res) < TOL,
           f"resultados {res:,.2f} | anexo {anexo:,.2f} | dif {res - anexo:,.2f}")
    return c


def descarga_habilitada(controles: list) -> bool:
    return all(c["ok"] for c in controles if c.get("bloqueante"))


def armar(sociedad, cierre, hist, ajuste=None, ajustes=None, mapeo=None, *,
          hist_ant=None, ajuste_ant=None, ajustes_ant=None, coef_reexpresion: float = 1.0,
          cierre_anterior: str = "", ficha: dict | None = None, cuadro_bu=None,
          moneda_extranjera=None, impuesto=None) -> Balance:
    if mapeo is None:
        raise ValueError("Falta el mapeo de cuentas a rubros de la sociedad")
    rubros = cargar_rubros()
    saldos = aplicar_ajustes(combinar(hist, ajuste), ajustes)
    cuentas = mapear(saldos, mapeo)
    b = Balance(sociedad, cierre, cuentas, rubros, ficha=dict(ficha or {}),
                cierre_anterior=cierre_anterior, cuadro_bu=cuadro_bu,
                moneda_extranjera=moneda_extranjera, impuesto=impuesto,
                asientos=normalizar_asientos(ajustes))
    anteriores = None
    if hist_ant is not None:
        s_ant = aplicar_ajustes(combinar(hist_ant, ajuste_ant), ajustes_ant)
        ant = Balance(sociedad, cierre_anterior, mapear(s_ant, mapeo), rubros)
        b.anterior = reexpresar(ant, coef_reexpresion)
        anteriores = (hist_ant, ajuste_ant)
    b.controles = correr_controles(b, hist, ajuste, anteriores)
    return b


def nombre_archivo(b: Balance, tipo: str = "BALANCE") -> str:
    """'AAAA-MM BALANCE <Sociedad>.xlsx' a partir del cierre dd/mm/aaaa."""
    try:
        d, m, a = b.cierre.split("/")
        pref = f"{int(a):04d}-{int(m):02d}"
    except Exception:
        pref = b.cierre.replace("/", "-")
    soc = re.sub(r'[\\/:*?"<>|]+', "", b.sociedad).strip().rstrip(". ")
    return f"{pref} {tipo} {soc}.xlsx"
