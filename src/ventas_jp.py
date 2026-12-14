"""AFIP/ARCA "Mis Comprobantes Emitidos" (.xlsx) → Libro IVA Ventas para importar en JP (.xls).

Formato de salida (lo que espera el importador):
  - Excel 97-2003 (.xls), hoja "FISCAL_A".
  - Fila 1: "FACT. FISCAL A MES DE <MES> <AÑO>".
  - Fila 2: Fecha | PV | Nº | Razon social | Sit | CUIT | S/IVA | IVA | TOTAL | Tipo Com
  - Desde la fila 3: comprobantes A y B, ordenados por fecha, Tipo Com y número.
    Fecha como texto dd/mm/aaaa; PV, Nº, CUIT e importes numéricos.

Ojo: en Mis Comprobantes "Neto Gravado Total" ya incluye el neto al 0 %, así que
"Neto Grav. IVA 0%" no se suma (se duplicaría, por ejemplo en notas de débito sin IVA).
"""
from __future__ import annotations

import io
import re
import unicodedata
import zipfile
from collections import Counter
from datetime import date, datetime

import pandas as pd

MESES = ["ENE", "FEB", "MAR", "ABR", "MAY", "JUN", "JUL", "AGO", "SEP", "OCT", "NOV", "DIC"]
TOLERANCIA = 0.05

# código ARCA → Tipo Com del sistema. Editable desde la pantalla.
TABLA_TIPOS = pd.DataFrame([
    {"codigo_arca": 1, "comprobante": "Factura A", "tipo_com": 5, "sigla": "FA", "letra": "A"},
    {"codigo_arca": 3, "comprobante": "Nota de Crédito A", "tipo_com": 6, "sigla": "NCA", "letra": "A"},
    {"codigo_arca": 2, "comprobante": "Nota de Débito A", "tipo_com": 9, "sigla": "NDA", "letra": "A"},
    {"codigo_arca": 6, "comprobante": "Factura B", "tipo_com": 7, "sigla": "FB", "letra": "B"},
    {"codigo_arca": 8, "comprobante": "Nota de Crédito B", "tipo_com": 8, "sigla": "NCB", "letra": "B"},
    {"codigo_arca": 7, "comprobante": "Nota de Débito B", "tipo_com": 10, "sigla": "NDB", "letra": "B"},
])

COLUMNAS = {  # clave interna → encabezado de Mis Comprobantes
    "fecha": "Fecha", "tipo": "Tipo", "pv": "Punto de Venta", "numero": "Número Desde",
    "tipo_doc": "Tipo Doc. Receptor", "nro_doc": "Nro. Doc. Receptor",
    "razon": "Denominación Receptor", "tc": "Tipo Cambio", "neto_gravado": "Neto Gravado Total",
    "neto_no_gravado": "Neto No Gravado", "exento": "Op. Exentas", "iva": "Total IVA",
    "total": "Imp. Total",
}
SALIDA = ["Fecha", "PV", "Nº", "Razon social", "Sit", "CUIT", "S/IVA", "IVA", "TOTAL", "Tipo Com"]


# ------------------------------------------------------------------ utilidades
def _norm(s) -> str:
    t = unicodedata.normalize("NFKD", _txt(s).lower())
    t = "".join(ch for ch in t if not unicodedata.combining(ch))
    return re.sub(r"[^a-z0-9%]+", " ", t).strip()


def _vacio(v) -> bool:
    return v is None or (isinstance(v, float) and v != v) or str(v).strip() == ""


def _txt(v) -> str:
    return "" if _vacio(v) else str(v).strip()


def _num(v) -> float:
    """Número de una celda: float, int o texto (acepta 1.234,56 y 1234.56). Vacío → 0."""
    if _vacio(v):
        return 0.0
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v).strip().replace("$", "").replace(" ", "")
    if not s:
        return 0.0
    if "," in s:
        s = s.replace(".", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0


def _fecha(v) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = _txt(v)
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def _digitos(v) -> str:
    if _vacio(v):
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\D", "", str(v or ""))


def cuit_valido(cuit) -> bool:
    d = _digitos(cuit)
    if len(d) != 11:
        return False
    suma = sum(int(x) * p for x, p in zip(d[:10], (5, 4, 3, 2, 7, 6, 5, 4, 3, 2)))
    dv = 11 - suma % 11
    dv = 0 if dv == 11 else 9 if dv == 10 else dv
    return dv == int(d[10])


def _es_cuit(tipo_doc) -> bool:
    t = _norm(tipo_doc)
    return "cuit" in t or t == "80"


# ------------------------------------------------------------------ lectura
def leer_mis_comprobantes(datos: bytes) -> pd.DataFrame:
    """Lee el .xlsx de Mis Comprobantes Emitidos. Devuelve las columnas de ``COLUMNAS``
    (claves internas); descarta filas sin Tipo."""
    from openpyxl import load_workbook

    wb = load_workbook(io.BytesIO(datos), read_only=True, data_only=True)
    ws = wb.worksheets[0]
    filas = [list(f) for f in ws.iter_rows(values_only=True)]
    wb.close()
    if not filas:
        raise ValueError("El archivo está vacío.")
    a1 = str(filas[0][0] or "").strip() if filas[0] else ""
    i_enc = 1 if a1.lower().startswith("mis") else 0
    if len(filas) <= i_enc:
        raise ValueError("No se encontró la fila de encabezados.")
    encab = {_norm(h): i for i, h in enumerate(filas[i_enc]) if h not in (None, "")}
    idx, faltan = {}, []
    for clave, nombre in COLUMNAS.items():
        n = _norm(nombre)
        if n in encab:
            idx[clave] = encab[n]
        else:
            faltan.append(nombre)
    if faltan:
        raise ValueError("Faltan columnas en el archivo: " + ", ".join(faltan)
                         + ". ¿Es el Excel de Mis Comprobantes Emitidos?")
    registros = []
    for f in filas[i_enc + 1:]:
        val = {k: (f[i] if i < len(f) else None) for k, i in idx.items()}
        if _txt(val["tipo"]) == "":
            continue
        registros.append(val)
    return pd.DataFrame(registros, columns=list(COLUMNAS))


# ------------------------------------------------------------------ conversión
def convertir(df: pd.DataFrame, tabla: pd.DataFrame | None = None) -> tuple[pd.DataFrame, dict]:
    """Convierte las filas leídas al formato de JP.

    Devuelve (salida, avisos). ``salida`` tiene las columnas de ``SALIDA`` más ``_fecha``,
    ``_sigla`` y ``_signo`` para los resúmenes. ``avisos`` tiene: no_exportados (Counter por
    texto de Tipo), sin_nombre, cuit_invalido, descuadre, sin_fecha (listas de dicts).
    """
    tabla = TABLA_TIPOS if tabla is None else tabla
    mapa = {int(r.codigo_arca): r for r in tabla.dropna(subset=["codigo_arca", "tipo_com"]).itertuples()}
    avisos = {"no_exportados": Counter(), "sin_nombre": [], "cuit_invalido": [], "descuadre": [],
              "sin_fecha": []}
    out = []
    for r in df.itertuples(index=False):
        m = re.match(r"\s*(\d+)", _txt(r.tipo))
        codigo = int(m.group(1)) if m else None
        if codigo not in mapa:
            avisos["no_exportados"][_txt(r.tipo)] += 1
            continue
        t = mapa[codigo]
        f = _fecha(r.fecha)
        pv, nro = int(_num(r.pv)), int(_num(r.numero))
        if f is None:
            avisos["sin_fecha"].append({"Tipo": str(r.tipo), "PV": pv, "Nº": nro})
            continue
        tc = _num(r.tc) or 1.0
        s_iva = round((_num(r.neto_gravado) + _num(r.neto_no_gravado) + _num(r.exento)) * tc, 2)
        iva = round(_num(r.iva) * tc, 2)
        total = round(_num(r.total) * tc, 2)
        doc = _digitos(r.nro_doc)
        letra = str(t.letra).strip().upper()
        es_cuit = _es_cuit(r.tipo_doc)
        sit = "RI" if letra == "A" else ("M" if es_cuit else "CF")
        razon = _txt(r.razon)
        if not razon:
            if letra == "B" and not es_cuit:
                razon = "CONSUMIDOR FINAL"
            else:
                razon = f"SIN NOMBRE CUIT {doc}".strip()
                avisos["sin_nombre"].append({"Fecha": f.strftime("%d/%m/%Y"), "Comprobante": t.sigla,
                                             "PV": pv, "Nº": nro, "CUIT": doc, "Total": total})
        if letra == "A" and not cuit_valido(doc):
            avisos["cuit_invalido"].append({"Fecha": f.strftime("%d/%m/%Y"), "Comprobante": t.sigla,
                                            "PV": pv, "Nº": nro, "CUIT": doc, "Total": total})
        dif = round(s_iva + iva - total, 2)
        if abs(dif) > TOLERANCIA:
            avisos["descuadre"].append({"Fecha": f.strftime("%d/%m/%Y"), "Comprobante": t.sigla, "PV": pv,
                                        "Nº": nro, "S/IVA": s_iva, "IVA": iva, "TOTAL": total,
                                        "Diferencia": dif})
        out.append({"Fecha": f.strftime("%d/%m/%Y"), "PV": pv, "Nº": nro, "Razon social": razon, "Sit": sit,
                    "CUIT": int(doc) if doc else 0, "S/IVA": s_iva, "IVA": iva, "TOTAL": total,
                    "Tipo Com": int(t.tipo_com), "_fecha": f, "_sigla": str(t.sigla),
                    "_signo": -1 if "NC" in str(t.sigla).upper() else 1})
    salida = pd.DataFrame(out, columns=SALIDA + ["_fecha", "_sigla", "_signo"])
    if not salida.empty:
        salida = salida.sort_values(["_fecha", "Tipo Com", "PV", "Nº"], kind="stable").reset_index(drop=True)
    return salida, avisos


def mes_predominante(salida: pd.DataFrame) -> tuple[int, int] | None:
    """(año, mes) que más se repite en las fechas."""
    if salida.empty:
        return None
    c = Counter((f.year, f.month) for f in salida["_fecha"])
    return c.most_common(1)[0][0]


def nombre_archivo(anio: int, mes: int) -> str:
    return f"Libro IVA Ventas {mes:02d}-{anio}.xls"


def resumen(salida: pd.DataFrame) -> pd.DataFrame:
    """Cantidad e importes por tipo de comprobante, con un total donde las NC restan."""
    if salida.empty:
        return pd.DataFrame(columns=["Comprobante", "Cantidad", "S/IVA", "IVA", "TOTAL"])
    orden = list(TABLA_TIPOS["sigla"])
    g = salida.groupby("_sigla").agg(Cantidad=("Nº", "size"), **{"S/IVA": ("S/IVA", "sum"),
                                                              "IVA": ("IVA", "sum"), "TOTAL": ("TOTAL", "sum")})
    g = g.reindex([s for s in orden if s in g.index] + [s for s in g.index if s not in orden]).reset_index()
    g = g.rename(columns={"_sigla": "Comprobante"})
    neto = {c: round(float((salida[c] * salida["_signo"]).sum()), 2) for c in ["S/IVA", "IVA", "TOTAL"]}
    g.loc[len(g)] = {"Comprobante": "Total (NC restan)", "Cantidad": int(len(salida)), **neto}
    return g


# ------------------------------------------------------------------ salida .xls
def escribir_xls(salida: pd.DataFrame, anio: int, mes: int) -> bytes:
    import xlwt

    wb = xlwt.Workbook(encoding="utf-8")
    ws = wb.add_sheet("FISCAL_A")
    negrita = xlwt.easyxf("font: bold on")
    importe = xlwt.easyxf(num_format_str="0.00")
    entero = xlwt.easyxf(num_format_str="0")
    ws.write(0, 0, f"FACT. FISCAL A MES DE {MESES[mes - 1]} {anio}", negrita)
    for j, h in enumerate(SALIDA):
        ws.write(1, j, h, negrita)
    for i, r in enumerate(salida[SALIDA].itertuples(index=False), start=2):
        ws.write(i, 0, str(r[0]))                       # Fecha como texto
        ws.write(i, 1, int(r[1]), entero)
        ws.write(i, 2, int(r[2]), entero)
        ws.write(i, 3, str(r[3]))
        ws.write(i, 4, str(r[4]))
        ws.write(i, 5, int(r[5]), entero)
        ws.write(i, 6, float(r[6]), importe)
        ws.write(i, 7, float(r[7]), importe)
        ws.write(i, 8, float(r[8]), importe)
        ws.write(i, 9, int(r[9]), entero)
    for j, ancho in enumerate([11, 6, 10, 40, 5, 13, 14, 13, 14, 9]):
        ws.col(j).width = 256 * ancho
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ------------------------------------------------------------------ varios archivos
def procesar_archivos(archivos: list[tuple[str, bytes]], tabla: pd.DataFrame | None = None) -> dict:
    """Procesa varios archivos (nombre, bytes). Agrupa por el mes predominante de cada archivo.

    Devuelve {"meses": {(año, mes): {"salida", "avisos", "archivos"}}, "errores": [(nombre, msg)],
    "vacios": [nombre]}.
    """
    meses, errores, vacios = {}, [], []
    for nombre, datos in archivos:
        try:
            df = leer_mis_comprobantes(datos)
        except Exception as exc:  # noqa: BLE001
            errores.append((nombre, str(exc)))
            continue
        salida, avisos = convertir(df, tabla)
        clave = mes_predominante(salida)
        if clave is None:
            vacios.append(nombre)
            # igual se informan los tipos no exportados
            meses.setdefault(("sin_mes", nombre), {"salida": salida, "avisos": avisos, "archivos": [nombre]})
            continue
        if clave in meses:
            m = meses[clave]
            m["salida"] = pd.concat([m["salida"], salida], ignore_index=True).sort_values(
                ["_fecha", "Tipo Com", "PV", "Nº"], kind="stable").reset_index(drop=True)
            for k, v in avisos.items():
                m["avisos"][k] += v
            m["archivos"].append(nombre)
        else:
            meses[clave] = {"salida": salida, "avisos": avisos, "archivos": [nombre]}
    return {"meses": meses, "errores": errores, "vacios": vacios}


def zip_meses(meses: dict) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for clave, m in sorted((k, v) for k, v in meses.items() if isinstance(k[0], int)):
            anio, mes = clave
            z.writestr(nombre_archivo(anio, mes), escribir_xls(m["salida"], anio, mes))
    return buf.getvalue()
