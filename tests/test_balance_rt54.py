"""Tests del módulo Balance RT 54.

Los archivos de Oregui son datos reales de un cliente y NO están en el repo. Se buscan en
la carpeta "Armado de balance tipo" (dentro del repo o al lado), o en la ruta de la
variable de entorno BALANCE_RT54_DATOS. Si no están, los tests que los usan se saltean.
"""
from __future__ import annotations

import io
import os
from pathlib import Path

import pandas as pd
import pytest
from openpyxl import load_workbook

from src.balance_rt54 import ajustes as AJ
from src.balance_rt54 import motor as M
from src.balance_rt54 import salida_excel as SX

RAIZ = Path(__file__).resolve().parent.parent
CANDIDATAS = [Path(os.environ["BALANCE_RT54_DATOS"])] if os.environ.get("BALANCE_RT54_DATOS") else []
CANDIDATAS += [RAIZ / "Armado de balance tipo", RAIZ.parent / "Armado de balance tipo"]
DATOS = next((p for p in CANDIDATAS if (p / "Bal-Jwin.xls").exists()), None)

requiere_oregui = pytest.mark.skipif(DATOS is None, reason="No están los archivos de Oregui (Armado de balance tipo)")


def _archivo(nombre):
    for p in (DATOS / nombre, DATOS / "balance-rt54" / nombre):
        if p.exists():
            return p
    pytest.skip(f"Falta {nombre}")


@pytest.fixture(scope="module")
def oregui():
    hist = M.leer_export_jwin(_archivo("Bal-Jwin.xls"))
    ajuste = M.leer_export_jwin(_archivo("Ajxinfldelej.xls"))
    asientos = pd.read_csv(_archivo("ajustes_oregui_2026.csv"))
    mapeo = M.cargar_mapeo(_archivo("mapeo_general.csv"))
    b = M.armar("SOCIEDAD DE PRUEBA S.R.L.", "31/08/2026", hist, ajuste, asientos, mapeo,
                ficha={"inicio": "01/09/2025", "tamano": "pequeña"})
    return {"hist": hist, "ajuste": ajuste, "asientos": asientos, "mapeo": mapeo, "b": b}


# ---------------------------------------------------------------- prueba obligatoria
@requiere_oregui
def test_totales_oregui(oregui):
    t = oregui["b"].totales()
    assert t["activo"] == pytest.approx(3_680_106_466.51, abs=0.01)
    assert t["pasivo"] == pytest.approx(2_794_900_297.83, abs=0.01)
    assert t["pn"] == pytest.approx(660_776_893.76, abs=0.01)
    assert t["resultado"] == pytest.approx(224_429_274.92, abs=0.01)


@requiere_oregui
def test_sugerir_mapeo_coincide_con_oregui(oregui):
    """sugerir_mapeo tiene que coincidir con el mapeo de Oregui en al menos 150 de 151 cuentas
    (se compara el rubro base, antes de reclasificar por saldo contrario)."""
    imput = oregui["hist"][oregui["hist"]["imputable"]]
    assert len(imput) == 151
    sug = M.sugerir_mapeo(imput)
    base = M.mapear(M.combinar(oregui["hist"], oregui["ajuste"]).assign(final=0.0), oregui["mapeo"])
    x = sug.merge(base[["cuenta", "rubro_base"]], left_on="desde", right_on="cuenta")
    assert len(x) == 151
    assert (x["rubro"] == x["rubro_base"]).sum() >= 150


@requiere_oregui
def test_controles_bloqueantes_ok(oregui):
    b = oregui["b"]
    bloq = [c for c in b.controles if c["bloqueante"]]
    assert bloq and all(c["ok"] for c in bloq), [c for c in bloq if not c["ok"]]
    assert M.descarga_habilitada(b.controles)
    # las cuentas en u$s se avisan (no bloquean)
    me = [c for c in b.controles if "moneda extranjera" in c["control"]]
    assert me and not me[0]["ok"] and not me[0]["bloqueante"]


@requiere_oregui
def test_marcar_imputables_costo_de_ventas(oregui):
    h = oregui["hist"].set_index("cuenta")
    assert bool(h.loc[611000000, "imputable"])      # XXX000000 que es cuenta
    assert not bool(h.loc[100000000, "imputable"])  # título


@requiere_oregui
def test_asientos_desbalanceados_bloquean(oregui):
    malos = pd.concat([oregui["asientos"], pd.DataFrame([{"cuenta": 513100000, "detalle": "x",
                                                         "debe": 1000.0, "haber": 0.0, "motivo": ""}])])
    b = M.armar("O", "31/08/2026", oregui["hist"], oregui["ajuste"], malos, oregui["mapeo"])
    assert not M.descarga_habilitada(b.controles)


@requiere_oregui
def test_estado_de_resultados_cierra(oregui):
    b = oregui["b"]
    assert sum(SX.er_lineas(b).values()) == pytest.approx(b.totales()["resultado"], abs=0.01)


@requiere_oregui
def test_excel_para_presentar(oregui):
    b = oregui["b"]
    wb = load_workbook(io.BytesIO(SX.exportar_excel(b)))
    assert {"Carátula", "Situación patrimonial", "Resultados", "Evolución PN", "Notas",
            "Anexo I Bienes de uso", "Anexo II Gastos"} <= set(wb.sheetnames)
    assert not any("ontrol" in s for s in wb.sheetnames)  # los controles no van al Excel que se presenta
    pt = load_workbook(io.BytesIO(SX.exportar_papeles_trabajo(b)))
    assert "Controles" in pt.sheetnames
    assert M.nombre_archivo(b) == "2026-08 BALANCE SOCIEDAD DE PRUEBA S.R.L.xlsx"
    assert M.nombre_archivo(b, "PAPELES DE TRABAJO") == "2026-08 PAPELES DE TRABAJO SOCIEDAD DE PRUEBA S.R.L.xlsx"


@requiere_oregui
def test_comparativo_y_flujo_de_efectivo(oregui):
    """Sin ejercicio anterior real, se usa el mismo balance como 'anterior' reexpresado."""
    o = oregui
    b = M.armar("O", "31/08/2026", o["hist"], o["ajuste"], o["asientos"], o["mapeo"],
                hist_ant=o["hist"], ajuste_ant=o["ajuste"], ajustes_ant=o["asientos"],
                coef_reexpresion=0.8, cierre_anterior="31/08/2025")
    assert b.anterior is not None
    assert b.anterior.totales()["activo"] == pytest.approx(0.8 * 3_680_106_466.51, abs=1)
    ctrl = {c["control"]: c for c in b.controles}
    assert ctrl["Activo = Pasivo + PN + resultado del ejercicio (anterior)"]["ok"]
    assert "PN al inicio = PN al cierre del ejercicio anterior" in ctrl
    efe = SX.flujo_efectivo(b)
    total = sum(v for k in ("operativas", "inversion", "financiacion") for _, v in efe[k])
    assert total == pytest.approx(efe["cierre"] - efe["inicio"], abs=1)
    wb = load_workbook(io.BytesIO(SX.exportar_excel(b)))
    assert "Flujo de efectivo" in wb.sheetnames
    assert wb["Situación patrimonial"].cell(6, 3).value == "31/08/2025"


@requiere_oregui
def test_nombre_nota_editable(oregui):
    m = oregui["mapeo"].copy()
    m = pd.concat([m, pd.DataFrame([{"desde": 114040000, "hasta": 114040000, "rubro": "ACT_OTROS_CRED",
                                     "rubro_si_contrario": "", "funcion": "", "detalle": "",
                                     "nombre_nota": "Anticipos de impuesto a las ganancias"}])])
    b = M.armar("O", "31/08/2026", oregui["hist"], oregui["ajuste"], oregui["asientos"], m)
    fila = b.cuentas[b.cuentas["cuenta"] == 114040000]
    if not fila.empty:
        assert fila.iloc[0]["nombre_nota"] == "Anticipos de impuesto a las ganancias"


@requiere_oregui
def test_mapeo_ida_y_vuelta_csv(oregui):
    csv = M.mapeo_a_csv(oregui["mapeo"])
    m2 = M.cargar_mapeo(io.BytesIO(csv))
    b = M.armar("O", "31/08/2026", oregui["hist"], oregui["ajuste"], oregui["asientos"], m2)
    assert b.totales()["activo"] == pytest.approx(3_680_106_466.51, abs=0.01)
    # con el mapeo completo no hay cuentas nuevas para pedir
    imput = oregui["hist"][oregui["hist"]["imputable"]]
    assert M.cuentas_sin_mapeo(imput, m2).empty


# ---------------------------------------------------------------- ajustes (sin datos reales)
def test_escala_ganancias():
    imp, _ = AJ.impuesto_por_escala(50_000_000, AJ.ESCALA_GANANCIAS_DEFECTO)
    assert imp == pytest.approx(12_500_000)
    imp, _ = AJ.impuesto_por_escala(200_000_000, AJ.ESCALA_GANANCIAS_DEFECTO)
    assert imp == pytest.approx(25_419_893.82 + (200_000_000 - 101_679_575.26) * 0.30, abs=0.01)
    assert AJ.impuesto_por_escala(-5, AJ.ESCALA_GANANCIAS_DEFECTO)[0] == 0


def test_calculo_y_asiento_ganancias():
    r = AJ.calcular_ganancias(100_000_000, 10_000_000, 20_000_000, AJ.ESCALA_GANANCIAS_DEFECTO)
    assert r["base_imponible"] == pytest.approx(90_000_000)
    a = AJ.asiento_ganancias(r["impuesto"], 0, 513100000, 215080000)
    assert AJ.balanceado(a)[0] and a["debe"].sum() == pytest.approx(22_500_000)
    assert AJ.asiento_ganancias(1000, 1000, 1, 2).empty  # ya registrado en JWin


def test_cuadro_bienes_uso_y_asiento():
    cuadro = pd.DataFrame([
        {"bien": "Rodado", "cuenta_origen": 121010000, "cuenta_amort": 121019000,
         "valor_origen_inicio": 1000.0, "altas": 500.0, "bajas": 0, "amort_acum_inicio": 400.0,
         "amort_bajas": 0, "vida_util_anios": 5},
        {"bien": "Muebles casi amortizados", "cuenta_origen": 121020000, "cuenta_amort": 121029000,
         "valor_origen_inicio": 1000.0, "altas": 0, "bajas": 0, "amort_acum_inicio": 950.0,
         "amort_bajas": 0, "vida_util_anios": 10},
        {"bien": "Terreno", "cuenta_origen": 121030000, "cuenta_amort": 0,
         "valor_origen_inicio": 3000.0, "altas": 0, "bajas": 0, "amort_acum_inicio": 0,
         "amort_bajas": 0, "vida_util_anios": 0},
    ])
    c = AJ.cuadro_bienes_uso(cuadro)
    assert list(c["amort_ejercicio"]) == [300.0, 50.0, 0.0]
    assert c["valor_residual"].sum() == pytest.approx(1500 - 700 + 0 + 3000)
    a = AJ.asiento_amortizacion(cuadro, 511900000)
    assert AJ.balanceado(a)[0] and a["debe"].sum() == pytest.approx(350)


def test_separar_deudores_y_acreedores():
    listado = AJ.leer_saldos_clientes(
        "Cliente;Saldo\nJuan;1.000,50\nPedro;-300\nAna;200\nTotal;900,50\n".encode("utf-8"))
    s = AJ.separar_saldos(listado)
    assert s["deudores"] == pytest.approx(1200.5) and s["acreedores"] == pytest.approx(300)
    a = AJ.asiento_separar_acreedores(s["acreedores"], 112010000, 211150000)
    assert AJ.balanceado(a)[0] and a.loc[a["cuenta"] == 211150000, "haber"].iloc[0] == 300


def test_inventario():
    inv = AJ.leer_inventario("Descripcion,Cantidad,Precio\nMaiz,10,100\nSoja,5,200\n".encode())
    r = AJ.comparar_inventario(inv, 1500)
    assert r["inventario"] == 2000 and r["diferencia"] == 500
    a = AJ.asiento_inventario(r["diferencia"], 113010000, 611000000)
    assert AJ.balanceado(a)[0]


def test_moneda_extranjera():
    t = pd.DataFrame([{"cuenta": 111013000, "detalle": "Caja u$s", "rubro": "ACT_CAJA",
                       "final": 100_000.0, "importe_me": 100.0, "moneda": "u$s"}])
    v = AJ.valuar_moneda_extranjera(t, 1_200)
    assert v["valuacion"].iloc[0] == 120_000 and v["diferencia"].iloc[0] == 20_000
    a = AJ.asiento_moneda_extranjera(v, 412090050)
    assert AJ.balanceado(a)[0] and len(a) == 2


@requiere_oregui
def test_primera_vez_con_mapeo_sugerido(oregui):
    """Sin mapeo guardado: sugerir_mapeo + cuentas nuevas de los asientos dan los mismos totales."""
    imput = oregui["hist"][oregui["hist"]["imputable"]]
    sug = M.sugerir_mapeo(imput)
    mapeo, agregadas = M.mapeo_con_cuentas_de_asientos(sug, oregui["asientos"])
    assert list(agregadas["desde"]) == [513100000]
    assert agregadas.iloc[0]["rubro"] == "RES_GANANCIAS"
    b = M.armar("O", "31/08/2026", oregui["hist"], oregui["ajuste"], oregui["asientos"], mapeo)
    t = b.totales()
    assert t["activo"] == pytest.approx(3_680_106_466.51, abs=0.01)
    assert t["resultado"] == pytest.approx(224_429_274.92, abs=0.01)
    assert M.descarga_habilitada(b.controles)


# ---------------------------------------------------------------- cuadro de amortizaciones del estudio
from src.balance_rt54 import cuadro_amortizaciones as CA  # noqa: E402


def _planilla_cuadro(con_rt6=True, vida=False) -> bytes:
    """Planilla inventada con el formato del estudio (grupos combinados arriba de los títulos)."""
    from openpyxl import Workbook
    wb = Workbook()
    wb.active.title = "Resumen"
    ws = wb.create_sheet("CUADRO AMORTIZACION")
    ws["C8"] = "  V A L O R   D E   O R I G E N"; ws.merge_cells("C8:F8")
    ws["G8"] = "    A M O R T I Z A C I O N E S"; ws.merge_cells("G8:J8")
    tit = ["DETALLE", "Valor al Inicio", "Aumentos y Mejoras", "Bajas", "Valor Final del Ejercicio",
           "Anteriores", "Bajas del Ejercicio", "del Ejercicio", "Totales", "VALOR NETO"]
    if con_rt6:
        ws["L8"] = "    R E S O L U C I O N  T E C N I C A Nº 6"; ws.merge_cells("L8:O8")
        tit += ["Valor Original", "Amort del Ejercicio", "Amortización Acumulada", "VALOR NETO"]
    if vida:
        tit += ["Vida útil"]
    for i, t in enumerate(tit):
        ws.cell(9, 2 + i, t)
    filas = [  # bien, inicio, altas, bajas, anteriores, del ejercicio, rt6 origen, rt6 ej, rt6 acum
        ("Rodados", 1000.0, 200.0, 0, 400.0, 240.0, 3000.0, 600.0, 1800.0),
        ("Terrenos", 500.0, 0, 0, 0, 0, 1500.0, 0, 0),
    ]
    for r, (n, ini, alt, baj, ant, ej, o6, e6, a6) in enumerate(filas, 12):
        vals = [n, ini, alt, baj, ini + alt - baj, ant, 0, ej, ant + ej, ini + alt - baj - ant - ej]
        if con_rt6:
            vals += [o6, e6, a6, o6 - a6]
        if vida:
            vals += [5 if n == "Rodados" else 0]
        for i, v in enumerate(vals):
            ws.cell(r, 2 + i, v)
    ws.cell(15, 2, "TOTALES")
    ws.cell(16, 2, "Fila que no es un bien")
    ws.cell(16, 3, 99999)
    out = io.BytesIO(); wb.save(out)
    return out.getvalue()


def test_leer_cuadro_con_rt6():
    datos = _planilla_cuadro()
    assert CA.hojas_candidatas(datos) == ["CUADRO AMORTIZACION"]
    cu, info = CA.leer_cuadro_amortizaciones(datos)
    assert info["rt6"] and list(cu["bien"]) == ["Rodados", "Terrenos"]  # corta en TOTALES
    c = AJ.cuadro_bienes_uso(cu)
    rod = c.iloc[0]
    # valores de cierre = columnas RT 6; inicio por diferencia
    assert rod["valor_origen_cierre"] == 3000 and rod["amort_acum_cierre"] == 1800
    assert rod["amort_ejercicio"] == 600 and rod["valor_origen_inicio"] == 2800
    assert rod["vida_util_anios"] == 5          # 1200 / 240, de los valores históricos
    assert c.iloc[1]["amort_ejercicio"] == 0    # terreno


def test_leer_cuadro_sin_rt6_y_con_vida_util():
    cu, info = CA.leer_cuadro_amortizaciones(_planilla_cuadro(con_rt6=False, vida=True))
    assert not info["rt6"]
    c = AJ.cuadro_bienes_uso(cu)
    assert c.iloc[0]["valor_origen_cierre"] == 1200 and c.iloc[0]["amort_acum_cierre"] == 640
    assert list(info["vidas"]["como"]) == ["de la planilla", "de la planilla"]
    assert list(c["vida_util_anios"]) == [5, 0]


def test_cuadro_al_anio_siguiente_usa_vida_util():
    cu, _ = CA.leer_cuadro_amortizaciones(_planilla_cuadro())
    cuentas = pd.DataFrame(columns=["cuenta", "detalle", "rubro", "final", "debe_hist"])
    sig = AJ.cuadro_bienes_uso(AJ.proponer_cuadro(cuentas, AJ.cuadro_bienes_uso(cu), 1.5))
    rod = sig.iloc[0]
    assert rod["valor_origen_inicio"] == 4500 and rod["amort_acum_inicio"] == 2700
    assert rod["amort_ejercicio"] == 900        # 4500 / 5 años
    assert sig.iloc[1]["amort_ejercicio"] == 0


def test_planilla_sin_cuadro_da_error_claro():
    from openpyxl import Workbook
    wb = Workbook(); wb.active["A1"] = "nada"
    out = io.BytesIO(); wb.save(out)
    with pytest.raises(ValueError, match="cuadro de amortizaciones"):
        CA.leer_cuadro_amortizaciones(out.getvalue())


@requiere_oregui
def test_cuadro_oregui_coincide_con_jwin(oregui):
    for nombre in ("Ajuste Balance Oregui 2026.xlsx", "Ajuste Balance Oregui 2026.xls"):
        cu, info = CA.leer_cuadro_amortizaciones(_archivo(nombre).read_bytes())
        assert info["hoja"] == "CUADRO AMORTIZACION" and info["rt6"]
        k = CA.controlar_contra_jwin(AJ.cuadro_bienes_uso(cu), oregui["b"].cuentas)
        assert k["ok"], k
        assert k["origen_jwin"] == pytest.approx(302_767_037.49, abs=0.01)
    b = M.armar("O", "31/08/2026", oregui["hist"], oregui["ajuste"], oregui["asientos"], oregui["mapeo"],
                cuadro_bu=AJ.cuadro_bienes_uso(cu))
    ctrl = {c["control"]: c for c in b.controles}
    assert ctrl["Cuadro de amortizaciones = saldos de bienes de uso en JWin"]["ok"]
    wb = load_workbook(io.BytesIO(SX.exportar_excel(b)))
    ws = wb["Anexo I Bienes de uso"]
    assert ws.cell(6, 2).value == "Valor de origen al inicio" and ws.cell(7, 1).value == "Rodados"
