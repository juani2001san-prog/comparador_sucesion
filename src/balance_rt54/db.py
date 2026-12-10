"""Balance RT 54 — fichas y mapeos de cada sociedad en Supabase
================================================================

Misma idea que ``clientes_db`` y ``tareas_db``. Dos tablas (ver
``sql/balance_rt54_setup.sql``):

- ``balance_sociedades``: ficha fija de la sociedad + cuadro de bienes de uso
  del último ejercicio (para arrancar el año siguiente).
- ``balance_mapeos``: mapeo de cuentas a rubros de cada sociedad (incluye el
  nombre editado con que cada cuenta sale en las notas).

Si no hay credenciales o las tablas no existen, ``disponible()`` devuelve False
y la sección trabaja con archivos (bajar / subir el mapeo y la ficha).
"""
from __future__ import annotations

from datetime import datetime, timezone

import pandas as pd
import streamlit as st

from .motor import COLUMNAS_MAPEO, preparar_mapeo

CAMPOS_FICHA = ["razon_social", "cuit", "domicilio", "actividad", "inscripcion", "fecha_cierre",
                "capital", "tamano"]


def _ahora() -> str:
    return datetime.now(timezone.utc).isoformat()


def hay_conexion() -> bool:
    try:
        cfg = st.secrets["supabase"]
        return bool(cfg.get("url") and cfg.get("key"))
    except Exception:
        return False


@st.cache_resource(show_spinner=False)
def _cliente():
    from supabase import create_client
    cfg = st.secrets["supabase"]
    return create_client(cfg["url"], cfg["key"])


def disponible() -> tuple[bool, str]:
    """(True, "") si se puede usar Supabase; si no, (False, motivo)."""
    if not hay_conexion():
        return False, "No están configuradas las credenciales de Supabase."
    # se prueba una sola vez por sesión: si Supabase no responde, no demorar cada clic
    clave = "_brt_db_disponible"
    if clave in st.session_state:
        return st.session_state[clave]
    try:
        _cliente().table("balance_sociedades").select("id").limit(1).execute()
        _cliente().table("balance_mapeos").select("sociedad_id").limit(1).execute()
        res = (True, "")
    except Exception as exc:  # noqa: BLE001
        texto = str(exc).lower()
        sin_conexion = any(p in texto for p in ("name or service", "getaddrinfo", "nodename", "connect",
                                               "timed out", "timeout", "unreachable"))
        if sin_conexion:
            res = (False, "No se pudo conectar con Supabase (el proyecto puede estar pausado).")
        else:
            res = (False, "Las tablas del Balance RT 54 no existen en Supabase "
                          "(hay que correr sql/balance_rt54_setup.sql).")
    st.session_state[clave] = res
    return res


# --------------------------------------------------------------------------- #
# Sociedades (fichas)
# --------------------------------------------------------------------------- #

def listar_sociedades() -> list[dict]:
    res = _cliente().table("balance_sociedades").select("*").order("razon_social").execute()
    return res.data or []


def guardar_sociedad(datos: dict, sociedad_id: int | None = None) -> dict:
    """Crea o actualiza la ficha. Los campos que no son columnas van a ``extra`` (jsonb)."""
    fila = {k: (datos.get(k) or None) for k in CAMPOS_FICHA}
    fila["extra"] = {k: v for k, v in datos.items() if k not in CAMPOS_FICHA and k != "id"}
    fila["actualizado_en"] = _ahora()
    t = _cliente().table("balance_sociedades")
    if sociedad_id:
        res = t.update(fila).eq("id", sociedad_id).execute()
    else:
        res = t.insert(fila).execute()
    return (res.data or [{}])[0]


def ficha_desde_fila(fila: dict) -> dict:
    """Ficha plana (columnas + extra) a partir de una fila de la tabla."""
    ficha = {k: fila.get(k) or "" for k in CAMPOS_FICHA}
    ficha.update(fila.get("extra") or {})
    ficha["id"] = fila.get("id")
    return ficha


def guardar_cuadro_bu(sociedad_id: int, cierre: str, cuadro: pd.DataFrame) -> None:
    _cliente().table("balance_sociedades").update({
        "cuadro_bu": {"cierre": cierre, "filas": cuadro.to_dict(orient="records")},
        "actualizado_en": _ahora(),
    }).eq("id", sociedad_id).execute()


def cuadro_bu(fila: dict) -> tuple[str, pd.DataFrame | None]:
    c = fila.get("cuadro_bu") or {}
    if not c.get("filas"):
        return "", None
    return c.get("cierre", ""), pd.DataFrame(c["filas"])


# --------------------------------------------------------------------------- #
# Mapeos
# --------------------------------------------------------------------------- #

def obtener_mapeo(sociedad_id: int) -> pd.DataFrame | None:
    res = (_cliente().table("balance_mapeos").select("filas")
           .eq("sociedad_id", sociedad_id).limit(1).execute())
    filas = res.data or []
    if not filas or not filas[0].get("filas"):
        return None
    return preparar_mapeo(pd.DataFrame(filas[0]["filas"]))[COLUMNAS_MAPEO]


def guardar_mapeo(sociedad_id: int, mapeo: pd.DataFrame, quien: str | None = None) -> None:
    m = preparar_mapeo(mapeo)[COLUMNAS_MAPEO]
    _cliente().table("balance_mapeos").upsert({
        "sociedad_id": sociedad_id,
        "filas": m.to_dict(orient="records"),
        "actualizado_en": _ahora(),
        "actualizado_por": quien,
    }, on_conflict="sociedad_id").execute()
