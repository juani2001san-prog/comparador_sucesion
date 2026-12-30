"""Mis tareas — lista personal guardada en Supabase
===================================================

Usa las mismas credenciales que ``clientes_db`` y ``tareas_db`` y una sola tabla
(ver ``sql/mis_tareas_setup.sql``): una fila por documento de la página.

Cada lista se identifica por un código que sale de la clave personal que se
escribe en la página. La clave no se guarda: sin ella no se llega a la lista,
aunque se tenga la contraseña de la app.
"""
from __future__ import annotations

import hashlib
import re
from datetime import datetime, timezone

import streamlit as st

TABLA = "mis_tareas"
MARCA = "meta/lista"  # fila que indica que la lista existe, aunque esté vacía
LARGO_MINIMO = 6
_RUTA = re.compile(r"^(tareas|hechos)/[^/]+$")
_PAGINA = 1000


def estado() -> str:
    """'ok', 'sin_credenciales', 'sin_tabla' o 'sin_conexion'."""
    try:
        cfg = st.secrets["supabase"]
        if not (cfg.get("url") and cfg.get("key")):
            return "sin_credenciales"
    except Exception:
        return "sin_credenciales"
    if st.session_state.get("_mis_tareas_ok"):
        return "ok"
    try:
        _cliente().table(TABLA).select("ruta").limit(1).execute()
    except Exception as exc:  # noqa: BLE001
        texto = str(exc).lower()
        falta = "pgrst205" in texto or "42p01" in texto or "does not exist" in texto
        return "sin_tabla" if falta else "sin_conexion"
    st.session_state["_mis_tareas_ok"] = True
    return "ok"


@st.cache_resource(show_spinner=False)
def _cliente():
    from supabase import create_client

    cfg = st.secrets["supabase"]
    return create_client(cfg["url"], cfg["key"])


def codigo_lista(clave: str) -> str:
    return hashlib.pbkdf2_hmac("sha256", clave.encode(), b"mis-tareas-estudio", 200_000).hex()


def leer(lista: str) -> dict | None:
    """``{ruta: datos}`` de la lista, o None si no existe."""
    filas: list[dict] = []
    while True:
        parte = (
            _cliente().table(TABLA).select("ruta,datos").eq("lista", lista)
            .order("ruta").range(len(filas), len(filas) + _PAGINA - 1).execute()
        ).data or []
        filas += parte
        if len(parte) < _PAGINA:
            break
    if not filas:
        return None
    return {f["ruta"]: f["datos"] for f in filas if f["ruta"] != MARCA}


def mezclar(base: dict, cambios: dict) -> dict:
    """Mezcla en profundidad (las listas se reemplazan enteras)."""
    nuevo = dict(base)
    for k, v in cambios.items():
        if isinstance(v, dict):
            anterior = nuevo.get(k)
            nuevo[k] = mezclar(anterior if isinstance(anterior, dict) else {}, v)
        else:
            nuevo[k] = v
    return nuevo


def aplicar(docs: dict, ops: list[dict]) -> tuple[dict, set, set]:
    """Aplica los cambios en orden. Devuelve (docs, rutas a guardar, rutas a borrar)."""
    docs = dict(docs)
    guardar: set[str] = set()
    borrar: set[str] = set()
    for op in ops:
        ruta, datos = str(op.get("p", "")), op.get("d")
        if not _RUTA.match(ruta):
            continue
        if op.get("op") == "delete":
            docs.pop(ruta, None)
            borrar.add(ruta)
            guardar.discard(ruta)
        elif isinstance(datos, dict):
            docs[ruta] = mezclar(docs.get(ruta, {}), datos) if op.get("op") == "merge" else datos
            guardar.add(ruta)
            borrar.discard(ruta)
    return docs, guardar, borrar


def crear(lista: str) -> None:
    _subir(lista, {MARCA: {}})


def guardar(lista: str, ops: list[dict]) -> dict:
    """Guarda los cambios sobre lo último que haya en la base y devuelve la lista."""
    docs, subir, borrar = aplicar(leer(lista) or {}, ops)
    if subir:
        _subir(lista, {r: docs[r] for r in subir})
    rutas = sorted(borrar)
    for i in range(0, len(rutas), 50):
        _cliente().table(TABLA).delete().eq("lista", lista).in_("ruta", rutas[i:i + 50]).execute()
    return docs


def _subir(lista: str, docs: dict) -> None:
    ahora = datetime.now(timezone.utc).isoformat()
    _cliente().table(TABLA).upsert(
        [{"lista": lista, "ruta": r, "datos": d, "actualizado_en": ahora} for r, d in docs.items()],
        on_conflict="lista,ruta",
    ).execute()
