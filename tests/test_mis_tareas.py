"""Mis tareas: cómo se aplican los cambios que manda la página."""
from src import mis_tareas_db as MTD


def test_mezcla_conserva_lo_de_la_otra_compu():
    docs = {"hechos/2027-01": {"m-iva": {"Ana": "2027-01-05"}}}
    ops = [{"op": "merge", "p": "hechos/2027-01", "d": {"m-iva": {"Beto": "2027-01-06"}}}]
    nuevo, guardar, borrar = MTD.aplicar(docs, ops)
    assert nuevo["hechos/2027-01"] == {"m-iva": {"Ana": "2027-01-05", "Beto": "2027-01-06"}}
    assert guardar == {"hechos/2027-01"} and not borrar
    assert docs == {"hechos/2027-01": {"m-iva": {"Ana": "2027-01-05"}}}


def test_listas_y_nulos_se_reemplazan():
    docs = {"tareas/a": {"quien": ["x", "y"], "hecha": "2027-01-01"}}
    nuevo, _, _ = MTD.aplicar(docs, [{"op": "merge", "p": "tareas/a", "d": {"quien": ["z"], "hecha": None}}])
    assert nuevo["tareas/a"] == {"quien": ["z"], "hecha": None}


def test_borrar_y_rutas_no_validas():
    docs = {"tareas/a": {"titulo": "A"}}
    ops = [{"op": "delete", "p": "tareas/a"}, {"op": "set", "p": "meta/lista", "d": {}},
           {"op": "set", "p": "otra", "d": {}}]
    nuevo, guardar, borrar = MTD.aplicar(docs, ops)
    assert nuevo == {} and not guardar and borrar == {"tareas/a"}


def test_codigo_no_muestra_la_clave():
    codigo = MTD.codigo_lista("mi clave")
    assert codigo == MTD.codigo_lista("mi clave") != MTD.codigo_lista("mi clave2")
    assert "clave" not in codigo and len(codigo) == 64
