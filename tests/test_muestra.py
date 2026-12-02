"""Muestra para pedir copias de factura: una cuenta por clase y cada una en un ciclo distinto."""
import pandas as pd

from modulos import muestra as M


def _plano():
    filas = []
    for i, (clase, ciclo) in enumerate([("011", "E-01"), ("011", "E-02"), ("012", "E-01"), ("012", "E-03"),
                                        ("013", "E-90"), ("013", "E-04")]):
        filas.append({"TIPO_FACTURACION": "1", "CLASE_FACTURACION": "3", "SUBS_ESTADO": "S", "SUBS_BASICOS": "S",
                      "CLAU_CLASEUSO": clase, "CICL_NOMBRE": ciclo, "SRVS_SUSCRIPCION": f"7000000{i}",
                      "FACG_VALRTOTAL": "10000"})
    filas.append({**filas[0], "SUBS_ESTADO": "N", "SRVS_SUSCRIPCION": "79999999"})   # suspendida: no entra
    return pd.DataFrame(filas)


def test_un_ciclo_distinto_por_clase_y_sin_e90():
    clases = [("Estrato 1", "011"), ("Estrato 2", "012"), ("Estrato 3", "013")]
    filas, faltan = M.sortear_comercializadora(_plano(), clases, semilla=7)
    ciclos = [f["Ciclo"] for f in filas]
    assert not faltan and len(set(ciclos)) == 3 and "E-90" not in ciclos
    assert "79999999" not in [f["Cuenta servicio"] for f in filas]


def test_semilla_repite_la_muestra():
    clases = [("Estrato 1", "011"), ("Estrato 2", "012")]
    assert M.sortear_comercializadora(_plano(), clases, 3) == M.sortear_comercializadora(_plano(), clases, 3)
