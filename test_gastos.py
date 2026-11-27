import csv

import pytest

import gastos


@pytest.fixture
def con(tmp_path):
    c = gastos.conectar(tmp_path / "test.db")
    yield c
    c.close()


def test_agregar_y_listar(con):
    gid = gastos.agregar_gasto(con, 25000, "Comida", "Almuerzo", "2026-11-05")
    filas = gastos.obtener_gastos(con)
    assert len(filas) == 1
    assert filas[0]["id"] == gid
    assert filas[0]["categoria"] == "comida"  # se normaliza a minúsculas


def test_filtro_por_mes_y_categoria(con):
    gastos.agregar_gasto(con, 100, "comida", "", "2026-10-30")
    gastos.agregar_gasto(con, 200, "comida", "", "2026-11-02")
    gastos.agregar_gasto(con, 300, "transporte", "", "2026-11-03")
    assert len(gastos.obtener_gastos(con, mes="2026-11")) == 2
    assert len(gastos.obtener_gastos(con, mes="2026-11", categoria="comida")) == 1


def test_resumen_ordenado_por_total(con):
    gastos.agregar_gasto(con, 100, "a", "", "2026-11-01")
    gastos.agregar_gasto(con, 500, "b", "", "2026-11-01")
    gastos.agregar_gasto(con, 250, "a", "", "2026-11-02")
    resumen = gastos.resumen_por_categoria(con, mes="2026-11")
    assert [r["categoria"] for r in resumen] == ["b", "a"]
    assert resumen[1]["total"] == 350


def test_eliminar(con):
    gid = gastos.agregar_gasto(con, 100, "x")
    assert gastos.eliminar_gasto(con, gid) is True
    assert gastos.eliminar_gasto(con, gid) is False


def test_monto_invalido():
    with pytest.raises(Exception):
        gastos.validar_monto("-5")
    with pytest.raises(Exception):
        gastos.validar_monto("abc")
    assert gastos.validar_monto("12,5") == 12.5


def test_exportar_csv(con, tmp_path):
    gastos.agregar_gasto(con, 100, "comida", "pan", "2026-11-01")
    salida = gastos.exportar(con, tmp_path / "out.csv")
    with open(salida, encoding="utf-8") as f:
        filas = list(csv.reader(f))
    assert filas[0] == ["id", "fecha", "categoria", "monto", "descripcion"]
    assert filas[1][2] == "comida"


def test_exportar_xlsx(con, tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    gastos.agregar_gasto(con, 100, "comida", "pan", "2026-11-01")
    salida = gastos.exportar(con, tmp_path / "out.xlsx")
    wb = openpyxl.load_workbook(salida)
    assert wb.sheetnames == ["Gastos", "Resumen"]
