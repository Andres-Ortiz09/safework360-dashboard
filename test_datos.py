import os
import pandas as pd
from data_utils import cargar_datos, validar_datos, calcular_indicadores, resumen_por_area

RUTA = os.path.join(os.path.dirname(__file__), "SafeWork360_Evaluaciones.xlsx")
df = cargar_datos(RUTA)


def test_excel_valido():
    assert validar_datos(df) == []


def test_indicadores_globales():
    ind = calcular_indicadores(df)
    assert ind["evaluados"] == 50
    assert ind["aprobados"] == 36
    assert ind["desaprobados"] == 14
    assert ind["porcentaje"] == 72
    assert ind["promedio"] == 15.38
    assert ind["certificados"] == 36


def test_filtro_recepcion():
    ind = calcular_indicadores(df[df["Area"] == "Recepción"])
    assert (ind["evaluados"], ind["aprobados"], ind["desaprobados"]) == (10, 7, 3)


def test_resumen_por_area():
    r = resumen_por_area(df).set_index("Area")
    assert r.loc["Carga y descarga", "Desaprobados"] == 4
    assert r.loc["Despacho", "Promedio"] == 16.00
    assert r.loc["Almacenamiento", "Promedio"] == 14.90


def test_sin_filas_no_falla():
    ind = calcular_indicadores(df.iloc[0:0])
    assert ind["evaluados"] == 0 and ind["porcentaje"] == 0