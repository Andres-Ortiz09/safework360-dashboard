import pandas as pd

HOJA = "Evaluaciones"
COLUMNAS = ["Codigo", "Nombre", "Area", "Nota", "Estado"]
AREAS = ["Recepción", "Almacenamiento", "Carga y descarga", "Despacho", "Administración"]
ESTADOS = ["Aprobado", "Desaprobado"]
UMBRAL = 14


def cargar_datos(ruta):
    """Lee el Excel en modo solo lectura (no escribe nada)."""
    return pd.read_excel(ruta, sheet_name=HOJA)


def validar_datos(df):
    """Devuelve una lista de errores. Lista vacía = Excel válido."""
    faltantes = [c for c in COLUMNAS if c not in df.columns]
    if faltantes:
        return [f"Faltan columnas: {faltantes}"]

    errores = []
    if len(df) != 50:
        errores.append(f"Se esperaban 50 registros y hay {len(df)}")
    if df["Codigo"].duplicated().any():
        errores.append("Hay códigos duplicados")
    if df[COLUMNAS].isnull().any().any():
        errores.append("Hay celdas vacías")
    if not pd.api.types.is_integer_dtype(df["Nota"]):
        errores.append("La columna Nota debe contener enteros")
    elif not df["Nota"].between(0, 20).all():
        errores.append("Hay notas fuera del rango 0-20")
    if not df["Estado"].isin(ESTADOS).all():
        errores.append("Hay estados distintos de Aprobado/Desaprobado")
    if not df["Area"].isin(AREAS).all():
        errores.append("Hay áreas no definidas")
    if not errores:
        esperado = df["Nota"].apply(lambda n: "Aprobado" if n >= UMBRAL else "Desaprobado")
        if (esperado != df["Estado"]).any():
            errores.append(f"Hay estados que no coinciden con el umbral de {UMBRAL}")
    return errores


def calcular_indicadores(df):
    """Indicadores principales. Si no hay filas, devuelve ceros (evita división por cero)."""
    total = len(df)
    if total == 0:
        return {"evaluados": 0, "aprobados": 0, "desaprobados": 0,
                "porcentaje": 0.0, "promedio": 0.0, "certificados": 0}
    aprobados = int((df["Estado"] == "Aprobado").sum())
    return {
        "evaluados": total,
        "aprobados": aprobados,
        "desaprobados": total - aprobados,
        "porcentaje": round(aprobados / total * 100, 1),
        "promedio": round(float(df["Nota"].mean()), 2),
        "certificados": aprobados,
    }


def resumen_por_area(df):
    """Tabla por área: evaluados, aprobados, desaprobados y promedio."""
    resumen = df.groupby("Area").agg(
        Evaluados=("Codigo", "count"),
        Aprobados=("Estado", lambda s: (s == "Aprobado").sum()),
        Desaprobados=("Estado", lambda s: (s == "Desaprobado").sum()),
        Promedio=("Nota", "mean"),
    )
    resumen["Promedio"] = resumen["Promedio"].round(2)
    orden = [a for a in AREAS if a in resumen.index]
    return resumen.reindex(orden).reset_index()