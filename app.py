import os
import plotly.express as px
import streamlit as st

from data_utils import (AREAS, ESTADOS, UMBRAL, calcular_indicadores,
                        cargar_datos, resumen_por_area, validar_datos)

RUTA_EXCEL = os.path.join(os.path.dirname(__file__), "SafeWork360_Evaluaciones.xlsx")
COLORES = {"Aprobado": "#2E9E5B", "Desaprobado": "#D64545",
           "Aprobados": "#2E9E5B", "Desaprobados": "#D64545"}

st.set_page_config(page_title="SafeWork 360 - Dashboard", page_icon="🦺", layout="wide")


@st.cache_data
def leer():
    return cargar_datos(RUTA_EXCEL)


st.title("🦺 SafeWork 360 - Dashboard de capacitación")
st.caption("Capacitación: Seguridad y prevención de riesgos en almacenes · "
           f"Aprobación desde {UMBRAL}/20 · Datos ficticios con fines académicos")

# --- Carga y validación ---
try:
    df = leer()
except Exception as e:
    st.error(f"No se pudo leer el Excel: {e}")
    st.stop()

errores = validar_datos(df)
if errores:
    st.error("El Excel tiene problemas:")
    for e in errores:
        st.write(f"- {e}")
    st.stop()

# --- Filtros (actualizan todo el dashboard) ---
st.sidebar.header("Filtros")
areas_sel = st.sidebar.multiselect("Área", AREAS, default=AREAS)
estados_sel = st.sidebar.multiselect("Estado", ESTADOS, default=ESTADOS)

filtrado = df[df["Area"].isin(areas_sel) & df["Estado"].isin(estados_sel)]

if filtrado.empty:
    st.warning("No hay datos para los filtros seleccionados. Cambia el área o el estado.")
    st.stop()

# --- Tarjetas de indicadores ---
ind = calcular_indicadores(filtrado)
c1, c2, c3, c4, c5 = st.columns(5)
c1.metric("Evaluados", ind["evaluados"])
c2.metric("Aprobados / Desaprobados", f"{ind['aprobados']} / {ind['desaprobados']}")
c3.metric("% de aprobación", f"{ind['porcentaje']:g}%")
c4.metric("Nota promedio", f"{ind['promedio']:.2f} / 20")
c5.metric("Certificados por emitir", ind["certificados"],
          help="Elegibilidad (aprobados). No indica que los PDF ya se hayan generado.")

st.divider()

# --- Gráficos ---
g1, g2 = st.columns(2)

with g1:
    st.subheader("Aprobados vs. desaprobados")
    conteo = filtrado["Estado"].value_counts().reset_index()
    conteo.columns = ["Estado", "Cantidad"]
    fig = px.pie(conteo, names="Estado", values="Cantidad", hole=0.45,
                 color="Estado", color_discrete_map=COLORES)
    st.plotly_chart(fig)

with g2:
    st.subheader("Resultados por área")
    resumen = resumen_por_area(filtrado)
    fig = px.bar(resumen, x="Area", y=["Aprobados", "Desaprobados"],
                 barmode="group", color_discrete_map=COLORES,
                 labels={"value": "Trabajadores", "variable": "Estado", "Area": "Área"})
    st.plotly_chart(fig)

st.subheader("Distribución de notas")
fig = px.histogram(filtrado, x="Nota", nbins=21, color="Estado",
                   color_discrete_map=COLORES, range_x=[-0.5, 20.5],
                   labels={"Nota": "Nota (0-20)", "count": "Trabajadores"})
fig.add_vline(x=UMBRAL - 0.5, line_dash="dash", annotation_text=f"Mínimo aprobatorio: {UMBRAL}")
fig.update_layout(bargap=0.1)
st.plotly_chart(fig)

# --- Tablas ---
st.subheader("Resumen por área")
st.dataframe(resumen_por_area(filtrado), hide_index=True)

st.subheader("Detalle de evaluaciones")
st.dataframe(filtrado, hide_index=True)