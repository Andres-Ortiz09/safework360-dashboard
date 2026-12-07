import os
import plotly.express as px
import streamlit as st

from data_utils import (AREAS, ESTADOS, UMBRAL, calcular_indicadores,
                        cargar_datos, resumen_por_area, validar_datos)

RUTA_EXCEL = os.path.join(os.path.dirname(__file__), "SafeWork360_Evaluaciones.xlsx")

# ---------- Paleta ----------
AZUL_OSCURO = "#0F2A4A"
AZUL = "#2563EB"
VERDE = "#16A34A"
ROJO = "#DC2626"
AMBAR = "#F59E0B"
TEXTO = "#0F172A"
GRIS = "#64748B"
COLORES = {"Aprobado": VERDE, "Desaprobado": ROJO,
           "Aprobados": VERDE, "Desaprobados": ROJO}

st.set_page_config(page_title="SafeWork 360 - Dashboard", page_icon="🦺", layout="wide")

# ---------- Estilos (CSS) ----------
st.markdown(f"""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&display=swap');
    html, body, [class*="css"] {{ font-family: 'Inter', sans-serif; }}

    .block-container {{ padding-top: 3.5rem; padding-bottom: 2rem; max-width: 1400px; }}
    header[data-testid="stHeader"] {{ background: transparent; }}
    #MainMenu, footer {{ visibility: hidden; }}

    /* Cabecera */
    .hero {{
        background: linear-gradient(120deg, {AZUL_OSCURO} 0%, #1E40AF 60%, {AZUL} 100%);
        border-radius: 18px; padding: 26px 32px; margin-bottom: 22px;
        box-shadow: 0 10px 28px rgba(15, 42, 74, .25);
    }}
    .hero h1 {{ color: #fff; font-size: 1.9rem; font-weight: 800; margin: 0; letter-spacing: -.5px; }}
    .hero p {{ color: #CBD5E1; margin: 6px 0 14px 0; font-size: .95rem; }}
    .chip {{
        display: inline-block; background: rgba(255,255,255,.14); color: #fff;
        border: 1px solid rgba(255,255,255,.25); border-radius: 999px;
        padding: 4px 14px; font-size: .78rem; font-weight: 600; margin-right: 8px;
    }}

    /* Tarjetas KPI */
    .kpi {{
        background: #fff; border-radius: 14px; padding: 18px 20px 16px 20px;
        box-shadow: 0 1px 3px rgba(15,23,42,.08), 0 6px 16px rgba(15,23,42,.05);
        border-top: 4px solid var(--c); height: 100%;
    }}
    .kpi .t {{ color: {GRIS}; font-size: .74rem; font-weight: 700;
               text-transform: uppercase; letter-spacing: .06em; }}
    .kpi .v {{ color: {TEXTO}; font-size: 2.2rem; font-weight: 800; line-height: 1.15; margin-top: 4px; }}
    .kpi .v small {{ font-size: 1rem; color: {GRIS}; font-weight: 600; }}
    .kpi .s {{ color: {GRIS}; font-size: .78rem; margin-top: 2px; }}

    /* Contenedores de gráficos y tablas */
    div[data-testid="stVerticalBlockBorderWrapper"] {{
        background: #fff; border: 1px solid #E2E8F0 !important; border-radius: 14px;
        box-shadow: 0 1px 3px rgba(15,23,42,.06);
    }}
    h3 {{ font-size: 1.05rem !important; font-weight: 700 !important; color: {TEXTO};
          padding-top: 0 !important; }}

        /* Barra lateral */
    section[data-testid="stSidebar"] {{
        background: linear-gradient(180deg, {AZUL_OSCURO} 0%, #0B1F38 100%);
        border-right: 1px solid rgba(255,255,255,.08);
    }}
    section[data-testid="stSidebar"] * {{ color: #E2E8F0; }}
    section[data-testid="stSidebar"] hr {{ border-color: rgba(255,255,255,.12); }}

    .side-title {{ color: #fff !important; font-size: 1.25rem; font-weight: 800; letter-spacing: -.3px; }}
    .side-sub {{ color: #94A3B8 !important; font-size: .78rem; margin: 2px 0 18px 0; }}

    /* Etiquetas de cada filtro */
    section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] p {{
        color: #94A3B8 !important; font-size: .72rem; font-weight: 700;
        text-transform: uppercase; letter-spacing: .08em;
    }}

    /* Pills: inactivas y activas */
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-pills"] {{
        background: rgba(255,255,255,.04) !important;
        border: 1px solid rgba(255,255,255,.22) !important;
        border-radius: 999px !important; padding: 4px 14px !important;
        transition: all .15s ease;
    }}
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-pills"] p {{
        color: #CBD5E1 !important; font-size: .82rem; font-weight: 500;
    }}
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-pills"]:hover {{
        border-color: #60A5FA !important; background: rgba(96,165,250,.12) !important;
    }}
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-pillsActive"] {{
        background: {AZUL} !important; border: 1px solid #60A5FA !important;
        border-radius: 999px !important; padding: 4px 14px !important;
        box-shadow: 0 2px 8px rgba(37,99,235,.45);
    }}
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-pillsActive"] p {{
        color: #fff !important; font-size: .82rem; font-weight: 600;
    }}

    /* Botón limpiar */
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-secondary"] {{
        background: transparent; border: 1px solid rgba(255,255,255,.3);
        border-radius: 10px; width: 100%;
    }}
    section[data-testid="stSidebar"] button[data-testid="stBaseButton-secondary"]:hover {{
        border-color: #60A5FA; background: rgba(96,165,250,.12);
    }}

    /* Contador de registros */
    .conteo {{
        background: rgba(255,255,255,.06); border: 1px solid rgba(255,255,255,.12);
        border-radius: 12px; padding: 14px 16px; margin-top: 10px;
    }}
    .conteo-n {{ color: #fff !important; font-size: 1.7rem; font-weight: 800; line-height: 1.1; }}
    .conteo-n span {{ color: #94A3B8 !important; font-size: .95rem; font-weight: 600; }}
    .conteo-t {{ color: #94A3B8 !important; font-size: .75rem; margin-bottom: 10px; }}
    .barra {{ background: rgba(255,255,255,.15); border-radius: 99px; height: 6px; overflow: hidden; }}
    .barra div {{ background: linear-gradient(90deg, #38BDF8, #2563EB); height: 100%; border-radius: 99px; }}
</style>
""", unsafe_allow_html=True)


# ---------- Funciones de apoyo (solo visuales) ----------
def kpi(columna, titulo, valor, detalle, color, sufijo=""):
    columna.markdown(
        f"""<div class="kpi" style="--c:{color}">
              <div class="t">{titulo}</div>
              <div class="v">{valor}<small>{sufijo}</small></div>
              <div class="s">{detalle}</div>
            </div>""",
        unsafe_allow_html=True)


def estilo(fig, altura=340):
    fig.update_layout(
        height=altura, margin=dict(l=10, r=10, t=10, b=10),
        paper_bgcolor="rgba(0,0,0,0)", plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Inter, sans-serif", color=TEXTO),
        legend=dict(orientation="h", y=-0.18, x=0.5, xanchor="center", title_text=""),
    )
    fig.update_xaxes(showgrid=False, linecolor="#CBD5E1")
    fig.update_yaxes(gridcolor="#E2E8F0", zeroline=False)
    return fig


def tabla(datos, **kwargs):
    """Muestra una tabla a todo el ancho (compatible con varias versiones de Streamlit)."""
    try:
        st.dataframe(datos, hide_index=True, width="stretch", **kwargs)
    except Exception:
        st.dataframe(datos, hide_index=True, use_container_width=True, **kwargs)


@st.cache_data
def leer():
    return cargar_datos(RUTA_EXCEL)


# ---------- Cabecera ----------
st.markdown(f"""
<div class="hero">
  <h1>🦺 SafeWork 360 · Dashboard de capacitación</h1>
  <p>Seguridad y prevención de riesgos en almacenes</p>
  <span class="chip">Aprobación desde {UMBRAL}/20</span>
  <span class="chip">Datos ficticios · Fines académicos</span>
</div>
""", unsafe_allow_html=True)

# ---------- Carga y validación ----------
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

# ---------- Filtros ----------
def filtro_multiple(etiqueta, opciones, clave):
    """Pills si tu Streamlit las soporta; si no, usa el multiselect de siempre."""
    if clave not in st.session_state:
        st.session_state[clave] = list(opciones)   # por defecto: todo seleccionado
    if hasattr(st, "pills"):
        return st.pills(etiqueta, opciones, selection_mode="multi", key=clave) or []
    return st.multiselect(etiqueta, opciones, key=clave)


def limpiar_filtros():
    st.session_state["f_area"] = list(AREAS)
    st.session_state["f_estado"] = list(ESTADOS)


with st.sidebar:
    st.markdown('<div class="side-title">Filtros</div>'
                '<div class="side-sub">Los cambios actualizan todo el dashboard</div>',
                unsafe_allow_html=True)
    areas_sel = filtro_multiple("Área", AREAS, "f_area")
    estados_sel = filtro_multiple("Estado", ESTADOS, "f_estado")
    st.button("↺  Limpiar filtros", on_click=limpiar_filtros)

filtrado = df[df["Area"].isin(areas_sel) & df["Estado"].isin(estados_sel)]

pct_registros = len(filtrado) / len(df) * 100
st.sidebar.markdown(
    f"""<div class="conteo">
          <div class="conteo-n">{len(filtrado)}<span> de {len(df)}</span></div>
          <div class="conteo-t">registros mostrados</div>
          <div class="barra"><div style="width:{pct_registros:.0f}%"></div></div>
        </div>""",
    unsafe_allow_html=True)

# ---------- Tarjetas de indicadores ----------
ind = calcular_indicadores(filtrado)
c1, c2, c3, c4, c5 = st.columns(5)
kpi(c1, "Evaluados", ind["evaluados"], "Trabajadores en el filtro", AZUL)
kpi(c2, "Aprobados / Desaprobados", f"{ind['aprobados']} / {ind['desaprobados']}",
    "Según el estado registrado", VERDE)
kpi(c3, "% de aprobación", f"{ind['porcentaje']:g}", "Aprobados ÷ evaluados", "#0EA5E9", sufijo="%")
kpi(c4, "Nota promedio", f"{ind['promedio']:.2f}", "Escala de 0 a 20", AMBAR, sufijo=" / 20")
kpi(c5, "Certificados por emitir", ind["certificados"],
    "Elegibilidad, no PDF generados", "#7C3AED")

st.write("")

# ---------- Gráficos: fila 1 ----------
g1, g2 = st.columns(2)

with g1:
    with st.container(border=True):
        st.subheader("Aprobados vs. desaprobados")
        conteo = filtrado["Estado"].value_counts().reset_index()
        conteo.columns = ["Estado", "Cantidad"]
        fig = px.pie(conteo, names="Estado", values="Cantidad", hole=0.62,
                     color="Estado", color_discrete_map=COLORES)
        fig.update_traces(textinfo="value", textfont_size=15,
                          marker=dict(line=dict(color="#fff", width=3)))
        fig.add_annotation(text=f"<b>{ind['porcentaje']:g}%</b><br>aprobación",
                           showarrow=False, font=dict(size=20, color=TEXTO))
        st.plotly_chart(estilo(fig))

with g2:
    with st.container(border=True):
        st.subheader("Resultados por área")
        resumen = resumen_por_area(filtrado)
        fig = px.bar(resumen, x="Area", y=["Aprobados", "Desaprobados"],
                     barmode="group", color_discrete_map=COLORES, text_auto=True,
                     labels={"value": "Trabajadores", "variable": "Estado", "Area": ""})
        fig.update_traces(marker_cornerradius=6, textposition="outside")
        st.plotly_chart(estilo(fig))

# ---------- Gráficos: fila 2 ----------
with st.container(border=True):
    st.subheader("Distribución de notas")
    fig = px.histogram(filtrado, x="Nota", nbins=21, color="Estado",
                       color_discrete_map=COLORES, range_x=[-0.5, 20.5],
                       labels={"Nota": "Nota (0-20)", "count": "Trabajadores"})
    fig.add_vline(x=UMBRAL - 0.5, line_dash="dash", line_color=AZUL_OSCURO, line_width=2,
                  annotation_text=f"Mínimo aprobatorio: {UMBRAL}",
                  annotation_position="top left", annotation_font_color=AZUL_OSCURO)
    fig.update_layout(bargap=0.12)
    fig.update_xaxes(dtick=1)
    st.plotly_chart(estilo(fig, altura=320))

# ---------- Tablas ----------
t1, t2 = st.columns([1, 1.2])

with t1:
    with st.container(border=True):
        st.subheader("Resumen por área")
        tabla(resumen_por_area(filtrado), column_config={
            "Area": st.column_config.TextColumn("Área"),
            "Promedio": st.column_config.ProgressColumn(
                "Promedio", min_value=0, max_value=20, format="%.2f"),
        })

with t2:
    with st.container(border=True):
        st.subheader("Detalle de evaluaciones")
        detalle = filtrado.copy()
        detalle["Estado"] = detalle["Estado"].map(
            {"Aprobado": "✅ Aprobado", "Desaprobado": "❌ Desaprobado"})
        tabla(detalle, column_config={
            "Area": st.column_config.TextColumn("Área"),
            "Nota": st.column_config.ProgressColumn(
                "Nota", min_value=0, max_value=20, format="%d"),
        })