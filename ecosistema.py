# region IMPORTACIONES_Y_CONFIGURACION
import streamlit as st
import math
import sqlite3
import io
import ast
from datetime import date, timedelta
import html
import re
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.tri as mtri
import plotly.graph_objects as go
from scipy.spatial import ConvexHull, Delaunay
import sympy as sp
import openpyxl
from fpdf import FPDF
import ezdxf
from ezdxf.enums import TextEntityAlignment
from shapely.geometry import Polygon
from anastruct import SystemElements
from sklearn.linear_model import LinearRegression

st._config.set_option("theme.primaryColor", "#2563EB")  # controles en azul
st.set_page_config(
    page_title="Suite Académica Python · 7 Materias y 15 Librerías",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Color e ícono de cada materia: (clave CSS, color oscuro, color claro, ícono)
TEMAS = {
    "Cálculo Diferencial": ("calculo", "#4C1D95", "#8B5CF6", "📈"),
    "Estadística": ("estadistica", "#064E3B", "#10B981", "📊"),
    "Dibujo Técnico": ("dibujo", "#7C2D12", "#F97316", "✏️"),
    "Topografía": ("topografia", "#134E4A", "#14B8A6", "🗺️"),
    "Programación": ("programacion", "#1E3A8A", "#3B82F6", "💻"),
    "Liderazgo": ("liderazgo", "#831843", "#EC4899", "🤝"),
    "Análisis Estructural": ("estructuras", "#713F12", "#EAB308", "🏗️"),
}

CSS = """
    .block-container { padding-top: 3.4rem; padding-bottom: 3rem; max-width: 1220px; }

    /* Barra lateral */
    [data-testid="stSidebar"] { background: linear-gradient(175deg, #0B1220 0%, #12294A 55%, #1D4E7A 100%); }
    [data-testid="stSidebar"] h1, [data-testid="stSidebar"] p,
    [data-testid="stSidebar"] label, [data-testid="stSidebar"] small { color: #F4F8FB !important; }
    [data-testid="stSidebar"] .stButton button { background: rgba(255,255,255,.12); border: 1px solid rgba(255,255,255,.25); }

    /* Botones */
    .stButton button, .stDownloadButton button { border-radius: 12px; font-weight: 600; transition: all .18s ease; }
    .stButton button:hover, .stDownloadButton button:hover { transform: translateY(-2px); box-shadow: 0 8px 18px rgba(0,0,0,.22); }
    .stDownloadButton button, [data-testid="stBaseButton-primary"], [data-testid="stBaseButton-primaryFormSubmit"] {
        background: linear-gradient(100deg, #2563EB, #06B6D4); border: none; color: #FFFFFF; }
    .stDownloadButton button p, [data-testid="stBaseButton-primaryFormSubmit"] p { color: #FFFFFF; }

    /* Indicadores, avisos, tablas y gráficos */
    [data-testid="stMetric"] {
        background: linear-gradient(135deg, rgba(59,130,246,.14), rgba(6,182,212,.05));
        border: 1px solid rgba(59,130,246,.28); border-radius: 14px; padding: 14px 16px; }
    [data-testid="stMetricValue"] { font-size: 1.55rem; font-weight: 700; }
    [data-testid="stAlertContainer"] { border-radius: 14px; }
    [data-testid="stImage"] img, [data-testid="stImageContainer"] img { border-radius: 16px; box-shadow: 0 8px 24px rgba(0,0,0,.18); }
    [data-testid="stExpander"] details { border-radius: 14px; }
    [data-testid="stFileUploaderDropzone"] { border: 2px dashed rgba(59,130,246,.55); border-radius: 14px; }
    h4 { border-left: 4px solid #3B82F6; padding: 2px 0 2px 10px !important; margin: 14px 0 10px 0; }

    /* Portada y encabezado de módulo */
    .portada { background: radial-gradient(circle at 85% 20%, #06B6D4 0%, transparent 45%),
               linear-gradient(115deg, #0B1220, #1D4ED8); border-radius: 22px; padding: 38px 40px; margin-bottom: 20px;
               box-shadow: 0 14px 34px rgba(29,78,216,.28); }
    .portada h1 { color: #FFFFFF; margin: 0; padding: 0; font-size: 2.35rem; }
    .portada p { color: #DBEAFE; margin: 10px 0 16px 0; font-size: 1.05rem; }
    .chip { display: inline-block; background: rgba(255,255,255,.16); color: #FFFFFF; border-radius: 999px;
            padding: 5px 14px; margin: 0 8px 6px 0; font-size: .86rem; font-weight: 600; }
    .encabezado { border-radius: 20px; padding: 24px 28px; margin-bottom: 16px; color: #FFFFFF;
                  display: flex; gap: 20px; align-items: center; box-shadow: 0 10px 26px rgba(0,0,0,.2); }
    .encabezado .emoji { font-size: 3rem; background: rgba(255,255,255,.16); border-radius: 18px; padding: 8px 16px; }
    .encabezado h2 { color: #FFFFFF; margin: 4px 0 0 0; padding: 0; font-size: 1.75rem; }

    /* Vista previa del acta */
    .acta { background: #FFFFFF; color: #1F2937; border-radius: 14px; overflow: hidden; margin-bottom: 14px;
            box-shadow: 0 10px 28px rgba(0,0,0,.25); }
    .acta-top { background: #1E3A8A; color: #FFFFFF; text-align: center; padding: 16px; }
    .acta-cuerpo { padding: 8px 22px 16px 22px; font-size: .9rem; }
    .acta h5 { background: #DBEAFE; color: #1E3A8A; border-radius: 6px; padding: 5px 10px; margin: 12px 0 8px 0; }
    .acta p, .acta li, .acta td, .acta th { color: #1F2937; font-size: .88rem; }
    .acta table { width: 100%; border-collapse: collapse; }
    .acta td, .acta th { border: 1px solid #CBD5E1; padding: 5px 8px; text-align: left; }
    .acta th { background: #F1F5F9; }

    /* Inicio animado */
    @keyframes subir { from { opacity: 0; transform: translateY(16px); } to { opacity: 1; transform: none; } }
    .hero { display: flex; align-items: center; justify-content: space-between; gap: 24px; overflow: hidden;
            border-radius: 26px; padding: 34px 40px 0 40px; color: #FFFFFF; animation: subir .6s ease both;
            background-color: #0B1B3A;
            background-image: linear-gradient(rgba(255,255,255,.06) 1px, transparent 1px),
                              linear-gradient(90deg, rgba(255,255,255,.06) 1px, transparent 1px),
                              linear-gradient(120deg, #0B1B3A 0%, #1E3A8A 60%, #0E7490 100%);
            background-size: 28px 28px, 28px 28px, 100% 100%; box-shadow: 0 18px 40px rgba(14,116,144,.3); }
    .hero h1 { color: #FFFFFF; font-size: 2.6rem; line-height: 1.1; margin: 0 0 12px 0; padding: 0; }
    .hero h1 span { background: linear-gradient(90deg, #67E8F9, #FDE68A); -webkit-background-clip: text; color: transparent; }
    .hero p { color: #DBEAFE; font-size: 1.05rem; margin: 0 0 20px 0; }
    .hero-texto { padding-bottom: 30px; }
    .hero svg { width: 40%; min-width: 260px; align-self: flex-end; }
    @media (max-width: 800px) { .hero svg { display: none; } }
    .datos { display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 14px; margin: 16px 0 8px 0; }
    .dato { border: 1px solid rgba(128,128,128,.25); border-radius: 16px; padding: 14px 18px; animation: subir .8s ease both;
            background: linear-gradient(135deg, rgba(37,99,235,.12), rgba(6,182,212,.04)); }
    .dato b { display: block; font-size: 1.5rem; }
    .dato small { opacity: .75; }
    /* Tarjetas del inicio */
    .icono { font-size: 2.3rem; }
    .materia { display: inline-block; font-size: .74rem; font-weight: 700; letter-spacing: .04em;
               text-transform: uppercase; margin-top: 8px; }
    .tarjeta-titulo { font-weight: 700; font-size: 1.1rem; margin-top: 2px; }
    .tarjeta-texto { opacity: .72; font-size: .89rem; min-height: 2.8rem; }
    [class*="st-key-card-"] { border-radius: 18px; transition: all .2s ease; }
    [class*="st-key-card-"]:hover { transform: translateY(-5px); box-shadow: 0 14px 30px rgba(0,0,0,.22); }
    /* Acabado visual */
    @import url('https://fonts.googleapis.com/css2?family=Poppins:wght@500;600;700&display=swap');
    h1, h2, h3, h4, .tarjeta-titulo { font-family: 'Poppins', sans-serif !important; }
    [data-testid="stApp"] { background-image: radial-gradient(circle at 100% 0%, rgba(59,130,246,.13), transparent 38%),
                            radial-gradient(circle at 20% 100%, rgba(16,185,129,.09), transparent 40%); }
    [data-testid="stHeader"] { background: transparent; }
    [data-baseweb="tab-list"] { gap: 6px; flex-wrap: wrap; }
    [data-testid="stTab"] { border: 1px solid rgba(128,128,128,.25); border-radius: 999px; padding: 4px 16px; height: auto; }
    [data-testid="stTab"][aria-selected="true"] { background: linear-gradient(100deg, #2563EB, #06B6D4); border-color: transparent; }
    [data-testid="stTab"][aria-selected="true"] p { color: #FFFFFF !important; }
    [data-baseweb="tab-highlight"], [data-baseweb="tab-border"] { display: none; }
    [data-testid="stRadio"] [role="radiogroup"] { gap: 10px; flex-wrap: wrap; }
    [data-testid="stRadioOption"] { background: #FFFFFF; border: 1px solid rgba(100,116,139,.28); border-radius: 14px;
        padding: 9px 18px; margin: 0; transition: all .15s; box-shadow: 0 3px 10px rgba(30,58,138,.06); }
    [data-testid="stRadioOption"]:hover { border-color: #2563EB; transform: translateY(-2px); }
    [data-testid="stRadioOption"][data-selected="true"] { border-color: #2563EB; background: #E8F0FF;
        box-shadow: 0 6px 16px rgba(37,99,235,.22); }
    [data-testid="stMetric"] { box-shadow: 0 6px 18px rgba(37,99,235,.10); }
    .encabezado { position: relative; overflow: hidden; }
    .encabezado::after { content: ""; position: absolute; right: -50px; top: -70px; width: 260px; height: 260px;
        border-radius: 50%; border: 38px solid rgba(255,255,255,.10); }
    .icono { width: 62px; height: 62px; display: flex; align-items: center; justify-content: center; border-radius: 18px;
             background: rgba(128,128,128,.14); }
    .resultado { text-align: center; border-radius: 22px; padding: 26px; margin: 14px 0 20px 0; color: #FFFFFF;
                 background: linear-gradient(120deg, #064E3B, #10B981); box-shadow: 0 14px 30px rgba(16,185,129,.3); }
    .resultado small, .resultado span { display: block; font-size: 1.05rem; opacity: .9; }
    .resultado b { display: block; font-size: 3.2rem; line-height: 1.25; font-family: 'Poppins', sans-serif; }
    /* Estilo renovado */
    [data-testid="stAppDeployButton"] { display: none; }
    /* Botón para volver a abrir la barra lateral */
    [data-testid="stExpandSidebarButton"] { visibility: visible !important; width: auto !important; height: auto !important;
        background: linear-gradient(100deg, #2563EB, #06B6D4) !important; border-radius: 12px !important;
        padding: 8px 14px !important; box-shadow: 0 6px 16px rgba(37,99,235,.35); }
    [data-testid="stExpandSidebarButton"] * { color: #FFFFFF !important; }
    [data-testid="stExpandSidebarButton"]::after { content: "Menú"; color: #FFFFFF; font-weight: 700; margin-left: 6px; }
    .guia { display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 14px; margin-bottom: 20px; }
    .guia > div { display: flex; gap: 14px; align-items: flex-start; background: #FFFFFF; border-radius: 18px;
        padding: 16px 20px; box-shadow: 0 6px 20px rgba(30,58,138,.08); }
    .guia i { font-style: normal; font-size: 1.5rem; background: #EEF4FF; border-radius: 12px; padding: 4px 10px; }
    .guia p { margin: 0; color: #475569; font-size: .94rem; }
    .guia b { display: block; color: #0F172A; margin-bottom: 2px; }
    [data-testid="stVerticalBlockBorderWrapper"], [data-testid="stExpander"] details,
    [data-testid="stVerticalBlock"][class*="st-key-"] { background-color: #FFFFFF; }
    [data-testid="stMetric"] { background: #FFFFFF; border: none; border-top: 4px solid #2563EB;
        border-radius: 16px; box-shadow: 0 8px 22px rgba(30,58,138,.10); }
    [data-testid="stProgress"] div[role="progressbar"] div div { background: linear-gradient(90deg, #2563EB, #06B6D4); }
    .ficha { background: #FFFFFF; color: #0F172A; border-radius: 20px; padding: 18px 22px; margin-bottom: 14px;
        border-left: 8px solid #10B981; box-shadow: 0 10px 26px rgba(30,58,138,.12); }
    .ficha small { display: block; text-transform: uppercase; letter-spacing: .05em; font-weight: 700; color: #64748B; }
    .ficha b { display: block; font-size: 2.3rem; font-family: 'Poppins', sans-serif; color: #047857; }
    .ficha span { display: block; font-size: .92rem; }
    .ficha em { display: block; font-size: .82rem; color: #64748B; margin-top: 6px; }
    .ficha.medio { border-left-color: #F59E0B; } .ficha.medio b { color: #B45309; }
    .ficha.mal { border-left-color: #EF4444; } .ficha.mal b { color: #B91C1C; }
"""
for clave, oscuro, claro, _ in TEMAS.values():
    CSS += (f'[class*="st-key-card-{clave}"] {{ border-top: 5px solid {claro} !important; '
            f'background: linear-gradient(180deg, {claro}1F, transparent 60%); }}\n'
            f'[class*="st-key-card-{clave}"] .materia {{ color: {claro}; }}\n')
st.markdown(f"<style>{CSS}</style>", unsafe_allow_html=True)

# Estilo común de los gráficos
plt.rcParams.update({
    "axes.spines.top": False, "axes.spines.right": False, "axes.edgecolor": "#94A3B8",
    "axes.titleweight": "bold", "grid.color": "#CBD5E1", "font.size": 9.5, "figure.dpi": 130,
})
# endregion


# region COMPONENTES_DE_INTERFAZ
def cabecera_modulo(materia: str, libreria: str, titulo: str, objetivo: str, instruccion: str):
    """Encabezado de color según la materia, con propósito y guía de uso."""
    _, oscuro, claro, icono = TEMAS[materia]
    st.markdown(
        f'<div class="encabezado" style="background: linear-gradient(115deg, {oscuro}, {claro});">'
        f'<div class="emoji">{icono}</div><div>'
        f'<span class="chip">{materia}</span><span class="chip">🐍 {libreria}</span>'
        f'<h2>{titulo}</h2></div></div>',
        unsafe_allow_html=True
    )
    st.markdown(
        f'<div class="guia"><div><i>🎯</i><p><b>¿Para qué sirve?</b>{objetivo}</p></div>'
        f'<div><i>👆</i><p><b>¿Cómo se usa?</b>{instruccion}</p></div></div>',
        unsafe_allow_html=True
    )


def panel_codigo(herramienta: str, logica: str, snippet: str, ecuacion: str = None):
    """Desplegable para inspeccionar fórmula y código ejecutado."""
    st.markdown("")
    with st.expander("📘 Ver fórmula y código Python", expanded=False):
        st.markdown(f"**Rol de la librería:** {herramienta}")
        if ecuacion:
            st.latex(ecuacion)
        st.write(logica)
        st.code(snippet, language="python")
# endregion


# region LECTURA_DE_PUNTOS
def leer_puntos(nombre_archivo: str, contenido: bytes):
    """Lee TXT, CSV o XLSX. Admite filas Punto,X,Y,Z o X,Y,Z."""
    ext = nombre_archivo.lower()
    filas = []
    if ext.endswith(".xlsx"):
        hoja = pd.read_excel(io.BytesIO(contenido), header=None, dtype=object)
        filas = hoja.where(pd.notna(hoja), "").values.tolist()
    else:
        texto = contenido.decode("utf-8-sig", errors="replace")
        for linea in texto.splitlines():
            linea = linea.strip()
            if not linea or linea.startswith("#"):
                continue
            if ";" in linea:
                partes = [v.strip().replace(",", ".") for v in linea.split(";")]
            elif "\t" in linea:
                partes = [v.strip() for v in linea.split("\t")]
            elif "," in linea:
                partes = [v.strip() for v in linea.split(",")]
            else:
                partes = [v.strip() for v in re.split(r"\s+", linea)]
            filas.append(partes)

    puntos, omitidas = [], 0
    for fila in filas:
        valores = [str(v).strip() for v in fila]
        valores = [v for v in valores if v != "" and v.lower() != "nan"]
        if not valores:
            continue
        try:
            if len(valores) >= 4:
                nombre, coord = valores[0], valores[1:4]
            elif len(valores) == 3:
                nombre, coord = "", valores[:3]
            else:
                omitidas += 1
                continue
            x, y, z = [float(str(v).replace(",", ".")) for v in coord]
            if not all(math.isfinite(v) for v in (x, y, z)):
                raise ValueError("Coordenada no finita")
            if not nombre or nombre.lower() in ("none", "nan"):
                nombre = f"P{len(puntos) + 1}"
            elif re.fullmatch(r"\d+(\.0)?", nombre):
                nombre = f"P{int(float(nombre))}"
            puntos.append({"Punto": nombre, "X (m)": x, "Y (m)": y, "Z (m)": z})
        except (ValueError, TypeError):
            omitidas += 1
    return pd.DataFrame(puntos, columns=["Punto", "X (m)", "Y (m)", "Z (m)"]), omitidas
# endregion


# region GENERADOR_DE_CODIGO
# Cada cálculo: entradas (variable, texto, valor) y resultados (variable, texto, fórmula, unidad)
CALCULOS = {
    "📐 Área de un terreno rectangular": (
        [("b", "Base (m)", 12.0), ("h", "Fondo (m)", 25.0)],
        [("A", "Área", "b*h", "m²"), ("P", "Perímetro", "2*(b+h)", "m")]),
    "🔺 Terreno triangular (tres lados)": (
        [("a", "Lado a (m)", 30.0), ("b", "Lado b (m)", 40.0), ("c", "Lado c (m)", 50.0)],
        [("s", "Semiperímetro", "(a+b+c)/2", "m"), ("A", "Área", "sqrt(s*(s-a)*(s-b)*(s-c))", "m²")]),
    "⭕ Área circular": (
        [("d", "Diámetro (m)", 5.0)],
        [("A", "Área", "pi*d^2/4", "m²"), ("P", "Contorno", "pi*d", "m")]),
    "⛰️ Pendiente entre dos puntos": (
        [("z1", "Cota inicial (m)", 2540.0), ("z2", "Cota final (m)", 2542.5), ("d", "Distancia horizontal (m)", 50.0)],
        [("dz", "Desnivel", "z2-z1", "m"), ("p", "Pendiente", "dz/d*100", "%")]),
    "📏 Distancia entre dos coordenadas": (
        [("x1", "X del punto 1 (m)", 100.0), ("y1", "Y del punto 1 (m)", 200.0),
         ("x2", "X del punto 2 (m)", 130.0), ("y2", "Y del punto 2 (m)", 240.0)],
        [("D", "Distancia", "sqrt((x2-x1)^2+(y2-y1)^2)", "m")]),
    "🚜 Excavación y viajes de volqueta": (
        [("L", "Largo (m)", 10.0), ("a", "Ancho (m)", 0.8), ("h", "Profundidad (m)", 1.2),
         ("e", "Esponjamiento (%)", 25.0), ("c", "Capacidad de la volqueta (m³)", 8.0)],
        [("V", "Volumen en sitio", "L*a*h", "m³"), ("Vs", "Volumen suelto", "V*(1+e/100)", "m³"),
         ("n", "Viajes (redondear hacia arriba)", "Vs/c", "viajes")]),
    "🧱 Concreto para una losa": (
        [("L", "Largo (m)", 6.0), ("W", "Ancho (m)", 4.0), ("e", "Espesor (m)", 0.2), ("s", "Sacos de cemento por m³", 7.0)],
        [("V", "Volumen de concreto", "L*W*e", "m³"), ("N", "Sacos de cemento", "V*s", "sacos")]),
    "🏛️ Concreto para columnas": (
        [("b", "Lado b (m)", 0.3), ("h", "Lado h (m)", 0.3), ("H", "Altura (m)", 2.8), ("n", "Número de columnas", 8.0)],
        [("V", "Volumen de concreto", "b*h*H*n", "m³")]),
    "🧱 Ladrillos para una pared": (
        [("L", "Largo de la pared (m)", 5.0), ("H", "Altura (m)", 2.5), ("r", "Ladrillos por m²", 35.0),
         ("d", "Desperdicio (%)", 5.0)],
        [("A", "Área de pared", "L*H", "m²"), ("N", "Ladrillos", "A*r*(1+d/100)", "unidades")]),
    "🎨 Pintura": (
        [("A", "Área a pintar (m²)", 80.0), ("m", "Número de manos", 2.0), ("r", "Rendimiento (m² por galón)", 35.0)],
        [("G", "Galones", "A*m/r", "gal")]),
    "🏗️ Viga simplemente apoyada": (
        [("q", "Carga (kN/m)", 14.0), ("L", "Luz (m)", 6.0)],
        [("R", "Reacción en cada apoyo", "q*L/2", "kN"), ("M", "Momento máximo", "q*L^2/8", "kN·m")]),
    "📌 Viga en voladizo": (
        [("q", "Carga (kN/m)", 10.0), ("L", "Longitud (m)", 1.5)],
        [("R", "Reacción en el apoyo", "q*L", "kN"), ("M", "Momento en el empotramiento", "q*L^2/2", "kN·m")]),
    "🟫 Tamaño de una zapata cuadrada": (
        [("P", "Carga de la columna (t)", 30.0), ("s", "Resistencia del suelo (t/m²)", 15.0)],
        [("A", "Área necesaria", "P/s", "m²"), ("B", "Lado de la zapata", "sqrt(A)", "m")]),
    "🔩 Peso de varillas de acero": (
        [("d", "Diámetro (mm)", 12.0), ("L", "Largo de cada varilla (m)", 12.0), ("n", "Cantidad", 20.0)],
        [("As", "Área de una varilla", "pi*(d/1000)^2/4", "m²"), ("W", "Peso total", "As*L*n*7850", "kg")]),
    "💧 Caudal en una tubería": (
        [("d", "Diámetro interior (m)", 0.2), ("v", "Velocidad del agua (m/s)", 1.5)],
        [("A", "Área del tubo", "pi*d^2/4", "m²"), ("Q", "Caudal", "A*v*1000", "L/s")]),
    "🌊 Canal rectangular (Manning)": (
        [("b", "Ancho del canal (m)", 1.0), ("y", "Altura del agua (m)", 0.5),
         ("S", "Pendiente (m/m)", 0.002), ("n", "Rugosidad de Manning", 0.014)],
        [("A", "Área mojada", "b*y", "m²"), ("R", "Radio hidráulico", "A/(b+2*y)", "m"),
         ("Q", "Caudal", "A*R^(2/3)*sqrt(S)/n", "m³/s")]),
}
_nombres = list(CALCULOS)
CATEGORIAS = {
    "🗺️ Topografía y terrenos": _nombres[0:6],
    "🧱 Materiales de obra": _nombres[6:10],
    "🏗️ Estructuras y cimientos": _nombres[10:14],
    "💧 Hidráulica": _nombres[14:16],
}


def evaluar(formula: str, valores: dict) -> float:
    funciones = {"__builtins__": {}, "pi": math.pi, "sqrt": math.sqrt}
    return float(eval(formula.replace("^", "**"), funciones, valores))


def codigo_python(titulo, entradas, resultados, valores) -> str:
    lineas = [f"# {titulo}", "import math", ""]
    lineas += [f"{v} = {valores[v]:g}  # {t}" for v, t, _ in entradas] + [""]
    for v, t, f, u in resultados:
        expresion = re.sub(r"\b(pi|sqrt)\b", r"math.\1", f.replace("^", "**"))
        lineas.append(f"{v} = {expresion}")
        lineas.append(f"print(f'{t}: {v} = {{{v}:.4f}} {u}')")
    return "\n".join(lineas) + "\n"


def codigo_matlab(titulo, entradas, resultados, valores) -> str:
    lineas = [f"% {titulo}"] + [f"{v} = {valores[v]:g};  % {t}" for v, t, _ in entradas]
    lineas += [f"{v} = {f};  % {t}" for v, t, f, u in resultados] + ["", "% Resultados"]
    lineas += [f"fprintf('{v} = %.4f {u.replace('%', '%%')}\\n', {v});" for v, _, _, u in resultados]
    return "\n".join(lineas) + "\n"


def codigo_smath(titulo, entradas, resultados, valores) -> str:
    """Hoja .sm: datos, fórmulas y al final cada resultado evaluado (p = 5)."""
    signos = {ast.Add: "+", ast.Sub: "-", ast.Mult: "*", ast.Div: "/", ast.Pow: "^"}

    def posfija(nodo):
        if isinstance(nodo, ast.BinOp):
            return posfija(nodo.left) + posfija(nodo.right) + [("operator", signos[type(nodo.op)])]
        if isinstance(nodo, ast.Call):
            return posfija(nodo.args[0]) + [("function", nodo.func.id)]
        if isinstance(nodo, ast.Name):
            return [("operand", "π" if nodo.id == "pi" else nodo.id)]
        return [("operand", f"{nodo.value:g}")]

    def xml(elementos):
        partes = []
        for tipo, val in elementos:
            extra = {"operator": ' args="2"', "function": ' args="1"', "negativo": ' args="1"', "operand": ""}[tipo]
            etiqueta = "operator" if tipo == "negativo" else tipo
            partes.append(f'<e type="{etiqueta}"{extra}>{html.escape(val)}</e>')
        return "".join(partes)

    def region(i, top, entrada, salida=None):
        resultado = f'<result action="numeric">{xml(salida)}</result>' if salida else ""
        return (f'<region id="{i}" left="27" top="{top}" width="260" height="36" color="#000000" fontSize="10">'
                f'<math><input>{xml(entrada)}</input>{resultado}</math></region>')

    filas = [([("operand", v), ("operand", f"{valores[v]:g}"), ("operator", ":")], None) for v, _, _ in entradas]
    calculados = dict(valores)
    for v, _, f, _ in resultados:
        calculados[v] = evaluar(f, calculados)
        filas.append(([("operand", v)] + posfija(ast.parse(f.replace("^", "**"), mode="eval").body)
                      + [("operator", ":")], None))
    for v, _, _, _ in resultados:
        numero = [("operand", f"{abs(calculados[v]):.10g}")] + ([("negativo", "-")] if calculados[v] < 0 else [])
        filas.append(([("operand", v)], numero))
    regiones = [region(i, 45 + 45 * i, e, r) for i, (e, r) in enumerate(filas)]
    return ('<?xml version="1.0" encoding="utf-8" standalone="yes"?>\n'
            '<?application progid="SMath Studio Desktop" version="0.98.5953.21871"?>\n'
            '<regions>\n' + "\n".join(regiones) + '\n</regions>\n')


def excel_con_formulas(titulo, entradas, resultados, valores) -> bytes:
    from openpyxl.styles import Font, PatternFill
    libro = openpyxl.Workbook()
    hoja = libro.active
    hoja.title = "Cálculo"
    celdas = {}

    def banda(textos, color):
        hoja.append(textos)
        for celda in hoja[hoja.max_row]:
            celda.font = Font(bold=True, color="FFFFFF")
            celda.fill = PatternFill("solid", fgColor=color)

    banda([titulo, "", "", ""], "1E3A8A")
    banda(["Dato", "Valor", "Unidad", "Cómo se obtiene"], "3B82F6")
    for v, t, _ in entradas:
        hoja.append([t, valores[v], "", f"{v} (dato)"])
        celdas[v] = f"B{hoja.max_row}"
    banda(["RESULTADOS", "", "", ""], "047857")
    for v, t, f, u in resultados:
        formula = re.sub(r"[A-Za-z]\w*", lambda m: {"pi": "PI()", "sqrt": "SQRT"}.get(m[0]) or celdas[m[0]], f)
        hoja.append([f"{t} ({v})", f"={formula}", u, f"{v} = {f}"])
        celdas[v] = f"B{hoja.max_row}"
        hoja[celdas[v]].font = Font(bold=True)
        hoja[celdas[v]].number_format = "#,##0.0000"
    for letra, ancho in zip("ABCD", (38, 18, 12, 40)):
        hoja.column_dimensions[letra].width = ancho
    buf = io.BytesIO()
    libro.save(buf)
    return buf.getvalue()
# endregion


# region CALCULO_DE_VIGAS
def resolver_viga(tramos, apoyos, q, cargas, EI):
    """Resuelve una viga recta con anastruct.

    tramos: longitudes (m). apoyos: lista (x, tipo) con tipo 'fijo', 'movil' o 'empotrado'.
    q: carga repartida (kN/m). cargas: lista (x, P en kN). EI: rigidez (kN·m²).
    Devuelve x, momento (positivo = tracción abajo), cortante, hundimiento (+ hacia abajo) y reacciones.
    """
    largo = sum(tramos)
    nudos = sorted({0.0, round(largo, 4), *[round(x, 4) for x, _ in apoyos], *[round(x, 4) for x, _ in cargas]})
    ss = SystemElements(EI=EI, EA=1e9)
    for a, b in zip(nudos, nudos[1:]):
        ss.add_element(location=[[a, 0], [b, 0]])
    numero = {x: i + 1 for i, x in enumerate(nudos)}
    for x, tipo in apoyos:
        nodo = numero[round(x, 4)]
        if tipo == "empotrado":
            ss.add_support_fixed(node_id=nodo)
        elif tipo == "fijo":
            ss.add_support_hinged(node_id=nodo)
        else:
            ss.add_support_roll(node_id=nodo, direction=2)
    for i in range(1, len(nudos)):
        if q > 0:
            ss.q_load(q=-q, element_id=i)
    for x, P in cargas:
        if P > 0:
            ss.point_load(node_id=numero[round(x, 4)], Fy=-P)
    ss.solve()
    xs, M, V, f = [], [], [], []
    for i, (a, b) in enumerate(zip(nudos, nudos[1:]), 1):
        r = ss.get_element_results(i, verbose=True)
        xs.append(np.linspace(a, b, len(r["M"])))
        M.append(-np.asarray(r["M"]))
        V.append(-np.asarray(r["Q"]))
        f.append(np.asarray(r["wtot"]))
    reacciones = [(x, abs(float(ss.get_node_results_system(numero[round(x, 4)])["Fy"])),
                   abs(float(ss.get_node_results_system(numero[round(x, 4)])["Tz"])) if tipo == "empotrado" else 0.0)
                  for x, tipo in apoyos]
    return (*[np.concatenate(v) for v in (xs, M, V, f)], reacciones)
# endregion


# region BARRA_LATERAL
materias = {
    "Todas las materias (15)": [
        "01 | Cálculo Diferencial · sympy (Derivadas y tasas)",
        "02 | Cálculo Diferencial · math (Razón de cambio trigonométrica)",
        "03 | Estadística · pandas (Tablas y medidas descriptivas)",
        "04 | Estadística · numpy (Cuánto necesito para pasar)",
        "05 | Estadística · matplotlib (Mis gastos del mes)",
        "06 | Estadística · scikit-learn (Cuánto cuesta construir)",
        "07 | Dibujo Técnico · ezdxf (Plano CAD de aulas en planta)",
        "08 | Topografía · shapely (Retiros y área útil del lote)",
        "09 | Topografía · scipy (Área envolvente del levantamiento)",
        "10 | Topografía · plotly (Terreno 3D desde puntos)",
        "11 | Programación · sqlite3 (Base de datos local)",
        "12 | Programación · openpyxl (Planilla Excel con fórmulas)",
        "13 | Liderazgo · fpdf2 (Acta y plan de equipo en PDF)",
        "14 | Liderazgo · streamlit (Tablero de toma de decisiones)",
        "15 | Análisis Estructural · anastruct (Vigas, puentes y pórticos)"
    ],
    "Cálculo Diferencial": [
        "01 | Cálculo Diferencial · sympy (Derivadas y tasas)",
        "02 | Cálculo Diferencial · math (Razón de cambio trigonométrica)"
    ],
    "Estadística": [
        "03 | Estadística · pandas (Tablas y medidas descriptivas)",
        "04 | Estadística · numpy (Cuánto necesito para pasar)",
        "05 | Estadística · matplotlib (Mis gastos del mes)",
        "06 | Estadística · scikit-learn (Cuánto cuesta construir)"
    ],
    "Dibujo Técnico": [
        "07 | Dibujo Técnico · ezdxf (Plano CAD de aulas en planta)"
    ],
    "Topografía": [
        "08 | Topografía · shapely (Retiros y área útil del lote)",
        "09 | Topografía · scipy (Área envolvente del levantamiento)",
        "10 | Topografía · plotly (Terreno 3D desde puntos)"
    ],
    "Programación": [
        "11 | Programación · sqlite3 (Base de datos local)",
        "12 | Programación · openpyxl (Planilla Excel con fórmulas)"
    ],
    "Liderazgo": [
        "13 | Liderazgo · fpdf2 (Acta y plan de equipo en PDF)",
        "14 | Liderazgo · streamlit (Tablero de toma de decisiones)"
    ],
    "Análisis Estructural": [
        "15 | Análisis Estructural · anastruct (Vigas, puentes y pórticos)"
    ]
}

INICIO = "🏠 Inicio"
TODAS = "Todas las materias (15)"
MODULOS = materias[TODAS]

# Ícono, nombre corto y descripción de cada módulo (mismo orden que MODULOS)
FICHAS = [
    ("📈", "Derivadas y tangente", "Pendiente, derivada y puntos críticos."),
    ("📐", "Razón de cambio angular", "Velocidades de un brazo que gira."),
    ("🧮", "Estadística descriptiva", "Media, mediana y resumen por grupo."),
    ("🎓", "¿Cuánto necesito para pasar?", "Tus notas y el examen que falta."),
    ("💵", "Mis gastos del mes", "En qué se va la plata y cuánto ahorras."),
    ("🔮", "¿Cuánto cuesta mi casa?", "Dos controles y listo."),
    ("🏫", "Plano CAD de aulas", "Dibuja en planta y descarga el .dxf."),
    ("📏", "Retiros del lote", "Área útil dentro de los linderos."),
    ("🗺️", "Puntos X, Y, Z", "Importa TXT o Excel y calcula el área."),
    ("⛰️", "Terreno 3D", "Tus puntos, curvas, corte y relleno."),
    ("🗄️", "Generador de código", "Python, SMath, Excel y MATLAB."),
    ("📗", "Excel con fórmulas", "Genera una planilla automática."),
    ("📝", "Acta de equipo en PDF", "Fechas, avance, roles y firmas."),
    ("🎯", "¿Qué hago primero?", "Ordena tus tareas en un mapa."),
    ("🏗️", "Vigas y puentes", "Apoyos, momentos y hundimiento."),
]

if "modulo" not in st.session_state:
    st.session_state.modulo = INICIO


def ir_a(destino: str):
    """Abre un módulo y quita el filtro de materia para que siempre aparezca."""
    st.session_state.modulo = destino
    st.session_state.materia = TODAS


st.sidebar.title("🏗️ Suite de Ingeniería Civil")
st.sidebar.button("🏠 Ir al inicio", on_click=ir_a, args=(INICIO,), use_container_width=True)
materia_sel = st.sidebar.selectbox("Filtrar por materia:", list(materias.keys()), key="materia")

opciones = [INICIO] + materias[materia_sel]
if st.session_state.modulo not in opciones:
    st.session_state.modulo = materias[materia_sel][0]
modulo = st.sidebar.selectbox("🔎 Buscar módulo (escribe o despliega):", opciones, key="modulo")
st.sidebar.divider()
st.sidebar.caption("💡 Edita datos en vivo y revisa el código al final de cada módulo.")

# Barra superior para recorrer los módulos uno por uno
if modulo != INICIO:
    i = MODULOS.index(modulo)
    b1, b2, b3, b4 = st.columns([1, 1, 2, 1], vertical_alignment="center")
    b1.button("🏠 Inicio", on_click=ir_a, args=(INICIO,), use_container_width=True)
    b2.button("⬅️ Anterior", on_click=ir_a, args=(MODULOS[i - 1],), disabled=i == 0, use_container_width=True)
    b3.progress((i + 1) / len(MODULOS), text=f"Módulo {i + 1} de {len(MODULOS)}")
    b4.button("Siguiente ➡️", on_click=ir_a, args=(MODULOS[(i + 1) % len(MODULOS)],), disabled=i == len(MODULOS) - 1, use_container_width=True)
    st.divider()
# endregion


# region 00_INICIO
if modulo == INICIO:
    ventanas = "".join(
        f'<rect x="{x}" y="{y}" width="10" height="12" rx="1" fill="#FDE68A" opacity="{0.95 if (x + y) % 3 else 0.35}"/>'
        for x0, y0, cols, filas in [(32, 80, 3, 5), (112, 45, 3, 7)]
        for x in range(x0, x0 + 18 * cols, 18) for y in range(y0, y0 + 20 * filas, 20))
    dibujo = (
        '<svg viewBox="0 0 320 200" xmlns="http://www.w3.org/2000/svg">'
        '<rect x="22" y="70" width="68" height="130" fill="#3B82F6"/><rect x="102" y="34" width="68" height="166" fill="#06B6D4"/>'
        + ventanas +
        '<g stroke="#FBBF24" stroke-width="5" fill="none"><path d="M238 200V30M258 200V30"/>'
        '<path d="M238 180L258 160L238 140L258 120L238 100L258 80L238 60L258 40" stroke-width="2.5"/>'
        '<path d="M175 30H305M248 8L185 30M248 8L298 30M248 8V30"/><path d="M196 30V92" stroke-width="2"/></g>'
        '<rect x="182" y="92" width="28" height="18" fill="#F97316"/><rect x="0" y="194" width="320" height="6" fill="#94A3B8"/></svg>'
    )
    st.markdown(
        '<div class="hero"><div class="hero-texto">'
        '<h1>Suite de<br><span>Ingeniería Civil</span></h1>'
        '<p>Calcula, dibuja y exporta tus trabajos de la universidad en un solo lugar.</p>'
        '<span class="chip">📐 DXF</span><span class="chip">📗 Excel</span><span class="chip">📄 PDF</span>'
        f'<span class="chip">🧮 SMath</span></div>{dibujo}</div>'
        '<div class="datos">'
        '<div class="dato"><b>🧰 15</b><small>herramientas listas</small></div>'
        '<div class="dato"><b>📚 7</b><small>materias</small></div>'
        '<div class="dato"><b>⛰️ 3D</b><small>terreno desde tus puntos</small></div>'
        '<div class="dato"><b>🐍 Python</b><small>código visible en cada módulo</small></div></div>',
        unsafe_allow_html=True
    )

    def tarjetas(items, grupo_id):
        for n, item in enumerate(items):
            if n % 3 == 0:
                columnas = st.columns(3)
            icono, titulo, texto = FICHAS[MODULOS.index(item)]
            materia = item.split("|")[1].split("·")[0].strip()
            with columnas[n % 3].container(border=True, key=f"card-{TEMAS[materia][0]}-{grupo_id}-{n}"):
                st.markdown(
                    f'<div class="icono">{icono}</div><div class="materia">{materia}</div>'
                    f'<div class="tarjeta-titulo">{titulo}</div><div class="tarjeta-texto">{texto}</div>',
                    unsafe_allow_html=True
                )
                st.button("Abrir →", key=f"{grupo_id}-{item}", on_click=ir_a, args=(item,), use_container_width=True)

    buscar = st.text_input("🔎 ¿Qué quieres hacer hoy?", placeholder="Ejemplo: terreno, PDF, viga, costo...")
    if buscar.strip():
        clave_b = buscar.strip().lower()
        hallados = [m for i, m in enumerate(MODULOS) if clave_b in (m + " " + " ".join(FICHAS[i])).lower()]
        if hallados:
            tarjetas(hallados, "buscar")
        else:
            st.info("No encontré esa palabra. Prueba con otra, como «plano» o «Excel».")
    else:
        nombres = [m for m in materias if m != TODAS]
        for g, (pestana, nombre) in enumerate(zip(st.tabs(["✨ Todas"] + [f"{TEMAS[m][3]} {m}" for m in nombres]),
                                                  [TODAS] + nombres)):
            with pestana:
                tarjetas(materias[nombre], f"g{g}")
# endregion


# region 01_CALCULO_SYMPY
if modulo.startswith("01"):
    cabecera_modulo(
        "Cálculo Diferencial", "sympy", "Derivadas, Pendiente de la Tangente y Extremos",
        "Calcula simbólicamente la primera y segunda derivada de una función f(x), evalúa la pendiente en x0 y halla puntos críticos.",
        "Escribe una función en 'x' (usa '**' para potencias) y ajusta el punto de evaluación x0."
    )

    col_in, col_out = st.columns([1, 1.45], gap="large")
    with col_in:
        st.markdown("#### Función y punto")
        expr_str = st.text_input("Función f(x):", value="x**3 - 6*x**2 + 9*x + 2")
        x0_val = st.slider("Punto de evaluación x0:", -2.0, 6.0, 1.0, 0.5)

    try:
        x = sp.Symbol("x", real=True)
        fx = sp.sympify(expr_str, locals={"x": x})
        dfx = sp.diff(fx, x)
        d2fx = sp.diff(dfx, x)
        criticos = sp.solve(dfx, x)
        pendiente_x0 = float(dfx.subs(x, x0_val))
        y0_val = float(fx.subs(x, x0_val))

        with col_out:
            st.markdown("#### Resultados simbólicos y gráficos")
            m1, m2 = st.columns(2)
            m1.metric("f(x0)", f"{y0_val:.2f}")
            m2.metric("Pendiente f'(x0)", f"{pendiente_x0:.2f}")

            st.latex(rf"f(x) = {sp.latex(fx)} \quad | \quad f'(x) = {sp.latex(dfx)}")
            st.write("**Puntos críticos (f'(x) = 0):**", criticos if criticos else "Ninguno")

            f_num = sp.lambdify(x, fx, "numpy")
            xs = np.linspace(x0_val - 3.0, x0_val + 3.0, 200)
            ys = f_num(xs)
            recta_tan = y0_val + pendiente_x0 * (xs - x0_val)

            fig, ax = plt.subplots(figsize=(7, 3.5))
            ax.plot(xs, ys, color="#1F618D", lw=2.2, label="f(x)")
            ax.plot(xs, recta_tan, color="#E74C3C", ls="--", lw=1.8, label=f"Tangente en x={x0_val}")
            ax.scatter([x0_val], [y0_val], color="#27AE60", s=70, zorder=5)
            ax.grid(True, ls=":", alpha=0.6)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.legend(frameon=False)
            plt.tight_layout()
            st.pyplot(fig)
    except Exception as e:
        st.error(f"Error al interpretar la función: {e}")

    panel_codigo(
        herramienta="Álgebra y cálculo diferencial simbólico con SymPy.",
        logica="Deriva con sp.diff(), resuelve f'(x)=0 con sp.solve() y evalúa con .subs().",
        snippet=f"x = sp.Symbol('x', real=True)\nfx = sp.sympify('{expr_str}', locals={{'x': x}})\ndfx = sp.diff(fx, x)\ncriticos = sp.solve(dfx, x)"
    )
# endregion


# region 02_CALCULO_MATH
elif modulo.startswith("02"):
    cabecera_modulo(
        "Cálculo Diferencial", "math", "Razón de Cambio Trigonométrica y Cinemática Angular",
        "Calcula velocidades y componentes trigonométricas instantáneas a partir de un ángulo y una tasa angular.",
        "Ajusta el ángulo actual y la velocidad angular (rad/s) para ver las tasas de variación."
    )

    col_in, col_out = st.columns([1, 1.35], gap="large")
    with col_in:
        st.markdown("#### Parámetros")
        radio = st.number_input("Longitud de brazo / radio R (m):", min_value=0.1, value=2.5, step=0.1)
        theta_deg = st.slider("Ángulo θ (grados):", 0, 180, 45)
        omega = st.number_input("Velocidad angular dθ/dt (rad/s):", value=1.5, step=0.1)

    theta_rad = math.radians(theta_deg)
    x_pos = radio * math.cos(theta_rad)
    y_pos = radio * math.sin(theta_rad)
    dx_dt = -radio * math.sin(theta_rad) * omega
    dy_dt = radio * math.cos(theta_rad) * omega

    with col_out:
        st.markdown("#### Posición y tasas instantáneas")
        m1, m2 = st.columns(2)
        m1.metric("dx/dt (tasa en X)", f"{dx_dt:.2f} m/s")
        m2.metric("dy/dt (tasa en Y)", f"{dy_dt:.2f} m/s")
        st.caption(f"Coordenadas actuales: X = {x_pos:.2f} m, Y = {y_pos:.2f} m ({theta_rad:.3f} rad).")

    panel_codigo(
        herramienta="Funciones trigonométricas escalares y conversión angular con math.",
        ecuacion=rf"\frac{{dx}}{{dt}} = -R\sin(\theta)\frac{{d\theta}}{{dt}} = {dx_dt:.2f}\text{{ m/s}} \quad | \quad \frac{{dy}}{{dt}} = R\cos(\theta)\frac{{d\theta}}{{dt}} = {dy_dt:.2f}\text{{ m/s}}",
        logica="Aplica la regla de la cadena sobre x = R·cos(θ) e y = R·sin(θ).",
        snippet=f"rad = math.radians({theta_deg})\ndx_dt = -{radio} * math.sin(rad) * {omega}\ndy_dt = {radio} * math.cos(rad) * {omega}"
    )
# endregion


# region 03_ESTADISTICA_PANDAS
elif modulo.startswith("03"):
    cabecera_modulo(
        "Estadística", "pandas", "Estadística Descriptiva y Distribución por Categorías",
        "Calcula media, mediana, desviación estándar y resúmenes agrupados a partir de una muestra editable.",
        "Edita valores o agrega filas en la tabla para actualizar los estadísticos y el resumen por grupo."
    )

    df_muestra = pd.DataFrame({
        "Grupo": ["A", "A", "B", "B", "C", "C"],
        "Observación": [12.0, 15.0, 18.0, 21.0, 14.0, 17.0]
    })
    df_edit = st.data_editor(df_muestra, num_rows="dynamic", use_container_width=True).dropna()

    if len(df_edit) > 0:
        serie = df_edit["Observación"].astype(float)
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Media (x̄)", f"{serie.mean():.2f}")
        c2.metric("Mediana", f"{serie.median():.2f}")
        c3.metric("Desv. Estándar", f"{serie.std(ddof=1) if len(serie) > 1 else 0.0:.2f}")
        c4.metric("n muestras", len(serie))

        st.markdown("#### Resumen por grupo")
        resumen = df_edit.groupby("Grupo", as_index=False)["Observación"].agg(["count", "mean", "min", "max"])
        st.dataframe(resumen, use_container_width=True, hide_index=True)

    panel_codigo(
        herramienta="Análisis estadístico tabular y agrupaciones con pandas.",
        logica="Calcula medidas de tendencia central/dispersión y agrupa con .groupby().agg().",
        snippet="media = df['Observación'].mean()\ngrupos = df.groupby('Grupo')['Observación'].agg(['count', 'mean'])"
    )
# endregion


# region 04_ESTADISTICA_NUMPY
elif modulo.startswith("04"):
    cabecera_modulo(
        "Estadística", "numpy", "¿Cuánto necesito para pasar?",
        "Calcula tu promedio ponderado y la nota mínima que te falta sacar en el examen final.",
        "Escribe tus materias y notas en la tabla. Las respuestas aparecen abajo al instante."
    )

    with st.container(border=True):
        st.markdown("#### 1. ¿Cómo califica tu universidad?")
        c1, c2 = st.columns(2)
        maxima = c1.selectbox("Las notas van de 0 a:", [10, 20, 50, 100])
        aprobar = c2.number_input("Nota mínima para pasar:", 0.0, float(maxima), float(maxima) * 0.7,
                                  maxima / 20, key=f"aprobar_{maxima}")
        c1, c2, c3 = st.columns(3)
        w1 = c1.number_input("Parcial 1 vale (%):", 0, 100, 30, 5)
        w2 = c2.number_input("Parcial 2 vale (%):", 0, 100, 30, 5)
        w3 = c3.number_input("Examen final vale (%):", 0, 100, 40, 5)

    st.markdown("#### 2. Escribe tus notas")
    st.caption("Las materias son ejemplos: cámbialas. Puedes agregar filas al final de la tabla.")
    escala = maxima / 10
    notas = st.data_editor(pd.DataFrame({
        "Materia": ["Cálculo", "Estadística", "Topografía"],
        "Parcial 1": [6.0 * escala, 8.5 * escala, 4.0 * escala],
        "Parcial 2": [6.5 * escala, 9.0 * escala, 5.0 * escala],
    }), num_rows="dynamic", use_container_width=True, hide_index=True, key=f"notas_{maxima}",
        column_config={n: st.column_config.NumberColumn(n, min_value=0.0, max_value=float(maxima))
                       for n in ["Parcial 1", "Parcial 2"]}).dropna()

    if w1 + w2 + w3 != 100 or w3 == 0:
        st.warning(f"Los porcentajes deben sumar 100 y el examen final no puede valer 0. Ahora suman {w1 + w2 + w3}.")
    elif notas.empty:
        st.info("Agrega al menos una materia con sus dos notas.")
    else:
        parciales = notas[["Parcial 1", "Parcial 2"]].to_numpy(dtype=float)
        ganado = parciales @ np.array([w1, w2]) / 100
        falta = np.maximum((aprobar - ganado) / (w3 / 100), 0.0)

        st.markdown("#### 3. Tu respuesta")
        columnas = st.columns(3)
        for i, (materia, g, n) in enumerate(zip(notas["Materia"], ganado, falta)):
            if n <= 0:
                clase, grande, texto = "bien", "¡Pasaste!", "Ya juntaste la nota mínima."
            elif n <= maxima + 1e-9:
                clase = "bien" if n <= 0.7 * maxima else "medio"
                grande, texto = f"{math.ceil(n * 100 - 1e-6) / 100:g}", f"es lo mínimo que necesitas en el final (sobre {maxima})."
            else:
                clase, grande, texto = "mal", "No alcanza", f"Con el final solo llegarías a {g + maxima * w3 / 100:.2f}."
            columnas[i % 3].markdown(
                f'<div class="ficha {clase}"><small>{html.escape(str(materia))}</small><b>{grande}</b>'
                f'<span>{texto}</span><em>Llevas {g:.2f} de {maxima}</em></div>', unsafe_allow_html=True)

        simulado = st.slider("🔮 Prueba: si en el examen final saco…", 0.0, float(maxima), float(maxima) * 0.7,
                             maxima / 100, key=f"sim_{maxima}")
        totales = ganado + simulado * w3 / 100
        st.dataframe(pd.DataFrame({
            "Materia": notas["Materia"].astype(str), "Nota final": np.round(totales, 2),
            "¿Pasas?": np.where(totales >= aprobar - 1e-9, "✅ Sí", "❌ No"),
        }), use_container_width=True, hide_index=True)

    panel_codigo(
        herramienta="Promedio ponderado con NumPy.",
        logica="Multiplica cada nota por lo que vale, suma, y despeja la nota que falta en el examen final.",
        snippet="ganado = parciales @ np.array([w1, w2]) / 100\nfalta = (aprobar - ganado) / (w3 / 100)",
        ecuacion=r"N_{final}=\frac{N_{minima}-(N_1w_1+N_2w_2)}{w_3}"
    )
# endregion


# region 05_ESTADISTICA_MATPLOTLIB
elif modulo.startswith("05"):
    cabecera_modulo(
        "Estadística", "matplotlib", "Mis gastos del mes",
        "Muestra en qué se va tu dinero, cuánto te sobra y en cuánto tiempo juntas lo que quieres comprar.",
        "Escribe cuánto recibes y cambia los gastos de la tabla por los tuyos."
    )

    col_in, col_out = st.columns([1, 1.25], gap="large")
    with col_in:
        with st.container(border=True):
            ingreso = st.number_input("💰 ¿Cuánto dinero recibes al mes? ($)", 0.0, value=300.0, step=10.0)
            st.caption("Valores de ejemplo. Puedes agregar o borrar filas.")
            gastos = st.data_editor(pd.DataFrame({
                "Gasto": ["Comida", "Transporte", "Copias y materiales", "Internet y celular", "Salidas"],
                "Valor ($)": [90.0, 40.0, 25.0, 30.0, 45.0],
            }), num_rows="dynamic", use_container_width=True, hide_index=True,
                column_config={"Valor ($)": st.column_config.NumberColumn("Valor ($)", min_value=0.0, format="%.2f")}).dropna()

    gastos = gastos[gastos["Valor ($)"] > 0].sort_values("Valor ($)", ascending=False)
    total = float(gastos["Valor ($)"].sum())
    sobra = ingreso - total

    with col_out:
        clase = "bien" if sobra > 0 else "mal"
        titulo_r = "Te sobra este mes" if sobra >= 0 else "Te falta este mes"
        st.markdown(f'<div class="ficha {clase}"><small>{titulo_r}</small><b>${abs(sobra):,.2f}</b>'
                    f'<span>Recibes ${ingreso:,.2f} y gastas ${total:,.2f}</span></div>', unsafe_allow_html=True)
        if total > 0:
            colores = ["#2563EB", "#06B6D4", "#10B981", "#F59E0B", "#EF4444", "#8B5CF6", "#EC4899", "#64748B"]
            etiquetas = gastos["Gasto"].astype(str).tolist()
            valores = gastos["Valor ($)"].astype(float).tolist()
            fig, ax = plt.subplots(figsize=(7, max(2.4, 0.5 * len(valores) + 0.6)))
            barras = ax.barh(etiquetas[::-1], valores[::-1],
                             color=[colores[i % len(colores)] for i in range(len(valores))][::-1])
            ax.bar_label(barras, labels=[f"${v:,.0f}  ({v / total:.0%})" for v in valores[::-1]], padding=4)
            ax.set_xticks([])
            ax.spines["bottom"].set_visible(False)
            ax.margins(x=0.25)
            ax.set_title("¿En qué se va la plata?")
            plt.tight_layout()
            st.pyplot(fig)
            plt.close(fig)

    if total > 0:
        mayor = gastos.iloc[0]
        k1, k2, k3 = st.columns(3)
        k1.metric("Gasto promedio por día", f"${total / 30:,.2f}")
        k2.metric("Tu gasto más grande", str(mayor["Gasto"]))
        k3.metric("Si lo reduces un 20 %, ahorras al año", f"${mayor['Valor ($)'] * 0.2 * 12:,.0f}")

    with st.container(border=True):
        st.markdown("#### 🎯 Quiero comprar algo")
        c1, c2 = st.columns(2)
        meta = c1.text_input("¿Qué quieres?", "Una calculadora científica")
        precio = c2.number_input("¿Cuánto cuesta? ($)", 0.0, value=120.0, step=10.0)
        if sobra > 0 and precio > 0:
            meses = math.ceil(precio / sobra - 1e-9)
            st.success(f"Si guardas lo que te sobra, juntas para **{meta}** en **{meses} {'mes' if meses == 1 else 'meses'}**.")
        elif precio > 0:
            st.error(f"Ahora no te sobra dinero. Baja algún gasto en al menos ${abs(sobra) + 1:,.2f} para empezar a ahorrar.")

    if total > 0:
        st.download_button("⬇️ Descargar mis gastos (CSV)", gastos.to_csv(index=False).encode("utf-8-sig"),
                           "mis_gastos.csv", "text/csv")

    panel_codigo(
        herramienta="Gráfico de barras con matplotlib.",
        logica="Ordena los gastos de mayor a menor, los suma y los dibuja como barras.",
        snippet="ax.barh(gastos, valores)\nsobra = ingreso - sum(valores)"
    )
# endregion


# region 06_ESTADISTICA_SKLEARN
elif modulo.startswith("06"):
    cabecera_modulo(
        "Estadística", "scikit-learn", "¿Cuánto me cuesta construir mi casa?",
        "Escribe el tamaño de la casa y elige el acabado. El programa calcula un valor aproximado.",
        "Solo mueve los dos controles. El resultado cambia al instante."
    )

    with st.expander("⚙️ Opcional: cambiar los precios de ejemplo con los que aprende el programa"):
        st.caption("Son valores inventados para la práctica, no precios del mercado. Cámbialos por datos de tu ciudad.")
        obras = st.data_editor(pd.DataFrame({
            "Metros cuadrados": [50, 80, 100, 130, 160, 200],
            "Económico ($)": [17500, 27600, 34000, 44500, 54000, 68000],
            "Normal ($)": [23000, 36500, 45500, 58500, 72500, 90000],
            "De lujo ($)": [34000, 54000, 68000, 88000, 108000, 135000],
        }), num_rows="dynamic", use_container_width=True, hide_index=True).dropna()

    st.markdown("#### 1. ¿Qué tamaño tiene la casa?")
    area_n = st.slider("Metros cuadrados de construcción:", 30, 300, 100, 5)
    st.caption(f"Como referencia: es un cuadrado de {math.sqrt(area_n):.1f} m por {math.sqrt(area_n):.1f} m.")
    st.markdown("#### 2. ¿Qué acabado quieres?")
    acabado = st.radio("Acabado", ["Económico", "Normal", "De lujo"], index=1, horizontal=True, label_visibility="collapsed")

    if obras["Metros cuadrados"].nunique() < 2:
        st.warning("La tabla necesita al menos 2 casas de distinto tamaño.")
    else:
        X_data = obras[["Metros cuadrados"]].to_numpy(dtype=float)
        modelos = {n: LinearRegression().fit(X_data, obras[f"{n} ($)"].to_numpy(dtype=float))
                   for n in ["Económico", "Normal", "De lujo"]}
        costos = {n: max(float(m.predict([[area_n]])[0]), 0.0) for n, m in modelos.items()}
        costo = costos[acabado]

        st.markdown(
            f'<div class="resultado"><small>Tu casa de {area_n} m² con acabado {acabado.lower()} costaría aproximadamente</small>'
            f'<b>${costo:,.0f}</b><span>es decir, ${costo / area_n:,.0f} por cada metro cuadrado</span></div>',
            unsafe_allow_html=True
        )
        if not X_data.min() <= area_n <= X_data.max():
            st.warning("Ese tamaño está fuera de los datos de la tabla, así que el valor es menos seguro.")

        col_in, col_out = st.columns(2, gap="large")
        with col_in:
            st.markdown("#### 💰 ¿En qué se va el dinero?")
            etapas = {"Cimientos": 0.12, "Estructura (columnas y losas)": 0.28, "Paredes": 0.14,
                      "Instalaciones (agua y luz)": 0.15, "Acabados": 0.25, "Otros": 0.06}
            fig, ax = plt.subplots(figsize=(6.5, 3.8))
            barras = ax.barh(list(etapas)[::-1], [costo * p for p in list(etapas.values())[::-1]], color="#2563EB")
            ax.bar_label(barras, labels=[f"${costo * p:,.0f}" for p in list(etapas.values())[::-1]], padding=4)
            ax.set_xticks([])
            ax.spines["bottom"].set_visible(False)
            ax.margins(x=0.2)
            plt.tight_layout()
            st.pyplot(fig)
            st.caption("Reparto orientativo por etapas; cada obra es distinta.")
        with col_out:
            st.markdown("#### ⚖️ Compara los tres acabados")
            fig2, ax2 = plt.subplots(figsize=(6.5, 3.8))
            b2 = ax2.bar(list(costos), list(costos.values()),
                         color=["#16A34A" if n == acabado else "#CBD5E1" for n in costos])
            ax2.bar_label(b2, labels=[f"${v:,.0f}" for v in costos.values()], padding=3, fontweight="bold")
            ax2.set_yticks([])
            ax2.spines["left"].set_visible(False)
            ax2.margins(y=0.15)
            plt.tight_layout()
            st.pyplot(fig2)
            st.caption("En verde, el acabado que elegiste.")

    panel_codigo(
        herramienta="Regresión lineal con scikit-learn.",
        logica="Aprende de la tabla cuánto sube el costo por cada metro cuadrado y lo aplica a tu casa.",
        snippet="modelo = LinearRegression().fit(metros, costos)\ncosto = modelo.predict([[area]])[0]"
    )
# endregion


# region 07_DIBUJO_EZDXF
elif modulo.startswith("07"):
    cabecera_modulo(
        "Dibujo Técnico", "ezdxf + matplotlib",
        "Plano arquitectónico de aulas en planta (.dxf)",
        "Distribuye aulas en una planta rectangular, identifica cada ambiente como P1, P2, P3... y calcula sus áreas.",
        "Configura dimensiones y distribución. La vista previa, tabla y archivo DXF se actualizan automáticamente."
    )

    st.markdown("#### Configuración de la planta")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        ancho_aula = st.number_input("Ancho de aula (m)", min_value=2.0, value=6.0, step=0.5, key="aula_ancho")
    with c2:
        largo_aula = st.number_input("Largo de aula (m)", min_value=2.0, value=5.0, step=0.5, key="aula_largo")
    with c3:
        n_columnas = st.number_input("Aulas por fila", min_value=1, max_value=8, value=3, step=1)
    with c4:
        n_aulas = st.number_input("Número de aulas", min_value=1, max_value=32, value=6, step=1)

    c5, c6, c7 = st.columns(3)
    with c5:
        pasillo = st.number_input("Ancho del pasillo (m)", min_value=0.0, value=2.0, step=0.25)
    with c6:
        margen = st.number_input("Margen exterior (m)", min_value=0.0, value=0.5, step=0.25)
    with c7:
        mostrar_cotas = st.checkbox("Mostrar cotas", value=True)

    area_aula = ancho_aula * largo_aula
    filas = math.ceil(n_aulas / n_columnas)
    ancho_total = n_columnas * ancho_aula + 2 * margen
    largo_total = filas * largo_aula + max(0, filas - 1) * pasillo + 2 * margen
    area_total_aulas = n_aulas * area_aula

    doc_aulas = ezdxf.new("R2010")
    doc_aulas.units = ezdxf.units.M
    ms_aulas = doc_aulas.modelspace()
    for nombre, color in [("MUROS", 7), ("AULAS", 5), ("TEXTOS", 2), ("COTAS", 3), ("CONTORNO", 1)]:
        if nombre not in doc_aulas.layers:
            doc_aulas.layers.new(nombre, dxfattribs={"color": color})

    ms_aulas.add_lwpolyline(
        [(0, 0), (ancho_total, 0), (ancho_total, largo_total), (0, largo_total)],
        close=True, dxfattribs={"layer": "CONTORNO", "lineweight": 50}
    )
    registros_aulas = []
    posiciones_aulas = []

    for i in range(int(n_aulas)):
        fila = i // int(n_columnas)
        columna = i % int(n_columnas)
        x0 = margen + columna * ancho_aula
        y0 = margen + (filas - 1 - fila) * (largo_aula + pasillo)
        x1, y1 = x0 + ancho_aula, y0 + largo_aula
        etiqueta = f"P{i + 1}"
        posiciones_aulas.append((x0, y0, x1, y1, etiqueta))

        ms_aulas.add_lwpolyline(
            [(x0, y0), (x1, y0), (x1, y1), (x0, y1)],
            close=True, dxfattribs={"layer": "AULAS", "lineweight": 35}
        )
        altura_txt = max(0.18, min(ancho_aula, largo_aula) * 0.09)
        ms_aulas.add_text(
            etiqueta, height=altura_txt * 1.35,
            dxfattribs={"layer": "TEXTOS"}
        ).set_placement((x0 + ancho_aula / 2, y0 + largo_aula * 0.58),
                        align=TextEntityAlignment.MIDDLE_CENTER)
        ms_aulas.add_text(
            f"{area_aula:.2f} m2", height=altura_txt * 0.8,
            dxfattribs={"layer": "TEXTOS"}
        ).set_placement((x0 + ancho_aula / 2, y0 + largo_aula * 0.40),
                        align=TextEntityAlignment.MIDDLE_CENTER)

        registros_aulas.append({
            "Aula": etiqueta, "Fila": fila + 1, "Columna": columna + 1,
            "Ancho (m)": round(ancho_aula, 2),
            "Largo (m)": round(largo_aula, 2),
            "Área (m²)": round(area_aula, 2)
        })

    if mostrar_cotas:
        htxt = max(0.16, min(ancho_aula, largo_aula) * 0.045)
        ms_aulas.add_text(
            f"ANCHO TOTAL: {ancho_total:.2f} m", height=htxt,
            dxfattribs={"layer": "COTAS"}
        ).set_placement((ancho_total / 2, -margen * 0.55 - htxt),
                        align=TextEntityAlignment.MIDDLE_CENTER)
        ms_aulas.add_text(
            f"LARGO TOTAL: {largo_total:.2f} m", height=htxt,
            dxfattribs={"layer": "COTAS"}
        ).set_placement((ancho_total + htxt, largo_total / 2),
                        align=TextEntityAlignment.MIDDLE_CENTER)

    # Exportación DXF compatible con AutoCAD
    dxf_aulas = io.StringIO()
    doc_aulas.write(dxf_aulas)
    dxf_aulas_bytes = dxf_aulas.getvalue().encode("utf-8")

    k1, k2, k3 = st.columns(3)
    k1.metric("Cantidad de aulas", int(n_aulas))
    k2.metric("Área por aula", f"{area_aula:.2f} m²")
    k3.metric("Área total de aulas", f"{area_total_aulas:.2f} m²")

    izq, der = st.columns([1.45, 1], gap="large")
    with izq:
        st.markdown("#### Vista previa del plano")
        fig, ax = plt.subplots(figsize=(9, 5.5))
        ax.add_patch(plt.Rectangle((0, 0), ancho_total, largo_total,
                                   fill=False, edgecolor="#172B4D", linewidth=2.5))
        for x0, y0, x1, y1, etiqueta in posiciones_aulas:
            ax.add_patch(plt.Rectangle((x0, y0), x1-x0, y1-y0,
                                       facecolor="#EAF2F8", edgecolor="#1F618D",
                                       linewidth=1.8))
            ax.text((x0+x1)/2, y0+largo_aula*0.59, etiqueta,
                    ha="center", va="center", fontsize=12, fontweight="bold",
                    color="#154360")
            ax.text((x0+x1)/2, y0+largo_aula*0.39, f"{area_aula:.2f} m²",
                    ha="center", va="center", fontsize=9, color="#2874A6")
        # Representación del pasillo entre filas
        if pasillo > 0 and filas > 1:
            for f in range(filas - 1):
                yy = margen + f * (largo_aula + pasillo) + largo_aula
                ax.add_patch(plt.Rectangle((margen, yy), n_columnas*ancho_aula,
                                           pasillo, facecolor="#FDEBD0",
                                           edgecolor="#D68910", linewidth=1,
                                           linestyle="--"))
                ax.text(margen + n_columnas*ancho_aula/2, yy + pasillo/2,
                        "PASILLO", ha="center", va="center", fontsize=8,
                        color="#9C640C")
        ax.set_xlim(-0.8, ancho_total + 1.2)
        ax.set_ylim(-0.8, largo_total + 0.5)
        ax.set_aspect("equal", adjustable="box")
        ax.set_xlabel("X (m)")
        ax.set_ylabel("Y (m)")
        ax.grid(True, linestyle=":", alpha=0.35)
        ax.set_title("Distribución de aulas - Planta arquitectónica")
        plt.tight_layout()
        st.pyplot(fig)

    with der:
        st.markdown("#### Cuadro de áreas")
        st.dataframe(pd.DataFrame(registros_aulas), use_container_width=True,
                     hide_index=True)
        st.download_button(
            "📐 Descargar plano de aulas (.DXF)",
            data=dxf_aulas_bytes,
            file_name="plano_aulas_P1_Pn.dxf",
            mime="application/dxf",
            type="primary",
            use_container_width=True
        )
        st.caption("Capas DXF: CONTORNO, AULAS, TEXTOS y COTAS. Unidades: metros.")

    panel_codigo(
        herramienta="ezdxf para crear el archivo CAD y matplotlib para la vista previa.",
        logica="Cada ambiente se dibuja como una polilínea cerrada y se etiqueta consecutivamente P1, P2, P3... El archivo DXF conserva las capas para editarlo en AutoCAD.",
        snippet="doc = ezdxf.new('R2010')\nms = doc.modelspace()\nms.add_lwpolyline(vertices, close=True)\nms.add_text('P1', height=0.4)"
    )
# endregion


# region 08_TOPOGRAFIA_SHAPELY
elif modulo.startswith("08"):
    cabecera_modulo(
        "Topografía", "shapely + ezdxf", "Retiros y Área Útil de un Lote (con plano .dxf)",
        "Define los linderos del lote con sus vértices, aplica retiros uniformes o distintos por lindero (frontal, laterales, posterior) y obtiene el área construible, el perímetro y el porcentaje aprovechable.",
        "Edita las coordenadas de los vértices, elige el tipo de retiro, revisa cotas y áreas, y descarga el plano .dxf con capas."
    )

    def signo_orientacion(pts):
        """+1 si los vértices van en sentido antihorario, -1 si van en horario."""
        a2 = sum(p[0] * q[1] - q[0] * p[1] for p, q in zip(pts, pts[1:] + pts[:1]))
        return 1.0 if a2 >= 0 else -1.0

    def mayor_poligono(geom):
        """Devuelve el polígono de mayor área de una geometría (o None si está vacía)."""
        if geom.is_empty:
            return None
        if geom.geom_type == "Polygon":
            return geom
        partes = [g for g in getattr(geom, "geoms", []) if g.geom_type == "Polygon" and not g.is_empty]
        return max(partes, key=lambda g: g.area) if partes else None

    def aplicar_retiros(pts, retiros):
        """Recorta el lote con un semiplano desplazado hacia adentro por cada lindero."""
        lote_p = Polygon(pts)
        s = signo_orientacion(pts)
        xmin, ymin, xmax, ymax = lote_p.bounds
        G = 4.0 * max(xmax - xmin, ymax - ymin) + 10.0
        util_g = lote_p
        for (a, b), d in zip(zip(pts, pts[1:] + pts[:1]), retiros):
            if d <= 0:
                continue
            L = math.hypot(b[0] - a[0], b[1] - a[1])
            if L == 0:
                continue
            ux, uy = (b[0] - a[0]) / L, (b[1] - a[1]) / L
            nx, ny = -s * uy, s * ux  # normal hacia el interior del lote
            p0 = (a[0] + nx * d - ux * G, a[1] + ny * d - uy * G)
            p1 = (a[0] + nx * d + ux * G, a[1] + ny * d + uy * G)
            semiplano = Polygon([p0, p1, (p1[0] + nx * G, p1[1] + ny * G), (p0[0] + nx * G, p0[1] + ny * G)])
            util_g = util_g.intersection(semiplano)
            if util_g.is_empty:
                break
        return mayor_poligono(util_g)

    def generar_dxf(pts, util_p, retiros, area_lote, area_util):
        """Plano DXF por capas: linderos, retiros, cotas y rotulo."""
        d = ezdxf.new("R2010")
        d.units = ezdxf.units.M
        d.layers.add("LINDERO", color=7)
        d.layers.add("AREA_UTIL", color=3)
        d.layers.add("COTAS", color=2)
        d.layers.add("VERTICES", color=1)
        d.layers.add("ROTULO", color=5)
        ms = d.modelspace()
        s = signo_orientacion(pts)
        xs_, ys_ = [p[0] for p in pts], [p[1] for p in pts]
        ext = max(max(xs_) - min(xs_), max(ys_) - min(ys_), 1.0)
        h = ext / 45.0
        centro = Polygon(pts).centroid

        ms.add_lwpolyline(pts, close=True, dxfattribs={"layer": "LINDERO", "lineweight": 50})
        if util_p is not None:
            u_pts = list(util_p.exterior.coords)[:-1]
            ms.add_lwpolyline(u_pts, close=True, dxfattribs={"layer": "AREA_UTIL"})
            ach = ms.add_hatch(color=3, dxfattribs={"layer": "AREA_UTIL"})
            ach.set_pattern_fill("ANSI31", scale=ext / 40.0)
            ach.paths.add_polyline_path(u_pts, is_closed=True)

        for i, (a, b) in enumerate(zip(pts, pts[1:] + pts[:1])):
            L = math.hypot(b[0] - a[0], b[1] - a[1])
            if L == 0:
                continue
            ux, uy = (b[0] - a[0]) / L, (b[1] - a[1]) / L
            nx, ny = s * uy, -s * ux  # normal hacia afuera
            mx, my = (a[0] + b[0]) / 2 + nx * h * 1.4, (a[1] + b[1]) / 2 + ny * h * 1.4
            ang = math.degrees(math.atan2(uy, ux))
            if ang > 90 or ang <= -90:
                ang += 180
            ms.add_text(
                f"{L:.2f} m", height=h, rotation=ang, dxfattribs={"layer": "COTAS"}
            ).set_placement((mx, my), align=TextEntityAlignment.MIDDLE_CENTER)
            vx, vy = a[0] - (ux - nx) * h * 0.6, a[1] - (uy - ny) * h * 0.6
            ms.add_circle(a, radius=h * 0.25, dxfattribs={"layer": "VERTICES"})
            ms.add_text(
                f"P{i + 1}", height=h * 0.9, dxfattribs={"layer": "VERTICES"}
            ).set_placement((a[0] + nx * h * 0.9 - ux * h * 0.9, a[1] + ny * h * 0.9 - uy * h * 0.9),
                            align=TextEntityAlignment.MIDDLE_CENTER)

        ms.add_text(
            f"LOTE {area_lote:.2f} m2", height=h * 1.3, dxfattribs={"layer": "ROTULO"}
        ).set_placement((centro.x, centro.y + h * 1.5), align=TextEntityAlignment.MIDDLE_CENTER)
        ms.add_text(
            f"AREA UTIL {area_util:.2f} m2", height=h * 1.3, dxfattribs={"layer": "ROTULO"}
        ).set_placement((centro.x, centro.y - h * 0.8), align=TextEntityAlignment.MIDDLE_CENTER)

        y_tab = min(ys_) - ext * 0.12
        ms.add_text("TABLA DE RETIROS", height=h, dxfattribs={"layer": "ROTULO"}).set_placement(
            (min(xs_), y_tab), align=TextEntityAlignment.LEFT)
        for i, r in enumerate(retiros):
            ms.add_text(
                f"Lindero {i + 1} (P{i + 1}-P{(i + 1) % len(pts) + 1}): retiro {r:.2f} m",
                height=h * 0.8, dxfattribs={"layer": "ROTULO"}
            ).set_placement((min(xs_), y_tab - h * 1.5 * (i + 1)), align=TextEntityAlignment.LEFT)

        buf = io.StringIO()
        d.write(buf)
        return buf.getvalue().encode("utf-8")

    lote_base = pd.DataFrame({"X (m)": [0.0, 16.0, 18.0, 2.0], "Y (m)": [0.0, 0.0, 12.0, 13.0]})

    col_in, col_out = st.columns([1, 1.5], gap="large")
    with col_in:
        st.markdown("#### Linderos del lote (vértices en orden)")
        tabla_lote = st.data_editor(
            lote_base, num_rows="dynamic", use_container_width=True, hide_index=True, key="lote_vertices"
        ).dropna().reset_index(drop=True)
        pts_l = [(float(a), float(b)) for a, b in tabla_lote.to_numpy()]
        n_v = len(pts_l)

        st.markdown("#### Retiros")
        modo = st.radio("Tipo de retiro:", ["Uniforme", "Por lindero"], horizontal=True)
        if modo == "Uniforme":
            r_u = st.slider("Retiro en todos los linderos (m):", 0.0, 6.0, 1.5, 0.25)
            retiros = [r_u] * n_v
        else:
            retiros = []
            cols_r = st.columns(2)
            for i in range(n_v):
                retiros.append(cols_r[i % 2].number_input(
                    f"L{i + 1} (P{i + 1}-P{(i + 1) % n_v + 1}) (m):", min_value=0.0, max_value=20.0,
                    value=1.5, step=0.25, key=f"ret_lindero_{i}"
                ))

    lote_ok = n_v >= 3
    lote_poly = None
    if lote_ok:
        lote_poly = Polygon(pts_l)
        lote_ok = lote_poly.is_valid and lote_poly.area > 0

    with col_out:
        if not lote_ok:
            st.warning("Ingresa al menos 3 vértices que formen un polígono válido (sin cruces de linderos).")
        else:
            util_p = aplicar_retiros(pts_l, retiros)
            area_lote = float(lote_poly.area)
            area_util = float(util_p.area) if util_p is not None else 0.0
            pct = 100.0 * area_util / area_lote

            m1, m2 = st.columns(2)
            m1.metric("Área del lote", f"{area_lote:.2f} m²")
            m2.metric("Perímetro", f"{lote_poly.length:.2f} m")
            m3, m4 = st.columns(2)
            m3.metric("Área útil interior", f"{area_util:.2f} m²")
            m4.metric("Aprovechable", f"{pct:.1f} %")
            if util_p is None:
                st.error("Los retiros consumen todo el lote: no queda área construible.")

            fig, ax = plt.subplots(figsize=(7, 4.2))
            cx = list(lote_poly.exterior.coords)
            ax.fill(*lote_poly.exterior.xy, color="#EAF2F8", alpha=0.9)
            ax.plot(*lote_poly.exterior.xy, color="#2C3E50", lw=2, label="Linderos del lote")
            if util_p is not None:
                ax.fill(*util_p.exterior.xy, color="#27AE60", alpha=0.35, label="Zona útil")
                ax.plot(*util_p.exterior.xy, color="#1E8449", lw=1.5, ls="--")
            for i, (a, b) in enumerate(zip(pts_l, pts_l[1:] + pts_l[:1])):
                L = math.hypot(b[0] - a[0], b[1] - a[1])
                ax.annotate(f"{L:.2f} m", ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2), fontsize=8,
                            ha="center", va="center", color="#C0392B",
                            bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.85))
                ax.scatter([a[0]], [a[1]], color="#8E44AD", s=30, zorder=4)
                ax.annotate(f"P{i + 1}", a, xytext=(-12, -12), textcoords="offset points", fontsize=8, color="#8E44AD")
            ax.margins(0.12)
            ax.set_aspect("equal", adjustable="datalim")
            ax.set_xlabel("X (m)")
            ax.set_ylabel("Y (m)")
            ax.grid(True, ls="--", alpha=0.4)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.legend(frameon=False, loc="best")
            plt.tight_layout()
            st.pyplot(fig)

            st.markdown("#### Linderos y retiros")
            filas_l = [
                {"Lindero": f"L{i + 1} (P{i + 1}-P{(i + 1) % n_v + 1})",
                 "Longitud (m)": round(math.hypot(b[0] - a[0], b[1] - a[1]), 2),
                 "Retiro (m)": round(r, 2)}
                for i, ((a, b), r) in enumerate(zip(zip(pts_l, pts_l[1:] + pts_l[:1]), retiros))
            ]
            st.dataframe(pd.DataFrame(filas_l), use_container_width=True, hide_index=True)

            st.download_button(
                "📐 Descargar Plano del Lote (.dxf)",
                data=generar_dxf(pts_l, util_p, retiros, area_lote, area_util),
                file_name="lote_retiros.dxf",
                mime="application/dxf",
                type="primary",
                use_container_width=True
            )
            st.caption("Capas del DXF: LINDERO, AREA_UTIL (con achurado), COTAS, VERTICES y ROTULO.")

    panel_codigo(
        herramienta="Geometría con shapely (polígonos y recortes) y dibujo CAD con ezdxf.",
        logica="Cada lindero se desplaza hacia adentro su retiro y el lote se recorta con ese semiplano; el resultado es la zona útil. Luego se dibuja en capas y se exporta el .dxf.",
        snippet="lote = Polygon(pts)\nutil = lote.intersection(semiplano_lindero_i)  # uno por lindero\nmsp.add_lwpolyline(pts, close=True, dxfattribs={'layer': 'LINDERO'})\ndoc.write(buffer)"
    )
# endregion


# region 09_TOPOGRAFIA_SCIPY
elif modulo.startswith("09"):
    cabecera_modulo(
        "Topografía", "pandas + scipy + ezdxf",
        "Levantamiento topográfico X, Y, Z y exportación CAD",
        "Importa coordenadas de puntos topográficos, calcula el área y perímetro de la envolvente, desniveles y genera un plano DXF con puntos P1, P2, P3...",
        "Carga un archivo TXT o XLSX, verifica la tabla de coordenadas, revisa la planta o el modelo 3D y descarga el levantamiento en DXF."
    )

    ejemplo = pd.DataFrame({
        "Punto": ["P1", "P2", "P3", "P4", "P5", "P6"],
        "X (m)": [1.0, 10.0, 14.0, 8.0, 2.0, 7.0],
        "Y (m)": [1.0, 2.0, 9.0, 12.0, 8.0, 6.0],
        "Z (m)": [100.0, 100.8, 102.4, 103.1, 101.5, 101.9]
    })

    st.markdown("#### 1. Importar coordenadas")
    archivo = st.file_uploader(
        "Selecciona un archivo TXT o Excel (.xlsx)",
        type=["txt", "xlsx", "csv"], key="archivo_topografia"
    )
    base, clave = ejemplo.copy(), "tabla_topografia_ejemplo"
    if archivo is not None:
        try:
            leidos, omitidas = leer_puntos(archivo.name, archivo.getvalue())
            if len(leidos) == 0:
                st.error("No se encontraron filas válidas. Verifica que el archivo tenga X, Y y Z.")
            else:
                base, clave = leidos, f"topografia_{archivo.file_id}"
                st.success(f"Se importaron {len(leidos)} puntos correctamente.")
                if omitidas:
                    st.warning(f"Se omitieron {omitidas} filas (encabezados o datos incompletos).")
        except Exception as e:
            st.error(f"No se pudo leer el archivo: {e}")

    st.caption("Formatos admitidos: Punto;X;Y;Z (decimal con coma) o Punto,X,Y,Z / X,Y,Z (decimal con punto). En Excel utiliza las columnas Punto, X, Y y Z.")
    tabla = st.data_editor(
        base, num_rows="dynamic", use_container_width=True, hide_index=True,
        key=clave, column_config={
            "Punto": st.column_config.TextColumn("Punto"),
            "X (m)": st.column_config.NumberColumn("X (m)", format="%.3f"),
            "Y (m)": st.column_config.NumberColumn("Y (m)", format="%.3f"),
            "Z (m)": st.column_config.NumberColumn("Z (m)", format="%.3f")
        }
    )
    tabla = tabla.dropna(subset=["X (m)", "Y (m)", "Z (m)"]).copy().reset_index(drop=True)
    tabla["Punto"] = [
        str(v).strip() if pd.notna(v) and str(v).strip() else f"P{i+1}"
        for i, v in enumerate(tabla["Punto"])
    ]

    d1, d2 = st.columns(2)
    plantilla_xlsx = io.BytesIO()
    ejemplo.to_excel(plantilla_xlsx, index=False)
    d1.download_button("📗 Descargar plantilla XLSX", plantilla_xlsx.getvalue(),
                       "plantilla_puntos_topograficos.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       use_container_width=True)
    plantilla_txt = "Punto;X;Y;Z\n" + "\n".join(
        f"{r.Punto};{r['X (m)']:.3f};{r['Y (m)']:.3f};{r['Z (m)']:.3f}"
        for _, r in ejemplo.iterrows()
    )
    d2.download_button("📄 Descargar plantilla TXT", plantilla_txt,
                       "plantilla_puntos_topograficos.txt",
                       mime="text/plain", use_container_width=True)

    st.divider()
    st.markdown("#### 2. Procesamiento y plano")
    pts = tabla[["X (m)", "Y (m)", "Z (m)"]].to_numpy(dtype=float)
    hull = None
    if len(pts) >= 3:
        try:
            hull = ConvexHull(pts[:, :2])
        except Exception:
            st.warning("No se pudo calcular el área: revisa que existan al menos tres puntos distintos y no alineados.")
    else:
        st.warning("Se necesitan al menos tres puntos para calcular un área.")

    if hull is not None:
        borde = np.append(hull.vertices, hull.vertices[0])
        area_planta = float(hull.volume)
        perimetro = float(hull.area)
        desnivel = float(np.ptp(pts[:, 2]))

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Área envolvente", f"{area_planta:.2f} m²")
        m2.metric("Perímetro", f"{perimetro:.2f} m")
        m3.metric("Desnivel máximo", f"{desnivel:.2f} m")
        m4.metric("Puntos cargados", len(tabla))

        tab_planta, tab_3d, tab_datos = st.tabs(["🗺️ Plano en planta", "⛰️ Superficie 3D", "📋 Coordenadas"])
        with tab_planta:
            fig, ax = plt.subplots(figsize=(8.5, 5.5))
            ax.fill(pts[borde, 0], pts[borde, 1], color="#D6EAF8", alpha=0.55)
            ax.plot(pts[borde, 0], pts[borde, 1], color="#1F618D", lw=2, label="Envolvente")
            ax.scatter(pts[:, 0], pts[:, 1], color="#C0392B", s=55, zorder=3)
            for nombre, (px, py, pz) in zip(tabla["Punto"], pts):
                ax.annotate(f"{nombre}\nZ={pz:.2f}", (px, py),
                            xytext=(6, 7), textcoords="offset points",
                            fontsize=8, fontweight="bold")
            ax.set_aspect("equal", adjustable="datalim")
            ax.set_xlabel("Este / X (m)")
            ax.set_ylabel("Norte / Y (m)")
            ax.grid(True, linestyle="--", alpha=0.4)
            ax.legend()
            ax.set_title("Levantamiento topográfico - Vista en planta")
            plt.tight_layout()
            st.pyplot(fig)

        with tab_3d:
            f3d = go.Figure([
                go.Scatter3d(
                    x=pts[:, 0], y=pts[:, 1], z=pts[:, 2],
                    mode="markers+text", text=tabla["Punto"],
                    textposition="top center", name="Puntos",
                    marker=dict(size=5, color=pts[:, 2], colorscale="Earth",
                                colorbar=dict(title="Cota Z"))
                ),
                go.Mesh3d(
                    x=pts[:, 0], y=pts[:, 1], z=pts[:, 2],
                    i=Delaunay(pts[:, :2]).simplices[:, 0],
                    j=Delaunay(pts[:, :2]).simplices[:, 1],
                    k=Delaunay(pts[:, :2]).simplices[:, 2],
                    opacity=0.30, color="#85C1E9", name="Superficie"
                )
            ])
            f3d.update_layout(
                height=500, margin=dict(l=0, r=0, t=15, b=0),
                scene=dict(xaxis_title="X (m)", yaxis_title="Y (m)",
                           zaxis_title="Z (m)", aspectmode="data")
            )
            st.plotly_chart(f3d, use_container_width=True)

        with tab_datos:
            st.dataframe(tabla, use_container_width=True, hide_index=True)

        # Crear DXF con puntos, cotas Z, etiquetas, polígono envolvente y cuadro de datos
        dxf_topo = ezdxf.new("R2010")
        dxf_topo.units = ezdxf.units.M
        capas = [
            ("PUNTOS", 1), ("ETIQUETAS", 2), ("ENVOLVENTE", 5),
            ("COTAS_Z", 3), ("ROTULO", 7)
        ]
        for nombre_capa, color in capas:
            if nombre_capa not in dxf_topo.layers:
                dxf_topo.layers.new(nombre_capa, dxfattribs={"color": color})
        ms_topo = dxf_topo.modelspace()
        xmin, ymin = np.min(pts[:, 0]), np.min(pts[:, 1])
        xmax, ymax = np.max(pts[:, 0]), np.max(pts[:, 1])
        extension = max(xmax-xmin, ymax-ymin, 1.0)
        h = extension / 65.0

        for nombre, (px, py, pz) in zip(tabla["Punto"], pts):
            ms_topo.add_circle((float(px), float(py)), radius=h*0.18,
                               dxfattribs={"layer": "PUNTOS"})
            ms_topo.add_point((float(px), float(py), float(pz)),
                              dxfattribs={"layer": "PUNTOS"})
            ms_topo.add_text(
                str(nombre), height=h*0.85,
                dxfattribs={"layer": "ETIQUETAS"}
            ).set_placement((float(px)+h*0.25, float(py)+h*0.35))
            ms_topo.add_text(
                f"Z={pz:.3f}", height=h*0.65,
                dxfattribs={"layer": "COTAS_Z"}
            ).set_placement((float(px)+h*0.25, float(py)-h*0.75))

        contorno = [(float(pts[i, 0]), float(pts[i, 1])) for i in hull.vertices]
        ms_topo.add_lwpolyline(contorno, close=True,
                               dxfattribs={"layer": "ENVOLVENTE", "lineweight": 35})
        ms_topo.add_text(
            f"LEVANTAMIENTO - AREA: {area_planta:.2f} m2",
            height=h*1.2, dxfattribs={"layer": "ROTULO"}
        ).set_placement((xmin, ymax + h*2.5))
        ms_topo.add_text(
            f"PERIMETRO: {perimetro:.2f} m | DESNIVEL: {desnivel:.2f} m",
            height=h*0.9, dxfattribs={"layer": "ROTULO"}
        ).set_placement((xmin, ymax + h*1.1))

        buffer_dxf = io.StringIO()
        dxf_topo.write(buffer_dxf)
        st.download_button(
            "📐 Descargar levantamiento topográfico (.DXF)",
            data=buffer_dxf.getvalue().encode("utf-8"),
            file_name="levantamiento_topografico_P1_Pn.dxf",
            mime="application/dxf",
            type="primary",
            use_container_width=True
        )
        st.caption("El DXF incluye puntos, etiquetas P1...Pn, cotas Z y envolvente. Capas: PUNTOS, ETIQUETAS, COTAS_Z, ENVOLVENTE y ROTULO.")

    panel_codigo(
        herramienta="pandas para importar tablas, scipy.spatial.ConvexHull para el área envolvente y ezdxf para exportar a CAD.",
        logica="Las coordenadas X e Y se utilizan para el cálculo en planta; Z permite identificar cotas y desniveles. El DXF conserva cada tipo de entidad en una capa independiente.",
        snippet="hull = ConvexHull(pts[:, :2])\narea = hull.volume\nperimetro = hull.area\ndoc = ezdxf.new('R2010')\nms.add_point((x, y, z))"
    )
# endregion


# region 10_TOPOGRAFIA_PLOTLY
elif modulo.startswith("10"):
    cabecera_modulo(
        "Topografía", "plotly + ezdxf", "Terreno 3D, curvas de nivel y corte y relleno",
        "Construye el terreno a partir de puntos levantados y calcula cuánta tierra hay que cortar o rellenar para nivelarlo.",
        "Sube tus puntos (Punto, X, Y, Z) en TXT o Excel. Luego elige la cota de la plataforma."
    )

    @st.cache_data
    def terreno_ejemplo():
        rng = np.random.default_rng(7)
        gx, gy = np.meshgrid(np.linspace(0, 60, 9), np.linspace(0, 45, 7))
        x = gx.ravel() + rng.uniform(-2, 2, gx.size)
        y = gy.ravel() + rng.uniform(-2, 2, gy.size)
        z = 2540 + 0.07 * x + 3.2 * np.exp(-((x - 18) ** 2 + (y - 30) ** 2) / 180) \
            - 2.4 * np.exp(-((x - 45) ** 2 + (y - 12) ** 2) / 140) + rng.normal(0, 0.12, x.size)
        return pd.DataFrame({"Punto": [f"P{i + 1}" for i in range(x.size)], "X (m)": x.round(2),
                             "Y (m)": y.round(2), "Z (m)": z.round(2)})

    c1, c2 = st.columns([2, 1], vertical_alignment="bottom")
    archivo = c1.file_uploader("📂 Sube tu levantamiento (TXT, CSV o Excel):", type=["txt", "csv", "xlsx"], key="archivo_3d")
    c2.download_button("📄 Descargar TXT de ejemplo", terreno_ejemplo().to_csv(index=False, sep=";"),
                       "terreno_ejemplo.txt", use_container_width=True)
    base = terreno_ejemplo()
    if archivo is not None:
        try:
            leidos, omitidas = leer_puntos(archivo.name, archivo.getvalue())
            if len(leidos) >= 3:
                base = leidos
                st.success(f"{len(leidos)} puntos cargados (filas omitidas: {omitidas}).")
            else:
                st.error("El archivo necesita al menos 3 puntos con X, Y, Z. Se muestra el ejemplo.")
        except Exception as e:
            st.error(f"No se pudo leer el archivo: {e}")
    else:
        st.caption("Estás viendo un terreno de ejemplo.")

    pts = base[["X (m)", "Y (m)", "Z (m)"]].to_numpy(dtype=float)
    pts = pts[np.unique(pts[:, :2], axis=0, return_index=True)[1]]
    try:
        tri = mtri.Triangulation(pts[:, 0] - pts[:, 0].min(), pts[:, 1] - pts[:, 1].min())
    except Exception:
        tri = None
        st.warning("Los puntos están alineados: no forman un terreno.")

    if tri is not None:
        x0, y0 = pts[:, 0].min(), pts[:, 1].min()
        x, y, z = tri.x, tri.y, pts[:, 2]
        interp = mtri.LinearTriInterpolator(tri, z)
        n = 160
        dx, dy = x.max() / n, y.max() / n
        gx, gy = np.meshgrid((np.arange(n) + 0.5) * dx, (np.arange(n) + 0.5) * dy)
        Z = np.ma.filled(interp(gx, gy), np.nan)
        dentro = ~np.isnan(Z)
        area = dentro.sum() * dx * dy
        zmin, zmax = float(z.min()), float(z.max())
        media = float(np.nanmean(Z))

        st.markdown("#### 🚜 Nivelación del terreno")
        a1, a2, a3 = st.columns([2, 1, 1])
        cota = a1.slider("Cota de la plataforma (m):", round(zmin - 0.5, 2), round(zmax + 0.5, 2), round(media, 2), 0.05)
        vista = a2.radio("Colorear como:", ["Terreno", "Corte y relleno"])
        exag = a3.slider("Exagerar relieve:", 1.0, 5.0, 2.0, 0.5)
        corte = float(np.nansum(np.clip(Z - cota, 0, None)) * dx * dy)
        relleno = float(np.nansum(np.clip(cota - Z, 0, None)) * dx * dy)

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Área del terreno", f"{area:,.0f} m²")
        m2.metric("Desnivel", f"{zmax - zmin:.2f} m")
        m3.metric("🔴 Corte", f"{corte:,.0f} m³")
        m4.metric("🔵 Relleno", f"{relleno:,.0f} m³")
        st.caption(f"Cota que equilibra corte y relleno: aproximadamente {media:.2f} m. Volúmenes aproximados, sin esponjamiento ni taludes.")

        paso = max(round((zmax - zmin) / 12, 2), 0.05)
        niveles = np.arange(math.floor(zmin / paso) * paso, zmax + paso, paso)
        niveles = niveles[(niveles > zmin) & (niveles < zmax)]
        t3d, tcurvas, tperfil = st.tabs(["⛰️ Terreno 3D", "🗺️ Curvas de nivel", "📏 Perfil"])

        with t3d:
            if vista == "Terreno":
                color = dict(surfacecolor=Z, cmin=zmin, cmax=zmax, colorbar=dict(title="Cota (m)"),
                             colorscale=[[0, "#2E6B30"], [0.35, "#7FA650"], [0.6, "#C9B26B"],
                                         [0.82, "#8C6239"], [1, "#E8E1D5"]])
            else:
                lim = max(float(np.nanmax(np.abs(Z - cota))), 0.1)
                color = dict(surfacecolor=Z - cota, cmin=-lim, cmax=lim, colorbar=dict(title="Dif. (m)"),
                             colorscale=[[0, "#1D4ED8"], [0.5, "#F1F5F9"], [1, "#B91C1C"]])
            f3d = go.Figure([
                go.Surface(x=gx, y=gy, z=Z, **color,
                           contours=dict(z=dict(show=len(niveles) > 0, start=float(niveles[0]) if len(niveles) else zmin,
                                                end=zmax, size=paso, color="#3F2E1E", width=2)),
                           lighting=dict(ambient=0.55, diffuse=0.85, roughness=0.9, specular=0.08),
                           lightposition=dict(x=1000, y=-800, z=2000)),
                go.Surface(x=gx, y=gy, z=np.where(dentro, cota, np.nan), opacity=0.35, showscale=False,
                           colorscale=[[0, "#38BDF8"], [1, "#38BDF8"]]),
                go.Scatter3d(x=x, y=y, z=z + 0.05, mode="markers", marker=dict(size=3, color="#111827"),
                             text=base["Punto"].head(len(x)), hovertemplate="Z=%{z:.2f}<extra></extra>")
            ])
            lado = max(x.max(), y.max())
            f3d.update_layout(height=600, margin=dict(l=0, r=0, t=10, b=0), showlegend=False,
                              scene=dict(aspectmode="manual",
                                         aspectratio=dict(x=x.max() / lado, y=y.max() / lado,
                                                          z=max((zmax - zmin) * exag / lado, 0.08)),
                                         xaxis_title="X (m)", yaxis_title="Y (m)", zaxis_title="Cota (m)",
                                         camera=dict(eye=dict(x=-1.25, y=-1.35, z=0.95))))
            st.plotly_chart(f3d, use_container_width=True)
            st.caption("Arrastra para girar y usa la rueda para acercar. El plano celeste es la plataforma.")

        fig, ax = plt.subplots(figsize=(9, 6))
        relieve = ax.tricontourf(tri, z, levels=14, cmap="gist_earth")
        curvas = ax.tricontour(tri, z, levels=niveles, colors="black", linewidths=0.7) if len(niveles) else None
        if curvas is not None:
            ax.clabel(curvas, fmt="%.2f", fontsize=7)
        ax.scatter(x, y, s=14, color="#DC2626")
        for i, (px, py) in enumerate(zip(x, y)):
            ax.annotate(str(i + 1), (px, py), fontsize=6.5, xytext=(2, 2), textcoords="offset points")
        ax.set_aspect("equal")
        fig.colorbar(relieve, ax=ax, label="Cota (m)", shrink=0.8)
        plt.tight_layout()
        with tcurvas:
            st.pyplot(fig)

        with tperfil:
            p1, p2 = st.columns(2)
            etiquetas = [f"Punto {i + 1}" for i in range(len(x))]
            suma = x + y
            i_a = p1.selectbox("Desde:", range(len(x)), index=int(np.argmin(suma)), format_func=etiquetas.__getitem__)
            i_b = p2.selectbox("Hasta:", range(len(x)), index=int(np.argmax(suma)), format_func=etiquetas.__getitem__)
            t = np.linspace(0, 1, 200)
            zp = np.ma.filled(interp(x[i_a] + t * (x[i_b] - x[i_a]), y[i_a] + t * (y[i_b] - y[i_a])), np.nan)
            dist = t * math.hypot(x[i_b] - x[i_a], y[i_b] - y[i_a])
            figp, axp = plt.subplots(figsize=(9, 3.6))
            axp.fill_between(dist, zp, zmin - 1, color="#C9A26B", alpha=0.6, label="Terreno")
            axp.fill_between(dist, zp, cota, where=zp > cota, color="#DC2626", alpha=0.55, label="Corte")
            axp.fill_between(dist, zp, cota, where=zp < cota, color="#2563EB", alpha=0.45, label="Relleno")
            axp.plot(dist, zp, color="#5C4326", lw=2)
            axp.axhline(cota, color="#0F172A", ls="--", label=f"Plataforma {cota:.2f}")
            axp.set_ylim(zmin - 1, max(zmax, cota) + 0.8)
            axp.set_xlabel("Distancia (m)")
            axp.set_ylabel("Cota (m)")
            axp.ticklabel_format(useOffset=False, axis="y")
            axp.legend(ncol=4, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 1.14))
            plt.tight_layout()
            st.pyplot(figp)

        doc = ezdxf.new("R2010")
        doc.units = ezdxf.units.M
        msp = doc.modelspace()
        for capa, col in [("TERRENO", 8), ("CURVAS", 30), ("PUNTOS", 1), ("TEXTOS", 2)]:
            doc.layers.add(capa, color=col)
        for cara in tri.triangles:
            v = [(float(x[k] + x0), float(y[k] + y0), float(z[k])) for k in cara]
            msp.add_3dface(v + [v[-1]], dxfattribs={"layer": "TERRENO"})
        if curvas is not None:
            for nivel, tramos in zip(curvas.levels, curvas.allsegs):
                for tramo in tramos:
                    if len(tramo) > 1:
                        msp.add_lwpolyline([(float(a + x0), float(b + y0)) for a, b in tramo],
                                           dxfattribs={"layer": "CURVAS", "elevation": float(nivel)})
        alto = max(max(x.max(), y.max()) / 90, 0.15)
        for i, (px, py, pz) in enumerate(zip(x, y, z)):
            punto = (float(px + x0), float(py + y0), float(pz))
            msp.add_point(punto, dxfattribs={"layer": "PUNTOS"})
            msp.add_text(f"{i + 1} ({pz:.2f})", height=alto, dxfattribs={"layer": "TEXTOS"}).set_placement(punto)
        salida = io.StringIO()
        doc.write(salida)
        st.download_button("📐 Descargar terreno y curvas en DXF", salida.getvalue().encode("utf-8"),
                           "terreno_3d.dxf", mime="application/dxf", type="primary", use_container_width=True)
        plt.close("all")

    panel_codigo(
        herramienta="plotly para el terreno 3D, matplotlib para curvas de nivel y ezdxf para exportar.",
        logica="Une los puntos en triángulos, interpola las cotas en una malla y suma por celdas la diferencia con la plataforma.",
        snippet="tri = mtri.Triangulation(x, y)\nZ = mtri.LinearTriInterpolator(tri, z)(gx, gy)\ncorte = np.nansum(np.clip(Z - cota, 0, None)) * dx * dy"
    )
# endregion


# region 11_PROGRAMACION_SQLITE3
elif modulo.startswith("11"):
    cabecera_modulo(
        "Programación", "sqlite3", "Genera código y guarda tus programas",
        "Crea código listo para Python, SMath Studio, Excel o MATLAB, y lleva un registro de tus programas en una base de datos.",
        "Elige un cálculo, escribe tus datos y descarga el código. Puedes guardarlo en tu lista."
    )

    conn = sqlite3.connect("practica_programacion.db")
    cur = conn.cursor()
    cur.execute("CREATE TABLE IF NOT EXISTS scripts (id INTEGER PRIMARY KEY AUTOINCREMENT, nombre TEXT, lineas INTEGER)")
    columnas_db = [c[1] for c in cur.execute("PRAGMA table_info(scripts)")]
    for columna in ["materia", "descripcion", "fecha"]:
        if columna not in columnas_db:
            cur.execute(f"ALTER TABLE scripts ADD COLUMN {columna} TEXT")
    conn.commit()

    tab_gen, tab_reg = st.tabs(["⚙️ Crear código para un cálculo", "📚 Mis programas guardados"])
    with tab_gen:
        g1, g2 = st.columns([1, 1.5], gap="large")
        with g1:
            st.markdown("#### 1. ¿Qué quieres calcular?")
            categoria = st.selectbox("Tema:", list(CATEGORIAS))
            titulo_c = st.selectbox("Cálculo:", CATEGORIAS[categoria])
            entradas, resultados = CALCULOS[titulo_c]
            valores = {v: st.number_input(t, value=d, min_value=0.0001, format="%.3f", key=f"{titulo_c}{v}")
                       for v, t, d in entradas}
        with g2:
            st.markdown("#### 2. Resultado")
            calculados = dict(valores)
            columnas_r = st.columns(len(resultados))
            for col, (v, t, f, u) in zip(columnas_r, resultados):
                calculados[v] = evaluar(f, calculados)
                col.metric(t, f"{calculados[v]:,.4f} {u}" if calculados[v] < 1 else f"{calculados[v]:,.2f} {u}")
            st.markdown("#### 3. Tu código")
            programa = st.radio("¿Para qué programa?", ["Python", "SMath Studio", "Excel", "MATLAB / Octave"], horizontal=True)
            nombre_base = re.sub(r"\W+", "_", titulo_c).strip("_").lower()
            datos_c = (titulo_c[2:].strip(), entradas, resultados, valores)
            if programa == "Excel":
                codigo, archivo_c, contenido = None, f"{nombre_base}.xlsx", excel_con_formulas(*datos_c)
                st.info("El Excel lleva las fórmulas: si cambias un dato, se recalcula solo.")
            elif programa == "SMath Studio":
                codigo, archivo_c = codigo_smath(*datos_c), f"{nombre_base}.sm"
                contenido = codigo.encode("utf-8")
                st.caption("Descarga la hoja .sm y ábrela en SMath. También puedes escribirlo a mano así:")
                st.code("\n".join([f"{v} := {valores[v]:g}" for v, _, _ in entradas]
                                  + [f"{v} := {f}" for v, _, f, _ in resultados]
                                  + [f"{v} =" for v, _, _, _ in resultados]), language="text")
                st.caption("Al escribir «=» al final, SMath muestra el valor.")
            else:
                es_py = programa == "Python"
                codigo = (codigo_python if es_py else codigo_matlab)(*datos_c)
                archivo_c, contenido = f"{nombre_base}.{'py' if es_py else 'm'}", codigo.encode("utf-8")
                st.code(codigo, language="python" if es_py else "matlab")
            st.markdown("**✅ Al final te debe salir:**")
            st.code("\n".join(f"{v} = {calculados[v]:.6g} {u}    ({t})" for v, t, _, u in resultados), language="text")
            d1, d2 = st.columns(2)
            d1.download_button(f"⬇️ Descargar {archivo_c.split('.')[-1].upper()}", contenido, archivo_c,
                               type="primary", use_container_width=True)
            if d2.button("💾 Guardar en mis programas", use_container_width=True):
                cur.execute("INSERT INTO scripts (nombre, lineas, materia, descripcion, fecha) VALUES (?, ?, ?, ?, date('now', 'localtime'))",
                            (archivo_c, len((codigo or "").splitlines()) or len(entradas) + len(resultados) + 1,
                             "Programación", datos_c[0]))
                conn.commit()
                st.success("Guardado. Míralo en la pestaña «Mis programas guardados».")
    with tab_reg:
        col_in, col_out = st.columns([1, 1.6], gap="large")
        with col_in:
            st.markdown("#### ✍️ Nuevo programa")
            with st.form("form_prog"):
                nom = st.text_input("¿Cómo se llama?", "calculo_areas.py")
                mat = st.selectbox("¿Para qué materia es?", [m for m in materias if m != TODAS])
                des = st.text_input("¿Qué hace?", "Calcula el área de un terreno")
                ln = st.number_input("¿Cuántas líneas de código tiene?", min_value=1, value=85, step=5)
                if st.form_submit_button("💾 Guardar", type="primary", use_container_width=True):
                    if nom.strip():
                        cur.execute(
                            "INSERT INTO scripts (nombre, lineas, materia, descripcion, fecha) VALUES (?, ?, ?, ?, date('now', 'localtime'))",
                            (nom.strip(), int(ln), mat, des.strip())
                        )
                        conn.commit()
                        st.success(f"Guardado: {nom.strip()}")
                    else:
                        st.error("Escribe el nombre del programa.")

        df_s = pd.read_sql_query("SELECT id, nombre, materia, descripcion, lineas, fecha FROM scripts ORDER BY id DESC", conn)
        df_s[["materia", "descripcion", "fecha"]] = df_s[["materia", "descripcion", "fecha"]].fillna("—")

        with col_out:
            st.markdown("#### 📚 Mis programas guardados")
            if df_s.empty:
                st.info("📭 Todavía no hay programas. Llena el formulario y presiona **Guardar**.")
            else:
                k1, k2, k3 = st.columns(3)
                k1.metric("Programas", len(df_s))
                k2.metric("Líneas en total", int(df_s["lineas"].sum()))
                k3.metric("Promedio de líneas", f"{df_s['lineas'].mean():.0f}")
                buscar = st.text_input("🔎 Buscar por nombre, materia o descripción:")
                vista = df_s
                if buscar:
                    texto = df_s[["nombre", "materia", "descripcion"]].fillna("").agg(" ".join, axis=1)
                    vista = df_s[texto.str.contains(buscar, case=False, regex=False)]
                st.dataframe(
                    vista, use_container_width=True, hide_index=True,
                    column_order=["nombre", "lineas", "materia", "descripcion", "fecha"],
                    column_config={
                        "id": st.column_config.NumberColumn("N.º", width="small"),
                        "nombre": "📄 Programa", "materia": "🎓 Materia", "descripcion": "📝 Qué hace",
                        "lineas": st.column_config.ProgressColumn(
                            "📏 Líneas", format="%d", min_value=0, max_value=int(df_s["lineas"].max())),
                        "fecha": "📅 Fecha"
                    }
                )

        if not df_s.empty:
            st.markdown("#### 📊 Líneas de código por programa")
            ultimos = df_s.head(10).iloc[::-1]
            fig, ax = plt.subplots(figsize=(9, 0.45 * len(ultimos) + 1))
            barras = ax.barh([f"{r.id}. {r.nombre}" for r in ultimos.itertuples()], ultimos["lineas"], color="#3B82F6")
            ax.bar_label(barras, padding=4)
            ax.set_xlabel("Líneas de código (últimos 10 programas)")
            ax.margins(x=0.1)
            plt.tight_layout()
            st.pyplot(fig)

            d1, d2, d3 = st.columns([2, 1, 1], vertical_alignment="bottom")
            borrar = d1.selectbox("Eliminar un programa:", df_s["id"].tolist(),
                                  format_func=lambda i: f"{i}. {df_s.loc[df_s['id'] == i, 'nombre'].iloc[0]}")
            if d2.button("🗑️ Eliminar", use_container_width=True):
                cur.execute("DELETE FROM scripts WHERE id = ?", (int(borrar),))
                conn.commit()
                st.rerun()
            d3.download_button("📥 Lista en CSV", df_s.to_csv(index=False).encode("utf-8-sig"),
                               "mis_programas.csv", mime="text/csv", use_container_width=True)
    conn.close()

    panel_codigo(
        herramienta="Base de datos SQL incluida en Python (sqlite3).",
        logica="Crea una tabla, guarda cada programa con parámetros '?' y lee la lista con pandas.",
        snippet="cur.execute('INSERT INTO scripts (nombre, lineas) VALUES (?, ?)', (nom, ln))\nconn.commit()"
    )
# endregion


# region 12_PROGRAMACION_OPENPYXL
elif modulo.startswith("12"):
    cabecera_modulo(
        "Programación", "openpyxl", "Registro de actividades y cálculo automático de costos",
        "Registra actividades, horas trabajadas y costo por hora. El programa calcula cuánto cuesta cada actividad y el total.",
        "Modifica la tabla y descarga una hoja de Excel con los cálculos listos."
    )

    st.info(
        "¿Cómo funciona? Escribe cada actividad, indica cuántas horas tomó y cuánto cuesta una hora. "
        "El sistema multiplica esos dos valores para obtener el costo de cada actividad."
    )

    col_in, col_out = st.columns([1.4, 1], gap="large")

    with col_in:
        st.markdown("#### 1. Ingresa o modifica los datos")
        st.caption("Puedes cambiar los nombres y valores, agregar nuevas filas o eliminar las que no necesites.")

        df_ex = pd.DataFrame({
            "Actividad": ["Levantamiento de información", "Dibujo de planos", "Revisión del trabajo"],
            "Horas trabajadas": [6, 10, 4],
            "Costo por hora ($)": [15.0, 15.0, 12.0]
        })

        ed_ex = st.data_editor(
            df_ex,
            num_rows="dynamic",
            use_container_width=True,
            hide_index=True,
            column_config={
                "Actividad": st.column_config.TextColumn(
                    "Actividad", help="Nombre del trabajo realizado."
                ),
                "Horas trabajadas": st.column_config.NumberColumn(
                    "Horas trabajadas", min_value=0.0, step=1.0,
                    help="Cantidad de horas utilizadas."
                ),
                "Costo por hora ($)": st.column_config.NumberColumn(
                    "Costo por hora ($)", min_value=0.0, step=0.5, format="$%.2f",
                    help="Valor que se paga por cada hora."
                )
            }
        )

    # Comprobar los datos antes de crear el archivo.
    ed_ex = ed_ex.dropna(how="all").copy()
    if not ed_ex.empty:
        ed_ex["Actividad"] = ed_ex["Actividad"].fillna("").astype(str).str.strip()
        ed_ex["Horas trabajadas"] = pd.to_numeric(ed_ex["Horas trabajadas"], errors="coerce")
        ed_ex["Costo por hora ($)"] = pd.to_numeric(ed_ex["Costo por hora ($)"], errors="coerce")

    datos_validos = (
        not ed_ex.empty
        and ed_ex["Actividad"].ne("").all()
        and ed_ex["Horas trabajadas"].notna().all()
        and ed_ex["Costo por hora ($)"].notna().all()
        and (ed_ex["Horas trabajadas"] >= 0).all()
        and (ed_ex["Costo por hora ($)"] >= 0).all()
    )

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Costos de actividades"
    ws.append(["Actividad", "Horas trabajadas", "Costo por hora ($)", "Costo total ($)"])

    if datos_validos:
        for idx, fila in enumerate(ed_ex.itertuples(index=False), start=2):
            ws.append([
                str(fila[0]),
                float(fila[1]),
                float(fila[2]),
                f"=B{idx}*C{idx}"
            ])
        fila_total = len(ed_ex) + 1
        ws.append(["TOTAL", "", "", f"=SUM(D2:D{fila_total})"])

        # Mejorar la presentación del archivo Excel.
        ws.freeze_panes = "A2"
        ws.column_dimensions["A"].width = 34
        ws.column_dimensions["B"].width = 20
        ws.column_dimensions["C"].width = 22
        ws.column_dimensions["D"].width = 20
        for celda in ws[1]:
            celda.font = openpyxl.styles.Font(bold=True)
        for fila in ws.iter_rows(min_row=2, min_col=3, max_col=4):
            for celda in fila:
                celda.number_format = '$#,##0.00'

    buf_ex = io.BytesIO()
    wb.save(buf_ex)
    buf_ex.seek(0)

    with col_out:
        st.markdown("#### 2. Resultado del cálculo")
        if datos_validos:
            ed_ex["Costo total ($)"] = (
                ed_ex["Horas trabajadas"] * ed_ex["Costo por hora ($)"]
            )
            total_calc = float(ed_ex["Costo total ($)"].sum())
            st.metric("Costo total de todas las actividades", f"${total_calc:,.2f}")
            st.dataframe(
                ed_ex[["Actividad", "Costo total ($)"]],
                use_container_width=True,
                hide_index=True
            )
            st.download_button(
                "📥 Descargar hoja de Excel",
                data=buf_ex,
                file_name="costos_de_actividades.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary"
            )
        else:
            st.warning(
                "Completa al menos una actividad y verifica que las horas y el costo por hora "
                "sean números iguales o mayores que cero."
            )

    with st.expander("¿Qué operación realiza el programa?"):
        st.markdown(
            "**Costo de cada actividad:** horas trabajadas × costo por hora.\n\n"
            "**Costo total:** suma de los costos de todas las actividades.\n\n"
            "En el archivo Excel se guardan las fórmulas para que puedas cambiar los valores "
            "directamente en Excel y recalcularlos."
        )

    panel_codigo(
        herramienta="openpyxl permite crear y editar archivos de Excel desde Python.",
        logica="El programa registra los datos en una hoja de cálculo, multiplica las horas por el costo por hora y suma los resultados.",
        snippet="Costo de actividad = Horas trabajadas * Costo por hora\nTotal = SUMA de los costos de todas las actividades"
    )
# endregion


# region 13_LIDERAZGO_FPDF2
elif modulo.startswith("13"):
    cabecera_modulo(
        "Liderazgo", "fpdf2", "Acta de acuerdos y comunicación del equipo (PDF)",
        "Crea un documento formal con integrantes, roles, forma de comunicación, acuerdos y firmas.",
        "Completa las cuatro pestañas, revisa la vista previa y descarga el PDF."
    )

    col_in, col_out = st.columns([1.15, 1], gap="large")
    with col_in:
        t1, t4, t2, t3 = st.tabs(["1️⃣ Equipo", "2️⃣ Fechas y avance", "3️⃣ Comunicación", "4️⃣ Acuerdos"])
        with t1:
            proyecto = st.text_input("Nombre del proyecto:", "Proyecto de Ingeniería Civil")
            lider = st.text_input("Líder / Coordinador:", "Nombre del coordinador")
            objetivo_eq = st.text_area("Objetivo principal:", "Entregar el proyecto a tiempo y con calidad.")
            st.caption("Integrantes (agrega o borra filas):")
            equipo = st.data_editor(pd.DataFrame({
                "Nombre": ["Integrante 1", "Integrante 2", "Integrante 3"],
                "Rol": ["Coordinación", "Planos y topografía", "Cálculos e informe"],
                "Tarea": ["Organizar y revisar avances", "Levantar datos y dibujar", "Calcular y redactar"]
            }), num_rows="dynamic", use_container_width=True, hide_index=True)
        with t4:
            f1, f2 = st.columns(2)
            fecha_acta = f1.date_input("📝 Fecha del acta:", format="DD/MM/YYYY")
            fecha_entrega = f2.date_input("📦 Fecha de entrega final:", value=date.today() + timedelta(days=14), format="DD/MM/YYYY")
            faltan = (fecha_entrega - date.today()).days
            if faltan >= 0:
                st.info(f"⏳ Faltan **{faltan} días** para la entrega.")
            else:
                st.error(f"La entrega venció hace {-faltan} días.")
            st.caption("Cronograma: cambia las fechas y marca lo que ya esté listo.")
            crono = st.data_editor(pd.DataFrame({
                "Actividad": ["Recolectar datos", "Elaborar planos y cálculos", "Redactar informe", "Revisión final"],
                "Fecha": [date.today() + timedelta(days=d) for d in (3, 7, 11, 13)],
                "Responsable": ["Integrante 2", "Integrante 3", "Integrante 1", "Todos"],
                "Listo": [False, False, False, False]
            }), num_rows="dynamic", use_container_width=True, hide_index=True, column_order=["Listo", "Actividad", "Fecha", "Responsable"], column_config={
                "Fecha": st.column_config.DateColumn("Fecha", format="DD/MM/YYYY"),
                "Listo": st.column_config.CheckboxColumn("✅ Listo", default=False)})
            crono = crono.dropna(subset=["Actividad"])
            hechas = int(crono["Listo"].fillna(False).astype(bool).sum())
            avance = hechas / len(crono) if len(crono) else 0.0
            st.progress(avance, text=f"Avance: {hechas} de {len(crono)} actividades ({avance:.0%})")
        with t2:
            canales = st.multiselect("Canales de comunicación:",
                                     ["WhatsApp", "Telegram", "Microsoft Teams", "Discord", "Correo electrónico", "Llamada"],
                                     default=["WhatsApp"])
            otro = st.text_input("Otro canal (opcional):")
            video = st.selectbox("Videollamadas por:", ["Google Meet", "Zoom", "Microsoft Teams", "Discord", "No se harán"])
            archivos = st.text_input("Dónde se guardan los archivos:", "Carpeta compartida en Drive")
            reunion = st.text_input("Reuniones:", "Lunes y jueves, 18:00, 30 minutos")
            r1, r2 = st.columns(2)
            resp_urg = r1.selectbox("🔴 Respuesta si es urgente:", ["30 minutos", "1 hora", "2 horas", "4 horas"], index=1)
            resp_nor = r2.selectbox("🟢 Respuesta normal:", ["4 horas", "8 horas", "12 horas", "24 horas"], index=2)
            horario = st.text_input("Horario para escribir:", "De 07:00 a 21:00")
        with t3:
            texto_acuerdos = st.text_area(
                "Un acuerdo por línea:",
                "Cumplir las tareas en la fecha acordada.\nAvisar con anticipación si hay un problema.\n"
                "Escuchar y respetar las ideas de todos.\nRevisar el trabajo en equipo antes de entregarlo.",
                height=160
            )
            consecuencia = st.text_input("Si alguien no cumple:", "Se conversa en la reunión y se redistribuyen las tareas.")

    equipo = equipo.fillna("").astype(str)
    equipo = equipo[equipo["Nombre"].str.strip() != ""]
    acuerdos = [a.strip() for a in texto_acuerdos.splitlines() if a.strip()]
    comunicacion = [("Canales", ", ".join(canales + ([otro.strip()] if otro.strip() else [])) or "Por definir"),
                    ("Videollamadas", video), ("Archivos", archivos), ("Reuniones", reunion),
                    ("Respuesta urgente", f"Máximo {resp_urg}"), ("Respuesta normal", f"Máximo {resp_nor}"),
                    ("Horario", horario)]
    filas_crono = [[str(r.Actividad), r.Fecha.strftime("%d/%m/%Y") if pd.notna(r.Fecha) else "Sin fecha",
                    str(r.Responsable or ""), "Listo" if r.Listo == True else "Pendiente"]
                   for r in crono.itertuples()]

    def limpio(texto) -> str:
        """Las fuentes básicas del PDF no admiten emojis ni algunos símbolos."""
        cambios = {"“": '"', "”": '"', "‘": "'", "’": "'", "–": "-", "—": "-", "•": "-", "…": "..."}
        texto = "".join(cambios.get(c, c) for c in str(texto))
        return texto.encode("latin-1", "replace").decode("latin-1")

    def crear_acta() -> bytes:
        azul = (30, 58, 138)
        pdf = FPDF()
        pdf.set_auto_page_break(True, margin=18)
        pdf.add_page()
        pdf.set_fill_color(*azul)
        pdf.rect(0, 0, 210, 30, style="F")
        pdf.set_text_color(255, 255, 255)
        pdf.set_y(6)
        pdf.set_font("Helvetica", "B", 17)
        pdf.cell(0, 9, "ACTA DE ACUERDOS Y COMUNICACIÓN", align="C", new_x="LMARGIN", new_y="NEXT")
        pdf.set_font("Helvetica", "", 11)
        pdf.multi_cell(0, 6, limpio(f"{proyecto}  |  {fecha_acta:%d/%m/%Y}"), align="C", new_x="LMARGIN", new_y="NEXT")
        pdf.set_y(32)

        def seccion(titulo):
            if pdf.get_y() > 250:
                pdf.add_page()
            pdf.ln(3)
            pdf.set_fill_color(219, 234, 254)
            pdf.set_text_color(*azul)
            pdf.set_font("Helvetica", "B", 12)
            pdf.cell(0, 8, f"  {titulo}", fill=True, new_x="LMARGIN", new_y="NEXT")
            pdf.ln(2)
            pdf.set_text_color(30, 30, 30)
            pdf.set_font("Helvetica", "", 10)

        def parrafo(texto):
            pdf.multi_cell(0, 6, limpio(texto), new_x="LMARGIN", new_y="NEXT")

        def tabla(filas, anchos, encabezado=True):
            pdf.set_draw_color(180, 190, 205)
            pdf.set_fill_color(255, 255, 255)
            with pdf.table(col_widths=anchos, text_align="LEFT", line_height=5, padding=1.2,
                           first_row_as_headings=encabezado) as t:
                for fila in filas:
                    celdas = t.row()
                    for valor in fila:
                        celdas.cell(limpio(valor))

        seccion("1. Objetivo del equipo")
        parrafo(objetivo_eq)
        parrafo(f"Coordinador: {lider}")
        seccion("2. Integrantes y responsabilidades")
        tabla([["Nombre", "Rol", "Tarea principal"]] + equipo[["Nombre", "Rol", "Tarea"]].values.tolist(), (30, 30, 40))
        seccion("3. Fechas y cronograma")
        parrafo(f"Entrega final: {fecha_entrega:%d/%m/%Y}  |  Avance: {avance:.0%}")
        if filas_crono:
            tabla([["Actividad", "Fecha", "Responsable", "Estado"]] + filas_crono, (40, 20, 25, 15))
        seccion("4. Plan de comunicación")
        tabla(comunicacion, (32, 68), encabezado=False)
        seccion("5. Acuerdos del equipo")
        for n, acuerdo in enumerate(acuerdos, 1):
            parrafo(f"{n}. {acuerdo}")
        seccion("6. En caso de incumplimiento")
        parrafo(consecuencia)
        if pdf.get_y() + 14 + 17 * ((len(equipo) + 1) // 2) > 279:
            pdf.add_page()
        seccion("7. Firmas de compromiso")
        for n, nombre in enumerate(equipo["Nombre"]):
            if n % 2 == 0:
                if pdf.get_y() > 250:
                    pdf.add_page()
                y = pdf.get_y() + 13
            x = 18 if n % 2 == 0 else 115
            pdf.line(x, y, x + 75, y)
            pdf.set_xy(x, y + 1)
            pdf.cell(75, 6, limpio(nombre)[:40], align="C")
            pdf.set_xy(10, y + 7)
        return bytes(pdf.output())

    with col_out:
        st.markdown("#### 👀 Vista previa")
        e = html.escape
        filas_eq = "".join(
            f"<tr><td>{e(r.Nombre)}</td><td>{e(r.Rol)}</td><td>{e(r.Tarea)}</td></tr>" for r in equipo.itertuples())
        filas_com = "".join(f"<tr><th>{e(a)}</th><td>{e(b)}</td></tr>" for a, b in comunicacion)
        filas_cr = "".join("<tr>" + "".join(f"<td>{e(c)}</td>" for c in fila) + "</tr>" for fila in filas_crono)
        lista = "".join(f"<li>{e(a)}</li>" for a in acuerdos)
        st.markdown(
            f'<div class="acta"><div class="acta-top"><b>ACTA DE ACUERDOS Y COMUNICACIÓN</b><br>'
            f'{e(proyecto)} · {fecha_acta:%d/%m/%Y}</div><div class="acta-cuerpo">'
            f'<h5>🎯 Objetivo</h5><p>{e(objetivo_eq)}<br><b>Coordinador:</b> {e(lider)}</p>'
            f'<h5>👥 Equipo</h5><table><tr><th>Nombre</th><th>Rol</th><th>Tarea</th></tr>{filas_eq}</table>'
            f'<h5>📅 Fechas</h5><p><b>Entrega final:</b> {fecha_entrega:%d/%m/%Y} · <b>Avance:</b> {avance:.0%}</p>'
            f'<table><tr><th>Actividad</th><th>Fecha</th><th>Responsable</th><th>Estado</th></tr>{filas_cr}</table>'
            f'<h5>💬 Comunicación</h5><table>{filas_com}</table>'
            f'<h5>🤝 Acuerdos</h5><ol>{lista}</ol>'
            f'<h5>⚠️ Si alguien no cumple</h5><p>{e(consecuencia)}</p></div></div>',
            unsafe_allow_html=True
        )
        st.download_button("📄 Descargar acta en PDF", crear_acta(), "acta_de_equipo.pdf",
                           mime="application/pdf", type="primary", use_container_width=True)

    panel_codigo(
        herramienta="Generación de documentos PDF con fpdf2.",
        logica="Dibuja el encabezado de color, las secciones, las tablas y las líneas de firma, y exporta el PDF.",
        snippet="pdf = FPDF()\npdf.add_page()\nwith pdf.table() as tabla:\n    fila = tabla.row()\n    fila.cell('Integrante')"
    )
# endregion


# region 14_LIDERAZGO_STREAMLIT
elif modulo.startswith("14"):
    cabecera_modulo(
        "Liderazgo", "streamlit", "¿Qué hago primero? Ordena tus tareas",
        "Ayuda a decidir qué tarea atender primero según cuánto aporta y cuánto trabajo cuesta.",
        "Escribe tus tareas y califica cada una del 1 al 5. El orden se calcula solo."
    )

    st.markdown("#### 1. Escribe tus tareas")
    st.caption("**Importancia:** 1 = aporta poco, 5 = aporta mucho.  **Dificultad:** 1 = muy fácil, 5 = muy difícil.  "
               "**Urgente:** márcalo si vence pronto.")
    tareas = st.data_editor(
        pd.DataFrame({
            "Tarea": ["Entregar informe", "Dibujar planos", "Ordenar archivos", "Rehacer la portada varias veces"],
            "Importancia": [5, 5, 2, 1],
            "Dificultad": [2, 4, 1, 4],
            "Urgente": [True, False, False, False]
        }),
        num_rows="dynamic", use_container_width=True, hide_index=True,
        column_config={
            "Tarea": st.column_config.TextColumn("📝 Tarea", width="large"),
            "Importancia": st.column_config.NumberColumn("⭐ Importancia (1-5)", min_value=1, max_value=5, step=1),
            "Dificultad": st.column_config.NumberColumn("💪 Dificultad (1-5)", min_value=1, max_value=5, step=1),
            "Urgente": st.column_config.CheckboxColumn("⏰ Urgente", default=False)
        }
    )
    tareas = tareas.dropna(subset=["Tarea", "Importancia", "Dificultad"]).copy()
    tareas = tareas[tareas["Tarea"].astype(str).str.strip() != ""]

    GRUPOS = {
        "✅ Hazlo ya": ("Importante y fácil", "#16A34A"),
        "📅 Planifícalo": ("Importante pero difícil", "#2563EB"),
        "🕒 Si sobra tiempo": ("Poco importante y fácil", "#D97706"),
        "❌ Evítalo": ("Poco importante y difícil", "#DC2626"),
    }

    if tareas.empty:
        st.info("Agrega al menos una tarea en la tabla.")
    else:
        def grupo(fila):
            if fila["Importancia"] >= 3:
                return "✅ Hazlo ya" if fila["Dificultad"] <= 3 else "📅 Planifícalo"
            return "🕒 Si sobra tiempo" if fila["Dificultad"] <= 3 else "❌ Evítalo"

        tareas["Urgente"] = tareas["Urgente"].fillna(False).astype(bool)
        tareas["Puntos"] = tareas["Importancia"] * 2 - tareas["Dificultad"] + tareas["Urgente"] * 3
        tareas["Grupo"] = tareas.apply(grupo, axis=1)
        orden = tareas.sort_values("Puntos", ascending=False, kind="stable").reset_index(drop=True)

        primera = orden.iloc[0]
        st.success(f"### 👉 Empieza por: {primera['Tarea']}\n{GRUPOS[primera['Grupo']][0]}"
                   f"{' y además es urgente' if primera['Urgente'] else ''}.")

        col_in, col_out = st.columns([1, 1.15], gap="large")
        with col_in:
            st.markdown("#### 2. Tu orden de trabajo")
            for n, f in orden.iterrows():
                with st.container(border=True):
                    st.markdown(f"**{n + 1}. {f['Tarea']}** {'⏰' if f['Urgente'] else ''}")
                    st.markdown(f"<span style='color:{GRUPOS[f['Grupo']][1]};font-weight:700'>{f['Grupo']}</span>"
                                f" · {GRUPOS[f['Grupo']][0]}", unsafe_allow_html=True)
        with col_out:
            st.markdown("#### 3. Mapa de tareas")
            fig, ax = plt.subplots(figsize=(6, 5.4))
            for (x0, y0), nombre in zip([(0.5, 3), (3, 3), (0.5, 0.5), (3, 0.5)], GRUPOS):
                color = GRUPOS[nombre][1]
                ax.add_patch(plt.Rectangle((x0, y0), 2.5, 2.5, color=color, alpha=0.13))
                ax.text(x0 + 1.25, y0 + 2.3, nombre.split(" ", 1)[1].upper(), ha="center",
                        fontweight="bold", color=color)
            repetidas = {}
            for n, f in orden.iterrows():
                clave_p = (f["Dificultad"], f["Importancia"])
                k = repetidas.get(clave_p, 0)
                repetidas[clave_p] = k + 1
                px, py = f["Dificultad"] + 0.22 * k, f["Importancia"]
                ax.scatter(px, py, s=420, color=GRUPOS[f["Grupo"]][1], zorder=3)
                ax.text(px, py, str(n + 1), ha="center", va="center", color="white", fontweight="bold", zorder=4)
            ax.set_xlim(0.5, 5.8)
            ax.set_ylim(0.5, 5.5)
            ax.set_xlabel("Dificultad  (fácil → difícil)")
            ax.set_ylabel("Importancia  (poca → mucha)")
            plt.tight_layout()
            st.pyplot(fig)
            st.caption("El número de cada círculo es su puesto en la lista.")

    panel_codigo(
        herramienta="Tabla editable e indicadores con streamlit.",
        logica="Puntos = 2 × importancia − dificultad + 3 si es urgente. La tarea con más puntos va primero.",
        snippet="puntos = importancia * 2 - dificultad + (3 if urgente else 0)\norden = tareas.sort_values('Puntos', ascending=False)"
    )
# endregion


# region 15_ESTRUCTURAS_ANASTRUCT
elif modulo.startswith("15"):
    cabecera_modulo(
        "Análisis Estructural", "anastruct", "Vigas, puentes y pórticos",
        "Descubre cuánto peso llega a cada apoyo, dónde se dobla más la estructura y cuánto se hunde.",
        "Paso 1: elige la estructura. Paso 2: pon medidas y pesos. Paso 3: lee los resultados en palabras simples."
    )
    st.markdown("#### ¿Qué quieres analizar?")
    estructura = st.radio("Estructura", ["📏 Viga", "🏠 Balcón (voladizo)", "🌉 Puente", "🏗️ Pórtico"],
                          horizontal=True, label_visibility="collapsed")

    if not estructura.startswith("🏗️"):
        es_puente, es_balcon = estructura.startswith("🌉"), estructura.startswith("🏠")
        col_a, col_b, col_c = [c.container(border=True) for c in st.columns(3, gap="medium")]
        with col_a:
            st.markdown("**📐 Medidas**")
            if es_puente:
                n_tramos = st.slider("Número de tramos (espacios entre apoyos):", 1, 4, 2)
                luz = st.slider("Largo de cada tramo (m):", 5.0, 30.0, 12.0, 1.0)
            elif es_balcon:
                n_tramos, luz = 1, st.slider("Cuánto sobresale el balcón (m):", 0.5, 4.0, 1.5, 0.1)
            else:
                n_tramos, luz = 1, st.slider("Largo de la viga (m):", 2.0, 15.0, 6.0, 0.5)
        largo = n_tramos * luz

        TIPOS = {"🔺 Fijo (gira, no se mueve)": "fijo", "🛞 Móvil (rodillo)": "movil",
                 "🧱 Empotrado (no gira)": "empotrado", "✂️ Libre (sin apoyo)": "libre"}
        izq = "empotrado" if es_balcon else "fijo"
        der = "libre" if es_balcon else "movil"
        if not es_balcon:
            st.markdown("**🔩 Elige los apoyos**")
            a1, a2 = st.columns(2, gap="large")
            opciones_a = list(TIPOS)[:3] if es_puente else list(TIPOS)
            izq = TIPOS[a1.selectbox("Apoyo IZQUIERDO:", opciones_a, index=0, key=f"izq_{es_puente}")]
            der = TIPOS[a2.selectbox("Apoyo DERECHO:", opciones_a, index=1, key=f"der_{es_puente}")]
            if "libre" in (izq, der) and "empotrado" not in (izq, der):
                st.error("⚠️ Así la viga se cae. Si un extremo está **libre**, el otro debe ser **empotrado**.")
                st.stop()
            if es_puente:
                st.caption("Los apoyos del medio (pilas) son móviles.")
        voladizo = "libre" in (izq, der)

        with col_b:
            st.markdown("**⚖️ Pesos**")
            q = st.slider("Peso repartido en todo el largo (kN/m):", 0.0, 60.0, 20.0 if es_puente else 10.0, 1.0,
                          help="1 kN/m es aproximadamente 102 kg en cada metro.")
            toneladas = st.slider("Peso del camión (toneladas):" if es_puente else "Peso puntual (toneladas):",
                                  0.0, 40.0 if es_puente else 5.0, 20.0 if es_puente else 1.0, 0.5)
            posicion = st.slider("🚚 Mueve el camión (m):" if es_puente else "Posición del peso puntual (m):",
                                 0.0, float(largo), float(largo if es_balcon else round(luz / 2, 1)), 0.1,
                                 key=f"pos_{estructura}_{largo}")
        with col_c:
            st.markdown("**🧱 Sección de concreto**")
            ancho_s = st.number_input("Ancho (cm):", 10, 1500, 400 if es_puente else 25, 5, key=f"b_{es_puente}")
            alto_s = st.number_input("Altura o peralte (cm):", 10, 300, 90 if es_puente else 40, 5, key=f"h_{es_puente}")
            fc = st.selectbox("Resistencia del concreto f'c (kg/cm²):", [210, 240, 280, 350])
            propio = st.checkbox("Sumar el peso propio de la viga", value=False)

        b_m, h_m = ancho_s / 100, alto_s / 100
        E = 4700 * math.sqrt(fc * 0.0980665) * 1000                # kN/m²
        EI = E * b_m * h_m ** 3 / 12
        q_total = q + (24 * b_m * h_m if propio else 0.0)
        P = toneladas * 9.80665
        dibujo = [(0.0, izq), *[(k * luz, "movil") for k in range(1, n_tramos)], (largo, der)]
        apoyos = [(xa, t) for xa, t in dibujo if t != "libre"]
        calculo = list(apoyos)
        if all(t == "movil" for _, t in calculo):
            calculo[0] = (calculo[0][0], "fijo")   # solo hay cargas verticales: no cambia el resultado
            st.info("Con dos rodillos la viga podría rodar de lado. Con pesos verticales los resultados son los mismos.")

        x, M, V, f, reacciones = resolver_viga([luz] * n_tramos, calculo, q_total, [(posicion, P)], EI)

        # Dibujo realista
        from matplotlib.patches import Rectangle, Polygon as Figura, Circle
        e = largo / 30
        fig, ax = plt.subplots(figsize=(11, 4))
        if es_puente:
            ax.add_patch(Rectangle((-2 * e, -5.2 * e), largo + 4 * e, 1.6 * e, color="#7DD3FC", alpha=0.7))
        ax.add_patch(Rectangle((0, -0.5 * e), largo, e, fc="#9CA3AF", ec="#374151", lw=1.4, zorder=3))
        apoyo_num = 0
        for xa, tipo in dibujo:
            if tipo == "libre":
                ax.text(xa, -1.1 * e, "Extremo libre", ha="center", va="top", color="#64748B")
                continue
            R = reacciones[apoyo_num][1]
            apoyo_num += 1
            base_y = -0.5 * e
            if tipo == "empotrado":
                lado = -1.2 * e if xa < largo / 2 else 0.0
                ax.add_patch(Rectangle((xa + lado, -2.2 * e), 1.2 * e, 4.4 * e, fc="#D6D3D1", ec="#57534E",
                                       hatch="///", zorder=2))
                base_y = -2.2 * e
            else:
                ax.add_patch(Figura([(xa, -0.5 * e), (xa - 0.7 * e, -1.7 * e), (xa + 0.7 * e, -1.7 * e)],
                                    fc="#F59E0B", ec="#92400E", zorder=4))
                base_y = -1.7 * e
                if tipo == "movil":
                    for dxr in (-0.4, 0.4):
                        ax.add_patch(Circle((xa + dxr * e, -2.0 * e), 0.28 * e, fc="white", ec="#92400E", lw=1.5, zorder=4))
                    base_y = -2.3 * e
            if es_puente:
                ax.add_patch(Rectangle((xa - 0.5 * e, -4.4 * e), e, 4.4 * e + base_y, fc="#B8BCC2", ec="#4B5563"))
                ax.add_patch(Rectangle((xa - 0.9 * e, -4.8 * e), 1.8 * e, 0.4 * e, fc="#6B7280"))
                base_y = -4.8 * e
            ax.annotate("", xy=(xa, base_y - 0.1 * e), xytext=(xa, base_y - 1.8 * e),
                        arrowprops=dict(arrowstyle="-|>", color="#15803D", lw=2.5))
            ax.text(xa, base_y - 2.5 * e, f"Apoyo {apoyo_num}\n{R / 9.80665:.1f} t", ha="center", va="top",
                    color="#15803D", fontweight="bold")
        if q_total > 0:
            for xq in np.linspace(0, largo, 25):
                ax.annotate("", xy=(xq, 0.55 * e), xytext=(xq, 1.6 * e),
                            arrowprops=dict(arrowstyle="-|>", color="#2563EB", lw=1))
            ax.plot([0, largo], [1.6 * e, 1.6 * e], color="#2563EB")
            ax.text(largo * (0.72 if es_puente and posicion < largo / 2 else 0.02), 1.9 * e, f"Peso repartido: {q_total:.1f} kN/m", color="#1D4ED8", fontweight="bold")
        if P > 0:
            if es_puente:
                ax.add_patch(Rectangle((posicion - 1.7 * e, 2.6 * e), 2.3 * e, 1.5 * e, fc="#DC2626", zorder=4))
                ax.add_patch(Rectangle((posicion + 0.65 * e, 2.6 * e), 0.9 * e, 1.1 * e, fc="#FCA5A5", zorder=4))
                for dxr in (-1.2, 0.0, 1.1):
                    ax.add_patch(Circle((posicion + dxr * e, 2.55 * e), 0.33 * e, color="#111827", zorder=5))
                ax.text(posicion, 4.5 * e, f"Camión {toneladas:.1f} t", ha="center", color="#B91C1C", fontweight="bold")
                ax.annotate("", xy=(posicion, 0.55 * e), xytext=(posicion, 2.2 * e),
                            arrowprops=dict(arrowstyle="-|>", color="#DC2626", lw=3))
            else:
                ax.annotate(f"{toneladas:.1f} t", xy=(posicion, 0.55 * e), xytext=(posicion, 4 * e), ha="center",
                            color="#B91C1C", fontweight="bold", arrowprops=dict(arrowstyle="-|>", color="#DC2626", lw=3))
        ax.annotate("", xy=(0, -9.3 * e), xytext=(largo, -9.3 * e), arrowprops=dict(arrowstyle="<->"))
        ax.text(largo / 2, -9.3 * e, f"  {largo:.1f} m  ", ha="center", va="center", bbox=dict(fc="white", ec="none"))
        ax.set_xlim(-2.5 * e, largo + 2.5 * e)
        ax.set_ylim(-10 * e, 5.6 * e)
        ax.set_aspect("equal")
        ax.axis("off")
        plt.tight_layout()
        st.pyplot(fig)

        # Resultados en palabras
        i_m, i_v, i_f = int(np.argmax(np.abs(M))), int(np.argmax(np.abs(V))), int(np.argmax(np.abs(f)))
        flecha = abs(float(f[i_f])) * 1000
        limite = (2 * luz if voladizo else luz) / 360 * 1000
        st.markdown("#### ✅ Resultados en palabras simples")
        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Peso total que soporta", f"{(q_total * largo + P) / 9.80665:.1f} t")
        k2.metric("Mayor flexión (momento)", f"{abs(M[i_m]):,.1f} kN·m")
        k3.metric("Mayor corte (cortante)", f"{abs(V[i_v]):,.1f} kN")
        k4.metric("Cuánto se hunde (flecha)", f"{flecha:.2f} mm")
        cara = "abajo" if M[i_m] > 0 else "arriba"
        st.info(f"**Dónde se dobla más:** a **{x[i_m]:.1f} m** desde la izquierda. Ahí se estira la cara de **{cara}**, "
                "por eso en esa zona va el acero principal.")
        if flecha <= limite:
            st.success(f"**Hundimiento aceptable:** baja {flecha:.2f} mm y la referencia usada es {limite:.1f} mm.")
        else:
            st.error(f"**Se hunde demasiado:** baja {flecha:.2f} mm y la referencia es {limite:.1f} mm. Prueba con más altura.")

        st.markdown("#### 📊 Diagramas")
        t1, t2, t3 = st.tabs(["〰️ Cómo se hunde", "🔄 Dónde se dobla (momento)", "✂️ Dónde se corta (cortante)"])
        for tab, valores, color, nombre, unidad, nota, i_max in [
            (t1, f * 1000, "#2563EB", "Hundimiento", "mm", "La línea muestra cómo baja la viga. Está ampliada para que se note.", i_f),
            (t2, M, "#DC2626", "Momento", "kN·m", "Mientras más grande la mancha, más se dobla. Hacia abajo: se estira la cara inferior.", i_m),
            (t3, V, "#16A34A", "Cortante", "kN", "Los valores más grandes suelen estar junto a los apoyos: ahí van estribos más juntos.", i_v),
        ]:
            with tab:
                st.caption(nota)
                figd, axd = plt.subplots(figsize=(10, 3))
                axd.axhline(0, color="#111827", lw=2)
                axd.plot(x, valores, color=color, lw=2)
                axd.fill_between(x, valores, 0, color=color, alpha=0.2)
                axd.scatter([x[i_max]], [valores[i_max]], color=color, s=60, zorder=3)
                axd.annotate(f"{valores[i_max]:,.2f} {unidad}", (x[i_max], valores[i_max]), xytext=(6, 0),
                             textcoords="offset points", fontweight="bold", color=color)
                for xa, _ in apoyos:
                    axd.plot(xa, 0, "^", color="#F59E0B", ms=11)
                if nombre != "Cortante":
                    axd.invert_yaxis()
                axd.margins(x=0.08, y=0.18)
                axd.set_xlabel("Distancia desde la izquierda (m)")
                axd.set_ylabel(f"{nombre} ({unidad})")
                plt.tight_layout()
                st.pyplot(figd)
        plt.close("all")
        st.caption("Modelo académico: el camión se toma como un solo peso y la sección de concreto sin fisuras. "
                   "Un diseño real requiere las cargas y verificaciones de la norma.")
    else:
        st.markdown("#### 1. Define la estructura")
        st.caption(
            "El modelo representa un pórtico plano: dos columnas unidas por una viga horizontal. "
            "Las bases de las columnas están empotradas."
        )

        c1, c2, c3 = st.columns(3)
        L_d = c1.slider(
            "Ancho de la viga (m)", 2.0, 10.0, 6.0, 0.5,
            help="Distancia horizontal entre las dos columnas."
        )
        H_d = c2.slider(
            "Altura de las columnas (m)", 1.5, 6.0, 3.0, 0.5,
            help="Altura desde la base hasta la viga."
        )
        q_d = c3.slider(
            "Carga distribuida (kN/m)", 2.0, 40.0, 14.0, 2.0,
            help="Carga vertical repartida a lo largo de la viga superior."
        )

        st.markdown("#### 2. Selecciona el resultado que deseas revisar")
        tipo_diag = st.radio(
            "Tipo de resultado",
            ["Forma deformada", "Momento flector", "Fuerza cortante"],
            horizontal=True,
            label_visibility="collapsed"
        )

        if tipo_diag == "Forma deformada":
            st.info(
                "**Forma deformada:** muestra cómo cambia la forma del pórtico debido a la carga. "
                "El desplazamiento se representa ampliado para que pueda apreciarse en el dibujo; "
                "no corresponde a la escala real de la estructura."
            )
        elif tipo_diag == "Momento flector":
            st.info(
                "**Momento flector:** permite observar cómo se distribuyen los momentos internos "
                "en las columnas y en la viga."
            )
        else:
            st.info(
                "**Fuerza cortante:** muestra cómo varía la fuerza cortante interna a lo largo "
                "de los elementos del pórtico."
            )

        # Crear y resolver el pórtico: bases empotradas y carga distribuida en la viga.
        ss = SystemElements()
        ss.add_element(location=[[0, 0], [0, H_d]])
        ss.add_element(location=[[0, H_d], [L_d, H_d]])
        ss.add_element(location=[[L_d, H_d], [L_d, 0]])
        ss.add_support_fixed(node_id=1)
        ss.add_support_fixed(node_id=4)
        ss.q_load(q=-q_d, element_id=2)
        ss.solve()

        carga_total = q_d * L_d
        m1, m2, m3 = st.columns(3)
        m1.metric("Ancho de la viga", f"{L_d:.2f} m")
        m2.metric("Altura del pórtico", f"{H_d:.2f} m")
        m3.metric("Carga total sobre la viga", f"{carga_total:.2f} kN")

        st.markdown("#### 3. Diagrama del comportamiento estructural")
        if tipo_diag == "Momento flector":
            fig = ss.show_bending_moment(show=False, figsize=(9, 4.6))
            titulo_grafico = "Diagrama de momento flector"
            eje_y = "Momento flector"
        elif tipo_diag == "Fuerza cortante":
            fig = ss.show_shear_force(show=False, figsize=(9, 4.6))
            titulo_grafico = "Diagrama de fuerza cortante"
            eje_y = "Fuerza cortante"
        else:
            fig = ss.show_displacement(show=False, figsize=(9, 4.6))
            titulo_grafico = "Forma deformada del pórtico"
            eje_y = "Desplazamiento representado"

        def dibujar_portico(L, H, q):
            """Dibujo ilustrativo del pórtico de concreto (las secciones no intervienen en el cálculo)."""
            from matplotlib.patches import Rectangle, Polygon as Figura
            esc = max(L, H)
            b = 0.055 * esc
            rng = np.random.default_rng(1)
            fig, ax = plt.subplots(figsize=(7, 5.4))

            def concreto(x, y, ancho, alto, tono="#B8BCC2"):
                ax.add_patch(Rectangle((x, y), ancho, alto, fc=tono, ec="#4B5563", lw=1.2, zorder=3))
                n = int(260 * ancho * alto / (esc * b)) + 15
                ax.scatter(rng.uniform(x, x + ancho, n), rng.uniform(y, y + alto, n), s=2, c="#6B7280",
                           alpha=0.55, lw=0, zorder=4)

            fondo = -0.12 * esc
            ax.add_patch(Rectangle((-0.22 * esc, fondo - 0.04 * esc), L + 0.44 * esc, 0.04 * esc - fondo,
                                   fc="#E3CDAE", ec="#B8956A", hatch="///", lw=0, zorder=1))
            ax.plot([-0.22 * esc, L + 0.22 * esc], [0, 0], color="#6B4F32", lw=1.8, zorder=2)
            for x in (0, L):
                concreto(x - 1.6 * b, fondo, 3.2 * b, -fondo, "#9CA3AF")   # zapata
                concreto(x - b / 2, 0, b, H - b / 2)                        # columna
            concreto(-b / 2, H - b / 2, L + b, b, "#C5C9CF")               # viga

            arriba = H + b / 2 + 0.13 * esc
            for x in np.linspace(0, L, max(int(L / esc * 13), 5)):
                ax.annotate("", xy=(x, H + b / 2), xytext=(x, arriba),
                            arrowprops=dict(arrowstyle="-|>", color="#DC2626", lw=1.4))
            ax.plot([0, L], [arriba, arriba], color="#DC2626", lw=2)
            ax.text(L / 2, arriba + 0.025 * esc, f"q = {q:.0f} kN/m", ha="center", color="#DC2626",
                    fontweight="bold", fontsize=11)

            def cota(p1, p2, texto, pos, giro=0):
                ax.annotate("", xy=p1, xytext=p2, arrowprops=dict(arrowstyle="<->", color="#1F2937"))
                ax.text(*pos, texto, ha="center", va="center", rotation=giro, fontsize=10,
                        bbox=dict(fc="white", ec="none", pad=1.5))

            yc = fondo - 0.1 * esc
            cota((0, yc), (L, yc), f"L = {L:.2f} m", (L / 2, yc))
            xc = -0.2 * esc
            cota((xc, 0), (xc, H), f"H = {H:.2f} m", (xc, H / 2), 90)
            ax.text(L / 2, H - b / 2 - 0.05 * esc, "Viga", ha="center", color="#374151")
            ax.text(b, H / 2, "Columna", color="#374151", rotation=90, va="center")
            ax.set_aspect("equal")
            ax.autoscale_view()
            ax.margins(0.06)
            ax.axis("off")
            ax.set_title("Vista realista del pórtico", fontsize=13, pad=10)
            plt.tight_layout()
            return fig

        # Dar títulos y referencias al gráfico generado por anastruct.
        if getattr(fig, "axes", None):
            for ax in fig.axes:
                ax.set_title(titulo_grafico, fontsize=13, fontweight="bold", pad=10)
                ax.set_xlabel("Distancia horizontal (m)")
                ax.set_ylabel(eje_y)
                ax.grid(True, linestyle="--", alpha=0.35)
                ax.set_facecolor("#FFFFFF")
            fig.tight_layout()

        fig.set_size_inches(7, 5.4)
        fig.tight_layout()
        real, diagrama = st.columns(2, gap="medium")
        real.pyplot(dibujar_portico(L_d, H_d, q_d))
        diagrama.pyplot(fig)
        st.caption(
            "Esquema académico de un pórtico 2D con apoyos empotrados y carga distribuida "
            "vertical aplicada únicamente sobre la viga superior. Para un diseño real se deben "
            "definir también materiales, secciones, combinaciones de carga y verificaciones normativas."
        )

        with st.expander("¿Cómo interpretar este modelo?"):
            st.markdown(
                "1. **Columnas:** elementos verticales que transmiten las acciones hacia las bases.\n"
                "2. **Viga:** elemento horizontal que recibe la carga distribuida.\n"
                "3. **Apoyos empotrados:** representan bases que restringen el movimiento y el giro.\n"
                "4. **Carga distribuida:** se expresa en kN/m y actúa a lo largo de la viga.\n"
                "5. **Diagrama:** cambia según el resultado seleccionado."
            )

    panel_codigo(
        herramienta="Análisis estructural 2D con anastruct.",
        logica="Se crean las barras, los apoyos y las cargas; la librería calcula reacciones, momentos, cortantes y desplazamientos.",
        snippet="ss = SystemElements(EI=EI)\nss.add_element(location=[[0, 0], [L, 0]])\nss.add_support_hinged(node_id=1)\nss.add_support_roll(node_id=2)\nss.q_load(q=-q, element_id=1)\nss.solve()"
    )
# endregion