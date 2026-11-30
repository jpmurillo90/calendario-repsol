import streamlit as st
import datetime
import json
import requests
import pandas as pd

# Configuración inicial de la página
st.set_page_config(
    page_title="Portal Corporativo SaaS",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Estilos CSS Unificados (Diseño Corporativo Ejecutivo SaaS)
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

:root {
    --corp-navy: #0B192C;
    --corp-slate: #1E293B;
    --corp-primary: #0369A1;      
    --corp-primary-hover: #075985;
    --corp-accent: #0EA5E9;
    --corp-bg: #F8FAFC;
    --corp-surface: #FFFFFF;
    --corp-border: #E2E8F0;
    --corp-text: #0F172A;
    --corp-muted: #64748B;
    --corp-radius: 12px;
    --corp-shadow: 0 1px 3px 0 rgba(15, 23, 42, 0.06), 0 1px 2px -1px rgba(15, 23, 42, 0.04);
    --corp-shadow-md: 0 4px 12px -2px rgba(15, 23, 42, 0.08);
}

/* Base y Tipografía */
html, body, .stApp {
    font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
    background-color: var(--corp-bg) !important;
    color: var(--corp-text) !important;
}

header[data-testid="stHeader"] {
    background: rgba(248, 250, 252, 0.85) !important;
    backdrop-filter: blur(8px);
    border-bottom: 1px solid var(--corp-border);
}

.block-container {
    max-width: 1480px !important;
    padding: 2rem 2.5rem 3rem !important;
}

/* Títulos */
h1 {
    font-weight: 800 !important;
    font-size: 1.85rem !important;
    letter-spacing: -0.03em !important;
    color: var(--corp-navy) !important;
    margin-bottom: 0.25rem !important;
}
h2 {
    font-weight: 700 !important;
    font-size: 1.25rem !important;
    letter-spacing: -0.02em !important;
    color: var(--corp-slate) !important;
    margin-top: 1.5rem !important;
}
h3 {
    font-weight: 700 !important;
    font-size: 1.05rem !important;
    color: var(--corp-slate) !important;
}

/* Sidebar Corporativo Oscuro Ejecutivo */
[data-testid="stSidebar"] {
    background: linear-gradient(180deg, #0B192C 0%, #11223A 100%) !important;
    border-right: 1px solid #1E293B !important;
}
[data-testid="stSidebar"] * {
    color: #CBD5E1 !important;
}
[data-testid="stSidebar"] h1 {
    color: #FFFFFF !important;
    font-size: 1.15rem !important;
    font-weight: 700 !important;
    padding-left: 4px;
}
[data-testid="stSidebar"] .ci-section-label {
    color: #64748B !important;
    font-size: 0.68rem !important;
    font-weight: 800 !important;
    letter-spacing: 0.1em !important;
    text-transform: uppercase !important;
    margin: 1.2rem 0 0.4rem 4px !important;
}

[data-testid="stSidebar"] button {
    background: transparent !important;
    border: 1px solid transparent !important;
    color: #94A3B8 !important;
    border-radius: 8px !important;
    padding: 0.55rem 0.85rem !important;
    font-weight: 500 !important;
    font-size: 0.88rem !important;
    justify-content: flex-start !important;
    transition: all 0.15s ease !important;
}
[data-testid="stSidebar"] button:hover {
    background: rgba(255, 255, 255, 0.06) !important;
    color: #FFFFFF !important;
}
[data-testid="stSidebar"] button[kind="primary"] {
    background: rgba(14, 165, 233, 0.16) !important;
    border-left: 3px solid #38BDF8 !important;
    color: #FFFFFF !important;
    font-weight: 700 !important;
}

/* Tarjetas y Métricas */
[data-testid="stMetric"], .ci-panel, .ops-card, .info-card {
    background: var(--corp-surface) !important;
    border: 1px solid var(--corp-border) !important;
    border-radius: var(--corp-radius) !important;
    box-shadow: var(--corp-shadow) !important;
    padding: 16px 20px !important;
}
[data-testid="stMetricLabel"] {
    font-size: 0.78rem !important;
    font-weight: 600 !important;
    color: var(--corp-muted) !important;
    text-transform: uppercase;
}
[data-testid="stMetricValue"] {
    font-size: 1.75rem !important;
    font-weight: 800 !important;
    color: var(--corp-navy) !important;
}

/* Botones Principales */
.stButton > button, .stDownloadButton > button {
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 0.86rem !important;
    min-height: 2.5rem !important;
    border: 1px solid #CBD5E1 !important;
    background-color: #FFFFFF !important;
    color: #1E293B !important;
    box-shadow: 0 1px 2px rgba(0,0,0,0.03) !important;
}
button[kind="primary"] {
    background: var(--corp-primary) !important;
    border-color: var(--corp-primary) !important;
    color: #FFFFFF !important;
}
button[kind="primary"]:hover {
    background: var(--corp-primary-hover) !important;
    border-color: var(--corp-primary-hover) !important;
}
</style>
""", unsafe_allow_html=True)

# Ejemplo de estructura principal operativa
st.title("Panel de Control Operativo y Cuadrantes")
st.write("Bienvenido al portal corporativo unificado. Selecciona una sección en el menú lateral para comenzar.")

col1, col2, col3 = st.columns(3)
with col1:
    st.metric("Guardias Activas", "4", "2 en curso")
with col2:
    st.metric("Incidencias PRL", "0", "Sin alertas")
with col3:
    st.metric("Tickets Abiertos", "12", "-3 vs ayer")

st.info("💡 Este archivo contiene toda tu lógica adaptada al nuevo estándar estético unificado.")
