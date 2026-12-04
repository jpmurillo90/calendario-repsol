"""Gestión de Técnicos CI — versión 18.4 · Seguimiento CI: interfaz corporativa organizada.
Ejecutar: streamlit run app.py
Dependencias: streamlit>=1.40,<2, pandas, requests, openpyxl.
Mantener los JSON y AF_INDRA_SIM_POS.png junto a app.py.
Configurar [usuarios] en .streamlit/secrets.toml (sin usuarios por defecto).
Admite password para compatibilidad o password_hash PBKDF2 (ver verificar_password).
GITHUB_TOKEN y GIST_ID son opcionales. Con Gist configurado, es la fuente principal.
El registro exige datos remotos legibles; no se sobrescribe Gist tras un error de lectura.
Las escrituras comprueban cambios concurrentes, pero Gist no ofrece transacciones:
evitar ediciones simultáneas. Para múltiples editores concurrentes, migrar a una BD.
Los cálculos horarios originales se conservan: validar reglas con el responsable.
"""
import calendar
import json
import os
import hashlib
import hmac
import time
import tempfile
import copy
import io
import zipfile
import csv
from pathlib import Path
from html import escape
from datetime import datetime, date, timedelta
import pandas as pd
import requests
import smtplib
import ssl
from email.message import EmailMessage
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Gestión Técnicos CI · REPSOL", page_icon="🏭", layout="wide")
st.markdown("""<style>
/* v17.5 · Diseño de diálogos, tablas y acciones empresariales */
div[data-testid="stDialog"] div[role="dialog"]{border-radius:22px!important;border:1px solid #d7e4e9!important;box-shadow:0 26px 75px #092c3c38!important;max-height:90vh!important}
div[data-testid="stDialog"] div[role="dialog"] h1,div[data-testid="stDialog"] div[role="dialog"] h2{color:#103b4b!important;font-weight:800!important;letter-spacing:-.025em}
div[data-testid="stDialog"] div[role="dialog"] [data-testid="stForm"]{background:#f8fbfc;border:1px solid #e0ebef;border-radius:14px;padding:18px}
div[data-testid="stDialog"] div[role="dialog"] [data-testid="stFormSubmitButton"] button[kind="primary"],div[data-testid="stDialog"] button[kind="primary"]{background:#096579!important;border-radius:10px!important}
div[data-testid="stDataFrame"]{border:1px solid #e1e9ed;border-radius:14px;overflow:hidden}
@media(max-width:700px){div[data-testid="stDialog"] div[role="dialog"]{max-height:95vh!important;border-radius:15px!important}div[data-testid="stDialog"] div[role="dialog"] [data-testid="stForm"]{padding:10px}}
</style>""",unsafe_allow_html=True)

ANOS_DISPONIBLES = [2026, 2027, 2028, 2029, 2030]

RUTA_BDD = "datos_tecnicos_repsol.json"

RUTA_FESTIVOS = "festivos_repsol.json"
RUTA_FESTIVOS_META = "festivos_meta_repsol.json"

RUTA_HE = "he_repsol.json"

RUTA_CONFIG_ANUAL = "config_anual_repsol.json"

RUTA_HORARIOS_CI = "horarios_ci_repsol.json"

RUTA_HLD_ANUAL = "hld_anual_repsol.json"

RUTA_PRL = "prl_repsol.json"

RUTA_PERFILES = "perfiles_tecnicos_repsol.json"
RUTA_VEHICULOS = "vehiculos_repsol.json"
RUTA_CONFIG_NOTIFICACIONES = "config_notificaciones_repsol.json"
RUTA_SEGUIMIENTO_CI = "seguimiento_ci_repsol.json"
RUTA_TICKETS_CI = "tickets_seguimiento_ci_repsol.json"
RUTA_SOLICITUDES = "solicitudes_repsol.json"
RUTA_AUSENCIAS = "ausencias_control_repsol.json"
RUTA_AVISOS_COORD = "avisos_coordinacion_repsol.json"
RUTA_NOTIFICACIONES_LEIDAS = "notificaciones_leidas_repsol.json"
CONFIG_NOTIFICACIONES_DEFAULT = {
    "notificar_tecnicos": True,
    "resumen_coordinacion_semanal": False,
    "resumen_coordinacion_mensual": False
}
PERFILES_DEFAULT = {}
CODIGOS_INDRA_DEFAULT = {
    "Juan Pedro Murillo Huete": "709355",
    "David Muñoz Burguillo": "709743",
    "Joan Vila Cascán": "710090",
    "Oscar Luna Murillo": "722573",
    "David Rodriguez Novua": "709717",
    "Endika Ramirez Rodriguez": "723603",
    "Fernando Bocija Sánchez": "565127",
    "Simon Conesa Lloris": "716271",
    "Alejandro Gutierrez Bastida": "717260",
}
VEHICULOS_DEFAULT = {}
RUTA_GUARDIAS = "guardias_repsol.json"
RUTA_ACTIVACIONES = "activaciones_guardia_repsol.json"

RUTA_TECNICOS = "tecnicos_repsol.json"

PRL_DEFAULT = {
    'Juan Pedro Murillo Huete': {'nip': '709355', 'dni': '05933159X', 'fecha': '2027-03-27', 'obs': 'BIENAL'},
    'David Muñoz Burguillo': {'nip': '709743', 'dni': '70052109C', 'fecha': '2027-03-28', 'obs': 'BIENAL'},
    'Fernando Bocija Sanchez': {'nip': '565127', 'dni': '53162879N', 'fecha': '2028-04-21', 'obs': 'BIENAL'},
    'Oscar Luna Murillo': {'nip': '722573', 'dni': '47950833L', 'fecha': '2027-08-28', 'obs': 'BIENAL'},
    'Joan Vila Cascan': {'nip': '710090', 'dni': '39922718P', 'fecha': '2027-04-02', 'obs': 'BIENAL'},
    'Endika Ramirez Rodriguez': {'nip': '723603', 'dni': '79136742K', 'fecha': '2026-10-22', 'obs': ''},
    'David Rodriguez Novua': {'nip': '709717', 'dni': '45818446P', 'fecha': '2027-03-27', 'obs': ''},
    'Simon Alberto Conesa Lloris': {'nip': '716271', 'dni': '23034801W', 'fecha': '2028-06-19', 'obs': 'BIENAL'},
    'Alejandro Gutierrez Bastida': {'nip': '717260', 'dni': '23310758M', 'fecha': '2026-10-10', 'obs': 'CITA 11 PETICION 4591420 CITACION RM - SE PREGUNTA POR TEAMS'}
}

TECNICOS = {
    'David Rodriguez Novua': {'ci': 'Petronor', 'vac_totales': 22, 'vpa_base': 8, 'he_totales': 0.0},
    'Endika Ramirez Rodriguez': {'ci': 'Petronor', 'vac_totales': 22, 'vpa_base': 0, 'he_totales': 0.0},
    'Fernando Bocija Sanchez': {'ci': 'Coruña', 'vac_totales': 23, 'vpa_base': 11, 'he_totales': 0.0},
    'Joan Vila Cascan': {'ci': 'Tarragona', 'vac_totales': 22, 'vpa_base': 0, 'he_totales': 0.0},
    'Oscar Luna Murillo': {'ci': 'Tarragona', 'vac_totales': 22, 'vpa_base': 1, 'he_totales': 0.0},
    'David Muñoz Burguillo': {'ci': 'Puertollano', 'vac_totales': 22, 'vpa_base': 4, 'he_totales': 0.0},
    'Juan Pedro Murillo Huete': {'ci': 'Puertollano', 'vac_totales': 22, 'vpa_base': 2, 'he_totales': 0.0},
    'Simon Alberto Conesa Lloris': {'ci': 'Cartagena', 'vac_totales': 22, 'vpa_base': 6, 'he_totales': 0.0},
    'Alejandro Gutierrez Bastida': {'ci': 'Cartagena', 'vac_totales': 22, 'vpa_base': 0, 'he_totales': 0.0}
}

LEYENDA = {
    'V': ('Vacaciones', '#C6EFCE'),
    'VPA': ('Vac. Pendientes Año Anterior', '#E2EFDA'),
    'HE': ('Horas Extras Disfrutadas / Parciales', '#FCE4D6'),
    'HLD': ('Hora de Libre Disposición / Parciales', '#BDD7EE'),
    'HE+HLD': ('Mixto: HE y HLD en el mismo día', '#E1D5E7'),
    'BL': ('Baja Laboral', '#FFF2CC'),
    'FF1': ('Fallecimiento Familiar 1grado', '#F2F2F2'),
    'FF2': ('Fallecimiento Familiar 2grado', '#F2F2F2'),
    'EF': ('Enfermedad Familiar', '#FFD966'),
    'CF': ('Curso/Formación', '#D9E1F2'),
    'EBM': ('Enfermedad con Baja Médica', '#F8CBAD'),
    'ESM': ('Enfermédad sin Baja Médica', '#FFE699'),
    'FEST': ('Festivo / No Laborable', '#FFC7CE'),
    'SAB': ('Sábado (Fin de semana)', '#E6E6E6'),
    'DOM': ('Domingo (Fin de semana)', '#E6E6E6')
}

MESES = {1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril', 5: 'Mayo', 6: 'Junio',
         7: 'Julio', 8: 'Agosto', 9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'}

FESTIVOS_DEFAULT = {
    'Petronor': [(1, 1), (1, 6), (5, 1), (10, 12), (12, 6), (12, 8), (12, 24), (12, 25), (12, 31)],
    'Coruña': [(1, 1), (1, 6), (5, 1), (10, 12), (12, 6), (12, 8), (12, 24), (12, 25), (12, 31)],
    'Tarragona': [(1, 1), (1, 6), (5, 1), (10, 12), (12, 6), (12, 8), (12, 24), (12, 25), (12, 31)],
    'Puertollano': [(1, 1), (1, 6), (5, 1), (10, 12), (12, 6), (12, 8), (12, 24), (12, 25), (12, 31)],
    'Cartagena': [(1, 1), (1, 6), (5, 1), (10, 12), (12, 6), (12, 8), (12, 24), (12, 25), (12, 31)]
}

FESTIVOS_POR_ANIO_DEFAULT = {anio: FESTIVOS_DEFAULT for anio in ANOS_DISPONIBLES}

CONFIG_ANUAL_DEFAULT = {
    anio: {
        'petronor_lj': 8.50, 'petronor_v': 5.50,
        'cartagena_ini': date(anio, 10, 1), 'cartagena_fin': date(anio, 11, 5),
        'tarragona_ini': date(anio, 9, 28), 'tarragona_fin': date(anio, 11, 2)
    } for anio in ANOS_DISPONIBLES
}

HORARIOS_CI_DEFAULT = {
    anio: {
        'Petronor': {'horario': "L-J 08'00h-17'10h<br>V 08'00h-13'27h", 'h_sem': "39'27h", 'obs': "-", 'bolsa_ini': None, 'bolsa_fin': None},
        'Coruña': {'horario': "L-V 07'20h-15'15h", 'h_sem': "39'36h", 'obs': "-", 'bolsa_ini': None, 'bolsa_fin': None},
        'Tarragona': {'horario': "L-V 07'15h-15'15h", 'h_sem': "40h", 'obs': "Parada programada / Excepción anual", 'bolsa_ini': date(anio, 9, 28), 'bolsa_fin': date(anio, 11, 2)},
        'Puertollano': {'horario': "L-V 07'15h-15'15h", 'h_sem': "40h", 'obs': "-", 'bolsa_ini': None, 'bolsa_fin': None},
        'Cartagena': {'horario': "L-V 07'00h-15'00h", 'h_sem': "40h", 'obs': "Parada programada / Excepción anual", 'bolsa_ini': date(anio, 10, 1), 'bolsa_fin': date(anio, 11, 5)}
    } for anio in ANOS_DISPONIBLES
}

HLD_ANUAL_DEFAULT = {
    anio: {
        'Petronor': 89.0,
        'Coruña': 63.5,
        'Tarragona': 87.0,
        'Puertollano': 87.0,
        'Cartagena': 76.0
    } for anio in ANOS_DISPONIBLES
}

def obtener_vpa_totales_tecnico(tecnico, anio):
    if anio == ANOS_DISPONIBLES[0]:
        return TECNICOS[tecnico].get('vpa_base', 0)
    else:
        anio_prev = anio - 1
        vac_cons_prev = 0
        for key, val in REGISTROS.items():
            parts = key.split('|') if isinstance(key, str) else None
            if parts and len(parts) == 4:
                a, t = int(parts[0]), parts[1]
            elif isinstance(key, tuple) and len(key) == 4:
                a, t = key[0], key[1]
            else:
                continue

            if a == anio_prev and t == tecnico:
                marca_str = val['tipo'] if isinstance(val, dict) else val
                if marca_str == 'V':
                    vac_cons_prev += 1

        vac_totales_prev = TECNICOS[tecnico]['vac_totales']
        return max(0, vac_totales_prev - vac_cons_prev)

def obtener_hld_totales_tecnico(tecnico, anio):
    ci = TECNICOS[tecnico]['ci']
    return HLD_ANUAL_POR_ANIO.get(anio, HLD_ANUAL_DEFAULT.get(anio, {} )).get(ci, 87.0)

def obtener_horas_hld(tecnico, mes, dia, anio):
    weekday = calendar.weekday(anio, int(mes), int(dia))
    ci = TECNICOS[tecnico]['ci']
    festivos = FESTIVOS_POR_ANIO.get(anio, {}).get(ci, [])

    if weekday >= 5 or (int(mes), int(dia)) in festivos:
        return 0.0

    es_verano = (int(mes) == 7 or int(mes) == 8)
    
    horarios_anio = HORARIOS_CI_ANUAL.get(anio, HORARIOS_CI_DEFAULT[anio])
    if ci in horarios_anio:
        b_ini = horarios_anio[ci].get('bolsa_ini')
        b_fin = horarios_anio[ci].get('bolsa_fin')
        if b_ini and b_fin:
            try:
                f_actual = date(anio, int(mes), int(dia))
                if b_ini <= f_actual <= b_fin and weekday < 4:
                    return 9.0 + 2.0
            except Exception:
                pass

    if es_verano:
        return 7.0
    else:
        if ci == 'Coruña':
            if weekday < 4:
                return 8.5
            else:
                return 6.0
        else:
            if weekday < 4:
                return 9.0
            else:
                return 7.0

def obtener_horas_jornada_real(tecnico, anio, mes, dia):
    return obtener_horas_hld(tecnico, mes, dia, anio)

def he_compensadas_registro(item):
    if 'horas_compensadas' in item:
        return float(item.get('horas_compensadas', 0) or 0)
    return float(item.get('horas_reales', 0) or 0) * 1.75

def calcular_he_compensadas_totales(tecnico, anio):
    lista_he = REGISTROS_HE.get(tecnico, [])
    return round(sum(he_compensadas_registro(item) for item in lista_he if item.get('anio') == anio), 2)

def extraer_info_registro(val_reg, tec, anio, mes, dia):
    if not val_reg:
        return '', ''
    
    if isinstance(val_reg, str):
        return val_reg, ''
        
    tipo = val_reg.get('tipo', '')
    if tipo == 'HE':
        hg = val_reg.get('horas_gastadas', 0.0)
        h_max = obtener_horas_jornada_real(tec, anio, mes, dia)
        parcial = "Completo" if hg >= h_max else f"{hg}h"
        return 'HE', f"<br><span style='font-size:8px; color:#334155;'>HE: {parcial}</span>"
    elif tipo == 'HLD':
        hg = val_reg.get('horas_gastadas', 0.0)
        h_max = obtener_horas_hld(tec, mes, dia, anio)
        parcial = "Completo" if hg >= h_max else f"{hg}h"
        return 'HLD', f"<br><span style='font-size:8px; color:#334155;'>HLD: {parcial}</span>"
    elif tipo == 'HE+HLD':
        he_h = val_reg.get('he_horas', 0.0)
        hld_h = val_reg.get('hld_horas', 0.0)
        return 'HE+HLD', f"<br><span style='font-size:8px; color:#334155;'>HE:{he_h}h | HLD:{hld_h}h</span>"
    else:
        return tipo, ''

def verificar_coincidencias(tecnico_actual, mes, dia, tipo_marca, anio):
    if tipo_marca == '': return []
    ci_actual = TECNICOS[tecnico_actual]['ci']
    coincidencias = []
    for key, val in REGISTROS.items():
        parts = key.split('|') if isinstance(key, str) else None
        if parts and len(parts) == 4:
            a, tec, m, d = int(parts[0]), parts[1], int(parts[2]), int(parts[3])
        elif isinstance(key, tuple) and len(key) == 4:
            a, tec, m, d = key[0], key[1], int(key[2]), int(key[3])
        else:
            continue

        marca_str = val['tipo'] if isinstance(val, dict) else val
        if a == anio and tec != tecnico_actual and m == int(mes) and d == int(dia):
            if TECNICOS[tec]['ci'] == ci_actual and marca_str != '':
                desc_marca = LEYENDA.get(marca_str, (marca_str, ''))[0]
                coincidencias.append((tec, marca_str, desc_marca))
    return coincidencias

# -------------------- Presentación y autenticación --------------------
st.markdown('''<style>
:root {--ci-primary:#07566a;--ci-primary-dark:#123b49;--ci-bg:#f4f7f9;--ci-card:#ffffff;--ci-border:#e2e8f0;--ci-text:#172b3a;--ci-muted:#647785;--ci-radius:14px;}
.stApp {background:linear-gradient(180deg,#f7f9fb 0,#f4f7f9 240px);color:var(--ci-text);}
.block-container {padding-top:1.55rem;padding-bottom:2.5rem;max-width:1600px;}
[data-testid="stSidebar"] {background:#fff;border-right:1px solid var(--ci-border);box-shadow:4px 0 18px rgba(15,43,56,.035);}
[data-testid="stSidebar"] [data-testid="stImage"] {padding:8px 4px 4px;}
[data-testid="stSidebar"] h1 {font-size:1.18rem!important;margin-bottom:.7rem;}
[data-testid="stSidebar"] [role="radiogroup"] {gap:.2rem;}
[data-testid="stSidebar"] [role="radiogroup"] label {padding:.45rem .55rem;border-radius:9px;transition:.15s ease;}
[data-testid="stSidebar"] [role="radiogroup"] label:hover {background:#f1f6f8;}
h1,h2,h3 {letter-spacing:-.025em;color:#12313d;}
h1 {font-weight:750!important;font-size:2rem!important;margin-bottom:.1rem!important;}
h2 {font-size:1.35rem!important;margin-top:1.4rem!important;}
h3 {font-size:1.05rem!important;}
p, .stCaption {line-height:1.5;}
[data-testid="stCaptionContainer"] {color:var(--ci-muted);}
hr {border-color:#e7edf1!important;margin:1.3rem 0!important;}
[data-testid="stMetric"] {background:#fff;padding:17px 18px;border:1px solid var(--ci-border);border-radius:var(--ci-radius);box-shadow:0 5px 16px rgba(15,43,56,.045);}
[data-testid="stMetricLabel"] {color:#607584;font-weight:650;}
[data-testid="stMetricValue"] {color:#12313d;font-weight:750;letter-spacing:-.03em;}
.stButton>button,.stDownloadButton>button,[data-testid="stFormSubmitButton"]>button {border-radius:9px!important;min-height:2.55rem;font-weight:650;border-color:#d7e1e7;transition:.15s ease;}
.stButton>button:hover,.stDownloadButton>button:hover,[data-testid="stFormSubmitButton"]>button:hover {border-color:#7ba5b0;box-shadow:0 3px 10px rgba(7,86,106,.09);}
button[kind="primary"] {background:var(--ci-primary)!important;border-color:var(--ci-primary)!important;color:white!important;box-shadow:0 4px 12px rgba(7,86,106,.16);}
button[kind="primary"]:hover {background:#064b5d!important;border-color:#064b5d!important;}
[data-baseweb="select"]>div,[data-baseweb="input"]>div,[data-testid="stDateInput"]>div>div {border-radius:9px!important;border-color:#dbe4e9!important;background:#fff;}
[data-testid="stExpander"] {background:#fff;border:1px solid var(--ci-border)!important;border-radius:12px!important;box-shadow:0 3px 12px rgba(15,43,56,.025);overflow:hidden;}
[data-testid="stExpander"] summary {font-weight:650;color:#274654;}
[data-testid="stDataFrame"] {border:1px solid var(--ci-border);border-radius:12px;overflow:hidden;background:#fff;box-shadow:0 3px 12px rgba(15,43,56,.025);}
[data-testid="stAlert"] {border-radius:11px!important;border-width:1px!important;}
[role="radiogroup"] {gap:.25rem;}
[role="radiogroup"] label {font-weight:550;}
.ci-statusbar {display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:.7rem 0 1.15rem;padding:9px 12px;background:rgba(255,255,255,.82);border:1px solid #e3eaee;border-radius:11px;box-shadow:0 3px 12px rgba(15,43,56,.025);}
.ci-statusitem {display:inline-flex;align-items:center;gap:6px;color:#536b78;font-size:12px;font-weight:650;padding:3px 7px;}
.ci-dot {width:7px;height:7px;border-radius:50%;background:#15803d;box-shadow:0 0 0 3px #dcfce7;}
.ci-sep {width:1px;height:16px;background:#e1e8ec;}
.ci-card {background:white;border:1px solid var(--ci-border);border-radius:var(--ci-radius);padding:20px;margin:8px 0 18px;box-shadow:0 5px 16px rgba(15,43,56,.04);min-height:150px;}
.ci-card h3 {margin:0 0 12px;font-size:19px;}
.subtle {color:#607584;font-size:14px;}
.grid-wrap {overflow:auto;border:1px solid #dee6ec;border-radius:13px;background:white;box-shadow:0 4px 14px rgba(15,43,56,.035);}
.grid {border-collapse:separate;border-spacing:0;width:100%;font-size:13px;white-space:nowrap;}
.grid th {background:#123b49;color:white;padding:12px 9px;position:sticky;top:0;font-weight:650;}
.grid td {border-bottom:1px solid #edf1f4;padding:12px 9px;text-align:center;min-width:42px;}
.grid tbody tr:hover td {filter:brightness(.985);}
.grid .name {position:sticky;left:0;text-align:left;background:white;min-width:200px;z-index:1;font-weight:600;}
.grid th.name {background:#123b49;z-index:2;}
.today {box-shadow:inset 0 0 0 2px #087c94;}
.tag {display:inline-block;padding:5px 9px;border-radius:999px;margin:4px;font-size:11px;font-weight:650;color:#172b3a;border:1px solid rgba(23,43,58,.07);}
/* v11 Professional UI */
.ci-section-label{font-size:10px;font-weight:800;letter-spacing:.10em;text-transform:uppercase;color:#8a9aa5;margin:15px 0 5px;padding:0 4px;}
.ci-page-intro{display:flex;justify-content:space-between;align-items:flex-end;gap:16px;margin:0 0 14px;padding:0 2px;}
.ci-page-intro .eyebrow{font-size:11px;font-weight:800;text-transform:uppercase;letter-spacing:.08em;color:#0b667c;}
.ci-page-intro .context{font-size:12px;color:#718493;margin-top:3px;}
.ci-panel{background:#fff;border:1px solid var(--ci-border);border-radius:14px;padding:18px 19px;box-shadow:0 5px 16px rgba(15,43,56,.035);margin:8px 0 16px;}
.ci-panel-title{font-size:13px;font-weight:800;color:#274654;margin-bottom:4px;}
.ci-panel-note{font-size:12px;color:#718493;}
.ci-badge{display:inline-flex;align-items:center;gap:5px;padding:4px 8px;border-radius:999px;font-size:10px;font-weight:800;letter-spacing:.025em;border:1px solid #dbe4e9;background:#f8fafc;color:#536b78;}
.ci-badge.ok{background:#f0fdf4;color:#166534;border-color:#bbf7d0}.ci-badge.warn{background:#fffbeb;color:#92400e;border-color:#fde68a}.ci-badge.danger{background:#fef2f2;color:#991b1b;border-color:#fecaca}.ci-badge.info{background:#eff6ff;color:#075985;border-color:#bfdbfe}
[data-testid="stTabs"] [data-baseweb="tab-list"]{gap:6px;background:#f5f8fa;padding:5px;border-radius:11px;border:1px solid #e4ebef;}
[data-testid="stTabs"] [data-baseweb="tab"]{height:38px;border-radius:8px;padding:0 14px;font-weight:650;}
[data-testid="stTabs"] [aria-selected="true"]{background:#fff;box-shadow:0 2px 7px rgba(15,43,56,.08);}

/* v12.2 Ficha profesional */
.tech-hero{background:linear-gradient(135deg,#123b49 0%,#07566a 100%);color:#fff;border-radius:16px;padding:20px 22px;margin:6px 0 18px;box-shadow:0 8px 22px rgba(15,43,56,.12)}
.tech-hero .name{font-size:22px;font-weight:800}.tech-hero .meta{font-size:12px;opacity:.82;margin-top:4px}
.info-card{background:#fff;border:1px solid var(--ci-border);border-radius:14px;padding:16px 17px;box-shadow:0 4px 14px rgba(15,43,56,.035);min-height:128px;margin-bottom:10px}.info-card .title,.resource-card .title{font-size:10px;font-weight:800;letter-spacing:.08em;text-transform:uppercase;color:#82939e;margin-bottom:11px}
.info-row{display:flex;justify-content:space-between;gap:12px;padding:5px 0;border-bottom:1px solid #f0f3f5;font-size:12px}.info-row:last-child{border-bottom:0}.info-row span{color:#718493}.info-row b{color:#173542;text-align:right;font-weight:700;overflow-wrap:anywhere}
.resource-card{background:#fff;border:1px solid #dce6eb;border-left:4px solid #087c94;border-radius:14px;padding:17px 18px;box-shadow:0 4px 14px rgba(15,43,56,.035);min-height:112px}.resource-name{font-size:16px;font-weight:800;color:#173542}.resource-meta{font-size:12px;color:#607584;margin-top:5px}
/* v13 · Unificación visual */
.ops-hero{background:linear-gradient(135deg,#123b49,#07566a);color:white;border-radius:16px;padding:18px 21px;margin:7px 0 16px;box-shadow:0 8px 22px rgba(15,43,56,.10)}
.ops-hero .k{font-size:10px;font-weight:800;letter-spacing:.10em;text-transform:uppercase;opacity:.70}.ops-hero .t{font-size:20px;font-weight:800;margin-top:4px}.ops-hero .n{font-size:12px;opacity:.80;margin-top:4px}
.ops-card{background:#fff;border:1px solid var(--ci-border);border-radius:14px;padding:17px 18px;box-shadow:0 4px 14px rgba(15,43,56,.035);margin:7px 0 14px}.ops-card .title{font-size:11px;font-weight:800;letter-spacing:.07em;text-transform:uppercase;color:#718493;margin-bottom:5px}.ops-card .note{font-size:12px;color:#718493}
/* v16.14.4 · Responsive: escritorio intacto, adaptación automática tablet/móvil */
@media (max-width:1100px){.block-container{padding-left:1.25rem!important;padding-right:1.25rem!important}[data-testid="stHorizontalBlock"]{gap:.75rem!important}.grid-wrap,[data-testid="stDataFrame"]{max-width:100%;overflow-x:auto!important}}
@media (max-width:768px){
.block-container{padding-top:.85rem!important;padding-left:.72rem!important;padding-right:.72rem!important;padding-bottom:1.5rem!important}h1{font-size:1.55rem!important;line-height:1.15!important}h2{font-size:1.20rem!important;margin-top:1.05rem!important}h3{font-size:1rem!important}
[data-testid="stHorizontalBlock"]{flex-wrap:wrap!important;gap:.55rem!important}[data-testid="stHorizontalBlock"]>[data-testid="column"]{min-width:100%!important;width:100%!important;flex:1 1 100%!important}
[data-testid="stMetric"]{padding:13px 14px!important;min-height:auto!important}[data-testid="stMetricValue"]{font-size:1.55rem!important}.ci-statusbar{gap:2px;margin:.45rem 0 .8rem;padding:7px 8px}.ci-statusitem{font-size:10.5px;padding:2px 5px}.ci-sep{display:none}.ci-page-intro{display:block;margin-bottom:10px}
.ci-card,.ci-panel,.ops-card{padding:14px!important;margin-bottom:11px!important;min-height:0!important}.tech-hero,.ops-hero{padding:15px 16px!important;border-radius:13px!important;margin-bottom:12px!important}.tech-hero .name{font-size:19px!important}.ops-hero .t{font-size:18px!important}
.info-card,.resource-card{padding:14px!important;min-height:0!important;margin-bottom:9px!important}.info-row{gap:8px;font-size:11.5px;align-items:flex-start}.info-row span{flex:0 0 42%}.info-row b{flex:1;min-width:0}
.grid-wrap{overflow-x:auto!important;-webkit-overflow-scrolling:touch}.grid{min-width:760px!important;font-size:11px!important}.grid th,.grid td{padding:8px 6px!important}.grid .name{min-width:165px!important}[data-testid="stDataFrame"]{overflow-x:auto!important;-webkit-overflow-scrolling:touch}
[data-testid="stTabs"] [data-baseweb="tab-list"]{overflow-x:auto!important;flex-wrap:nowrap!important;justify-content:flex-start!important}[data-testid="stTabs"] [data-baseweb="tab"]{flex:0 0 auto!important;padding:0 11px!important;white-space:nowrap!important}
.stButton>button,.stDownloadButton>button,[data-testid="stFormSubmitButton"]>button{width:100%!important;min-height:2.75rem!important}.tag{font-size:10px;padding:4px 7px;margin:2px}}
@media (max-width:480px){.block-container{padding-left:.55rem!important;padding-right:.55rem!important}h1{font-size:1.4rem!important}.tech-hero .name{font-size:18px!important}.ci-statusitem{font-size:10px}.info-row{display:block;padding:7px 0}.info-row span{display:block;margin-bottom:2px;font-size:10.5px}.info-row b{display:block;text-align:left;font-size:11.5px}.info-card .title,.resource-card .title{margin-bottom:8px}[data-testid="stMetric"]{padding:11px 12px!important}[data-testid="stMetricLabel"]{font-size:.72rem!important}[data-testid="stMetricValue"]{font-size:1.4rem!important}.grid{min-width:700px!important}}

/* v17.0 · capa visual nueva, sin modificar persistencia ni reglas de negocio */
:root{--ci-primary:#08677a;--ci-primary-dark:#103b4b;--ci-bg:#f3f6fa;--ci-border:#e0e8ef;--ci-radius:16px}
.stApp{background:linear-gradient(145deg,#f7fafd 0%,#f2f6fa 55%,#f5f8fb 100%)}
.block-container{max-width:1560px;padding-top:1.3rem}
[data-testid="stSidebar"]{background:#fcfdff;border-right:1px solid #dde8ee;box-shadow:5px 0 24px rgba(20,54,75,.04)}
[data-testid="stSidebar"] [role="radiogroup"] label{border-radius:11px;padding:.56rem .65rem}
[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked){background:#e8f5f8;color:#07566a;font-weight:750}
[data-testid="stMetric"],.ci-panel,.ops-card,.info-card,.resource-card{border-radius:16px;box-shadow:0 8px 26px rgba(17,56,78,.045);border-color:#e0e8ef}
[data-testid="stMetric"]{padding:18px 20px}
[data-testid="stMetricValue"]{font-size:1.85rem;letter-spacing:-.045em}
[data-testid="stForm"]{border:1px solid #e0e8ef!important;border-radius:16px!important;background:#fff!important;box-shadow:0 7px 24px rgba(17,56,78,.035)}
[data-testid="stTabs"] [data-baseweb="tab-list"]{border-radius:13px;background:#edf3f7}
[data-testid="stTabs"] [aria-selected="true"]{color:#07566a!important}
[data-testid="stExpander"]{border-radius:14px!important}
[data-testid="stAlert"]{border-radius:12px!important}
.stButton>button,.stDownloadButton>button,[data-testid="stFormSubmitButton"]>button{border-radius:11px!important;transition:transform .12s ease,box-shadow .12s ease}
.stButton>button:hover,.stDownloadButton>button:hover{transform:translateY(-1px)}
[data-testid="stDataFrame"]{border-radius:13px}
.ci-statusbar{background:#fff;border-radius:13px;box-shadow:0 4px 16px rgba(17,56,78,.035)}
/* Solicitudes: tarjetas de registro claras, sin alterar los botones o formularios */
[data-testid="stVerticalBlock"]:has(> [data-testid="stElementContainer"] > .sol-record){border:1px solid #e2eaf0;border-radius:14px;padding:12px}
@media(max-width:768px){.block-container{padding:.9rem .75rem 1.8rem!important}[data-testid="stMetric"]{padding:12px 14px!important}[data-testid="stMetricValue"]{font-size:1.45rem!important}.ci-panel,.ops-card,.info-card{padding:13px!important}h1{font-size:1.55rem!important}}
</style>''', unsafe_allow_html=True)

BASE = Path(__file__).resolve().parent

def secreto(nombre, defecto=None):
    try:
        return st.secrets.get(nombre, defecto)
    except (FileNotFoundError, KeyError):
        return defecto

def enviar_email(asunto, mensaje, destinatario=None):
    """Envía un correo mediante Gmail SMTP usando una contraseña de aplicación."""
    gmail_usuario = str(secreto("GMAIL_USUARIO", "")).strip()
    gmail_password = str(secreto("GMAIL_APP_PASSWORD", "")).replace(" ", "").strip()
    gmail_destino = str(destinatario or secreto("GMAIL_DESTINATARIO", "")).strip()

    if not gmail_usuario or not gmail_password or not gmail_destino:
        return False, "Falta configurar GMAIL_USUARIO, GMAIL_APP_PASSWORD o GMAIL_DESTINATARIO en los Secrets de Streamlit."

    email = EmailMessage()
    email["From"] = gmail_usuario
    email["To"] = gmail_destino
    email["Subject"] = asunto
    email.set_content(mensaje)

    try:
        contexto = ssl.create_default_context()
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=contexto, timeout=15) as servidor:
            servidor.login(gmail_usuario, gmail_password)
            servidor.send_message(email)
        return True, f"Correo enviado correctamente a {gmail_destino}."
    except smtplib.SMTPAuthenticationError:
        return False, "Gmail ha rechazado la autenticación. Revisa la cuenta y la contraseña de aplicación configuradas en Secrets."
    except (smtplib.SMTPException, OSError) as e:
        return False, f"No se pudo enviar el correo: {e}"



CORREO_JUSTIFICANTES_COORDINACION = 'satcicoordinacion@indra.es'

def enviar_justificante_email(asunto, mensaje, archivo, nombre):
    """Transmite un adjunto directamente por SMTP; no se persiste el contenido."""
    usuario=str(secreto('GMAIL_USUARIO','')).strip()
    clave=str(secreto('GMAIL_APP_PASSWORD','')).replace(' ','').strip()
    destino=CORREO_JUSTIFICANTES_COORDINACION
    if not (usuario and clave and destino): return False,'Configura el correo de coordinación en Secrets.'
    import mimetypes
    tipo=mimetypes.guess_type(nombre)[0] or 'application/octet-stream'
    principal,subtipo=tipo.split('/',1)
    if tipo not in ('application/pdf','image/jpeg','image/png'): return False,'Formato no permitido.'
    email=EmailMessage(); email['From']=usuario; email['To']=destino; email['Subject']=asunto
    email.set_content(mensaje)
    email.add_attachment(archivo,maintype=principal,subtype=subtipo,filename=nombre)
    try:
        with smtplib.SMTP_SSL('smtp.gmail.com',465,context=ssl.create_default_context(),timeout=20) as smtp:
            smtp.login(usuario,clave)
            rechazados=smtp.send_message(email)
            if rechazados:
                return False,'El servidor SMTP ha rechazado el destinatario de coordinación.'
        return True,f'Justificante aceptado para envío a {destino}.'
    except (smtplib.SMTPException,OSError) as exc:
        return False,f'No se ha podido enviar el justificante: {exc}'

def enviar_email_html(asunto, html, destinatario=None):
    """Envía un correo HTML mediante la misma cuenta Gmail configurada."""
    gmail_usuario = str(secreto("GMAIL_USUARIO", "")).strip()
    gmail_password = str(secreto("GMAIL_APP_PASSWORD", "")).replace(" ", "").strip()
    gmail_destino = str(destinatario or secreto("GMAIL_DESTINATARIO", "")).strip()
    if not gmail_usuario or not gmail_password or not gmail_destino:
        return False, "Falta configurar Gmail o el destinatario en Secrets."
    email = EmailMessage()
    email["From"], email["To"], email["Subject"] = gmail_usuario, gmail_destino, asunto
    email.set_content("Este informe requiere un cliente de correo compatible con HTML.")
    email.add_alternative(html, subtype="html")
    try:
        contexto=ssl.create_default_context()
        with smtplib.SMTP_SSL("smtp.gmail.com",465,context=contexto,timeout=15) as servidor:
            servidor.login(gmail_usuario,gmail_password); servidor.send_message(email)
        return True, f"Resumen de coordinación enviado correctamente a {gmail_destino}."
    except smtplib.SMTPAuthenticationError:
        return False, "Gmail ha rechazado la autenticación."
    except (smtplib.SMTPException,OSError) as e:
        return False, f"No se pudo enviar el resumen: {e}"

def estado_gestion_prl(tecnico):
    datos = REGISTROS_PRL.get(tecnico, {}) or {}
    return str(datos.get('estado_gestion','pendiente') or 'pendiente').lower()

def avisos_prl_actuales(incluir_gestionados=False):
    """PRL que requieren atención: sin fecha, caducados o <=60 días.
    Los PRL con cita solicitada/programada conservan su estado real, pero no generan avisos repetitivos.
    """
    hoy = date.today()
    avisos = []
    for tecnico in sorted(TECNICOS):
        datos = REGISTROS_PRL.get(tecnico, {}) or {}
        gestion = str(datos.get('estado_gestion','pendiente') or 'pendiente').lower()
        pausado = gestion in ('cita_solicitada','cita_programada')
        if pausado and not incluir_gestionados:
            continue
        valor = datos.get('fecha')
        try:
            fecha = date.fromisoformat(valor)
        except (ValueError, TypeError):
            avisos.append({'tecnico': tecnico, 'centro': TECNICOS[tecnico]['ci'], 'fecha': None, 'dias': None, 'obs': datos.get('obs',''), 'estado_gestion':gestion, 'avisos_pausados':pausado, 'fecha_cita':datos.get('fecha_cita')})
            continue
        dias = (fecha - hoy).days
        if dias <= 60:
            avisos.append({'tecnico': tecnico, 'centro': TECNICOS[tecnico]['ci'], 'fecha': fecha, 'dias': dias, 'obs': datos.get('obs',''), 'estado_gestion':gestion, 'avisos_pausados':pausado, 'fecha_cita':datos.get('fecha_cita')})
    return sorted(avisos, key=lambda x: (999999 if x['dias'] is None else x['dias'], x['tecnico']))

def texto_estado_prl(dias):
    if dias is None:
        return 'SIN FECHA REGISTRADA'
    if dias < 0:
        return f'CADUCADO HACE {abs(dias)} DÍAS'
    if dias == 0:
        return 'CADUCA HOY'
    return f'CADUCA EN {dias} DÍAS'

def siguiente_aviso_prl(dias):
    """Describe el siguiente hito usado por el workflow automático 60/30/15/7."""
    if dias is None:
        return 'Sin aviso automático hasta registrar una fecha'
    if dias < 0:
        return 'Siguiente día laborable (caducado)'
    if dias <= 7:
        return 'Siguiente día laborable (aviso diario)'
    for hito in (60, 30, 15, 7):
        if dias > hito:
            faltan = dias - hito
            return f'En {faltan} día' + ('s' if faltan != 1 else '') + f' · hito {hito} días'
    return 'Siguiente día laborable'

def enviar_resumen_prl_manual():
    avisos = avisos_prl_actuales()
    if not avisos:
        return False, 'No hay reconocimientos PRL que requieran atención en los próximos 60 días.'

    lineas = [
        'GESTIÓN DE TÉCNICOS CI · AVISO PRL FORZADO',
        '',
        f'Fecha de revisión: {date.today():%d/%m/%Y}',
        f'Reconocimientos que requieren atención: {len(avisos)}',
        ''
    ]
    for aviso in avisos:
        lineas.append(aviso['tecnico'])
        lineas.append(f"Centro: {aviso['centro']}")
        lineas.append('Caducidad: ' + (aviso['fecha'].strftime('%d/%m/%Y') if aviso['fecha'] else 'Sin fecha registrada'))
        lineas.append('Estado: ' + texto_estado_prl(aviso['dias']))
        if aviso['dias'] is None or aviso['dias'] <= 30:
            lineas.append('Acción: Gestionar/revisar la cita del reconocimiento.')
        else:
            lineas.append('Acción: Planificar la renovación.')
        if aviso['obs']:
            lineas.append(f"Observaciones: {aviso['obs']}")
        lineas.append('')

    lineas.extend([
        'Próximos avisos automáticos: hitos de 60, 30 y 15 días; aviso diario desde 7 días y mientras permanezca caducado.',
        'La comprobación automática está programada de lunes a viernes mediante GitHub Actions.',
        '',
        'Gestión de Técnicos CI · Indra / RPECII'
    ])
    return enviar_email(
        f"⚠️ PRL · {len(avisos)} reconocimiento{'s' if len(avisos) != 1 else ''} requiere{'n' if len(avisos) != 1 else ''} revisión",
        '\n'.join(lineas)
    )



def notificar_cambio_planificacion(tecnico, tipo, inicio, fin, fechas, desglose, accion_borrar=False):
    """Notifica al técnico tras guardar correctamente una novedad del cuadrante."""
    if not CONFIG_NOTIFICACIONES.get("notificar_tecnicos", True):
        return True, "Registro guardado. Las notificaciones automáticas a técnicos están desactivadas."
    perfil = PERFILES_TECNICOS.get(tecnico, {})
    destinatario = str(perfil.get('correo', '')).strip()
    if not destinatario:
        return False, f'El registro se guardó, pero {tecnico} no tiene Correo Minsait configurado.'

    nombres = {k: v[0] for k, v in LEYENDA.items()}
    nombre_tipo = 'Eliminación de registro' if accion_borrar else nombres.get(tipo, tipo)
    periodo = inicio.strftime('%d/%m/%Y') if inicio == fin else f"{inicio:%d/%m/%Y} al {fin:%d/%m/%Y}"
    lineas = [
        f'Hola {tecnico.split()[0]},', '',
        'Se ha actualizado tu planificación en Gestión de Técnicos CI.', '',
        f'Tipo: {nombre_tipo}',
        f'Periodo: {periodo}',
        f'Días afectados: {len(fechas)}',
    ]
    if tipo in ('HE','HLD','HE+HLD') and not accion_borrar:
        total_he = sum(float(x.get('he', 0)) for x in desglose)
        total_hld = sum(float(x.get('hld', 0)) for x in desglose)
        if total_he: lineas.append(f'HE registradas: {total_he:g} h')
        if total_hld: lineas.append(f'HLD registradas: {total_hld:g} h')
    lineas += ['', f'Registrado por: {st.session_state.get("usuario_actual", "Coordinación")}', '',
               'Este mensaje es informativo. Si detectas algún dato incorrecto, contacta con Coordinación.', '',
               'Gestión de Técnicos CI · Indra / RPECII']
    asunto = f'Gestión Técnicos CI · {nombre_tipo} · {periodo}'
    return enviar_email(asunto, '\n'.join(lineas), destinatario=destinatario)

def verificar_password(password, usuario):
    """Hash: pbkdf2_sha256$600000$sal_hex$hash_hex; o password legado en secrets."""
    encoded = usuario.get('password_hash', '')
    if encoded:
        try:
            algoritmo, rondas, sal, esperado = encoded.split('$')
            if algoritmo != 'pbkdf2_sha256' or not 100000 <= int(rondas) <= 2000000:
                return False
            calculado = hashlib.pbkdf2_hmac('sha256', password.encode(), bytes.fromhex(sal), int(rondas)).hex()
            return hmac.compare_digest(calculado, esperado)
        except (ValueError, TypeError):
            return False
    return bool(usuario.get('password')) and hmac.compare_digest(password.encode(), str(usuario['password']).encode())

usuarios = secreto('usuarios', {})
if not st.session_state.get('autenticado'):
    # v13 · Login corporativo. No modifica la autenticación, solo su presentación.
    st.markdown('''<style>
    [data-testid="stSidebar"]{display:none!important}
    .login-shell{max-width:1120px;margin:5vh auto 0;display:grid;grid-template-columns:1.08fr .92fr;background:#fff;border:1px solid #dce6eb;border-radius:22px;overflow:hidden;box-shadow:0 18px 55px rgba(15,43,56,.10)}
    .login-brand{background:linear-gradient(145deg,#123b49 0%,#07566a 72%,#087c94 100%);padding:52px 48px;color:white;min-height:410px;display:flex;flex-direction:column;justify-content:space-between}
    .login-kicker{font-size:11px;font-weight:800;letter-spacing:.13em;text-transform:uppercase;opacity:.72}
    .login-title{font-size:35px;font-weight:850;letter-spacing:-.035em;line-height:1.08;margin:16px 0 16px}
    .login-copy{font-size:16px;line-height:1.6;max-width:520px;color:rgba(255,255,255,.82)}
    .login-meta{display:flex;gap:9px;flex-wrap:wrap;margin-top:28px}.login-pill{font-size:11px;font-weight:700;padding:6px 10px;border-radius:999px;border:1px solid rgba(255,255,255,.22);background:rgba(255,255,255,.08)}
    .login-foot{font-size:11px;opacity:.62;margin-top:34px}.login-form-head{margin:7px 0 20px}.login-form-head b{font-size:19px;color:#173542}.login-form-head span{display:block;font-size:12px;color:#718493;margin-top:5px}
    div[data-testid="stForm"]{border:1px solid #dce6eb!important;border-radius:16px!important;padding:22px!important;background:#fff!important;box-shadow:0 7px 22px rgba(15,43,56,.045)}
    @media(max-width:850px){.login-shell{display:block;margin-top:1vh}.login-brand{min-height:auto;padding:32px 28px}.login-title{font-size:28px}}
    </style>''', unsafe_allow_html=True)
    login_left, login_right = st.columns([1.08, .92], gap=None)
    with login_left:
        st.markdown('''<div class="login-brand" style="border-radius:22px 0 0 22px;min-height:430px"><div><div class="login-kicker">Operación · Infraestructuras y Sistemas</div><div class="login-title">Gestión Técnicos CI · REPSOL</div><div class="login-copy">Plataforma de planificación y gestión operativa de los Complejos Industriales Repsol</div><div class="login-meta"><span class="login-pill">Planificación CI</span><span class="login-pill">Guardias 12x7</span><span class="login-pill">PRL y recursos</span><span class="login-pill">Informes operativos</span></div></div><div class="login-foot">Uso interno · Indra Group / RPECII</div></div>''', unsafe_allow_html=True)
    with login_right:
        st.markdown('''<div class="login-form-head" style="margin:38px 28px 18px"><b>Acceso a la plataforma</b><span>Identifícate con tus credenciales autorizadas.</span></div>''', unsafe_allow_html=True)
        if not usuarios:
            st.warning('Configura los usuarios en .streamlit/secrets.toml. Se han eliminado las contraseñas de respaldo del código.')
            st.code('[usuarios.coordinador]\nnombre = "Coordinador"\nrol = "Editor"\npassword = "SUSTITUIR_POR_UNA_CLAVE_LARGA_Y_UNICA"', language='toml')
            st.stop()
        with st.form('login'):
            user = st.text_input('Usuario')
            password = st.text_input('Contraseña', type='password')
            entrar = st.form_submit_button('Entrar', type='primary', use_container_width=True)
        if entrar:
            if time.time() < st.session_state.get('bloqueado_hasta', 0):
                st.error('Espera un minuto antes de volver a intentarlo.')
            elif user in usuarios and verificar_password(password, usuarios[user]):
                st.session_state.update(autenticado=True, usuario_actual=usuarios[user].get('nombre', user),
                                        rol_actual=usuarios[user].get('rol', 'Lector'), usuario_id=user, intentos=0)
                st.rerun()
            else:
                st.session_state.intentos = st.session_state.get('intentos', 0) + 1
                if st.session_state.intentos >= 5:
                    st.session_state.bloqueado_hasta = time.time() + 60
                    st.session_state.intentos = 0
                st.error('Credenciales no válidas.')

        st.markdown('<div style="height:6px"></div>', unsafe_allow_html=True)
        with st.expander('¿Has olvidado tu contraseña?'):
            st.caption('Introduce tu correo corporativo. Si corresponde a un usuario registrado, recibirás tus credenciales de acceso por email.')
            with st.form('recuperar_credenciales', clear_on_submit=True):
                correo_recuperacion = st.text_input('Correo corporativo', placeholder='usuario@minsait.com').strip().lower()
                recuperar = st.form_submit_button('Enviar credenciales', use_container_width=True)
            if recuperar:
                ahora = time.time()
                ultimo = float(st.session_state.get('ultima_recuperacion_credenciales', 0) or 0)
                # Respuesta deliberadamente neutra para no revelar qué usuarios existen.
                mensaje_neutro = 'Si el correo corresponde a un usuario registrado, recibirás tus datos de acceso en unos instantes.'
                if ahora - ultimo < 60:
                    st.info('Por seguridad, espera un minuto antes de solicitar otro envío.')
                else:
                    st.session_state.ultima_recuperacion_credenciales = ahora
                    cuenta = None
                    usuario_id = ''
                    for uid, datos_u in usuarios.items():
                        if str(uid).strip().lower() == correo_recuperacion:
                            cuenta, usuario_id = datos_u, str(uid).strip()
                            break
                    if cuenta:
                        clave = str(cuenta.get('password', ''))
                        # Solo las claves almacenadas de forma recuperable pueden enviarse.
                        # Si en el futuro se migra una cuenta a hash, se deberá usar restablecimiento.
                        if clave and not clave.startswith(('pbkdf2_sha256$', 'sha256$')):
                            nombre_u = str(cuenta.get('nombre', usuario_id)).strip() or usuario_id
                            cuerpo = f'''Hola {nombre_u},

Se ha solicitado la recuperación de tus credenciales de acceso a Gestión Técnicos CI · REPSOL.

Usuario: {usuario_id}
Contraseña: {clave}

Por motivos de seguridad, no compartas estas credenciales.

Si no has solicitado esta recuperación, puedes ignorar este mensaje.

Gestión Técnicos CI · REPSOL
Indra Group / RPECII'''
                            # Nunca se muestra al navegador el resultado SMTP específico del destinatario.
                            enviar_email('Recuperación de acceso · Gestión Técnicos CI · REPSOL', cuerpo, destinatario=usuario_id)
                    st.success(mensaje_neutro)
    st.stop()

EDITOR = st.session_state.rol_actual == 'Editor'
# El límite de intentos es por sesión; el despliegue debe restringirse a la organización.

# -------------------- Persistencia compatible y verificable --------------------
ARCHIVOS = [RUTA_BDD, RUTA_FESTIVOS, RUTA_FESTIVOS_META, RUTA_HE, RUTA_CONFIG_ANUAL,
            RUTA_HORARIOS_CI, RUTA_HLD_ANUAL, RUTA_PRL, RUTA_TECNICOS, RUTA_GUARDIAS, RUTA_ACTIVACIONES, RUTA_PERFILES, RUTA_VEHICULOS, RUTA_CONFIG_NOTIFICACIONES, RUTA_SEGUIMIENTO_CI, RUTA_TICKETS_CI, RUTA_SOLICITUDES, RUTA_AUSENCIAS, RUTA_AVISOS_COORD, RUTA_NOTIFICACIONES_LEIDAS, 'auditoria_repsol.json']
TOKEN, GIST = secreto('GITHUB_TOKEN', ''), secreto('GIST_ID', '')
REMOTE = bool(TOKEN and GIST)
HEADERS = {'Authorization': f'Bearer {TOKEN}', 'Accept': 'application/vnd.github+json'}
URL = f'https://api.github.com/gists/{GIST}'
SNAPSHOTS = {}

def descargar_remoto():
    response = requests.get(URL, headers=HEADERS, timeout=15)
    response.raise_for_status()
    files = response.json()['files']
    if any(files.get(n, {}).get('truncated') for n in ARCHIVOS):
        raise ValueError('Un archivo remoto supera el límite de contenido de Gist.')
    return files

if bool(TOKEN) != bool(GIST):
    st.error('Configuración incompleta: GITHUB_TOKEN y GIST_ID deben configurarse juntos.')
    st.stop()
REMOTE_FILES = {}
if REMOTE:
    try:
        REMOTE_FILES = descargar_remoto()
    except (requests.RequestException, ValueError, KeyError):
        st.error('No se han podido leer los datos remotos. Por seguridad, la aplicación no permitirá editar hasta recuperar la conexión.')
        st.stop()

def cargar_json(nombre, defecto):
    try:
        if REMOTE and nombre in REMOTE_FILES:
            raw = REMOTE_FILES[nombre]['content']
        else:
            path = BASE / nombre
            raw = path.read_text(encoding='utf-8') if path.exists() else None
        SNAPSHOTS[nombre] = REMOTE_FILES.get(nombre, {}).get('content') if REMOTE else raw
        return json.loads(raw) if raw is not None else copy.deepcopy(defecto)
    except (ValueError, OSError, KeyError):
        st.error(f'No se puede leer {nombre}. Restaura una copia válida antes de continuar.')
        st.stop()

def escribir_local(nombre, contenido):
    temporal = None
    try:
        with tempfile.NamedTemporaryFile('w', dir=BASE, encoding='utf-8', delete=False) as f:
            temporal = f.name
            f.write(contenido)
            f.flush()
            os.fsync(f.fileno())
        os.replace(temporal, BASE / nombre)
    finally:
        if temporal and os.path.exists(temporal):
            os.unlink(temporal)

def json_text(datos):
    return json.dumps(datos, ensure_ascii=False, indent=2, default=lambda x: x.isoformat() if isinstance(x, date) else str(x))

def _auditoria_cambios(cambios):
    """Resumen seguro: diferencias por archivo, sin duplicar información personal."""
    resultado = []
    for nombre, nuevo in cambios.items():
        if nombre == 'auditoria_repsol.json':
            continue
        anterior_raw = SNAPSHOTS.get(nombre)
        try:
            anterior = json.loads(anterior_raw) if anterior_raw else None
        except (ValueError, TypeError):
            anterior = None
        # No guardar contenido de registros en la auditoría: solo recuentos y huellas.
        texto_nuevo = json_text(nuevo)
        texto_anterior = json_text(anterior) if anterior is not None else ''
        if texto_anterior == texto_nuevo:
            continue
        resultado.append({
            'archivo': nombre,
            'antes_sha256': hashlib.sha256(texto_anterior.encode('utf-8')).hexdigest() if anterior is not None else None,
            'despues_sha256': hashlib.sha256(texto_nuevo.encode('utf-8')).hexdigest(),
            'elementos_antes': len(anterior) if isinstance(anterior, (list, dict)) else None,
            'elementos_despues': len(nuevo) if isinstance(nuevo, (list, dict)) else None,
        })
    return resultado


def _exportar_tabla(nombre, contenido):
    """Convierte un JSON en filas sin perder su estructura (JSON anidado en celdas)."""
    if isinstance(contenido, list):
        filas = contenido
    elif isinstance(contenido, dict):
        filas = [{'clave': k, 'valor': v} for k, v in contenido.items()]
    else:
        filas = [{'valor': contenido}]
    salida = []
    for fila in filas:
        if not isinstance(fila, dict):
            fila = {'valor': fila}
        salida.append({str(k): json_text(v) if isinstance(v, (dict, list, tuple)) else ('' if v is None else str(v)) for k, v in fila.items()})
    return salida


def _crear_exportaciones(datos):
    """Devuelve ZIP JSON, ZIP CSV y Excel. No contiene archivos adjuntos."""
    buf_json, buf_csv, buf_xlsx = io.BytesIO(), io.BytesIO(), io.BytesIO()
    with zipfile.ZipFile(buf_json, 'w', zipfile.ZIP_DEFLATED) as z:
        for nombre, valor in datos.items():
            z.writestr(nombre, json_text(valor))
        manifiesto = {'fecha': datetime.now().isoformat(timespec='seconds'),
                      'archivos': {n: hashlib.sha256(json_text(v).encode('utf-8')).hexdigest() for n, v in datos.items()},
                      'formato': 'Gestion Tecnicos CI - respaldo JSON'}
        z.writestr('MANIFIESTO_SHA256.json', json_text(manifiesto))
    with zipfile.ZipFile(buf_csv, 'w', zipfile.ZIP_DEFLATED) as z:
        for nombre, valor in datos.items():
            filas = _exportar_tabla(nombre, valor)
            columnas = list(dict.fromkeys(k for fila in filas for k in fila)) or ['valor']
            out = io.StringIO()
            writer = csv.DictWriter(out, fieldnames=columnas, delimiter=';', extrasaction='ignore')
            writer.writeheader()
            writer.writerows(filas)
            z.writestr(nombre.replace('.json', '.csv'), '\ufeff'.encode('utf-8').decode('utf-8') + out.getvalue())
    libro = Workbook()
    libro.remove(libro.active)
    indice = libro.create_sheet('Índice')
    indice.append(['Archivo original', 'Hoja', 'Registros'])
    for n, (nombre, valor) in enumerate(datos.items(), start=1):
        hoja_nombre = f'{n:02d}_{nombre.replace("_repsol.json", "").replace(".json", "")}'[:31]
        hoja = libro.create_sheet(hoja_nombre)
        filas = _exportar_tabla(nombre, valor)
        columnas = list(dict.fromkeys(k for fila in filas for k in fila)) or ['valor']
        hoja.append(columnas)
        for fila in filas:
            hoja.append([str(fila.get(c, ''))[:32000] for c in columnas])
        hoja.freeze_panes = 'A2'
        hoja.auto_filter.ref = hoja.dimensions
        for celda in hoja[1]:
            celda.font = Font(bold=True, color='FFFFFF')
            from openpyxl.styles import PatternFill
            celda.fill = PatternFill('solid', fgColor='123B49')
        for col in hoja.columns:
            letra = col[0].column_letter
            hoja.column_dimensions[letra].width = min(55, max(14, max(len(str(c.value or '')) for c in list(col)[:80]) + 2))
        indice.append([nombre, hoja_nombre, len(filas)])
    libro.save(buf_xlsx)
    return buf_json.getvalue(), buf_csv.getvalue(), buf_xlsx.getvalue()


def guardar_cambios(cambios, accion):
    if not EDITOR:
        st.error('La edición está reservada al rol Editor.')
        return False
    evento = {'fecha': datetime.now().isoformat(timespec='seconds'),
              'usuario': st.session_state.usuario_actual, 'accion': accion, 'cambios': _auditoria_cambios(cambios)}
    cambios = dict(cambios)
    cambios['auditoria_repsol.json'] = AUDITORIA + [evento]
    textos = {n: json_text(d) for n, d in cambios.items()}
    try:
        actuales = descargar_remoto() if REMOTE else {}
        for n in cambios:
            actual = actuales.get(n, {}).get('content') if REMOTE else ((BASE/n).read_text(encoding='utf-8') if (BASE/n).exists() else None)
            if actual != SNAPSHOTS.get(n):
                st.error('Los datos han cambiado desde que abriste la pantalla. Recarga y revisa antes de guardar.')
                return False
        if REMOTE:
            response = requests.patch(URL, headers=HEADERS, json={'files': {n: {'content': t} for n, t in textos.items()}}, timeout=15)
            response.raise_for_status()
        for n, contenido in textos.items():
            try:
                escribir_local(n, contenido)
            except OSError:
                if not REMOTE:
                    raise
                st.session_state.aviso_local = 'Guardado remoto correcto, pero no se pudo actualizar la copia local.'
        st.session_state.guardado = 'Sincronizado con el almacenamiento remoto.' if REMOTE else 'Guardado localmente. No hay sincronización remota configurada.'
        return True
    except (requests.RequestException, OSError, ValueError, KeyError):
        st.error('No se pudo confirmar el guardado. Recarga para comprobar el estado antes de reintentar. En modo local, una escritura múltiple puede quedar parcialmente aplicada.')
        return False

def guardar_portal(cambios, accion, modulo='Portal'):
    """Escritura controlada para acciones permitidas a Técnico/Editor sin abrir permisos globales."""
    evento = {'fecha': datetime.now().isoformat(timespec='seconds'),
              'usuario': st.session_state.get('usuario_actual',''), 'accion': accion, 'modulo': modulo, 'cambios': _auditoria_cambios(cambios)}
    cambios = dict(cambios)
    cambios['auditoria_repsol.json'] = AUDITORIA + [evento]
    textos = {n: json_text(d) for n,d in cambios.items()}
    try:
        actuales = descargar_remoto() if REMOTE else {}
        for n in cambios:
            actual = actuales.get(n, {}).get('content') if REMOTE else ((BASE/n).read_text(encoding='utf-8') if (BASE/n).exists() else None)
            if actual != SNAPSHOTS.get(n):
                st.error('Los datos han cambiado desde que abriste la pantalla. Recarga antes de reintentar.')
                return False
        if REMOTE:
            response=requests.patch(URL,headers=HEADERS,json={'files':{n:{'content':t} for n,t in textos.items()}},timeout=15)
            response.raise_for_status()
        for n,contenido in textos.items():
            try: escribir_local(n,contenido)
            except OSError:
                if not REMOTE: raise
        st.session_state.guardado='Cambios guardados correctamente.'
        return True
    except (requests.RequestException,OSError,ValueError,KeyError):
        st.error('No se pudo confirmar el guardado. Recarga y comprueba el estado antes de reintentar.')
        return False

def normalizar_registros(datos):
    result = {}
    for k, val in datos.items():
        parts = k.split('|') if isinstance(k, str) else list(k)
        if len(parts) == 3:
            parts = [2026] + parts
        a, t, m, d = parts
        result[(int(a), t, str(int(m)), str(int(d)))] = val
    return result

# Catálogo dinámico de técnicos. Si tecnicos_repsol.json todavía no existe,
# se usan exactamente los técnicos definidos en esta versión como migración inicial.
# Esto NO modifica los registros históricos: vacaciones, ausencias, HE/HLD y PRL
# continúan identificándose por el mismo nombre del técnico.
TECNICOS = cargar_json(RUTA_TECNICOS, TECNICOS)
for _nombre, _datos in TECNICOS.items():
    _datos.setdefault('activo', True)
    _datos.setdefault('vac_totales', 22)
    _datos.setdefault('vpa_base', 0)
    _datos.setdefault('he_totales', 0.0)

REGISTROS = normalizar_registros(cargar_json(RUTA_BDD, {}))
REGISTROS_HE = cargar_json(RUTA_HE, {})
REGISTROS_PRL = cargar_json(RUTA_PRL, PRL_DEFAULT)
PERFILES_TECNICOS = cargar_json(RUTA_PERFILES, PERFILES_DEFAULT)
VEHICULOS = cargar_json(RUTA_VEHICULOS, VEHICULOS_DEFAULT)
CONFIG_NOTIFICACIONES = cargar_json(RUTA_CONFIG_NOTIFICACIONES, CONFIG_NOTIFICACIONES_DEFAULT)
CONFIG_NOTIFICACIONES.setdefault("notificar_tecnicos", True)
CONFIG_NOTIFICACIONES.setdefault("resumen_coordinacion_semanal", False)
CONFIG_NOTIFICACIONES.setdefault("resumen_coordinacion_mensual", False)
SEGUIMIENTO_CI = cargar_json(RUTA_SEGUIMIENTO_CI, {})
TICKETS_CI = cargar_json(RUTA_TICKETS_CI, [])
if not isinstance(TICKETS_CI, list):
    st.error("Formato no válido en tickets_seguimiento_ci_repsol.json")
    st.stop()
SOLICITUDES = cargar_json(RUTA_SOLICITUDES, [])
AUSENCIAS_CONTROL = cargar_json(RUTA_AUSENCIAS, [])
AVISOS_COORD = cargar_json(RUTA_AVISOS_COORD, [])
NOTIFICACIONES_LEIDAS = cargar_json(RUTA_NOTIFICACIONES_LEIDAS, {})
REGISTROS_GUARDIAS = cargar_json(RUTA_GUARDIAS, [])
ACTIVACIONES_GUARDIA = cargar_json(RUTA_ACTIVACIONES, [])
AUDITORIA = cargar_json('auditoria_repsol.json', [])
FESTIVOS_POR_ANIO = {int(a): {c: [tuple(x) for x in v] for c,v in cs.items()} for a,cs in cargar_json(RUTA_FESTIVOS, FESTIVOS_POR_ANIO_DEFAULT).items()}
FESTIVOS_META = cargar_json(RUTA_FESTIVOS_META, {})
CONFIG_ANUAL_POR_ANIO = {int(a): v for a,v in cargar_json(RUTA_CONFIG_ANUAL, CONFIG_ANUAL_DEFAULT).items()}
HORARIOS_CI_ANUAL = {int(a): cs for a,cs in cargar_json(RUTA_HORARIOS_CI, HORARIOS_CI_DEFAULT).items()}
for cs in HORARIOS_CI_ANUAL.values():
    for v in cs.values():
        for field in ['bolsa_ini', 'bolsa_fin']:
            if isinstance(v.get(field), str) and v[field]:
                v[field] = date.fromisoformat(v[field])
HLD_ANUAL_POR_ANIO = {int(a): cs for a,cs in cargar_json(RUTA_HLD_ANUAL, HLD_ANUAL_DEFAULT).items()}

def serializar_registros(datos):
    return {'|'.join(map(str, k)): v for k,v in datos.items()}

def valor_registro(tecnico, fecha, registros=None):
    return (REGISTROS if registros is None else registros).get((fecha.year, tecnico, str(fecha.month), str(fecha.day)), '')

def tipo_registro(valor):
    return valor.get('tipo', '') if isinstance(valor, dict) else valor

def consumo(tecnico, fecha, valor):
    tipo = tipo_registro(valor)
    v = valor if isinstance(valor, dict) else {}
    jornada = obtener_horas_jornada_real(tecnico, fecha.year, fecha.month, fecha.day)
    return {'V': int(tipo == 'V'), 'VPA': int(tipo == 'VPA'),
            'HE': float(v.get('he_horas', 0)) if tipo == 'HE+HLD' else float(v.get('horas_gastadas', jornada)) if tipo == 'HE' else 0,
            'HLD': float(v.get('hld_horas', 0)) if tipo == 'HE+HLD' else float(v.get('horas_gastadas', jornada)) if tipo == 'HLD' else 0}

def vacaciones_anio_asignadas_al_siguiente(tecnico, anio, registros=None):
    """Días VPA programados en el año siguiente con cargo al saldo del año indicado.

    Se consideran reservados, aunque su fecha de disfrute sea posterior.
    No altera los registros originales ni las vacaciones ordinarias del año siguiente.
    """
    datos = REGISTROS if registros is None else registros
    return sum(
        1 for (a, t, _m, _d), valor in datos.items()
        if a == anio + 1 and t == tecnico and tipo_registro(valor) == 'VPA'
    )

def saldos(tecnico, anio, registros=None):
    total = {'V': 0, 'VPA': 0, 'HE': 0., 'HLD': 0.}
    for (a,t,m,d), val in (REGISTROS if registros is None else registros).items():
        if a == anio and t == tecnico:
            gasto = consumo(t, date(a,int(m),int(d)), val)
            for k in total:
                total[k] += gasto[k]
    asignado = {'V': TECNICOS[tecnico]['vac_totales'], 'VPA': obtener_vpa_totales_tecnico(tecnico, anio),
                'HE': calcular_he_compensadas_totales(tecnico, anio), 'HLD': obtener_hld_totales_tecnico(tecnico, anio)}
    pendientes = {k: round(asignado[k]-total[k], 2) for k in total}
    # Los VPA del año siguiente son vacaciones ya asignadas con cargo al año actual.
    # Se descuentan de los días PENDIENTES, sin falsear el consumo disfrutado en el año.
    pendientes['V'] = round(
        pendientes['V'] - vacaciones_anio_asignadas_al_siguiente(tecnico, anio, registros), 2
    )
    return total, pendientes

def calcular_he_consumidas_horas(tecnico, anio):
    return saldos(tecnico, anio)[0]['HE']

def estado_prl(tecnico):
    valor = REGISTROS_PRL.get(tecnico, {}).get('fecha')
    try:
        fecha = date.fromisoformat(valor)
    except (ValueError, TypeError):
        return 'Sin información', None, None
    dias = (fecha-date.today()).days
    estado = 'Caducado' if dias < 0 else 'Próximo (<30 días)' if dias < 30 else 'Próximo (<60 días)' if dias < 60 else 'Vigente'
    return estado, fecha, dias

def disponibilidad(tecnico, fecha):
    jornada = obtener_horas_jornada_real(tecnico, fecha.year, fecha.month, fecha.day)
    if jornada <= 0:
        return 'No laborable', 0.
    val = valor_registro(tecnico, fecha)
    tipo = tipo_registro(val)
    if not tipo:
        return 'Disponible', jornada
    if tipo in ('HE', 'HLD', 'HE+HLD'):
        gasto = consumo(tecnico, fecha, val)
        resto = max(0., jornada-gasto['HE']-gasto['HLD'])
        return ('Parcial' if resto else 'Ausente'), resto
    return ('Formación' if tipo == 'CF' else 'Ausente'), 0.

CENTROS = sorted({v['ci'] for v in TECNICOS.values()})
logo = BASE/'AF_INDRA_SIM_POS.png'
if logo.exists():
    st.sidebar.image(str(logo), use_container_width=True)
st.sidebar.title('Técnicos CI')

st.markdown(r'''<style>
.section-eyebrow{font-size:.72rem;font-weight:800;letter-spacing:.12em;color:#68808c;margin:20px 0 10px}.seg-card{background:#fff;border:1px solid #d9e3e8;border-radius:14px;padding:15px 17px;box-shadow:0 7px 20px rgba(15,50,65,.035);min-height:145px}.seg-title{font-size:.78rem;font-weight:800;letter-spacing:.08em;color:#0d5869;margin-bottom:8px}.seg-row{display:flex;justify-content:space-between;border-top:1px solid #edf2f4;padding:7px 0;font-size:.84rem}.seg-row span{color:#718692}.seg-row.total{font-weight:800}.seg-week{text-align:center;font-weight:800;color:#607985;padding:8px}.seg-day{position:relative;min-height:92px;background:#f8fafb;border:1px solid #e0e8ec;border-radius:12px;padding:9px 10px;margin-bottom:6px}.seg-day.active{background:#f0fafb;border-color:#86bec9;box-shadow:0 4px 12px rgba(13,88,105,.05)}.seg-num{font-weight:800;color:#102a3a}.seg-origin{position:absolute;right:7px;top:7px;font-size:.56rem;font-weight:800;color:#0d5869;background:#dff1f4;border-radius:20px;padding:2px 6px}.seg-values{font-size:.68rem;margin-top:12px;color:#3d5967}.seg-total{font-size:.62rem;color:#80939d;margin-top:7px}

.seg-kpi{background:#fff;border:1px solid #d9e3e8;border-radius:15px;padding:17px 18px;box-shadow:0 7px 20px rgba(15,50,65,.045);min-height:116px}.seg-kpi .label{font-size:.76rem;color:#607985}.seg-kpi .value{font-size:2rem;line-height:1.1;font-weight:800;color:#102a3a;margin:8px 0}.seg-kpi .sub{font-size:.72rem;color:#8a9aa3}.seg-kpi.total{border-top:4px solid #0d5869}.seg-kpi.p{border-top:4px solid #1b7f8f}.seg-kpi.av{border-top:4px solid #4a7894}.seg-kpi.b{border-top:4px solid #64748b}
.seg-analysis{background:#fff;border:1px solid #d9e3e8;border-radius:15px;padding:16px 18px;box-shadow:0 7px 20px rgba(15,50,65,.035)}.seg-analysis-title{font-weight:800;color:#102a3a;margin-bottom:3px}.seg-analysis-sub{font-size:.72rem;color:#80939d;margin-bottom:12px}.seg-donut-wrap{display:flex;align-items:center;gap:18px}.seg-donut{width:116px;height:116px;border-radius:50%;position:relative;flex:0 0 auto}.seg-donut:after{content:'';position:absolute;inset:24px;background:#fff;border-radius:50%}.seg-donut-center{position:absolute;inset:0;display:flex;align-items:center;justify-content:center;z-index:2;font-weight:800;color:#102a3a}.seg-legend{font-size:.75rem;line-height:1.8}.seg-dot2{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px}.version-card{background:#fff;border:1px solid #d9e3e8;border-radius:15px;padding:18px 20px;margin:10px 0;box-shadow:0 7px 20px rgba(15,50,65,.035)}.version-top{display:flex;justify-content:space-between;gap:12px;align-items:center}.version-name{font-size:1.05rem;font-weight:800;color:#102a3a}.version-date{font-size:.72rem;color:#80939d}.version-tag{display:inline-block;background:#e5f3f5;color:#0d5869;border-radius:20px;padding:4px 9px;font-size:.65rem;font-weight:800;margin-top:7px}.version-body{color:#536c79;font-size:.84rem;margin-top:10px;line-height:1.65}.global-ci{background:#fff;border:1px solid #d9e3e8;border-radius:14px;padding:14px 16px;min-height:120px}.global-ci .name{font-weight:800;color:#0d5869}.global-ci .big{font-size:1.55rem;font-weight:800;color:#102a3a;margin:6px 0}.global-ci .mini{font-size:.72rem;color:#708590}
</style>''', unsafe_allow_html=True)

# v17.1 · rediseño visual de Inicio y navegación (sin cambios en datos)
st.markdown("""<style>
/* Navegación lateral tipo aplicación empresarial */
[data-testid="stSidebar"]{background:linear-gradient(180deg,#102b3b 0%,#153d4e 100%)!important;border-right:0!important;box-shadow:8px 0 32px rgba(5,30,45,.14)!important}
[data-testid="stSidebar"] *{color:#e7f3f6!important}
[data-testid="stSidebar"] [data-testid="stImage"]{background:#fff;border-radius:13px;padding:8px!important;margin:10px 0 18px}
[data-testid="stSidebar"] h1{font-size:1.3rem!important;font-weight:800!important;color:white!important}
[data-testid="stSidebar"] [role="radiogroup"]{gap:5px!important}
[data-testid="stSidebar"] [role="radiogroup"] label{border:1px solid transparent!important;border-radius:12px!important;padding:10px 12px!important;min-height:42px;background:transparent!important}
[data-testid="stSidebar"] [role="radiogroup"] label:hover{background:#ffffff19!important;border-color:#ffffff20!important}
[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked){background:linear-gradient(100deg,#16758a,#1c627a)!important;border-color:#5bafc0!important;box-shadow:0 5px 15px #001c2a35!important}
[data-testid="stSidebar"] [role="radiogroup"] label:has(input:checked) p{font-weight:800!important;color:#fff!important}
[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"]>div{background:#ffffff12!important;border:1px solid #ffffff3b!important;border-radius:10px!important}
[data-testid="stSidebar"] .ci-section-label{color:#a7c6d0!important;letter-spacing:.13em!important;margin-top:16px!important}
[data-testid="stSidebar"] button{background:#ffffff14!important;border-color:#ffffff45!important;color:#fff!important}
/* Página principal */
.stApp{background:radial-gradient(ellipse at 80% 0%,#e7f3f6 0%,transparent 36%),#f3f7f9!important}
.block-container{max-width:1550px!important;padding-top:2.1rem!important}
.ci-v171-hero{background:linear-gradient(115deg,#0c3042 0%,#11546a 63%,#15788b 100%);border-radius:22px;padding:30px 34px;color:#fff;margin:12px 0 24px;box-shadow:0 18px 40px rgba(10,58,75,.17);position:relative;overflow:hidden}
.ci-v171-hero:after{content:'';position:absolute;width:270px;height:270px;border:1px solid #ffffff2b;border-radius:50%;right:-70px;top:-135px;box-shadow:0 0 0 55px #ffffff09,0 0 0 110px #ffffff08}
.ci-v171-hero .eyebrow{font-size:11px;letter-spacing:.18em;font-weight:800;color:#b7e9f0;text-transform:uppercase}
.ci-v171-hero .heading{font-size:clamp(24px,3vw,36px);font-weight:850;letter-spacing:-.04em;margin:9px 0}
.ci-v171-hero .description{font-size:14px;color:#d5e8ed;max-width:730px;line-height:1.7}
.ci-v171-hero .chips{display:flex;gap:8px;flex-wrap:wrap;margin-top:20px}
.ci-v171-hero .chip{padding:6px 11px;background:#ffffff1c;border:1px solid #ffffff2c;border-radius:999px;font-size:11px;font-weight:700;color:white}
.ci-v171-kpi{background:white;border:1px solid #dfebef;border-radius:17px;padding:20px 20px 18px;min-height:146px;box-shadow:0 10px 25px #133a4910;margin:6px 0 16px;position:relative;overflow:hidden}
.ci-v171-kpi:before{content:'';position:absolute;left:0;top:0;bottom:0;width:5px;background:var(--accent,#0f8192)}
.ci-v171-kpi .top{display:flex;justify-content:space-between;align-items:center;color:#5b7380;font-size:12px;font-weight:750}
.ci-v171-kpi .icon{font-size:21px;background:#edf7f9;border-radius:11px;padding:8px}
.ci-v171-kpi .num{font-size:38px;font-weight:850;line-height:1.15;color:#153344;margin-top:9px;letter-spacing:-.055em}
.ci-v171-kpi .foot{font-size:11px;color:#728994;margin-top:8px}
.ci-v171-section{display:flex;align-items:center;justify-content:space-between;border-bottom:1px solid #dce8ed;margin:24px 0 14px;padding-bottom:10px}
.ci-v171-section strong{font-size:17px;color:#173748;letter-spacing:-.02em}
.ci-v171-section span{font-size:11px;color:#66818d;font-weight:700}
@media(max-width:700px){.ci-v171-hero{padding:23px 19px;border-radius:17px}.ci-v171-kpi{min-height:122px;padding:14px}.ci-v171-kpi .num{font-size:30px}}
</style>""",unsafe_allow_html=True)

# v19.6 · Sistema visual unificado: un único conjunto de tokens y componentes
# Se aplica al área autenticada, después de los estilos históricos, para evitar
# diferencias entre pantallas sin modificar la lógica de negocio.
st.markdown("""<style>
:root{
 --ui-navy:#133448;--ui-primary:#11687b;--ui-primary-hover:#0b5365;
 --ui-ink:#193548;--ui-muted:#60788a;--ui-border:#dce7ec;
 --ui-surface:#fff;--ui-soft:#f5f8fa;--ui-radius:14px;
 --ui-shadow:0 3px 14px rgba(19,52,72,.045);
 --ci-primary:var(--ui-primary);--ci-primary-dark:var(--ui-navy);
 --ci-card:var(--ui-surface);--ci-border:var(--ui-border);
 --ci-text:var(--ui-ink);--ci-muted:var(--ui-muted);--ci-radius:var(--ui-radius);
}
.stApp{background:#f4f7f9!important;color:var(--ui-ink)!important}
.block-container{max-width:1480px!important;padding-top:1.55rem!important;padding-bottom:3rem!important}
.block-container h1{font-size:clamp(1.55rem,2.4vw,2rem)!important;font-weight:800!important;color:var(--ui-navy)!important;margin:0 0 .3rem!important}
.block-container h2{font-size:1.28rem!important;font-weight:780!important;color:var(--ui-navy)!important;margin:1.4rem 0 .65rem!important}
.block-container h3{font-size:1.06rem!important;font-weight:750!important;color:var(--ui-navy)!important;margin:1.15rem 0 .55rem!important}
.block-container [data-testid="stMarkdownContainer"] p{line-height:1.55}
.ci-page-intro{display:flex!important;align-items:center!important;justify-content:space-between!important;gap:12px!important;margin:0 0 10px!important;padding:0!important}
.ci-page-intro .eyebrow{color:var(--ui-primary)!important;font-weight:800!important}
.ci-page-intro .context{color:var(--ui-muted)!important}
.ci-statusbar{display:flex!important;align-items:center!important;flex-wrap:wrap!important;gap:8px!important;background:var(--ui-surface)!important;border:1px solid var(--ui-border)!important;border-radius:var(--ui-radius)!important;padding:9px 13px!important;margin:0 0 20px!important;box-shadow:none!important}
.ci-statusitem{font-size:11px!important;color:var(--ui-muted)!important}
.ci-section-label,.section-eyebrow{font-size:11px!important;font-weight:800!important;letter-spacing:.085em!important;color:var(--ui-primary)!important;margin:20px 0 9px!important}
/* Cabeceras de módulos: mismo formato para todos, sin banners dispares */
.ops-hero,.ci-v171-hero,.tech-hero{background:var(--ui-surface)!important;color:var(--ui-ink)!important;border:1px solid var(--ui-border)!important;border-left:4px solid var(--ui-primary)!important;border-radius:var(--ui-radius)!important;box-shadow:var(--ui-shadow)!important;padding:20px 23px!important;margin:8px 0 19px!important;min-height:0!important}
.ops-hero:after,.ci-v171-hero:after{display:none!important}
.ops-hero .k,.ci-v171-hero .eyebrow{color:var(--ui-primary)!important;opacity:1!important;font-size:11px!important;font-weight:800!important}
.ops-hero .t,.ci-v171-hero .heading,.tech-hero .name{color:var(--ui-navy)!important;font-size:clamp(19px,2vw,25px)!important;font-weight:800!important;line-height:1.25!important}
.ops-hero .n,.ci-v171-hero .description,.tech-hero .sub{color:var(--ui-muted)!important;opacity:1!important;font-size:13px!important;line-height:1.55!important}
.ci-v171-hero .chip{background:#eaf3f6!important;border:1px solid var(--ui-border)!important;color:var(--ui-primary)!important}
/* Paneles y tarjetas existentes: bordes, radios y elevación consistentes */
.ci-card,.ci-panel,.ops-card,.seg-card,.seg-kpi,.seg-analysis,.global-ci,.version-card,.ci-v171-kpi,[data-testid="stMetric"],[data-testid="stForm"],[data-testid="stExpander"]{background:var(--ui-surface)!important;border:1px solid var(--ui-border)!important;border-radius:var(--ui-radius)!important;box-shadow:var(--ui-shadow)!important}
.ci-card,.ci-panel,.ops-card,.seg-card,.seg-analysis,.global-ci,.version-card{padding:18px!important}
.seg-kpi,[data-testid="stMetric"],.ci-v171-kpi{padding:16px 18px!important;min-height:108px!important}
.seg-kpi .value,.ci-v171-kpi .num,[data-testid="stMetricValue"]{color:var(--ui-navy)!important;font-weight:800!important;letter-spacing:-.03em!important}
.seg-kpi .label,.seg-kpi .sub,.ci-v171-kpi .top,.ci-v171-kpi .foot,[data-testid="stMetricLabel"]{color:var(--ui-muted)!important}
/* Formularios y filtros */
[data-testid="stForm"]{padding:18px!important}
[data-testid="stWidgetLabel"] p{font-size:12px!important;font-weight:700!important;color:var(--ui-ink)!important}
[data-baseweb="select"]>div,[data-baseweb="input"]>div,[data-testid="stDateInput"]>div>div,textarea{border-radius:10px!important;border-color:var(--ui-border)!important;background:#fff!important}
.stButton>button,.stDownloadButton>button,[data-testid="stFormSubmitButton"]>button{border-radius:10px!important;min-height:40px!important;font-weight:700!important;box-shadow:none!important;transition:background .15s,border-color .15s!important}
button[kind="primary"],button[data-testid="stBaseButton-primary"]{background:var(--ui-primary)!important;border-color:var(--ui-primary)!important;color:#fff!important}
button[kind="primary"]:hover,button[data-testid="stBaseButton-primary"]:hover{background:var(--ui-primary-hover)!important;border-color:var(--ui-primary-hover)!important}
/* Pestañas, desplegables y tablas */
[data-testid="stTabs"] [data-baseweb="tab-list"]{display:flex!important;gap:4px!important;overflow-x:auto!important;flex-wrap:nowrap!important;background:#edf3f6!important;border:1px solid var(--ui-border)!important;border-radius:11px!important;padding:5px!important}
[data-testid="stTabs"] [data-baseweb="tab"]{height:40px!important;flex-shrink:0!important;border-radius:8px!important;padding:0 13px!important;color:var(--ui-muted)!important;font-weight:700!important}
[data-testid="stTabs"] [aria-selected="true"]{background:#fff!important;color:var(--ui-primary)!important;box-shadow:0 1px 5px #16394b18!important}
[data-testid="stExpander"]{overflow:hidden!important;margin:8px 0!important}
[data-testid="stExpander"] summary{padding:12px 15px!important;color:var(--ui-navy)!important;font-weight:750!important}
[data-testid="stDataFrame"],div[data-testid="stTable"]{border:1px solid var(--ui-border)!important;border-radius:12px!important;overflow:hidden!important;background:#fff!important}
[data-testid="stAlert"]{border-radius:11px!important}
[data-testid="stDialog"] div[role="dialog"]{border-radius:var(--ui-radius)!important;border:1px solid var(--ui-border)!important}
/* Navegación consistente y sin etiquetas de versión antiguas */
[data-testid="stSidebar"]{background:var(--ui-navy)!important}
[data-testid="stSidebar"] .stButton>button{min-height:41px!important;text-align:left!important;border-radius:10px!important}
[data-testid="stSidebar"] .ci-section-label{color:#a7c8d3!important;margin:17px 0 7px!important}
@media(max-width:768px){
 .block-container{padding:1rem .85rem 2rem!important}
 .ci-page-intro{align-items:flex-start!important;flex-wrap:wrap!important}
 .ci-statusbar{gap:4px!important;padding:8px!important}
 .ops-hero,.ci-v171-hero,.tech-hero{padding:15px 16px!important;margin:7px 0 14px!important}
 .ci-card,.ci-panel,.ops-card,.seg-card,.seg-analysis,.global-ci,.version-card{padding:13px!important}
 [data-testid="stForm"]{padding:12px!important}
 [data-testid="stTabs"] [data-baseweb="tab"]{padding:0 10px!important}
}
@media(prefers-reduced-motion:reduce){.stButton>button,.stDownloadButton>button{transition:none!important}}
</style>""",unsafe_allow_html=True)

# v17.2 · Navegación agrupada por funciones y persistente por sesión.
ES_TECNICO = st.session_state.rol_actual == 'Tecnico'
GRUPOS_MENU = (
    [('MI ESPACIO', [('🏠 Inicio', 'Inicio'), ('🔔 Notificaciones', 'Notificaciones'), ('📨 Solicitudes', 'Solicitudes'), ('📎 Mis justificantes', 'Mis justificantes')]),
      ('OPERATIVA', [('📅 Cuadrante', 'Cuadrante'), ('🛡️ Guardias', 'Guardias'), ('🖥️ Seguimiento CI', 'Seguimiento CI')]),
      ('CONSULTA', [('👥 Técnicos', 'Técnicos')])]
    if ES_TECNICO else
    [('PANEL PRINCIPAL', [('🏠 Inicio', 'Inicio'), ('🔔 Notificaciones', 'Notificaciones')]),
      ('OPERATIVA', [('📅 Cuadrante', 'Cuadrante'), ('📋 Control de ausencias', 'Control de ausencias'), ('🛡️ Guardias', 'Guardias'), ('🖥️ Seguimiento CI', 'Seguimiento CI'), ('⏱️ Horas extra', 'Horas extra')]),
      ('PERSONAL', [('📨 Solicitudes', 'Solicitudes'), ('👥 Técnicos', 'Técnicos'), ('📢 Avisos', 'Avisos')]),
      ('ADMINISTRACIÓN', [('📊 Informes', 'Informes'), ('⚙️ Configuración', 'Configuración'), ('🧩 Versiones', 'Versiones')])]
)
permitidas = {dest for _, items in GRUPOS_MENU for _, dest in items}
if st.session_state.get('v172_pagina') not in permitidas:
    st.session_state['v172_pagina'] = 'Inicio'
st.sidebar.markdown('<div class="ci-section-label">NAVEGACIÓN</div>', unsafe_allow_html=True)
for titulo_grupo, entradas in GRUPOS_MENU:
    st.sidebar.markdown(f'<div class="ci-section-label" style="margin-top:16px">{titulo_grupo}</div>', unsafe_allow_html=True)
    for etiqueta, destino in entradas:
        seleccionado = st.session_state['v172_pagina'] == destino
        if st.sidebar.button(('▸ ' if seleccionado else '   ') + etiqueta,
                             key=f'v172_nav_{destino}', use_container_width=True,
                             type='primary' if seleccionado else 'secondary'):
            st.session_state['v172_pagina'] = destino
            st.rerun()
pagina = st.session_state['v172_pagina']
dd_anio = st.sidebar.selectbox('Año', ANOS_DISPONIBLES, index=ANOS_DISPONIBLES.index(date.today().year) if date.today().year in ANOS_DISPONIBLES else 0)
if ES_TECNICO:
    _tec_login = str(usuarios.get(st.session_state.get('usuario_id',''),{}).get('tecnico','')).strip()
    _ci_login = TECNICOS.get(_tec_login,{}).get('ci')
    centro = _ci_login if _ci_login in CENTROS else 'Todos'
    st.sidebar.caption(f"CI vinculado · {centro}")
else:
    centro = st.sidebar.selectbox('Centro', ['Todos'] + CENTROS)
visibles = [t for t,v in TECNICOS.items() if v.get('activo', True) and (centro == 'Todos' or v['ci'] == centro)]
st.sidebar.divider()
st.sidebar.caption(f'{st.session_state.usuario_actual} · {st.session_state.rol_actual}')
st.sidebar.caption('Datos remotos conectados' if REMOTE else 'Almacenamiento local')
if st.sidebar.button('Cerrar sesión', use_container_width=True):
    st.session_state.clear()
    st.rerun()
if 'guardado' in st.session_state:
    st.success(st.session_state.pop('guardado'))
if 'aviso_local' in st.session_state:
    st.warning(st.session_state.pop('aviso_local'))
if 'aviso_email_planificacion' in st.session_state:
    nivel, mensaje = st.session_state.pop('aviso_email_planificacion')
    if nivel == 'success':
        st.success('📧 ' + mensaje)
    else:
        st.warning('📧 ' + mensaje)
st.title(pagina)
st.markdown(f'<div class="ci-page-intro"><div><div class="eyebrow">Gestión operativa CI</div><div class="context">{escape(centro)} · Ejercicio {dd_anio}</div></div><span class="ci-badge info">{escape(st.session_state.rol_actual)}</span></div>', unsafe_allow_html=True)
st.markdown(
    f'<div class="ci-statusbar">'
    f'<span class="ci-statusitem"><span class="ci-dot"></span>{"Datos remotos conectados" if REMOTE else "Almacenamiento local"}</span>'
    f'<span class="ci-sep"></span><span class="ci-statusitem">👥 {len(visibles)} técnico{"s" if len(visibles) != 1 else ""}</span>'
    f'<span class="ci-sep"></span><span class="ci-statusitem">📍 {escape(centro)}</span>'
    f'<span class="ci-sep"></span><span class="ci-statusitem">📅 {dd_anio}</span>'
    f'<span class="ci-sep"></span><span class="ci-statusitem">{escape(st.session_state.usuario_actual)} · {escape(st.session_state.rol_actual)}</span>'
    f'</div>', unsafe_allow_html=True)

def tabla(datos):
    if datos:
        st.dataframe(pd.DataFrame(datos), use_container_width=True, hide_index=True)
    else:
        st.info('No hay registros para esta selección.')

def aviso_prl_visual(tecnico):
    estado, fecha, dias = estado_prl(tecnico)
    if dias is None:
        return 3, 'neutral', 'SIN INFORMACIÓN', 'Completar la fecha del reconocimiento.'
    if dias < 0:
        return 0, 'danger', f'CADUCADO HACE {abs(dias)} DÍAS', 'Revisar la situación y gestionar la renovación.'
    if dias < 30:
        return 1, 'danger', 'CADUCA HOY' if dias == 0 else f'CADUCA EN {dias} DÍAS', 'Gestionar la cita del reconocimiento.'
    if dias < 60:
        return 2, 'warning', f'CADUCA EN {dias} DÍAS', 'Planificar la renovación.'
    return 4, 'success', 'VIGENTE', 'Sin actuaciones próximas.'

def tecnico_sesion():
    return str(usuarios.get(st.session_state.get('usuario_id',''),{}).get('tecnico','')).strip()

def correo_tecnico(tecnico):
    perfil=str(PERFILES_TECNICOS.get(tecnico,{}).get('correo','')).strip()
    if perfil: return perfil
    for uid,u in usuarios.items():
        if str(u.get('tecnico','')).strip()==tecnico and '@' in str(uid): return str(uid).strip()
    return ''

def _id_estable(*partes):
    return hashlib.sha256('|'.join(map(str,partes)).encode()).hexdigest()[:18]

def avisos_coord_visibles(tecnico):
    hoy=date.today(); ci=TECNICOS.get(tecnico,{}).get('ci',''); out=[]
    for a in AVISOS_COORD:
        if not a.get('activo',True): continue
        cad=_parse_fecha_iso(a.get('caduca'))
        if cad and cad<hoy: continue
        destino=a.get('destino','Todos')
        tecnicos=a.get('tecnicos',[]) or []
        if destino=='Todos' or destino==ci or tecnico in tecnicos:
            out.append(a)
    return sorted(out,key=lambda x:(not x.get('importante',False),x.get('creado','')),reverse=False)

def notificaciones_usuario(tecnico=None):
    hoy=date.today(); items=[]
    if tecnico:
        estado,f,dias=estado_prl(tecnico)
        if dias is None or dias<=60:
            txt='Tu PRL no tiene fecha registrada.' if dias is None else ('Tu PRL está caducado.' if dias<0 else f'Tu PRL caduca en {dias} días.')
            items.append({'id':_id_estable('prl',tecnico,f),'nivel':'danger' if dias is None or dias<30 else 'warning','titulo':'PRL','texto':txt})
        futuras=[]
        for ini,fin in periodos_guardia_reales(REGISTROS_GUARDIAS,tecnico=tecnico):
            if fin>=hoy: futuras.append((ini,fin))
        futuras.sort()
        if futuras:
            ini,fin=futuras[0]
            if ini<=hoy<=fin: txt=f'Tienes una guardia activa hasta el {fin:%d/%m/%Y}.'
            else: txt=f'Tu próxima guardia comienza el {ini:%d/%m/%Y} y finaliza el {fin:%d/%m/%Y}.'
            items.append({'id':_id_estable('guardia',tecnico,ini,fin),'nivel':'info','titulo':'Guardia','texto':txt})
        for a in avisos_coord_visibles(tecnico):
            items.append({'id':str(a.get('id')),'nivel':'danger' if a.get('importante') else 'info','titulo':a.get('titulo','Aviso de Coordinación'),'texto':a.get('mensaje','')})
        for sol in SOLICITUDES:
            if sol.get('tecnico')==tecnico and sol.get('estado') in ('Aprobada','Rechazada'):
                items.append({'id':_id_estable('sol',sol.get('id'),sol.get('estado')),'nivel':'success' if sol.get('estado')=='Aprobada' else 'danger','titulo':f"Solicitud {sol.get('estado','').lower()}",'texto':f"{sol.get('tipo')} · {sol.get('desde')} a {sol.get('hasta')}"})
    else:
        pend=sum(1 for x in SOLICITUDES if x.get('estado')=='Pendiente')
        if pend: items.append({'id':_id_estable('pendientes',pend),'nivel':'warning','titulo':'Solicitudes pendientes','texto':f'Tienes {pend} solicitud(es) pendientes de revisión.'})
        prl=avisos_prl_actuales()
        if prl: items.append({'id':_id_estable('prl-global',date.today(),len(prl)),'nivel':'warning','titulo':'PRL por revisar','texto':f'{len(prl)} reconocimiento(s) requieren atención.'})
    return items

def _clasificar_notificacion(n, es_editor=False):
    titulo=str(n.get('titulo','')).lower(); texto=str(n.get('texto','')).lower(); nivel=str(n.get('nivel','info'))
    todo=f'{titulo} {texto}'
    if 'solicitud' in todo: categoria='Solicitudes'
    elif 'prl' in todo or 'reconocimiento' in todo: categoria='PRL'
    elif 'guardia' in todo: categoria='Guardias'
    elif 'seguimiento' in todo: categoria='Seguimiento CI'
    elif 'coordin' in todo or 'imputacion' in todo or 'imputación' in todo: categoria='Avisos'
    else: categoria='Sistema'
    requiere = bool(es_editor and (('pendiente' in todo and 'solicitud' in todo) or categoria=='PRL'))
    if not es_editor: requiere = bool(nivel=='danger' and categoria in ('PRL','Avisos'))
    prioridad = 0 if requiere else (1 if nivel in ('danger','warning') else 2)
    return categoria, requiere, prioridad

def render_centro_notificaciones(tecnico=None):
    uid=str(st.session_state.get('usuario_id') or st.session_state.get('usuario_actual',''))
    leidas=set(NOTIFICACIONES_LEIDAS.get(uid,[]) or [])
    items=notificaciones_usuario(tecnico); es_editor = tecnico is None; enriquecidas=[]
    for n in items:
        x=dict(n); cat,requiere,prio=_clasificar_notificacion(x,es_editor)
        x['categoria']=cat; x['requiere']=requiere; x['prioridad']=prio; x['nueva']=x['id'] not in leidas; enriquecidas.append(x)
    enriquecidas.sort(key=lambda x:(x['prioridad'], not x['nueva'], str(x.get('titulo',''))))
    no_leidas=[x for x in enriquecidas if x['nueva']]; requieren=[x for x in enriquecidas if x['requiere']]
    pendientes=[x for x in enriquecidas if x['nivel'] in ('warning','danger') and not x['requiere']]; resueltas=[x for x in enriquecidas if not x['nueva']]
    st.markdown('''<style>
    .notif-head{background:#fff;border:1px solid #dce5ea;border-radius:15px;padding:17px 18px;box-shadow:0 5px 18px rgba(15,43,56,.045);margin:4px 0 12px}
    .notif-title{font-size:16px;font-weight:850;color:#102f3c}.notif-note{font-size:12px;color:#708894;margin-top:5px}
    .notif-card{background:#fff;border:1px solid #dce5ea;border-left:4px solid #8aa2ad;border-radius:13px;padding:13px 15px;margin:8px 0;box-shadow:0 3px 12px rgba(15,43,56,.035)}
    .notif-card.danger{border-left-color:#c24141}.notif-card.warning{border-left-color:#d79516}.notif-card.success{border-left-color:#29965c}.notif-card.info{border-left-color:#1485a0}
    .notif-card .nt{font-size:11px;font-weight:850;letter-spacing:.055em;text-transform:uppercase;color:#526f7d;margin-bottom:5px}.notif-card .nb{font-size:13px;color:#263f4b}
    .notif-chip{display:inline-block;border-radius:999px;padding:3px 8px;margin-left:6px;font-size:10px;font-weight:800;border:1px solid #d9e2e7;background:#f7fafb;color:#49636f}
    .notif-chip.new{background:#fff8e7;border-color:#f1ce70;color:#8a6507}.notif-chip.action{background:#fff0f0;border-color:#e8a0a0;color:#a22f2f}
    </style>''',unsafe_allow_html=True)
    titulo_centro='Centro de control' if es_editor else 'Centro de notificaciones'
    nota_centro='Prioriza solicitudes, PRL y avisos operativos que requieren actuación.' if es_editor else 'Tus avisos personales, solicitudes, guardias, PRL y comunicaciones de Coordinación.'
    st.markdown(f'<div class="notif-head"><div class="notif-title">🔔 {titulo_centro} <span class="notif-chip new">{len(no_leidas)} sin leer</span></div><div class="notif-note">{nota_centro}</div></div>',unsafe_allow_html=True)
    c1,c2,c3,c4=st.columns(4)
    metricas=[(('🔴 Requieren acción' if es_editor else '🔴 Atención'),len(requieren)),('🟠 Pendientes',len(pendientes)),('🔔 Sin leer',len(no_leidas)),('✓ Leídas',len(resueltas))]
    for c,(lab,val) in zip((c1,c2,c3,c4),metricas): c.metric(lab,val)
    cats=['Todas','Sin leer'] + (['Requieren acción'] if es_editor else []) + ['Solicitudes','Guardias','PRL','Avisos']
    filtro=st.radio('Filtrar notificaciones',cats,horizontal=True,key=f'notif_filtro_{uid}_{"ed" if es_editor else "tec"}',label_visibility='collapsed')
    visibles=[]
    for n in enriquecidas:
        if filtro=='Sin leer' and not n['nueva']: continue
        if filtro=='Requieren acción' and not n['requiere']: continue
        if filtro not in ('Todas','Sin leer','Requieren acción') and n['categoria']!=filtro: continue
        visibles.append(n)
    if not enriquecidas:
        st.success('No hay notificaciones activas.'); return
    if not visibles: st.info('No hay notificaciones en este filtro.')
    else:
        activas=[x for x in visibles if x['nueva'] or x['requiere']]; anteriores=[x for x in visibles if x not in activas]
        for n in activas:
            chips=(f'<span class="notif-chip new">NUEVA</span>' if n['nueva'] else '') + (f'<span class="notif-chip action">REQUIERE ACCIÓN</span>' if n['requiere'] else '')
            st.markdown(f'<div class="notif-card {escape(str(n.get("nivel","info")))}"><div class="nt">{escape(n["categoria"])} · {escape(n["titulo"])} {chips}</div><div class="nb">{escape(n["texto"])}</div></div>',unsafe_allow_html=True)
        if anteriores:
            with st.expander(f'🗂️ Notificaciones anteriores ({len(anteriores)})',expanded=False):
                for n in anteriores:
                    st.markdown(f'<div class="notif-card {escape(str(n.get("nivel","info")))}"><div class="nt">{escape(n["categoria"])} · {escape(n["titulo"])}</div><div class="nb">{escape(n["texto"])}</div></div>',unsafe_allow_html=True)
    if no_leidas and st.button('✓ Marcar todas como leídas',key=f'leer_{uid}'):
        nuevo=copy.deepcopy(NOTIFICACIONES_LEIDAS); nuevo[uid]=sorted(leidas|{x['id'] for x in enriquecidas})[-250:]
        if guardar_portal({RUTA_NOTIFICACIONES_LEIDAS:nuevo},'Notificaciones marcadas como leídas','Notificaciones'): st.rerun()

def render_notificaciones():
    if ES_TECNICO:
        t=tecnico_sesion()
        if not t or t not in TECNICOS:
            st.error('La cuenta no tiene un técnico válido vinculado. Revisa la configuración de usuarios.')
            return
        st.markdown(f'<div class="ops-hero"><div class="k">Portal del Técnico · {escape(TECNICOS[t]["ci"])}</div><div class="t">Centro de notificaciones</div><div class="n">Avisos personales, solicitudes, guardias, PRL y comunicaciones de Coordinación.</div></div>',unsafe_allow_html=True)
        render_centro_notificaciones(t)
    else:
        st.markdown('<div class="ops-hero"><div class="k">Coordinación · Centro de control</div><div class="t">Notificaciones</div><div class="n">Prioriza solicitudes, PRL y avisos operativos que requieren actuación.</div></div>',unsafe_allow_html=True)
        render_centro_notificaciones(None)

def render_mi_espacio():
    t=tecnico_sesion()
    if not t or t not in TECNICOS:
        st.error('La cuenta no tiene un técnico válido vinculado. Revisa la configuración de usuarios.'); return
    ci=TECNICOS[t]['ci']; hoy=date.today(); consumido,saldo=saldos(t,hoy.year)
    st.markdown(f'<div class="ops-hero"><div class="k">Portal del Técnico · {escape(ci)}</div><div class="t">Hola, {escape(t.split()[0])}</div><div class="n">Tu planificación, guardias, saldos, PRL, recursos y comunicaciones en un único espacio.</div></div>',unsafe_allow_html=True)
    proximas=[]
    for (a,n,m,d),val in REGISTROS.items():
        if n==t:
            f=date(a,int(m),int(d)); tp=tipo_registro(val)
            if f>=hoy and tp in ('V','VPA'): proximas.append((f,tp))
    proximas.sort(); vac_txt='Sin vacaciones próximas' if not proximas else f'{proximas[0][0]:%d/%m/%Y} · {LEYENDA[proximas[0][1]][0]}'
    guards=[]
    for ini,fin in periodos_guardia_reales(REGISTROS_GUARDIAS,tecnico=t):
        if fin>=hoy: guards.append((ini,fin))
    guards.sort(); guard_txt='Sin guardia próxima' if not guards else (f'Activa hasta {guards[0][1]:%d/%m/%Y}' if guards[0][0]<=hoy<=guards[0][1] else f'{guards[0][0]:%d/%m}–{guards[0][1]:%d/%m/%Y}')
    est,fp,dias=estado_prl(t); perfil=PERFILES_TECNICOS.get(t,{}) or {}; matricula=perfil.get('matricula',''); veh=VEHICULOS.get(matricula,{}) if matricula else {}
    cards=[('Próximas vacaciones',vac_txt,'📅'),('Próxima guardia',guard_txt,'🛡️'),('HLD disponibles',f"{saldo['HLD']:g} h",'⏱️'),('HE disponibles',f"{saldo['HE']:g} h",'⚡'),('PRL',f"{fp:%d/%m/%Y}" if fp else 'Sin fecha','🩺'),('Vehículo',f"{matricula} · {veh.get('modelo','')}" if matricula else 'Sin vehículo','🚐')]
    cols=st.columns(3)
    for i,(lab,val,ico) in enumerate(cards): cols[i%3].markdown(f'<div class="seg-kpi"><div class="label">{ico} {escape(lab)}</div><div style="font-size:1.15rem;font-weight:800;color:#102a3a;margin:12px 0">{escape(str(val))}</div><div class="sub">{escape(ci)}</div></div>',unsafe_allow_html=True)
    st.markdown('<div class="ci-section-label">ESTA SEMANA</div>',unsafe_allow_html=True)
    lunes=hoy-timedelta(days=hoy.weekday()); filas=[]
    for i in range(7):
        f=lunes+timedelta(days=i); val=valor_registro(t,f); tp=tipo_registro(val); estado,h=disponibilidad(t,f)
        guard=any(ini<=f<=fin for ini,fin in periodos_guardia_reales(REGISTROS_GUARDIAS,tecnico=t))
        filas.append({'Día':f.strftime('%a %d/%m'),'Planificación':LEYENDA.get(tp,(tp or 'Sin novedad',''))[0],'Disponibilidad':estado,'Guardia':'Sí' if guard else '—'})
    tabla(filas)
    st.markdown('<div class="ci-section-label">ACTIVIDAD RECIENTE</div>',unsafe_allow_html=True)
    acts=[]
    for a in reversed(AUDITORIA):
        txt=str(a.get('accion',''))
        if t.lower() in txt.lower() or str(a.get('tecnico',''))==t:
            acts.append({'Fecha':str(a.get('fecha','')).replace('T',' '),'Actividad':txt,'Usuario':a.get('usuario','')})
        if len(acts)>=8: break
    tabla(acts)

def _crear_registros_solicitud(sol):
    tipo=sol.get('tipo'); t=sol.get('tecnico'); ini=_parse_fecha_iso(sol.get('desde')); fin=_parse_fecha_iso(sol.get('hasta'))
    if tipo not in ('Vacaciones','Vacaciones año anterior','VPA','HLD','Consumir HE','HLD + HE') or not ini or not fin:
        return None,'La solicitud no genera automáticamente cuadrante.'
    codigo={'Vacaciones':'V','Vacaciones año anterior':'VPA','VPA':'VPA','HLD':'HLD','Consumir HE':'HE','HLD + HE':'HE+HLD'}[tipo]
    fechas=[ini+timedelta(days=i) for i in range((fin-ini).days+1)]
    fechas=[f for f in fechas if obtener_horas_jornada_real(t,f.year,f.month,f.day)>0]
    propuesta=copy.deepcopy(REGISTROS)
    for f in fechas:
        k=(f.year,t,str(f.month),str(f.day)); jornada=float(obtener_horas_jornada_real(t,f.year,f.month,f.day))
        existente=tipo_registro(propuesta.get(k,''))
        if existente:
            return None,f'El {f:%d/%m/%Y} ya tiene planificación ({LEYENDA.get(existente,(existente,""))[0]}).'
        if codigo=='HE+HLD':
            he=float(sol.get('he_horas_dia',0) or 0); hld=float(sol.get('hld_horas_dia',0) or 0)
            if he<0 or hld<0 or he+hld<=0 or he+hld>jornada+1e-9:
                return None,f'Distribución HE/HLD inválida el {f:%d/%m}: {he:g}+{hld:g} h, jornada {jornada:g} h.'
            propuesta[k]={'tipo':'HE+HLD','he_horas':he,'hld_horas':hld,'anio':f.year,'tec':t}
        elif codigo in ('HLD','HE'):
            horas=jornada if sol.get('jornada_completa', False) else float(sol.get('horas_dia') or jornada)
            if horas<=0 or horas>jornada:
                return None,f'{codigo} inválidas el {f:%d/%m}: {horas:g} h sobre jornada {jornada:g} h.'
            propuesta[k]={'tipo':codigo,'horas_gastadas':horas,'anio':f.year,'tec':t}
        else:
            propuesta[k]=codigo
    _,saldo=saldos(t,ini.year,propuesta)
    claves=('V','VPA','HLD','HE')
    if any(saldo[x]<-1e-9 for x in claves):
        return None,'La aprobación superaría el saldo disponible del técnico.'
    # Una reserva VPA en el año siguiente también debe respetar el saldo del año origen.
    if codigo == 'VPA' and ini.year > ANOS_DISPONIBLES[0]:
        _, saldo_origen = saldos(t, ini.year - 1, propuesta)
        if saldo_origen['V'] < -1e-9:
            return None,'Las vacaciones del año anterior ya están totalmente consumidas o asignadas.'
    unidad='hora(s)' if codigo in ('HLD','HE','HE+HLD') else 'día(s) laborable(s)'
    cantidad=sum((float(obtener_horas_jornada_real(t,f.year,f.month,f.day)) if sol.get('jornada_completa', False) else float(sol.get('horas_dia') or obtener_horas_jornada_real(t,f.year,f.month,f.day))) for f in fechas) if codigo in ('HLD','HE') else (len(fechas)*(float(sol.get('he_horas_dia',0))+float(sol.get('hld_horas_dia',0))) if codigo=='HE+HLD' else len(fechas))
    return propuesta,f'{cantidad:g} {unidad} incorporados al cuadrante.'

def _cancelar_registros_solicitud(sol_cancelacion):
    origen_id=sol_cancelacion.get('solicitud_origen')
    origen=next((x for x in SOLICITUDES if x.get('id')==origen_id),None)
    if not origen: return None,None,'No se encuentra la solicitud original.'
    if origen.get('estado')!='Aprobada': return None,None,'La solicitud original ya no está en estado Aprobada.'
    t=origen.get('tecnico'); ini=_parse_fecha_iso(origen.get('desde')); fin=_parse_fecha_iso(origen.get('hasta'))
    mapa={'Vacaciones':'V','Vacaciones año anterior':'VPA','VPA':'VPA','HLD':'HLD','Consumir HE':'HE','HLD + HE':'HE+HLD'}
    esperado=mapa.get(origen.get('tipo'))
    if not esperado or not ini or not fin: return None,None,'Este tipo de solicitud no admite cancelación automática.'
    propuesta=copy.deepcopy(REGISTROS); retirados=0
    for i in range((fin-ini).days+1):
        f=ini+timedelta(days=i); k=(f.year,t,str(f.month),str(f.day))
        if tipo_registro(propuesta.get(k,''))==esperado:
            propuesta.pop(k,None); retirados+=1
    if retirados==0: return None,None,'No se encontraron registros coincidentes en el cuadrante; no se ha modificado nada.'
    return propuesta,origen,f'{retirados} registro(s) retirados del cuadrante y saldo restituido.'

def _estado_solicitud_visual(estado):
    return {'Aprobada':'🟢 Aprobada','Pendiente':'🟡 Pendiente','Rechazada':'🔴 Rechazada','Cancelación pendiente':'🟠 Cancelación pendiente','Cancelada':'⚫ Cancelada'}.get(estado,estado or '—')

def _resumen_saldo_solicitud(tecnico, tipo, desde, hasta, horas_dia=0.0, jornada_completa=False):
    mapa = {"Vacaciones":"V", "Vacaciones año anterior":"VPA", "HLD":"HLD", "Consumir HE":"HE"}
    codigo = mapa[tipo]; anio = desde.year
    _, saldo = saldos(tecnico, anio)
    saldo_actual = float(saldo.get(codigo, 0) or 0)
    def consumo_sol(sol):
        ini=_parse_fecha_iso(sol.get("desde")); fin=_parse_fecha_iso(sol.get("hasta"))
        if not ini or not fin or ini.year != anio: return 0.0
        ini=max(ini,date(anio,1,1)); fin=min(fin,date(anio,12,31))
        if fin < ini: return 0.0
        fs=[ini+timedelta(days=i) for i in range((fin-ini).days+1)]
        fs=[f for f in fs if obtener_horas_jornada_real(tecnico,f.year,f.month,f.day)>0]
        if codigo in ("HLD","HE"):
            h=float(sol.get("horas_dia") or 0)
            if sol.get("jornada_completa", False):
                return sum(float(obtener_horas_jornada_real(tecnico,f.year,f.month,f.day)) for f in fs)
            return sum(h if h>0 else float(obtener_horas_jornada_real(tecnico,f.year,f.month,f.day)) for f in fs)
        return float(len(fs))
    reservado=sum(consumo_sol(x) for x in SOLICITUDES if x.get("tecnico")==tecnico and x.get("estado")=="Pendiente" and not x.get("solicitud_origen") and mapa.get(x.get("tipo"))==codigo)
    fs=[] if hasta<desde else [desde+timedelta(days=i) for i in range((hasta-desde).days+1)]
    fs=[f for f in fs if f.year==anio and obtener_horas_jornada_real(tecnico,f.year,f.month,f.day)>0]
    if codigo in ("HLD","HE"):
        solicitado=sum(float(obtener_horas_jornada_real(tecnico,f.year,f.month,f.day)) if jornada_completa else float(horas_dia) for f in fs); unidad="h"
    else:
        solicitado=float(len(fs)); unidad="días"
    disponible=round(saldo_actual-reservado,2); restante=round(disponible-solicitado,2)
    return {"saldo_actual":round(saldo_actual,2),"reservado":round(reservado,2),"disponible":disponible,"solicitado":round(solicitado,2),"restante":restante,"unidad":unidad,"valido":hasta>=desde and solicitado>0 and restante>=-1e-9}

def _solapamientos_ci(tecnico, desde, hasta):
    """Devuelve planificación de otros técnicos del mismo CI que puede afectar a la cobertura."""
    if not tecnico or tecnico not in TECNICOS or not desde or not hasta or hasta < desde:
        return []
    ci=TECNICOS.get(tecnico,{}).get('ci','')
    if not ci:
        return []
    # FEST/SAB/DOM son calendario, no ausencias individuales. El resto de marcas sí afectan a cobertura.
    ignorar={'','SAB','DOM','FEST'}
    conflictos=[]
    compañeros=[n for n,d in TECNICOS.items() if n!=tecnico and d.get('ci')==ci]
    for i in range((hasta-desde).days+1):
        f=desde+timedelta(days=i)
        for comp in compañeros:
            tp=tipo_registro(valor_registro(comp,f))
            if tp and tp not in ignorar:
                conflictos.append({
                    'fecha':f,'tecnico':comp,'tipo':tp,
                    'descripcion':LEYENDA.get(tp,(tp,''))[0]
                })
    return conflictos

def _tabla_solapamientos(conflictos):
    dias=['Lun','Mar','Mié','Jue','Vie','Sáb','Dom']
    return [{
        'Fecha':f"{dias[x['fecha'].weekday()]} {x['fecha']:%d/%m/%Y}",
        'Compañero':x['tecnico'],
        'Planificación':x['descripcion']
    } for x in conflictos]

@st.dialog('Retirar solicitud pendiente', width='large')
def dialogo_retirar_solicitud(identificador_fila, t):
    actual = next((x for x in SOLICITUDES if str(x.get('id')) == str(identificador_fila)), None)
    if not actual or actual.get('tecnico') != t or actual.get('estado') != 'Pendiente' or actual.get('solicitud_origen'):
        st.error('La solicitud ya no está pendiente o no pertenece a este usuario.')
        if st.button('Cerrar', key='v172_cerrar_retirada'): st.session_state.pop('retirada_confirmar_id', None); st.rerun()
        return
    st.info(f"{actual.get('tipo')} · {actual.get('desde')} → {actual.get('hasta')}")
    st.caption('La retirada quedará registrada y se avisará a Coordinación cuando esté configurado el correo.')
    motivo_p = st.text_input('Motivo (opcional)', key='v172_motivo_retirada')
    confirmar_p = st.checkbox('Confirmo que quiero retirar esta solicitud', key='v172_check_retirada')
    c1, c2 = st.columns(2)
    if c1.button('Volver', use_container_width=True, key='v172_volver_retirada'):
        st.session_state.pop('retirada_confirmar_id', None)
        st.rerun()
    confirmar_btn = c2.button('Confirmar retirada', type='primary', use_container_width=True, key='v172_confirmar_retirada')
    if confirmar_btn and not confirmar_p:
        st.error('Marca la casilla de confirmación antes de retirar la solicitud.')
    if confirmar_btn and confirmar_p:
            actual_p=next((x for x in SOLICITUDES if x.get('id')==identificador_fila),None)
            if (not actual_p or actual_p.get('tecnico')!=t or
                actual_p.get('estado')!='Pendiente' or actual_p.get('solicitud_origen')):
                st.error('Esta solicitud ya no puede retirarse. Actualiza la página.')
            else:
                nuevo_p=copy.deepcopy(SOLICITUDES)
                for item_p in nuevo_p:
                    if item_p.get('id')==identificador_fila:
                        item_p.update({
                            'estado':'Cancelada',
                            'cancelada':datetime.now().isoformat(timespec='seconds'),
                            'cancelada_por':st.session_state.usuario_actual,
                            'resolucion':'Retirada por el técnico antes de su aprobación' +
                                (f' · {motivo_p.strip()}' if motivo_p.strip() else '')
                        })
                        break
                if guardar_portal({RUTA_SOLICITUDES:nuevo_p},
                                 f"Solicitud pendiente retirada: {t} · {actual_p.get('tipo')} · {identificador_fila}",
                                 'Solicitudes'):
                    destino_p=str(secreto('GMAIL_DESTINATARIO','')).strip()
                    if destino_p:
                        enviar_email(
                            f"Solicitud retirada · {t} · {actual_p.get('tipo')}",
                            f"{t} ({TECNICOS[t]['ci']}) ha retirado una solicitud pendiente.\n\n"
                            f"Tipo: {actual_p.get('tipo')}\n"
                            f"Periodo: {actual_p.get('desde')} a {actual_p.get('hasta')}\n"
                            f"Motivo: {motivo_p.strip() or 'No indicado'}",
                            destino_p
                        )
                    st.session_state.pop('retirada_confirmar_id',None)
                    st.rerun()

@st.dialog('Nueva solicitud', width='large')
def dialogo_nueva_solicitud():
    t=tecnico_sesion(); st.caption('Completa los datos de la ausencia. Se calcularán automáticamente los saldos y los solapamientos.')
    tipo=st.selectbox('Tipo',['Vacaciones','Vacaciones año anterior','HLD','Consumir HE','HLD + HE'],key='sol_tipo')
    c1,c2=st.columns(2); desde=c1.date_input('Desde',date.today(),key='sol_desde'); hasta=c2.date_input('Hasta',date.today(),key='sol_hasta')
    aplica_horas=tipo in ('HLD','Consumir HE')
    es_mixta=tipo=='HLD + HE'
    fechas_periodo=[]
    if hasta>=desde:
        for i in range((hasta-desde).days+1):
            f=desde+timedelta(days=i)
            j=float(obtener_horas_jornada_real(t,f.year,f.month,f.day))
            if j>0: fechas_periodo.append((f,j))
    jornada_completa=False
    horas=0.0
    if aplica_horas:
        jornada_completa=st.checkbox(
            'Solicitar jornada completa', value=True,
            help='Calcula automáticamente las horas reales de cada día. Si el viernes tiene menos jornada, consumirá menos horas.'
        )
        if jornada_completa:
            st.caption('Se aplicará la jornada real de cada fecha del rango. Puedes revisar el desglose antes de enviar.')
        elif fechas_periodo:
            limite=min(j for _,j in fechas_periodo)
            valor_defecto=min(limite, 1.0)
            horas=st.number_input(
                f'Horas por día · máximo común del periodo: {limite:g} h',
                min_value=0.5, max_value=float(limite), value=float(valor_defecto), step=0.5,
                key=f'sol_horas_parcial_{tipo}_{desde.isoformat()}_{hasta.isoformat()}'
            )
        else:
            st.info('El periodo seleccionado no contiene jornadas laborables computables.')
    else:
        st.number_input('Horas por día (solo HLD / HE)',min_value=0.0,max_value=24.0,value=0.0,step=.5,disabled=True,key=f'sol_horas_off_{tipo}_{desde.isoformat()}_{hasta.isoformat()}')

    he_mixta=hld_mixta=0.0
    if es_mixta:
        if desde.year!=hasta.year:
            st.error('La solicitud mixta debe estar dentro del mismo año.')
        if fechas_periodo:
            jornada_ref=min(j for _,j in fechas_periodo)
            st.info(f'Jornada mínima del periodo: {jornada_ref:g} h. Puedes solicitar solo parte de la jornada y trabajar las horas restantes. El reparto se aplicará a cada día laborable seleccionado.')
            hld_mixta=st.number_input('Horas HLD por día',min_value=0.0,max_value=float(jornada_ref),value=float(min(4.0,jornada_ref)),step=0.5,key='sol_mixta_hld')
            he_mixta=st.number_input('Horas HE por día',min_value=0.0,max_value=float(jornada_ref),value=float(min(1.0,max(0,jornada_ref-hld_mixta))),step=0.5,key='sol_mixta_he')
            st.caption(f'Total solicitado por día: {hld_mixta+he_mixta:g} h · Horas de trabajo restantes: {max(0.0, jornada_ref-hld_mixta-he_mixta):g} h (para la jornada de referencia).')
        else:
            st.warning('Selecciona al menos un día laborable.')
    if es_mixta and fechas_periodo:
        st.markdown('#### Desglose de jornada mixta')
        tabla([{'Fecha':f'{f:%d/%m/%Y}', 'Jornada':f'{j:g} h', 'HLD':f'{hld_mixta:g} h', 'HE':f'{he_mixta:g} h', 'Trabajo restante':f'{max(0,j-hld_mixta-he_mixta):g} h'} for f,j in fechas_periodo])
    if aplica_horas and fechas_periodo:
        st.markdown('#### Desglose del periodo')
        dias_semana=['Lun','Mar','Mié','Jue','Vie','Sáb','Dom']
        filas_desglose=[]
        total_periodo=0.0
        for f,jornada in fechas_periodo:
            consumo=jornada if jornada_completa else min(float(horas),jornada)
            total_periodo+=consumo
            filas_desglose.append({
                'Fecha':f"{dias_semana[f.weekday()]} {f:%d/%m/%Y}",
                'Jornada prevista':f"{jornada:g} h",
                'Horas solicitadas':f"{consumo:g} h"
            })
        tabla(filas_desglose)
        st.markdown(f"**Total del periodo: {total_periodo:g} h**")

    if es_mixta:
        _,saldo_base=saldos(t,desde.year)
        n_dias=len(fechas_periodo)
        reservas={'HLD':0.0,'HE':0.0}
        for otra in SOLICITUDES:
            if otra.get('tecnico')!=t or otra.get('estado')!='Pendiente' or otra.get('solicitud_origen'): continue
            f1=_parse_fecha_iso(otra.get('desde')); f2=_parse_fecha_iso(otra.get('hasta'))
            if not f1 or not f2 or f1.year!=desde.year: continue
            dias=sum(obtener_horas_jornada_real(t,(f1+timedelta(days=i)).year,(f1+timedelta(days=i)).month,(f1+timedelta(days=i)).day)>0 for i in range((f2-f1).days+1)) if f2>=f1 else 0
            if otra.get('tipo')=='HLD + HE':
                reservas['HLD']+=dias*float(otra.get('hld_horas_dia',0)); reservas['HE']+=dias*float(otra.get('he_horas_dia',0))
            elif otra.get('tipo')=='HLD': reservas['HLD']+=dias*float(otra.get('horas_dia') or (obtener_horas_jornada_real(t,f1.year,f1.month,f1.day)))
            elif otra.get('tipo')=='Consumir HE': reservas['HE']+=dias*float(otra.get('horas_dia') or (obtener_horas_jornada_real(t,f1.year,f1.month,f1.day)))
        disp_hld=saldo_base['HLD']-reservas['HLD']; disp_he=saldo_base['HE']-reservas['HE']
        total_hld=n_dias*hld_mixta; total_he=n_dias*he_mixta
        valido_mixto=bool(n_dias and desde<=hasta and desde.year==hasta.year and hld_mixta+he_mixta>0 and all(hld_mixta+he_mixta<=j+1e-8 for _,j in fechas_periodo) and total_hld<=disp_hld+1e-8 and total_he<=disp_he+1e-8)
        st.markdown(f'**HLD:** disponibles {disp_hld:g} h · solicitadas {total_hld:g} h · restantes {disp_hld-total_hld:g} h')
        st.markdown(f'**HE:** disponibles {disp_he:g} h · solicitadas {total_he:g} h · restantes {disp_he-total_he:g} h')
        if not valido_mixto: st.warning('Las horas solicitadas deben ser positivas, no superar la jornada de ningún día y respetar los saldos disponibles.')
        rs={'valido':valido_mixto,'solicitado':total_hld+total_he,'unidad':'h','restante':min(disp_hld-total_hld,disp_he-total_he)}
    else:
        rs=_resumen_saldo_solicitud(t,tipo,desde,hasta,horas if aplica_horas else 0,jornada_completa if aplica_horas else False)
    titulo={'Vacaciones':'Vacaciones','Vacaciones año anterior':'Vacaciones año anterior','HLD':'HLD','Consumir HE':'Horas extra','HLD + HE':'Jornada mixta'}[tipo]
    if not es_mixta: st.markdown(f"""<div class='balance-head' style='margin:8px 0 14px'><h3>Saldo disponible · {escape(titulo)}</h3><p>Saldo anual actualizado y solicitudes pendientes ya reservadas.</p></div><div class='seg-grid'><div class='seg-kpi'><div class='label'>SALDO ACTUAL</div><div class='value'>{rs['saldo_actual']:g} {rs['unidad']}</div><div class='sub'>Saldo consolidado</div></div><div class='seg-kpi'><div class='label'>PENDIENTE DE APROBACIÓN</div><div class='value'>{rs['reservado']:g} {rs['unidad']}</div><div class='sub'>Ya reservado</div></div><div class='seg-kpi total'><div class='label'>DISPONIBLE PARA SOLICITAR</div><div class='value'>{rs['disponible']:g} {rs['unidad']}</div><div class='sub'>Saldo utilizable ahora</div></div><div class='seg-kpi'><div class='label'>ESTA SOLICITUD</div><div class='value'>{rs['solicitado']:g} {rs['unidad']}</div><div class='sub'>Consumo calculado</div></div><div class='seg-kpi'><div class='label'>SALDO RESTANTE</div><div class='value'>{rs['restante']:g} {rs['unidad']}</div><div class='sub'>Si se aprueba</div></div></div>""",unsafe_allow_html=True)
    if hasta<desde: st.error('La fecha final no puede ser anterior a la inicial.')
    elif rs['solicitado']<=0: st.warning('El periodo seleccionado no contiene jornadas laborables computables.')
    elif rs['restante']<0: st.error(f"Saldo insuficiente. La solicitud supera en {abs(rs['restante']):g} {rs['unidad']} el saldo realmente disponible.")
    conflictos=_solapamientos_ci(t,desde,hasta)
    comentario=st.text_area('Comentario / detalle',placeholder='Añade cualquier información que deba conocer Coordinación.',key='sol_comentario')
    enviar=st.button('Enviar solicitud',type='primary',disabled=not rs['valido'],key='sol_enviar')
    if enviar and conflictos:
        st.session_state['sol_conflicto_pendiente']={'firma':f'{t}|{tipo}|{desde}|{hasta}','conflictos':conflictos}
    firma_actual=f'{t}|{tipo}|{desde}|{hasta}'
    pendiente_conf=st.session_state.get('sol_conflicto_pendiente',{})
    confirmar_envio=False
    if pendiente_conf.get('firma')==firma_actual and conflictos:
        st.warning(f'⚠️ Solapamiento de cobertura detectado en {TECNICOS[t]["ci"]}. La solicitud coincide con planificación de otro técnico del CI.')
        tabla(_tabla_solapamientos(conflictos))
        revisado=st.checkbox('He revisado el solapamiento y deseo enviar la solicitud igualmente.',key='sol_confirma_solapamiento')
        confirmar_envio=st.button('Confirmar y enviar solicitud',type='primary',disabled=not revisado,key='sol_enviar_confirmado')
    if enviar and not conflictos or confirmar_envio:
        sol={'id':_id_estable(t,tipo,desde,hasta,datetime.now().isoformat()),'tecnico':t,'ci':TECNICOS[t]['ci'],'tipo':tipo,'desde':desde.isoformat(),'hasta':hasta.isoformat(),'horas_dia':horas if aplica_horas and not jornada_completa else 0,'he_horas_dia':he_mixta if es_mixta else 0,'hld_horas_dia':hld_mixta if es_mixta else 0,'jornada_completa':jornada_completa if aplica_horas else False,'comentario':comentario.strip(),'estado':'Pendiente','creada':datetime.now().isoformat(timespec='seconds'),'creada_por':st.session_state.usuario_actual,'solapamiento_detectado':bool(conflictos),'solapamiento_confirmado_tecnico':bool(conflictos)}
        nuevo=SOLICITUDES+[sol]
        if guardar_portal({RUTA_SOLICITUDES:nuevo},f'Solicitud creada: {t} · {tipo} · {desde} a {hasta}','Solicitudes'):
            destino=str(secreto('GMAIL_DESTINATARIO','')).strip()
            if destino: enviar_email(f'Nueva solicitud · {t} · {tipo}',f'{t} ({TECNICOS[t]["ci"]}) ha registrado una solicitud.\n\nTipo: {tipo}\nPeriodo: {desde:%d/%m/%Y} a {hasta:%d/%m/%Y}\nConsumo: {rs["solicitado"]:g} {rs["unidad"]}\nSaldo restante si se aprueba: {rs["restante"]:g} {rs["unidad"]}\nSolapamiento de cobertura: {"SÍ · revisado por el técnico" if conflictos else "No"}\nComentario: {comentario or "—"}',destino)
            st.session_state.pop('sol_conflicto_pendiente',None)
            st.rerun()

@st.dialog('Solicitar cancelación de una ausencia aprobada', width='large')
def dialogo_cancelacion_aprobada(t, propias):
    cancelables=[x for x in propias if x.get('estado')=='Aprobada']
    if cancelables:
        st.markdown('<div class="ci-section-label">CANCELAR UNA SOLICITUD APROBADA</div>',unsafe_allow_html=True)
        st.caption('La cancelación no borra nada directamente: se envía a Coordinación y solo al aprobarse se retira del cuadrante y se restituye el saldo correspondiente.')
        opciones={f"{x.get('tipo')} · {x.get('desde')} → {x.get('hasta')}":x for x in cancelables}
        etiqueta=st.selectbox('Solicitud a cancelar',list(opciones),key='sol_cancelar_sel')
        motivo=st.text_input('Motivo de cancelación',key='sol_cancelar_motivo')
        if st.button('Solicitar cancelación',type='secondary',key='sol_cancelar_btn'):
            origen=opciones[etiqueta]
            ya=any(x.get('solicitud_origen')==origen.get('id') and x.get('estado')=='Pendiente' for x in SOLICITUDES)
            if ya: st.warning('Ya existe una solicitud de cancelación pendiente para este registro.')
            else:
                can={'id':_id_estable('cancelar',origen.get('id'),datetime.now().isoformat()),'tecnico':t,'ci':TECNICOS[t]['ci'],'tipo':f"Cancelar · {origen.get('tipo')}",'desde':origen.get('desde'),'hasta':origen.get('hasta'),'comentario':motivo.strip(),'estado':'Pendiente','creada':datetime.now().isoformat(timespec='seconds'),'creada_por':st.session_state.usuario_actual,'solicitud_origen':origen.get('id')}
                if guardar_portal({RUTA_SOLICITUDES:SOLICITUDES+[can]},f"Cancelación solicitada: {t} · {origen.get('tipo')}",'Solicitudes'):
                    destino=str(secreto('GMAIL_DESTINATARIO','')).strip()
                    if destino: enviar_email(f"Cancelación solicitada · {t} · {origen.get('tipo')}",f"{t} ({TECNICOS[t]['ci']}) solicita cancelar una solicitud aprobada.\n\nTipo: {origen.get('tipo')}\nPeriodo: {origen.get('desde')} a {origen.get('hasta')}\nMotivo: {motivo or '—'}",destino)
                    st.rerun()

TIPOS_AUSENCIA_CONTROL = {'BL':'Baja laboral','EBM':'Enfermedad con baja médica','ESM':'Enfermedad sin baja médica','FF1':'Fallecimiento familiar primer grado','FF2':'Fallecimiento familiar segundo grado','EF':'Enfermedad familiar','CM':'Consulta médica','PR':'Permiso retribuido','OT':'Otros'}

def render_control_ausencias():
    if not EDITOR:
        st.error('Acceso reservado a Coordinación.'); return
    st.title('Control de ausencias')
    st.caption('Registro administrativo de coordinación. Los permisos y su duración deben validarse conforme al convenio y RR. HH. No introducir diagnósticos.')
    with st.expander('＋ Registrar ausencia y solicitar justificante',expanded=False):
        with st.form('control_ausencias_alta'):
            t=st.selectbox('Técnico',sorted(TECNICOS))
            motivo=st.selectbox('Motivo general',list(TIPOS_AUSENCIA_CONTROL),format_func=lambda x:TIPOS_AUSENCIA_CONTROL[x])
            c1,c2=st.columns(2)
            ini=c1.date_input('Desde',date.today()); fin=c2.date_input('Hasta',date.today())
            requiere=st.checkbox('Solicitar justificante al técnico',value=True)
            notas=st.text_area('Observaciones administrativas (sin datos médicos)')
            registrar=st.form_submit_button('Registrar ausencia',type='primary')
        if registrar:
            if fin<ini: st.error('El fin no puede ser anterior al inicio.')
            elif (fin-ini).days>90: st.error('Revisa el periodo: máximo 91 días por registro.')
            elif any(x.get('tecnico')==t and not (fin.isoformat()<x.get('desde','') or ini.isoformat()>x.get('hasta','')) for x in AUSENCIAS_CONTROL):
                st.error('Ya existe un registro de ausencia solapado para este técnico.')
            else:
                propuesta=copy.deepcopy(REGISTROS); conflicto=[]
                for i in range((fin-ini).days+1):
                    f=ini+timedelta(days=i)
                    if obtener_horas_jornada_real(t,f.year,f.month,f.day)<=0: continue
                    k=(f.year,t,str(f.month),str(f.day))
                    if tipo_registro(propuesta.get(k,'')): conflicto.append(f.strftime('%d/%m/%Y'))
                    else: propuesta[k]=motivo if motivo in LEYENDA else 'ESM' if motivo=='CM' else 'EF' if motivo=='PR' else 'ESM'
                if conflicto: st.error('Días ya planificados: '+', '.join(conflicto)+'. No se ha modificado el cuadrante.')
                else:
                    nuevo={'id':_id_estable('ausencia',t,ini,fin,datetime.now().isoformat()),'tecnico':t,'ci':TECNICOS[t]['ci'],'tipo':motivo,'desde':ini.isoformat(),'hasta':fin.isoformat(),'requiere_justificante':requiere,'estado_justificante':'Pendiente' if requiere else 'No requerido','validacion':'Pendiente de revisión','observaciones':notas.strip(),'creada':datetime.now().isoformat(timespec='seconds'),'creada_por':st.session_state.usuario_actual}
                    if guardar_cambios({RUTA_AUSENCIAS:AUSENCIAS_CONTROL+[nuevo],RUTA_BDD:serializar_registros(propuesta)},f'Ausencia registrada: {t} · {ini} a {fin}'):
                        if requiere:
                            dest=correo_tecnico(t)
                            if dest: enviar_email('Justificante pendiente · Gestión Técnicos CI',f'Hola {t.split()[0]},\n\nCoordinación ha registrado una ausencia del {ini:%d/%m/%Y} al {fin:%d/%m/%Y}. Accede a Mis justificantes para adjuntar la documentación solicitada.\n\nGestión Técnicos CI',dest)
                        st.rerun()
    hoy=date.today().isoformat()
    activos=sum(str(a.get('desde',''))<=hoy<=str(a.get('hasta','')) for a in AUSENCIAS_CONTROL)
    por_justificar=sum(a.get('requiere_justificante') and a.get('estado_justificante') in ('Pendiente','Requiere subsanación') for a in AUSENCIAS_CONTROL)
    por_validar=sum(a.get('validacion')!='Validada' for a in AUSENCIAS_CONTROL)
    m1,m2,m3,m4=st.columns(4)
    m1.metric('Total de ausencias',len(AUSENCIAS_CONTROL))
    m2.metric('Activas hoy',activos)
    m3.metric('Justificantes pendientes',por_justificar)
    m4.metric('Pendientes de validar',por_validar)
    st.markdown('### Consultar y gestionar ausencias')
    fa,fb,fc=st.columns(3)
    ci_f=fa.selectbox('Complejo industrial',['Todos']+sorted({d.get('ci','') for d in TECNICOS.values()}),key='aus_f_ci')
    tec_f=fb.selectbox('Técnico',['Todos']+sorted(TECNICOS),key='aus_f_tec')
    tipo_f=fc.selectbox('Motivo',['Todos']+list(TIPOS_AUSENCIA_CONTROL),format_func=lambda v:TIPOS_AUSENCIA_CONTROL.get(v,v),key='aus_f_tipo')
    fd,fe,ff=st.columns(3)
    est_f=fd.selectbox('Estado justificante',['Todos','Pendiente','Enviado','Recibido','Validado','Requiere subsanación','No requerido'],key='aus_f_est')
    val_f=fe.selectbox('Validación',['Todas','Pendiente de revisión','Validada','En revisión con RR. HH.'],key='aus_f_val')
    texto_f=ff.text_input('Buscar por técnico o fechas',key='aus_f_buscar').strip().casefold()
    filtradas=[a for a in AUSENCIAS_CONTROL if a.get('tecnico') in TECNICOS
        and (ci_f=='Todos' or a.get('ci')==ci_f)
        and (tec_f=='Todos' or a.get('tecnico')==tec_f)
        and (tipo_f=='Todos' or a.get('tipo')==tipo_f)
        and (est_f=='Todos' or a.get('estado_justificante')==est_f)
        and (val_f=='Todas' or a.get('validacion')==val_f)
        and (not texto_f or texto_f in (' '.join(str(a.get(k,'')) for k in ('tecnico','desde','hasta'))).casefold())]
    st.caption(f'{len(filtradas)} registro(s) de {len(AUSENCIAS_CONTROL)}')
    if filtradas:
        tabla([{'Técnico':a.get('tecnico'),'CI':a.get('ci'),'Motivo':TIPOS_AUSENCIA_CONTROL.get(a.get('tipo'),a.get('tipo')),
                'Desde':a.get('desde'),'Hasta':a.get('hasta'),'Justificante':a.get('estado_justificante'),
                'Validación':a.get('validacion')} for a in sorted(filtradas,key=lambda z:z.get('desde',''),reverse=True)])
    else:
        st.info('No hay ausencias con estos filtros.')
    st.markdown('### Detalle, modificación y validación')
    for x in sorted(filtradas,key=lambda z:z.get('desde',''),reverse=True):
        xid=x['id']
        with st.expander(f"{x.get('tecnico')} · {x.get('desde')} a {x.get('hasta')} · {TIPOS_AUSENCIA_CONTROL.get(x.get('tipo'),x.get('tipo'))} · {x.get('estado_justificante')}"):
            st.caption('CI: '+str(x.get('ci',''))+' · Registrada por: '+str(x.get('creada_por','')))
            st.write('Documento: '+str(x.get('nombre_archivo','No adjuntado'))+' · Envío: '+str(x.get('fecha_envio','—')))
            historial_j=x.get('historial_justificante',[])
            if historial_j:
                with st.expander('Historial del justificante'):
                    for h in reversed(historial_j):
                        st.caption(f"{h.get('fecha','')} · {h.get('usuario','')} · {h.get('accion','')}")
            if x.get('requiere_justificante') and x.get('estado_justificante') in ('Pendiente','Requiere subsanación'):
                if st.button('Enviar recordatorio al técnico',key='record_just_'+xid):
                    destino=str(PERFILES_TECNICOS.get(x['tecnico'],{}).get('correo','')).strip()
                    if not destino:
                        st.error('El técnico no tiene correo corporativo configurado.')
                    else:
                        ok,msg=enviar_email('Recordatorio de justificante · Gestión Técnicos CI',
                            f"Hola {x['tecnico'].split()[0]},\n\nTienes pendiente aportar o subsanar el justificante de la ausencia del {x.get('desde')} al {x.get('hasta')}. Accede a Mis justificantes en Gestión Técnicos CI.\n\nCoordinación SAT CI",destino)
                        if ok:
                            nuevos=copy.deepcopy(AUSENCIAS_CONTROL)
                            for a in nuevos:
                                if a.get('id')==xid:
                                    a.setdefault('historial_justificante',[]).append({'fecha':datetime.now().isoformat(timespec='seconds'),'usuario':st.session_state.usuario_actual,'accion':'Recordatorio enviado'})
                            if guardar_cambios({RUTA_AUSENCIAS:nuevos},f'Recordatorio de justificante: {xid}'):
                                st.success('Recordatorio enviado y registrado.'); st.rerun()
                        else: st.error(msg)

            with st.form('editar_aus_'+xid):
                st.markdown('**Modificar ausencia**')
                tecnico_nuevo=st.selectbox('Técnico',sorted(TECNICOS),index=sorted(TECNICOS).index(x['tecnico']),key='aus_tec_'+xid)
                tipos=list(TIPOS_AUSENCIA_CONTROL)
                tipo_nuevo=st.selectbox('Motivo general',tipos,index=tipos.index(x.get('tipo')) if x.get('tipo') in tipos else 0,format_func=lambda k:TIPOS_AUSENCIA_CONTROL[k],key='aus_tipo_'+xid)
                ca,cb=st.columns(2)
                inicio_nuevo=ca.date_input('Desde',value=date.fromisoformat(x['desde']),key='aus_ini_'+xid)
                fin_nuevo=cb.date_input('Hasta',value=date.fromisoformat(x['hasta']),key='aus_fin_'+xid)
                requiere_nuevo=st.checkbox('Requiere justificante',value=bool(x.get('requiere_justificante',True)),key='aus_req_'+xid)
                notas_nuevas=st.text_area('Observaciones administrativas',value=x.get('observaciones',''),key='aus_obs_'+xid)
                estados=['Pendiente','Enviado','Recibido','Validado','Requiere subsanación','No requerido']
                estado=st.selectbox('Estado del justificante',estados,index=estados.index(x.get('estado_justificante')) if x.get('estado_justificante') in estados else 0,key='estadoaus_'+xid)
                validaciones=['Pendiente de revisión','Validada','En revisión con RR. HH.']
                validacion=st.selectbox('Validación administrativa',validaciones,index=validaciones.index(x.get('validacion')) if x.get('validacion') in validaciones else 0,key='valaus_'+xid)
                guardar=st.form_submit_button('Guardar modificaciones',type='primary')
            if guardar:
                if fin_nuevo<inicio_nuevo: st.error('La fecha final es anterior a la inicial.')
                elif (fin_nuevo-inicio_nuevo).days>90: st.error('Máximo 91 días por registro.')
                elif any(a.get('id')!=xid and a.get('tecnico')==tecnico_nuevo and not (fin_nuevo.isoformat()<a.get('desde','') or inicio_nuevo.isoformat()>a.get('hasta','')) for a in AUSENCIAS_CONTROL):
                    st.error('Existe otra ausencia solapada para ese técnico.')
                else:
                    propuesta=copy.deepcopy(REGISTROS)
                    # Solo se retiran las marcas originales si siguen intactas.
                    anterior_tipo=x.get('tipo','')
                    marca_anterior=anterior_tipo if anterior_tipo in LEYENDA else 'ESM' if anterior_tipo=='CM' else 'EF' if anterior_tipo=='PR' else 'ESM'
                    marca_nueva=tipo_nuevo if tipo_nuevo in LEYENDA else 'ESM' if tipo_nuevo=='CM' else 'EF' if tipo_nuevo=='PR' else 'ESM'
                    anteriores=[]; conflictos=[]
                    for i in range((date.fromisoformat(x['hasta'])-date.fromisoformat(x['desde'])).days+1):
                        f=date.fromisoformat(x['desde'])+timedelta(days=i)
                        if obtener_horas_jornada_real(x['tecnico'],f.year,f.month,f.day)<=0: continue
                        k=(f.year,x['tecnico'],str(f.month),str(f.day))
                        if tipo_registro(propuesta.get(k,''))!=marca_anterior:
                            conflictos.append(f'{f:%d/%m/%Y}: marca original modificada')
                        else: anteriores.append(k)
                    if not conflictos:
                        for k in anteriores: propuesta.pop(k,None)
                        for i in range((fin_nuevo-inicio_nuevo).days+1):
                            f=inicio_nuevo+timedelta(days=i)
                            if obtener_horas_jornada_real(tecnico_nuevo,f.year,f.month,f.day)<=0: continue
                            k=(f.year,tecnico_nuevo,str(f.month),str(f.day))
                            if tipo_registro(propuesta.get(k,'')): conflictos.append(f'{f:%d/%m/%Y}: ya planificado')
                            else: propuesta[k]=marca_nueva
                    if conflictos: st.error('No se puede modificar el cuadrante: '+', '.join(conflictos))
                    else:
                        nuevos=copy.deepcopy(AUSENCIAS_CONTROL)
                        for a in nuevos:
                            if a.get('id')==xid:
                                estado_anterior=a.get('estado_justificante','Pendiente')
                                validacion_anterior=a.get('validacion','Pendiente de revisión')
                                a.update(tecnico=tecnico_nuevo,ci=TECNICOS[tecnico_nuevo]['ci'],tipo=tipo_nuevo,desde=inicio_nuevo.isoformat(),hasta=fin_nuevo.isoformat(),requiere_justificante=requiere_nuevo,estado_justificante=estado if requiere_nuevo else 'No requerido',validacion=validacion,observaciones=notas_nuevas.strip(),modificada_por=st.session_state.usuario_actual,modificada=datetime.now().isoformat(timespec='seconds'))
                                if estado_anterior!=a['estado_justificante'] or validacion_anterior!=validacion:
                                    a.setdefault('historial_justificante',[]).append({'fecha':datetime.now().isoformat(timespec='seconds'),'usuario':st.session_state.usuario_actual,'accion':f'Estado: {estado_anterior} → {a["estado_justificante"]}; validación: {validacion_anterior} → {validacion}'})
                                    a['fecha_revision_justificante']=datetime.now().isoformat(timespec='seconds')
                                    a['revisado_por']=st.session_state.usuario_actual
                        if guardar_cambios({RUTA_AUSENCIAS:nuevos,RUTA_BDD:serializar_registros(propuesta)},f'Ausencia modificada: {x.get("tecnico")} · {xid}'):
                            st.success('Ausencia y cuadrante actualizados.'); st.rerun()
            st.divider()
            st.markdown('**Eliminar registro**')
            confirmar=st.checkbox('Confirmo que quiero eliminar esta ausencia y retirar sus marcas del cuadrante.',key='conf_elim_aus_'+xid)
            if st.button('Eliminar ausencia',key='elim_aus_'+xid,disabled=not confirmar,type='secondary'):
                propuesta=copy.deepcopy(REGISTROS)
                marca=x.get('tipo') if x.get('tipo') in LEYENDA else 'ESM' if x.get('tipo')=='CM' else 'EF' if x.get('tipo')=='PR' else 'ESM'
                conflictos=[]; claves=[]
                inicio=date.fromisoformat(x['desde']); fin=date.fromisoformat(x['hasta'])
                for i in range((fin-inicio).days+1):
                    f=inicio+timedelta(days=i)
                    if obtener_horas_jornada_real(x['tecnico'],f.year,f.month,f.day)<=0: continue
                    k=(f.year,x['tecnico'],str(f.month),str(f.day))
                    if tipo_registro(propuesta.get(k,''))!=marca: conflictos.append(f'{f:%d/%m/%Y}')
                    else: claves.append(k)
                if conflictos: st.error('No se elimina porque estas marcas han cambiado: '+', '.join(conflictos))
                else:
                    for k in claves: propuesta.pop(k,None)
                    nuevos=[a for a in AUSENCIAS_CONTROL if a.get('id')!=xid]
                    if guardar_cambios({RUTA_AUSENCIAS:nuevos,RUTA_BDD:serializar_registros(propuesta)},f'Ausencia eliminada: {x.get("tecnico")} · {xid}'):
                        st.success('Ausencia eliminada y cuadrante actualizado.'); st.rerun()
    st.caption('Los adjuntos no se almacenan en GitHub. Se conservan exclusivamente en el buzón autorizado que recibe el correo.')

def render_mis_justificantes():
    if not ES_TECNICO: st.error('Acceso reservado al técnico.'); return
    t=tecnico_sesion()
    st.title('Mis justificantes')
    st.caption('Adjunta únicamente documentos solicitados por Coordinación. Se envían por correo y no se guardan en GitHub.')
    propias=[x for x in reversed(AUSENCIAS_CONTROL) if x.get('tecnico')==t and x.get('requiere_justificante')]
    if not propias: st.info('No tienes justificantes solicitados.')
    for x in propias:
        with st.expander(f"Ausencia {x.get('desde')} a {x.get('hasta')} · {x.get('estado_justificante')}",expanded=x.get('estado_justificante') in ('Pendiente','Requiere subsanación')):
            st.write('Estado: '+str(x.get('estado_justificante')))
            if x.get('estado_justificante') in ('Validado','No requerido'): continue
            fichero=st.file_uploader('Seleccionar justificante (PDF, JPG o PNG; máximo 5 MB)',type=['pdf','jpg','jpeg','png'],key='adj_'+x['id'])
            confirmar=st.checkbox('Confirmo que el documento corresponde a esta ausencia y autorizo su envío al buzón de coordinación.',key='confadj_'+x['id'])
            if st.button('Enviar justificante por email',key='sendadj_'+x['id'],disabled=not fichero or not confirmar,type='primary'):
                datos=fichero.getvalue()
                if len(datos)>5*1024*1024: st.error('El archivo supera 5 MB.'); continue
                import re
                nombre=re.sub(r'[^a-zA-Z0-9._-]','_',fichero.name)[:100]
                if not nombre.lower().endswith(('.pdf','.jpg','.jpeg','.png')): st.error('Extensión no permitida.'); continue
                if not (datos.startswith(b'%PDF-') or datos.startswith(b'\xff\xd8\xff') or datos.startswith(b'\x89PNG\r\n\x1a\n')):
                    st.error('El contenido no coincide con un PDF o imagen válida.'); continue
                st.caption(f'Destinatario del justificante: {CORREO_JUSTIFICANTES_COORDINACION}')
                ok,msg=enviar_justificante_email(f'Justificante · {t} · {x.get("desde")} a {x.get("hasta")}',f'Técnico: {t}\nCI: {x.get("ci")}\nAusencia: {x.get("desde")} a {x.get("hasta")}\nID: {x.get("id")}\n\nDocumento enviado para revisión por Coordinación.',datos,nombre)
                if not ok: st.error(msg); continue
                nuevos=copy.deepcopy(AUSENCIAS_CONTROL)
                for a in nuevos:
                    if a.get('id')==x['id']:
                        a.update(estado_justificante='Enviado',fecha_envio=datetime.now().isoformat(timespec='seconds'),nombre_archivo=nombre)
                        a.setdefault('historial_justificante',[]).append({'fecha':datetime.now().isoformat(timespec='seconds'),'usuario':st.session_state.usuario_actual,'accion':'Justificante enviado a coordinación por email'})
                if guardar_portal({RUTA_AUSENCIAS:nuevos},f'Justificante enviado por correo: {t} · {x.get("id")}','Justificantes'): st.success('Documento enviado y estado registrado.'); st.rerun()
                else: st.warning('El correo se ha enviado, pero no se pudo actualizar el estado. Contacta con Coordinación antes de reenviarlo.')

def render_solicitudes():
    st.markdown('<div class="ops-hero"><div class="k">Workflow interno</div><div class="t">Buzón de solicitudes</div><div class="n">Vacaciones, vacaciones del año anterior, HLD y consumo de HE con aprobación, trazabilidad y actualización automática del cuadrante.</div></div>',unsafe_allow_html=True)
    if ES_TECNICO:
        t=tecnico_sesion()
        cabecera, accion=st.columns([4,1.5],vertical_alignment='center')
        with cabecera:
            st.markdown('### Mis solicitudes')
            st.caption('Consulta tus peticiones, su estado y las acciones disponibles.')
        with accion:
            if st.button('＋ Nueva solicitud',type='primary',use_container_width=True,key='v173_nueva_solicitud'):
                st.session_state['v173_abrir_nueva']=True
        if st.session_state.pop('v173_abrir_nueva',False):
            dialogo_nueva_solicitud()
        propias=[x for x in reversed(SOLICITUDES) if x.get('tecnico')==t and not x.get('solicitud_origen')]
        st.caption('Las solicitudes pendientes pueden retirarse directamente. Las aprobadas requieren solicitar su cancelación a Coordinación.')
        for indice_sol, solicitud_fila in enumerate(propias):
            estado_fila=solicitud_fila.get('estado','')
            creada_fila=str(solicitud_fila.get('creada',''))[:16].replace('T',' ')
            periodo_fila=f"{solicitud_fila.get('desde','')} → {solicitud_fila.get('hasta','')}"
            identificador_fila=str(solicitud_fila.get('id',''))
            clave_fila=hashlib.sha256((identificador_fila or f'{t}:{indice_sol}:{creada_fila}').encode()).hexdigest()[:16]
            col_detalle,col_accion=st.columns([5,1.25],vertical_alignment='center')
            with col_detalle:
                st.markdown(f"**{escape(str(solicitud_fila.get('tipo','')))}** · {escape(periodo_fila)}  \n"
                            f"{escape(str(_estado_solicitud_visual(estado_fila)))} · Creada: {escape(creada_fila)}")
                if solicitud_fila.get('resolucion'):
                    st.caption(str(solicitud_fila.get('resolucion')))
            with col_accion:
                if estado_fila=='Pendiente':
                    if st.button('Cancelar',key=f'retirar_fila_{clave_fila}',use_container_width=True):
                        st.session_state['retirada_confirmar_id']=identificador_fila
            st.divider()
        if st.session_state.get('retirada_confirmar_id'):
            dialogo_retirar_solicitud(st.session_state['retirada_confirmar_id'], t)
        if any(x.get('estado')=='Aprobada' for x in propias):
            if st.button('Solicitar cancelación de una ausencia aprobada',key='v173_cancelar_aprobada'):
                st.session_state['v173_cancelar_aprobada_open']=True
            if st.session_state.pop('v173_cancelar_aprobada_open',False):
                dialogo_cancelacion_aprobada(t, propias)
        return
    # Bandeja profesional de coordinación: sin alertas por ausencias de compañeros del mismo CI.
    st.markdown('### Bandeja de coordinación')
    ests=['Pendientes','Aprobadas','Rechazadas','Canceladas','Todas']
    estado_vista=st.radio('Estado',ests,horizontal=True,key='sol_coord_estado',label_visibility='collapsed')
    pendientes=[x for x in SOLICITUDES if x.get('estado')=='Pendiente']
    c1,c2,c3,c4=st.columns(4)
    c1.metric('Pendientes',len(pendientes))
    c2.metric('Aprobadas',sum(x.get('estado')=='Aprobada' for x in SOLICITUDES))
    c3.metric('Rechazadas',sum(x.get('estado')=='Rechazada' for x in SOLICITUDES))
    c4.metric('Total',len(SOLICITUDES))
    f1,f2,f3=st.columns(3)
    ci_f=f1.selectbox('Filtrar CI',['Todos']+sorted({x.get('ci','') for x in SOLICITUDES if x.get('ci')}),key='sol_coord_ci')
    tec_f=f2.selectbox('Filtrar técnico',['Todos']+sorted(TECNICOS),key='sol_coord_tec')
    tipo_f=f3.selectbox('Filtrar tipo',['Todos']+sorted({x.get('tipo','') for x in SOLICITUDES if x.get('tipo')}),key='sol_coord_tipo')
    f4,f5=st.columns(2)
    desde_f=f4.date_input('Desde (fecha de inicio)',value=None,key='sol_coord_desde')
    hasta_f=f5.date_input('Hasta (fecha de inicio)',value=None,key='sol_coord_hasta')
    mapa_est={'Pendientes':'Pendiente','Aprobadas':'Aprobada','Rechazadas':'Rechazada','Canceladas':'Cancelada'}
    visibles=[x for x in SOLICITUDES
        if (estado_vista=='Todas' or x.get('estado')==mapa_est.get(estado_vista))
        and (ci_f=='Todos' or x.get('ci')==ci_f)
        and (tec_f=='Todos' or x.get('tecnico')==tec_f)
        and (tipo_f=='Todos' or x.get('tipo')==tipo_f)
        and (not desde_f or (_parse_fecha_iso(x.get('desde')) and _parse_fecha_iso(x.get('desde'))>=desde_f))
        and (not hasta_f or (_parse_fecha_iso(x.get('desde')) and _parse_fecha_iso(x.get('desde'))<=hasta_f))]
    st.caption(f'{len(visibles)} solicitudes encontradas')
    if visibles:
        tabla([{'Técnico':x.get('tecnico'),'CI':x.get('ci'),'Tipo':x.get('tipo'),
                'Desde':x.get('desde'),'Hasta':x.get('hasta'),'Estado':_estado_solicitud_visual(x.get('estado')),
                'Resuelta por':x.get('resuelta_por','—'),'Fecha resolución':x.get('resuelta','—')} for x in reversed(visibles)])
    else:
        st.info('No hay solicitudes para los filtros seleccionados.')
    if estado_vista not in ('Pendientes','Todas'):
        return
    st.markdown('### Solicitudes pendientes de resolución')
    for sol in reversed([x for x in visibles if x.get('estado')=='Pendiente']):
        es_cancel=bool(sol.get('solicitud_origen'))
        sol_id=str(sol.get('id',''))
        with st.container(border=True):
            st.markdown(f"**{escape(str(sol.get('tecnico','')))}** · {escape(str(sol.get('ci','')))}")
            st.markdown(f"**{'Cancelación' if es_cancel else escape(str(sol.get('tipo','')))}** · {escape(str(sol.get('desde','')))} → {escape(str(sol.get('hasta','')))}")
            if sol.get('comentario'): st.caption('Comentario: '+str(sol.get('comentario')))
            if not es_cancel:
                t=sol.get('tecnico'); ini=_parse_fecha_iso(sol.get('desde'))
                if t in TECNICOS and ini:
                    _, saldo=saldos(t,ini.year)
                    tipo=sol.get('tipo')
                    if tipo in ('Vacaciones','Vacaciones año anterior','VPA','HLD','Consumir HE'):
                        codigo={'Vacaciones':'V','Vacaciones año anterior':'VPA','VPA':'VPA','HLD':'HLD','Consumir HE':'HE'}[tipo]
                        unidad='h' if codigo in ('HLD','HE') else 'días'
                        st.info(f'Saldo actual ({ini.year}) · {codigo}: {saldo.get(codigo,0):g} {unidad}. La aprobación comprobará el saldo restante y las fechas ya ocupadas.')
                    elif tipo=='HLD + HE':
                        st.info(f"Saldo actual ({ini.year}) · HLD: {saldo.get('HLD',0):g} h · HE: {saldo.get('HE',0):g} h. Se comprobarán ambos consumos.")
                propuesta_previa,mensaje_previo=_crear_registros_solicitud(sol)
                if propuesta_previa is None: st.error('No se puede aprobar actualmente: '+mensaje_previo)
                else: st.success('Comprobación de fechas y saldos correcta. '+mensaje_previo)
            else:
                propuesta_previa,_,mensaje_previo=_cancelar_registros_solicitud(sol)
                if propuesta_previa is None: st.error('No se puede aprobar la cancelación: '+mensaje_previo)
            comentario_res=st.text_area('Observaciones de coordinación (opcionales)',key='sol_obs_'+sol_id,
                placeholder='Motivo de aprobación, rechazo u otras indicaciones administrativas')
            ca,cb=st.columns(2)
            if ca.button('Aprobar',key='ap_'+sol_id,type='primary',use_container_width=True,disabled=propuesta_previa is None):
                nuevo=copy.deepcopy(SOLICITUDES)
                if es_cancel:
                    propuesta,origen,msg=_cancelar_registros_solicitud(sol)
                    if propuesta is None: st.error(msg); continue
                    for x in nuevo:
                        if x.get('id')==sol['id']: x.update({'estado':'Aprobada','resuelta':datetime.now().isoformat(timespec='seconds'),'resuelta_por':st.session_state.usuario_actual,'resolucion':msg,'observaciones_resolucion':comentario_res.strip()})
                        if x.get('id')==sol.get('solicitud_origen'): x.update({'estado':'Cancelada','cancelada':datetime.now().isoformat(timespec='seconds'),'cancelada_por':st.session_state.usuario_actual,'resolucion':'Cancelada a petición del técnico · '+msg})
                    asunto=f"Cancelación aprobada · {origen.get('tipo')}"
                    cuerpo=f"Hola {sol.get('tecnico','').split()[0]},\n\nTu solicitud de CANCELACIÓN ha sido APROBADA.\nPeriodo: {origen.get('desde')} a {origen.get('hasta')}\n{msg}\n{comentario_res.strip()}\n\nGestión Técnicos CI · REPSOL"
                else:
                    propuesta,msg=_crear_registros_solicitud(sol)
                    if propuesta is None: st.error(msg); continue
                    for x in nuevo:
                        if x.get('id')==sol['id']: x.update({'estado':'Aprobada','resuelta':datetime.now().isoformat(timespec='seconds'),'resuelta_por':st.session_state.usuario_actual,'resolucion':msg,'observaciones_resolucion':comentario_res.strip()})
                    asunto=f"Solicitud aprobada · {sol.get('tipo')}"
                    cuerpo=f"Hola {sol.get('tecnico','').split()[0]},\n\nTu solicitud ha sido APROBADA.\nPeriodo: {sol.get('desde')} a {sol.get('hasta')}\n{msg}\n{comentario_res.strip()}\n\nGestión Técnicos CI · REPSOL"
                if guardar_portal({RUTA_SOLICITUDES:nuevo,RUTA_BDD:serializar_registros(propuesta)},f"Solicitud aprobada: {sol.get('tecnico')} · {sol.get('tipo')}",'Solicitudes'):
                    dest=correo_tecnico(sol.get('tecnico'))
                    if dest: enviar_email(asunto,cuerpo,dest)
                    st.rerun()
            if cb.button('Rechazar',key='re_'+sol_id,use_container_width=True):
                nuevo=copy.deepcopy(SOLICITUDES)
                motivo='Cancelación rechazada por Coordinación' if es_cancel else 'Rechazada por Coordinación'
                for x in nuevo:
                    if x.get('id')==sol['id']: x.update({'estado':'Rechazada','resuelta':datetime.now().isoformat(timespec='seconds'),'resuelta_por':st.session_state.usuario_actual,'resolucion':motivo,'observaciones_resolucion':comentario_res.strip()})
                if guardar_portal({RUTA_SOLICITUDES:nuevo},f"Solicitud rechazada: {sol.get('tecnico')} · {sol.get('tipo')}",'Solicitudes'):
                    dest=correo_tecnico(sol.get('tecnico'))
                    if dest:
                        texto='Tu solicitud de CANCELACIÓN ha sido RECHAZADA. La planificación original se mantiene.' if es_cancel else 'Tu solicitud ha sido RECHAZADA por Coordinación.'
                        enviar_email(f"Solicitud rechazada · {sol.get('tipo')}",f"Hola {sol.get('tecnico','').split()[0]},\n\n{texto}\nPeriodo: {sol.get('desde')} a {sol.get('hasta')}.\n{comentario_res.strip()}\n\nGestión Técnicos CI · REPSOL",dest)
                    st.rerun()

def _destinatarios_aviso(destino, elegidos=None):
    """Devuelve técnicos objetivo según el alcance seleccionado por Coordinación."""
    elegidos = elegidos or []
    if destino == 'Todos':
        return sorted(TECNICOS)
    if destino == 'Técnicos concretos':
        return sorted([t for t in elegidos if t in TECNICOS])
    return sorted([t for t,d in TECNICOS.items() if d.get('ci') == destino])


def _enviar_aviso_email(titulo, mensaje, importante, tecnicos):
    """Envía el aviso individualmente y devuelve detalle de enviados/no enviados."""
    enviados, sin_correo, errores = [], [], []
    prefijo = 'IMPORTANTE · ' if importante else ''
    asunto = f"Aviso de Coordinación · {prefijo}{titulo}"
    for tecnico in tecnicos:
        destino = correo_tecnico(tecnico)
        if not destino:
            sin_correo.append(tecnico)
            continue
        nombre = tecnico.split()[0] if tecnico else 'compañero/a'
        cuerpo = (f"Hola {nombre},\n\n"
                  f"{'AVISO IMPORTANTE DE COORDINACIÓN\n\n' if importante else ''}"
                  f"{titulo}\n\n{mensaje}\n\n"
                  "Este aviso también está disponible en Gestión Técnicos CI · REPSOL.\n\n"
                  "Gestión Técnicos CI · REPSOL")
        ok, detalle = enviar_email(asunto, cuerpo, destino)
        if ok: enviados.append(tecnico)
        else: errores.append(f"{tecnico}: {detalle}")
    return enviados, sin_correo, errores


def render_avisos():
    if not EDITOR: st.error('Área reservada a Coordinación.'); return
    st.markdown('<div class="ops-hero"><div class="k">Comunicación interna</div><div class="t">Avisos del coordinador</div><div class="n">Publica comunicaciones para todos los técnicos, un CI concreto o personas seleccionadas.</div></div>',unsafe_allow_html=True)
    with st.form('nuevo_aviso'):
        titulo=st.text_input('Título'); mensaje=st.text_area('Mensaje'); destino=st.selectbox('Destino',['Todos']+CENTROS+['Técnicos concretos'])
        elegidos=st.multiselect('Técnicos',sorted(TECNICOS),disabled=destino!='Técnicos concretos')
        c1,c2=st.columns(2); caduca=c1.date_input('Visible hasta',date.today()+timedelta(days=14)); importante=c2.checkbox('Marcar como importante')
        objetivos=_destinatarios_aviso(destino,elegidos)
        enviar_correo=st.checkbox('📧 Enviar también por email',value=False,help='El aviso se publicará siempre en la plataforma. Activa esta opción para enviarlo además al correo corporativo de los destinatarios.')
        if enviar_correo:
            con_correo=sum(1 for t in objetivos if correo_tecnico(t))
            st.caption(f'📨 Destinatarios seleccionados: {len(objetivos)} técnico(s) · {con_correo} con correo disponible.')
        publicar=st.form_submit_button('📢 Publicar aviso',type='primary')
    if publicar:
        if not titulo.strip() or not mensaje.strip(): st.error('Indica título y mensaje.')
        elif destino=='Técnicos concretos' and not elegidos: st.error('Selecciona al menos un técnico.')
        else:
            objetivos=_destinatarios_aviso(destino,elegidos)
            a={'id':_id_estable(titulo,mensaje,datetime.now().isoformat()),'titulo':titulo.strip(),'mensaje':mensaje.strip(),'destino':destino,'tecnicos':elegidos,'caduca':caduca.isoformat(),'importante':importante,'activo':True,'creado':datetime.now().isoformat(timespec='seconds'),'creado_por':st.session_state.usuario_actual,'email_solicitado':bool(enviar_correo),'destinatarios_email':len(objetivos) if enviar_correo else 0}
            accion=f'Aviso publicado: {titulo} · {destino}' + (f' · email solicitado a {len(objetivos)} técnico(s)' if enviar_correo else ' · solo plataforma')
            if guardar_portal({RUTA_AVISOS_COORD:AVISOS_COORD+[a]},accion,'Avisos'):
                st.success('✅ Aviso publicado correctamente en la plataforma.')
                if enviar_correo:
                    enviados,sin_correo,errores=_enviar_aviso_email(titulo.strip(),mensaje.strip(),importante,objetivos)
                    if enviados: st.success(f'📧 {len(enviados)} correo(s) enviado(s) correctamente.')
                    if sin_correo: st.warning('⚠️ Sin dirección de correo: ' + ', '.join(sin_correo))
                    if errores:
                        st.error(f'No se pudieron enviar {len(errores)} correo(s).')
                        with st.expander('Ver detalle de errores'):
                            for e in errores: st.write('• '+e)
                st.info('Puedes recargar la página para ver el nuevo aviso en el histórico.')
    st.subheader('Avisos publicados')
    for a in reversed(AVISOS_COORD):
        canal=' · 📧 Email solicitado' if a.get('email_solicitado') else ' · Solo plataforma'
        st.markdown(f'<div class="ops-card"><div class="title">{"⚠️ IMPORTANTE · " if a.get("importante") else ""}{escape(a.get("titulo",""))}</div><div style="font-size:13px;color:#334e5b">{escape(a.get("mensaje",""))}</div><div class="note">Destino: {escape(a.get("destino",""))} · Hasta {escape(a.get("caduca",""))}{canal}</div></div>',unsafe_allow_html=True)
        if a.get('activo',True) and st.button('Archivar',key='arch_'+str(a.get('id'))):
            nuevo=copy.deepcopy(AVISOS_COORD)
            for x in nuevo:
                if x.get('id')==a.get('id'): x['activo']=False
            if guardar_portal({RUTA_AVISOS_COORD:nuevo},f"Aviso archivado: {a.get('titulo')}",'Avisos'): st.rerun()


def render_inicio():
    if ES_TECNICO:
        render_mi_espacio(); return
    st.markdown('''<style>
    .home-box {--accent:#64748b;--surface:#f1f5f9;--ink:#334155;
      background:var(--surface);color:var(--ink);border:1px solid #dbe3ea;
      border-top:4px solid var(--accent);border-radius:14px;padding:16px 17px;margin:7px 0 12px;box-shadow:0 5px 16px rgba(15,43,56,.04);}
    .home-box.success,.home-badge.success {--accent:#15803d;--surface:#f0fdf4;--ink:#166534;}
    .home-box.warning,.home-badge.warning {--accent:#b45309;--surface:#fffbeb;--ink:#92400e;}
    .home-box.danger,.home-badge.danger {--accent:#b91c1c;--surface:#fef2f2;--ink:#991b1b;}
    .home-box.info,.home-badge.info {--accent:#0369a1;--surface:#eff6ff;--ink:#075985;}
    .home-box.neutral,.home-badge.neutral {--accent:#64748b;--surface:#f1f5f9;--ink:#334155;}
    .home-value {font-size:36px;font-weight:780;letter-spacing:-.04em;line-height:1.15;margin:9px 0 7px;}
    .home-label {font-weight:700;font-size:13px;letter-spacing:.01em;}
    .home-note {font-size:13px;margin-top:8px;}
    .home-badge {display:inline-block;border-radius:999px;padding:5px 10px;
      background:var(--surface);color:var(--ink);border:1px solid var(--accent);
      font-size:12px;font-weight:700;margin:4px 4px 4px 0;}
    .home-person {padding:12px 0;border-top:1px solid #dbe3ea;margin-top:12px;}
    .home-person strong {display:block;color:#172b3a;margin-bottom:4px;}
    .home-guard {margin:13px 0 4px;padding:11px 12px;border-radius:10px;background:#e8f4f7;border:1px solid #b9dce5;color:#123f4d;}
    .home-guard-title {font-size:11px;font-weight:800;text-transform:uppercase;letter-spacing:.04em;color:#0b667c;margin-bottom:4px;}
    .home-guard strong {display:block;font-size:14px;color:#123f4d;margin-bottom:3px;}
    .home-guard-next {font-size:12px;color:#536b78;margin-top:5px;}
    .home-box h3 {margin:0 0 8px;font-size:19px;color:var(--ink);}
    </style>''', unsafe_allow_html=True)
    st.markdown(f"""<div class="eh-page-head"><div><div class="eh-overline">PANEL DE CONTROL / COORDINACIÓN</div><div class="eh-heading">Dashboard</div><div class="eh-subtitle">Visión global de los técnicos y la operativa de los Complejos Industriales</div></div><div class="eh-page-pill">● &nbsp; {escape(centro)} &nbsp; · &nbsp; {dd_anio}</div></div>""", unsafe_allow_html=True)
    st.markdown('<div class="eh-searchline">GESTIÓN OPERATIVA <span>Accesos rápidos a las principales áreas</span></div>',unsafe_allow_html=True)
    ac1, ac2, ac3, ac4 = st.columns(4)
    for columna, texto, destino in [(ac1, '▦  Cuadrante', 'Cuadrante'), (ac2, '◷  Guardias', 'Guardias'), (ac3, '▤  Solicitudes', 'Solicitudes'), (ac4, '♙  Técnicos', 'Técnicos')]:
        if columna.button(texto, key=f'eh_rapido_{destino}', use_container_width=True):
            st.session_state['v172_pagina'] = destino
            st.rerun()
    st.markdown('<div class="eh-searchline">RESUMEN DEL EQUIPO <span>Selecciona el día de consulta</span></div>',unsafe_allow_html=True)
    fecha = st.date_input('Fecha de planificación', value=date.today())
    if fecha.year not in ANOS_DISPONIBLES:
        st.warning('Selecciona una fecha de los años configurados.'); return
    estados = {t: disponibilidad(t, fecha) for t in visibles}
    # Resumen operativo superior: guardias activas y activaciones del día.
    cis_visibles = sorted({TECNICOS[t]['ci'] for t in visibles})
    guardias_hoy = 0
    for ci_op in cis_visibles:
        activa_ci = False
        for tg in [x for x in visibles if TECNICOS[x]['ci'] == ci_op]:
            if any(ini <= fecha <= fin for ini,fin in periodos_guardia_reales(REGISTROS_GUARDIAS, tecnico=tg)):
                activa_ci = True; break
        guardias_hoy += int(activa_ci)
    activaciones_hoy = sum(1 for a in ACTIVACIONES_GUARDIA if a.get('fecha') == fecha.isoformat() and a.get('tecnico') in visibles)
    st.markdown(f'<div class="ci-v171-section"><strong>📊 Resumen operativo · {fecha:%d/%m/%Y}</strong><span>👥 {len(visibles)} técnicos &nbsp;·&nbsp; 🛡️ {guardias_hoy} CI de guardia &nbsp;·&nbsp; ⚡ {activaciones_hoy} activaciones</span></div>', unsafe_allow_html=True)
    centros = sorted({TECNICOS[t]['ci'] for t in visibles})
    sin_cobertura = [c for c in centros if any(obtener_horas_jornada_real(t,fecha.year,fecha.month,fecha.day)>0 for t in visibles if TECNICOS[t]['ci']==c) and not any(estados[t][1]>0 for t in visibles if TECNICOS[t]['ci']==c)]
    avisos = [t for t in visibles if estado_prl(t)[0] != 'Vigente']
    caducados = sum(estado_prl(t)[0]=='Caducado' for t in visibles)
    proximos = sum(estado_prl(t)[2] is not None and 0 <= estado_prl(t)[2] < 60 for t in visibles)
    faltan = sum(estado_prl(t)[2] is None for t in visibles)
    ausentes = [t for t,(e,h) in estados.items() if e in ('Ausente','Formación','Parcial')]
    indicadores = [
        ('Disponibles / parciales',sum(h>0 for _,h in estados.values()),'success' if any(h>0 for _,h in estados.values()) else 'neutral','Personas con horas previstas disponibles'),
        ('Ausencias / parciales',len(ausentes),'warning' if ausentes else 'success','Incluye permisos parciales y formación'),
        ('Centros sin cobertura',len(sin_cobertura),'danger' if sin_cobertura else 'success','Requieren revisión de la planificación' if sin_cobertura else 'Sin centros laborables totalmente descubiertos'),
        ('PRL por revisar',len(avisos),'danger' if caducados else 'warning' if proximos else 'neutral' if faltan else 'success',f'{caducados} caducados · {proximos} próximos · {faltan} sin datos')]
    for col,(label,value,color,nota),icono in zip(st.columns(4),indicadores,['👥','📆','🏭','🦺']):
        acento = {'success':'#0d9279','warning':'#df9b28','danger':'#db5963','neutral':'#7695a4'}.get(color,'#0f8192')
        col.markdown(f'<div class="eh-kpi" style="--accent:{acento}"><div class="eh-kpi-top"><span class="eh-kpi-icon">{icono}</span><span class="eh-kpi-dots">···</span></div><div class="eh-kpi-label">{escape(label)}</div><div class="eh-kpi-num">{value}</div><div class="eh-kpi-note"><span>↗</span> {escape(nota)}</div></div>',unsafe_allow_html=True)
    st.caption('Disponibilidad prevista, no fichajes. PRL se evalúa a fecha de hoy. Cobertura alerta cuando un centro laborable queda sin personal disponible; no hay mínimos de dotación configurados.')
    if sin_cobertura:
        st.error('SIN COBERTURA PREVISTA: '+', '.join(sin_cobertura)+'. Revisa la asignación de personal.')
    # Analítica visual: calculada a partir de la misma disponibilidad que usa el resto de la app.
    st.markdown('<div class="eh-searchline">ANÁLISIS DE DISPONIBILIDAD <span>Datos reales de planificación, no fichajes</span></div>',unsafe_allow_html=True)
    _disponibles_ci = []
    for _ci in centros:
        _equipo = [t for t in visibles if TECNICOS[t]['ci'] == _ci]
        _disponibles_ci.append({'Complejo': _ci, 'Disponibles': sum(estados[t][1] > 0 for t in _equipo), 'No disponibles': sum(estados[t][1] <= 0 for t in _equipo)})
    _graf, _resumen = st.columns([1.8,1],gap='medium')
    with _graf:
        st.markdown('<div class="eh-panel-heading"><strong>Disponibilidad por complejo</strong><span>Comparativa de equipos · Fecha seleccionada</span></div>',unsafe_allow_html=True)
        if _disponibles_ci:
            _datos_graf = pd.DataFrame(_disponibles_ci).set_index('Complejo')
            st.bar_chart(_datos_graf, color=['#1265f5','#b8d4fc'], stack=True, height=300)
        else:
            st.info('No hay datos para la selección actual.')
    with _resumen:
        st.markdown('<div class="eh-panel-heading"><strong>Estado general</strong><span>Resumen de coordinación</span></div>',unsafe_allow_html=True)
        _tot = len(visibles)
        _ok = sum(h>0 for _,h in estados.values())
        _pct = round(_ok*100/_tot) if _tot else 0
        st.markdown(f'<div class="eh-big-percent">{_pct}<span>%</span></div><div class="eh-small-text">Disponibilidad prevista del equipo</div><div class="eh-progress"><div style="width:{_pct}%"></div></div><div class="eh-statline"><span>Técnicos visibles</span><b>{_tot}</b></div><div class="eh-statline"><span>Disponibles</span><b>{_ok}</b></div><div class="eh-statline"><span>Ausencias o jornada sin horas</span><b>{_tot-_ok}</b></div><div class="eh-statline"><span>CI sin cobertura</span><b>{len(sin_cobertura)}</b></div>',unsafe_allow_html=True)
    st.markdown('<div class="eh-searchline">EQUIPOS Y COBERTURA <span>Detalle por complejo industrial</span></div>',unsafe_allow_html=True)
    st.markdown('<div class="ci-section-label">Cobertura y guardias</div>', unsafe_allow_html=True)
    st.subheader('Situación por CI')
    st.caption('Vista compacta por complejo industrial. Las tarjetas se distribuyen en dos columnas para aprovechar mejor el espacio y evitar huecos entre centros.')
    columnas_ci = st.columns(2, gap='medium')
    for idx,c in enumerate(centros):
        col = columnas_ci[idx % 2]
        miembros = [t for t in visibles if TECNICOS[t]['ci']==c]
        no_laborable = all(estados[t][0]=='No laborable' for t in miembros)
        hay_ausencias = any(t in ausentes for t in miembros)
        color,etiqueta = ('neutral','NO LABORABLE') if no_laborable else ('danger','SIN COBERTURA') if c in sin_cobertura else ('warning','COBERTURA CON AUSENCIAS') if hay_ausencias else ('success','EQUIPO DISPONIBLE')
        # Guardia del CI para la fecha de planificación seleccionada.
        # Los registros contiguos/solapados del mismo técnico se tratan como un único periodo real.
        guardia_actual = []
        proximas_guardias = []
        for tg in [x for x,v in TECNICOS.items() if v.get('activo', True) and v.get('ci') == c]:
            for ini_g, fin_g in periodos_guardia_reales(REGISTROS_GUARDIAS, tecnico=tg):
                if ini_g <= fecha <= fin_g:
                    guardia_actual.append((tg, ini_g, fin_g))
                elif ini_g > fecha:
                    proximas_guardias.append((ini_g, fin_g, tg))
        guardia_actual.sort(key=lambda x: (x[1], x[0]))
        proximas_guardias.sort(key=lambda x: (x[0], x[2]))
        if guardia_actual:
            tg, ini_g, fin_g = guardia_actual[0]
            guardia_html = (
                f'<div class="home-guard"><div class="home-guard-title">🛡️ Guardia actual</div>'
                f'<strong>{escape(tg)}</strong><div>{ini_g:%d/%m/%Y} → {fin_g:%d/%m/%Y}</div>'
            )
            if proximas_guardias:
                p_ini, p_fin, p_t = proximas_guardias[0]
                guardia_html += f'<div class="home-guard-next">Próxima: <b>{escape(p_t)}</b> · {p_ini:%d/%m/%Y} → {p_fin:%d/%m/%Y}</div>'
            guardia_html += '</div>'
        else:
            guardia_html = '<div class="home-guard"><div class="home-guard-title">🛡️ Guardia actual</div><strong>Sin guardia asignada</strong>'
            if proximas_guardias:
                p_ini, p_fin, p_t = proximas_guardias[0]
                guardia_html += f'<div class="home-guard-next">Próxima: <b>{escape(p_t)}</b> · {p_ini:%d/%m/%Y} → {p_fin:%d/%m/%Y}</div>'
            guardia_html += '</div>'
        detalle = guardia_html
        for t in miembros:
            estado,horas = estados[t]
            tipo = tipo_registro(valor_registro(t,fecha))
            motivo = LEYENDA.get(tipo,(tipo,''))[0] if tipo else estado
            tono = 'neutral' if estado=='No laborable' else 'warning' if estado in ('Ausente','Parcial') else 'info' if estado=='Formación' else 'success'
            if estado=='No laborable': motivo = 'No laborable' + (f' · {motivo}' if tipo else '')
            detalle += f'<div class="home-person"><strong>{escape(t)}</strong><span class="home-badge {tono}">{escape(motivo)}</span><div class="home-note">{horas:g} h disponibles previstas' + (' · Ausencia parcial' if estado=='Parcial' else '') + '</div></div>'
        col.markdown(f'<div class="home-box {color}"><h3>{escape(c)}</h3><span class="home-badge {color}">{etiqueta}</span>{detalle}</div>',unsafe_allow_html=True)
    st.subheader('Reconocimientos PRL · acciones pendientes')
    st.caption(f'Estado a fecha de hoy ({date.today():%d/%m/%Y}), independiente de la fecha de planificación seleccionada.')
    ordenados = sorted(avisos,key=lambda t:(aviso_prl_visual(t)[0],estado_prl(t)[2] if estado_prl(t)[2] is not None else 99999,t))
    if not ordenados:
        st.success('Todos los reconocimientos del equipo seleccionado están vigentes y no vencen en los próximos 60 días.')
    for i in range(0,len(ordenados),2):
        for col,t in zip(st.columns(2),ordenados[i:i+2]):
            _,color,titular,accion = aviso_prl_visual(t)
            cad = estado_prl(t)[1]
            fecha_txt = cad.strftime('%d/%m/%Y') if cad else 'Sin fecha registrada'
            col.markdown(f'<div class="home-box {color}"><span class="home-badge {color}">{escape(titular)}</span><h3>{escape(t)}</h3><div>{escape(TECNICOS[t]["ci"])} · {fecha_txt}</div><div class="home-note">{escape(accion)}</div></div>',unsafe_allow_html=True)
    if ordenados:
        st.caption('Actualiza fechas y observaciones desde Técnicos → Editar datos de acceso.')

def cuadrante_html(tecnicos, mes, anio):
    dias = range(1,calendar.monthrange(anio,mes)[1]+1)
    texto = '<div class="grid-wrap"><table class="grid"><thead><tr><th class="name">Técnico / centro</th>'
    for d in dias:
        texto += f'<th>{d}<br>{["L","M","X","J","V","S","D"][date(anio,mes,d).weekday()]}</th>'
    texto += '</tr></thead><tbody>'
    for t in tecnicos:
        texto += f'<tr><td class="name">{escape(t)}<br><span class="subtle">{escape(TECNICOS[t]["ci"])}</span></td>'
        for d in dias:
            fecha = date(anio,mes,d)
            val = valor_registro(t,fecha)
            tipo = tipo_registro(val)
            if not tipo:
                tipo = 'FEST' if (mes,d) in FESTIVOS_POR_ANIO.get(anio,{}).get(TECNICOS[t]['ci'],[]) else 'SAB' if fecha.weekday()==5 else 'DOM' if fecha.weekday()==6 else ''
            color = LEYENDA.get(tipo,('', '#fff'))[1]
            desc = LEYENDA.get(tipo,('Sin marca',''))[0]
            gasto = consumo(t,fecha,val)
            detalle = f' · HE {gasto["HE"]:g} h / HLD {gasto["HLD"]:g} h' if tipo in ('HE','HLD','HE+HLD') else ''
            clase = 'today' if fecha==date.today() else ''
            texto += f'<td class="{clase}" style="background:{color}" title="{escape(desc+detalle,quote=True)}">{escape(tipo or "·")}</td>'
        texto += '</tr>'
    return texto+'</tbody></table></div>'

def registrar_ausencia():
    st.subheader('Registrar ausencia o permiso')
    t = st.selectbox('Técnico',visibles,key='aus_tec')
    cols = st.columns(2)
    minimo,maximo = date(dd_anio,1,1),date(dd_anio,12,31)
    defecto = date.today() if date.today().year==dd_anio else minimo
    ini = cols[0].date_input('Desde',defecto,min_value=minimo,max_value=maximo,key=f'ini_{dd_anio}')
    fin = cols[1].date_input('Hasta',ini,min_value=minimo,max_value=maximo,key=f'fin_{dd_anio}_{ini}')
    tipo = st.selectbox('Tipo', [k for k in LEYENDA if k not in ('FEST','SAB','DOM')]+['BORRAR'],format_func=lambda k: LEYENDA[k][0] if k in LEYENDA else 'Eliminar marcas del rango')
    solo_laborables = st.checkbox('Solo días laborables según el calendario del centro',value=True)

    if fin < ini:
        st.error('La fecha final no puede ser anterior a la inicial.'); return
    fechas = [ini+timedelta(days=i) for i in range((fin-ini).days+1)]
    if solo_laborables:
        fechas = [f for f in fechas if obtener_horas_jornada_real(t,f.year,f.month,f.day)>0]
    if not fechas:
        st.info('No hay días aplicables en el rango.'); return

    # HE/HLD: por defecto se registra la jornada completa REAL de cada fecha.
    # Esto permite que un rango respete automáticamente viernes, verano, bolsas, etc.
    he,hld = 0.,0.
    jornada_completa = False
    if tipo in ('HE','HLD'):
        jornada_completa = st.checkbox('Registrar jornada completa', value=True,
                                       help='Calcula automáticamente las horas máximas de cada día según la jornada configurada.')
        if not jornada_completa:
            jornada_ref = max(0.0, obtener_horas_jornada_real(t,ini.year,ini.month,ini.day))
            etiqueta = 'HE' if tipo=='HE' else 'HLD'
            valor_defecto = float(jornada_ref) if len(fechas)==1 and jornada_ref>0 else 1.0
            manual = st.number_input(f'Horas {etiqueta} por día',min_value=0.,max_value=24.,value=valor_defecto,step=.5)
            if tipo=='HE': he=manual
            else: hld=manual
    elif tipo=='HE+HLD':
        st.caption('Para combinar HE + HLD indica el reparto diario. La suma no puede superar la jornada real de cada fecha.')
        jornada_ref = max(0.0, obtener_horas_jornada_real(t,ini.year,ini.month,ini.day))
        he = st.number_input('Horas HE por día',min_value=0.,max_value=24.,value=0.,step=.5)
        hld_defecto = float(jornada_ref) if len(fechas)==1 and jornada_ref>0 else 1.0
        hld = st.number_input('Horas HLD por día',min_value=0.,max_value=24.,value=hld_defecto,step=.5)

    # Desglose previo: muestra exactamente qué se va a registrar cada día.
    desglose = []
    for f in fechas:
        jornada = float(obtener_horas_jornada_real(t,f.year,f.month,f.day))
        he_dia = jornada if tipo=='HE' and jornada_completa else he if tipo in ('HE','HE+HLD') else 0.0
        hld_dia = jornada if tipo=='HLD' and jornada_completa else hld if tipo in ('HLD','HE+HLD') else 0.0
        desglose.append({'fecha':f,'jornada':jornada,'he':float(he_dia),'hld':float(hld_dia)})

    if tipo in ('HE','HLD','HE+HLD'):
        st.markdown('#### Desglose del periodo')
        filas_desglose=[]
        dias_semana=['Lun','Mar','Mié','Jue','Vie','Sáb','Dom']
        for x in desglose:
            consumo_dia=x['he']+x['hld']
            filas_desglose.append({
                'Fecha':f"{dias_semana[x['fecha'].weekday()]} {x['fecha']:%d/%m/%Y}",
                'Jornada prevista':f"{x['jornada']:g} h",
                'HE':f"{x['he']:g} h" if x['he'] else '—',
                'HLD':f"{x['hld']:g} h" if x['hld'] else '—',
                'Total a registrar':f"{consumo_dia:g} h"
            })
        tabla(filas_desglose)
        total_he=sum(x['he'] for x in desglose); total_hld=sum(x['hld'] for x in desglose)
        partes=[]
        if total_he: partes.append(f'HE: {total_he:g} h')
        if total_hld: partes.append(f'HLD: {total_hld:g} h')
        st.info(f"Total del periodo: {' · '.join(partes)} · {len(fechas)} día{'s' if len(fechas)!=1 else ''} laborable{'s' if len(fechas)!=1 else ''}.")

    propuesta = copy.deepcopy(REGISTROS)
    existentes, conflictos = [], []
    for x in desglose:
        f=x['fecha']; jornada=x['jornada']; he_dia=x['he']; hld_dia=x['hld']
        key = (f.year,t,str(f.month),str(f.day))
        if propuesta.get(key): existentes.append(f)
        if tipo in ('HE','HLD','HE+HLD') and (he_dia+hld_dia<=0 or he_dia+hld_dia>jornada+1e-9):
            st.error(f'{f:%d/%m/%Y}: las horas deben ser positivas y no superar la jornada ({jornada:g} h).'); return
        if tipo=='BORRAR': propuesta.pop(key,None)
        elif tipo=='HE+HLD': propuesta[key]={'tipo':tipo,'he_horas':he_dia,'hld_horas':hld_dia,'anio':f.year,'tec':t}
        elif tipo in ('HE','HLD'): propuesta[key]={'tipo':tipo,'horas_gastadas':he_dia if tipo=='HE' else hld_dia,'anio':f.year,'tec':t}
        else: propuesta[key]=tipo
        if tipo!='BORRAR':
            for otro in visibles_del_centro(t):
                if otro!=t and valor_registro(otro,f): conflictos.append({'Fecha':str(f),'Técnico':otro,'Marca':tipo_registro(valor_registro(otro,f))})
    _,antes = saldos(t,dd_anio)
    _,despues = saldos(t,dd_anio,propuesta)
    st.caption(f'{len(fechas)} días afectados. Se sustituyen {len(existentes)} registros existentes; no se duplican consumos.')
    tabla([{'Bolsa':k,'Unidad':'días' if k in ('V','VPA') else 'horas','Disponible':antes[k],'Consumo neto':round(antes[k]-despues[k],2),'Saldo resultante':despues[k]} for k in antes])
    excede = any(despues[k]<0 and despues[k]<antes[k] for k in antes)
    if excede: st.error('El cambio supera el saldo disponible.')
    if conflictos:
        st.warning('Hay otras marcas en el mismo centro. Revisa si afectan a la cobertura.'); tabla(conflictos)
    firma = hashlib.sha256(repr((t,ini,fin,tipo,[(x['fecha'].isoformat(),x['he'],x['hld']) for x in desglose],solo_laborables)).encode()).hexdigest()[:16]
    correo_tecnico = str(PERFILES_TECNICOS.get(t, {}).get('correo', '')).strip()
    notificaciones_activas = bool(CONFIG_NOTIFICACIONES.get('notificar_tecnicos', True))
    if notificaciones_activas and correo_tecnico:
        st.info(f'📧 Al confirmar, se enviará una notificación a **{correo_tecnico}**.')
    elif notificaciones_activas:
        st.warning(f'📧 {t} no tiene Correo Minsait configurado. El registro se guardará, pero no podrá enviarse la notificación.')
    else:
        st.caption('🔕 Las notificaciones automáticas a técnicos están desactivadas en Configuración → Avisos por email.')
    confirmado = st.checkbox('He revisado el consumo, las sustituciones y los solapamientos.',key=f'confirmar_{firma}')
    if st.button('Confirmar registro',type='primary',disabled=not confirmado or excede):
        accion = f'{t}: {tipo}, {ini} a {fin}, {len(fechas)} días; solapamientos: {len(conflictos)}'
        if guardar_cambios({RUTA_BDD:serializar_registros(propuesta)},accion):
            ok_mail, resultado_mail = notificar_cambio_planificacion(t, tipo, ini, fin, fechas, desglose, accion_borrar=(tipo=='BORRAR'))
            st.session_state['aviso_email_planificacion'] = ('success' if ok_mail else 'warning', resultado_mail)
            st.rerun()

def visibles_del_centro(t):
    return [n for n,v in TECNICOS.items() if v['ci']==TECNICOS[t]['ci']]

def informe_mensual_html(equipo, mes, anio):
    """Informe autónomo y filtrado. No exporta DNI, NIP ni observaciones PRL."""
    inicio = date(anio, mes, 1)
    fin = date(anio, mes, calendar.monthrange(anio, mes)[1])
    hoy = date.today()
    centros = sorted({TECNICOS[t]['ci'] for t in equipo})
    filas_aus, filas_cob, filas_prl, filas_saldos = [], [], [], []
    dias_vac = 0
    horas_parciales = 0.
    for t in equipo:
        for d in range(1, fin.day+1):
            f = date(anio, mes, d)
            val = valor_registro(t, f)
            tipo = tipo_registro(val)
            if not tipo:
                continue
            gasto = consumo(t, f, val)
            dias_vac += gasto['V'] + gasto['VPA']
            horas_parciales += gasto['HE'] + gasto['HLD']
            detalle = f"HE: {gasto['HE']:g} h · HLD: {gasto['HLD']:g} h" if tipo in ('HE', 'HLD', 'HE+HLD') else 'Marca de día'
            filas_aus.append({'Fecha':f.strftime('%d/%m/%Y'),'Técnico':t,'Centro':TECNICOS[t]['ci'],
                             'Planificación':LEYENDA.get(tipo,(tipo,''))[0],'Detalle':detalle})
        estado, cad, dias = estado_prl(t)
        # Incluye vencimientos próximos a hoy y los que afectan al mes elegido.
        if cad is None or cad <= max(fin, hoy+timedelta(days=60)):
            if cad is None:
                etiqueta, accion = 'Sin información', 'Completar fecha de reconocimiento'
            elif cad < hoy:
                etiqueta, accion = f'Caducado hace {abs(dias)} días', 'Revisar renovación'
            elif cad == hoy:
                etiqueta, accion = 'Caduca hoy', 'Gestionar renovación'
            else:
                etiqueta = f'Caduca en {dias} días'
                accion = 'Gestionar cita' if dias < 30 else 'Planificar renovación'
            relacion = 'Sin fecha' if cad is None else 'Vence antes del mes' if cad < inicio else 'Vence en el mes' if cad <= fin else 'Vence después del mes'
            filas_prl.append({'Técnico':t,'Centro':TECNICOS[t]['ci'],'Caducidad':cad.strftime('%d/%m/%Y') if cad else 'Sin datos',
                              'Estado a fecha de emisión':etiqueta,'Relación con el mes':relacion,'Acción':accion,
                              '_orden':(0 if cad and cad < hoy else 1 if cad else 2, cad or date.max)})
        _, pendientes = saldos(t, anio)
        filas_saldos.append({'Técnico':t,'Vacaciones (días)':pendientes['V'],'VPA (días)':pendientes['VPA'],
                             'HLD (h)':pendientes['HLD'],'HE (h)':pendientes['HE']})
    # Nunca deducir cobertura de un centro solo a partir de una selección parcial.
    centros_completos = [c for c in centros if all(t in equipo for t,v in TECNICOS.items() if v['ci']==c)]
    centros_parciales = [c for c in centros if c not in centros_completos]
    for c in centros_completos:
        miembros = [t for t in equipo if TECNICOS[t]['ci']==c]
        for d in range(1, fin.day+1):
            f = date(anio, mes, d)
            laborable = any(obtener_horas_jornada_real(t,anio,mes,d)>0 for t in miembros)
            disponibles = [t for t in miembros if disponibilidad(t,f)[1]>0]
            if laborable and not disponibles:
                filas_cob.append({'Fecha':f.strftime('%d/%m/%Y'),'Centro':c,'Situación':'Sin personal disponible previsto',
                                  'Técnicos':', '.join(miembros)})
    filas_prl.sort(key=lambda x:x['_orden'])
    for fila in filas_prl: fila.pop('_orden')
    def tabla_html(filas, vacio):
        if not filas:
            return f'<p class="empty">{escape(vacio)}</p>'
        return '<div class="scroll">'+pd.DataFrame(filas).to_html(index=False,escape=True,border=0)+'</div>'
    css = '''body{font-family:Segoe UI,Arial,sans-serif;background:#f4f6f9;color:#18313e;margin:0;padding:28px}
    main{max-width:1500px;margin:auto;background:white;padding:30px;border-radius:14px}
    h1{margin:8px 0;font-size:28px}h2{font-size:20px;margin-top:32px;border-bottom:2px solid #e2e8f0;padding-bottom:10px}
    .muted{color:#536977;font-size:13px}.metrics{display:flex;gap:14px;flex-wrap:wrap;margin:24px 0}
    .metric{flex:1;min-width:150px;border-radius:10px;padding:16px;background:#edf6f8;border-top:4px solid #07566a}
    .metric strong{display:block;font-size:28px;margin-top:6px}.warn{background:#fff7e6;border-color:#b45309}.danger{background:#fef2f2;border-color:#b91c1c}
    table{border-collapse:collapse;width:100%;font-size:12px}th{background:#123b49;color:white;text-align:left;padding:10px}
    td{border-bottom:1px solid #e2e8f0;padding:9px}tbody tr:nth-child(even){background:#f8fafc}
    .scroll,.grid-wrap{overflow-x:auto}.grid{white-space:nowrap;font-size:10px}.grid td,.grid th{padding:7px 5px;text-align:center}
    .grid .name{text-align:left;min-width:165px}.subtle{font-size:10px;color:#536977}
    .legend span{display:inline-block;padding:5px 9px;margin:4px;border-radius:5px;font-size:11px}
    .empty{background:#f0f7f4;padding:13px;border-radius:8px}.notice{padding:12px;border-left:4px solid #b45309;background:#fffbeb}
    footer{margin-top:32px;border-top:1px solid #ddd;padding-top:12px;font-size:12px;color:#536977}
    @page{size:A4 landscape;margin:10mm}@media print{body{padding:0;background:white}main{padding:0;max-width:none}
    th,td,.metric,.legend span{-webkit-print-color-adjust:exact;print-color-adjust:exact}thead{display:table-header-group}
    tr,.metric{break-inside:avoid}h2{break-after:avoid}.scroll,.grid-wrap{overflow:visible}.grid{font-size:8px}.grid td,.grid th{padding:4px 2px}.grid .name{min-width:110px}}
    '''
    prl_caducados = sum(estado_prl(t)[0]=='Caducado' for t in equipo)
    resumen = [('Técnicos incluidos',len(equipo),''),('Vacaciones / VPA · días-persona',dias_vac,''),
               ('Días-centro sin cobertura',len(filas_cob),'danger' if filas_cob else ''),
               ('PRL por revisar',len(filas_prl),'danger' if prl_caducados else 'warn' if filas_prl else '')]
    tarjetas = ''.join(f'<div class="metric {clase}">{escape(label)}<strong>{valor}</strong></div>' for label,valor,clase in resumen)
    leyenda = ''.join(f'<span style="background:{color}">{escape(k)} · {escape(desc)}</span>' for k,(desc,color) in LEYENDA.items())
    nota_cob = '<p class="notice">Cobertura no evaluada en '+escape(', '.join(centros_parciales))+': el filtro no incluye a todo el centro.</p>' if centros_parciales else ''
    festivos = [{'Centro':c,'Fecha':date(anio,mes,d).strftime('%d/%m/%Y')} for c in centros for m,d in FESTIVOS_POR_ANIO.get(anio,{}).get(c,[]) if m==mes]
    return ('<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
            f'<title>Planificación CI · {MESES[mes]} {anio}</title><style>{css}</style></head><body><main>'
            f'<div class="muted">INDRA · INFRAESTRUCTURAS Y SISTEMAS · CI</div><h1>Planificación de {MESES[mes].lower()} {anio}</h1>'
            f'<p>Centros: {escape(", ".join(centros))} · {len(equipo)} técnicos incluidos</p>'
            f'<p class="muted">Emitido el {datetime.now():%d/%m/%Y %H:%M}. Fotografía de los registros en el momento de la descarga.</p>'
            f'<div class="metrics">{tarjetas}</div><p class="muted">Vacaciones: suma de días registrados por persona. HE/HLD planificadas en el mes: {horas_parciales:g} h. Disponibilidad prevista, no presencia confirmada.</p>'
            '<h2>1. Cuadrante mensual</h2>'+cuadrante_html(equipo,mes,anio)+f'<div class="legend">{leyenda}</div>'
            '<h2>2. Cobertura que requiere revisión</h2>'+nota_cob+tabla_html(filas_cob,'No se detectan días laborables sin cobertura en los centros evaluados.')+
            '<p class="muted">Se alerta si no queda ninguna persona con horas disponibles. No se validan mínimos de dotación ni solapamientos horarios de permisos parciales.</p>'
            '<h2>3. Reconocimientos PRL por revisar</h2>'+
            f'<p class="muted">Estado calculado a {hoy:%d/%m/%Y}. Incluye fechas desconocidas y caducidades hasta {max(fin,hoy+timedelta(days=60)):%d/%m/%Y}: fin del mes o próximos 60 días desde la emisión, lo que sea posterior.</p>'+
            tabla_html(filas_prl,'No hay reconocimientos pendientes de revisión en el horizonte indicado.')+
            '<h2>4. Detalle de ausencias, permisos y formación</h2>'+tabla_html(filas_aus,'No hay marcas registradas para este mes.')+
            '<h2>5. Saldos anuales disponibles</h2><p class="muted">Descuentan todos los registros del año, incluidos los de meses posteriores. No son saldos al cierre del mes.</p>'+
            tabla_html(filas_saldos,'Sin técnicos seleccionados.')+
            '<h2>6. Festivos del mes</h2>'+tabla_html(festivos,'No hay festivos configurados para el mes y los centros seleccionados.')+
            '<footer>Uso interno · Gestión de Técnicos CI · Juan Pedro Murillo Huete. No incluye DNI, NIP ni observaciones de reconocimientos.</footer></main></body></html>')

# v19.5 · Planificación anual y trazabilidad de vacaciones (solo lectura).
def resumen_vacaciones_ejercicio(tecnico, ejercicio):
    """Distingue disfrute efectivo, reservas futuras y saldo sin asignar.

    Los VPA del ejercicio siguiente se atribuyen al ejercicio de origen.
    No presupone que una marca VPA del propio ejercicio sea vacación ordinaria.
    """
    cupo = int(TECNICOS[tecnico].get('vac_totales', 0) or 0)
    hoy = date.today()
    fechas_v = sorted(date(a, int(m), int(d)) for (a, t, m, d), v in REGISTROS.items()
                     if a == ejercicio and t == tecnico and tipo_registro(v) == 'V')
    fechas_traspaso = sorted(date(a, int(m), int(d)) for (a, t, m, d), v in REGISTROS.items()
                            if a == ejercicio + 1 and t == tecnico and tipo_registro(v) == 'VPA')
    disfrutadas = sum(f <= hoy for f in fechas_v + fechas_traspaso)
    programadas = sum(f > hoy for f in fechas_v + fechas_traspaso)
    pendientes = cupo - len(fechas_v) - len(fechas_traspaso)
    return {'ejercicio': ejercicio, 'cupo': cupo, 'disfrutadas': disfrutadas,
            'programadas': programadas, 'en_ejercicio': len(fechas_v),
            'traspasadas': len(fechas_traspaso), 'pendientes': pendientes,
            'fechas_v': fechas_v, 'fechas_traspaso': fechas_traspaso}


def exportar_cuadrante_excel(equipo, anio, mes=None):
    """Exportación de planificación sin modificar los datos."""
    libro = Workbook()
    hoja = libro.active
    hoja.title = 'Cuadrante' if mes else 'Resumen anual'
    hoja.append(['Técnico', 'CI', 'Fecha', 'Día', 'Tipo', 'Descripción', 'HE (h)', 'HLD (h)']) if mes else hoja.append(
        ['Técnico', 'CI', 'Mes', 'Vacaciones', 'VPA', 'HLD (días)', 'HE (días)', 'Otras ausencias'])
    meses = [mes] if mes else list(range(1, 13))
    for t in equipo:
        for m in meses:
            conteos = {'V': 0, 'VPA': 0, 'HLD': 0, 'HE': 0, 'OTRAS': 0}
            for d in range(1, calendar.monthrange(anio, m)[1] + 1):
                fecha = date(anio, m, d)
                valor = valor_registro(t, fecha)
                tipo = tipo_registro(valor)
                if tipo == 'V': conteos['V'] += 1
                elif tipo == 'VPA': conteos['VPA'] += 1
                elif tipo in ('HLD', 'HE', 'HE+HLD'):
                    if tipo in ('HLD', 'HE+HLD'): conteos['HLD'] += 1
                    if tipo in ('HE', 'HE+HLD'): conteos['HE'] += 1
                elif tipo and tipo not in ('FEST', 'SAB', 'DOM'): conteos['OTRAS'] += 1
                if mes:
                    gasto = consumo(t, fecha, valor)
                    hoja.append([t, TECNICOS[t]['ci'], fecha.isoformat(),
                                 ['L', 'M', 'X', 'J', 'V', 'S', 'D'][fecha.weekday()],
                                 tipo or '', LEYENDA.get(tipo, ('', ''))[0],
                                 gasto['HE'], gasto['HLD']])
            if not mes:
                hoja.append([t, TECNICOS[t]['ci'], MESES[m], conteos['V'], conteos['VPA'],
                             conteos['HLD'], conteos['HE'], conteos['OTRAS']])
    hoja.freeze_panes = 'C2'
    hoja.auto_filter.ref = hoja.dimensions
    for celda in hoja[1]:
        celda.font = Font(bold=True, color='FFFFFF')
        celda.fill = __import__('openpyxl').styles.PatternFill('solid', fgColor='173B57')
    for columna in hoja.columns:
        letra = columna[0].column_letter
        hoja.column_dimensions[letra].width = min(38, max(13, max(len(str(c.value or '')) for c in columna) + 2))
    salida = io.BytesIO()
    libro.save(salida)
    return salida.getvalue()


def render_vacaciones_ejercicio(tecnico, ejercicio, prefijo):
    r = resumen_vacaciones_ejercicio(tecnico, ejercicio)
    st.markdown(f'#### Vacaciones del ejercicio {ejercicio}')
    st.caption('Se distinguen días ya disfrutados, fechas futuras reservadas y días todavía sin asignar.')
    for col, (titulo, valor) in zip(st.columns(4), [
        ('Derecho anual', r['cupo']), ('Disfrutadas', r['disfrutadas']),
        ('Programadas', r['programadas']), ('Sin asignar', r['pendientes'])]):
        col.metric(titulo, f'{valor} días')
    st.info(f"De {ejercicio}: {r['en_ejercicio']} día(s) de vacaciones ordinarias marcados en {ejercicio}; "
            f"{r['traspasadas']} día(s) VPA marcados en {ejercicio + 1} con cargo a {ejercicio}.")
    if r['pendientes'] < 0:
        st.error('Hay más días asignados que el derecho anual. Revisa las marcas V y VPA.')
    filas = [{'Fecha': f.strftime('%d/%m/%Y'), 'Ejercicio de origen': ejercicio,
              'Tipo': 'Vacaciones' if f.year == ejercicio else 'VPA · año siguiente',
              'Situación': 'Disfrutadas' if f <= date.today() else 'Programadas'}
             for f in sorted(r['fechas_v'] + r['fechas_traspaso'])]
    if filas:
        st.dataframe(pd.DataFrame(filas), hide_index=True, use_container_width=True)
    else:
        st.caption('No hay vacaciones registradas con cargo a este ejercicio.')
    st.caption('Las marcas VPA de este ejercicio procedentes del año anterior no se descuentan del derecho anual actual. '
               'Este resumen refleja las marcas del cuadrante, no solicitudes todavía pendientes.')


def render_resumen_anual_cuadrante(equipo, anio):
    st.markdown('### Planificación anual')
    st.caption('Cada celda resume las marcas del mes. V: vacaciones · VPA: año anterior · '
               'HLD/HE: días con horas registradas · Otras: ausencias y permisos.')
    filas = []
    for t in equipo:
        fila = {'Técnico': t, 'CI': TECNICOS[t]['ci']}
        for mes in range(1, 13):
            cuenta = {'V': 0, 'VPA': 0, 'HLD': 0, 'HE': 0, 'Otras': 0}
            for dia in range(1, calendar.monthrange(anio, mes)[1] + 1):
                tipo = tipo_registro(valor_registro(t, date(anio, mes, dia)))
                if tipo in ('V', 'VPA'): cuenta[tipo] += 1
                elif tipo in ('HLD', 'HE', 'HE+HLD'):
                    if 'HLD' in tipo: cuenta['HLD'] += 1
                    if 'HE' in tipo: cuenta['HE'] += 1
                elif tipo and tipo not in ('FEST', 'SAB', 'DOM'): cuenta['Otras'] += 1
            fila[MESES[mes]] = ' · '.join(f'{k}:{v}' for k, v in cuenta.items() if v) or '—'
        filas.append(fila)
    st.dataframe(pd.DataFrame(filas), hide_index=True, use_container_width=True, height=min(540, 90 + 38 * len(filas)))
    st.download_button('⬇ Descargar resumen anual · Excel', exportar_cuadrante_excel(equipo, anio),
                       file_name=f'cuadrante_anual_{anio}.xlsx',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                       key=f'cuad_anual_excel_{anio}')


def render_cuadrante():
    cols = st.columns([1,1,2])
    mes = cols[0].selectbox('Mes',list(MESES),index=date.today().month-1,format_func=MESES.get)
    vista = cols[1].radio('Vista',['Equipo','Individual'],horizontal=True)
    seleccion = cols[2].selectbox('Técnico', ['Todos']+visibles if vista=='Equipo' else visibles)
    equipo = visibles if seleccion=='Todos' else [seleccion]

    # v16.14.1 · Acción principal de Coordinación siempre visible y persistente.
    # El toggle conserva su estado durante los reruns de Streamlit, por lo que
    # cambiar técnico, fechas o tipo de novedad no vuelve a ocultar el formulario.
    if EDITOR:
        st.markdown('''<div class="ops-card" style="border-left:5px solid #ff4b55;margin:8px 0 12px;">
          <div class="title" style="color:#b4232d;">GESTIÓN DEL CUADRANTE</div>
          <div style="font-size:16px;font-weight:800;color:#173542;">＋ Registrar novedad</div>
          <div class="note">Vacaciones, VPA, HLD, HE, formación, bajas y permisos. El formulario permanecerá abierto mientras trabajas con él.</div>
        </div>''', unsafe_allow_html=True)
        @st.dialog('Registrar ausencia o permiso', width='large')
        def _v175_ausencia_modal():
            st.caption('Coordinación · Registro de novedades en el cuadrante')
            registrar_ausencia()
        if st.button('＋ Registrar novedad', type='primary', key='v175_registrar_novedad'):
            _v175_ausencia_modal()

    st.markdown('### Cuadrante mensual')
    st.caption(f'{MESES[mes]} {dd_anio} · {len(equipo)} técnico(s) · Vista de planificación')
    contenido = cuadrante_html(equipo,mes,dd_anio)
    st.markdown(contenido,unsafe_allow_html=True)
    st.download_button('⬇ Descargar cuadrante mensual · Excel',
                       exportar_cuadrante_excel(equipo, dd_anio, mes),
                       file_name=f'cuadrante_{dd_anio}_{mes:02d}.xlsx',
                       mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                       key=f'cuad_mes_excel_{dd_anio}_{mes}')
    with st.expander('📅 Vista anual y exportación Excel', expanded=False):
        render_resumen_anual_cuadrante(equipo, dd_anio)
    with st.expander('Leyenda de estados'):
        st.markdown(''.join(f'<span class="tag" style="background:{color}">{escape(k)} · {escape(desc)}</span>' for k,(desc,color) in LEYENDA.items()),unsafe_allow_html=True)
    export_simple = ('<!doctype html><html lang="es"><head><meta charset="utf-8">'
                     '<meta name="viewport" content="width=device-width,initial-scale=1">'
                     '<title>Cuadrante CI</title><style>body{font-family:Arial;padding:20px}'
                     'table{border-collapse:collapse}td,th{padding:8px;border:1px solid #ccc}'
                     '.grid-wrap{overflow-x:auto}.subtle{font-size:11px}</style></head><body>'
                     f'<h1>{MESES[mes]} {dd_anio}</h1>'+contenido+'</body></html>')
    descarga_simple, descarga_completa = st.columns(2)
    with descarga_simple:
        st.download_button('Descargar cuadrante filtrado · HTML',export_simple,
                           file_name=f'cuadrante_{dd_anio}_{mes}.html',mime='text/html',
                           key='descarga_cuadrante_simple')
        st.caption('Solo el cuadrante, según el mes, centro y técnico seleccionados.')
    with descarga_completa:
        export = informe_mensual_html(equipo,mes,dd_anio)
        st.download_button('Descargar informe mensual ampliado · HTML',export,
                           file_name=f'informe_ci_{dd_anio}_{mes:02d}.html',mime='text/html',
                           key='descarga_informe_ampliado')
        st.caption('Cuadrante, cobertura, PRL, ausencias, saldos y festivos. Respeta los mismos filtros.')
    if not EDITOR:
        st.caption('Modo consulta: no puedes modificar registros.')

def render_tecnicos():
    opciones_tecnicos=list(visibles)
    propio=tecnico_sesion() if ES_TECNICO else ''
    indice_prop=opciones_tecnicos.index(propio) if propio in opciones_tecnicos else 0
    if ES_TECNICO:
        st.caption('Consulta tu ficha o la información operativa de tus compañeros del CI.')
    t = st.selectbox('Buscar técnico',opciones_tecnicos,index=indice_prop)
    perfil = PERFILES_TECNICOS.get(t, {})
    centro_t = TECNICOS[t]['ci']
    matricula = perfil.get('matricula','')
    veh = VEHICULOS.get(matricula,{}) if matricula else {}
    estado,f,d = estado_prl(t)
    badge_class = 'ok' if estado == 'Vigente' else ('danger' if estado == 'Caducado' else 'warn')
    st.markdown(f'''<div class="tech-hero"><div class="name">{escape(t)}</div><div class="meta">CI {escape(centro_t)} &nbsp;·&nbsp; Ficha operativa del técnico</div></div>''',unsafe_allow_html=True)
    usados,pendientes = saldos(t,dd_anio)
    for col,k in zip(st.columns(4),['V','VPA','HLD','HE']):
        unidad = 'días' if k in ('V','VPA') else 'h'
        col.metric(f'{k} disponibles',f'{pendientes[k]:g} {unidad}')
        col.caption(f'Consumidos: {usados[k]:g} {unidad}')
        if k == 'V':
            reservados = vacaciones_anio_asignadas_al_siguiente(t, dd_anio)
            if reservados:
                col.caption(f'Incluye {reservados} día(s) ya asignado(s) como VPA en {dd_anio + 1}.')
    with st.expander('🏖️ Control de vacaciones por ejercicio · disfrutadas y programadas', expanded=True):
        render_vacaciones_ejercicio(t, dd_anio, f'ficha_{t}')
        if dd_anio > min(ANOS_DISPONIBLES):
            with st.expander(f'Consultar origen de VPA {dd_anio} ({dd_anio - 1})'):
                render_vacaciones_ejercicio(t, dd_anio - 1, f'ficha_prev_{t}')
    st.markdown('<div class="ci-section-label">Información operativa</div>',unsafe_allow_html=True)
    c1,c2,c3=st.columns(3)
    cards=[('Contacto',[('Correo Minsait',perfil.get('correo','')),('Teléfono',perfil.get('telefono','')),('Telf. fijo',perfil.get('telf_fijo',''))]),('Acceso REPSOL',[('Código empleado Indra',perfil.get('codigo_indra') or CODIGOS_INDRA_DEFAULT.get(t,'')),('Usuario',perfil.get('usuario_repsol','')),('Mail',perfil.get('mail_repsol','')),('CI',centro_t)]),('Comunicaciones ATEX',[('ATEX',perfil.get('atex','')),('PLK SIM ATEX',perfil.get('plk_sim_atex','')),('Vehículo',matricula or 'Sin asignar')])]
    for col,(titulo,filas) in zip((c1,c2,c3),cards):
        html='<div class="info-card"><div class="title">'+escape(titulo)+'</div>'+''.join('<div class="info-row"><span>'+escape(a)+'</span><b>'+escape(str(b or '—'))+'</b></div>' for a,b in filas)+'</div>'
        col.markdown(html,unsafe_allow_html=True)

    # v16.9 · Horario informativo del CI en la ficha del técnico.
    # Es una vista de solo lectura de Configuración → Horarios CI y NO modifica
    # ninguna regla de cálculo de jornada, vacaciones, HLD o HE.
    horario_ci = HORARIOS_CI_ANUAL.get(dd_anio, HORARIOS_CI_DEFAULT.get(dd_anio, {})).get(centro_t, {})
    horario_txt = str(horario_ci.get('horario', '') or 'Sin horario informado').replace('<br>', ' · ').replace('<br/>', ' · ').replace('<br />', ' · ')
    semanal_txt = str(horario_ci.get('h_sem', '') or '—')
    obs_horario = str(horario_ci.get('obs', '') or '—')
    bolsa_ini = horario_ci.get('bolsa_ini')
    bolsa_fin = horario_ci.get('bolsa_fin')
    bolsa_txt = 'No activa'
    if bolsa_ini and bolsa_fin:
        try:
            bolsa_txt = f"Activa · {bolsa_ini:%d/%m/%Y} → {bolsa_fin:%d/%m/%Y}"
        except (TypeError, ValueError):
            bolsa_txt = f"Activa · {bolsa_ini} → {bolsa_fin}"
    # v16.12.1 · Tarjeta corporativa de horario, aislada en una única llamada HTML.
    # Solo lectura: hereda Configuración → Horarios CI y no participa en cálculos.
    bolsa_activa = bool(bolsa_ini and bolsa_fin)
    bolsa_badge = 'ACTIVA' if bolsa_activa else 'NO ACTIVA'
    bolsa_class = 'warn' if bolsa_activa else 'ok'
    bolsa_detalle = (' &nbsp; ' + escape(bolsa_txt.replace('Activa · ',''))) if bolsa_activa else ''
    horario_html = f"""<div class="info-card" style="margin-top:10px;margin-bottom:12px;">
      <div class="title">🕐 HORARIO DEL CI · {escape(centro_t)}</div>
      <div class="info-row"><span>Horario</span><b>{escape(horario_txt)}</b></div>
      <div class="info-row"><span>Horas semanales</span><b>{escape(semanal_txt)}</b></div>
      <div class="info-row"><span>Observaciones</span><b>{escape(obs_horario)}</b></div>
      <div class="info-row"><span>Bolsa de parada</span><b><span class="status-badge {bolsa_class}">{bolsa_badge}</span>{bolsa_detalle}</b></div>
      <div style="padding-top:10px;color:#8b9aaa;font-size:.78rem;">Información organizativa del CI para {dd_anio} · Solo lectura · Se edita desde Configuración → Horarios CI · No altera las reglas de cálculo.</div>
    </div>"""
    # v16.14.4 · Un único componente visual de Horario del CI para todos los roles.
    # Técnico y Editor ven exactamente la misma tarjeta corporativa; únicamente
    # el Editor dispone del formulario de edición que aparece a continuación.
    st.markdown(horario_html, unsafe_allow_html=True)
    if EDITOR:
        with st.expander('✏️ Editar datos corporativos y asignación'):
            with st.form(f'perfil_{t}'):
                a,b=st.columns(2)
                correo=a.text_input('Correo Minsait',value=perfil.get('correo','')); telefono=b.text_input('Teléfono',value=perfil.get('telefono',''))
                codigo_indra=a.text_input('Código empleado Indra',value=perfil.get('codigo_indra') or CODIGOS_INDRA_DEFAULT.get(t,'')); b.caption('Código corporativo de empleado Indra')
                usuario=a.text_input('Usuario REPSOL',value=perfil.get('usuario_repsol','')); mail=b.text_input('Mail REPSOL',value=perfil.get('mail_repsol',''))
                fijo=a.text_input('Telf. fijo',value=perfil.get('telf_fijo','')); atex=b.text_input('ATEX',value=perfil.get('atex',''))
                plk=a.text_input('PLK SIM ATEX',value=perfil.get('plk_sim_atex',''))
                opciones=['']+sorted(VEHICULOS); matricula_edit=b.selectbox('Vehículo asignado',opciones,index=opciones.index(matricula) if matricula in opciones else 0,format_func=lambda x:'Sin vehículo' if not x else f"{x} · {VEHICULOS.get(x,{}).get('modelo','')}")
                guardar_perfil=st.form_submit_button('Guardar cambios',type='primary')
            if guardar_perfil:
                nuevo=copy.deepcopy(PERFILES_TECNICOS); perfil_nuevo=copy.deepcopy(nuevo.get(t,{})); perfil_nuevo.update({'correo':correo.strip(),'telefono':telefono.strip(),'codigo_indra':codigo_indra.strip(),'usuario_repsol':usuario.strip(),'mail_repsol':mail.strip(),'telf_fijo':fijo.strip(),'atex':atex.strip(),'plk_sim_atex':plk.strip(),'matricula':matricula_edit}); nuevo[t]=perfil_nuevo
                if guardar_cambios({RUTA_PERFILES:nuevo},f'Perfil corporativo: {t}'): st.rerun()
    st.markdown('<div class="ci-section-label">Recursos y habilitaciones</div>',unsafe_allow_html=True)
    vcol,pcol=st.columns(2)
    with vcol:
        tarjeta=str(veh.get('tarjeta','')) if veh else ''; masked=('•••• '+tarjeta[-4:]) if tarjeta else 'Sin tarjeta registrada'
        if matricula: st.markdown(f'''<div class="resource-card"><div class="title">🚐 Vehículo asignado</div><div class="resource-name">{escape(veh.get('modelo','Vehículo'))}</div><div class="resource-meta">Matrícula <b>{escape(matricula)}</b> &nbsp;·&nbsp; Tarjeta {escape(masked) if EDITOR else 'restringida'}</div></div>''',unsafe_allow_html=True)
        else: st.markdown('<div class="resource-card"><div class="title">🚐 Vehículo asignado</div><div class="resource-name">Sin vehículo</div><div class="resource-meta">No existe una matrícula asociada.</div></div>',unsafe_allow_html=True)
        if EDITOR and matricula:
            with st.expander('🔐 Credenciales del vehículo'):
                st.warning('Información restringida. No compartas estos datos fuera de los canales autorizados.'); st.code(f"Tarjeta: {tarjeta or 'Sin datos'}\nPIN: {veh.get('pin','') or 'Sin datos'}",language=None)
    with pcol:
        cad_txt=f.strftime('%d/%m/%Y') if f else 'Sin información'
        st.markdown(f'''<div class="resource-card"><div class="title">🩺 Reconocimiento / PRL</div><div style="margin:7px 0"><span class="ci-badge {badge_class}">{escape(estado.upper())}</span></div><div class="resource-meta">Caducidad <b>{escape(cad_txt)}</b></div></div>''',unsafe_allow_html=True)
        datos=REGISTROS_PRL.get(t,{})
        gestion=str(datos.get('estado_gestion','pendiente') or 'pendiente').lower()
        etiquetas_gestion={'pendiente':'🔴 Pendiente','cita_solicitada':'🟠 Cita solicitada','cita_programada':'🔵 Cita programada'}
        if gestion in ('cita_solicitada','cita_programada'):
            cita_txt=''
            if datos.get('fecha_cita'):
                try: cita_txt=f" · Cita {date.fromisoformat(datos['fecha_cita']):%d/%m/%Y}"
                except (ValueError,TypeError): pass
            st.info(f"{etiquetas_gestion.get(gestion,gestion)}{cita_txt} · Avisos repetitivos pausados. La caducidad PRL sigue siendo la indicada arriba.")
        if EDITOR:
            @st.dialog('Reconocimiento y gestión PRL', width='large')
            def _dialogo_prl_tecnico():
                nip=st.text_input('NIP',value=datos.get('nip',''),key=f'nip_prl_{t}')
                dni=st.text_input('DNI',value=datos.get('dni',''),key=f'dni_prl_{t}')
                cad=st.date_input('Caducidad',value=f or date.today(),key=f'cad_prl_{t}')

                st.markdown('**Estado de gestión PRL**')
                cita_txt=''
                if datos.get('fecha_cita'):
                    try: cita_txt=f" · Cita {date.fromisoformat(datos['fecha_cita']):%d/%m/%Y}"
                    except (ValueError,TypeError): pass
                if gestion == 'pendiente':
                    st.info('🔴 Pendiente · Los avisos automáticos de caducidad están activos.')
                    if st.button('📅 Marcar cita solicitada',key=f'prl_cita_solicitada_{t}',use_container_width=True):
                        nuevo=copy.deepcopy(REGISTROS_PRL); d=copy.deepcopy(nuevo.get(t,{}) or {}); d.update({'estado_gestion':'cita_solicitada','gestion_desde':datetime.now().isoformat(timespec='seconds'),'gestion_por':st.session_state.get('usuario_actual','')}); nuevo[t]=d
                        if guardar_cambios({RUTA_PRL:nuevo},f'PRL · {t} · Cita solicitada · avisos pausados'): st.rerun()
                else:
                    st.info(f"{etiquetas_gestion.get(gestion,gestion)}{cita_txt} · Avisos repetitivos pausados. La caducidad sigue siendo válida hasta que se registre una nueva.")
                    c1,c2=st.columns([2,1])
                    cita_actual=None
                    try: cita_actual=date.fromisoformat(datos.get('fecha_cita')) if datos.get('fecha_cita') else None
                    except (ValueError,TypeError): cita_actual=None
                    fecha_cita=c1.date_input('Fecha de la cita',value=cita_actual,key=f'fecha_cita_prl_{t}')
                    if c2.button('💾 Guardar cita',key=f'guardar_cita_prl_{t}',use_container_width=True):
                        nuevo=copy.deepcopy(REGISTROS_PRL); d=copy.deepcopy(nuevo.get(t,{}) or {}); d.update({'estado_gestion':'cita_programada' if fecha_cita else 'cita_solicitada','fecha_cita':fecha_cita.isoformat() if fecha_cita else None,'gestion_desde':d.get('gestion_desde') or datetime.now().isoformat(timespec='seconds'),'gestion_por':st.session_state.get('usuario_actual','')}); nuevo[t]=d
                        if guardar_cambios({RUTA_PRL:nuevo},f'PRL · {t} · Cita programada {fecha_cita:%d/%m/%Y}' if fecha_cita else f'PRL · {t} · Cita solicitada'): st.rerun()
                    if st.button('↩️ Reactivar avisos',key=f'reactivar_prl_{t}',use_container_width=True):
                        nuevo=copy.deepcopy(REGISTROS_PRL); d=copy.deepcopy(nuevo.get(t,{}) or {}); d.update({'estado_gestion':'pendiente','fecha_cita':None,'gestion_desde':None,'gestion_por':None}); nuevo[t]=d
                        if guardar_cambios({RUTA_PRL:nuevo},f'PRL · {t} · Avisos reactivados'): st.rerun()

                obs=st.text_input('Observaciones',value=datos.get('obs',''),key=f'obs_prl_{t}')
                sin_fecha=st.checkbox('Fecha desconocida',value=f is None,key=f'sin_fecha_prl_{t}')
                guardar=st.button('Guardar reconocimiento',type='primary',key=f'guardar_prl_{t}')
                if guardar:
                    fecha_nueva=None if sin_fecha else cad.isoformat(); fecha_anterior=datos.get('fecha')
                    nuevo=copy.deepcopy(REGISTROS_PRL); d=copy.deepcopy(datos)
                    d.update({'nip':nip,'dni':dni,'fecha':fecha_nueva,'obs':obs})
                    if fecha_nueva != fecha_anterior:
                        d.update({'estado_gestion':'pendiente','fecha_cita':None,'gestion_desde':None,'gestion_por':None})
                    nuevo[t]=d
                    accion=f'Actualización PRL: {t}' + (' · nueva caducidad, avisos reactivados' if fecha_nueva != fecha_anterior else '')
                    if guardar_cambios({RUTA_PRL:nuevo},accion): st.rerun()
            if st.button('✏️ Editar reconocimiento y acceso',key=f'abrir_prl_{t}',use_container_width=True):
                _dialogo_prl_tecnico()
    eventos=[]
    for (a,n,m,dia),val in REGISTROS.items():
        if n==t and a==dd_anio:
            fecha=date(a,int(m),int(dia)); eventos.append({'Fecha':fecha,'Tipo':LEYENDA.get(tipo_registro(val),(tipo_registro(val),''))[0]})
    st.markdown('<div class="ci-section-label">Planificación</div>',unsafe_allow_html=True); st.subheader('Próximas ausencias / permisos'); tabla(sorted([x for x in eventos if x['Fecha']>=date.today()],key=lambda x:x['Fecha']))
    with st.expander(f'📚 Histórico detallado · {dd_anio}', expanded=False):
        st.caption('Consulta por categoría los registros del cuadrante. Incluye días futuros ya asignados en el año seleccionado; no implica que se hayan disfrutado.')
        categorias_hist = {
            '🏖️ Vacaciones': ('V', 'VPA'),
            '🕒 Libre disposición (HLD)': ('HLD', 'HE+HLD'),
            '⏱️ Horas extra (HE)': ('HE', 'HE+HLD'),
            '🏥 Ausencias y permisos': ('BL', 'FF1', 'FF2', 'EF', 'EBM', 'ESM'),
            '📚 Formación y otros': ('CF',),
        }
        filas_hist = []
        for clave_hist, valor_hist in REGISTROS.items():
            if isinstance(clave_hist, str):
                partes_hist = clave_hist.split('|')
                if len(partes_hist) != 4: continue
                try: an_hist, tec_hist, mes_hist, dia_hist = int(partes_hist[0]), partes_hist[1], int(partes_hist[2]), int(partes_hist[3])
                except (ValueError, TypeError): continue
            elif isinstance(clave_hist, tuple) and len(clave_hist) == 4:
                an_hist, tec_hist, mes_hist, dia_hist = clave_hist
            else: continue
            if tec_hist != t or int(an_hist) != dd_anio: continue
            try: fecha_hist = date(int(an_hist), int(mes_hist), int(dia_hist))
            except (ValueError, TypeError): continue
            codigo_hist = tipo_registro(valor_hist)
            if not codigo_hist or codigo_hist in ('FEST', 'SAB', 'DOM'): continue
            datos_hist = valor_hist if isinstance(valor_hist, dict) else {}
            detalle_hist = []
            if codigo_hist == 'HE+HLD':
                detalle_hist.append(f"HE: {float(datos_hist.get('he_horas', 0) or 0):g} h")
                detalle_hist.append(f"HLD: {float(datos_hist.get('hld_horas', 0) or 0):g} h")
            elif codigo_hist in ('HE', 'HLD') and datos_hist.get('horas_gastadas') is not None:
                detalle_hist.append(f"{float(datos_hist.get('horas_gastadas') or 0):g} h")
            filas_hist.append({'Fecha': fecha_hist, 'Código': codigo_hist,
                               'Tipo': LEYENDA.get(codigo_hist, (codigo_hist, ''))[0],
                               'Detalle': ' · '.join(detalle_hist) or '—',
                               'Situación': 'Programado' if fecha_hist > date.today() else 'Fecha transcurrida'})
        filas_hist.sort(key=lambda x: x['Fecha'], reverse=True)
        cols_hist = st.columns(4)
        cols_hist[0].metric('Registros', len(filas_hist))
        cols_hist[1].metric('Vacaciones / VPA', sum(f['Código'] in ('V','VPA') for f in filas_hist))
        cols_hist[2].metric('Días con HLD', sum(f['Código'] in ('HLD','HE+HLD') for f in filas_hist))
        cols_hist[3].metric('Días con HE', sum(f['Código'] in ('HE','HE+HLD') for f in filas_hist))
        pestañas_hist = st.tabs(['📋 Todos'] + list(categorias_hist))
        for indice_hist, pestaña_hist in enumerate(pestañas_hist):
            with pestaña_hist:
                if indice_hist == 0:
                    seleccion_hist = filas_hist
                else:
                    codigos_hist = categorias_hist[list(categorias_hist)[indice_hist - 1]]
                    seleccion_hist = [f for f in filas_hist if f['Código'] in codigos_hist]
                st.caption(f'{len(seleccion_hist)} registro(s) · {dd_anio}')
                if seleccion_hist:
                    st.dataframe(pd.DataFrame(seleccion_hist)[['Fecha','Tipo','Detalle','Situación']],
                                 hide_index=True, use_container_width=True,
                                 column_config={'Fecha': st.column_config.DateColumn('Fecha', format='DD/MM/YYYY')})
                    csv_hist = pd.DataFrame(seleccion_hist)[['Fecha','Código','Tipo','Detalle','Situación']].to_csv(index=False).encode('utf-8-sig')
                    st.download_button('⬇️ Exportar CSV', csv_hist,
                                       file_name=f'historico_{dd_anio}_{indice_hist}.csv', mime='text/csv',
                                       key=f'export_hist_{t}_{dd_anio}_{indice_hist}')
                else:
                    st.info('No hay registros de esta categoría para el año seleccionado.')
        st.caption('HE+HLD aparece en las dos categorías correspondientes, pero solo una vez en «Todos». Las fechas transcurridas no acreditan por sí solas su disfrute efectivo.')


def _parse_fecha_iso(valor):
    try:
        return date.fromisoformat(str(valor))
    except (ValueError, TypeError):
        return None

def calcular_activacion_guardia(fecha, hora_inicio, hora_fin, centro_ci):
    """Condiciones 12x7: franja 08:00-20:00, HE x2 y abono tras superar 4 h."""
    ini = datetime.combine(fecha, hora_inicio)
    fin = datetime.combine(fecha, hora_fin)
    if fin <= ini:
        fin += timedelta(days=1)
    total = (fin-ini).total_seconds()/3600
    if total > 24:
        raise ValueError('La activación no puede superar 24 horas.')
    fuera = 0.0
    cursor = ini
    while cursor < fin:
        d = cursor.date()
        tramo_ini = max(ini, datetime.combine(d, datetime.min.time()))
        tramo_fin = min(fin, datetime.combine(d+timedelta(days=1), datetime.min.time()))
        g_ini = datetime.combine(d, datetime.strptime('08:00','%H:%M').time())
        g_fin = datetime.combine(d, datetime.strptime('20:00','%H:%M').time())
        dentro_ini, dentro_fin = max(tramo_ini,g_ini), min(tramo_fin,g_fin)
        dentro_dia = max(0.0,(dentro_fin-dentro_ini).total_seconds()/3600)
        fuera += max(0.0,(tramo_fin-tramo_ini).total_seconds()/3600-dentro_dia)
        cursor = tramo_fin
    dentro = max(0.0,total-fuera)
    exceso_dentro = max(0.0,dentro-4.0)
    he_generadas = 2.0*(fuera+exceso_dentro)
    horas_abono = max(0.0,total-4.0)
    es_festivo = (fecha.month,fecha.day) in FESTIVOS_POR_ANIO.get(fecha.year,{}).get(centro_ci,[])
    laborable = fecha.weekday() < 5 and not es_festivo
    tarifa = 20.0 if laborable else 25.0
    importe = horas_abono*tarifa
    return {'horas_totales':round(total,2),'horas_dentro':round(dentro,2),'horas_fuera':round(fuera,2),
            'horas_exceso_4':round(exceso_dentro,2),'he_generadas':round(he_generadas,2),
            'horas_abono':round(horas_abono,2),'tarifa':tarifa,'importe':round(importe,2),
            'tipo_dia':'Laborable' if laborable else 'Sábado/domingo/festivo'}


def periodos_guardia_reales(registros, tecnico=None, anio=None, mes=None):
    """Fusiona registros solapados o contiguos en periodos reales de guardia.
    Opcionalmente recorta el cálculo al año/mes solicitado.
    """
    if anio is not None:
        limite_ini = date(anio, mes or 1, 1)
        limite_fin = date(anio, mes, calendar.monthrange(anio, mes)[1]) if mes else date(anio, 12, 31)
    else:
        limite_ini = limite_fin = None

    intervalos = []
    for g in registros:
        if tecnico is not None and g.get('tecnico') != tecnico:
            continue
        ini = _parse_fecha_iso(g.get('inicio'))
        fin = _parse_fecha_iso(g.get('fin'))
        if not ini or not fin:
            continue
        if fin < ini:
            ini, fin = fin, ini
        if limite_ini is not None:
            ini = max(ini, limite_ini)
            fin = min(fin, limite_fin)
            if ini > fin:
                continue
        intervalos.append((ini, fin))

    intervalos.sort()
    fusionados = []
    for ini, fin in intervalos:
        if not fusionados or ini > fusionados[-1][1] + timedelta(days=1):
            fusionados.append([ini, fin])
        else:
            fusionados[-1][1] = max(fusionados[-1][1], fin)
    return [(ini, fin) for ini, fin in fusionados]

def resumen_guardias_tecnico(registros, tecnico, anio, mes=None):
    periodos = periodos_guardia_reales(registros, tecnico=tecnico, anio=anio, mes=mes)
    dias = sum((fin - ini).days + 1 for ini, fin in periodos)
    return len(periodos), dias

def periodo_liquidacion_guardias(anio, mes):
    primero = date(anio, mes, 1)
    inicio = primero - timedelta(days=primero.weekday())
    ultimo = date(anio, mes, calendar.monthrange(anio, mes)[1])
    fin = ultimo - timedelta(days=(ultimo.weekday() - 6) % 7)
    return inicio, fin


def semanas_completas_guardia(tecnico, anio, mes):
    inicio, fin = periodo_liquidacion_guardias(anio, mes)
    periodos = periodos_guardia_reales(REGISTROS_GUARDIAS, tecnico=tecnico)
    semanas = []
    lunes = inicio
    while lunes + timedelta(days=6) <= fin:
        domingo = lunes + timedelta(days=6)
        if any(gi <= lunes and gf >= domingo for gi, gf in periodos):
            semanas.append((lunes, domingo))
        lunes += timedelta(days=7)
    return semanas


def resumen_liquidacion_guardias(anio, mes, equipo):
    inicio, fin = periodo_liquidacion_guardias(anio, mes)
    filas = []
    for tecnico in equipo:
        semanas = semanas_completas_guardia(tecnico, anio, mes)
        if semanas:
            filas.append({'Técnico':tecnico,'CI':TECNICOS.get(tecnico,{}).get('ci',''),'Semanas':len(semanas),'Periodo devengo':f'{inicio:%d/%m/%Y} → {fin:%d/%m/%Y}','Importe (€)':len(semanas)*140.0,'_semanas':semanas})
    return inicio, fin, filas


def excel_liquidacion_guardias(anio, mes, equipo):
    inicio, fin, filas = resumen_liquidacion_guardias(anio, mes, equipo)
    wb = Workbook()
    ws = wb.active
    ws.title = f"Guardias {MESES[mes]} {anio}"[:31]

    # Cabecera agrupada equivalente a la plantilla original.
    ws.merge_cells('A1:B1'); ws['A1'] = 'Empleado'
    ws.merge_cells('C1:E1'); ws['C1'] = 'Concepto'
    ws.merge_cells('F1:G1'); ws['F1'] = 'Proyecto/Elemento'
    ws.merge_cells('H1:I1'); ws['H1'] = 'Fechas de devengo'
    ws['J1'] = 'COMENTARIO'
    headers = ['Código','Nombre','Concepto','Unidad','Importe','Proy.','Elem.','Fec.Ini.','Fec.Fin','']
    for c, value in enumerate(headers, 1):
        ws.cell(2, c, value)

    thin = Side(style='thin')
    borde = Border(left=thin, right=thin, top=thin, bottom=thin)
    for row in ws.iter_rows(min_row=1, max_row=2, min_col=1, max_col=10):
        for cell in row:
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = borde

    fila = 3
    for x in filas:
        tecnico = x['Técnico']
        perfil = PERFILES_TECNICOS.get(tecnico, {})
        codigo = str(perfil.get('codigo_indra') or CODIGOS_INDRA_DEFAULT.get(tecnico, '')).strip()
        valores = [codigo, tecnico, 'PLUS MENSAFONO', x['Semanas'], x['Semanas'] * 140, 'REPCII', 1, inicio, fin, f'GUARDIAS REPSOL {MESES[mes].upper()}']
        for c, value in enumerate(valores, 1):
            cell = ws.cell(fila, c, value)
            cell.border = borde
            cell.alignment = Alignment(horizontal='center' if c not in (2,3,10) else 'left', vertical='center')
        ws.cell(fila, 8).number_format = 'dd/mm/yyyy'
        ws.cell(fila, 9).number_format = 'dd/mm/yyyy'
        ws.cell(fila, 5).number_format = '0'
        fila += 1

    widths = {1:12,2:30,3:22,4:10,5:12,6:12,7:9,8:14,9:14,10:34}
    for c,w in widths.items(): ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = 'A3'
    bio = io.BytesIO(); wb.save(bio); bio.seek(0)
    return bio.getvalue()


def html_liquidacion_guardias(anio, mes, equipo):
    inicio, fin, filas = resumen_liquidacion_guardias(anio, mes, equipo)
    total_sem = sum(x['Semanas'] for x in filas)
    total_imp = sum(x['Importe (€)'] for x in filas)
    rows = ''.join('<tr><td>'+escape(x['Técnico'])+'</td><td>'+escape(x['CI'])+'</td><td>'+str(x['Semanas'])+'</td><td>'+escape(x['Periodo devengo'])+'</td><td>'+f"{x['Importe (€)']:,.2f} €"+'</td></tr>' for x in filas)
    if not rows: rows='<tr><td colspan="5">Sin semanas completas de guardia registradas.</td></tr>'
    detalles=''.join('<p><b>'+escape(x['Técnico'])+'</b> · '+escape(x['CI'])+' · '+' · '.join(f'{a:%d/%m/%Y}–{b:%d/%m/%Y}' for a,b in x['_semanas'])+'</p>' for x in filas)
    return ('<!doctype html><html lang="es"><head><meta charset="utf-8"><style>'
            'body{font-family:Arial,sans-serif;color:#173542}table{width:100%;border-collapse:collapse}th{background:#123f4d;color:white;text-align:left;padding:8px}td{padding:8px;border-bottom:1px solid #dde5ea}.k{color:#6d8190;font-size:13px}'
            '</style></head><body><h2>Resumen mensual de guardias · '+escape(MESES[mes])+' '+str(anio)+'</h2>'
            '<p class="k">Periodo de devengo: '+inicio.strftime('%d/%m/%Y')+' → '+fin.strftime('%d/%m/%Y')+' · 140,00 € brutos por semana completa (lunes–domingo)</p>'
            '<p><b>'+str(total_sem)+'</b> semanas completas · <b>'+f'{total_imp:,.2f} €'+'</b> importe total</p>'
            '<table><thead><tr><th>Técnico</th><th>CI</th><th>Semanas</th><th>Periodo devengo</th><th>Importe</th></tr></thead><tbody>'+rows+'</tbody></table>'
            '<h3>Detalle de semanas realizadas</h3>'+(detalles or '<p>Sin semanas completas registradas.</p>')+
            '<p class="k">Uso interno · Gestión Técnicos CI · REPSOL · Generado '+datetime.now().strftime('%d/%m/%Y %H:%M')+'</p></body></html>')

def guardias_calendario_html(equipo, mes, anio):
    ndias=calendar.monthrange(anio,mes)[1]; dias_sem=['L','M','X','J','V','S','D']; hoy=date.today()
    css="""<style>.gcal-wrap{overflow-x:auto;border:1px solid #dce5eb;border-radius:12px;background:white;margin:10px 0 18px}table.gcal{border-collapse:collapse;width:100%;min-width:1050px;font-size:11px}.gcal th{background:#123f4d;color:#fff;padding:8px 5px;border-right:1px solid #d7e0e5;text-align:center}.gcal th.name{min-width:190px;text-align:left;padding-left:12px}.gcal td{height:42px;text-align:center;border-right:1px solid #e3e9ed;border-bottom:1px solid #e3e9ed;padding:3px}.gcal td.name{text-align:left;padding:7px 10px;white-space:nowrap}.gcal .ci{display:block;color:#607584;font-size:10px;margin-top:2px}.gcal .weekend{background:#f1f3f5}.gcal .guard{background:#c9e7f0;color:#0b5267;font-weight:800}.gcal .today{box-shadow:inset 0 0 0 2px #008bb0}.gcal .dow{display:block;font-size:9px;margin-top:2px;opacity:.9}</style>"""
    head='<th class="name">Técnico / centro</th>'+''.join(f'<th>{d}<span class="dow">{dias_sem[date(anio,mes,d).weekday()]}</span></th>' for d in range(1,ndias+1))
    rows=[]
    for t in equipo:
        cells=[]
        for d in range(1,ndias+1):
            f=date(anio,mes,d); clases=[]
            if f.weekday()>=5: clases.append('weekend')
            if f==hoy: clases.append('today')
            en_guardia=any(g.get('tecnico')==t and (_parse_fecha_iso(g.get('inicio')) or date.max)<=f<=(_parse_fecha_iso(g.get('fin')) or date.min) for g in REGISTROS_GUARDIAS)
            if en_guardia: clases.append('guard')
            cells.append(f'<td class="{" ".join(clases)}">{"G" if en_guardia else "·"}</td>')
        rows.append(f'<tr><td class="name"><strong>{escape(t)}</strong><span class="ci">{escape(TECNICOS[t]["ci"])}</span></td>'+''.join(cells)+'</tr>')
    return css+'<div class="gcal-wrap"><table class="gcal"><thead><tr>'+head+'</tr></thead><tbody>'+''.join(rows)+'</tbody></table></div>'

def informe_guardias_html(equipo, anio, mes=None):
    gs=[g for g in REGISTROS_GUARDIAS if int(g.get('anio',0))==anio and g.get('tecnico') in equipo]
    acts=[a for a in ACTIVACIONES_GUARDIA if int(a.get('anio',0))==anio and a.get('tecnico') in equipo]
    if mes:
        gs=[g for g in gs if any((_parse_fecha_iso(g.get('inicio')) or date.max)<=date(anio,mes,d)<=(_parse_fecha_iso(g.get('fin')) or date.min) for d in range(1,calendar.monthrange(anio,mes)[1]+1))]
        acts=[a for a in acts if _parse_fecha_iso(a.get('fecha')) and _parse_fecha_iso(a.get('fecha')).month==mes]
    total_he=sum(float(a.get('he_generadas',0) or 0) for a in acts); total_imp=sum(float(a.get('importe',0) or 0) for a in acts)
    def th(rows): return '<p class="empty">Sin registros.</p>' if not rows else '<div class="scroll">'+pd.DataFrame(rows).to_html(index=False,escape=True,border=0)+'</div>'
    resumen=[]
    for t in equipo:
        gt=[g for g in gs if g.get('tecnico')==t]; at=[a for a in acts if a.get('tecnico')==t]
        n_periodos, dias_guardia = resumen_guardias_tecnico(gs, t, anio, mes)
        resumen.append({'Técnico':t,'CI':TECNICOS[t]['ci'],'Periodos':n_periodos,'Días de guardia':dias_guardia,'Activaciones':len(at),'HE generadas':round(sum(float(a.get('he_generadas',0) or 0) for a in at),2),'Importe bruto (€)':round(sum(float(a.get('importe',0) or 0) for a in at),2)})
    detalle_g=[{'Periodo':f"{date.fromisoformat(g['inicio']):%d/%m/%Y} – {date.fromisoformat(g['fin']):%d/%m/%Y}",'Técnico':g.get('tecnico'),'CI':g.get('centro'),'Observaciones':g.get('nota','')} for g in sorted(gs,key=lambda x:x.get('inicio',''))]
    detalle_a=[{'Fecha':date.fromisoformat(a['fecha']).strftime('%d/%m/%Y'),'Técnico':a.get('tecnico'),'CI':a.get('centro'),'Inicio':a.get('inicio'),'Fin':a.get('fin'),'Intervención (h)':a.get('horas_totales',0),'Fuera 08–20 (h)':a.get('horas_fuera',0),'HE generadas':a.get('he_generadas',0),'Importe (€)':a.get('importe',0),'Motivo':a.get('motivo','')} for a in sorted(acts,key=lambda x:(x.get('fecha',''),x.get('inicio','')))]
    css="""body{font-family:Segoe UI,Arial,sans-serif;background:#f4f6f9;color:#18313e;margin:0;padding:28px}main{max-width:1500px;margin:auto;background:white;padding:30px;border-radius:14px}h1{margin:8px 0;font-size:28px}h2{font-size:20px;margin-top:30px;border-bottom:2px solid #e2e8f0;padding-bottom:9px}.muted{color:#607584;font-size:12px}.metrics{display:flex;gap:14px;flex-wrap:wrap;margin:22px 0}.metric{flex:1;min-width:160px;background:#edf6f8;border-top:4px solid #07566a;border-radius:10px;padding:15px}.metric strong{display:block;font-size:27px;margin-top:5px}.scroll{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:11px}th{background:#123f4d;color:white;text-align:left;padding:9px}td{border-bottom:1px solid #e2e8f0;padding:8px}tbody tr:nth-child(even){background:#f8fafc}.empty{padding:12px;background:#f4f7f9;border-radius:8px}@page{size:A4 landscape;margin:9mm}@media print{body{padding:0;background:#fff}main{padding:0;max-width:none}.metric,th,td{-webkit-print-color-adjust:exact;print-color-adjust:exact}tr{break-inside:avoid}}"""
    total_periodos=sum(resumen_guardias_tecnico(gs,t,anio,mes)[0] for t in equipo)
    total_dias=sum(resumen_guardias_tecnico(gs,t,anio,mes)[1] for t in equipo)
    periodo=MESES[mes] if mes else 'Año completo'; calendario=''
    for m in ([mes] if mes else list(range(1,13))): calendario+=f'<h3>{MESES[m]}</h3>'+guardias_calendario_html(equipo,m,anio)
    return ('<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Informe guardias 12x7</title><style>'+css+'</style></head><body><main>'+f'<div class="muted">GESTIÓN DE TÉCNICOS CI · GUARDIAS 12x7</div><h1>Informe de guardias · {escape(periodo)} {anio}</h1><p class="muted">Emitido el {datetime.now():%d/%m/%Y %H:%M} · {len(equipo)} técnicos incluidos</p>'+f'<div class="metrics"><div class="metric">Periodos de guardia<strong>{total_periodos}</strong></div><div class="metric">Días de guardia<strong>{total_dias}</strong></div><div class="metric">Activaciones<strong>{len(acts)}</strong></div><div class="metric">HE generadas<strong>{total_he:g} h</strong></div><div class="metric">Importe activaciones<strong>{total_imp:,.2f} €</strong></div></div>'+'<h2>1. Resumen por técnico</h2>'+th(resumen)+'<h2>2. Calendario de guardias</h2>'+calendario+'<h2>3. Periodos registrados</h2>'+th(detalle_g)+'<h2>4. Detalle de activaciones</h2>'+th(detalle_a)+'<p class="muted">Los importes corresponden a activaciones registradas según las condiciones configuradas en la aplicación.</p></main></body></html>')


def guardar_guardias_autorizado(nuevo, accion, tecnico_objetivo):
    """Editor: cualquier técnico. Técnico: únicamente su propia guardia."""
    if EDITOR:
        return guardar_cambios({RUTA_GUARDIAS:nuevo}, accion)
    propio=tecnico_usuario_actual()
    if not propio or tecnico_objetivo != propio:
        st.error("Solo puedes modificar tus propias guardias.")
        return False
    evento={'fecha':datetime.now().isoformat(timespec='seconds'),'usuario':st.session_state.usuario_actual,
            'accion':accion,'modulo':'Guardias','tecnico':propio,'ci':TECNICOS.get(propio,{}).get('ci','')}
    cambios={RUTA_GUARDIAS:nuevo,'auditoria_repsol.json':AUDITORIA+[evento]}
    textos={n:json_text(d) for n,d in cambios.items()}
    try:
        actuales=descargar_remoto() if REMOTE else {}
        for n in cambios:
            actual=actuales.get(n,{}).get('content') if REMOTE else ((BASE/n).read_text(encoding='utf-8') if (BASE/n).exists() else None)
            if actual != SNAPSHOTS.get(n):
                st.error("Los datos han cambiado desde que abriste la pantalla. Recarga y revisa.")
                return False
        if REMOTE:
            response=requests.patch(URL,headers=HEADERS,json={'files':{n:{'content':t} for n,t in textos.items()}},timeout=15); response.raise_for_status()
        for n,contenido in textos.items(): escribir_local(n,contenido)
        st.session_state.guardado="Sincronizado con el almacenamiento remoto." if REMOTE else "Guardado localmente."
        return True
    except (requests.RequestException,OSError,ValueError,KeyError):
        st.error("No se pudo confirmar el guardado."); return False

def render_guardias():
    st.markdown('<div class="ops-hero"><div class="k">Cobertura operativa</div><div class="t">Guardias 12x7</div><div class="n">Planificación de periodos, activaciones, compensaciones y seguimiento por Complejo Industrial.</div></div>', unsafe_allow_html=True)
    st.markdown("""<style>
    .guard-kpi{background:#fff;border:1px solid #dfe7ed;border-radius:14px;padding:16px 18px;box-shadow:0 5px 16px rgba(18,49,61,.045);min-height:102px}
    .guard-kpi small{color:#718493;font-weight:700}.guard-kpi strong{display:block;font-size:27px;color:#12313d;margin-top:5px}
    </style>""",unsafe_allow_html=True)
    st.caption('Guardias 12x7 · horario de referencia 08:00–20:00. Un mismo CI no puede tener dos técnicos de guardia en fechas solapadas.')
    hoy_g = date.today()
    activas_txt=[]
    for ci_g in CENTROS:
        if centro!='Todos' and ci_g!=centro: continue
        for tg in [x for x in TECNICOS if TECNICOS[x]['ci']==ci_g and TECNICOS[x].get('activo',True)]:
            for ig,fg in periodos_guardia_reales(REGISTROS_GUARDIAS, tecnico=tg):
                if ig <= hoy_g <= fg:
                    activas_txt.append(f'<span class="ci-badge ok">🛡️ {escape(ci_g)} · {escape(tg)} · hasta {fg:%d/%m}</span>')
                    break
    st.markdown('<div class="ci-panel"><div class="ci-panel-title">Guardias activas hoy</div><div style="margin-top:8px">'+(' '.join(activas_txt) if activas_txt else '<span class="ci-badge warn">Sin guardias activas registradas hoy</span>')+'</div></div>',unsafe_allow_html=True)
    guardias_anio=[g for g in REGISTROS_GUARDIAS if int(g.get('anio',0))==dd_anio]
    acts_anio=[a for a in ACTIVACIONES_GUARDIA if int(a.get('anio',0))==dd_anio]
    total_importe=sum(float(a.get('importe',0) or 0) for a in acts_anio)
    total_he=sum(float(a.get('he_generadas',0) or 0) for a in acts_anio)
    total_periodos_anio=sum(resumen_guardias_tecnico(guardias_anio,t,dd_anio)[0] for t in TECNICOS)
    total_dias_anio=sum(resumen_guardias_tecnico(guardias_anio,t,dd_anio)[1] for t in TECNICOS)
    c1,c2,c3,c4,c5=st.columns(5)
    for col,label,val in [(c1,'Periodos de guardia',total_periodos_anio),(c2,'Días de guardia',total_dias_anio),(c3,'Activaciones',len(acts_anio)),(c4,'HE por activaciones',f'{total_he:g} h'),(c5,'Importe activaciones',f'{total_importe:,.2f} €')]:
        col.markdown(f'<div class="guard-kpi"><small>{label}</small><strong>{val}</strong></div>',unsafe_allow_html=True)
    tab_plan,tab_act,tab_calc,tab_res,tab_liq,tab_inf=st.tabs(['📅 Planificación','⚡ Activaciones','🧮 Calculadora','📊 Resumen','💶 Liquidación mensual','📄 Informe'])
    perfil_usuario = usuarios.get(st.session_state.get('usuario_id',''), {}) if hasattr(usuarios, 'get') else {}
    tecnico_vinculado = perfil_usuario.get('tecnico', st.session_state.usuario_actual)
    tecnico_sesion = tecnico_vinculado if tecnico_vinculado in TECNICOS else None
    with tab_plan:
        @st.dialog('Registrar guardia 12x7', width='large')
        def _registrar_guardia_modal():
            st.markdown('#### Registrar guardia')
            st.caption('La guardia puede abarcar cualquier periodo: lunes–domingo, miércoles–miércoles o el rango excepcional que corresponda.')
            if EDITOR:
                candidatos=visibles
            elif tecnico_sesion and TECNICOS.get(tecnico_sesion,{}).get('activo',True):
                candidatos=[tecnico_sesion]
            else:
                candidatos=[]
                st.info('Tu usuario no está vinculado a un técnico con el mismo nombre. Un Editor puede registrar la guardia o ajustar el nombre del usuario en Secrets.')
            if candidatos:
                fecha_base=date.today() if date.today().year==dd_anio else date(dd_anio,1,1)
                fecha_fin_base=min(fecha_base+timedelta(days=6),date(dd_anio,12,31))
                with st.form('form_guardia'):
                    tg=st.selectbox('Técnico',candidatos,disabled=not EDITOR)
                    cg1,cg2=st.columns(2)
                    with cg1:
                        inicio_guardia=st.date_input('Fecha de inicio',value=fecha_base,min_value=date(dd_anio,1,1),max_value=date(dd_anio,12,31),key='guardia_inicio')
                    with cg2:
                        fin_guardia=st.date_input('Fecha de fin',value=fecha_fin_base,min_value=date(dd_anio,1,1),max_value=date(dd_anio,12,31),key='guardia_fin')
                    nota=st.text_input('Observaciones (opcional)')
                    guardar=st.form_submit_button('Registrar guardia',type='primary')
                if inicio_guardia<=fin_guardia:
                    dias_guardia=(fin_guardia-inicio_guardia).days+1
                    st.caption(f'Periodo propuesto: {inicio_guardia:%d/%m/%Y} → {fin_guardia:%d/%m/%Y} · {dias_guardia} día(s)')
                else:
                    st.warning('La fecha de fin debe ser igual o posterior a la fecha de inicio.')
                if guardar:
                    ci=TECNICOS[tg]['ci']; conflicto=[]
                    for g in REGISTROS_GUARDIAS:
                        if g.get('centro')!=ci or g.get('tecnico')==tg: continue
                        gi,gf=_parse_fecha_iso(g.get('inicio')),_parse_fecha_iso(g.get('fin'))
                        if gi and gf and inicio_guardia<=gf and fin_guardia>=gi: conflicto.append(g)
                    duplicada=any(
                        g.get('tecnico')==tg and
                        g.get('inicio')==inicio_guardia.isoformat() and
                        g.get('fin')==fin_guardia.isoformat()
                        for g in REGISTROS_GUARDIAS
                    )
                    if inicio_guardia>fin_guardia:
                        st.error('La fecha de fin debe ser igual o posterior a la fecha de inicio.')
                    elif duplicada:
                        st.info('Ese periodo ya está registrado para el técnico.')
                    elif conflicto:
                        detalle=', '.join(f"{x.get('tecnico','')} ({(_parse_fecha_iso(x.get('inicio')) or date.min):%d/%m}–{(_parse_fecha_iso(x.get('fin')) or date.min):%d/%m})" for x in conflicto)
                        st.error('No se puede guardar: existe otra guardia que se solapa en el mismo CI: '+detalle)
                    else:
                        nuevo=copy.deepcopy(REGISTROS_GUARDIAS)
                        gid=hashlib.sha256(f'{tg}|{inicio_guardia.isoformat()}|{fin_guardia.isoformat()}'.encode()).hexdigest()[:16]
                        nuevo.append({'id':gid,'anio':dd_anio,'tecnico':tg,'centro':ci,'inicio':inicio_guardia.isoformat(),'fin':fin_guardia.isoformat(),'nota':nota.strip(),'usuario':st.session_state.usuario_actual})
                        if guardar_guardias_autorizado(nuevo,f'Guardia 12x7: {tg}, {inicio_guardia} a {fin_guardia}',tg): st.rerun()
        if st.button('＋ Registrar guardia', type='primary', key='v174_nueva_guardia'):
            _registrar_guardia_modal()
        filas=[]
        for g in sorted(guardias_anio,key=lambda x:x.get('inicio','')):
            if centro!='Todos' and g.get('centro')!=centro: continue
            filas.append({'Periodo':f"{date.fromisoformat(g['inicio']):%d/%m/%Y} – {date.fromisoformat(g['fin']):%d/%m/%Y}",'Días':(date.fromisoformat(g['fin'])-date.fromisoformat(g['inicio'])).days+1,'Técnico':g.get('tecnico'),'CI':g.get('centro'),'Observaciones':g.get('nota','')})
        st.markdown('#### Calendario de guardias')
        mes_guardia=st.selectbox('Mes',list(MESES),index=(date.today().month-1 if date.today().year==dd_anio else 0),format_func=MESES.get,key='mes_cal_guardias')
        equipo_guardia=[t for t in visibles if centro=='Todos' or TECNICOS[t]['ci']==centro]
        st.markdown(guardias_calendario_html(equipo_guardia,mes_guardia,dd_anio),unsafe_allow_html=True)
        st.caption('G = guardia asignada · fines de semana sombreados · el día actual queda enmarcado.')
        with st.expander('Ver listado de periodos registrados',expanded=False): tabla(filas)
        propias=[g for g in guardias_anio if EDITOR or g.get('tecnico')==tecnico_sesion]
        if propias:
            with st.expander('Eliminar una guardia registrada'):
                gid=st.selectbox('Guardia',[g['id'] for g in propias],format_func=lambda i:next(f"{g['tecnico']} · {date.fromisoformat(g['inicio']):%d/%m/%Y}" for g in propias if g['id']==i))
                conf=st.checkbox('Confirmar eliminación',key='conf_del_guardia')
                if st.button('Eliminar guardia',disabled=not conf):
                    objetivo=next((g.get('tecnico') for g in REGISTROS_GUARDIAS if g.get('id')==gid),'')
                    nuevo=[g for g in REGISTROS_GUARDIAS if g.get('id')!=gid]
                    if guardar_guardias_autorizado(nuevo,f'Eliminar guardia {gid}',objetivo): st.rerun()
    with tab_act:
        @st.dialog('Registrar activación de guardia', width='large')
        def _registrar_activacion_modal():
            st.markdown('#### Registrar activación')
            if not EDITOR:
                st.info('Las activaciones y su repercusión económica/HE solo pueden registrarlas los Editores.')
            else:
                with st.form('form_activacion'):
                    ta=st.selectbox('Técnico activado',visibles,key='act_tec')
                    fa=st.date_input('Fecha de activación',value=date.today() if date.today().year==dd_anio else date(dd_anio,1,1),min_value=date(dd_anio,1,1),max_value=date(dd_anio,12,31))
                    ca,cb=st.columns(2); hi=ca.time_input('Hora inicio',value=datetime.strptime('18:00','%H:%M').time()); hf=cb.time_input('Hora fin',value=datetime.strptime('20:00','%H:%M').time())
                    motivo=st.text_area('Motivo / detalle de la activación')
                    calcular=st.form_submit_button('Calcular activación',type='primary')
                if calcular:
                    calc=calcular_activacion_guardia(fa,hi,hf,TECNICOS[ta]['ci'])
                    st.session_state['act_preview']={'tecnico':ta,'fecha':fa.isoformat(),'inicio':hi.strftime('%H:%M'),'fin':hf.strftime('%H:%M'),'motivo':motivo.strip(),**calc}
                prev=st.session_state.get('act_preview')
                if prev:
                    st.markdown('##### Resultado')
                    a1,a2,a3,a4=st.columns(4); a1.metric('Intervención',f"{prev['horas_totales']:g} h"); a2.metric('Fuera 08–20',f"{prev['horas_fuera']:g} h"); a3.metric('HE generadas',f"{prev['he_generadas']:g} h"); a4.metric('Importe bruto',f"{prev['importe']:,.2f} €")
                    st.caption(f"{prev['tipo_dia']} · {prev['horas_abono']:g} h a abonar × {prev['tarifa']:g} €/h. Las HE se incorporarán automáticamente a la bolsa del técnico.")
                    confirmar=st.checkbox('Confirmo los datos y quiero registrar la activación.',key='confirm_act')
                    if st.button('Guardar activación',type='primary',disabled=not confirmar):
                        aid=hashlib.sha256(f"{prev['tecnico']}|{prev['fecha']}|{prev['inicio']}|{prev['fin']}|{time.time()}".encode()).hexdigest()[:16]
                        act={**prev,'id':aid,'anio':dd_anio,'centro':TECNICOS[prev['tecnico']]['ci'],'usuario':st.session_state.usuario_actual,'registrado':datetime.now().isoformat(timespec='seconds')}
                        nuevas_act=copy.deepcopy(ACTIVACIONES_GUARDIA); nuevas_act.append(act)
                        nuevas_he=copy.deepcopy(REGISTROS_HE)
                        if prev['he_generadas']:
                            nuevas_he.setdefault(prev['tecnico'],[]).append({'anio':dd_anio,'horas_reales':prev['horas_totales'],'horas_compensadas':prev['he_generadas'],'motivo':f"Activación guardia {prev['fecha']} · {prev['motivo'] or 'Sin detalle'}",'usuario':st.session_state.usuario_actual,'fecha':datetime.now().strftime('%d/%m/%Y %H:%M'),'origen':'guardia','activacion_id':aid})
                        if guardar_cambios({RUTA_ACTIVACIONES:nuevas_act,RUTA_HE:nuevas_he},f"Activación guardia: {prev['tecnico']} · {prev['fecha']} · {prev['he_generadas']:g} HE · {prev['importe']:.2f} €"):
                            st.session_state.pop('act_preview',None); st.rerun()
        if EDITOR and st.button('＋ Registrar activación', type='primary', key='v174_nueva_activacion'):
            _registrar_activacion_modal()
        filas_act=[]
        for a in sorted(acts_anio,key=lambda x:(x.get('fecha',''),x.get('inicio','')),reverse=True):
            if centro!='Todos' and a.get('centro')!=centro: continue
            filas_act.append({'Fecha':date.fromisoformat(a['fecha']).strftime('%d/%m/%Y'),'CI':a.get('centro'),'Técnico':a.get('tecnico'),'Inicio':a.get('inicio'),'Fin':a.get('fin'),'Fuera horario (h)':a.get('horas_fuera',0),'HE':a.get('he_generadas',0),'Importe bruto (€)':a.get('importe',0),'Motivo':a.get('motivo','')})
        st.markdown('#### Histórico de activaciones'); tabla(filas_act)
        if EDITOR and acts_anio:
            with st.expander('Eliminar activación errónea'):
                aid=st.selectbox('Activación',[a['id'] for a in acts_anio],format_func=lambda i:next(f"{a['fecha']} · {a['tecnico']} · {a.get('he_generadas',0)} HE" for a in acts_anio if a['id']==i),key='del_act')
                conf=st.checkbox('Confirmar eliminación de la activación y de las HE asociadas',key='conf_del_act')
                if st.button('Eliminar activación',disabled=not conf):
                    nuevas_act=[a for a in ACTIVACIONES_GUARDIA if a.get('id')!=aid]
                    nuevas_he=copy.deepcopy(REGISTROS_HE)
                    for tec in nuevas_he: nuevas_he[tec]=[h for h in nuevas_he[tec] if h.get('activacion_id')!=aid]
                    if guardar_cambios({RUTA_ACTIVACIONES:nuevas_act,RUTA_HE:nuevas_he},f'Eliminar activación guardia {aid}'): st.rerun()
    with tab_calc:
        st.markdown('#### Calculadora 12x7')
        st.caption('Simulación sin guardar datos. Condiciones trasladadas de la hoja “Condiciones Guardias”.')
        cc=st.selectbox('CI para festivos/tarifa',CENTROS,key='calc_ci')
        fc=st.date_input('Fecha',value=date.today() if date.today().year==dd_anio else date(dd_anio,1,1),key='calc_fecha')
        x1,x2=st.columns(2); hic=x1.time_input('Inicio',value=datetime.strptime('18:00','%H:%M').time(),key='calc_ini'); hfc=x2.time_input('Fin',value=datetime.strptime('23:00','%H:%M').time(),key='calc_fin')
        r=calcular_activacion_guardia(fc,hic,hfc,cc)
        tabla([{'Tipo día':r['tipo_dia'],'Horas totales':r['horas_totales'],'Dentro 08–20':r['horas_dentro'],'Fuera 08–20':r['horas_fuera'],'Exceso dentro tras 4 h':r['horas_exceso_4'],'HE generadas':r['he_generadas'],'Horas a abonar':r['horas_abono'],'€/h':r['tarifa'],'Importe bruto (€)':r['importe']}])
        st.info('Regla aplicada: las horas fuera de 08:00–20:00 y las horas dentro de guardia que excedan las primeras 4 h generan 2 HE por hora. El abono económico se aplica a las horas totales que exceden de 4: 20 €/h laborable y 25 €/h sábado, domingo o festivo.')
    with tab_res:
        st.markdown('#### Resumen mensual por CI')
        filas=[]
        for ci in CENTROS:
            if centro!='Todos' and ci!=centro: continue
            for mes in range(1,13):
                tecnicos_ci=[t for t in TECNICOS if TECNICOS[t]['ci']==ci]
                periodos_mes=sum(resumen_guardias_tecnico(guardias_anio,t,dd_anio,mes)[0] for t in tecnicos_ci)
                dias_mes=sum(resumen_guardias_tecnico(guardias_anio,t,dd_anio,mes)[1] for t in tecnicos_ci)
                aa=[a for a in acts_anio if a.get('centro')==ci and _parse_fecha_iso(a.get('fecha')) and _parse_fecha_iso(a.get('fecha')).month==mes]
                if periodos_mes or aa: filas.append({'CI':ci,'Mes':MESES[mes],'Periodos':periodos_mes,'Días de guardia':dias_mes,'Activaciones':len(aa),'HE generadas':round(sum(float(a.get('he_generadas',0) or 0) for a in aa),2),'Importe bruto (€)':round(sum(float(a.get('importe',0) or 0) for a in aa),2)})
        tabla(filas)
        st.caption('La hoja original indica una estimación de 5 activaciones de guardia máximo al año por cada CCII; se muestra como referencia, no como bloqueo.')

    with tab_liq:
        st.markdown('#### Liquidación mensual de guardias')
        st.caption('Solo se contabilizan semanas completas de lunes a domingo. Cada semana completa registrada se valora en 140,00 € brutos.')
        mes_liq=st.selectbox('Mes de liquidación',list(MESES),index=(date.today().month-1 if date.today().year==dd_anio else 0),format_func=MESES.get,key='guard_liq_mes')
        equipo_liq=[t for t in visibles if centro=='Todos' or TECNICOS[t]['ci']==centro]
        if not EDITOR and tecnico_sesion:
            equipo_liq=[tecnico_sesion]
        ini_liq,fin_liq,filas_liq=resumen_liquidacion_guardias(dd_anio,mes_liq,equipo_liq)
        total_sem=sum(x['Semanas'] for x in filas_liq); total_imp=sum(x['Importe (€)'] for x in filas_liq)
        l1,l2,l3=st.columns(3)
        l1.metric('Periodo de devengo',f'{ini_liq:%d/%m} → {fin_liq:%d/%m}')
        l2.metric('Semanas completas',total_sem)
        l3.metric('Importe total',f'{total_imp:,.2f} €')
        tabla([{'Técnico':x['Técnico'],'CI':x['CI'],'Semanas':x['Semanas'],'Periodo devengo':x['Periodo devengo'],'Importe (€)':x['Importe (€)']} for x in filas_liq])
        with st.expander('Ver detalle de las semanas contabilizadas',expanded=False):
            tabla([{'Técnico':x['Técnico'],'CI':x['CI'],'Semana':f'{a:%d/%m/%Y} → {b:%d/%m/%Y}','Importe (€)':140.0} for x in filas_liq for a,b in x['_semanas']])
        excel_liq = excel_liquidacion_guardias(dd_anio, mes_liq, equipo_liq)
        st.download_button('📊 Descargar Excel mensual', excel_liq, file_name=f'Guardias_REPSOL_{MESES[mes_liq]}_{dd_anio}.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', key='guard_liq_excel')
        if any(not str(PERFILES_TECNICOS.get(x['Técnico'],{}).get('codigo_indra') or CODIGOS_INDRA_DEFAULT.get(x['Técnico'],'')).strip() for x in filas_liq):
            st.warning('Algún técnico liquidado no tiene Código empleado Indra informado. El Excel se genera, pero su código aparecerá vacío.')
        if EDITOR:
            st.markdown('##### Enviar resumen')
            destino_liq=str(secreto('GMAIL_DESTINATARIO','')).strip()
            st.caption(f'Destinatario configurado: {destino_liq or "No configurado"}')
            confirmar_liq=st.checkbox('Confirmo que quiero enviar el resumen mensual de guardias.',key='guard_liq_confirm')
            if st.button('📧 Enviar resumen',type='primary',disabled=not confirmar_liq or not destino_liq,key='guard_liq_send'):
                asunto=f'Guardias REPSOL · {MESES[mes_liq]} {dd_anio} · Resumen conjunto'
                ok,msg=enviar_email_html(asunto,html_liquidacion_guardias(dd_anio,mes_liq,equipo_liq),destino_liq)
                if ok: st.success(msg)
                else: st.error(msg)

    with tab_inf:
        st.markdown('#### Informe de guardias')
        st.caption('Genera un informe completo con resumen, calendarios, periodos registrados y activaciones. Se puede abrir en el navegador, imprimir o guardar como PDF.')
        ir1,ir2=st.columns(2)
        alcance=ir1.radio('Periodo',['Año completo','Mes'],horizontal=True,key='guard_inf_periodo')
        mes_inf=ir2.selectbox('Mes',list(MESES),index=(date.today().month-1 if date.today().year==dd_anio else 0),format_func=MESES.get,key='guard_inf_mes',disabled=alcance=='Año completo')
        equipo_inf=[t for t in visibles if centro=='Todos' or TECNICOS[t]['ci']==centro]
        html_inf=informe_guardias_html(equipo_inf,dd_anio,None if alcance=='Año completo' else mes_inf)
        st.download_button('📄 Descargar informe HTML',html_inf.encode('utf-8'),file_name=f'Informe_Guardias_{dd_anio}_{"Anual" if alcance=="Año completo" else MESES[mes_inf]}.html',mime='text/html')
        st.markdown('##### Vista rápida')
        vista_mes=mes_inf if alcance=='Mes' else (date.today().month if date.today().year==dd_anio else 1)
        st.markdown(guardias_calendario_html(equipo_inf,vista_mes,dd_anio),unsafe_allow_html=True)

def render_he():
    st.markdown('<div class="ops-hero"><div class="k">Compensación y seguimiento</div><div class="t">Horas extra</div><div class="n">Registro, saldo compensado y trazabilidad de horas extraordinarias del equipo.</div></div>', unsafe_allow_html=True)
    t = st.selectbox('Técnico',visibles)
    _,pendientes = saldos(t,dd_anio)
    st.metric('Horas disponibles',f'{pendientes["HE"]:g} h')
    st.caption('Se conserva el factor original: 1 hora realizada = 1,75 horas compensadas.')
    if EDITOR:
        with st.expander('＋ Registrar horas extra'):
            with st.form('he'):
                h = st.number_input('Horas reales (negativas para correcciones)',min_value=-100.,max_value=100.,value=1.,step=.5)
                motivo = st.text_input('Motivo obligatorio')
                guardar = st.form_submit_button('Guardar horas',type='primary')
            if guardar:
                if not motivo.strip() or h==0: st.error('Introduce un motivo y un número de horas distinto de cero.')
                elif pendientes['HE']+h*1.75<0: st.error('La corrección dejaría el saldo de HE negativo.')
                else:
                    nuevo = copy.deepcopy(REGISTROS_HE)
                    nuevo.setdefault(t,[]).append({'anio':dd_anio,'horas_reales':h,'motivo':motivo,'usuario':st.session_state.usuario_actual,'fecha':datetime.now().strftime('%d/%m/%Y %H:%M')})
                    if guardar_cambios({RUTA_HE:nuevo},f'HE: {t}, {h:g} horas reales'): st.rerun()
    filas = [{'ID':i,**v} for i,v in enumerate(REGISTROS_HE.get(t,[])) if v['anio']==dd_anio]
    tabla(filas)
    if EDITOR and filas:
        with st.expander('Eliminar registro erróneo'):
            idx = st.selectbox('Registro',[x['ID'] for x in filas],format_func=lambda i:f'{i} · {REGISTROS_HE[t][i].get("fecha","")} · {REGISTROS_HE[t][i]["horas_reales"]} h')
            confirmar = st.checkbox('Confirmar eliminación',key=f'borrar_he_{t}_{idx}')
            if st.button('Eliminar',disabled=not confirmar):
                nuevo = copy.deepcopy(REGISTROS_HE)
                retirado = nuevo[t].pop(idx)
                if pendientes['HE']-he_compensadas_registro(retirado)<0: st.error('La eliminación dejaría horas ya consumidas sin saldo.')
                elif guardar_cambios({RUTA_HE:nuevo},f'Eliminar HE: {t}, ID {idx}'): st.rerun()


def tecnico_usuario_actual():
    try:
        return str(usuarios.get(st.session_state.get("usuario_id", ""), {}).get("tecnico", "")).strip()
    except Exception:
        return ""

def centros_seguimiento_permitidos():
    if EDITOR:
        return CENTROS
    tecnico = tecnico_usuario_actual()
    ci = TECNICOS.get(tecnico, {}).get("ci") if tecnico else None
    return [ci] if ci in CENTROS else []

def guardar_seguimiento_ci(nuevo, accion, ci, detalle_cambios=None, fecha_trabajo=None):
    if ci not in centros_seguimiento_permitidos():
        st.error("Tu usuario no tiene permisos para registrar actividad en este CI.")
        return False
    evento={"fecha":datetime.now().isoformat(timespec="seconds"),"usuario":st.session_state.usuario_actual,
            "accion":accion,"modulo":"Seguimiento CI","ci":ci}
    if fecha_trabajo: evento["fecha_trabajo"]=fecha_trabajo.isoformat() if hasattr(fecha_trabajo,"isoformat") else str(fecha_trabajo)
    if detalle_cambios: evento["cambios"]=detalle_cambios
    cambios={RUTA_SEGUIMIENTO_CI:nuevo,"auditoria_repsol.json":AUDITORIA+[evento]}
    textos={n:json_text(d) for n,d in cambios.items()}
    try:
        actuales=descargar_remoto() if REMOTE else {}
        for n in cambios:
            actual=actuales.get(n,{}).get("content") if REMOTE else ((BASE/n).read_text(encoding="utf-8") if (BASE/n).exists() else None)
            if actual != SNAPSHOTS.get(n):
                st.error("Los datos han cambiado desde que abriste la pantalla. Recarga y revisa antes de guardar."); return False
        if REMOTE:
            response=requests.patch(URL,headers=HEADERS,json={"files":{n:{"content":t} for n,t in textos.items()}},timeout=15); response.raise_for_status()
        for n,contenido in textos.items(): escribir_local(n,contenido)
        st.session_state.guardado="Sincronizado con el almacenamiento remoto." if REMOTE else "Guardado localmente."
        return True
    except (requests.RequestException,OSError,ValueError,KeyError):
        st.error("No se pudo confirmar el guardado. Recarga antes de reintentar."); return False

def seg_clave(ci, fecha):
    return f"{fecha.isoformat()}|{ci}"

def _seg_int(v):
    try: return int(v or 0)
    except (TypeError, ValueError): return 0

def seg_es_v2():
    return isinstance(SEGUIMIENTO_CI, dict) and isinstance(SEGUIMIENTO_CI.get("diario"), dict)

def seg_anios_disponibles():
    anos=set(ANOS_DISPONIBLES)|{date.today().year}
    if seg_es_v2():
        for dias in SEGUIMIENTO_CI.get("diario",{}).values():
            if isinstance(dias,dict):
                for fs in dias:
                    try: anos.add(date.fromisoformat(fs).year)
                    except Exception: pass
    else:
        for k in SEGUIMIENTO_CI if isinstance(SEGUIMIENTO_CI,dict) else {}:
            try: anos.add(date.fromisoformat(k.split("|",1)[0]).year)
            except Exception: pass
    return sorted(anos,reverse=True)

def seg_raw_dia(ci,fecha):
    if seg_es_v2(): return copy.deepcopy(SEGUIMIENTO_CI.get("diario",{}).get(ci,{}).get(fecha.isoformat(),{}))
    return copy.deepcopy(SEGUIMIENTO_CI.get(seg_clave(ci,fecha),{})) if isinstance(SEGUIMIENTO_CI,dict) else {}

def seg_tickets_dia(ci, fecha):
    """Nuevas actuaciones: fuente única de registro desde esta versión."""
    out = {g: {r: 0 for r in ("RS", "RC", "RCorp")} for g in ("Parches", "AV", "BCK")}
    for x in TICKETS_CI:
        if not isinstance(x, dict) or x.get("ci") != ci or x.get("fecha") != fecha.isoformat():
            continue
        g, r = x.get("actividad"), x.get("red")
        if g in out and r in out[g]:
            out[g][r] += _seg_int(x.get("maquinas"))
    return out

def seg_registro(ci,fecha):
    redes={g:{r:0 for r in ("RS","RC","RCorp")} for g in ("Parches","AV","BCK")}
    tot={"Parches":0,"AV":0,"BCK":0}; raw=seg_raw_dia(ci,fecha)
    alias={"Parches":"Parches","AV":"Antivirus","BCK":"Backup"}
    for g in redes:
        obj=raw.get(g,{})
        if isinstance(obj,dict) and any(r in obj for r in redes[g]):
            for r in redes[g]: redes[g][r]=_seg_int(obj.get(r,0))
            tot[g]=sum(redes[g].values())
        else:
            h=raw.get(alias[g],{})
            tot[g]=_seg_int(h.get("total",0) if isinstance(h,dict) else h)
    # Los registros previos permanecen intactos; los nuevos tickets alimentan
    # directamente calendario, KPIs, análisis e informes sin segundo formulario.
    nuevas = seg_tickets_dia(ci, fecha)
    for g in redes:
        for r in redes[g]:
            redes[g][r] += nuevas[g][r]
        tot[g] += sum(nuevas[g].values())
    return {"redes":redes,"totales":tot,"historico_excel":bool(raw.get("detalle_red_no_disponible") or raw.get("origen")=="excel_historico"),"obs":str(raw.get("obs","") or "")}

def seg_totales_diarios(ci,anio,mes=None):
    out={"Parches":0,"AV":0,"BCK":0}; dias=0
    for m in ([mes] if mes else range(1,13)):
        for d in range(1,calendar.monthrange(anio,m)[1]+1):
            rr=seg_registro(ci,date(anio,m,d)); n=sum(rr["totales"].values())
            if n: dias+=1
            for g in out: out[g]+=rr["totales"][g]
    return out,dias

def seg_totales_redes(ci,anio,mes=None):
    out={g:{r:0 for r in ("RS","RC","RCorp")} for g in ("Parches","AV","BCK")}
    # Histórico Excel: distribución mensual por red.
    if seg_es_v2():
        hist=SEGUIMIENTO_CI.get("resumen_redes_mensual",{}).get(ci,{})
        alias={"Parches":"Parches","AV":"Antivirus","BCK":"Backup"}
        for m in ([mes] if mes else range(1,13)):
            raw=hist.get(f"{anio}-{m:02d}",{})
            for g in out:
                for r in out[g]: out[g][r]+=_seg_int(raw.get(alias[g],{}).get(r,0))
    # Registros detallados creados desde la app.
    for m in ([mes] if mes else range(1,13)):
        for d in range(1,calendar.monthrange(anio,m)[1]+1):
            rr=seg_registro(ci,date(anio,m,d))
            if rr["historico_excel"]:
                # En días históricos Excel, añadir solamente las actuaciones nuevas.
                nuevas = seg_tickets_dia(ci, date(anio, m, d))
                for g in out:
                    for r in out[g]: out[g][r] += nuevas[g][r]
                continue
            for g in out:
                for r in out[g]: out[g][r] += rr["redes"][g][r]
    return out

def seg_total_grupo(t,g): return sum(t[g].values())
def seg_total_red(t,r): return sum(t[g][r] for g in t)

def seg_guardar_dia(ci,fecha,vals,obs):
    if seg_es_v2(): nuevo=copy.deepcopy(SEGUIMIENTO_CI)
    else:
        nuevo={"version":2,"diario":{},"resumen_redes_mensual":{}}
        if isinstance(SEGUIMIENTO_CI,dict):
            for k,v in SEGUIMIENTO_CI.items():
                try: fs,c=k.split("|",1); date.fromisoformat(fs)
                except Exception: continue
                nuevo["diario"].setdefault(c,{})[fs]=copy.deepcopy(v)
    nuevo.setdefault("diario",{}).setdefault(ci,{})[fecha.isoformat()]={**vals,"obs":obs.strip(),"actualizado_por":st.session_state.usuario_actual,"actualizado":datetime.now().isoformat(timespec="seconds"),"origen":"app"}
    return nuevo

def html_seguimiento(ci,anio,mes=None):
    meses=[mes] if mes else list(range(1,13)); periodo=f"{MESES[mes]} {anio}" if mes else f"Año {anio}"
    diarios,dias=seg_totales_diarios(ci,anio,mes); redes=seg_totales_redes(ci,anio,mes); total=sum(diarios.values())
    css="body{font-family:Arial;color:#102a3a;margin:28px;background:#f5f8fa}.hero{background:#0d5869;color:white;padding:25px;border-radius:14px}.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:18px 0}.k{background:white;border:1px solid #dbe4ea;border-radius:12px;padding:16px}.n{font-size:28px;font-weight:700}.muted{color:#6e8190;font-size:12px}table{width:100%;border-collapse:collapse;background:white;margin:14px 0 24px}th,td{border:1px solid #dbe4ea;padding:8px;text-align:center}th{background:#edf4f7}.cal{display:grid;grid-template-columns:repeat(7,1fr);gap:5px}.day{min-height:72px;background:white;border:1px solid #dbe4ea;border-radius:8px;padding:6px}.on{background:#f0fafb;border-color:#86bec9}.dn{font-weight:700}.v{font-size:11px;margin-top:5px}.month{page-break-inside:avoid}"
    parts=[f'<!doctype html><html><head><meta charset="utf-8"><title>Seguimiento {escape(ci)} {periodo}</title><style>{css}</style></head><body>',f'<div class="hero"><small>GESTIÓN OPERATIVA CI</small><h1>Seguimiento operativo · {escape(ci)}</h1><div>{periodo}</div></div>',f'<div class="kpis"><div class="k"><div class="muted">TOTAL</div><div class="n">{total}</div><small>{dias} días con actividad</small></div><div class="k"><div class="muted">PARCHES</div><div class="n">{diarios["Parches"]}</div></div><div class="k"><div class="muted">ANTIVIRUS</div><div class="n">{diarios["AV"]}</div></div><div class="k"><div class="muted">BACKUP</div><div class="n">{diarios["BCK"]}</div></div></div>','<h2>Distribución por red</h2><table><tr><th></th><th>RS</th><th>RC</th><th>RCorp</th><th>Total</th></tr>']
    for g,label in [("Parches","Parches"),("AV","Antivirus"),("BCK","Backup")]: parts.append(f'<tr><th>{label}</th><td>{redes[g]["RS"]}</td><td>{redes[g]["RC"]}</td><td>{redes[g]["RCorp"]}</td><td><b>{seg_total_grupo(redes,g)}</b></td></tr>')
    parts.append('</table><p class="muted">Histórico Excel 2026: RS/RC/RCorp procede del resumen mensual. Los registros nuevos conservan detalle diario por red.</p>')
    for m in meses:
        parts.append(f'<div class="month"><h2>{MESES[m]} {anio}</h2><div class="cal">')
        for wd in ["L","M","X","J","V","S","D"]: parts.append(f'<div style="text-align:center;font-weight:700">{wd}</div>')
        first=date(anio,m,1); parts.extend(["<div></div>"]*first.weekday())
        for d in range(1,calendar.monthrange(anio,m)[1]+1):
            f=date(anio,m,d); rr=seg_registro(ci,f); p=rr["totales"]["Parches"]; av=rr["totales"]["AV"]; b=rr["totales"]["BCK"]; n=p+av+b
            parts.append(f'<div class="day {"on" if n else ""}"><div class="dn">{d}</div><div class="v">{f"P {p} · AV {av} · B {b}" if n else "—"}</div></div>')
        parts.append('</div></div>')
    parts.append(f'<p class="muted">Generado {datetime.now():%d/%m/%Y %H:%M} · Gestión Técnicos CI · REPSOL</p></body></html>')
    return "".join(parts)


# -------------------- Tickets / actuaciones vinculadas a Seguimiento CI --------------------
TIPOS_TICKET_CI = ("Petición Interna TI", "Incidencia", "OT4IT")
ACTIVIDADES_TICKET_CI = ("Parches", "AV", "BCK")
REDES_TICKET_CI = ("RS", "RC", "RCorp")

def _ci_actuacion_id(x):
    """Agrupa actividades de un mismo registro sin mezclar registros históricos."""
    return str(x.get("actuacion_id") or x.get("id") or f"legado:{id(x)}")


def _ci_resumen_actuaciones(filas):
    grupos = {}
    for x in filas:
        grupos.setdefault(_ci_actuacion_id(x), []).append(x)
    maquinas = 0
    sin_dato = 0
    for grupo in grupos.values():
        valores = [x.get("maquinas_distintas") for x in grupo if x.get("maquinas_distintas") is not None]
        if valores:
            maquinas += max(0, _seg_int(valores[0]))
        else:
            sin_dato += 1
    operaciones = sum(_seg_int(x.get("maquinas")) for x in filas)
    return {"actuaciones": len(grupos), "maquinas": maquinas, "sin_dato": sin_dato,
            "operaciones": operaciones, "actividades": len(filas)}


def _ci_kpis(filas):
    resumen = _ci_resumen_actuaciones(filas)
    unicos = {_ci_ticket_clave(x) for x in filas}
    cols = st.columns(5)
    cols[0].metric("Tickets únicos", len(unicos))
    cols[1].metric("Actuaciones", resumen["actuaciones"])
    cols[2].metric("Máquinas distintas¹", resumen["maquinas"] if not resumen["sin_dato"] else f'{resumen["maquinas"]} + s/d')
    cols[3].metric("Operaciones por actividad", resumen["operaciones"])
    cols[4].metric("Técnicos", len({x.get("tecnico") for x in filas if x.get("tecnico")}))
    if resumen["sin_dato"]:
        st.caption(f'¹ {resumen["sin_dato"]} actuaciones antiguas no tienen total de máquinas distintas; no se inventa ese dato. Las máquinas se cuentan por actuación, no entre fechas.')


def _ticket_ci_filas(ci=None, anio=None, mes=None):
    salida = []
    for item in TICKETS_CI:
        if not isinstance(item, dict):
            continue
        if ci and item.get("ci") != ci:
            continue
        try:
            f = date.fromisoformat(str(item.get("fecha", "")))
        except ValueError:
            continue
        if anio and f.year != anio:
            continue
        if mes and f.month != mes:
            continue
        salida.append(item)
    return sorted(salida, key=lambda x: (x.get("fecha", ""), x.get("creado", "")), reverse=True)

def _ticket_ci_tabla(filas):
    return pd.DataFrame([{
        "Fecha": x.get("fecha", ""), "CI": x.get("ci", ""),
        "Tipo": x.get("tipo", ""), "Nº ticket": x.get("numero", ""),
        "Actividad": {"AV":"Antivirus", "BCK":"Backups"}.get(x.get("actividad"), x.get("actividad", "")),
        "Red": x.get("red", ""), "Máquinas": _seg_int(x.get("maquinas")),
        "ID actuación": _ci_actuacion_id(x),
        "Máquinas distintas (actuación)": x.get("maquinas_distintas", ""),
        "Técnico": x.get("tecnico", ""), "Observaciones": x.get("observaciones", "")
    } for x in filas])

def _render_resumen_tickets_ci(ci, anio, mes=None):
    """KPIs de tickets independientes de los contadores del calendario histórico."""
    filas = _ticket_ci_filas(ci, anio, mes)
    unicos = {(x.get("ci"), x.get("tipo"), str(x.get("numero", "")).strip().upper()) for x in filas}
    _ci_kpis(filas)
    if not filas:
        st.info("No hay tickets registrados para este periodo.")
        return
    resumen = _ticket_ci_tabla(filas)
    st.dataframe(resumen.groupby(["Tipo", "Actividad", "Red"],as_index=False).agg(
        Actuaciones=("Máquinas", "size"), Intervenciones=("Máquinas", "sum")),
        hide_index=True, use_container_width=True)

def _ticket_ci_puede_modificar(item):
    """Editor: cualquier CI. Técnico: únicamente actuaciones propias de su CI."""
    if EDITOR:
        return True
    return (item.get("ci") in centros_seguimiento_permitidos()
            and str(item.get("registrado_por", "")).strip() == str(st.session_state.get("usuario_actual", "")).strip()
            and bool(str(item.get("registrado_por", "")).strip()))


def _ci_editar_grupo(original, ci):
    """Editar una actuación completa y todas sus actividades/redes en una operación."""
    grupo_id = original["actuacion_id"]
    grupo = [x for x in TICKETS_CI if x.get("actuacion_id") == grupo_id]
    if not grupo or not all(_ticket_ci_puede_modificar(x) for x in grupo):
        st.error("No tienes permiso para modificar esta actuación.")
        return
    base = grupo[0]
    st.info("Esta actuación contiene varias actividades. Editar o eliminar afecta a todo el registro, no a una sola fila.")
    with st.form("ci_editar_grupo"):
        a,b,c = st.columns(3)
        with a:
            fecha = st.date_input("Fecha", value=date.fromisoformat(base["fecha"]))
            tipo = st.selectbox("Tipo", TIPOS_TICKET_CI, index=TIPOS_TICKET_CI.index(base["tipo"]) if base.get("tipo") in TIPOS_TICKET_CI else 0)
        with b:
            numero = st.text_input("Número de ticket", value=str(base.get("numero", "")), max_chars=80)
        with c:
            tecnico = base.get("tecnico", "")
            if EDITOR:
                opciones_tec = [t for t in sorted(TECNICOS) if TECNICOS[t].get("ci") == ci]
                if tecnico not in opciones_tec: opciones_tec.append(tecnico)
                tecnico = st.selectbox("Técnico", opciones_tec, index=opciones_tec.index(tecnico))
            else:
                st.text_input("Técnico", value=tecnico, disabled=True)
        st.markdown("**Máquinas por actividad y red**")
        anteriores = {(x.get("actividad"), x.get("red")): _seg_int(x.get("maquinas")) for x in grupo}
        valores = {}
        for actividad, etiqueta in (("Parches", "Parches"), ("AV", "Antivirus"), ("BCK", "Backups")):
            cols = st.columns(3)
            for col, red in zip(cols, REDES_TICKET_CI):
                with col:
                    valores[(actividad, red)] = st.number_input(f"{etiqueta} · {red}", min_value=0, step=1,
                        value=anteriores.get((actividad, red), 0), key=f"ci_ed_{grupo_id}_{actividad}_{red}")
        if base.get("maquinas_distintas") is None:
            st.caption("Máquinas distintas: sin determinar (registro de varias máquinas). Se conserva así para evitar un total incorrecto.")
            distintas = None
        else:
            distintas = st.number_input("Máquinas distintas en la actuación", min_value=1, step=1,
                value=max(1, _seg_int(base.get("maquinas_distintas") or max(anteriores.values(), default=1))))
        obs = st.text_area("Observaciones", value=str(base.get("observaciones", "")), max_chars=2000)
        guardar = st.form_submit_button("💾 Guardar actuación completa", type="primary")
    if guardar:
        elegidas = [(g,r,int(n)) for (g,r),n in valores.items() if n > 0]
        if not numero.strip() or not elegidas:
            st.error("Indica un ticket y al menos una actividad con máquinas.")
        elif distintas is not None and not max(n for _,_,n in elegidas) <= int(distintas) <= sum(n for _,_,n in elegidas):
            st.error("El total de máquinas distintas debe estar entre el mayor contador y la suma de los contadores.")
        else:
            otros = [x for x in TICKETS_CI if x.get("actuacion_id") != grupo_id]
            if any(x.get("ci") == ci and x.get("tipo") == tipo and str(x.get("numero", "")).strip().upper() == numero.strip().upper()
                   and x.get("fecha") == fecha.isoformat() and (x.get("actividad"), x.get("red")) in {(g,r) for g,r,_ in elegidas}
                   for x in otros):
                st.error("Ya existe otra actuación con el mismo ticket, fecha, actividad y red.")
            else:
                nuevo = copy.deepcopy(otros)
                for g,r,n in elegidas:
                    x = copy.deepcopy(base)
                    x.update({"id": __import__("uuid").uuid4().hex, "actuacion_id": grupo_id,
                              "fecha": fecha.isoformat(), "tipo": tipo, "numero": numero.strip(),
                              "actividad": g, "red": r, "maquinas": n, "maquinas_distintas": int(distintas) if distintas is not None else None,
                              "tecnico": tecnico, "observaciones": obs.strip(),
                              "modificado": datetime.now().isoformat(timespec="seconds"),
                              "modificado_por": st.session_state.get("usuario_actual", "")})
                    nuevo.append(x)
                if guardar_portal({RUTA_TICKETS_CI: nuevo}, f"Editar actuación completa · {ci} · {tipo} {numero.strip()}", modulo="Seguimiento CI"):
                    st.success("Actuación actualizada.")
                    st.rerun()
    st.divider()
    confirmar = st.checkbox("Confirmo que quiero eliminar toda esta actuación (todas sus actividades)", key="ci_borrar_grupo_confirmar")
    if st.button("🗑️ Eliminar actuación completa", disabled=not confirmar, key="ci_borrar_grupo"):
        nuevo = [copy.deepcopy(x) for x in TICKETS_CI if x.get("actuacion_id") != grupo_id]
        if guardar_portal({RUTA_TICKETS_CI: nuevo}, f"Eliminar actuación completa · {ci} · {base.get('numero', '')}", modulo="Seguimiento CI"):
            st.success("Actuación eliminada.")
            st.rerun()


def _ticket_ci_gestionar_registros(ci, anio, mes):
    st.markdown("#### ✏️ Editar o eliminar una actuación")
    st.caption("Cada línea corresponde a una actividad y red. Editar o eliminar recalcula automáticamente el calendario, los indicadores y los informes. Los registros históricos anteriores no se alteran.")
    visibles = [x for x in _ticket_ci_filas(ci, anio, mes) if _ticket_ci_puede_modificar(x)]
    if not visibles:
        st.info("No tienes actuaciones modificables en el periodo seleccionado.")
        return
    opciones = {str(i): x for i, x in enumerate(visibles)}
    elegido = st.selectbox("Selecciona la actuación", list(opciones),
        format_func=lambda k: (f'{opciones[k].get("fecha", "")} · {opciones[k].get("tipo", "")} '
                               f'{opciones[k].get("numero", "")} · {opciones[k].get("actividad", "")} / '
                               f'{opciones[k].get("red", "")} · {opciones[k].get("maquinas", 0)} máquinas '
                               f'· {opciones[k].get("tecnico", "")}'), key="tci_editar_seleccion")
    original = opciones[elegido]
    if original.get("actuacion_id"):
        _ci_editar_grupo(original, ci)
        return
    # Los registros creados por versiones anteriores pueden no tener id.
    posicion = next((idx for idx, x in enumerate(TICKETS_CI) if x is original), None)
    if posicion is None:
        posicion = next((idx for idx, x in enumerate(TICKETS_CI)
                         if x == original), None)
    if posicion is None:
        st.error("No se ha podido identificar el registro. Recarga la aplicación.")
        return
    with st.form("tci_form_editar"):
        c1, c2, c3 = st.columns(3)
        with c1:
            try:
                fecha_inicial = date.fromisoformat(str(original.get("fecha")))
            except (ValueError, TypeError):
                fecha_inicial = date.today()
            fecha_nueva = st.date_input("Fecha", value=fecha_inicial, key=f"tci_edit_fecha_{elegido}")
            tipo_nuevo = st.selectbox("Tipo", TIPOS_TICKET_CI,
                index=TIPOS_TICKET_CI.index(original.get("tipo")) if original.get("tipo") in TIPOS_TICKET_CI else 0)
        with c2:
            numero_nuevo = st.text_input("Número de ticket", value=str(original.get("numero", "")), max_chars=80)
            actividad_nueva = st.selectbox("Actividad", ACTIVIDADES_TICKET_CI,
                index=ACTIVIDADES_TICKET_CI.index(original.get("actividad")) if original.get("actividad") in ACTIVIDADES_TICKET_CI else 0)
        with c3:
            red_nueva = st.selectbox("Red", REDES_TICKET_CI,
                index=REDES_TICKET_CI.index(original.get("red")) if original.get("red") in REDES_TICKET_CI else 0)
            maquinas_nuevas = st.number_input("Máquinas intervenidas", min_value=1, step=1,
                value=max(1, _seg_int(original.get("maquinas"))))
        if EDITOR:
            tecnicos_ci = [t for t in sorted(TECNICOS) if TECNICOS[t].get("ci") == ci]
            anterior = str(original.get("tecnico", ""))
            if anterior and anterior not in tecnicos_ci:
                tecnicos_ci.append(anterior)
            tecnico_nuevo = st.selectbox("Técnico", tecnicos_ci or [anterior],
                index=(tecnicos_ci.index(anterior) if anterior in tecnicos_ci else 0))
        else:
            tecnico_nuevo = str(original.get("tecnico", ""))
            st.text_input("Técnico", value=tecnico_nuevo, disabled=True)
        observaciones_nuevas = st.text_area("Observaciones", value=str(original.get("observaciones", "")), max_chars=2000)
        guardar_edicion = st.form_submit_button("💾 Guardar cambios", type="primary")
    if guardar_edicion:
        if not _ticket_ci_puede_modificar(original):
            st.error("No tienes permiso para modificar esta actuación.")
        elif not numero_nuevo.strip():
            st.error("El número de ticket es obligatorio.")
        else:
            nuevo = copy.deepcopy(TICKETS_CI)
            nuevo[posicion].update({"fecha": fecha_nueva.isoformat(), "tipo": tipo_nuevo,
                "numero": numero_nuevo.strip(), "actividad": actividad_nueva,
                "red": red_nueva, "maquinas": int(maquinas_nuevas),
                "tecnico": tecnico_nuevo, "observaciones": observaciones_nuevas.strip(),
                "modificado": datetime.now().isoformat(timespec="seconds"),
                "modificado_por": st.session_state.get("usuario_actual", "")})
            if guardar_portal({RUTA_TICKETS_CI: nuevo},
                f'Editar actuación · {ci} · {original.get("tipo")} {original.get("numero")}',
                modulo="Seguimiento CI"):
                st.success("Actuación actualizada.")
                st.rerun()
    st.divider()
    st.markdown("**Eliminar actuación**")
    st.warning("Esta operación elimina únicamente la actuación seleccionada, no todas las actuaciones del mismo ticket.")
    confirmar = st.checkbox("Confirmo que quiero eliminar esta actuación", key="tci_confirmar_borrado")
    if st.button("🗑️ Eliminar actuación seleccionada", disabled=not confirmar, key="tci_borrar_registro"):
        if not _ticket_ci_puede_modificar(original):
            st.error("No tienes permiso para eliminar esta actuación.")
        else:
            nuevo = copy.deepcopy(TICKETS_CI)
            retirado = nuevo.pop(posicion)
            if guardar_portal({RUTA_TICKETS_CI: nuevo},
                f'Eliminar actuación · {ci} · {retirado.get("tipo")} {retirado.get("numero")} · {retirado.get("actividad")}/{retirado.get("red")}',
                modulo="Seguimiento CI"):
                st.success("Actuación eliminada.")
                st.rerun()


def render_tickets_ci(ci, anio, mes, permitidos):
    st.markdown("### Peticiones, incidencias y OT4IT")
    st.caption("Un registro es una actuación, aunque incluya varias actividades y redes. Se conservan los contadores por actividad y el histórico anterior.")
    filas = _ticket_ci_filas(ci, anio, mes)
    unicos = {(x.get("ci"), x.get("tipo"), str(x.get("numero", "")).strip().upper()) for x in filas}
    _ci_kpis(filas)
    if ci in permitidos:
        with st.expander("➕ Registrar actuación", expanded=True):
            modalidad = st.radio(
                "Tipo de registro",
                ["Una máquina", "Varias máquinas"],
                key="tci_modalidad", horizontal=True,
                help="Una máquina permite marcar varias actividades sobre el mismo equipo. Varias máquinas muestra el desglose por actividad y red.",
            )
            # Comprobación reactiva antes de abrir el formulario: no elimina ni sobrescribe registros.
            tipo = st.selectbox("Tipo de ticket", TIPOS_TICKET_CI, key="tci_tipo_previo")
            numero = st.text_input("Nº de petición / incidencia / OT4IT", max_chars=80,
                                   key="tci_numero_previo").strip()
            coincidencias_ticket = [x for x in _ticket_ci_filas(ci)
                if str(x.get("numero", "")).strip().casefold() == numero.casefold()
                and str(x.get("tipo", "")).strip() == tipo] if numero else []
            confirmar_ampliacion = True
            if coincidencias_ticket:
                st.warning(f"⚠️ El nº **{numero}** ya ha sido registrado como **{tipo}** en {ci}. "
                           "¿Estás seguro de que quieres ampliar datos sobre este registro? "
                           "Las actuaciones anteriores se conservarán.")
                confirmar_ampliacion = st.checkbox(
                    "Sí, quiero añadir una nueva actuación a este ticket sin modificar las anteriores",
                    key="tci_confirmar_ampliacion")
                st.caption(f"Actualmente existen {len({str(x.get('actuacion_id') or x.get('id') or i) for i, x in enumerate(coincidencias_ticket)})} actuaciones asociadas a este ticket.")
            with st.form("ticket_ci_unificado", clear_on_submit=False):
                a, c = st.columns([1, 2])
                with a:
                    fecha = st.date_input("Fecha de actuación", value=date.today(), key="tci_fecha_unica")
                with c:
                    tecnico_asociado = tecnico_usuario_actual()
                    if EDITOR:
                        opciones_tec = [t for t in sorted(TECNICOS) if TECNICOS[t].get("ci") == ci]
                        if tecnico_asociado and tecnico_asociado not in opciones_tec:
                            opciones_tec.append(tecnico_asociado)
                        tecnico = st.selectbox("Técnico", opciones_tec or [st.session_state.usuario_actual])
                    else:
                        tecnico = tecnico_asociado
                        st.text_input("Técnico", value=tecnico or "", disabled=True)
                valores = {}
                nombre_equipo = ""
                if modalidad == "Una máquina":
                    st.markdown("**Equipo sobre el que se interviene**")
                    cc = st.columns(2)
                    with cc[0]:
                        nombre_equipo = st.text_input("Nombre del equipo (opcional)", max_chars=120,
                                                      placeholder="Ej.: SSRSCPU02DCS06")
                    with cc[1]:
                        red_comun = st.selectbox("Red del equipo", REDES_TICKET_CI, key="tci_red_un_equipo")
                    actividades = st.multiselect("Actividades realizadas en esta máquina",
                                                 ["Parches", "Antivirus", "Backups"],
                                                 key="tci_actividades_un_equipo")
                    codigos = {"Parches": "Parches", "Antivirus": "AV", "Backups": "BCK"}
                    for actividad in actividades:
                        valores[(codigos[actividad], red_comun)] = 1
                    total_distintas = 1
                    st.caption("Se contabiliza una sola actuación y una sola máquina, aunque marques varias actividades.")
                else:
                    st.markdown("**Número de máquinas por actividad y red**")
                    st.caption("Introduce las cantidades por separado. No es necesario indicar nombres de equipos.")
                    for g, label in (("Parches", "Parches"), ("AV", "Antivirus"), ("BCK", "Backups")):
                        st.markdown(f"**{label}**")
                        cc = st.columns(3)
                        for col, red in zip(cc, REDES_TICKET_CI):
                            with col:
                                valores[(g, red)] = st.number_input(
                                    f"{label} · {red}", min_value=0, step=1, value=0,
                                    key=f"tci_unico_{g}_{red}")
                    total_distintas = None
                    st.caption("Las cantidades reflejan máquinas por actividad/red. Si un equipo aparece en varias actividades, no se suma como máquina única sin identificarlo.")
                obs = st.text_area("Observaciones de la actuación", max_chars=2000)
                st.caption("Si el ticket ya existe en otro día o actividad, se añadirá al mismo histórico. "
                           "Se bloquea una segunda actuación idéntica en fecha, actividad y red.")
                enviar = st.form_submit_button("Guardar actuación y actualizar seguimiento", type="primary", use_container_width=True)
            if enviar:
                numero = numero.strip()
                elegidas = [(g, red, int(n)) for (g, red), n in valores.items() if n > 0]
                if not numero:
                    st.error("Indica el número de ticket.")
                elif coincidencias_ticket and not confirmar_ampliacion:
                    st.warning("Para ampliar este ticket existente, confirma primero que quieres añadir una nueva actuación. No se ha guardado nada.")
                elif not tecnico:
                    st.error("No se ha identificado el técnico autorizado.")
                elif not elegidas:
                    st.error("Indica al menos una máquina en una actividad y red.")
                elif total_distintas is not None and (int(total_distintas) < max(n for _, _, n in elegidas) or int(total_distintas) > sum(n for _, _, n in elegidas)):
                    st.error("El total de máquinas distintas debe estar entre el mayor contador de una actividad/red y la suma de todos los contadores.")
                else:
                    existentes = [x for x in _ticket_ci_filas(ci) if
                        str(x.get("numero", "")).strip().upper() == numero.upper() and x.get("tipo") == tipo]
                    repetidas = [(g, red) for g, red, n in elegidas if any(
                        x.get("fecha") == fecha.isoformat() and x.get("actividad") == g and
                        x.get("red") == red for x in existentes)]
                    if repetidas:
                        st.warning("Ya existe una actuación para este ticket, fecha, actividad y red. "
                                   "Revisa Gestión de tickets para evitar duplicados; no se ha guardado.")
                        st.stop()
                    nuevo = list(TICKETS_CI)
                    id_actuacion = __import__("uuid").uuid4().hex
                    for actividad, red, maquinas in elegidas:
                        nuevo.append({
                            "actuacion_id": id_actuacion, "maquinas_distintas": total_distintas,
                            "modalidad_registro": modalidad, "nombre_equipo": nombre_equipo.strip(),
                            "id": __import__("uuid").uuid4().hex,
                            "fecha": fecha.isoformat(), "ci": ci, "tipo": tipo,
                            "numero": numero, "actividad": actividad, "red": red,
                            "maquinas": maquinas, "tecnico": tecnico,
                            "observaciones": obs.strip(),
                            "creado": datetime.now().isoformat(timespec="seconds"),
                            "registrado_por": st.session_state.usuario_actual,
                        })
                    if guardar_portal({RUTA_TICKETS_CI: nuevo},
                                     f"Seguimiento CI · {tipo} {numero} · {ci} · {len(elegidas)} actividades/redes",
                                     modulo="Seguimiento CI"):
                        st.rerun()
    else:
        st.info("Este complejo es de consulta para tu usuario.")
    if not filas:
        st.info("No hay actuaciones registradas en este CI y periodo.")
        return
    df = _ticket_ci_tabla(filas)
    st.dataframe(df, use_container_width=True, hide_index=True)
    st.download_button("⬇️ Exportar actuaciones a Excel",data=_ticket_ci_excel(df),
                       file_name=f"Tickets_CI_{ci}_{anio}_{mes:02d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",key="tci_excel")
    st.markdown("#### Desglose por actividad y red")
    resumen = df.pivot_table(index="Actividad",columns="Red",values="Máquinas",aggfunc="sum",fill_value=0)
    resumen = resumen.reindex(columns=list(REDES_TICKET_CI),fill_value=0)
    resumen["Total"] = resumen.sum(axis=1)
    st.dataframe(resumen, use_container_width=True)
    st.markdown("#### Histórico de un ticket")
    claves = sorted({f'{x.get("tipo", "")} | {x.get("numero", "")}' for x in filas})
    elegido = st.selectbox("Selecciona ticket", claves, key="tci_hist")
    t, n = elegido.split(" | ", 1)
    # Mostrar todo el histórico del ticket dentro del CI, no solo el mes elegido.
    historial = [x for x in _ticket_ci_filas(ci) if x.get("tipo") == t and str(x.get("numero", "")) == n]
    st.dataframe(_ticket_ci_tabla(historial), use_container_width=True, hide_index=True)
    st.caption(f"{_ci_resumen_actuaciones(historial)['actuaciones']} actuaciones registradas · {_ci_resumen_actuaciones(historial)['operaciones']} operaciones por actividad/red.")

def _ticket_ci_excel(df):
    salida = io.BytesIO()
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Actuaciones", index=False)
        ws = writer.sheets["Actuaciones"]
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for columna in ws.columns:
            letra = columna[0].column_letter
            maximo = max(len(str(c.value or "")) for c in columna)
            ws.column_dimensions[letra].width = min(max(13, maximo+2), 58)
    return salida.getvalue()

def _ci_ticket_clave(x):
    return (str(x.get("ci", "")), str(x.get("tipo", "")), str(x.get("numero", "")).strip().upper())


def _ci_desglose_tipos_global(anio, mes=None):
    """Tickets únicos y volumen de máquinas registradas por tipo y CI."""
    filas = _ticket_ci_filas(None, anio, mes)
    resultado = []
    for ci in CENTROS:
        for tipo in TIPOS_TICKET_CI:
            grupo = [x for x in filas if x.get("ci") == ci and x.get("tipo") == tipo]
            tickets = {_ci_ticket_clave(x) for x in grupo if str(x.get("numero", "")).strip()}
            maquinas = sum(_seg_int(x.get("maquinas")) for x in grupo)
            resultado.append({"CI": ci, "Tipo de ticket": tipo,
                              "Tickets únicos": len(tickets), "Máquinas gestionadas": maquinas})
    return pd.DataFrame(resultado)


def _ci_tickets_por_actividad(ci, anio, mes=None):
    """Número de tickets únicos que incluyen cada actividad, por tipo de ticket."""
    filas = _ticket_ci_filas(ci, anio, mes)
    grupos = (("Parches", "Parches"), ("AV", "Antivirus"), ("BCK", "Backup"))
    resultado = {}
    for codigo, etiqueta in grupos:
        subconjunto = [x for x in filas if x.get("actividad") == codigo]
        resultado[codigo] = {tipo: len({_ci_ticket_clave(x) for x in subconjunto
                                      if x.get("tipo") == tipo and str(x.get("numero", "")).strip()})
                             for tipo in TIPOS_TICKET_CI}
    # El total no es la suma de las filas: un ticket puede incluir varias actividades.
    resultado["TOTAL"] = {tipo: len({_ci_ticket_clave(x) for x in filas
                                     if x.get("tipo") == tipo and str(x.get("numero", "")).strip()})
                          for tipo in TIPOS_TICKET_CI}
    return resultado


def _ci_panel_operativo(ci, anio, mes):
    st.markdown("### 📊 Panel de control operativo")
    filas = _ticket_ci_filas(ci, anio, mes)
    grupos = {_ci_ticket_clave(x) for x in filas}
    _ci_kpis(filas)
    if not filas:
        st.info("Todavía no hay actuaciones registradas en este periodo.")
        return
    df = _ticket_ci_tabla(filas)
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("**Tickets por tipo (sin duplicar actuaciones)**")
        tipos = pd.DataFrame([{"Tipo": k[1], "Ticket": k[2]} for k in grupos])
        st.bar_chart(tipos.groupby("Tipo").size().rename("Tickets"))
    with c2:
        st.markdown("**Intervenciones por actividad**")
        st.bar_chart(df.groupby("Actividad")["Máquinas"].sum())
    st.markdown("**Actividad por red y tipo de intervención**")
    st.dataframe(df.groupby(["Actividad", "Red"], as_index=False).agg(
        Actuaciones=("Máquinas", "size"), Intervenciones=("Máquinas", "sum")),
        use_container_width=True, hide_index=True)
    st.caption("Las operaciones por actividad pueden superar el número de máquinas distintas. El histórico anterior se conserva en el calendario.")


def _ci_gestion_tickets(ci, anio, mes):
    st.markdown("### 📋 Gestión de tickets")
    st.caption("Búsqueda por número, tipo, técnico u observaciones. Puedes consultar actuaciones de otros meses del mismo CI.")
    consulta = st.text_input("🔎 Buscar ticket o actuación", placeholder="Ej.: RITM000001, Acronis, servidor...", key="ci_busqueda_tickets").strip().casefold()
    tipo = st.selectbox("Tipo de ticket", ["Todos", *TIPOS_TICKET_CI], key="ci_filtro_tipo")
    solo_mes = st.checkbox("Limitar al mes seleccionado", value=False, key="ci_busqueda_mes")
    filas = _ticket_ci_filas(ci, anio if solo_mes else None, mes if solo_mes else None)
    if tipo != "Todos":
        filas = [x for x in filas if x.get("tipo") == tipo]
    if consulta:
        filas = [x for x in filas if consulta in " ".join(str(x.get(k, "")) for k in
                 ("numero", "tipo", "tecnico", "observaciones", "actividad", "red", "ci")).casefold()]
    st.caption(f"{_ci_resumen_actuaciones(filas)['actuaciones']} actuaciones encontradas · {len({_ci_ticket_clave(x) for x in filas})} tickets diferentes")
    if filas:
        st.dataframe(_ticket_ci_tabla(filas), use_container_width=True, hide_index=True)
        st.download_button("⬇️ Exportar resultados a Excel", _ticket_ci_excel(_ticket_ci_tabla(filas)),
                           file_name=f"Busqueda_tickets_{ci}.xlsx", key="ci_export_busqueda")
        claves = sorted({_ci_ticket_clave(x) for x in filas})
        clave = st.selectbox("Ver histórico completo de un ticket", claves,
                             format_func=lambda x: f"{x[1]} · {x[2]}", key="ci_ticket_historial")
        historial = [x for x in _ticket_ci_filas(ci) if _ci_ticket_clave(x) == clave]
        st.dataframe(_ticket_ci_tabla(historial), use_container_width=True, hide_index=True)
    else:
        st.info("No hay resultados para esos filtros.")
    st.divider()
    with st.expander("✏️ Editar o eliminar actuaciones del periodo seleccionado", expanded=False):
        _ticket_ci_gestionar_registros(ci, anio, mes)
    with st.expander("🕓 Registro de modificaciones y eliminaciones", expanded=False):
        if not EDITOR:
            st.caption("Se muestran las acciones de tu usuario. Coordinación puede consultar la auditoría completa.")
        acciones = [x for x in AUDITORIA if isinstance(x, dict) and
                    "actuaci" in str(x.get("accion", "")).casefold() and
                    (EDITOR or str(x.get("usuario", "")) == str(st.session_state.get("usuario_actual", "")))]
        if acciones:
            st.dataframe(pd.DataFrame(acciones[-200:][::-1]), use_container_width=True, hide_index=True)
        else:
            st.info("Sin modificaciones registradas en auditoría.")


def _ci_informe_mensual_excel(ci, anio, mes):
    filas = _ticket_ci_filas(ci, anio, mes)
    datos, dias = seg_totales_diarios(ci, anio, mes)
    redes = seg_totales_redes(ci, anio, mes)
    resumen = pd.DataFrame([{"CI": ci, "Mes": MESES[mes], "Año": anio,
        "Actividad": label, "RS": redes[g]["RS"], "RC": redes[g]["RC"],
        "RCorp": redes[g]["RCorp"], "Intervenciones": datos[g]}
        for g, label in (("Parches", "Parches"), ("AV", "Antivirus"), ("BCK", "Backups"))])
    tickets = _ticket_ci_tabla(filas)
    resumen_tickets = pd.DataFrame([{"CI": ci, "Periodo": f"{mes:02d}/{anio}",
        "Tickets distintos": len({_ci_ticket_clave(x) for x in filas}),
        "Actuaciones": _ci_resumen_actuaciones(filas)["actuaciones"], "Máquinas distintas (conocidas)": _ci_resumen_actuaciones(filas)["maquinas"], "Actuaciones sin dato de máquinas": _ci_resumen_actuaciones(filas)["sin_dato"], "Operaciones por actividad": _ci_resumen_actuaciones(filas)["operaciones"]}])
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="openpyxl") as writer:
        resumen.to_excel(writer, sheet_name="Actividad", index=False)
        resumen_tickets.to_excel(writer, sheet_name="Indicadores", index=False)
        tickets.to_excel(writer, sheet_name="Detalle tickets", index=False)
        for sheet in writer.sheets.values():
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            for column in sheet.columns:
                letter = column[0].column_letter
                sheet.column_dimensions[letter].width = min(55, max(13, max(len(str(c.value or "")) for c in column) + 2))
    return out.getvalue()


def render_seguimiento_ci():
    permitidos=centros_seguimiento_permitidos(); opciones=CENTROS if EDITOR else permitidos
    if not opciones:
        st.warning("Tu usuario no está vinculado a un técnico/CI. Configura el campo tecnico en Secrets para habilitar el registro."); return
    st.markdown('<div class="ops-hero"><div class="k">Producción · mantenimiento · cumplimiento</div><div class="t">Seguimiento operativo CI</div><div class="n">Control diario de Parches, Antivirus y Backup con trazabilidad por RS, RC y RCorp.</div></div>',unsafe_allow_html=True)
    c1,c2,c3=st.columns([1.35,1,1]); ci_default=centro if centro in opciones else opciones[0]
    with c1: ci=st.selectbox("Complejo Industrial",opciones,index=opciones.index(ci_default),key="seg_ci")
    with c2: mes=st.selectbox("Mes",range(1,13),index=date.today().month-1,format_func=lambda x:MESES[x],key="seg_mes")
    anos=seg_anios_disponibles()
    with c3: anio=st.selectbox("Ejercicio",anos,index=anos.index(dd_anio) if dd_anio in anos else 0,key="seg_anio")
    st.caption("Selecciona un área de trabajo. El registro y la información histórica se conservan.")
    tab_panel,tab_tickets,tab_gestion,tab_informes=st.tabs([
        "📊 Resumen operativo", "➕ Registrar actuación", "📋 Gestión de tickets", "📄 Informes"])
    with tab_panel:
        diarios,dias=seg_totales_diarios(ci,anio,mes); total=sum(diarios.values())
        st.markdown(f'<div class="section-eyebrow">RESUMEN · {MESES[mes].upper()} {anio} · {escape(ci).upper()}</div>',unsafe_allow_html=True)
        ks=st.columns(4)
        clases=["total","p","av","b"]
        for col,clase,label,val,sub in zip(ks,clases,["Intervenciones","Parches","Antivirus","Backup"],[total,diarios["Parches"],diarios["AV"],diarios["BCK"]],[f"{dias} días con actividad","Sistemas parcheados","Actuaciones AV","Copias / BCK"]):
            with col: st.markdown(f'<div class="seg-kpi {clase}"><div class="label">{label}</div><div class="value">{val}</div><div class="sub">{sub}</div></div>',unsafe_allow_html=True)
        redes=seg_totales_redes(ci,anio,mes); cols=st.columns(3)
        for col,red in zip(cols,("RS","RC","RCorp")):
            with col: st.markdown(f'<div class="seg-card"><div class="seg-title">{red}</div><div class="seg-row"><span>Parches</span><b>{redes["Parches"][red]}</b></div><div class="seg-row"><span>Antivirus</span><b>{redes["AV"][red]}</b></div><div class="seg-row"><span>Backup</span><b>{redes["BCK"][red]}</b></div><div class="seg-row total"><span>Total</span><b>{seg_total_red(redes,red)}</b></div></div>',unsafe_allow_html=True)
        _ci_panel_operativo(ci, anio, mes)
    with tab_tickets:
        render_tickets_ci(ci, anio, mes, permitidos)
    with tab_gestion:
        _ci_gestion_tickets(ci, anio, mes)
    with tab_panel:
        with st.expander("📅 Calendario operativo · consultar actividad por día", expanded=False):
            heads=st.columns(7)
            for c,w in zip(heads,["L","M","X","J","V","S","D"]): c.markdown(f'<div class="seg-week">{w}</div>',unsafe_allow_html=True)
            first=date(anio,mes,1); cells=[None]*first.weekday()+[date(anio,mes,d) for d in range(1,calendar.monthrange(anio,mes)[1]+1)]
            while len(cells)%7: cells.append(None)
            for i in range(0,len(cells),7):
                cols=st.columns(7,gap="small")
                for col,f in zip(cols,cells[i:i+7]):
                    with col:
                        if not f: st.markdown('<div style="height:100px"></div>',unsafe_allow_html=True); continue
                        rr=seg_registro(ci,f); p=rr["totales"]["Parches"]; av=rr["totales"]["AV"]; b=rr["totales"]["BCK"]; n=p+av+b; badge='<span class="seg-origin">Excel</span>' if rr["historico_excel"] and n else ''
                        st.markdown(f'<div class="seg-day {"active" if n else ""}"><div class="seg-num">{f.day}</div>{badge}<div class="seg-values">P <b>{p}</b> · AV <b>{av}</b> · B <b>{b}</b></div><div class="seg-total">Total {n}</div></div>',unsafe_allow_html=True)
            st.caption("Excel = dato histórico importado. El reparto RS/RC/RCorp de ese histórico está disponible a nivel mensual.")
    with tab_panel:
        st.markdown("### Actividad operativa y tickets · visión conjunta")
        st.caption("Las nuevas actuaciones se incorporan automáticamente a los totales del calendario. Los tickets se muestran aparte para conocer su trazabilidad; no se suman de nuevo.")
        _render_resumen_tickets_ci(ci, anio, mes)
        st.markdown('<div class="section-eyebrow">DISTRIBUCIÓN POR RED · REGISTRO DIARIO</div>',unsafe_allow_html=True)
        st.caption("Porcentaje de actividad de cada grupo repartido entre RS, RC y RCorp para el periodo seleccionado.")
        acols=st.columns(3)
        chart_colors={"RS":"#0d5869","RC":"#4a7894","RCorp":"#9bb7c5"}
        for col,(g,label) in zip(acols,[("Parches","Parches"),("AV","Antivirus"),("BCK","Backup")]):
            vals={r:redes[g][r] for r in ("RS","RC","RCorp")}; tot=sum(vals.values())
            pct={r:(vals[r]*100/tot if tot else 0) for r in vals}
            a=pct["RS"]; b=a+pct["RC"]
            grad=f'conic-gradient({chart_colors["RS"]} 0 {a:.2f}%, {chart_colors["RC"]} {a:.2f}% {b:.2f}%, {chart_colors["RCorp"]} {b:.2f}% 100%)' if tot else '#edf2f4'
            legend=''.join([f'<div><span class="seg-dot2" style="background:{chart_colors[r]}"></span>{r}: <b>{vals[r]}</b> · {pct[r]:.1f}%</div>' for r in ("RS","RC","RCorp")])
            with col: st.markdown(f'<div class="seg-analysis"><div class="seg-analysis-title">{label}</div><div class="seg-analysis-sub">{MESES[mes]} {anio} · {ci}</div><div class="seg-donut-wrap"><div class="seg-donut" style="background:{grad}"><div class="seg-donut-center">{tot}</div></div><div class="seg-legend">{legend}</div></div></div>',unsafe_allow_html=True)
    with tab_informes:
        informe_ci_tab, informe_global_tab = st.tabs(["📄 Informe del CI", "🌐 Informe global"] )
        with informe_ci_tab:
            st.markdown("### Informe operativo del CI")
            st.caption("Incluye el histórico anterior y las nuevas actuaciones del registro único, además del detalle de tickets.")
            modo=st.radio("Periodo del informe",["Mes seleccionado","Año completo"],horizontal=True,key="seg_inf_ci"); imes=mes if modo=="Mes seleccionado" else None
            dsum,dias_i=seg_totales_diarios(ci,anio,imes); rsum=seg_totales_redes(ci,anio,imes)
            st.markdown("#### Actividad total · histórico y registro único")
            df=pd.DataFrame([{"Grupo":"Parches",**rsum["Parches"],"Total actividad":dsum["Parches"]},{"Grupo":"Antivirus",**rsum["AV"],"Total actividad":dsum["AV"]},{"Grupo":"Backup",**rsum["BCK"],"Total actividad":dsum["BCK"]}]); st.dataframe(df,use_container_width=True,hide_index=True)
            st.caption("Histórico Excel 2026: el reparto por red es mensual; el total de actividad procede del calendario diario.")
            st.markdown("#### Tickets y actuaciones · periodo del informe")
            _render_resumen_tickets_ci(ci, anio, imes)
            _filas_inf = _ticket_ci_filas(ci, anio, imes)
            if _filas_inf:
                st.download_button("⬇️ Descargar tickets del CI en Excel", _ticket_ci_excel(_ticket_ci_tabla(_filas_inf)),
                    file_name=f"Tickets_CI_{ci}_{anio}_{imes or 'anual'}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="tci_excel_informe_ci")
            st.markdown("#### Informe mensual consolidado · Excel")
            st.download_button("📥 Generar informe mensual automático del CI (Excel)",
                _ci_informe_mensual_excel(ci, anio, mes),
                file_name=f"Informe_Mensual_{ci}_{anio}_{mes:02d}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="ci_informe_mensual_auto", use_container_width=True)
            st.markdown("#### Informe HTML del seguimiento operativo")
            html=html_seguimiento(ci,anio,imes); suf=f"{anio}_{mes:02d}" if imes else str(anio)
            st.download_button("⬇️ Descargar informe HTML",html.encode("utf-8"),file_name=f"Seguimiento_CI_{ci}_{suf}.html",mime="text/html",type="primary",use_container_width=True)
        with informe_global_tab:
            st.markdown("### Consolidado de todos los complejos")
            st.markdown('<div class="section-eyebrow">INFORME CONSOLIDADO · TODOS LOS CI</div>',unsafe_allow_html=True)
            modo_g=st.radio("Periodo global",["Mes seleccionado","Año completo"],horizontal=True,key="seg_inf_global"); gmes=mes if modo_g=="Mes seleccionado" else None
            resumen=[]
            for cix in CENTROS:
                gd,gdays=seg_totales_diarios(cix,anio,gmes); resumen.append((cix,gdays,gd,sum(gd.values())))
            gtotal=sum(x[3] for x in resumen); gp=sum(x[2]["Parches"] for x in resumen); gav=sum(x[2]["AV"] for x in resumen); gb=sum(x[2]["BCK"] for x in resumen)
            kk=st.columns(4)
            for col,clase,label,val in zip(kk,["total","p","av","b"],["Total todos los CI","Parches","Antivirus","Backup"],[gtotal,gp,gav,gb]):
                with col: st.markdown(f'<div class="seg-kpi {clase}"><div class="label">{label}</div><div class="value">{val}</div><div class="sub">{MESES[gmes] if gmes else "Año completo"} · {anio}</div></div>',unsafe_allow_html=True)
            gc=st.columns(3)
            for i,(cix,gdays,gd,gt) in enumerate(resumen):
                with gc[i%3]: st.markdown(f'<div class="global-ci"><div class="name">{cix}</div><div class="big">{gt}</div><div class="mini">{gdays} días con actividad · P {gd["Parches"]} · AV {gd["AV"]} · B {gd["BCK"]}</div></div>',unsafe_allow_html=True)
            st.markdown("#### Actividad por tipo de ticket")
            st.caption("Cada ticket se cuenta una vez por CI, tipo y número; las máquinas se suman por actividad y red, pudiendo repetirse entre actividades.")
            desglose_tipos = _ci_desglose_tipos_global(anio, gmes)
            tabla_tipos = desglose_tipos.groupby("Tipo de ticket", as_index=False, sort=False)[["Tickets únicos", "Máquinas gestionadas"]].sum()
            tabla_tipos = pd.concat([tabla_tipos, pd.DataFrame([{
                "Tipo de ticket": "TOTAL", "Tickets únicos": int(tabla_tipos["Tickets únicos"].sum()),
                "Máquinas gestionadas": int(tabla_tipos["Máquinas gestionadas"].sum())}])], ignore_index=True)
            st.dataframe(tabla_tipos, hide_index=True, use_container_width=True)
            st.markdown("**Comparativa por Complejo Industrial y tipo de ticket**")
            st.dataframe(desglose_tipos, hide_index=True, use_container_width=True)
            st.markdown("#### Tickets y actuaciones · todos los CI")
            _render_resumen_tickets_ci(None, anio, gmes)
            _filas_global = _ticket_ci_filas(None, anio, gmes)
            if _filas_global:
                _df_global = _ticket_ci_tabla(_filas_global)
                st.markdown("**Distribución de actuaciones por complejo**")
                st.dataframe(_df_global.groupby(["CI","Tipo","Actividad"],as_index=False).agg(
                    Actuaciones=("Máquinas","size"), Intervenciones=("Máquinas","sum")),
                    use_container_width=True,hide_index=True)
                st.download_button("⬇️ Descargar tickets globales en Excel",_ticket_ci_excel(_df_global),
                    file_name=f"Tickets_Todos_CI_{anio}_{gmes or 'anual'}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",key="tci_excel_global")
            st.markdown("#### Informes mensuales automáticos · todos los CI")
            st.caption("Genera un libro Excel con una hoja de resumen y el detalle de tickets por complejo.")
            if gmes is not None:
                salida = io.BytesIO()
                with pd.ExcelWriter(salida, engine="openpyxl") as writer:
                    datos_global = []
                    for cix in CENTROS:
                        d, _ = seg_totales_diarios(cix, anio, gmes)
                        fx = _ticket_ci_filas(cix, anio, gmes)
                        datos_global.append({"CI": cix, "Parches": d["Parches"], "Antivirus": d["AV"],
                            "Backups": d["BCK"], "Tickets distintos": len({_ci_ticket_clave(x) for x in fx}),
                            "Actuaciones": len(fx), "Intervenciones de tickets": sum(_seg_int(x.get("maquinas")) for x in fx)})
                    pd.DataFrame(datos_global).to_excel(writer, sheet_name="Resumen CI", index=False)
                    tabla_tipos.to_excel(writer, sheet_name="Tickets y máquinas", index=False)
                    desglose_tipos.to_excel(writer, sheet_name="Tipos por CI", index=False)
                    pd.DataFrame(_ticket_ci_tabla(_ticket_ci_filas(None, anio, gmes))).to_excel(
                        writer, sheet_name="Detalle tickets", index=False)
                st.download_button("📥 Generar informe mensual global (Excel)", salida.getvalue(),
                    file_name=f"Informe_Global_CI_{anio}_{gmes:02d}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key="ci_global_mensual_auto", use_container_width=True)
            else:
                st.info("Selecciona 'Mes seleccionado' para generar el informe mensual automático.")
            st.markdown("#### Informe HTML del seguimiento operativo")
            ghtml=html_seguimiento_global(anio,gmes); gsuf=f"{anio}_{gmes:02d}" if gmes else str(anio)
            st.download_button("⬇️ Descargar informe global HTML",ghtml.encode("utf-8"),file_name=f"Seguimiento_CI_TODOS_{gsuf}.html",mime="text/html",type="primary",use_container_width=True)

def html_seguimiento_global(anio, mes=None):
    periodo=f"{MESES[mes]} {anio}" if mes else f"Año {anio}"
    filas=[]; total_global=0
    for ci in CENTROS:
        d,dias=seg_totales_diarios(ci,anio,mes); r=seg_totales_redes(ci,anio,mes); total=sum(d.values()); total_global+=total
        filas.append((ci,dias,d,r,total))
    css="""body{font-family:Arial,sans-serif;color:#102a3a;margin:28px;background:#f5f8fa}.hero{background:#0d5869;color:white;padding:26px 30px;border-radius:15px}.hero small{opacity:.8;font-weight:700;letter-spacing:.08em}.kpis{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin:18px 0}.k{background:white;border:1px solid #dbe4ea;border-radius:12px;padding:16px}.n{font-size:28px;font-weight:800}.muted{color:#718692;font-size:12px}.cis{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}.ci{background:#fff;border:1px solid #dbe4ea;border-radius:12px;padding:14px}.ci h3{margin:0;color:#0d5869}.big{font-size:24px;font-weight:800;margin:6px 0}table{width:100%;border-collapse:collapse;background:white;margin:12px 0 25px}th,td{border:1px solid #dbe4ea;padding:8px;text-align:center}th{background:#edf4f7}.section{page-break-inside:avoid;margin-top:25px}.donuts{display:grid;grid-template-columns:repeat(3,1fr);gap:12px}.dc{background:white;border:1px solid #dbe4ea;border-radius:12px;padding:14px}.bar{height:12px;border-radius:8px;overflow:hidden;display:flex;margin:10px 0}.rs{background:#0d5869}.rc{background:#4a7894}.corp{background:#9bb7c5}"""
    gp=sum(x[2]["Parches"] for x in filas); ga=sum(x[2]["AV"] for x in filas); gb=sum(x[2]["BCK"] for x in filas)
    out=[f'<!doctype html><html><head><meta charset="utf-8"><title>Informe global Seguimiento CI {periodo}</title><style>{css}</style></head><body>',f'<div class="hero"><small>GESTIÓN TÉCNICOS CI · REPSOL</small><h1>Informe global de seguimiento operativo</h1><div>{periodo} · Todos los Complejos Industriales</div></div>',f'<div class="kpis"><div class="k"><div class="muted">TOTAL MÁQUINAS</div><div class="n">{total_global}</div></div><div class="k"><div class="muted">PARCHES</div><div class="n">{gp}</div></div><div class="k"><div class="muted">ANTIVIRUS</div><div class="n">{ga}</div></div><div class="k"><div class="muted">BACKUP</div><div class="n">{gb}</div></div></div><h2>Resumen por Complejo Industrial</h2><div class="cis">']
    for ci,dias,d,r,total in filas: out.append(f'<div class="ci"><h3>{escape(ci)}</h3><div class="big">{total}</div><div class="muted">{dias} días con actividad</div><p>P {d["Parches"]} · AV {d["AV"]} · B {d["BCK"]}</p></div>')
    out.append('</div><h2>Comparativa</h2><table><tr><th>CI</th><th>Parches</th><th>Antivirus</th><th>Backup</th><th>Total</th></tr>')
    for ci,dias,d,r,total in filas: out.append(f'<tr><td>{escape(ci)}</td><td>{d["Parches"]}</td><td>{d["AV"]}</td><td>{d["BCK"]}</td><td><b>{total}</b></td></tr>')
    out.append(f'<tr><th>TOTAL</th><th>{gp}</th><th>{ga}</th><th>{gb}</th><th>{total_global}</th></tr></table>')
    detalle = _ci_desglose_tipos_global(anio, mes)
    out.append('<h2>Tickets y máquinas gestionadas por tipo</h2><table><tr><th>Tipo</th><th>Tickets únicos</th><th>Máquinas gestionadas*</th></tr>')
    for tipo in TIPOS_TICKET_CI:
        dt = detalle[detalle["Tipo de ticket"] == tipo]
        out.append(f'<tr><td>{escape(tipo)}</td><td>{int(dt["Tickets únicos"].sum())}</td><td>{int(dt["Máquinas gestionadas"].sum())}</td></tr>')
    out.append(f'<tr><th>TOTAL</th><th>{int(detalle["Tickets únicos"].sum())}</th><th>{int(detalle["Máquinas gestionadas"].sum())}</th></tr></table>')
    out.append('<h2>Comparativa por CI y tipo de ticket</h2><table><tr><th>CI</th><th>Tipo</th><th>Tickets únicos</th><th>Máquinas gestionadas*</th></tr>')
    for registro in detalle.to_dict("records"):
        out.append(f'<tr><td>{escape(str(registro["CI"]))}</td><td>{escape(str(registro["Tipo de ticket"]))}</td><td>{registro["Tickets únicos"]}</td><td>{registro["Máquinas gestionadas"]}</td></tr>')
    out.append('</table><p class="muted">Los tickets se cuentan por CI, tipo y número. Las máquinas gestionadas son la suma de cantidades registradas por actividad y red; si una misma máquina recibió varias actividades, puede aparecer más de una vez. Solo se consideran registros de tickets disponibles en el periodo.</p>')
    for ci,dias,d,r,total in filas:
        out.append(f'<div class="section"><h2>{escape(ci)}</h2><p class="muted">{periodo} · {dias} días con actividad · Total {total}</p><table><tr><th>Grupo</th><th>RS</th><th>RC</th><th>RCorp</th><th>Actividad</th><th>PET</th><th>INC</th><th>OT4IT</th></tr>')
        tickets_actividad = _ci_tickets_por_actividad(ci, anio, mes)
        for g,label in [("Parches","Parches"),("AV","Antivirus"),("BCK","Backup")]:
            conteos = tickets_actividad[g]
            out.append(f'<tr><td>{label}</td><td>{r[g]["RS"]}</td><td>{r[g]["RC"]}</td><td>{r[g]["RCorp"]}</td><td><b>{d[g]}</b></td><td>{conteos["Petición Interna TI"]}</td><td>{conteos["Incidencia"]}</td><td>{conteos["OT4IT"]}</td></tr>')
        out.append('<tr><th>TOTAL</th>' + ''.join(f'<th>{sum(r[g][red] for g in ("Parches", "AV", "BCK"))}</th>' for red in ("RS", "RC", "RCorp")) + f'<th>{total}</th>' + ''.join(f'<th>{tickets_actividad["TOTAL"][tipo]}</th>' for tipo in TIPOS_TICKET_CI) + '</tr>')
        out.append('</table><p class="muted">PET, INC y OT4IT: número de tickets únicos con trabajo en cada actividad. Un mismo ticket puede aparecer en varias filas, pero solo una vez en el TOTAL.</p>')
        # Desglose de tickets y actuaciones del CI, junto a su actividad por redes.
        detalle_ci = detalle[detalle["CI"] == ci]
        out.append('<h3>Tickets y máquinas gestionadas por tipo</h3>')
        out.append('<table><tr><th>Tipo de ticket</th><th>Tickets únicos</th><th>Máquinas gestionadas*</th></tr>')
        for tipo in TIPOS_TICKET_CI:
            coincidencias = detalle_ci[detalle_ci["Tipo de ticket"] == tipo]
            nt = int(coincidencias["Tickets únicos"].sum())
            na = int(coincidencias["Máquinas gestionadas"].sum())
            out.append(f'<tr><td>{escape(tipo)}</td><td>{nt}</td><td>{na}</td></tr>')
        out.append(f'<tr><th>TOTAL</th><th>{int(detalle_ci["Tickets únicos"].sum())}</th><th>{int(detalle_ci["Máquinas gestionadas"].sum())}</th></tr></table>')
        out.append('<p class="muted">*Suma de máquinas registradas por actividad y red. Un mismo equipo puede contabilizarse varias veces si se le realizaron distintos trabajos.</p>')
        out.append('<div class="donuts">')
        for g,label in [("Parches","Parches"),("AV","Antivirus"),("BCK","Backup")]:
            tv=sum(r[g].values()); prs=[(r[g][x]*100/tv if tv else 0) for x in ("RS","RC","RCorp")]
            out.append(f'<div class="dc"><b>{label}</b><div class="bar"><span class="rs" style="width:{prs[0]:.2f}%"></span><span class="rc" style="width:{prs[1]:.2f}%"></span><span class="corp" style="width:{prs[2]:.2f}%"></span></div><div class="muted">RS {prs[0]:.1f}% · RC {prs[1]:.1f}% · RCorp {prs[2]:.1f}%</div></div>')
        out.append('</div></div>')
    out.append(f'<p class="muted">Generado {datetime.now():%d/%m/%Y %H:%M} · Gestión Técnicos CI · REPSOL</p></body></html>')
    return ''.join(out)


def html_resumen_coordinacion(tipo="semanal", referencia=None):
    ref = referencia or date.today()
    if tipo == "semanal":
        inicio = ref - timedelta(days=ref.weekday())
        fin = inicio + timedelta(days=6)
        periodo = f"{inicio:%d/%m/%Y} – {fin:%d/%m/%Y}"
        fechas = [inicio + timedelta(days=i) for i in range(7)]
    else:
        inicio = date(ref.year, ref.month, 1)
        fin = date(ref.year, ref.month, calendar.monthrange(ref.year, ref.month)[1])
        periodo = f"{MESES[ref.month]} {ref.year}"
        fechas = [inicio + timedelta(days=i) for i in range((fin-inicio).days+1)]

    visibles = [t for t,d in TECNICOS.items() if d.get('activo', True)]
    guards=[]
    for g in REGISTROS_GUARDIAS:
        gi=_parse_fecha_iso(g.get('inicio')); gf=_parse_fecha_iso(g.get('fin'))
        if gi and gf and gi<=fin and gf>=inicio: guards.append(g)
    prl=avisos_prl_actuales()

    seg=[]
    for ci in CENTROS:
        acc={"Parches":0,"AV":0,"BCK":0}; dias=0
        for f in fechas:
            rr=seg_registro(ci,f); tv=sum(rr["totales"].values())
            if tv: dias+=1
            for g in acc: acc[g]+=rr["totales"][g]
        seg.append((ci,dias,acc,sum(acc.values())))
    total_seg=sum(x[3] for x in seg)
    marcas=sum(1 for f in fechas for t in visibles if tipo_registro(valor_registro(t,f)))

    css="""body{font-family:Segoe UI,Arial,sans-serif;background:#f4f6f9;color:#18313e;margin:0;padding:28px}main{max-width:1500px;margin:auto;background:white;padding:30px;border-radius:14px}.hero{background:#0d5869;color:#fff;border-radius:15px;padding:25px 29px}.hero small{opacity:.78;font-weight:700;letter-spacing:.09em}.hero h1{margin:7px 0 5px;font-size:28px}.muted{color:#647b88;font-size:12px}.metrics{display:flex;gap:12px;flex-wrap:wrap;margin:20px 0}.metric{flex:1;min-width:150px;background:#edf6f8;border-top:4px solid #07566a;border-radius:10px;padding:15px}.metric strong{display:block;font-size:27px;margin-top:5px}.warn{background:#fff7e6;border-color:#b45309}.danger{background:#fef2f2;border-color:#b91c1c}h2{font-size:19px;margin-top:30px;border-bottom:2px solid #e2e8f0;padding-bottom:9px}.grid-wrap{overflow-x:auto}.grid{border-collapse:collapse;width:100%;white-space:nowrap;font-size:9px}.grid th{background:#123b49;color:white;padding:7px 4px;text-align:center}.grid td{border:1px solid #e2e8f0;padding:6px 4px;text-align:center;min-width:27px}.grid .name{text-align:left;min-width:155px;font-size:10px;font-weight:600}.subtle{font-size:9px;color:#607985;font-weight:400}.weekend{background:#e6e6e6!important;color:#667}.empty{background:#fff}.legend{margin:10px 0}.legend span{display:inline-block;padding:5px 8px;margin:3px;border-radius:5px;font-size:10px}.segcell{line-height:1.45;min-width:38px!important}.segcell b{display:block;color:#0d5869}.segzero{color:#a4b0b7}.cards{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}.card{border:1px solid #dbe4ea;border-radius:11px;padding:13px;background:#fff}.card h3{margin:0 0 8px;color:#0d5869}.big{font-size:24px;font-weight:800}.pills span{display:inline-block;background:#edf4f7;border-radius:20px;padding:4px 8px;margin:3px 2px;font-size:10px}table.data{border-collapse:collapse;width:100%;font-size:11px}.data th{background:#123b49;color:#fff;text-align:left;padding:8px}.data td{border-bottom:1px solid #e2e8f0;padding:8px}.data tr:nth-child(even){background:#f8fafc}.notice{padding:12px;border-left:4px solid #b45309;background:#fffbeb;border-radius:5px}.ok{padding:12px;background:#f0f7f4;border-radius:7px}.guardbar{background:#e5f3f5;color:#0d5869;font-weight:700;border-radius:5px;padding:4px 6px}footer{margin-top:30px;border-top:1px solid #ddd;padding-top:12px;font-size:11px;color:#647b88}@page{size:A4 landscape;margin:8mm}@media print{body{padding:0;background:white}main{padding:0;max-width:none}.hero,.metric,.grid th,.grid td,.legend span{-webkit-print-color-adjust:exact;print-color-adjust:exact}.grid-wrap{overflow:visible}.grid{font-size:7px}.grid td,.grid th{padding:3px 2px}.grid .name{min-width:105px}.cards{grid-template-columns:repeat(5,1fr)}h2{break-after:avoid}.card,tr{break-inside:avoid}}"""

    out=[f'<!doctype html><html lang="es"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Resumen coordinación · {escape(periodo)}</title><style>{css}</style></head><body><main>',
         f'<div class="hero"><small>INDRA · INFRAESTRUCTURAS Y SISTEMAS · CI</small><h1>Resumen de coordinación</h1><div>{escape(periodo)} · Todos los Complejos Industriales</div><div class="muted" style="color:#d5e4e8;margin-top:7px">Emitido el {datetime.now():%d/%m/%Y %H:%M}</div></div>',
         f'<div class="metrics"><div class="metric">Actividad CI<strong>{total_seg}</strong></div><div class="metric">Marcas planificación<strong>{marcas}</strong></div><div class="metric">Guardias del periodo<strong>{len(guards)}</strong></div><div class="metric {"warn" if prl else ""}">PRL en atención<strong>{len(prl)}</strong></div></div>',
         '<h2>1. Cuadrante de planificación</h2><div class="grid-wrap"><table class="grid"><thead><tr><th class="name">Técnico / centro</th>']
    dias_sem=['L','M','X','J','V','S','D']
    for f in fechas: out.append(f'<th>{f.day}<br>{dias_sem[f.weekday()]}</th>')
    out.append('</tr></thead><tbody>')
    for t in visibles:
        ci=TECNICOS.get(t,{}).get('ci',''); out.append(f'<tr><td class="name">{escape(t)}<br><span class="subtle">{escape(ci)}</span></td>')
        for f in fechas:
            tp=tipo_registro(valor_registro(t,f)); label=tp or ('SAB' if f.weekday()==5 else 'DOM' if f.weekday()==6 else '·')
            color=LEYENDA.get(label,('', '#fff'))[1] if label!='·' else '#fff'
            title=LEYENDA.get(label,('Sin marca',''))[0] if label!='·' else 'Sin marca'
            out.append(f'<td style="background:{color}" title="{escape(title)}">{escape(label)}</td>')
        out.append('</tr>')
    out.append('</tbody></table></div><div class="legend">')
    for k,(lab,col) in LEYENDA.items(): out.append(f'<span style="background:{col}">{k} · {escape(lab)}</span>')
    out.append('</div>')

    out.append('<h2>2. Seguimiento CI · calendario operativo</h2><div class="grid-wrap"><table class="grid"><thead><tr><th class="name">Complejo Industrial</th>')
    for f in fechas: out.append(f'<th>{f.day}<br>{dias_sem[f.weekday()]}</th>')
    out.append('<th>Total</th></tr></thead><tbody>')
    for ci,dias,acc,total in seg:
        out.append(f'<tr><td class="name">{escape(ci)}<br><span class="subtle">P {acc["Parches"]} · AV {acc["AV"]} · B {acc["BCK"]}</span></td>')
        for f in fechas:
            rr=seg_registro(ci,f); d=rr['totales']; tv=sum(d.values()); cls='segcell weekend' if f.weekday()>=5 else 'segcell'
            if tv: cell=f'<b>{tv}</b><span class="subtle">P{d["Parches"]} A{d["AV"]} B{d["BCK"]}</span>'
            else: cell='<span class="segzero">·</span>'
            out.append(f'<td class="{cls}">{cell}</td>')
        out.append(f'<td><b>{total}</b></td></tr>')
    out.append('</tbody></table></div><p class="muted">Cada celda muestra el total del día y, debajo, Parches (P), Antivirus (A) y Backup (B).</p>')

    out.append('<h2>3. Resumen por Complejo Industrial</h2><div class="cards">')
    for ci,dias,d,total in seg:
        ci_guards=[g for g in guards if g.get('centro')==ci]
        ci_marcas=sum(1 for f in fechas for t in visibles if TECNICOS.get(t,{}).get('ci')==ci and tipo_registro(valor_registro(t,f)))
        out.append(f'<div class="card"><h3>{escape(ci)}</h3><div class="big">{total}</div><div class="muted">operaciones · {dias} días con actividad</div><div class="pills"><span>P {d["Parches"]}</span><span>AV {d["AV"]}</span><span>B {d["BCK"]}</span><span>{ci_marcas} marcas</span><span>{len(ci_guards)} guardias</span></div></div>')
    out.append('</div>')

    out.append('<h2>4. Guardias</h2>')
    if guards:
        out.append('<table class="data"><tr><th>CI</th><th>Técnico</th><th>Periodo efectivo dentro del informe</th><th>Periodo registrado</th></tr>')
        for g in sorted(guards,key=lambda x:(x.get('centro',''),x.get('inicio',''))):
            gi=_parse_fecha_iso(g.get('inicio')); gf=_parse_fecha_iso(g.get('fin')); ei=max(gi,inicio); ef=min(gf,fin)
            out.append(f'<tr><td>{escape(str(g.get("centro","")))}</td><td>{escape(str(g.get("tecnico","")))}</td><td><span class="guardbar">{ei:%d/%m} → {ef:%d/%m}</span></td><td>{gi:%d/%m/%Y} → {gf:%d/%m/%Y}</td></tr>')
        out.append('</table>')
    else: out.append('<div class="ok">Sin guardias registradas que crucen el periodo.</div>')

    out.append('<h2>5. PRL que requiere atención</h2>')
    if prl:
        out.append('<table class="data"><tr><th>CI</th><th>Técnico</th><th>Caducidad</th><th>Estado</th></tr>')
        for x in sorted(prl,key=lambda z:(z.get('fecha') or date.max,z.get('centro',''))):
            out.append(f'<tr><td>{escape(x["centro"])}</td><td>{escape(x["tecnico"])}</td><td>{x["fecha"].strftime("%d/%m/%Y") if x["fecha"] else "Sin fecha"}</td><td>{escape(texto_estado_prl(x["dias"]))}</td></tr>')
        out.append('</table>')
    else: out.append('<div class="ok">Sin reconocimientos PRL que requieran atención en ≤60 días.</div>')

    out.append('<h2>6. Leyenda y observaciones</h2><div class="notice">El cuadrante representa planificación registrada. El Seguimiento CI muestra actividad operativa diaria. Las guardias se incluyen cuando su periodo cruza alguna fecha del informe. PRL muestra los reconocimientos que requieren atención.</div>')
    out.append(f'<footer>Uso interno · Gestión Técnicos CI · REPSOL · Generado {datetime.now():%d/%m/%Y %H:%M}</footer></main></body></html>')
    return ''.join(out)

def render_versiones():
    st.markdown('<div class="ops-hero"><div class="k">Producto interno · evolución continua</div><div class="t">Versiones de Gestión Técnicos CI</div><div class="n">Historial de mejoras funcionales, automatizaciones e identidad visual incorporadas a la plataforma.</div></div>',unsafe_allow_html=True)
    st.markdown('<div class="section-eyebrow">VERSIÓN ACTUAL</div>',unsafe_allow_html=True)
    st.markdown('<div class="seg-kpi total"><div class="label">RELEASE ACTUAL</div><div class="value">v16.14.1</div><div class="sub">Ficha técnica y registro persistente</div></div>',unsafe_allow_html=True)
    versiones=[
      ('v17.1','16/10/2026','Nuevo panel y navegación','Rediseño visible del panel Inicio y del menú lateral; sin cambios en persistencia ni lógica de negocio.'),
      ('v17.0','16/10/2026','Rediseño visual seguro','Capa visual corporativa refinada y responsive. Conserva la lógica, los JSON y el almacenamiento existentes; recomendada para pruebas con Gist clonado.'),
      ('v16.14.4','30/09/2026','Horario CI unificado','Unifica el componente Horario del CI entre Editor y Técnico: ambos perfiles muestran exactamente la misma tarjeta corporativa; la edición de datos continúa reservada al rol Editor.'),
      ('v16.14.2','30/09/2026','Ajuste visual ficha técnica','Compacta la tarjeta Horario del CI en el perfil Técnico, igualando su jerarquía visual con la vista Editor sin reintroducir HTML dinámico conflictivo ni el error React removeChild.'),
      ('v16.14.1','30/09/2026','Ficha técnica y registro persistente','Unifica visualmente Horario del CI en la ficha del rol Técnico usando componentes estables y mueve Registrar novedad a la parte superior del Cuadrante del Editor con un panel destacado y apertura persistente durante los reruns.'),
      ('v16.14','30/09/2026','Navegación y experiencia reorganizadas','Notificaciones pasa a ser una sección propia del menú lateral para Técnico y Editor; Mi espacio e Inicio quedan centrados en situación operativa, y Técnicos abre por defecto la ficha del usuario conectado.'),
      ('v16.11','30/09/2026','Liquidación mensual de guardias','Resumen mensual de semanas completas lunes–domingo, periodo de devengo, importe a 140 € brutos por semana, detalle por técnico y envío conjunto por email a Coordinación.'),
      ('v16.12','30/09/2026','Excel mensual de guardias y código Indra','Código empleado Indra en la ficha de cada técnico y descarga del Excel mensual de PLUS MENSAFONO con semanas reales, importe, proyecto, fechas de devengo y comentario.'),
      ('v16.10.1','30/09/2026','Selector único de festivos','Simplifica la gestión de festivos a un único selector Centro / ámbito para consultar, añadir y eliminar, manteniendo TODOS LOS CI, comentarios y resumen por centro.'),
      ('v16.10','30/09/2026','Gestión avanzada de festivos','Permite añadir o eliminar festivos por CI o en TODOS LOS CI, guardar nombre/comentario y consultar un resumen agrupado por centro con fecha, día y descripción, manteniendo intacta la lógica de cálculo.'),
      ('v16.12.2','30/09/2026','Corrección perfil Técnico','Corrige el error React/DOM removeChild en la ficha del rol Técnico renderizando Horario del CI con componentes nativos y estables de Streamlit; la vista Editor mantiene la tarjeta corporativa.'),
      ('v16.12.1','30/09/2026','Ficha corporativa y horario CI','Permite editar el Código empleado Indra también desde Configuración → Técnicos y rediseña Horario del CI con la identidad visual corporativa de las tarjetas operativas, manteniéndolo informativo y sin efecto en cálculos.'),
      ('v16.9.1','30/09/2026','Corrección visual de ficha técnica','Aísla la tarjeta Horario del CI en un contenedor nativo de Streamlit para evitar errores React/DOM removeChild en la ficha de técnicos, manteniendo la información y cálculos sin cambios.'),
      ('v16.9','30/09/2026','Horario del CI en ficha técnica','Muestra en la ficha de cada técnico el horario informativo configurado para su CI, horas semanales, observaciones y bolsa de parada. Es una vista de solo lectura enlazada a Configuración → Horarios CI y no modifica las reglas de cálculo.'),
      ('v16.8','29/09/2026','Gestión PRL integrada','Integra el estado de gestión PRL, cita solicitada/programada y reactivación de avisos dentro de Editar reconocimiento y acceso, justo después de la caducidad, manteniendo auditoría y reinicio automático al renovar.'),
      ('v16.7','29/09/2026','Gestión de citas y avisos PRL','Nuevo estado de gestión del reconocimiento: cita solicitada o programada. Estos estados pausan los avisos repetitivos sin ocultar la caducidad real; permiten guardar fecha de cita, reactivar avisos y reinician automáticamente la gestión al registrar una nueva caducidad. Todas las acciones quedan auditadas.'),
      ('v16.6','28/09/2026','Control de solapamientos por CI','Antes de enviar una solicitud se comprueba la planificación de los compañeros del mismo CI. Si existe conflicto, el técnico debe confirmarlo expresamente. Coordinación vuelve a comprobarlo en tiempo real al aprobar, muestra el detalle y exige una segunda confirmación; la autorización queda auditada.'),
      ('v16.5','28/09/2026','Desglose diario HLD/HE','Las solicitudes por rango calculan cada jornada de forma individual, muestran un resumen previo fecha a fecha y consumen exactamente las horas reales de cada día, incluyendo viernes con jornada reducida.'),
      ('v16.4','28/09/2026','Jornada real precargada en HLD/HE','Al solicitar HLD o consumir HE, las horas por día se precargan con la jornada real máxima del técnico. El límite se adapta al periodo seleccionado y el técnico puede reducirlo para peticiones parciales.'),
      ('v16.3','28/09/2026','Saldo inteligente en solicitudes','El técnico ve en tiempo real el saldo del concepto seleccionado, lo reservado por solicitudes pendientes, el consumo de la nueva petición y el saldo restante. Se bloquean solicitudes que superen el saldo realmente disponible.'),
      ('v16.2','28/09/2026','Avisos también por email','Los avisos de Coordinación pueden publicarse solo en la plataforma o enviarse además por correo. Respeta el alcance Todos, CI o técnicos concretos, muestra cuántos destinatarios tienen correo disponible e informa del resultado de entrega sin bloquear la publicación del aviso.'),
      ('v16.1','28/09/2026','Solicitudes y cancelaciones','Solicitudes limitadas a Vacaciones, Vacaciones año anterior, HLD y consumo de HE. Estados visuales por color y nuevo flujo de cancelación: el técnico solicita cancelar una petición aprobada y Coordinación debe aprobarla antes de retirar la planificación y restituir el saldo.'),
      ('v16.13','30/09/2026','Nuevo Centro de notificaciones','Centro diferenciado para Técnico y Editor, KPIs, filtros, prioridad visual, leídas/no leídas, histórico compacto y acción para marcar todas como leídas.'),
      ('v16','28/09/2026','Portal del Técnico','Mi espacio personalizado, centro de notificaciones con leído/no leído, buzón de solicitudes con aprobación y alta automática en cuadrante, y avisos segmentados de Coordinación.'),
      ('v15.1','28/09/2026','Recuperación de acceso','Nueva opción ¿Has olvidado tu contraseña? en el login. Los usuarios registrados pueden solicitar el envío de sus credenciales a su propio correo corporativo, con respuesta neutra y limitación de solicitudes.'),
      ('v15','28/09/2026','Multiusuario y coordinación','Permisos restringidos por rol Técnico, guardias propias, Seguimiento CI por centro, auditoría valor anterior → nuevo y resumen de coordinación manual/automático.'),
      ('v14.2','28/09/2026','Seguimiento CI avanzado','Informe global mensual/anual de todos los CI, análisis visual RS/RC/RCorp, KPIs renovados y nueva sección Versiones.'),
      ('v14.1','28/09/2026','Histórico Excel + multi-año','Lectura del histórico 2026, convivencia con registros nuevos y soporte de ejercicios futuros en un único JSON.'),
      ('v14','28/09/2026','Seguimiento operativo CI','Nuevo módulo diario de Parches, Antivirus y Backup por RS, RC y RCorp, calendario e informes HTML.'),
      ('v13.1','28/09/2026','Inicio y acceso corporativo','Login integrado, identidad visual corporativa y reorganización de Situación por CI.'),
      ('v13','28/09/2026','Unificación visual','Extensión del lenguaje visual de Técnicos a las principales áreas de la aplicación.'),
      ('v12.4','28/09/2026','Notificaciones automáticas','Avisos por email al técnico al registrar o modificar vacaciones, permisos y ausencias; control global desde Configuración.'),
      ('v12','28/09/2026','Ficha operativa del técnico','Datos corporativos, acceso REPSOL, ATEX, vehículos, edición y gestión centralizada de recursos.'),
      ('v11','Septiembre 2026','Interfaz profesional','Dashboard, tarjetas operativas, navegación agrupada, estados y mejoras de informes.'),
      ('v10','Septiembre 2026','Jornadas y ausencias','Cálculo de horas reales por día para HLD/HE y registro de jornada completa o parcial.'),
      ('v9','Septiembre 2026','Guardias en Inicio','Guardia actual y próxima guardia incorporadas a las tarjetas de cada Complejo Industrial.'),
      ('v8','Septiembre 2026','Guardias 12x7','Periodos reales de guardia, activaciones, compensación e informes específicos.'),
    ]
    for ver,fecha,titulo,body in versiones:
        st.markdown(f'<div class="version-card"><div class="version-top"><div><div class="version-name">{ver} · {titulo}</div><span class="version-tag">RELEASE</span></div><div class="version-date">{fecha}</div></div><div class="version-body">{body}</div></div>',unsafe_allow_html=True)

def render_informes():
    st.markdown('<div class="ops-hero"><div class="k">Análisis y trazabilidad</div><div class="t">Centro de informes</div><div class="n">Consulta saldos, guardias, PRL, coincidencias y auditoría desde un único punto.</div></div>',unsafe_allow_html=True)
    INFO_LABELS={'📊 Balance':'Balance','🛡️ Guardias':'Guardias','🩺 PRL':'PRL','⚠️ Solapamientos':'Solapamientos','🧾 Auditoría':'Auditoría'}
    opcion_label = st.radio('Informe',list(INFO_LABELS),horizontal=True,label_visibility='collapsed')
    opcion = INFO_LABELS[opcion_label]
    filas = []
    if opcion=='Balance':
        st.markdown('''<style>
        .balance-head{margin:8px 0 18px}.balance-head h3{margin:0 0 4px;color:#12313d;font-size:20px}
        .balance-head p{margin:0;color:#718493;font-size:13px}
        .balance-kpi{background:#fff;border:1px solid #dfe7ed;border-radius:14px;padding:16px 18px;box-shadow:0 5px 16px rgba(18,49,61,.045);min-height:104px}
        .balance-kpi .k-label{font-size:12px;font-weight:700;color:#607584;text-transform:uppercase;letter-spacing:.035em}
        .balance-kpi .k-value{font-size:28px;font-weight:800;color:#12313d;line-height:1.15;margin:6px 0 3px}
        .balance-kpi .k-note{font-size:12px;color:#8293a0}
        .balance-legend{margin:12px 0 16px;color:#718493;font-size:12px}
        </style>''', unsafe_allow_html=True)
        for t in visibles:
            usados, pendientes = saldos(t, dd_anio)
            totales = {k: round(usados[k] + pendientes[k], 2) for k in usados}
            acciones = []
            if pendientes['VPA'] > 0: acciones.append('Planificar VPA pendientes')
            if pendientes['V'] >= 20: acciones.append('Planificar vacaciones pendientes')
            if pendientes['HLD'] >= 40: acciones.append('Planificar HLD pendientes')
            accion = ' · '.join(acciones) if acciones else 'Sin acción'
            filas.append({'Centro':TECNICOS[t]['ci'],'Técnico':t,
                'V Total':totales['V'],'V Consumidas':usados['V'],'V Pendientes':pendientes['V'],
                'VPA Total':totales['VPA'],'VPA Consumidas':usados['VPA'],'VPA Pendientes':pendientes['VPA'],
                'HLD Total (h)':totales['HLD'],'HLD Consumidas (h)':usados['HLD'],'HLD Pendientes (h)':pendientes['HLD'],
                'HE Total (h)':totales['HE'],'HE Consumidas (h)':usados['HE'],'HE Pendientes (h)':pendientes['HE'],
                'Acción recomendada':accion})
        st.markdown(f'<div class="balance-head"><h3>Resumen anual de saldos · {dd_anio}</h3><p>Totales asignados, consumo, saldo pendiente y necesidades de planificación del equipo seleccionado.</p></div>',unsafe_allow_html=True)
        if filas:
            total_v=sum(x['V Total'] for x in filas); consum_v=sum(x['V Consumidas'] for x in filas)
            pend_hld=sum(x['HLD Pendientes (h)'] for x in filas); pend_he=sum(x['HE Pendientes (h)'] for x in filas)
            con_accion=sum(x['Acción recomendada']!='Sin acción' for x in filas)
            kpis=[('Vacaciones consumidas',f'{consum_v:g} / {total_v:g}','días-persona'),('HLD pendientes',f'{pend_hld:g} h','saldo conjunto del equipo'),('HE pendientes',f'{pend_he:g} h','horas compensadas disponibles'),('Requieren planificación',str(con_accion),f'de {len(filas)} técnicos')]
            for col,(label,value,note) in zip(st.columns(4),kpis):
                col.markdown(f'<div class="balance-kpi"><div class="k-label">{escape(label)}</div><div class="k-value">{escape(value)}</div><div class="k-note">{escape(note)}</div></div>',unsafe_allow_html=True)
            st.markdown('<div class="balance-legend">Los resaltados ayudan a localizar saldos pendientes. La acción recomendada es una ayuda visual y no modifica ningún registro.</div>',unsafe_allow_html=True)
            df_balance=pd.DataFrame(filas)
            def estilo_balance(row):
                estilos=['']*len(row); columnas=list(row.index)
                def marcar(col,cond,color):
                    if col in columnas and cond: estilos[columnas.index(col)]=f'background-color:{color};font-weight:700'
                marcar('V Pendientes',row['V Pendientes']>=20,'#fff8c5')
                marcar('VPA Pendientes',row['VPA Pendientes']>0,'#fff8c5')
                marcar('HLD Pendientes (h)',row['HLD Pendientes (h)']>=40,'#fff8c5')
                if row['Acción recomendada']!='Sin acción': estilos[columnas.index('Acción recomendada')]='background-color:#fff8c5;font-weight:700;color:#6b5200'
                else: estilos[columnas.index('Acción recomendada')]='color:#527064'
                return estilos
            st.dataframe(df_balance.style.apply(estilo_balance,axis=1).format(precision=2,na_rep=''),use_container_width=True,hide_index=True,height=min(520,38*len(filas)+42))
        else: st.info('No hay técnicos para la selección actual.')
    elif opcion=='Guardias':
        st.markdown(f'### Guardias 12x7 · {dd_anio}')
        equipo_inf=[t for t in visibles if centro=='Todos' or TECNICOS[t]['ci']==centro]
        gs=[g for g in REGISTROS_GUARDIAS if int(g.get('anio',0))==dd_anio and g.get('tecnico') in equipo_inf]
        acts=[a for a in ACTIVACIONES_GUARDIA if int(a.get('anio',0))==dd_anio and a.get('tecnico') in equipo_inf]
        total_he=sum(float(a.get('he_generadas',0) or 0) for a in acts); total_imp=sum(float(a.get('importe',0) or 0) for a in acts)
        total_periodos=sum(resumen_guardias_tecnico(gs,t,dd_anio)[0] for t in equipo_inf)
        total_dias=sum(resumen_guardias_tecnico(gs,t,dd_anio)[1] for t in equipo_inf)
        for col,(lab,val) in zip(st.columns(5),[('Periodos',total_periodos),('Días de guardia',total_dias),('Activaciones',len(acts)),('HE generadas',f'{total_he:g} h'),('Importe',f'{total_imp:,.2f} €')]): col.metric(lab,val)
        mes_rep=st.selectbox('Vista mensual',list(MESES),index=(date.today().month-1 if date.today().year==dd_anio else 0),format_func=MESES.get,key='inf_guard_mes')
        st.markdown(guardias_calendario_html(equipo_inf,mes_rep,dd_anio),unsafe_allow_html=True)
        filas=[]
        for t in equipo_inf:
            gt=[g for g in gs if g.get('tecnico')==t]; at=[a for a in acts if a.get('tecnico')==t]
            n_periodos, dias_guardia = resumen_guardias_tecnico(gs,t,dd_anio)
            filas.append({'Técnico':t,'CI':TECNICOS[t]['ci'],'Periodos':n_periodos,'Días de guardia':dias_guardia,'Activaciones':len(at),'HE generadas':round(sum(float(a.get('he_generadas',0) or 0) for a in at),2),'Importe bruto (€)':round(sum(float(a.get('importe',0) or 0) for a in at),2)})
        tabla(filas)
        html_guard=informe_guardias_html(equipo_inf,dd_anio,None)
        st.download_button('📄 Descargar informe completo HTML',html_guard.encode('utf-8'),file_name=f'Informe_Guardias_{dd_anio}.html',mime='text/html')
    elif opcion=='PRL':
        filas=[{'Técnico':t,'Centro':TECNICOS[t]['ci'],'Estado':estado_prl(t)[0],'Caducidad':estado_prl(t)[1]} for t in visibles]
        tabla(filas)
    elif opcion=='Solapamientos':
        por_dia={}
        for (a,t,m,d),v in REGISTROS.items():
            if a==dd_anio and t in visibles and tipo_registro(v): por_dia.setdefault((date(a,int(m),int(d)),TECNICOS[t]['ci']),[]).append(t)
        filas=[{'Fecha':f,'Centro':c,'Técnicos':', '.join(ts)} for (f,c),ts in sorted(por_dia.items()) if len(ts)>1]
        st.caption('Coincidencia de marcas, no necesariamente ausencia completa. Revisar cobertura antes de actuar.'); tabla(filas)
    else:
        if not EDITOR: st.info('Auditoría reservada a editores.'); return
        filas=[x for x in reversed(AUDITORIA) if x.get('fecha','').startswith(str(dd_anio))]
        st.caption('Auditoría global del año, sin filtro de centro. Persistida desde esta versión; el histórico de sesiones anteriores no estaba guardado.'); tabla(filas)
    if filas:
        df=pd.DataFrame(filas)
        seguro=df.map(lambda v: "'"+v if isinstance(v,str) and v.startswith(('=','+','-','@')) else v) if hasattr(df,'map') else df.applymap(lambda v: "'"+v if isinstance(v,str) and v.startswith(('=','+','-','@')) else v)
        st.download_button('Descargar CSV',seguro.to_csv(index=False,sep=';').encode('utf-8-sig'),file_name=f'{opcion}_{dd_anio}.csv',mime='text/csv')

def render_config():
    if not EDITOR:
        st.info('Configuración reservada a editores.'); return
    st.markdown('<div class="ops-hero"><div class="k">Administración de la plataforma</div><div class="t">Configuración</div><div class="n">Gestiona técnicos, calendarios, horarios, vehículos, avisos y copias de seguridad desde un único espacio.</div></div>', unsafe_allow_html=True)
    opcion = st.radio('Ajustes',['Técnicos','Festivos','Horarios','HLD','Vehículos','Avisos por email','Copias de seguridad','Historial de modificaciones'],horizontal=True)
    if opcion=='Técnicos':
        st.subheader('Gestión de técnicos')
        st.caption('Añade nuevos técnicos o modifica su centro y asignaciones. Los registros históricos existentes no se alteran.')

        activos = sum(1 for d in TECNICOS.values() if d.get('activo', True))
        c1, c2, c3 = st.columns(3)
        c1.metric('Técnicos activos', activos)
        c2.metric('Técnicos históricos', len(TECNICOS))
        c3.metric('Centros', len({d.get('ci','') for d in TECNICOS.values() if d.get('ci')}))

        centros_existentes = sorted({d.get('ci','') for d in TECNICOS.values() if d.get('ci')})

        acciones_a, acciones_b = st.columns(2)
        with acciones_a:
            alta_modal = st.button('＋ Añadir técnico', type='primary', use_container_width=True, key='v174_alta_tec')
        with acciones_b:
            editar_modal = st.button('✏️ Editar técnico', use_container_width=True, key='v174_editar_tec')

        @st.dialog('Alta de técnico', width='large')
        def _alta_tecnico_modal():
            st.markdown('#### Alta de nuevo técnico')
            with st.form('alta_tecnico', clear_on_submit=False):
                nombre = st.text_input('Nombre y apellidos')
                ci = st.selectbox('CI asignado', centros_existentes)
                ca, cb = st.columns(2)
                vac = ca.number_input('Vacaciones anuales (días)', min_value=0, max_value=60, value=22, step=1)
                vpa = cb.number_input('VPA iniciales (días)', min_value=0, max_value=60, value=0, step=1)
                st.markdown('**Datos PRL (opcionales)**')
                cp1, cp2 = st.columns(2)
                nip = cp1.text_input('NIP')
                dni = cp2.text_input('DNI')
                fecha_prl = st.date_input('Caducidad PRL', value=None)
                obs_prl = st.text_input('Observaciones PRL')
                confirmar = st.checkbox('Confirmo el alta del nuevo técnico')
                alta = st.form_submit_button('Añadir técnico', type='primary', disabled=not confirmar)
            if alta:
                nombre = ' '.join(nombre.split()).strip()
                if not nombre:
                    st.error('Indica el nombre y apellidos del técnico.')
                elif nombre in TECNICOS:
                    st.error('Ya existe un técnico con ese nombre. Usa Editar / desactivar para modificarlo.')
                else:
                    nuevos_tecnicos = copy.deepcopy(TECNICOS)
                    nuevos_tecnicos[nombre] = {'ci':ci,'vac_totales':int(vac),'vpa_base':int(vpa),'he_totales':0.0,'activo':True}
                    nuevo_prl = copy.deepcopy(REGISTROS_PRL)
                    nuevo_prl[nombre] = {'nip':nip.strip(),'dni':dni.strip(),'fecha':fecha_prl.isoformat() if fecha_prl else '', 'obs':obs_prl.strip()}
                    if guardar_cambios({RUTA_TECNICOS:nuevos_tecnicos,RUTA_PRL:nuevo_prl},f'Alta técnico: {nombre} · {ci}'):
                        st.rerun()


        @st.dialog('Editar o desactivar técnico', width='large')
        def _editar_tecnico_modal():
            st.markdown('#### Editar técnico existente')
            elegido = st.selectbox('Técnico', sorted(TECNICOS), key='config_tecnico_editar')
            actual = TECNICOS[elegido]
            perfil_actual = PERFILES_TECNICOS.get(elegido,{})
            ci_actual = actual.get('ci','')
            opciones_ci = centros_existentes if ci_actual in centros_existentes else centros_existentes + [ci_actual]
            with st.form(f'editar_tecnico_{elegido}'):
                nuevo_ci = st.selectbox('CI asignado', opciones_ci, index=opciones_ci.index(ci_actual))
                ce1, ce2 = st.columns(2)
                nuevas_vac = ce1.number_input('Vacaciones anuales (días)', min_value=0, max_value=60, value=int(actual.get('vac_totales',22)), step=1)
                nuevo_vpa = ce2.number_input('VPA base (días)', min_value=0, max_value=60, value=int(actual.get('vpa_base',0)), step=1)
                codigo_indra_cfg = ce1.text_input('Código empleado Indra', value=str(perfil_actual.get('codigo_indra') or CODIGOS_INDRA_DEFAULT.get(elegido,'')), help='Código corporativo de empleado Indra utilizado en la ficha y en la liquidación mensual de guardias.')
                ce2.caption('Dato corporativo del técnico. El Excel mensual de guardias toma este valor automáticamente.')
                activo = st.checkbox('Técnico activo', value=bool(actual.get('activo',True)))
                st.caption('Desactivar oculta al técnico de la operativa habitual, pero conserva vacaciones, ausencias, HE/HLD, PRL y auditoría históricas.')
                guardar_tec = st.form_submit_button('Guardar cambios', type='primary')
            if guardar_tec:
                nuevos_tecnicos = copy.deepcopy(TECNICOS)
                nuevos_tecnicos[elegido].update({'ci':nuevo_ci,'vac_totales':int(nuevas_vac),'vpa_base':int(nuevo_vpa),'activo':activo})
                nuevos_perfiles = copy.deepcopy(PERFILES_TECNICOS)
                perfil_editado = copy.deepcopy(nuevos_perfiles.get(elegido,{}))
                perfil_editado['codigo_indra'] = codigo_indra_cfg.strip()
                nuevos_perfiles[elegido] = perfil_editado
                if guardar_cambios({RUTA_TECNICOS:nuevos_tecnicos,RUTA_PERFILES:nuevos_perfiles},f'Actualizar técnico: {elegido} · {nuevo_ci} · Código Indra {codigo_indra_cfg.strip() or "sin asignar"} · activo={activo}'):
                    st.rerun()
        if alta_modal:
            _alta_tecnico_modal()
        if editar_modal:
            _editar_tecnico_modal()
        return

    if opcion=='Vehículos':
        st.markdown('<div class="ci-panel"><div class="ci-panel-title">Vehículos CI</div><div class="ci-panel-note">Catálogo centralizado de vehículos. La asignación se realiza desde la ficha de cada técnico.</div></div>', unsafe_allow_html=True)
        filas=[]
        for mat,v in sorted(VEHICULOS.items()):
            asignados=[t for t,p in PERFILES_TECNICOS.items() if p.get('matricula')==mat]
            tarjeta=str(v.get('tarjeta',''))
            filas.append({'Matrícula':mat,'Modelo':v.get('modelo',''),'Asignado a':', '.join(asignados) or 'Sin asignar','Tarjeta':('•••• '+tarjeta[-4:]) if tarjeta else 'Sin datos'})
        tabla(filas)
        st.caption('Selecciona una acción para administrar el catálogo sin abandonar la vista.')
        @st.dialog('Gestión de vehículos', width='large')
        def _v175_vehiculo_modal():
            mats=sorted(VEHICULOS)
            modo=st.radio('Operación',['Editar vehículo','Añadir vehículo','Eliminar vehículo'],horizontal=True,key='modo_vehiculo')
            elegido=st.selectbox('Vehículo',mats,key='vehiculo_editar') if modo in ('Editar vehículo','Eliminar vehículo') and mats else ''
            actual=VEHICULOS.get(elegido,{})
            if modo=='Eliminar vehículo':
                if not mats: st.info('No hay vehículos registrados.'); return
                asignados=[t for t,p in PERFILES_TECNICOS.items() if p.get('matricula')==elegido]
                st.warning(f"Vas a eliminar {elegido} · {actual.get('modelo','Vehículo')}.")
                if asignados: st.info('Actualmente asignado a: '+', '.join(asignados)+'. Al eliminarlo se desasignará automáticamente de estas fichas.')
                confirmar=st.checkbox('Confirmo que quiero eliminar este vehículo',key='confirmar_borrado_vehiculo')
                if st.button('🗑️ Eliminar vehículo',type='primary',disabled=not confirmar,use_container_width=True):
                    nuevos_vehiculos=copy.deepcopy(VEHICULOS); nuevos_vehiculos.pop(elegido,None); nuevos_perfiles=copy.deepcopy(PERFILES_TECNICOS)
                    for nombre in asignados: nuevos_perfiles.setdefault(nombre,{})['matricula']=''
                    if guardar_cambios({RUTA_VEHICULOS:nuevos_vehiculos,RUTA_PERFILES:nuevos_perfiles},f'Eliminar vehículo: {elegido}'): st.rerun()
                return
            with st.form('gestion_vehiculo'):
                matricula=st.text_input('Matrícula',value=elegido,disabled=bool(elegido)).strip().upper().replace(' ','')
                modelo=st.text_input('Modelo',value=actual.get('modelo',''))
                st.caption('🔐 Datos de pago restringidos a usuarios Editor.')
                tarjeta=st.text_input('N.º tarjeta',value=actual.get('tarjeta',''),type='password')
                pin=st.text_input('PIN',value=actual.get('pin',''),type='password')
                guardar_v=st.form_submit_button('Guardar vehículo',type='primary')
            if guardar_v:
                if not matricula:
                    st.error('Indica la matrícula.'); return
                if modo=='Añadir vehículo' and matricula in VEHICULOS:
                    st.error('La matrícula ya existe.'); return
                nuevo=copy.deepcopy(VEHICULOS)
                nuevo[matricula]={'modelo':modelo.strip(),'tarjeta':tarjeta.strip(),'pin':pin.strip()}
                if guardar_cambios({RUTA_VEHICULOS:nuevo},f'Vehículo: {matricula}'):
                    st.rerun()
            return

        if st.button('＋ Añadir / editar / eliminar vehículo', type='primary', key='v175_vehiculo_abrir'):
            _v175_vehiculo_modal()
        return

    if opcion=='Avisos por email':
        st.subheader('Avisos por email')
        remitente = str(secreto('GMAIL_USUARIO', '')).strip()
        destinatario = str(secreto('GMAIL_DESTINATARIO', '')).strip()
        configurado = bool(remitente and secreto('GMAIL_APP_PASSWORD', '') and destinatario)

        if configurado:
            st.success('Gmail está configurado en los Secrets de Streamlit.')
            c1, c2 = st.columns(2)
            c1.write(f'**Remitente:** {remitente}')
            c2.write(f'**Destinatario:** {destinatario}')
        else:
            st.warning('Falta configurar Gmail en los Secrets de Streamlit.')

        st.markdown('#### Notificaciones automáticas a técnicos')
        actual_notif = bool(CONFIG_NOTIFICACIONES.get('notificar_tecnicos', True))
        if actual_notif:
            st.success('🟢 Activo · Los cambios del cuadrante se notifican al técnico afectado.')
        else:
            st.info('⚪ Desactivado · Los cambios del cuadrante se guardan sin enviar correo al técnico.')
        nuevo_notif = st.checkbox(
            'Notificar automáticamente al técnico cuando se registre, modifique o elimine una ausencia, permiso o vacaciones',
            value=actual_notif,
            key='cfg_notificar_tecnicos'
        )
        st.caption('Afecta a las novedades registradas desde el cuadrante (Vacaciones, VPA, HLD, HE, formación, bajas, permisos, etc.). Los avisos PRL funcionan de forma independiente.')
        if nuevo_notif != actual_notif:
            if st.button('Guardar configuración de notificaciones', type='primary', use_container_width=True):
                nueva_cfg = copy.deepcopy(CONFIG_NOTIFICACIONES)
                nueva_cfg['notificar_tecnicos'] = bool(nuevo_notif)
                if guardar_cambios({RUTA_CONFIG_NOTIFICACIONES: nueva_cfg}, f'Notificaciones a técnicos: {"activadas" if nuevo_notif else "desactivadas"}'):
                    st.rerun()
        else:
            st.caption('Configuración guardada actualmente.')

        st.divider()
        st.markdown('#### Envío manual')
        col_prueba, col_prl = st.columns(2)
        with col_prueba:
            st.caption('Comprueba únicamente que Gmail puede enviar correctamente.')
            if st.button('Enviar correo de prueba', disabled=not configurado, use_container_width=True):
                ok, resultado = enviar_email(
                    'Prueba · Gestión de Técnicos CI',
                    'Hola,\n\n'
                    'Este es un correo de prueba enviado desde la aplicación Gestión de Técnicos CI.\n\n'
                    'La configuración de avisos por Gmail funciona correctamente.\n\n'
                    'Gestión de Técnicos CI · Indra / RPECII'
                )
                if ok:
                    st.success(resultado)
                else:
                    st.error(resultado)
        with col_prl:
            st.caption('Fuerza ahora un resumen con todos los PRL caducados, sin fecha o que vencen en ≤60 días.')
            if st.button('⚠️ Enviar avisos PRL ahora', type='primary', disabled=not configurado, use_container_width=True):
                ok, resultado = enviar_resumen_prl_manual()
                if ok:
                    st.success(resultado)
                else:
                    st.warning(resultado)

        st.divider()
        st.markdown('#### Resumen de coordinación')
        st.caption('Informe corporativo con Seguimiento CI, ausencias/permisos, guardias y PRL de todos los Complejos Industriales.')
        sem_actual=bool(CONFIG_NOTIFICACIONES.get("resumen_coordinacion_semanal",False))
        mes_actual=bool(CONFIG_NOTIFICACIONES.get("resumen_coordinacion_mensual",False))
        cs1,cs2=st.columns(2)
        nuevo_sem=cs1.checkbox("Enviar resumen semanal automáticamente",value=sem_actual,key="cfg_coord_sem")
        nuevo_mes=cs2.checkbox("Enviar resumen mensual automáticamente",value=mes_actual,key="cfg_coord_mes")
        if nuevo_sem!=sem_actual or nuevo_mes!=mes_actual:
            if st.button("Guardar programación de coordinación",type="primary",use_container_width=True):
                cfg=copy.deepcopy(CONFIG_NOTIFICACIONES); cfg["resumen_coordinacion_semanal"]=nuevo_sem; cfg["resumen_coordinacion_mensual"]=nuevo_mes
                if guardar_cambios({RUTA_CONFIG_NOTIFICACIONES:cfg},"Programación resumen coordinación"): st.rerun()
        cm1,cm2=st.columns([1,1])
        with cm1:
            tipo_coord=st.radio("Resumen a generar",["Semanal","Mensual"],horizontal=True,key="coord_tipo")
            ref_coord=st.date_input("Fecha de referencia",value=date.today(),key="coord_ref")
        html_coord=html_resumen_coordinacion("semanal" if tipo_coord=="Semanal" else "mensual",ref_coord)
        with cm2:
            st.markdown('<div class="ops-card"><div class="title">Envío forzado</div><div class="note">Genera exactamente el mismo informe utilizado por la automatización y lo envía al destinatario de coordinación configurado en Gmail.</div></div>',unsafe_allow_html=True)
            if st.button("📧 Generar y enviar ahora",type="primary",disabled=not configurado,use_container_width=True):
                asunto=f"Resumen de coordinación · {tipo_coord} · {ref_coord:%d/%m/%Y}"
                ok,res=enviar_email_html(asunto,html_coord)
                (st.success if ok else st.error)(res)
            st.download_button("⬇️ Descargar resumen HTML",html_coord.encode("utf-8"),file_name=f"Resumen_Coordinacion_{tipo_coord}_{ref_coord:%Y%m%d}.html",mime="text/html",use_container_width=True)
        st.info("La programación automática se ejecuta mediante GitHub Actions. El workflow v15 lee estos dos interruptores del Gist antes de enviar.")

        st.divider()
        st.markdown('#### Próximos avisos automáticos')
        st.caption('GitHub Actions realiza la comprobación de lunes a viernes. Hitos: 60 días · 30 días · 15 días · aviso diario desde 7 días · aviso diario mientras esté caducado.')
        pendientes = avisos_prl_actuales()
        if pendientes:
            filas_avisos = []
            for aviso in pendientes:
                filas_avisos.append({
                    'Técnico': aviso['tecnico'],
                    'Centro': aviso['centro'],
                    'Caducidad': aviso['fecha'].strftime('%d/%m/%Y') if aviso['fecha'] else 'Sin fecha',
                    'Estado actual': texto_estado_prl(aviso['dias']),
                    'Siguiente aviso automático': siguiente_aviso_prl(aviso['dias'])
                })
            st.dataframe(pd.DataFrame(filas_avisos), use_container_width=True, hide_index=True)
        else:
            st.success('No hay PRL caducados, sin fecha ni con vencimiento en los próximos 60 días.')

        st.info('Automatización configurada mediante GitHub Actions. El botón manual de PRL no altera la programación automática: únicamente fuerza un envío en ese momento.')
        return

    if opcion=='Historial de modificaciones':
        st.subheader('Historial de modificaciones')
        st.caption('Registro de acciones y huellas de cambios; por privacidad no almacena documentos ni valores personales completos.')
        if not AUDITORIA:
            st.info('No hay eventos de auditoría.')
        else:
            usuarios_a = sorted({str(e.get('usuario', '')) for e in AUDITORIA if isinstance(e, dict)})
            filtro_u = st.selectbox('Filtrar por usuario', ['Todos'] + usuarios_a, key='auditoria_usuario')
            texto = st.text_input('Buscar por acción o módulo', key='auditoria_busqueda').strip().lower()
            eventos = [e for e in reversed(AUDITORIA) if isinstance(e, dict) and (filtro_u == 'Todos' or str(e.get('usuario', '')) == filtro_u) and (not texto or texto in (str(e.get('accion', '')) + ' ' + str(e.get('modulo', ''))).lower())]
            st.metric('Eventos encontrados', len(eventos))
            st.dataframe(pd.DataFrame([{'Fecha':e.get('fecha',''), 'Usuario':e.get('usuario',''), 'Módulo':e.get('modulo',''), 'Acción':e.get('accion',''), 'Archivos modificados':len(e.get('cambios',[]))} for e in eventos[:1000]]), use_container_width=True, hide_index=True)
            for i, e in enumerate(eventos[:100]):
                if e.get('cambios'):
                    with st.expander(f"{e.get('fecha','')} · {e.get('accion','')}"):
                        st.dataframe(pd.DataFrame(e['cambios']), use_container_width=True, hide_index=True)
            st.caption('Los eventos anteriores a esta versión no contienen detalles de archivos modificados. Los hashes permiten detectar diferencias, pero no reconstruir el valor anterior.')
        return

    if opcion=='Copias de seguridad':
        datos = {RUTA_BDD:serializar_registros(REGISTROS),RUTA_HE:REGISTROS_HE,RUTA_PRL:REGISTROS_PRL,RUTA_TECNICOS:TECNICOS,RUTA_FESTIVOS:FESTIVOS_POR_ANIO,RUTA_FESTIVOS_META:FESTIVOS_META,RUTA_CONFIG_ANUAL:CONFIG_ANUAL_POR_ANIO,RUTA_HORARIOS_CI:HORARIOS_CI_ANUAL,RUTA_HLD_ANUAL:HLD_ANUAL_POR_ANIO,RUTA_GUARDIAS:REGISTROS_GUARDIAS,RUTA_ACTIVACIONES:ACTIVACIONES_GUARDIA,RUTA_PERFILES:PERFILES_TECNICOS,RUTA_VEHICULOS:VEHICULOS,RUTA_CONFIG_NOTIFICACIONES:CONFIG_NOTIFICACIONES,RUTA_SEGUIMIENTO_CI:SEGUIMIENTO_CI,RUTA_TICKETS_CI:TICKETS_CI,RUTA_SOLICITUDES:SOLICITUDES,RUTA_AUSENCIAS:AUSENCIAS_CONTROL,RUTA_AVISOS_COORD:AVISOS_COORD,RUTA_NOTIFICACIONES_LEIDAS:NOTIFICACIONES_LEIDAS,'auditoria_repsol.json':AUDITORIA}
        st.subheader('Exportación manual y copias de seguridad')
        st.caption('El ZIP JSON conserva los datos originales y es el formato recomendado para respaldo. Excel y CSV son formatos de consulta, no de restauración.')
        json_zip, csv_zip, excel = _crear_exportaciones(datos)
        c1,c2,c3=st.columns(3)
        c1.download_button('📦 Copia completa · ZIP/JSON',json_zip,file_name=f'backup_ci_{date.today()}.zip',mime='application/zip',use_container_width=True)
        c2.download_button('📊 Exportar Excel',excel,file_name=f'exportacion_ci_{date.today()}.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True)
        c3.download_button('📋 Exportar CSV · ZIP',csv_zip,file_name=f'exportacion_ci_csv_{date.today()}.zip',mime='application/zip',use_container_width=True)
        st.info('Las exportaciones contienen datos personales y administrativos: guárdalas únicamente en una ubicación privada y autorizada. No incluyen los PDF de justificantes ni las credenciales de acceso.')
        st.caption('El ZIP incluye un manifiesto SHA-256 para comprobar la integridad de cada JSON. No se realiza ninguna modificación del Gist al descargar.')
        return
    if opcion=='Festivos':
        # v16.10 · Gestión avanzada de festivos. Las fechas siguen usando la
        # estructura histórica (mes, día); los nombres se guardan aparte.
        destino = st.selectbox('Centro / ámbito', ['🌍 TODOS LOS CI'] + CENTROS,
                               index=(CENTROS.index(centro)+1 if centro in CENTROS else 0),
                               key=f'fest_dest_{dd_anio}')
        st.caption('Usa “TODOS LOS CI” para festivos nacionales o comunes. Añadir/Eliminar mantiene la lógica actual de cálculo de jornada.')

        f = st.date_input('Fecha', date(dd_anio,1,1),
                          min_value=date(dd_anio,1,1), max_value=date(dd_anio,12,31),
                          key=f'fest_fecha_{dd_anio}')
        comentario = st.text_input('Nombre / comentario del festivo',
                                   placeholder='Ej.: Fiesta Nacional de España / Festivo local / Traslado festivo',
                                   key=f'fest_com_{dd_anio}')
        accion = st.radio('Operación',['Añadir','Eliminar'],horizontal=True,key=f'fest_acc_{dd_anio}')
        ok = st.checkbox('Confirmar eliminación',key=f'fest_del_ok_{dd_anio}') if accion=='Eliminar' else True

        if st.button('Guardar festivo',type='primary',disabled=not ok,key=f'fest_save_{dd_anio}'):
            nuevo = copy.deepcopy(FESTIVOS_POR_ANIO)
            meta = copy.deepcopy(FESTIVOS_META)
            objetivos = CENTROS if destino == '🌍 TODOS LOS CI' else [destino]
            par = (f.month,f.day)
            cambios = 0
            for ci_obj in objetivos:
                dias = nuevo.setdefault(dd_anio,{}).setdefault(ci_obj,[])
                clave = f'{dd_anio}-{f.month:02d}-{f.day:02d}'
                meta_ci = meta.setdefault(str(dd_anio),{}).setdefault(ci_obj,{})
                if accion=='Añadir':
                    if par not in dias:
                        dias.append(par); dias.sort(); cambios += 1
                    # Permite completar/cambiar el nombre aunque la fecha ya existiese.
                    if comentario.strip():
                        if meta_ci.get(clave) != comentario.strip(): cambios += 1
                        meta_ci[clave] = comentario.strip()
                else:
                    if par in dias:
                        dias.remove(par); cambios += 1
                    if clave in meta_ci:
                        meta_ci.pop(clave,None); cambios += 1
            if not cambios:
                st.info('No hay cambios que guardar.')
            else:
                ambito = 'TODOS LOS CI' if destino == '🌍 TODOS LOS CI' else destino
                detalle = f' · {comentario.strip()}' if comentario.strip() else ''
                if guardar_cambios({RUTA_FESTIVOS:nuevo,RUTA_FESTIVOS_META:meta},
                                   f'{accion} festivo: {ambito}, {f}{detalle}'):
                    st.rerun()

        st.markdown('### 📅 Resumen de festivos por CI')
        st.caption(f'Festivos configurados para {dd_anio}. Los registros antiguos sin descripción se muestran como “Sin descripción”.')
        nombres_dia = ['Lunes','Martes','Miércoles','Jueves','Viernes','Sábado','Domingo']
        centros_resumen = CENTROS if destino == '🌍 TODOS LOS CI' else [destino]
        for ci_res in centros_resumen:
            dias_ci = sorted(FESTIVOS_POR_ANIO.get(dd_anio,{}).get(ci_res,[]))
            with st.expander(f'{ci_res} · {len(dias_ci)} festivo(s)', expanded=(destino != '🌍 TODOS LOS CI')):
                filas=[]
                meta_ci = FESTIVOS_META.get(str(dd_anio),{}).get(ci_res,{})
                for m,d in dias_ci:
                    fd=date(dd_anio,m,d)
                    clave=f'{dd_anio}-{m:02d}-{d:02d}'
                    filas.append({
                        'Fecha':fd.strftime('%d/%m/%Y'),
                        'Día':nombres_dia[fd.weekday()],
                        'Nombre / comentario':meta_ci.get(clave,'Sin descripción')
                    })
                if filas: tabla(filas)
                else: st.caption('No hay festivos configurados para este CI.')
    elif opcion=='Horarios':
        c = st.selectbox('Centro a configurar',CENTROS,index=CENTROS.index(centro) if centro in CENTROS else 0)
        actual = HORARIOS_CI_ANUAL.get(dd_anio,HORARIOS_CI_DEFAULT[dd_anio]).get(c,{})
        st.info('La descripción del horario es informativa. Se mantienen las reglas originales de cálculo de jornada; cambiar el texto no modifica esas reglas. La bolsa de parada sí afecta al cálculo.')
        @st.dialog('Editar horario del CI', width='large')
        def _dialogo_horario_ci():
            with st.form(f'horario_{c}_{dd_anio}'):
                horario = st.text_input('Horario',actual.get('horario',''))
                semanal = st.text_input('Horas semanales (texto)',actual.get('h_sem',''))
                obs = st.text_input('Observaciones',actual.get('obs',''))
                bolsa = st.checkbox('Activar bolsa de parada (+2 h de lunes a jueves)',value=bool(actual.get('bolsa_ini')))
                ini = st.date_input('Inicio',actual.get('bolsa_ini') or date(dd_anio,9,28))
                fin = st.date_input('Fin',actual.get('bolsa_fin') or date(dd_anio,11,2))
                guardar = st.form_submit_button('Guardar horario',type='primary')
            if guardar:
                if bolsa and (fin<ini or ini.year!=dd_anio or fin.year!=dd_anio): st.error('Revisa el rango y el año de la bolsa.'); return
                nuevo = copy.deepcopy(HORARIOS_CI_ANUAL)
                nuevo.setdefault(dd_anio,{})[c]={'horario':horario,'h_sem':semanal,'obs':obs,'bolsa_ini':ini if bolsa else None,'bolsa_fin':fin if bolsa else None}
                if guardar_cambios({RUTA_HORARIOS_CI:nuevo},f'Horario: {c}, {dd_anio}'): st.rerun()
        if st.button('✏️ Editar horario y bolsa de parada',type='primary'):
            _dialogo_horario_ci()
    else:
        c = st.selectbox('Centro a configurar',CENTROS,index=CENTROS.index(centro) if centro in CENTROS else 0)
        valor = float(HLD_ANUAL_POR_ANIO.get(dd_anio,{}).get(c,87.))
        @st.dialog('Configurar horas HLD', width='large')
        def _dialogo_hld_ci():
            with st.form(f'hld_{c}_{dd_anio}'):
                horas = st.number_input('Horas HLD anuales',min_value=0.,max_value=1000.,value=valor,step=.5)
                guardar = st.form_submit_button('Guardar HLD',type='primary')
            if guardar:
                nuevo = copy.deepcopy(HLD_ANUAL_POR_ANIO)
                nuevo.setdefault(dd_anio,{})[c]=horas
                if guardar_cambios({RUTA_HLD_ANUAL:nuevo},f'HLD: {c}, {dd_anio}, {horas:g} h'): st.rerun()
        if st.button('✏️ Modificar HLD anuales',type='primary'):
            _dialogo_hld_ci()

st.markdown("""<style>
/* v17.4 · Enterprise visual system. Presentation only, no data writes. */
[data-testid="stDialog"] [data-testid="stVerticalBlockBorderWrapper"]{border-radius:18px}
[data-testid="stDialog"] [role="dialog"]{border-radius:20px!important;box-shadow:0 24px 90px rgba(12,35,48,.23)!important}
[data-testid="stDialog"] h1,[data-testid="stDialog"] h2{letter-spacing:-.025em;color:#12313d}
[data-testid="stDialog"] [data-testid="stForm"]{background:#f8fafc;border:1px solid #e4ebf0;border-radius:14px;padding:14px}
[data-testid="stDialog"] button[kind="primary"]{border-radius:10px;font-weight:700}
[data-testid="stTabs"] [data-baseweb="tab-list"]{gap:8px;flex-wrap:wrap}
[data-testid="stTabs"] button[data-baseweb="tab"]{border-radius:10px 10px 0 0;padding:9px 16px}
[data-testid="stMetric"]{background:#fff;border:1px solid #e1e9ef;border-radius:12px;padding:13px 15px}
@media(max-width:700px){[data-testid="stDialog"] [role="dialog"]{width:96vw!important;max-width:96vw!important}}
</style>""",unsafe_allow_html=True)

st.markdown("""<style>
/* v17.6: unified enterprise modals and section spacing */
[data-testid="stDialog"] [role="dialog"]{max-height:88vh!important;overflow-y:auto!important;}
[data-testid="stDialog"] [data-testid="stVerticalBlock"]{gap:.75rem;}
[data-testid="stDialog"] [data-testid="stForm"]{box-shadow:none!important;}
[data-testid="stDialog"] [data-testid="stFormSubmitButton"] button{min-height:42px;}
[data-testid="stDialog"] [data-testid="stAlert"]{border-radius:10px;}
[data-testid="stTabs"] [data-baseweb="tab-panel"]{padding-top:16px;}
[data-testid="stExpander"]{border-radius:12px;overflow:hidden;}
@media(min-width:900px){[data-testid="stDialog"] [role="dialog"]{min-width:580px;}}
</style>""",unsafe_allow_html=True)
st.markdown("""<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800;900&display=swap');
:root{--ci-primary:#1265f5;--ci-primary-dark:#0b1220;--ci-bg:#f8fafc;--ci-border:#e5e7eb;--ci-radius:12px}
html,body,.stApp{font-family:'Inter',sans-serif!important}
.stApp{background:#f8fafc!important;color:#0f172a!important}
.block-container{max-width:1500px!important;padding:1.5rem 2.2rem 2rem!important}
[data-testid="stSidebar"]{background:#0b111e!important;border-right:1px solid #202b3b!important;box-shadow:none!important}
[data-testid="stSidebar"] *{color:#cbd5e1!important}
[data-testid="stSidebar"] h1{font-size:1.3rem!important;color:#fff!important;letter-spacing:-.04em!important}
[data-testid="stSidebar"] [data-testid="stImage"]{background:transparent!important;padding:0!important;box-shadow:none!important;max-width:140px}
[data-testid="stSidebar"] .ci-section-label{color:#778397!important;font-size:10px!important;font-weight:700!important;letter-spacing:.06em!important}
[data-testid="stSidebar"] button{background:transparent!important;border:1px solid transparent!important;color:#cbd5e1!important;box-shadow:none!important;text-align:left!important;min-height:41px!important;border-radius:9px!important;font-weight:500!important}
[data-testid="stSidebar"] button:hover{background:#202b3b!important;color:#fff!important}
[data-testid="stSidebar"] button[kind="primary"]{background:#303948!important;color:#fff!important;border:1px solid #384457!important;box-shadow:none!important}
[data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"]>div{background:#182232!important;border:1px solid #354255!important}
[data-testid="stSidebar"] [data-testid="stSelectbox"] label p{color:#a8b5c7!important}
[data-testid="stSidebar"] hr{border-color:#273346!important}
[data-testid="stSidebar"] [data-testid="stCaptionContainer"]{color:#9aa9bd!important}
.block-container>div>div>div>div>h1{color:#0f172a!important}
h1,h2,h3{color:#0f172a!important;letter-spacing:-.035em!important}
.ci-statusbar{background:#fff!important;border:1px solid #e5e7eb!important;border-radius:10px!important;box-shadow:none!important}
.ci-dot{background:#10b981!important;box-shadow:0 0 0 3px #dcfce7!important}
.ci-page-intro .eyebrow{color:#2563eb!important}
.eh-page-head{display:flex;align-items:center;justify-content:space-between;gap:20px;padding:14px 0 18px}
.eh-overline{color:#64748b;font-size:10px;font-weight:750;letter-spacing:.11em;margin-bottom:10px}
.eh-heading{font-size:31px;font-weight:850;color:#101828;letter-spacing:-.05em;line-height:1.2}
.eh-subtitle{color:#64748b;font-size:13px;margin-top:7px}
.eh-page-pill{font-size:12px;color:#475569;font-weight:650;background:white;border:1px solid #e2e8f0;padding:10px 14px;border-radius:10px;white-space:nowrap}
.eh-searchline{display:flex;align-items:center;justify-content:space-between;gap:10px;font-size:11px;font-weight:800;color:#64748b;letter-spacing:.09em;margin:24px 0 12px}
.eh-searchline span{font-size:11px;color:#94a3b8;font-weight:500;letter-spacing:0}
.eh-kpi{background:#fff;border:1px solid #e5e7eb;border-radius:12px;box-shadow:0 3px 10px #0f172a08;padding:17px 21px;min-height:174px;margin-bottom:15px}
.eh-kpi-top{display:flex;align-items:center;justify-content:space-between}
.eh-kpi-icon{display:grid;place-items:center;width:39px;height:39px;border-radius:50%;background:color-mix(in srgb,var(--accent) 12%,white);color:var(--accent);font-size:19px}
.eh-kpi-dots{font-weight:900;color:#0f172a;font-size:20px;letter-spacing:2px}
.eh-kpi-label{font-size:12px;font-weight:700;color:#334155;margin-top:12px}
.eh-kpi-num{font-size:34px;font-weight:850;color:#0f172a;letter-spacing:-.05em;margin-top:4px;line-height:1.15}
.eh-kpi-note{font-size:10px;color:#94a3b8;margin-top:9px;line-height:1.5}
.eh-kpi-note span{color:#16a34a;font-weight:900;font-size:13px}
.eh-panel-heading{display:flex;flex-direction:column;gap:6px;padding:16px 18px 0}
.eh-panel-heading strong{font-size:17px;color:#111827;letter-spacing:-.03em}
.eh-panel-heading span{font-size:11px;color:#94a3b8}
[data-testid="stVegaLiteChart"]{background:white!important;border:1px solid #e5e7eb!important;border-radius:12px!important;padding:10px!important}
.eh-big-percent{font-size:60px;font-weight:850;letter-spacing:-.07em;color:#1265f5;margin:24px 20px 0;line-height:1}
.eh-big-percent span{font-size:26px}
.eh-small-text{font-size:12px;color:#64748b;margin:8px 20px 12px}
.eh-progress{background:#e2e8f0;height:10px;border-radius:10px;margin:0 20px 25px;overflow:hidden}
.eh-progress>div{background:#1265f5;height:100%;border-radius:10px}
.eh-statline{display:flex;justify-content:space-between;border-top:1px solid #e5e7eb;padding:12px 20px;font-size:12px;color:#64748b}
.eh-statline b{color:#0f172a}
.ci-v171-section{background:#fff!important;border:1px solid #e5e7eb!important;border-radius:11px!important;padding:13px 17px!important}
.ci-v171-section strong{color:#111827!important}
.ci-v171-section span{color:#64748b!important}
.home-box,.ci-panel,.ops-card,.ci-v171-kpi,[data-testid="stMetric"]{background:#fff!important;border:1px solid #e5e7eb!important;border-radius:12px!important;box-shadow:0 3px 10px #0f172a08!important}
.stButton>button[kind="primary"]{background:#1265f5!important;border-color:#1265f5!important;color:#fff!important}
.stButton>button[kind="primary"]:hover{background:#0b52ce!important;border-color:#0b52ce!important}
.stButton>button{border-radius:9px!important}
[data-testid="stTabs"] [aria-selected="true"]{color:#1265f5!important}
[data-testid="stDataFrame"]{border-radius:11px!important}
@media(max-width:850px){.block-container{padding:1rem .7rem!important}.eh-page-head{display:block}.eh-page-pill{display:inline-block;margin-top:14px}.eh-heading{font-size:26px}.eh-searchline{display:block}.eh-searchline span{display:block;margin-top:5px}.eh-kpi{min-height:0}}
</style>""",unsafe_allow_html=True)

{'Inicio':render_inicio,'Notificaciones':render_notificaciones,'Mis justificantes':render_mis_justificantes,'Control de ausencias':render_control_ausencias,'Solicitudes':render_solicitudes,'Avisos':render_avisos,'Cuadrante':render_cuadrante,'Técnicos':render_tecnicos,
 'Guardias':render_guardias,'Horas extra':render_he,'Seguimiento CI':render_seguimiento_ci,'Informes':render_informes,'Versiones':render_versiones,'Configuración':render_config}[pagina]()
st.divider()
st.caption('Gestión Técnicos CI · REPSOL · Indra Group / RPECII')




