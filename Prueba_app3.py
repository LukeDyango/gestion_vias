import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import sqlite3
import os
import io
import json
import base64
import uuid
import zipfile
import re
from xml.sax.saxutils import escape as xml_escape
from html import escape as html_escape
from urllib.parse import quote as url_quote
import time
import hmac
import hashlib
import traceback
import numbers
import calendar
import itertools
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo

# Streamlit Cloud corre en UTC: ahora() allá da la hora de Londres, y después de las
# ~20:00 en Chile los reportes quedaban con la fecha del día siguiente. Toda la app usa
# ahora(): hora local de Chile, sin zona (naive) para que las restas y formatos sigan igual.
TZ_CHILE = ZoneInfo("America/Santiago")

def ahora() -> datetime:
    return datetime.now(TZ_CHILE).replace(tzinfo=None)
import openpyxl
import openpyxl.styles
from openpyxl.drawing.image import Image as XLImage
from openpyxl.utils import get_column_letter
from PIL import Image as PILImage, ImageOps
import gspread
from google.oauth2.service_account import Credentials as GoogleCredentials
from streamlit_geolocation import streamlit_geolocation
import altair as alt
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import cm
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, Image as RLImage, Flowable, PageBreak

LOGO_APP_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "logo_app.png")
# Descarga directa del APK: el workflow «Build APK Android» publica en cada Release una copia
# con nombre fijo, así este enlace baja siempre la última versión.
URL_DESCARGA_APK = "https://github.com/LukeDyango/gestion_vias/releases/latest/download/GestionVias.apk"

st.set_page_config(page_title="efe · Trenes & CHILE",
                   page_icon=LOGO_APP_PATH if os.path.exists(LOGO_APP_PATH) else "🚆",
                   layout="centered", initial_sidebar_state="collapsed")

MOBILE_CSS = """
<style>
#MainMenu {visibility: hidden;}
footer {visibility: hidden;}
header[data-testid="stHeader"] {background: transparent; height: 0.5rem;}

.block-container {padding-top: 0.5rem; padding-bottom: 5.5rem; max-width: 460px;}

/* ---- Header (blue app bar) ---- */
.app-header {
    background: #0B3B8A; color: white; display: flex; align-items: center;
    justify-content: space-between; height: 46px; padding: 0 16px; box-sizing: border-box;
}
.app-header.header-solo { border-radius: 14px; }
.app-header.header-right { border-radius: 0 14px 14px 0; }
.app-header .title { font-weight: 700; font-size: 18px; }
.app-header .right-icon { font-size: 17px; opacity: .95; }

/* Flecha atrás + barra de título en una sola fila, a la misma altura, en cualquier pantalla */
.st-key-header_row div[data-testid="stHorizontalBlock"] {
    gap: 0 !important; flex-wrap: nowrap !important; align-items: stretch !important;
}
.st-key-header_row div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"]:first-child {
    flex: 0 0 46px !important; width: 46px !important; min-width: 46px !important; max-width: 46px !important;
}
.st-key-header_row div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"]:last-child {
    flex: 1 1 0 !important; width: auto !important; min-width: 0 !important;
}
.st-key-header_row [data-testid="stVerticalBlock"] { gap: 0 !important; }
.st-key-header_row [data-testid="stElementContainer"], .st-key-header_row .stButton,
.st-key-header_row [data-testid="stMarkdownContainer"], .st-key-header_row [data-testid="stMarkdown"] {
    margin: 0 !important; padding: 0 !important; width: 100% !important;
}
.st-key-header_row .app-header { margin: 0 !important; }
.st-key-btn_back button { width: 46px !important; min-height: 46px !important; }

/* Mapa de condición por PK: grilla de chips que aprovecha todo el ancho del celular */
.st-key-mapa_pk_grid div[data-testid="stHorizontalBlock"] {
    display: grid !important; grid-template-columns: repeat(auto-fill, minmax(48px, 1fr)) !important;
    gap: 6px !important; flex-wrap: unset !important;
}
.st-key-mapa_pk_grid div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] {
    width: auto !important; min-width: 0 !important; flex: none !important;
}
.st-key-mapa_pk_grid [data-testid="stVerticalBlock"], .st-key-mapa_pk_grid [data-testid="stElementContainer"],
.st-key-mapa_pk_grid .stButton { width: 100% !important; min-width: 0 !important; }
.st-key-mapa_pk_grid button { width: 100% !important; min-height: 40px !important; border-radius: 10px !important; }
.mapa-pk-leyenda { display: flex; flex-wrap: wrap; gap: 6px 14px; font-size: 13px; color: #555; margin: 2px 0 10px; }
.mapa-pk-leyenda span::before { content: ""; display: inline-block; width: 11px; height: 11px;
    border-radius: 3px; margin-right: 5px; vertical-align: -1px; background: var(--c); }
.st-key-btn_back button {
    background: #0B3B8A !important; color: white !important; border: none !important;
    border-radius: 14px 0 0 14px !important; font-size: 20px !important; font-weight: 700 !important;
    height: 46px !important; padding: 0 !important; box-shadow: none !important;
}

/* ---- Generic buttons ---- */
div.stButton > button, div.stFormSubmitButton > button, div.stDownloadButton > button {
    border-radius: 10px; padding: 0.6rem 1rem; font-weight: 600; width: 100%; border: 1px solid #dcdfe4;
}

/* ---- Responsive: en pantallas angostas, columnas van una debajo de otra ---- */
@media (max-width: 480px) {
    div[data-testid="stHorizontalBlock"] { flex-wrap: wrap; }
    div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] { min-width: 100% !important; flex: 1 1 100% !important; }
    .st-key-bottom_nav div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] { min-width: 0 !important; flex: 1 1 0 !important; }
    [class*="st-key-accav_"] div[data-testid="stHorizontalBlock"] { flex-wrap: nowrap !important; }
    [class*="st-key-accav_"] div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] { min-width: 0 !important; flex: 1 1 0 !important; }
    [class*="st-key-otbtns_"] div[data-testid="stHorizontalBlock"] { flex-wrap: nowrap !important; }
    [class*="st-key-otbtns_"] div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] { min-width: 0 !important; flex: 1 1 0 !important; }
    [class*="st-key-otbtns_"] button { padding: 0.5rem 0.2rem !important; font-size: 13px !important; }
    [class*="st-key-repbtns_"] div[data-testid="stHorizontalBlock"], .st-key-mr_filtros div[data-testid="stHorizontalBlock"] { flex-wrap: nowrap !important; }
    [class*="st-key-repbtns_"] div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"],
    .st-key-mr_filtros div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] { min-width: 0 !important; flex: 1 1 0 !important; }
    .st-key-cd_nav div[data-testid="stHorizontalBlock"] { flex-wrap: nowrap !important; }
    .st-key-cd_nav div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"] { min-width: 0 !important; }
    .st-key-cd_nav div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"]:first-child { flex: 1 1 0 !important; }
    .st-key-cd_nav div[data-testid="stHorizontalBlock"] > div[data-testid="stColumn"]:last-child { flex: 3 1 0 !important; }
}

/* ---- Home action cards (colored) ---- */
.st-key-btn_crear_aviso button, .st-key-btn_guardar_aviso button,
.st-key-btn_iniciar_ot button, .st-key-btn_aprobar button,
.st-key-btn_guardar_reporte button {
    background: #2FA84F !important; color: #fff !important; border: none !important;
}
.st-key-btn_generar_reporte button { background: #0B3B8A !important; color: #fff !important; border: none !important; }
.st-key-btn_add_trabajo button, .st-key-btn_add_equipo_otro button, .st-key-btn_add_material button, .st-key-btn_ir_control_durmientes button,
.st-key-btn_add_trabajador button { background: #F1F3F6 !important; color: #0B3B8A !important; border: 1px dashed #0B3B8A !important; }
.st-key-btn_backlog_avisos button { background: #0B3B8A !important; color: #fff !important; border: none !important; text-align: left !important; }
.st-key-btn_backlog_ots button { background: #3D7DD9 !important; color: #fff !important; border: none !important; text-align: left !important; }
.st-key-btn_reportes button, .st-key-btn_backup_reportes button, .st-key-btn_preparar_respaldo button { background: #F1F3F6 !important; color: #333 !important; border: 1px solid #dcdfe4 !important; text-align: left !important; }
.st-key-btn_mis_avisos button { background: #0B3B8A !important; color: #fff !important; border: none !important; text-align: left !important; }
.st-key-btn_control_durmientes_terreno button { background: #2FA84F !important; color: #fff !important; border: none !important; text-align: left !important; }
.st-key-cd_siguiente button { background: #0B3B8A !important; color: #fff !important; border: none !important; }
/* Durmientes malos marcados: rojo, como la X de la ficha en papel */
.st-key-cd_pills_box button[kind$="Active"] { background: #DC3545 !important; color: #fff !important; border-color: #DC3545 !important; }
.st-key-cd_pills_box button { min-width: 2.6rem; justify-content: center; font-weight: 700; }
.st-key-btn_mis_reportes button { background: #3D7DD9 !important; color: #fff !important; border: none !important; text-align: left !important; }
.st-key-btn_rechazar button { background: #DC3545 !important; color: #fff !important; border: none !important; }
[class*="st-key-apr_"] button { background: #2FA84F !important; color: #fff !important; border: none !important; }
[class*="st-key-rechazar_"] button { background: #DC3545 !important; color: #fff !important; border: none !important; }
[class*="st-key-observar_"] button { background: #E0A458 !important; color: #fff !important; border: none !important; }
.st-key-btn_observar button { background: #E0A458 !important; color: #fff !important; border: none !important; }
.st-key-btn_cerrar button, .st-key-btn_cerrar_ot button { background: #6c757d !important; color: #fff !important; border: none !important; }

/* ---- Pills / badges ---- */
.pill { display: inline-block; padding: 3px 12px; border-radius: 999px; font-size: 12px; font-weight: 700; }

/* ---- List rows ---- */
.aviso-row { padding: 10px 0; border-bottom: 1px solid #eee; }
.aviso-title { font-weight: 700; font-size: 15px; margin-bottom: 2px; }
.aviso-desc { opacity: .8; font-size: 13.5px; }  /* opacity y no un gris fijo: legible en tema claro y oscuro */
.chips-aprob { margin-top: 6px; display: flex; flex-wrap: wrap; gap: 4px; align-items: center; }
.chip-aprob { display: inline-block; padding: 2px 8px; border-radius: 999px; font-size: 11.5px; font-weight: 600; }
.chip-ok { background: #D4EDDA; color: #155724; }
.chip-espera { background: #FFE8B3; color: #7A5200; }
.chip-cola { background: #E2E3E5; color: #41464B; }
.aprob-nota { font-size: 12px; opacity: .85; margin-top: 3px; }
/* Backlog: «Ver ›» es un enlace con aspecto de botón (ruedita del mouse = pestaña nueva) */
a.ver-link { display: inline-block; margin-top: 4px; padding: 6px 14px; border-radius: 8px; font-size: 14px;
    font-weight: 600; white-space: nowrap; text-decoration: none !important; color: inherit !important;
    border: 1px solid rgba(128, 128, 128, .45); background: transparent; }
a.ver-link:hover { border-color: #3D7DD9; color: #3D7DD9 !important; }
.chip-mal { background: #F8D7DA; color: #842029; }

/* ---- Mis Reportes: tarjetas compactas ---- */
[class*="st-key-repfila_"] { padding: 10px 12px !important; gap: 8px !important; }
[class*="st-key-repfila_"] [data-testid="stMarkdownContainer"] { margin-bottom: 0 !important; }  /* Streamlit le pone -16px */
[class*="st-key-repfila_"] [data-testid="stMarkdownContainer"] p { margin: 0 !important; }
.rep-linea1 { display: flex; justify-content: space-between; align-items: baseline; gap: 8px; }
.rep-id { font-weight: 800; font-size: 16px; }
.rep-fecha { font-size: 13.5px; font-weight: 600; opacity: .85; white-space: nowrap; }
.rep-linea2 { font-size: 12.5px; opacity: .7; margin-top: 1px; }
.rep-item .chips-aprob { margin-top: 5px; }
.rep-nota { font-size: 12.5px; margin-top: 5px; padding: 4px 8px; border-radius: 8px; background: #FFF3CD; color: #664D03; }
[class*="st-key-repbtns_"] div[data-testid="stHorizontalBlock"] { gap: 8px !important; }
[class*="st-key-repbtns_"] button { min-height: 38px !important; padding: 4px 6px !important; font-size: 14px !important; }
[class*="st-key-corr_rep_"] button { background: #0B3B8A !important; color: #fff !important; border: none !important; }
.rep-bloqueado { text-align: center; font-size: 13px; opacity: .65; padding: 9px 0; }
.st-key-mr_filtros div[data-testid="stHorizontalBlock"] { gap: 8px !important; }
.aviso-meta { color: #888; font-size: 12px; margin-top: 4px; }

/* ---- Login ---- */
.st-key-btn_login button { background: #0B3B8A !important; color: #fff !important; border: none !important; }

/* ---- Fixed bottom nav ---- */
.st-key-bottom_nav {
    position: fixed; bottom: 0; left: 0; right: 0; margin: 0 auto; max-width: 460px;
    background: white; border-top: 1px solid #e3e5e8; padding: 4px 4px 12px 4px; z-index: 999;
}
.st-key-bottom_nav div.stButton > button {
    border: none !important; background: transparent !important; color: #6c757d;
    font-weight: 600; font-size: 12px; box-shadow: none !important; padding: 6px 2px !important;
}
.nav-brand { text-align: center; color: #b6bcc4; font-size: 11px; letter-spacing: 1px; padding-top: 2px; }

/* ---- Pie "Desarrollado por" ---- */
.pie-dev { margin: 22px 0 10px 0; padding: 14px 16px; border-radius: 12px; text-align: center;
    background: linear-gradient(135deg, #0B3B8A 0%, #3D7DD9 100%); color: #fff; }
.pie-dev .pie-dev-nombre { font-weight: 700; font-size: 13px; }
.pie-dev .pie-dev-contacto { font-size: 11.5px; opacity: .9; margin-top: 2px; }
.pie-dev .pie-dev-contacto a { color: #fff; text-decoration: underline; }
.st-key-anuncio_apk { margin-top: 18px; padding: 14px; border-radius: 14px;
    background: linear-gradient(135deg, #EAF3FB 0%, #D6E8F8 100%); border: 1px solid #B9D5F0; }
.anuncio-apk { display: flex; align-items: center; gap: 12px; }
.anuncio-apk img { width: 64px; height: 64px; border-radius: 14px; flex: 0 0 64px;
    box-shadow: 0 2px 6px rgba(11,59,138,.25); }
.anuncio-apk-titulo { font-weight: 700; font-size: 15px; color: #0B3B8A; }
.anuncio-apk-texto { font-size: 13px; color: #33476b; margin-top: 2px; line-height: 1.35; }
/* ---- Componente invisible del historial del navegador (botón Atrás) ---- */
.st-key-nav_historial_box { position: absolute; height: 0; overflow: hidden; margin: 0; }
.st-key-btn_footer_whatsapp button {
    background: #25D366 !important; color: #fff !important; border: none !important;
    font-weight: 700 !important; margin-top: 8px !important;
}
</style>
"""
st.markdown(MOBILE_CSS, unsafe_allow_html=True)

# -------------------------
# Base de datos SQLite (independiente de Prueba_app2.py)
# -------------------------
DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "registros_app3.db")

def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn

# Columnas del tercer nivel de validación, específicas por rol (EFE o Supervisor Subcontrato)
AVISO_COLUMNS = [
    "AvisoID", "Activo", "Ubicacion", "Prioridad", "Tipificacion",
    "FechaHora", "Descripcion", "Adjunto", "CreadoPor", "RolCreador",
    "Estado", "OT_Creada", "ValidacionNivel", "RolFinal", "ReporteID",
    "AprobadoSacyr", "ObsSacyr", "FechaValSacyr", "RespValSacyr",
    "AprobadoADI", "ObsADI", "FechaValADI", "RespValADI",
    "AprobadoEFE", "ObsEFE", "FechaValEFE", "RespValEFE",
    "AprobadoSubcontrato", "ObsSubcontrato", "FechaValSubcontrato", "RespValSubcontrato",
    "ObsCierre", "FechaCierre", "CerradoPor",
]

OTS_COLUMNS = ["OTID", "AvisoID", "Activo", "Responsable", "FechaProgramada", "EstadoOT", "FechaCierre", "CerradoPor"]

# Bitácora de cada OT (solo se agregan filas, nunca se borran): qué pasó, qué se hizo y qué
# queda pendiente en cada paso, con evidencia. Sirve para diagnosticar, decidir y mantener.
OT_HISTORIAL_COLUMNS = ["OTID", "AvisoID", "FechaHora", "Usuario", "Perfil", "Accion", "EstadoOT",
                        "QuePaso", "QueSeHizo", "Pendiente", "Fotos"]
# Quién puede cerrar una OT: el cliente. De momento Sacyr, ADI (ITO) y EFE (no el Subcontrato).
ROLES_CIERRAN_OT = ["Sacyr", "ADI (ITO)", "EFE"]
# Responsables de OT (uno por institución). ADI (ITO): "Juan Pérez" es un nombre de EJEMPLO
# puesto a pedido del usuario, hasta que confirme el nombre real.
RESPONSABLES_OT = ["Hugo Dantas (Sacyr)", "Juan Pérez (ADI)", "Mauricio Badilla (EFE)"]

# Control de Durmientes por Collera (Norma NS-01-01-00)
COLLERAS_CSV_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "colleras_catalogo.csv")
DURMIENTES_CSV_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "durmientes_estado_completo.csv")
DURMIENTES_COLUMNS = ["ColleraID", "Posicion", "Estado", "FechaActualizacion", "ReporteID"]
ESTADOS_DURMIENTE = ["Bueno", "Malo", "Nuevo", "Reemplazado"]

def init_db():
    conn = get_db()
    c = conn.cursor()
    c.execute("""CREATE TABLE IF NOT EXISTS activos (
        CodigoActivo TEXT PRIMARY KEY,
        NombreActivo TEXT, Ubicacion TEXT, TipoActivo TEXT
    )""")
    c.execute("""CREATE TABLE IF NOT EXISTS avisos (
        AvisoID TEXT PRIMARY KEY,
        Activo TEXT, Ubicacion TEXT, Prioridad TEXT, Tipificacion TEXT,
        FechaHora TEXT, Descripcion TEXT, Adjunto TEXT, CreadoPor TEXT, RolCreador TEXT,
        Estado TEXT, OT_Creada INTEGER,
        ValidacionNivel TEXT, RolFinal TEXT, ReporteID TEXT,
        AprobadoSacyr INTEGER, ObsSacyr TEXT, FechaValSacyr TEXT, RespValSacyr TEXT,
        AprobadoADI INTEGER, ObsADI TEXT, FechaValADI TEXT, RespValADI TEXT,
        AprobadoEFE INTEGER, ObsEFE TEXT, FechaValEFE TEXT, RespValEFE TEXT,
        AprobadoSubcontrato INTEGER, ObsSubcontrato TEXT, FechaValSubcontrato TEXT, RespValSubcontrato TEXT
    )""")
    c.execute("""CREATE TABLE IF NOT EXISTS ots (
        OTID TEXT PRIMARY KEY,
        AvisoID TEXT, Activo TEXT, Responsable TEXT, FechaProgramada TEXT, EstadoOT TEXT
    )""")
    c.execute("""CREATE TABLE IF NOT EXISTS colleras (
        ColleraID TEXT PRIMARY KEY, PK INTEGER, Collera INTEGER,
        Ubicacion TEXT, KmDesde REAL, KmHasta REAL
    )""")
    # Sin PRIMARY KEY compuesta a propósito: es un historial de cambios (una fila por
    # modificación real), no "última foto" -- cada inspección que cambia un durmiente
    # agrega una fila nueva en vez de sobreescribir la anterior.
    c.execute("""CREATE TABLE IF NOT EXISTS durmientes_estado (
        ColleraID TEXT, Posicion INTEGER, Estado TEXT,
        FechaActualizacion TEXT, ReporteID TEXT
    )""")

    # Catálogo de colleras: geometría prácticamente inmutable, se siembra una sola vez desde
    # el CSV que viaja junto a la app (así sobrevive a que Streamlit Cloud reinicie el disco
    # local, sin depender de Google Sheets para 2404 filas de datos estáticos).
    c.execute("SELECT COUNT(*) FROM colleras")
    if c.fetchone()[0] == 0 and os.path.exists(COLLERAS_CSV_PATH):
        import csv as _csv
        with open(COLLERAS_CSV_PATH, encoding="utf-8") as f:
            filas_colleras = [
                (r["ColleraID"], int(r["PK"]), int(r["Collera"]), r["Ubicacion"],
                 float(r["Km_Desde"]), float(r["Km_Hasta"]))
                for r in _csv.DictReader(f)
            ]
        c.executemany("INSERT OR REPLACE INTO colleras VALUES (?,?,?,?,?,?)", filas_colleras)

    # Migración: agrega columnas nuevas si la tabla avisos ya existía con el esquema anterior (sin romper datos previos)
    c.execute("PRAGMA table_info(avisos)")
    cols_existentes = {row[1] for row in c.fetchall()}
    columnas_nuevas = {
        "RolFinal": "TEXT DEFAULT 'EFE'",
        "ReporteID": "TEXT DEFAULT ''",
        "AprobadoSubcontrato": "INTEGER DEFAULT 0",
        "ObsSubcontrato": "TEXT DEFAULT ''",
        "FechaValSubcontrato": "TEXT DEFAULT ''",
        "RespValSubcontrato": "TEXT DEFAULT ''",
        "ObsCierre": "TEXT DEFAULT ''",
        "FechaCierre": "TEXT DEFAULT ''",
        "CerradoPor": "TEXT DEFAULT ''",
    }
    for col, decl in columnas_nuevas.items():
        if col not in cols_existentes:
            c.execute(f"ALTER TABLE avisos ADD COLUMN {col} {decl}")

    conn.commit()
    conn.close()

def _valores_hoja_sheets_directo(nombre_hoja: str) -> list:
    """Lee todos los valores de una hoja de Google Sheets en UNA sola llamada a la API.
    Lanza excepción si Sheets no está configurado o si la lectura falla: nunca devuelve
    una hoja 'vacía' por un error transitorio (cuota, red), porque el llamador podría
    tomarla como dato real y luego sobreescribir el Sheet con esa tabla vacía."""
    sh = _cliente_sheets()
    if sh is None:
        raise RuntimeError("Google Sheets no está configurado")
    try:
        # UNFORMATTED_VALUE: sin esto, Sheets entrega los números ya "formateados" como
        # texto según el locale de la hoja (chileno: coma decimal) -- ej. "46,644" -- y esa
        # coma se interpreta como separador de miles (asumiendo locale inglés), quedando
        # 46644. UNFORMATTED_VALUE trae el número real de vuelta, sin pasar por texto.
        resp = sh.values_get(f"'{nombre_hoja}'", params={"valueRenderOption": "UNFORMATTED_VALUE"})
    except gspread.exceptions.APIError:
        # Solo si la pestaña de verdad no existe se crea vacía; cualquier otro error se propaga.
        try:
            sh.worksheet(nombre_hoja)
        except gspread.WorksheetNotFound:
            _hoja_sheets(sh, nombre_hoja)
            return [REPORTES_SHEETS[nombre_hoja]]
        raise
    return resp.get("values", [])

@st.cache_data(ttl=300, show_spinner=False)
def _titulos_hojas() -> list:
    """Nombres de las pestañas que existen en el Sheet (cambian muy rara vez)."""
    sh = _cliente_sheets()
    if sh is None:
        raise RuntimeError("Google Sheets no está configurado")
    return [ws.title for ws in sh.worksheets()]

@st.cache_data(ttl=60, show_spinner=False)
def _todas_las_hojas() -> dict:
    """TODAS las hojas de datos de la app en UNA sola llamada a Google (~0,4 s), en vez de
    una llamada por hoja (~0,4 s cada una: una pantalla con 3 hojas tardaba más de 1 s, y
    lo volvía a pagar cada vez que vencía la caché). Caché compartida entre usuarios, 60 s;
    se invalida apenas la app escribe algo. FotosData (pesada) no se incluye."""
    sh = _cliente_sheets()
    if sh is None:
        raise RuntimeError("Google Sheets no está configurado")
    existentes = set(_titulos_hojas())
    nombres = [n for n in REPORTES_SHEETS if n in existentes]
    resp = sh.values_batch_get([f"'{n}'" for n in nombres], params={"valueRenderOption": "UNFORMATTED_VALUE"})
    return {n: vr.get("values", []) for n, vr in zip(nombres, resp.get("valueRanges", []))}

def _valores_hoja_sheets(nombre_hoja: str) -> list:
    """Valores de una hoja desde la lectura conjunta en caché. Si la pestaña todavía no
    existe (p.ej. InspeccionColleras antes de la primera collera), se trata como vacía: se
    crea recién al escribir (_asegurar_hoja)."""
    if nombre_hoja in REPORTES_SHEETS:
        datos = _todas_las_hojas()
        return datos.get(nombre_hoja) or [REPORTES_SHEETS[nombre_hoja]]
    return _valores_hoja_sheets_directo(nombre_hoja)

def _invalidar_cache_sheets():
    _todas_las_hojas.clear()
    _titulos_hojas.clear()

def _fecha_desde_serial(valor):
    """Las filas guardadas por versiones antiguas de la app (modo USER_ENTERED) quedaron
    con las fechas convertidas por Google a número de serie (46235 = 2026-08-01). Con
    UNFORMATTED_VALUE llegan como número: se devuelven al texto 'AAAA-MM-DD[ HH:MM]' que
    usa el resto de la app. Cualquier otro valor se deja tal cual."""
    if isinstance(valor, bool) or not isinstance(valor, (int, float)) or not 20000 <= valor <= 80000:
        return valor
    dt = datetime(1899, 12, 30) + timedelta(days=float(valor))
    if float(valor).is_integer():
        return dt.strftime("%Y-%m-%d")
    return (dt + timedelta(seconds=30)).strftime("%Y-%m-%d %H:%M")

def _valores_a_df(valores: list, columnas: list) -> pd.DataFrame:
    """Convierte la respuesta cruda de Sheets (lista de filas, la primera = encabezados) en
    DataFrame. Sheets omite las celdas vacías al final de cada fila, así que se rellenan."""
    if len(valores) <= 1:
        return pd.DataFrame(columns=columnas)
    headers = [str(h) for h in valores[0]]
    n = len(headers)
    filas = [(list(f) + [""] * n)[:n] for f in valores[1:]]
    df = pd.DataFrame(filas, columns=headers)
    for col in columnas:
        if col not in df.columns:
            df[col] = ""
    for col in df.columns:
        if col.startswith("Fecha"):
            df[col] = df[col].map(_fecha_desde_serial)
    return df

def _leer_hoja_sheets_o_none(nombre_hoja: str, columnas: list, estricto: bool = True, fresco: bool = False):
    """Lee una hoja desde Google Sheets. Devuelve None SOLO si Sheets no está configurado
    (uso local). Si está configurado, la lectura es siempre estricta: si falla, lanza
    excepción -- nunca se cae al SQLite/Excel local, que en la nube puede estar vacío y
    terminaría reescribiendo las hojas reales con esa tabla vacía. (`estricto` se mantiene
    por compatibilidad.) fresco=True salta la caché (p.ej. para el próximo correlativo)."""
    if not _sheets_configurado():
        return None
    lector = _valores_hoja_sheets_directo if fresco else _valores_hoja_sheets
    try:
        return _valores_a_df(lector(nombre_hoja), columnas)
    except ErrorConexionSheets:
        raise
    except Exception as error:
        raise ErrorConexionSheets(f"No se pudo leer la hoja {nombre_hoja} de Google Sheets: {error}") from error

COLUMNAS_BOOL_AVISOS = ["OT_Creada", "AprobadoSacyr", "AprobadoADI", "AprobadoEFE", "AprobadoSubcontrato"]

def normalizar_avisos(df: pd.DataFrame) -> pd.DataFrame:
    """Tipos de la tabla de avisos, vengan de Sheets (texto) o de SQLite (0/1)."""
    df = df.copy()
    for col in AVISO_COLUMNS:  # avisos guardados antes de agregar columnas nuevas (p.ej. ObsCierre)
        if col not in df.columns:
            df[col] = ""
    for col in COLUMNAS_BOOL_AVISOS:
        df[col] = df[col].apply(_a_bool)
    df["RolFinal"] = df["RolFinal"].fillna("EFE").replace("", "EFE")
    return df

def normalizar_ots(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in OTS_COLUMNS:  # OTs guardadas antes de agregar columnas nuevas (FechaCierre, CerradoPor)
        if col not in df.columns:
            df[col] = ""
    return df

def load_avisos(estricto: bool = True, fresco: bool = False):
    """Avisos: Google Sheets es la fuente de verdad cuando está configurado (así los avisos
    creados en Streamlit Cloud sobreviven a que el hosting reinicie el disco local). Si está
    configurado y falla, lanza excepción (nunca cae al SQLite local). Sin Sheets: SQLite."""
    df = _leer_hoja_sheets_o_none("Avisos", AVISO_COLUMNS, fresco=fresco)
    if df is None:
        conn = get_db()
        df = pd.read_sql("SELECT * FROM avisos", conn)
        conn.close()
    return normalizar_avisos(df)

def load_activos():
    conn = get_db()
    df = pd.read_sql("SELECT * FROM activos", conn)
    conn.close()
    return df

def load_ots(estricto: bool = True, fresco: bool = False):
    """OTs: mismo criterio que load_avisos() -- Sheets primero si está configurado, si no SQLite."""
    df = _leer_hoja_sheets_o_none("OTs", OTS_COLUMNS, fresco=fresco)
    if df is None:
        conn = get_db()
        df = pd.read_sql("SELECT * FROM ots", conn)
        conn.close()
    return normalizar_ots(df)

def _valor_comparable(v) -> str:
    """Normaliza un valor a texto para comparar filas venidas de Sheets, SQLite o pandas."""
    if v is None or isinstance(v, bool):
        return "" if v is None else ("1" if v else "0")
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, numbers.Number) and float(v).is_integer():
        return str(int(v))
    return str(v).strip()

def filas_cambiadas(actual: pd.DataFrame, base: pd.DataFrame, clave: str, columnas: list) -> pd.DataFrame:
    """Filas de `actual` que son nuevas o distintas respecto de `base` (por la columna clave)."""
    if actual.empty:
        return actual
    firma = lambda fila: tuple(_valor_comparable(fila.get(c)) for c in columnas)
    base_por_clave = {} if base is None or base.empty else {
        str(f[clave]): firma(f) for _, f in base.iterrows()}
    cambiadas = [i for i, f in actual.iterrows() if base_por_clave.get(str(f[clave])) != firma(f)]
    return actual.loc[cambiadas]

def fusionar_cambios(fresca: pd.DataFrame, cambios: pd.DataFrame, clave: str, columnas: list) -> pd.DataFrame:
    """Aplica solo las filas cambiadas por esta sesión sobre la tabla fresca de Sheets:
    reemplaza las existentes (por clave) y agrega las nuevas al final."""
    fresca = fresca.reindex(columns=columnas).reset_index(drop=True)
    cambios = cambios.reindex(columns=columnas)
    posiciones = {str(k): i for i, k in enumerate(fresca[clave])}
    nuevas = []
    for _, fila in cambios.iterrows():
        i = posiciones.get(str(fila[clave]))
        if i is None:
            nuevas.append(fila)
        else:
            fresca.loc[i, columnas] = fila[columnas].values
    if nuevas:
        fresca = pd.concat([fresca, pd.DataFrame(nuevas, columns=columnas)], ignore_index=True)
    return fresca

def _guardar_tabla_compartida(clave_estado: str, nombre_hoja: str, clave: str, columnas: list,
                              cargador, normalizar, preparar) -> None:
    """Guarda Avisos u OTs sin pisar a otros usuarios. Antes se reescribía la hoja entera
    desde la sesión de cada uno (con hasta 60 s de antigüedad por la caché): si Sacyr y ADI
    aprobaban dos avisos distintos casi a la vez, una aprobación se perdía. Ahora:
    1) se lee la hoja fresca (sin caché, estricta); 2) se calculan las filas que cambió ESTA
    sesión respecto de la copia base cargada; 3) solo esas se aplican sobre la fresca;
    4) se escribe el resultado y se actualizan la sesión y la base."""
    actual = st.session_state[clave_estado]
    base = st.session_state.get(f"_base_{clave_estado}")
    try:
        fresca = cargador(fresco=True)
    except Exception as error:
        raise ErrorGuardadoSheets(f"No se pudo leer {nombre_hoja} antes de guardar: {error}") from error
    if base is None:  # sin copia base (no debería pasar): se compara contra lo fresco
        base = fresca
    cambios = filas_cambiadas(actual, base, clave, columnas)
    resultado = normalizar(fusionar_cambios(fresca, cambios, clave, columnas))
    df = preparar(resultado)
    conn = get_db()
    df.to_sql(nombre_hoja.lower(), conn, if_exists="replace", index=False)
    conn.commit()
    conn.close()
    _sincronizar_tabla_sheets(nombre_hoja, df.values.tolist())  # lanza ErrorGuardadoSheets si falla
    st.session_state[clave_estado] = resultado
    st.session_state[f"_base_{clave_estado}"] = resultado.copy()

def _preparar_avisos_escritura(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    for col in COLUMNAS_BOOL_AVISOS:
        df[col] = df[col].apply(_a_bool).astype(int)
    return df.reindex(columns=AVISO_COLUMNS).fillna("")

def save_all_avisos():
    _guardar_tabla_compartida("avisos", "Avisos", "AvisoID", AVISO_COLUMNS, load_avisos, normalizar_avisos,
                              _preparar_avisos_escritura)

def save_all_ots():
    _guardar_tabla_compartida("ots", "OTs", "OTID", OTS_COLUMNS, load_ots, normalizar_ots,
                              lambda df: df.reindex(columns=OTS_COLUMNS).fillna(""))

# -------------------------
# Control de Durmientes por Collera (catálogo geométrico + estado real)
# -------------------------
def cargar_colleras_de_pk(pk: int) -> list:
    conn = get_db()
    filas = conn.execute(
        "SELECT ColleraID, PK, Collera, Ubicacion, KmDesde, KmHasta FROM colleras WHERE PK=? ORDER BY Collera",
        (pk,)).fetchall()
    conn.close()
    return [dict(f) for f in filas]

def cargar_todas_colleras() -> pd.DataFrame:
    conn = get_db()
    df = pd.read_sql("SELECT * FROM colleras", conn)
    conn.close()
    return df

def load_durmientes_estado(estricto: bool = False) -> pd.DataFrame:
    """Estado real de los durmientes: Google Sheets es la fuente de verdad si está
    configurado (así las inspecciones de terreno sobreviven a un reinicio de Streamlit
    Cloud), si no se usa el SQLite local -- mismo criterio que load_avisos()/load_ots()."""
    df = _leer_hoja_sheets_o_none("DurmientesEstado", DURMIENTES_COLUMNS, estricto)
    if df is None:
        conn = get_db()
        try:
            df = pd.read_sql("SELECT * FROM durmientes_estado", conn)
        except Exception:
            df = pd.DataFrame(columns=DURMIENTES_COLUMNS)
        conn.close()
    if not df.empty:
        df["Posicion"] = df["Posicion"].apply(lambda v: int(_num(v)))
    return df

def _seed_durmientes_estado_inicial() -> pd.DataFrame:
    """La primera vez que corre la app (tabla/hoja de estado todavía vacía), siembra las
    pocas colleras que el catastro ya trae con datos reales -- igual criterio que colleras,
    pero acá NO se reintenta en cada init: solo corre mientras el estado esté vacío, para
    no pisar inspecciones de terreno ya guardadas con el dato original del Excel."""
    if not os.path.exists(DURMIENTES_CSV_PATH):
        return pd.DataFrame(columns=DURMIENTES_COLUMNS)
    import csv as _csv
    filas = []
    with open(DURMIENTES_CSV_PATH, encoding="utf-8") as f:
        for r in _csv.DictReader(f):
            for pos in range(1, 24):
                val = r.get(f"D{pos}")
                if val:
                    filas.append({
                        "ColleraID": r["ColleraID"], "Posicion": pos, "Estado": val,
                        "FechaActualizacion": "", "ReporteID": "SEED-CATASTRO",
                    })
    return pd.DataFrame(filas, columns=DURMIENTES_COLUMNS)

def save_all_durmientes_estado():
    df = st.session_state.durmientes_estado.copy()
    if not df.empty:
        df = df[DURMIENTES_COLUMNS]
    conn = get_db()
    conn.execute("DELETE FROM durmientes_estado")
    if not df.empty:
        conn.executemany("INSERT INTO durmientes_estado VALUES (?,?,?,?,?)", df.values.tolist())
    conn.commit()
    conn.close()
    _sincronizar_tabla_sheets("DurmientesEstado", df.values.tolist() if not df.empty else [])

def _estado_vigente(df_estado: pd.DataFrame) -> pd.DataFrame:
    """durmientes_estado es un historial de cambios (una fila por modificación real), no
    'última foto'. Esta función deja solo la fila más reciente de cada (ColleraID,
    Posicion) -- el estado vigente -- para usar en cumplimiento normativo y en el
    formulario. Desempate estable por orden de inserción si dos cambios cayeron en el
    mismo minuto (FechaActualizacion solo tiene precisión de minuto)."""
    if df_estado.empty:
        return df_estado
    df = df_estado.copy()
    df["_orden"] = range(len(df))
    df = df.sort_values(["FechaActualizacion", "_orden"])
    return df.groupby(["ColleraID", "Posicion"], as_index=False).tail(1).drop(columns="_orden")

def _estados_por_collera(df_estado_vigente: pd.DataFrame) -> dict:
    """{ColleraID: {posición: estado}} a partir del estado vigente, en una sola pasada
    (en vez de filtrar el DataFrame una vez por cada una de las 2404 colleras)."""
    resultado = {}
    if df_estado_vigente.empty:
        return resultado
    for cid, pos, est in zip(df_estado_vigente["ColleraID"], df_estado_vigente["Posicion"], df_estado_vigente["Estado"]):
        if est:
            resultado.setdefault(str(cid), {})[int(_num(pos))] = est
    return resultado

def cargar_estado_collera(collera_id: str) -> dict:
    return _estados_por_collera(_estado_vigente(st.session_state.durmientes_estado)).get(str(collera_id), {})

# Estados generales que cuentan como incumplimiento / como falta de datos (igual que el
# Dashboard del Excel: "No Cumple" + "No Cumple (racha)"; "Sin Inspeccionar" + "Inspección Incompleta").
ESTADOS_NO_CUMPLE = ("No Cumple", "No Cumple (racha)")
ESTADOS_SIN_DATOS = ("Sin Inspeccionar", "Inspección Incompleta")

def es_curva(ubicacion) -> bool:
    """Igual que el Excel de control (columna AJ: IF(C12="Curva", ...)): solo la ubicación
    exactamente 'Curva' usa el límite de racha de curva (máx. 2 'Malo' seguidos). Las demás
    ('Curva < 1000', 'Principio Curva > 1000', etc.) se evalúan como recta (máx. 3), tal
    como lo hace el Excel -- decisión confirmada por el usuario. La comparación de Excel
    no distingue mayúsculas."""
    return str(ubicacion or "").lower() == "curva"

def evaluar_secuencia(secuencia: list, ubicacion: str) -> dict:
    """Misma lógica que las columnas AA:AK de la hoja 'Control Durmientes' del Excel
    (Norma NS-01-01-00, puntos 6.5.3 y 6.5.4). `secuencia` = estados de D1..D23
    (None o "" = posición no inspeccionada; NO se asume 'Bueno')."""
    secuencia = [(e or None) for e in secuencia]
    total_registrado = sum(1 for e in secuencia if e)                    # AA
    n_buenos = secuencia.count("Bueno")                                   # AB
    n_malos = secuencia.count("Malo")                                     # AC
    n_nuevos = secuencia.count("Nuevo")                                   # AD
    n_reempl = secuencia.count("Reemplazado")                             # AE
    efectivos = n_buenos + n_nuevos + n_reempl                            # AF
    pct_renov = (n_nuevos + n_reempl) / total_registrado if total_registrado else 0.0  # AG

    # Racha de 'Malo' consecutivos: una posición en blanco corta la racha (AH del Excel).
    racha, racha_max = 0, 0
    for e in secuencia:
        racha = racha + 1 if e == "Malo" else 0
        racha_max = max(racha_max, racha)
    limite_racha = 2 if es_curva(ubicacion) else 3

    if total_registrado == 0:                                             # AI
        min_efectivos = "Sin datos"
    elif total_registrado < 10:
        min_efectivos = "Incompleto"
    else:
        min_efectivos = "Sí" if efectivos >= 10 else "No"

    if total_registrado == 0:                                             # AJ
        racha_consec = "Sin datos"
    else:
        racha_consec = "No" if racha_max > limite_racha else "Sí"

    if racha_consec == "No":                                              # AK
        estado_general = "No Cumple (racha)"
    elif total_registrado == 0:
        estado_general = "Sin Inspeccionar"
    elif total_registrado < 10:
        estado_general = "Inspección Incompleta"
    elif min_efectivos == "Sí":
        estado_general = "Cumple"
    else:
        estado_general = "No Cumple"

    return {
        "total_registrado": total_registrado, "n_buenos": n_buenos, "n_malos": n_malos,
        "n_nuevos": n_nuevos, "n_reempl": n_reempl, "efectivos": efectivos,
        "pct_renovacion": pct_renov, "racha_max": racha_max, "limite_racha": limite_racha,
        "min_efectivos": min_efectivos, "racha_consec": racha_consec, "estado_general": estado_general,
    }

def evaluar_collera(collera_id: str, ubicacion: str, df_estado_vigente: pd.DataFrame | None = None,
                    estados_por_collera: dict | None = None) -> dict:
    """Evalúa una collera con su estado vigente. Para loops grandes (las 2404 colleras)
    pasar `estados_por_collera` ya calculado con _estados_por_collera()."""
    if estados_por_collera is None:
        if df_estado_vigente is None:
            df_estado_vigente = _estado_vigente(st.session_state.durmientes_estado)
        estados_por_collera = _estados_por_collera(df_estado_vigente)
    estados = estados_por_collera.get(str(collera_id), {})
    return evaluar_secuencia([estados.get(p) for p in range(1, 24)], ubicacion)

def _evaluar_todas_colleras() -> list:
    """[(fila del catálogo, evaluación)] de las 2404 colleras con el estado vigente. Se
    calcula una sola vez mientras el historial no cambie (antes la pantalla Durmientes lo
    calculaba dos veces por cada clic)."""
    df_estado = st.session_state.durmientes_estado
    firma = (len(df_estado), tuple(df_estado.iloc[-1].astype(str)) if len(df_estado) else ())
    memo = st.session_state.get("_memo_eval_colleras")
    if memo and memo[0] == firma:
        return memo[1]
    df_colleras = cargar_todas_colleras()
    estados = _estados_por_collera(_estado_vigente(df_estado))
    resultado = [(row, evaluar_collera(row["ColleraID"], row["Ubicacion"], estados_por_collera=estados))
                 for _, row in df_colleras.iterrows()]
    st.session_state._memo_eval_colleras = (firma, resultado)
    return resultado

def resumen_global_durmientes() -> dict:
    resultados = [ev for _, ev in _evaluar_todas_colleras()]
    cumplen = sum(1 for r in resultados if r["estado_general"] == "Cumple")
    no_cumplen = sum(1 for r in resultados if r["estado_general"] in ESTADOS_NO_CUMPLE)
    sin_datos = sum(1 for r in resultados if r["estado_general"] in ESTADOS_SIN_DATOS)
    evaluables = cumplen + no_cumplen
    pct_cumplimiento = (cumplen / evaluables * 100) if evaluables else 0.0
    tot = {k: sum(r[k] for r in resultados) for k in ("total_registrado", "n_buenos", "n_malos", "n_nuevos", "n_reempl")}
    pct_renov_global = ((tot["n_nuevos"] + tot["n_reempl"]) / tot["total_registrado"] * 100) if tot["total_registrado"] else 0.0
    return {"total": len(resultados), "cumplen": cumplen, "no_cumplen": no_cumplen,
            "sin_datos": sin_datos, "pct_cumplimiento": pct_cumplimiento,
            "total_buenos": tot["n_buenos"], "total_malos": tot["n_malos"], "total_nuevos": tot["n_nuevos"],
            "total_reempl": tot["n_reempl"], "pct_renov_global": pct_renov_global}

def resumen_por_pk() -> list:
    """Una fila por PK: n° colleras, evaluadas, estado del km (Bueno/Regular/Malo/Sin Datos)."""
    por_pk = {}
    for row, ev in _evaluar_todas_colleras():
        por_pk.setdefault(int(row["PK"]), []).append(ev)
    filas = []
    for pk in sorted(por_pk):
        evals = por_pk[pk]
        n_total = len(evals)
        n_con_datos = sum(1 for e in evals if e["total_registrado"] > 0)
        n_no_cumplen = sum(1 for e in evals if e["estado_general"] in ESTADOS_NO_CUMPLE)
        if n_con_datos == 0:
            estado_km = "Sin Datos"
        elif n_no_cumplen > 0:
            estado_km = "Malo"
        elif n_con_datos < n_total / 2:
            estado_km = "Regular"
        else:
            estado_km = "Bueno"
        tot_reg = sum(e["total_registrado"] for e in evals)
        n_nue_reem = sum(e["n_nuevos"] + e["n_reempl"] for e in evals)
        filas.append({"PK": int(pk), "N° Colleras": n_total, "Con datos": n_con_datos,
                      "Total Durm.": tot_reg,
                      "Buenos": sum(e["n_buenos"] for e in evals), "Malos": sum(e["n_malos"] for e in evals),
                      "Nuevos": sum(e["n_nuevos"] for e in evals), "Reempl.": sum(e["n_reempl"] for e in evals),
                      "% Renov.": round(n_nue_reem / tot_reg * 100, 1) if tot_reg else 0.0,
                      "No cumplen": n_no_cumplen, "Estado KM": estado_km})
    return filas

# Columnas de la foto de cada inspección de collera (pantalla Control de Durmientes): la
# misma fila que la hoja 'Control Durmientes' del Excel (D1..D23 + columnas calculadas),
# más quién la registró. El Reporte Diario de ese día/usuario las incluye en su PDF/Excel.
INSPECCION_COLUMNS = (
    ["ReporteID", "Fecha", "ColleraID", "PK", "Collera", "Ubicacion"]
    + [f"D{p}" for p in range(1, 24)]
    + ["TotalRegistrado", "Buenos", "Malos", "Nuevos", "Reemplazados", "Efectivos",
       "PctRenovacion", "MinEfectivos", "RachaConsec", "EstadoGeneral", "Usuario"]
)

def fila_inspeccion(reporte_id: str, fecha_str: str, collera: dict, secuencia: list, usuario: str = "") -> list:
    ev = evaluar_secuencia(secuencia, collera["Ubicacion"])
    return ([reporte_id, fecha_str, collera["ColleraID"], int(collera["PK"]), int(collera["Collera"]), collera["Ubicacion"]]
            + [e or "" for e in secuencia]
            + [ev["total_registrado"], ev["n_buenos"], ev["n_malos"], ev["n_nuevos"], ev["n_reempl"],
               ev["efectivos"], round(ev["pct_renovacion"], 4), ev["min_efectivos"], ev["racha_consec"],
               ev["estado_general"], usuario])

def filas_cambios_durmientes(reporte_id: str, fecha_str: str, secuencias: dict) -> list:
    """Filas nuevas para el historial DurmientesEstado: {ColleraID: [23 estados]}. Solo
    agrega las posiciones que cambian respecto al estado vigente (no ensucia el historial
    con 'confirmaciones' sin cambio) y nunca sobreescribe filas anteriores, para poder
    auditar cuándo y en qué reporte cambió cada durmiente. En blanco = no tocar."""
    vigente = _estados_por_collera(_estado_vigente(st.session_state.durmientes_estado))
    filas = []
    for collera_id, secuencia in secuencias.items():
        previos = vigente.get(str(collera_id), {})
        for pos, estado in enumerate(secuencia, start=1):
            if estado and estado != previos.get(pos):
                filas.append([collera_id, pos, estado, fecha_str, reporte_id])
    return filas

def persistir_cambios_durmientes_local(filas: list):
    """Tras guardar en Sheets (con guardar_bloques), refleja los cambios en la sesión y en
    el SQLite local. Se AGREGAN filas en vez de reescribir todo el historial."""
    if not filas:
        return
    st.session_state.durmientes_estado = pd.concat(
        [st.session_state.durmientes_estado, pd.DataFrame(filas, columns=DURMIENTES_COLUMNS)], ignore_index=True)
    conn = get_db()
    conn.executemany("INSERT INTO durmientes_estado VALUES (?,?,?,?,?)", filas)
    conn.commit()
    conn.close()

# -------------------------
# Reporte Diario (Personal Terreno) - base de datos en Excel
# -------------------------
REPORTES_XLSX_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "reportes_diarios.xlsx")
FOTOS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fotos_reportes")

REPORTES_SHEETS = {
    "Reportes": ["ReporteID", "Fecha", "GrupoVia", "Usuario", "Observaciones", "FechaCreacion", "Ubicacion"],
    "Trabajos": ["ReporteID", "Actividad", "ColleraDesdeID", "ColleraHastaID", "KmDesde", "KmHasta", "Unidad", "Cantidad", "Hombres", "HH"],
    "Equipos": ["ReporteID", "Equipo", "Cantidad"],
    "Materiales": ["ReporteID", "Material", "Cantidad", "Estado"],
    "Asistencia": ["ReporteID", "Trabajador", "Cargo", "Estado", "HoraIngreso", "HoraSalida", "HorasExtras"],
    "Fotos": ["ReporteID", "NombreArchivo", "RutaArchivo"],
    "PlanMensual": ["Actividad", "Unidad", "Anio", "Mes", "CantidadPlanificada"],
    "Avisos": AVISO_COLUMNS,
    "OTs": OTS_COLUMNS,
    "DurmientesEstado": DURMIENTES_COLUMNS,
    "InspeccionColleras": INSPECCION_COLUMNS,
    "OTHistorial": OT_HISTORIAL_COLUMNS,
}

DIAS_ES = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]

def horas_jornada_por_fecha(fecha) -> int:
    wd = fecha.weekday()  # Lunes=0 ... Domingo=6
    if wd in (0, 1):
        return 9
    if wd in (2, 3, 4):
        return 8
    return 6

ACTIVIDADES_TRABAJO = [
    "Inspección Vía",
    "Inspección de Desviador",
    "Reemplazo de Durmientes Común",
    "Mantenimiento de geometría vía",
    "Reposición elementos enrrieladura - Eclisas",
    "Reposición elementos enrrieladura - Pernos",
    "Reposición elementos enrrieladura - Tirafondos",
    "Mantenimiento de Desviador",
    "Mantenimiento de Desvíos",
    "Mantenimiento Cruce a Nivel",
    "Mantenimiento de Cruce peatonal",
    "Mantenimiento de alcantarillas",
    "Mantenimiento de cunetas",
    "Reparación/Reposición de Señalización Pare",
    "Reparación/Reposición de Señal Cruce Pito",
    "Reparación/Reposición de Baliza PK",
    "Control vegetación y retiro de desechos",
    "Otras actividades",
]

UNIDADES_TRABAJO = ["Kmv", "Und", "mlv", "H-H"]

MESES_ES = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre",
]

EQUIPOS_CATALOGO = [
    "Cortadora de Rieles", "Generador Eléctrico", "Llave de Impacto", "Motosierra", "Taladro Industrial",
    "Bandeja", "Regla Nivel Trocha", "Gatas Alza Vías", "Grupo Bateo Universal", "Perforadora de Rieles",
    "Equipo de Iluminación", "Desbrozadora", "Desbrozadora de Altura", "Arriendo Radio comunicaciones",
    "Vehículo de transporte de personal", "Camión Pluma HiRail",
]

MATERIALES_CATALOGO = [
    "Sujeciones clip", "Silla tipo Pandroll", "Silla re 115 doble pestaña riel", "Tirafondo un2",
    "Tirafondo un5", "Eclisas planchuela tipo X", "Pernos rieleros tipo X", "Perno 19x300mm",
    "Señalética Vial de Cruces a Nivel y ferroviaria", "Grasa grafitada", "Asfalto en frío en cruce a nivel",
    "Durmientes de madera impregnada", "Otro (especificar)",
]

ESTADOS_MATERIAL = ["Buen Estado", "Mal Estado"]

CARGOS_TRABAJADOR = ["Jefe de Grupo", "Ayudante", "Chofer", "P5.1", "Operario Vía", "Otro"]

GRUPOS_VIA = ["01", "02", "03", "04", "05"]

# -------------------------
# Google Sheets: histórico durable (sobrevive reinicios del hosting).
# El Excel local se mantiene igual, para las descargas del momento; Sheets es
# la fuente de verdad cuando está configurada en Secrets ([google_sheets] ...).
# -------------------------
GOOGLE_SHEETS_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

class ErrorConexionSheets(RuntimeError):
    """Google Sheets está configurado pero no se pudo conectar o leer."""

class ErrorGuardadoSheets(RuntimeError):
    """Google Sheets está configurado y el cambio NO quedó guardado (hay que reintentar)."""

def _sheets_configurado() -> bool:
    """True si Secrets trae [google_sheets] con sheet_id y credenciales. Distingue el uso
    local legítimo (sin Sheets: SQLite/Excel) de una falla de conexión (Sheets configurado
    pero caído), que NUNCA debe hacer caer la app a datos locales: en la nube están vacíos y
    al guardar se reescribirían las hojas con esa tabla vacía."""
    try:
        gs = st.secrets["google_sheets"]
        return bool(gs["sheet_id"]) and bool(dict(gs["credentials"]))
    except Exception:
        return False

@st.cache_resource(show_spinner=False)
def _cliente_sheets():
    """Conecta con el Google Sheet configurado en Secrets. Devuelve None solo si Sheets NO
    está configurado. Si está configurado y la conexión falla, lanza ErrorConexionSheets:
    cache_resource no guarda excepciones, así que se reintenta en la próxima llamada (antes
    se guardaba None y la app quedaba en modo local hasta reiniciar el servidor)."""
    if not _sheets_configurado():
        return None
    try:
        creds = GoogleCredentials.from_service_account_info(
            dict(st.secrets["google_sheets"]["credentials"]), scopes=GOOGLE_SHEETS_SCOPES)
        return gspread.authorize(creds).open_by_key(st.secrets["google_sheets"]["sheet_id"])
    except Exception as error:
        raise ErrorConexionSheets(f"No se pudo conectar con Google Sheets: {error}") from error

def _asegurar_hoja(spreadsheet, nombre_hoja: str, headers: list | None = None):
    """Devuelve (worksheet, encabezados reales de la fila 1), creando la pestaña si no
    existe. Si el esquema creció (p.ej. se agregó una columna nueva) y esta hoja ya
    existía en el Sheet real, agrega los encabezados faltantes al final -- ampliando
    primero la grilla: antes no se ampliaba, Google rechazaba la columna nueva con
    'exceeds grid limits' y ese error, silenciado, hacía perder filas enteras (así se
    perdieron las actividades del RPT-00014 en la hoja Trabajos)."""
    headers = headers or REPORTES_SHEETS[nombre_hoja]
    try:
        ws = spreadsheet.worksheet(nombre_hoja)
    except gspread.WorksheetNotFound:
        ws = spreadsheet.add_worksheet(title=nombre_hoja, rows=2000, cols=max(len(headers), 10))
        ws.update(values=[headers], range_name="A1", value_input_option="RAW")
        return ws, list(headers)
    header_row = [str(h) for h in ws.row_values(1)]
    faltantes = [h for h in headers if h not in header_row]
    if faltantes:
        nuevo_header = header_row + faltantes
        if len(nuevo_header) > ws.col_count:
            ws.resize(cols=len(nuevo_header))
        ws.update(values=[nuevo_header], range_name="A1", value_input_option="RAW")
        header_row = nuevo_header
    return ws, header_row

def _hoja_sheets(spreadsheet, nombre_hoja: str, headers: list | None = None):
    return _asegurar_hoja(spreadsheet, nombre_hoja, headers)[0]

@st.cache_resource(ttl=600, show_spinner=False)
def _preparar_hojas_cache(nombres: tuple) -> dict:
    """Estructura de las hojas (worksheet + encabezados) en caché 10 min: al guardar
    colleras una tras otra, cada guardado queda en 1 sola llamada a Google (la escritura)."""
    return _preparar_hojas(_cliente_sheets(), list(nombres))

def _preparar_hojas(spreadsheet, nombres: list) -> dict:
    """{nombre: (worksheet, encabezados reales)} para varias hojas con 2 llamadas a la API
    en total (en vez de 2 por hoja). Solo si falta una hoja o columnas usa _asegurar_hoja."""
    existentes = {ws.title: ws for ws in spreadsheet.worksheets()}
    presentes = [n for n in nombres if n in existentes]
    encabezados = {}
    if presentes:
        resp = spreadsheet.values_batch_get([f"'{n}'!1:1" for n in presentes])
        for n, vr in zip(presentes, resp.get("valueRanges", [])):
            encabezados[n] = [str(h) for h in (vr.get("values") or [[]])[0]]
    resultado = {}
    for n in nombres:
        header = encabezados.get(n)
        if n in existentes and header is not None and all(h in header for h in REPORTES_SHEETS[n]):
            resultado[n] = (existentes[n], header)
        else:
            resultado[n] = _asegurar_hoja(spreadsheet, n)
    return resultado

def _fila_por_encabezado(fila: list, headers_app: list, header_real: list) -> list:
    """Reordena una fila (en el orden de REPORTES_SHEETS) según el orden REAL de las
    columnas de la hoja. Hojas creadas por versiones antiguas de la app tienen otro orden
    (p.ej. Trabajos: KmDesde antes que ColleraDesdeID); escribir por posición dejaba los
    datos en columnas equivocadas."""
    valores = dict(zip(headers_app, fila))
    return [valores.get(h, "") for h in header_real]

def _celda_api(v) -> dict:
    """Celda para la API batchUpdate. stringValue se guarda literal (como RAW): no se
    reinterpreta con el locale chileno ni como fórmula."""
    v = _celda_sheets(v)
    if isinstance(v, bool):
        return {"userEnteredValue": {"boolValue": v}}
    if isinstance(v, numbers.Number):
        return {"userEnteredValue": {"numberValue": float(v)}}
    if v == "":
        return {}
    return {"userEnteredValue": {"stringValue": str(v)}}

# -------------------------
# Escritura segura de Excel (descargas que Excel abría pidiendo «reparar»)
# -------------------------
_CARACTERES_ILEGALES_XLSX = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")

def _limpiar_valor(v):
    """Valor apto para una celda de Excel: None/NaN → "", numpy → Python, fechas pandas →
    texto, sin caracteres de control (no válidos en XML) y como máximo 32.000 caracteres."""
    if v is None:
        return ""
    if hasattr(v, "item") and not isinstance(v, (str, bytes)):  # tipos numpy
        try:
            v = v.item()
        except Exception:
            pass
    if isinstance(v, (pd.Timestamp, datetime, date)):
        return str(v)
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    if isinstance(v, str):
        return _CARACTERES_ILEGALES_XLSX.sub("", v)[:32000]
    return v

def _agregar_fila(ws, fila):
    """ws.append seguro. openpyxl guarda como FÓRMULA todo texto que empieza con «=» (una
    observación como «=1+», una ubicación «=km 3»...): si la fórmula es inválida, Excel
    abre el archivo pidiendo «reparar». Acá esos textos se fuerzan a texto ("s")."""
    valores = [_limpiar_valor(v) for v in fila]
    ws.append(valores)
    for celda, valor in zip(ws[ws.max_row], valores):
        if isinstance(valor, str) and valor.startswith("="):
            celda.value = valor
            celda.data_type = "s"

def _validar_xlsx(datos: bytes) -> bool:
    """True si el archivo se puede volver a abrir (si no, está corrupto)."""
    try:
        openpyxl.load_workbook(io.BytesIO(datos))
        return True
    except Exception as error:
        print(f"[ERROR Excel inválido] {type(error).__name__}: {error}", flush=True)
        return False

def _agregar_filas_excel_local(bloques: dict):
    init_reportes_excel()
    wb = openpyxl.load_workbook(REPORTES_XLSX_PATH)
    for nombre_hoja, filas in bloques.items():
        ws_local = wb[nombre_hoja]
        header_real = [c.value for c in ws_local[1]]
        for fila in filas:
            _agregar_fila(ws_local, _fila_por_encabezado(fila, REPORTES_SHEETS[nombre_hoja], header_real))
    wb.save(REPORTES_XLSX_PATH)

def _reporte_ya_guardado(reporte_id: str) -> bool:
    try:
        df = _leer_hoja_sheets_o_none("Reportes", REPORTES_SHEETS["Reportes"], estricto=True, fresco=True)
    except Exception:
        return False
    return df is not None and str(reporte_id) in set(df["ReporteID"].astype(str))

def guardar_bloques(bloques: dict) -> bool:
    """Agrega filas a varias hojas a la vez: {nombre_hoja: [filas en orden REPORTES_SHEETS]}.
    En Google Sheets van TODAS en un solo batchUpdate, que Google aplica completo o no
    aplica nada: un reporte ya no puede quedar a medias (cabecera guardada y actividades
    perdidas). Reintenta 3 veces. Devuelve False si no quedó guardado de forma durable,
    para que el llamador avise y NO limpie el formulario (así no se pierde lo ingresado).
    El Excel local se escribe después, solo como copia para descargas del momento."""
    bloques = {h: f for h, f in bloques.items() if f}
    if not bloques:
        return True
    configurado = _sheets_configurado()
    if configurado:
        reporte_id = bloques["Reportes"][0][0] if "Reportes" in bloques else None
        ok = False
        for intento in range(3):
            if intento and reporte_id and _reporte_ya_guardado(reporte_id):
                ok = True  # el intento anterior sí llegó a Google, solo falló la respuesta
                break
            try:
                sh = _cliente_sheets()  # dentro del try: si no conecta, cuenta como intento fallido
                requests = []
                if intento:  # si el primer intento falló, la estructura en caché pudo quedar vieja
                    _preparar_hojas_cache.clear()
                hojas = _preparar_hojas_cache(tuple(bloques))
                for nombre_hoja, filas in bloques.items():
                    ws, header_real = hojas[nombre_hoja]
                    requests.append({"appendCells": {
                        "sheetId": ws.id,
                        "rows": [{"values": [_celda_api(v) for v in _fila_por_encabezado(f, REPORTES_SHEETS[nombre_hoja], header_real)]}
                                 for f in filas],
                        "fields": "userEnteredValue",
                    }})
                sh.batch_update({"requests": requests})
                ok = True
                break
            except Exception:
                time.sleep(1.5 * (intento + 1))
        _invalidar_cache_sheets()
        if not ok:
            return False
    try:
        _agregar_filas_excel_local(bloques)
    except Exception:
        if not configurado:
            return False  # sin Sheets, el Excel local es el único registro
    return True

def _reemplazar_reporte_sheets(reporte_id: str, bloques: dict) -> bool:
    """Reemplaza en Google Sheets TODAS las filas de un ReporteID en cada hoja de `bloques`
    ({nombre_hoja: filas nuevas, puede ser []}): borra las filas actuales y agrega las
    nuevas en un solo batchUpdate (Google lo aplica completo o nada; el reporte nunca queda
    a medio corregir). Las filas a borrar se buscan de nuevo en cada intento, así que
    reintentar es seguro aunque un intento anterior sí haya llegado a Google."""
    for intento in range(3):
        try:
            sh = _cliente_sheets()
            if intento:
                _preparar_hojas_cache.clear()
            hojas = _preparar_hojas_cache(tuple(bloques))
            rangos = []
            for nombre_hoja in bloques:
                col = get_column_letter(hojas[nombre_hoja][1].index("ReporteID") + 1)
                rangos.append(f"'{nombre_hoja}'!{col}:{col}")
            resp = sh.values_batch_get(rangos)
            borrar, agregar = [], []
            for (nombre_hoja, filas), vr in zip(bloques.items(), resp.get("valueRanges", [])):
                ws, header_real = hojas[nombre_hoja]
                actuales = [i for i, v in enumerate(vr.get("values", []))
                            if i > 0 and v and str(v[0]).strip() == str(reporte_id)]
                for i in sorted(actuales, reverse=True):  # de abajo hacia arriba: no se corren los índices
                    borrar.append({"deleteDimension": {"range": {
                        "sheetId": ws.id, "dimension": "ROWS", "startIndex": i, "endIndex": i + 1}}})
                if filas:
                    agregar.append({"appendCells": {
                        "sheetId": ws.id,
                        "rows": [{"values": [_celda_api(v) for v in _fila_por_encabezado(f, REPORTES_SHEETS[nombre_hoja], header_real)]}
                                 for f in filas],
                        "fields": "userEnteredValue",
                    }})
            sh.batch_update({"requests": borrar + agregar})
            return True
        except Exception as error:
            print(f"[ERROR corrección {reporte_id}] intento {intento + 1}: {type(error).__name__}: {error}", flush=True)
            time.sleep(1.5 * (intento + 1))
        finally:
            _invalidar_cache_sheets()
    return False

def _reemplazar_filas_excel_local(reporte_id: str, bloques: dict):
    init_reportes_excel()
    wb = openpyxl.load_workbook(REPORTES_XLSX_PATH)
    for nombre_hoja, filas in bloques.items():
        ws_local = wb[nombre_hoja]
        header_real = [c.value for c in ws_local[1]]
        col = header_real.index("ReporteID") + 1
        for r in range(ws_local.max_row, 1, -1):
            if str(ws_local.cell(row=r, column=col).value) == str(reporte_id):
                ws_local.delete_rows(r)
        for fila in filas:
            _agregar_fila(ws_local, _fila_por_encabezado(fila, REPORTES_SHEETS[nombre_hoja], header_real))
    wb.save(REPORTES_XLSX_PATH)

def reemplazar_reporte(reporte_id: str, bloques: dict) -> bool:
    """Guarda la corrección de un reporte ya enviado (mismo criterio que guardar_bloques:
    Sheets es la fuente de verdad, el Excel local es solo copia). False si no quedó guardada."""
    configurado = _sheets_configurado()
    if configurado and not _reemplazar_reporte_sheets(reporte_id, bloques):
        return False
    try:
        _reemplazar_filas_excel_local(reporte_id, bloques)
    except Exception:
        if not configurado:
            return False
    return True

def _leer_hoja_df(nombre_hoja: str, fresco: bool = False) -> pd.DataFrame:
    """Lee una hoja completa como DataFrame: desde Google Sheets si está configurado
    (fuente de verdad, sobrevive reinicios), si no desde el Excel local. Con Sheets
    configurado, si la lectura falla lanza ErrorConexionSheets: NO cae al Excel local (antes
    Planificación podía reescribir PlanMensual entera con solo el mes visible)."""
    columnas = REPORTES_SHEETS.get(nombre_hoja, [])
    df = _leer_hoja_sheets_o_none(nombre_hoja, columnas, fresco=fresco)
    if df is not None:
        return df
    if not os.path.exists(REPORTES_XLSX_PATH):
        return pd.DataFrame(columns=columnas)
    try:
        return pd.read_excel(REPORTES_XLSX_PATH, sheet_name=nombre_hoja)
    except Exception:
        return pd.DataFrame(columns=columnas)

def _celda_sheets(v):
    """Valor apto para enviar a Sheets: None/NaN (celdas vacías de pandas) no son JSON válido."""
    if v is None:
        return ""
    try:
        if pd.isna(v):
            return ""
    except (TypeError, ValueError):
        pass
    return v

def _num(val, default=0.0):
    """Convierte a número de forma segura; Sheets a veces entrega '' en celdas vacías."""
    try:
        if val is None or val == "":
            return default
        return float(val)
    except (TypeError, ValueError):
        return default

def _a_bool(val) -> bool:
    """Convierte a booleano de forma segura, venga de SQLite (0/1) o de Sheets (texto)."""
    return str(val).strip().lower() in ("1", "true", "verdadero", "si", "sí")

def _sincronizar_tabla_sheets(nombre_hoja: str, filas: list):
    """Reemplaza por completo el contenido de una hoja en Google Sheets con las filas dadas.
    Se usa para tablas chicas que se reescriben enteras cada vez que cambian -Avisos, OTs,
    PlanMensual- en vez de ir agregando filas como en Reportes/Trabajos.
    Primero escribe los datos nuevos encima y recién después limpia las filas sobrantes:
    antes se borraba la pestaña y se recreaba, y si la API fallaba entre medio la tabla
    completa se perdía en Sheets.
    Reintenta 3 veces. Si Sheets está configurado y no se pudo escribir, lanza
    ErrorGuardadoSheets (antes el error se silenciaba: el usuario veía «creado ✅» pero el
    dato nunca llegaba a Sheets y desaparecía en el siguiente refresco)."""
    if not _sheets_configurado():
        return
    headers = REPORTES_SHEETS[nombre_hoja]
    # RAW (no USER_ENTERED): USER_ENTERED hace que el propio Sheet reinterprete los
    # números según la configuración regional de la hoja -- con locale chileno (coma
    # decimal, punto como separador de miles) "430.56" se leía como "43.056" y quedaba
    # guardado como 43056. RAW escribe el valor literal, sin reinterpretación.
    valores = [headers] + [[_celda_sheets(v) for v in fila] for fila in filas]
    ultimo_error = None
    try:
        for intento in range(3):
            try:
                ws = _hoja_sheets(_cliente_sheets(), nombre_hoja)
                filas_grilla = max(ws.row_count, len(valores))
                cols_grilla = max(ws.col_count, len(headers))
                if filas_grilla > ws.row_count or cols_grilla > ws.col_count:
                    ws.resize(rows=filas_grilla, cols=cols_grilla)
                ws.update(values=valores, range_name="A1", value_input_option="RAW")
                if filas_grilla > len(valores):
                    ws.batch_clear([f"A{len(valores) + 1}:{get_column_letter(cols_grilla)}{filas_grilla}"])
                return
            except Exception as error:
                ultimo_error = error
                time.sleep(1.5 * (intento + 1))
    finally:
        _invalidar_cache_sheets()
    print(f"[ERROR guardado Sheets] hoja={nombre_hoja}: {ultimo_error}", flush=True)
    raise ErrorGuardadoSheets(f"No se pudo guardar la hoja {nombre_hoja} en Google Sheets: {ultimo_error}")

# -------------------------
# Respaldo de fotos en Google Sheets
# Las fotos se guardaban solo en el disco local, que Streamlit Cloud borra al reiniciar.
# Se guardan además en la hoja "FotosData" del mismo Sheet: la foto comprimida, en base64,
# partida en trozos de 45.000 caracteres (una celda admite 50.000). Se usa Sheets y no
# Drive porque una cuenta de servicio no tiene cuota para subir archivos a un Drive
# personal. Cuando una foto falta en el disco, se reconstruye desde esa hoja.
# -------------------------
FOTOS_DATA_HOJA = "FotosData"
FOTOS_DATA_COLUMNS = ["ReporteID", "NombreArchivo", "Parte", "TotalPartes", "Datos"]
FOTO_MAX_LADO = 1280   # px del lado mayor: suficiente para el PDF (13 cm de ancho)
FOTO_CALIDAD = 75
FOTO_CHUNK = 45000

def _ruta_foto_local(reporte_id, nombre) -> str:
    return os.path.join(FOTOS_DIR, str(reporte_id), str(nombre))

def _ubicar_foto(reporte_id, nombre, ruta_original="") -> str | None:
    """Ruta local donde está la foto ahora mismo, o None si no está en el disco."""
    ruta = _ruta_foto_local(reporte_id, nombre)
    if os.path.exists(ruta):
        return ruta
    if isinstance(ruta_original, str) and ruta_original and os.path.exists(ruta_original):
        return ruta_original
    return None

def _respaldar_fotos_sheets(reporte_id: str, fotos: list) -> bool | None:
    """Sube a FotosData las fotos [(nombre, ruta)] de un reporte. Devuelve None si Sheets
    no está configurado, True si todas quedaron respaldadas y False si alguna falló."""
    if not _sheets_configurado() or not fotos:
        return None
    try:
        ws = _hoja_sheets(_cliente_sheets(), FOTOS_DATA_HOJA, FOTOS_DATA_COLUMNS)
    except Exception:
        return False
    todo_ok = True
    for nombre, ruta in fotos:
        try:
            with open(ruta, "rb") as f:
                b64 = base64.b64encode(f.read()).decode("ascii")
            partes = [b64[i:i + FOTO_CHUNK] for i in range(0, len(b64), FOTO_CHUNK)]
            filas = [[str(reporte_id), nombre, i + 1, len(partes), p] for i, p in enumerate(partes)]
            # Una llamada por foto, para no mandar varios MB en un solo request.
            ws.append_rows(filas, value_input_option="RAW")
        except Exception:
            todo_ok = False
    _indice_fotos_sheets.clear()
    return todo_ok

@st.cache_data(ttl=300, show_spinner=False)
def _indice_fotos_sheets() -> dict:
    """{(ReporteID, NombreArchivo): {parte: n° de fila}} de la hoja FotosData. Lee solo las
    columnas chicas (A:C), no los datos de las fotos. Lanza excepción si no se puede leer
    (las excepciones no quedan en caché, así que se reintenta en la próxima llamada)."""
    sh = _cliente_sheets()
    if sh is None:
        return {}
    resp = sh.values_get(f"'{FOTOS_DATA_HOJA}'!A2:C", params={"valueRenderOption": "UNFORMATTED_VALUE"})
    indice = {}
    for i, fila in enumerate(resp.get("values", [])):
        if len(fila) < 3:
            continue
        clave = (str(fila[0]), str(fila[1]))
        # Si una foto se subió dos veces, gana la última subida.
        indice.setdefault(clave, {})[int(_num(fila[2]))] = i + 2
    return indice

def _restaurar_fotos_desde_sheets(pares: list):
    """Reconstruye en el disco local las fotos [(ReporteID, NombreArchivo)] que falten,
    descargándolas de FotosData (varias por llamada a la API)."""
    faltantes = [(str(r), str(n)) for r, n in pares if not os.path.exists(_ruta_foto_local(r, n))]
    if not faltantes or not _sheets_configurado():
        return
    try:
        sh = _cliente_sheets()
        indice = _indice_fotos_sheets()
    except Exception:
        return  # sin conexión: la foto se muestra como «no disponible», no rompe la pantalla
    faltantes = [p for p in dict.fromkeys(faltantes) if p in indice]
    for i in range(0, len(faltantes), 10):
        grupo = faltantes[i:i + 10]
        rangos, meta = [], []
        for r, n in grupo:
            partes = indice[(r, n)]
            filas = [partes[k] for k in sorted(partes)]
            meta.append((r, n, len(filas)))
            rangos += [f"'{FOTOS_DATA_HOJA}'!E{fila}" for fila in filas]
        try:
            resp = sh.values_batch_get(rangos, params={"valueRenderOption": "UNFORMATTED_VALUE"})
        except Exception:
            continue
        trozos = [str((vr.get("values") or [[""]])[0][0]) for vr in resp.get("valueRanges", [])]
        pos = 0
        for r, n, k in meta:
            b64 = "".join(trozos[pos:pos + k])
            pos += k
            try:
                datos = base64.b64decode(b64, validate=True)
            except Exception:
                continue
            ruta = _ruta_foto_local(r, n)
            os.makedirs(os.path.dirname(ruta), exist_ok=True)
            with open(ruta, "wb") as f:
                f.write(datos)

def subir_fotos_locales_faltantes() -> int:
    """Sube a FotosData las fotos que existen en el disco local pero todavía no están
    respaldadas (reportes guardados antes de este respaldo). Devuelve cuántas subió."""
    if not _sheets_configurado():
        return 0
    df_fot = _leer_hoja_df("Fotos")
    if df_fot.empty:
        return 0
    try:
        indice = _indice_fotos_sheets()
    except Exception:
        indice = {}
    por_reporte = {}
    for _, f in df_fot.iterrows():
        rid, nombre = str(f["ReporteID"]), str(f["NombreArchivo"])
        if (rid, nombre) in indice:
            continue
        ruta = _ubicar_foto(rid, nombre, f.get("RutaArchivo"))
        if ruta:
            por_reporte.setdefault(rid, []).append((nombre, ruta))
    n = 0
    for rid, fotos in por_reporte.items():
        if _respaldar_fotos_sheets(rid, fotos):
            n += len(fotos)
    return n

def migrate_reportes_excel():
    """Agrega hojas/columnas nuevas a un libro ya existente sin tocar los datos previos."""
    wb = openpyxl.load_workbook(REPORTES_XLSX_PATH)
    changed = False
    for sheet_name, headers in REPORTES_SHEETS.items():
        if sheet_name not in wb.sheetnames:
            ws = wb.create_sheet(sheet_name)
            ws.append(headers)
            changed = True
            continue
        ws = wb[sheet_name]
        header_row = [c.value for c in ws[1]] if ws.max_row >= 1 else []
        faltantes = [h for h in headers if h not in header_row]
        if faltantes:
            base_col = len(header_row)
            for i, h in enumerate(faltantes):
                ws.cell(row=1, column=base_col + i + 1, value=h)
            changed = True
    if changed:
        wb.save(REPORTES_XLSX_PATH)

def init_reportes_excel():
    if os.path.exists(REPORTES_XLSX_PATH):
        migrate_reportes_excel()
        return
    wb = openpyxl.Workbook()
    first_sheet = wb.active
    first = True
    for sheet_name, headers in REPORTES_SHEETS.items():
        ws = first_sheet if first else wb.create_sheet(sheet_name)
        if first:
            ws.title = sheet_name
            first = False
        ws.append(headers)
    wb.save(REPORTES_XLSX_PATH)

def next_reporte_id():
    """Próximo correlativo RPT-xxxxx. Con Sheets configurado se lee sin caché y en modo
    estricto: si Google no responde, lanza excepción en vez de calcular el número con el
    Excel local (que en la nube puede estar vacío y repetiría RPT-00001, pisando reportes)."""
    if _sheets_configurado():
        df = _leer_hoja_sheets_o_none("Reportes", REPORTES_SHEETS["Reportes"], estricto=True, fresco=True)
    else:
        df = _leer_hoja_df("Reportes")
    nums = []
    if not df.empty and "ReporteID" in df.columns:
        for val in df["ReporteID"].astype(str):
            try:
                nums.append(int(val.split("-")[1]))
            except Exception:
                pass
    n = (max(nums) + 1) if nums else 1
    return f"RPT-{n:05d}"

def obtener_actividades_hoy(usuario: str) -> list:
    """Actividades registradas en el/los Reporte(s) Diario(s) de hoy para este usuario.
    Es solo una ayuda para el formulario de incidencias: si Sheets falla, devuelve []."""
    try:
        df_rep = _leer_hoja_df("Reportes")
        df_trab = _leer_hoja_df("Trabajos")
    except Exception:
        return []
    if df_rep.empty or df_trab.empty:
        return []
    hoy = ahora().strftime("%Y-%m-%d")
    reportes_hoy = df_rep[(df_rep["Fecha"].astype(str) == hoy) & (df_rep["Usuario"] == usuario)]["ReporteID"].tolist()
    if not reportes_hoy:
        return []
    return df_trab[df_trab["ReporteID"].isin(reportes_hoy)]["Actividad"].dropna().unique().tolist()

# -------------------------
# Planificación mensual (Plan vs Ejecutado)
# -------------------------
def guardar_plan_mensual(filas: list):
    """Reescribe por completo la hoja PlanMensual con las filas dadas. Es una tabla chica
    (actividades x meses), así que reemplazar todo al guardar es más simple y seguro que
    editar celdas puntuales, y evita filas duplicadas para la misma Actividad/Año/Mes."""
    headers = REPORTES_SHEETS["PlanMensual"]
    init_reportes_excel()
    wb = openpyxl.load_workbook(REPORTES_XLSX_PATH)
    if "PlanMensual" in wb.sheetnames:
        del wb["PlanMensual"]
    ws = wb.create_sheet("PlanMensual")
    ws.append(headers)
    for fila in filas:
        _agregar_fila(ws, fila)
    wb.save(REPORTES_XLSX_PATH)

    _sincronizar_tabla_sheets("PlanMensual", filas)

def ejecutado_por_rango(desde: date, hasta: date) -> dict:
    """Suma la Cantidad ejecutada por Actividad entre dos fechas (ambas incluidas), a partir
    de los Reportes Diarios reales (hoja Trabajos, cruzada con Reportes por Fecha)."""
    df_rep = _leer_hoja_df("Reportes")
    df_trab = _leer_hoja_df("Trabajos")
    if df_rep.empty or df_trab.empty:
        return {}
    # Fechas ilegibles quedan como NaT y se descartan (antes NaT hacía caer la comparación).
    fechas = pd.to_datetime(df_rep["Fecha"].map(_fecha_desde_serial).astype(str).str[:10], errors="coerce")
    en_rango = fechas.notna() & (fechas >= pd.Timestamp(desde)) & (fechas <= pd.Timestamp(hasta))
    reportes = set(df_rep[en_rango]["ReporteID"].astype(str))
    if not reportes:
        return {}
    trab = df_trab[df_trab["ReporteID"].astype(str).isin(reportes)].copy()
    trab["Cantidad"] = trab["Cantidad"].apply(_num)
    return trab.groupby("Actividad")["Cantidad"].sum().to_dict()

def ejecutado_por_actividad(anio: int, mes: int) -> dict:
    return ejecutado_por_rango(date(anio, mes, 1), date(anio, mes, calendar.monthrange(anio, mes)[1]))

def _plan_por_mes(df_plan: pd.DataFrame) -> dict:
    """{(año, mes): {actividad: cantidad planificada}}"""
    plan = {}
    for _, r in df_plan.iterrows():
        clave = (int(_num(r["Anio"])), int(_num(r["Mes"])))
        plan.setdefault(clave, {})
        plan[clave][r["Actividad"]] = plan[clave].get(r["Actividad"], 0.0) + _num(r["CantidadPlanificada"])
    return plan

def plan_por_rango(df_plan: pd.DataFrame, desde: date, hasta: date) -> dict:
    """Planificado por actividad entre dos fechas. El plan se define por mes; para una
    semana (o cualquier tramo) se prorratea por día: plan del mes / días del mes × días
    del tramo que caen en ese mes. Para un mes completo da exactamente el plan del mes."""
    if df_plan.empty or hasta < desde:
        return {}
    plan_mes = _plan_por_mes(df_plan)
    total = {}
    dia = desde
    while dia <= hasta:
        fin_mes = date(dia.year, dia.month, calendar.monthrange(dia.year, dia.month)[1])
        tramo_fin = min(fin_mes, hasta)
        fraccion = ((tramo_fin - dia).days + 1) / fin_mes.day
        for act, cant in plan_mes.get((dia.year, dia.month), {}).items():
            total[act] = total.get(act, 0.0) + cant * fraccion
        dia = tramo_fin + timedelta(days=1)
    return total

def semanas_del_mes(anio: int, mes: int) -> list:
    """Semanas (lunes a domingo) del mes, recortadas a los días del mes: [(inicio, fin)]."""
    primero = date(anio, mes, 1)
    ultimo = date(anio, mes, calendar.monthrange(anio, mes)[1])
    semanas = []
    inicio = primero
    while inicio <= ultimo:
        fin = min(inicio + timedelta(days=6 - inicio.weekday()), ultimo)
        semanas.append((inicio, fin))
        inicio = fin + timedelta(days=1)
    return semanas

def tabla_plan_vs_ejecutado(plan: dict, ejecutado: dict, unidades: dict, extra: dict | None = None) -> pd.DataFrame:
    """Una fila por actividad: Planificado, Ejecutado y Avance %. Incluye actividades
    ejecutadas que no estén en el catálogo (p.ej. nombres antiguos) para no esconderlas."""
    actividades = ACTIVIDADES_TRABAJO + [a for a in list(plan) + list(ejecutado) if a not in ACTIVIDADES_TRABAJO]
    filas = []
    for act in dict.fromkeys(actividades):
        plan_val = float(plan.get(act, 0.0))
        ejec_val = float(ejecutado.get(act, 0.0))
        avance = (ejec_val / plan_val * 100) if plan_val > 0 else (100.0 if ejec_val > 0 else 0.0)
        fila = {"Actividad": act, "Unidad": unidades.get(act) or "—"}
        for nombre, valores in (extra or {}).items():
            fila[nombre] = round(float(valores.get(act, 0.0)), 3)
        fila.update({"Planificado": round(plan_val, 3), "Ejecutado": round(ejec_val, 3), "Avance %": round(avance, 1)})
        filas.append(fila)
    return pd.DataFrame(filas)

def grafico_avance(df: pd.DataFrame):
    """Barras de Avance % por actividad (solo las que tienen plan o ejecución), con la
    línea del 100 %. Verde ≥ 100 %, amarillo ≥ 70 %, rojo < 70 %."""
    df = df[(df["Planificado"] > 0) | (df["Ejecutado"] > 0)].copy()
    if df.empty:
        return None
    df["Tramo"] = df["Avance %"].apply(lambda v: "≥ 100%" if v >= 100 else ("70–99%" if v >= 70 else "< 70%"))
    barras = alt.Chart(df).mark_bar().encode(
        x=alt.X("Avance %:Q", title="Avance %"),
        y=alt.Y("Actividad:N", sort="-x", title=None, axis=alt.Axis(labelLimit=180)),
        color=alt.Color("Tramo:N", scale=alt.Scale(domain=["≥ 100%", "70–99%", "< 70%"],
                                                   range=["#2FA84F", "#E0A458", "#DC3545"]),
                        legend=alt.Legend(title=None, orient="bottom")),
        tooltip=["Actividad:N", "Planificado:Q", "Ejecutado:Q", "Avance %:Q"],
    )
    regla = alt.Chart(pd.DataFrame({"x": [100]})).mark_rule(strokeDash=[4, 4], color="#0B3B8A").encode(x="x:Q")
    return (barras + regla).properties(height=max(120, 28 * len(df)))

def _ciclo_anual(anio: int, mes: int) -> list:
    """Los 12 (Año, Mes) del ciclo de mantención Septiembre-Agosto que contiene el mes
    dado (ej. Ene 2027 cae en el ciclo Sep 2026-Ago 2027, igual que el Excel del cliente)."""
    inicio_anio = anio if mes >= 9 else anio - 1
    return [(inicio_anio if m >= 9 else inicio_anio + 1, m) for m in [9, 10, 11, 12, 1, 2, 3, 4, 5, 6, 7, 8]]

def meta_anual_por_actividad(df_plan: pd.DataFrame, anio: int, mes: int) -> dict:
    """Suma la Cantidad Planificada de cada actividad en todo el ciclo Sep-Ago que
    contiene (anio, mes) -- la meta anual completa, no solo la del mes seleccionado."""
    if df_plan.empty:
        return {}
    ciclo = set(_ciclo_anual(anio, mes))
    en_ciclo = df_plan.apply(lambda r: (int(_num(r["Anio"])), int(_num(r["Mes"]))) in ciclo, axis=1)
    df_ciclo = df_plan[en_ciclo]
    if df_ciclo.empty:
        return {}
    return df_ciclo.groupby("Actividad")["CantidadPlanificada"].apply(lambda s: s.apply(_num).sum()).to_dict()

def _resolver_nombre(item: dict) -> str:
    if item["nombre"] == "Otro (especificar)":
        return item.get("nombre_custom", "").strip() or "Otro"
    return item["nombre"]

# -------------------------
# Código de control documental (instrucción de Control Documental, dic-2026):
#   GEP-EJ-MELMAL-3532024-MNT-FMO-001_1 - AAAAMMDD - TIPO
# protocolo y revisión + fecha + tipo: INF (informe diario con todos los grupos), GR1, GR2,
# GR3... (Grupo Vía N°), EME (emergencia), INS (inspección), DES (desarme). Es el código que
# va dentro de los documentos y el nombre de los archivos que se descargan.
# -------------------------
CODIGO_PROTOCOLO_MANTENIMIENTO = "GEP-EJ-MELMAL-3532024-MNT-FMO-001_1"

def codigo_documento(fecha, tipo: str) -> str:
    """Código de un documento de mantenimiento para una fecha ('AAAA-MM-DD' o date) y un tipo."""
    dia = re.sub(r"\D", "", str(_fecha_desde_serial(fecha) or "")[:10])
    return f"{CODIGO_PROTOCOLO_MANTENIMIENTO}-{dia}-{tipo}"

def tipo_documento_grupo(grupo_via) -> str:
    """'01' -> 'GR1' (Grupo Vía N° 1)."""
    digitos = re.sub(r"\D", "", str(_limpiar_valor(grupo_via)))
    return f"GR{int(digitos)}" if digitos else "GR"

def codigo_reporte(reporte_id, fecha, grupo_via, df_rep: pd.DataFrame | None = None) -> str:
    """Código de un Reporte Diario. Si el mismo grupo tiene más de un reporte ese día, desde
    el segundo se agrega _2, _3... (por orden de ReporteID) para que no se repita el nombre."""
    base = codigo_documento(fecha, tipo_documento_grupo(grupo_via))
    try:
        df_rep = _leer_hoja_df("Reportes") if df_rep is None else df_rep
    except Exception:
        return base
    if df_rep is None or df_rep.empty:
        return base
    dia = str(_fecha_desde_serial(fecha) or "")[:10]
    tipo = tipo_documento_grupo(grupo_via)
    mismos = sorted(
        str(r["ReporteID"]) for _, r in df_rep.iterrows()
        if str(_fecha_desde_serial(r["Fecha"]) or "")[:10] == dia and tipo_documento_grupo(r["GrupoVia"]) == tipo)
    if str(reporte_id) in mismos and mismos.index(str(reporte_id)) > 0:
        return f"{base}_{mismos.index(str(reporte_id)) + 1}"
    return base

def jefe_de_grupo(asistencia, respaldo: str = "—") -> str:
    """Nombre de quien emite el Reporte Diario: el trabajador con cargo «Jefe de Grupo» en la
    asistencia (antes se mostraba la cuenta, p.ej. «Grupo Vía 01», que repetía el grupo).
    Acepta la lista de dicts del reporte o el DataFrame de la hoja Asistencia."""
    if isinstance(asistencia, pd.DataFrame):
        asistencia = [{"nombre": r.get("Trabajador"), "cargo": r.get("Cargo"), "estado": r.get("Estado")}
                      for _, r in asistencia.iterrows()]
    jefes = [a for a in (asistencia or []) if str(a.get("cargo") or "").strip().lower() == "jefe de grupo"
             and str(_limpiar_valor(a.get("nombre"))).strip()]
    presentes = [a for a in jefes if str(a.get("estado") or "") != "No asistió"] or jefes
    nombres = dict.fromkeys(str(_limpiar_valor(a["nombre"])).strip() for a in presentes)
    return ", ".join(nombres) or respaldo

AYUDA_TRABAJOS_OBLIGATORIO = "Obligatorio: cada actividad con su cantidad y N° de trabajadores."
AYUDA_ASISTENCIA_OBLIGATORIO = ("Obligatorio: todos los que trabajaron, incluido el **Jefe de Grupo** (su nombre "
                                "sale en el PDF como quien emite el reporte).")

def errores_reporte_incompleto(trabajos: list, asistencia: list) -> list:
    """Regla para emitir (o editar) un Reporte Diario: Trabajos y Asistencia completos.
    Devuelve la lista de lo que falta (vacía si se puede guardar)."""
    errores = []
    if not trabajos:
        errores.append("Agrega al menos una actividad en **Trabajos**.")
    for i, t in enumerate(trabajos or [], start=1):
        faltan = ([] if _num(t.get("cantidad")) > 0 else ["la cantidad"]) + \
                 ([] if _num(t.get("hombres")) > 0 else ["el N° de trabajadores"])
        if faltan:
            errores.append(f"Trabajos → actividad {i} ({t.get('actividad', '')}): falta {' y '.join(faltan)}.")
    asistieron = [a for a in (asistencia or []) if a.get("estado") == "Asistió"]
    if not asistencia:
        errores.append("Completa el **Control de Asistencia** con los trabajadores de la jornada.")
    elif not asistieron:
        errores.append("En la **Asistencia** al menos un trabajador debe figurar como «Asistió».")
    if asistencia and jefe_de_grupo(asistieron, "") == "":
        errores.append("En la **Asistencia** agrega al Jefe de Grupo (cargo «Jefe de Grupo», «Asistió»): "
                       "su nombre va en el PDF como quien emite el reporte.")
    return errores

# Encabezados del resumen "plano" (una fila por actividad; Equipo/Materiales/Fotos-Observación/
# Asistencia van cada uno en una sola celda, con sus varios valores separados por coma).
FLAT_HEADERS = [
    "Grupo Vía", "Jefe de Grupo", "Fecha", "Ubicación", "Trabajo Realizado", "Collera Desde", "Collera Hasta",
    "Km Desde", "Km Hasta", "Unidad", "Cantidad", "Horas Trabajadas", "Equipo Utilizado", "Materiales",
    "Fotos / Observación", "Asistencia",
]
FLAT_COL_WIDTHS = [12, 18, 12, 25, 30, 10, 10, 10, 10, 8, 10, 14, 30, 30, 35, 35]

def _texto_equipos(equipos) -> str:
    return ", ".join(f"{e['nombre']} ({e['cantidad']:.0f})" for e in equipos) or "—"

def _texto_materiales(materiales) -> str:
    return ", ".join(
        f"{_resolver_nombre(m)} ({m['cantidad']:.0f}, {m.get('estado', '') or '—'})" for m in materiales
    ) or "—"

def _texto_fotos_obs(fotos, observaciones) -> str:
    partes = []
    if fotos:
        partes.append("Fotos: " + ", ".join(nombre for nombre, _ in fotos))
    if observaciones and str(observaciones).strip():
        partes.append(f"Obs: {observaciones}")
    return " | ".join(partes) or "—"

def _texto_asistencia(asistencia) -> str:
    return ", ".join(f"{a['nombre']} ({a['cargo']}) - {a['estado']}" for a in asistencia) or "—"

def _ajustar_anchos_columnas(ws, anchos):
    for i, ancho in enumerate(anchos, start=1):
        ws.column_dimensions[get_column_letter(i)].width = ancho

PDF_ANCHO_UTIL = A4[0] - 3 * cm  # ancho usable con márgenes de 1.5cm a cada lado

_ESTILO_CELDA_PDF = ParagraphStyle("celda_pdf", fontName="Helvetica", fontSize=8, leading=10, textColor=colors.HexColor("#222222"))
_ESTILO_CELDA_PDF_HEADER = ParagraphStyle("celda_pdf_header", fontName="Helvetica-Bold", fontSize=8, leading=10, textColor=colors.white)

def _celda_pdf(valor, header=False) -> Paragraph:
    texto = "—" if valor in (None, "") else str(_limpiar_valor(valor))
    # escape: reportlab interpreta «<» y «&» como marcado; un texto del usuario como «km < 30»
    # hacía fallar el PDF completo.
    return Paragraph(xml_escape(texto), _ESTILO_CELDA_PDF_HEADER if header else _ESTILO_CELDA_PDF)

def _tabla_pdf(headers, filas, col_widths):
    """Tabla con anchos de columna fijos y texto envuelto en Paragraph, para que nombres
    largos (actividad, material) se ajusten en vez de desbordar o descuadrar la tabla."""
    data = [[_celda_pdf(h, header=True) for h in headers]]
    if filas:
        for fila in filas:
            data.append([_celda_pdf(v) for v in fila])
    else:
        data.append([_celda_pdf("Sin registros")] + [_celda_pdf("") for _ in headers[1:]])
    t = Table(data, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#0B3B8A")),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#C7CCD4")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F1F3F6")]),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ]))
    return t

def _seccion_pdf(titulo: str) -> Table:
    """Barra de título de sección (celeste con texto azul), consistente en todo el PDF."""
    t = Table([[titulo]], colWidths=[PDF_ANCHO_UTIL])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#EEF2FA")),
        ("TEXTCOLOR", (0, 0), (-1, -1), colors.HexColor("#0B3B8A")),
        ("FONTNAME", (0, 0), (-1, -1), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
    ]))
    return t

def _pie_pagina_pdf(canvas, doc, reporte_id: str, codigo: str = ""):
    canvas.saveState()
    canvas.setFont("Helvetica", 7)
    canvas.setFillColor(colors.HexColor("#8A8F98"))
    canvas.drawString(1.5 * cm, 0.9 * cm, (f"{codigo} · " if codigo else "")
                      + f"Reporte Diario {reporte_id} · Generado {ahora().strftime('%d-%m-%Y %H:%M')}")
    canvas.drawRightString(A4[0] - 1.5 * cm, 0.9 * cm, f"Página {doc.page}")
    canvas.restoreState()

def generar_excel_reporte(resumen: dict) -> bytes:
    """Genera un Excel individual (no el libro maestro): una fila por actividad, con Equipo,
    Materiales, Fotos/Observación y Asistencia condensados cada uno en una sola celda."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Reporte"

    equipo_txt = _texto_equipos(resumen["equipos"])
    material_txt = _texto_materiales(resumen["materiales"])
    fotos_obs_txt = _texto_fotos_obs(resumen["fotos"], resumen["observaciones"])
    asistencia_txt = _texto_asistencia(resumen["asistencia"])
    codigo = resumen.get("codigo") or codigo_reporte(resumen["reporte_id"], resumen["fecha"], resumen["grupo_via"])
    jefe = jefe_de_grupo(resumen["asistencia"])
    wb.properties.title = codigo

    ws.append([f"Código: {codigo}"])
    ws.append([f"Reporte Diario {resumen['reporte_id']}"])
    ws["A1"].font = openpyxl.styles.Font(bold=True, color="0B3B8A")
    ws.append([])
    ws.append(FLAT_HEADERS)
    for t in resumen["trabajos"]:
        _agregar_fila(ws, [
            resumen["grupo_via"], jefe, resumen["fecha"], resumen.get("ubicacion") or "—",
            t["actividad"], t["collera_desde_id"], t["collera_hasta_id"], t["km_desde"], t["km_hasta"], t["unidad"], t["cantidad"], t["hh"],
            equipo_txt, material_txt, fotos_obs_txt, asistencia_txt,
        ])
    _ajustar_anchos_columnas(ws, FLAT_COL_WIDTHS)

    imagenes_vivas = []  # los BytesIO deben seguir vivos hasta wb.save
    if resumen["fotos"]:
        fila = ws.max_row + 3
        ws.cell(row=fila - 1, column=1, value="FOTOGRAFÍAS")
        for nombre, ruta in resumen["fotos"]:
            try:
                # No se pasa la ruta a XLImage: se re-codifica como JPEG estándar de ~800 px.
                # Formatos raros de cámara (MPO, CMYK, EXIF girado) incrustados tal cual pueden
                # dejar el .xlsx dañado.
                with PILImage.open(ruta) as original:
                    im = ImageOps.exif_transpose(original).convert("RGB")
                im.thumbnail((800, 800))
                buf_img = io.BytesIO()
                im.save(buf_img, format="JPEG", quality=80)
                buf_img.seek(0)
                imagenes_vivas.append(buf_img)
                img = XLImage(buf_img)
                img.width, img.height = 260, int(260 * im.height / im.width)
                ws.add_image(img, f"A{fila}")
                fila += max(13, img.height // 15 + 1)
            except Exception:
                ws.cell(row=fila, column=1, value=f"(No se pudo incrustar: {nombre})")
                fila += 1

    if resumen.get("colleras"):
        hoja_excel_durmientes(wb, resumen["colleras"])
    if resumen.get("aprobaciones"):
        ws_ap = wb.create_sheet("Aprobaciones")
        ws_ap.append(["Perfil", "Estado", "Fecha", "Responsable", "Observación"])
        for a in resumen["aprobaciones"]:
            _agregar_fila(ws_ap, [a["rol"], a["estado"], a["fecha"], a["responsable"], a["obs"]])
        _ajustar_anchos_columnas(ws_ap, [14, 12, 18, 24, 50])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

# Colores de la hoja 'Control Durmientes' del Excel original (formato condicional).
_RELLENO_ESTADO_DURM = {"Bueno": "C6EFCE", "Malo": "FFC7CE", "Nuevo": "BDD7EE", "Reemplazado": "E4DFEC"}
_RELLENO_ESTADO_GENERAL = {"Cumple": "C6EFCE", "No Cumple": "FFC7CE", "No Cumple (racha)": "FFC7CE",
                           "Inspección Incompleta": "FFEB9C", "Sin Inspeccionar": "D9D9D9"}
_LETRA_ESTADO = {"Bueno": "B", "Malo": "M", "Nuevo": "N", "Reemplazado": "R"}

def _secuencia_en_letras(secuencia: list) -> str:
    """'BMMMB MMBBB ...' en grupos de 5, para que el PDF pueda cortar la línea."""
    letras = "".join(_LETRA_ESTADO.get(e, "-") for e in secuencia)
    return " ".join(letras[i:i + 5] for i in range(0, len(letras), 5))

def hoja_excel_durmientes(wb, colleras: list, con_reporte: bool = False, titulo: str = "Durmientes"):
    """Agrega una hoja con el formato de 'Control Durmientes' del Excel (una fila por
    collera: D1..D23 + indicadores). Solo los indicadores que aplican con Bueno/Malo (lo
    que se marca en terreno). `colleras` = lista de resumen_collera(); con_reporte=True
    agrega ReporteID y Fecha al inicio (histórico)."""
    ws = wb.create_sheet(titulo)
    base = ["REPORTE", "FECHA"] if con_reporte else []
    headers = base + ["PK", "COLLERA", "UBICACIÓN"] + [f"D{p}" for p in range(1, 24)] + [
        "N° BUENOS", "N° MALOS", "EFECTIVOS", "MÍN. EFECTIVOS", "RACHA CONSEC.", "ESTADO GENERAL"]
    ws.append(headers)
    for celda in ws[1]:
        celda.font = openpyxl.styles.Font(bold=True, color="FFFFFF")
        celda.fill = openpyxl.styles.PatternFill("solid", fgColor="0B3B8A")
        celda.alignment = openpyxl.styles.Alignment(wrap_text=True, horizontal="center", vertical="center")
    col_d1 = len(base) + 4
    for c in colleras:
        _agregar_fila(ws, ([c.get("reporte_id", ""), c.get("fecha", "")] if con_reporte else [])
                  + [c["pk"], c["collera"], c["ubicacion"]] + [e or "" for e in c["secuencia"]]
                  + [c["efectivos"], c["n_malos"], c["efectivos"], c["min_efectivos"], c["racha_consec"], c["estado_general"]])
        fila = ws.max_row
        for i, e in enumerate(c["secuencia"]):
            if e in _RELLENO_ESTADO_DURM:
                ws.cell(row=fila, column=col_d1 + i).fill = openpyxl.styles.PatternFill("solid", fgColor=_RELLENO_ESTADO_DURM[e])
        celda_estado = ws.cell(row=fila, column=col_d1 + 28)
        if c["estado_general"] in _RELLENO_ESTADO_GENERAL:
            celda_estado.fill = openpyxl.styles.PatternFill("solid", fgColor=_RELLENO_ESTADO_GENERAL[c["estado_general"]])
    anchos = ([11, 11] if con_reporte else []) + [6, 9, 22] + [11] * 23 + [10, 9, 10, 11, 10, 20]
    _ajustar_anchos_columnas(ws, anchos)
    ws.freeze_panes = ws.cell(row=2, column=col_d1)

class _CeldaDurmiente(Flowable):
    """Casilla de la ficha: el número del durmiente y, si está malo, una X encima (igual que
    se tacha a mano en la ficha de papel). Sin inspeccionar: número en gris claro."""
    def __init__(self, numero: int, malo: bool, inspeccionada: bool, ancho: float, alto: float):
        super().__init__()
        self.numero, self.malo, self.inspeccionada = numero, malo, inspeccionada
        self.ancho, self.alto = ancho, alto

    def wrap(self, *_):
        return self.ancho, self.alto

    def draw(self):
        c = self.canv
        c.setFont("Helvetica-Bold", 7)
        c.setFillColor(colors.HexColor("#222222" if self.inspeccionada else "#B5B9BF"))
        c.drawCentredString(self.ancho / 2, self.alto / 2 - 2.5, str(self.numero))
        if self.malo:
            m = 1.6
            c.setStrokeColor(colors.HexColor("#1A1A1A"))  # como la X a lápiz de la ficha
            c.setLineWidth(1.2)
            c.line(m, m, self.ancho - m, self.alto - m)
            c.line(m, self.alto - m, self.ancho - m, m)

def generar_pdf_ficha_durmientes(pk: int, fecha_str: str, colleras_pk: list, inspeccionadas: dict, usuario: str) -> bytes:
    """PDF con el mismo formato que la 'Ficha de Durmientes' en papel: encabezado (SD, PK,
    fecha), una fila por collera con los 23 durmientes numerados y una X sobre los malos, y
    Observaciones (se anota ahí si la collera no cumple la norma o no se registró).
    `inspeccionadas` = {ColleraID: secuencia de 23}. 45 colleras por página, como la ficha."""
    buf = io.BytesIO()
    margen = 1.1 * cm
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=margen, bottomMargin=1.3 * cm, leftMargin=margen, rightMargin=margen)
    ancho_util = A4[0] - 2 * margen
    ancho_collera, ancho_d = 1.0 * cm, 0.6 * cm
    ancho_obs = ancho_util - ancho_collera - 23 * ancho_d
    alto_fila = 0.5 * cm
    try:
        fecha_txt = datetime.strptime(fecha_str, "%Y-%m-%d").strftime("%d-%m-%Y")
    except ValueError:
        fecha_txt = fecha_str

    est = {
        "etq": ParagraphStyle("f_etq", fontName="Helvetica-Bold", fontSize=8),
        "val": ParagraphStyle("f_val", fontName="Helvetica-Bold", fontSize=11),
        "tit": ParagraphStyle("f_tit", fontName="Helvetica-Bold", fontSize=12, alignment=1),
        "marca": ParagraphStyle("f_marca", fontName="Helvetica-Bold", fontSize=11, alignment=2, textColor=colors.HexColor("#0B3B8A")),
        "obs": ParagraphStyle("f_obs", fontName="Helvetica", fontSize=6, leading=7),
    }

    def encabezado():
        t = Table([
            [Paragraph("SD", est["etq"]), "", Paragraph("FICHA DE DURMIENTES", est["tit"]), Paragraph("SACYR", est["marca"])],
            [Paragraph("PK", est["etq"]), Paragraph(str(pk), est["val"]),
             Paragraph(f"FECHA&nbsp;&nbsp;<b>{fecha_txt}</b>", ParagraphStyle("f_fecha", fontName="Helvetica", fontSize=9, alignment=1)), ""],
        ], colWidths=[1.0 * cm, 2.2 * cm, ancho_util - 7.2 * cm, 4.0 * cm], rowHeights=[0.6 * cm, 0.6 * cm])
        t.setStyle(TableStyle([
            ("BOX", (0, 0), (1, 1), 0.8, colors.black), ("INNERGRID", (0, 0), (1, 1), 0.5, colors.black),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]))
        return t

    def fila_encabezado_tabla():
        return [Paragraph("<b>Collera</b>", ParagraphStyle("f_h", fontName="Helvetica-Bold", fontSize=5.5, alignment=1)),
                Paragraph("<b>Durmientes</b>", ParagraphStyle("f_hd", fontName="Helvetica-Bold", fontSize=7, alignment=1))] \
            + [""] * 22 + [Paragraph("<b>Observaciones</b>", ParagraphStyle("f_ho", fontName="Helvetica-Bold", fontSize=7, alignment=1))]

    filas = []
    for c in colleras_pk:
        secuencia = inspeccionadas.get(c["ColleraID"])
        inspeccionada = secuencia is not None
        malos = set(_cd_malos(secuencia)) if inspeccionada else set()
        if not inspeccionada:
            obs = "Sin registrar"
        else:
            ev = evaluar_secuencia(list(secuencia), c["Ubicacion"])
            obs = "" if ev["estado_general"] == "Cumple" else ev["estado_general"]
        filas.append([str(c["Collera"])]
                     + [_CeldaDurmiente(p, p in malos, inspeccionada, ancho_d, alto_fila) for p in range(1, 24)]
                     + [Paragraph(obs, est["obs"])])

    el = []
    por_pagina = 45
    for i in range(0, len(filas), por_pagina):
        if i:
            el.append(PageBreak())
        el.append(encabezado())
        el.append(Spacer(1, 6))
        bloque = filas[i:i + por_pagina]
        t = Table([fila_encabezado_tabla()] + bloque, colWidths=[ancho_collera] + [ancho_d] * 23 + [ancho_obs],
                  rowHeights=[0.45 * cm] + [alto_fila] * len(bloque))
        t.setStyle(TableStyle([
            ("SPAN", (1, 0), (23, 0)),
            ("LEFTPADDING", (0, 0), (0, 0), 1), ("RIGHTPADDING", (0, 0), (0, 0), 1),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
            ("BOX", (0, 0), (-1, -1), 1.0, colors.black),
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#D9D9D9")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#EDEDED")]),
            ("ALIGN", (0, 1), (0, -1), "CENTER"), ("FONTNAME", (0, 1), (0, -1), "Helvetica-Bold"), ("FONTSIZE", (0, 1), (0, -1), 7.5),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (1, 1), (23, -1), 0), ("RIGHTPADDING", (1, 1), (23, -1), 0),
            ("TOPPADDING", (1, 1), (23, -1), 0), ("BOTTOMPADDING", (1, 1), (23, -1), 0),
        ]))
        el.append(t)

    n_insp = len([c for c in colleras_pk if c["ColleraID"] in inspeccionadas])
    n_no = sum(1 for c in colleras_pk if c["ColleraID"] in inspeccionadas and
               evaluar_secuencia(list(inspeccionadas[c["ColleraID"]]), c["Ubicacion"])["estado_general"] in ESTADOS_NO_CUMPLE)
    el.append(Spacer(1, 6))
    el.append(Paragraph(f"X = durmiente malo · {n_insp} de {len(colleras_pk)} colleras registradas · "
                        f"{n_no} no cumple(n) la Norma NS-01-01-00", est["obs"]))

    def pie(canvas, d):
        canvas.saveState()
        canvas.setFont("Helvetica", 6.5)
        canvas.setFillColor(colors.HexColor("#8A8F98"))
        canvas.drawString(margen, 0.7 * cm, f"PK {pk} · {fecha_txt} · Registrado por {usuario} · Generado {ahora().strftime('%d-%m-%Y %H:%M')}")
        canvas.drawRightString(A4[0] - margen, 0.7 * cm, f"Página {d.page}")
        canvas.restoreState()

    doc.build(el, onFirstPage=pie, onLaterPages=pie)
    return buf.getvalue()

def generar_excel_ficha_durmientes(pk: int, fecha_str: str, colleras_pk: list, inspeccionadas: dict) -> bytes:
    """Excel de la ficha: una fila por collera registrada con D1..D23 e indicadores."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    colleras = [resumen_collera(c, list(inspeccionadas[c["ColleraID"]])) for c in colleras_pk if c["ColleraID"] in inspeccionadas]
    hoja_excel_durmientes(wb, colleras, titulo=f"PK {pk} {fecha_str}")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def colleras_desde_inspecciones(df_insp: pd.DataFrame) -> list:
    """Convierte filas de la hoja InspeccionColleras en la lista de resumen_collera()."""
    colleras = []
    for _, r in df_insp.iterrows():
        secuencia = [(r.get(f"D{p}") or None) if isinstance(r.get(f"D{p}"), str) else None for p in range(1, 24)]
        info = {"ColleraID": str(r["ColleraID"]), "PK": int(_num(r["PK"])), "Collera": int(_num(r["Collera"])),
                "Ubicacion": str(r["Ubicacion"])}
        colleras.append({**resumen_collera(info, secuencia), "reporte_id": str(r["ReporteID"]), "fecha": str(r["Fecha"])})
    return colleras

def generar_pdf_reporte(resumen: dict) -> bytes:
    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=A4, topMargin=1.5 * cm, bottomMargin=1.8 * cm,
                             leftMargin=1.5 * cm, rightMargin=1.5 * cm)
    styles = getSampleStyleSheet()
    el = []

    # Encabezado con color de marca (en vez del título plano de antes)
    estilo_banner = ParagraphStyle("banner_pdf", fontName="Helvetica-Bold", fontSize=14, textColor=colors.white)
    estilo_codigo = ParagraphStyle("codigo_pdf", fontName="Helvetica", fontSize=8.5, textColor=colors.HexColor("#C9D6F0"))
    codigo = resumen.get("codigo") or codigo_reporte(resumen["reporte_id"], resumen["fecha"], resumen["grupo_via"])
    banner = Table([[Paragraph(f"REPORTE DIARIO — {resumen['reporte_id']}", estilo_banner)],
                    [Paragraph(f"Código: {xml_escape(codigo)}", estilo_codigo)]], colWidths=[PDF_ANCHO_UTIL])
    banner.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#0B3B8A")),
        ("TOPPADDING", (0, 0), (-1, 0), 10),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 5),
        ("TOPPADDING", (0, 1), (-1, 1), 2),
        ("BOTTOMPADDING", (0, 1), (-1, 1), 10),
        ("LEFTPADDING", (0, 0), (-1, -1), 12),
    ]))
    el.append(banner)
    el.append(Spacer(1, 10))

    # Ficha de datos generales (etiqueta/valor en grilla, no un párrafo corrido)
    estilo_etiqueta = ParagraphStyle("etiqueta_pdf", fontName="Helvetica-Bold", fontSize=9, textColor=colors.HexColor("#0B3B8A"))
    estilo_valor = ParagraphStyle("valor_pdf", fontName="Helvetica", fontSize=9, textColor=colors.HexColor("#222222"))
    mitad = PDF_ANCHO_UTIL / 2 - 85
    info_data = [
        [Paragraph("Grupo Vía", estilo_etiqueta), Paragraph(xml_escape(str(resumen["grupo_via"])), estilo_valor),
         Paragraph("Fecha", estilo_etiqueta), Paragraph(xml_escape(str(resumen["fecha"])), estilo_valor)],
        [Paragraph("Jefe de Grupo", estilo_etiqueta), Paragraph(xml_escape(jefe_de_grupo(resumen["asistencia"])), estilo_valor),
         Paragraph("Jornada", estilo_etiqueta), Paragraph(f"{resumen['horas_dia']} h/trabajador", estilo_valor)],
        [Paragraph("Ubicación", estilo_etiqueta), Paragraph(xml_escape(str(resumen.get("ubicacion") or "—")), estilo_valor), "", ""],
    ]
    info_table = Table(info_data, colWidths=[85, mitad, 85, mitad])
    info_table.setStyle(TableStyle([
        ("SPAN", (1, 2), (3, 2)),
        ("LINEBELOW", (0, 0), (-1, -2), 0.4, colors.HexColor("#E3E5E8")),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    el.append(info_table)
    el.append(Spacer(1, 14))

    el.append(_seccion_pdf("Trabajos"))
    el.append(Spacer(1, 4))
    headers_trab = ["Actividad", "Collera Desde", "Collera Hasta", "Km Desde", "Km Hasta", "Unidad", "Cant.", "N° Trab.", "HH"]
    anchos_trab = [130, 58, 58, 42, 42, 42, 38, 42, 38]
    filas_trab = [
        [t["actividad"], t["collera_desde_id"], t["collera_hasta_id"], t["km_desde"], t["km_hasta"], t["unidad"], t["cantidad"], t["hombres"], t["hh"]]
        for t in resumen["trabajos"]
    ]
    el.append(_tabla_pdf(headers_trab, filas_trab, anchos_trab))
    el.append(Spacer(1, 12))

    if resumen.get("colleras"):
        el.append(_seccion_pdf("Control de Durmientes por Collera (Norma NS-01-01-00)"))
        el.append(Spacer(1, 4))
        # En terreno solo se marca Bueno/Malo: se muestran solo los indicadores que aplican.
        headers_col = ["Collera", "Ubicación", "Durmientes malos", "N° Buenos", "N° Malos", "Efectivos", "Mín. Efect.", "Racha", "Estado"]
        anchos_col = [40, 50, 100, 40, 40, 58, 50, 40, 92]
        filas_col = [
            [c["collera_id"], c["ubicacion"], ", ".join(str(p) for p in _cd_malos(c["secuencia"])) or "—",
             c["efectivos"], c["n_malos"], c["efectivos"], c["min_efectivos"], c["racha_consec"], c["estado_general"]]
            for c in resumen["colleras"]
        ]
        el.append(_tabla_pdf(headers_col, filas_col, anchos_col))
        el.append(Spacer(1, 12))

    el.append(_seccion_pdf("Equipos"))
    el.append(Spacer(1, 4))
    filas_equ = [[e["nombre"], e["cantidad"]] for e in resumen["equipos"]]
    el.append(_tabla_pdf(["Equipo", "Cantidad"], filas_equ, [PDF_ANCHO_UTIL - 90, 90]))
    el.append(Spacer(1, 12))

    el.append(_seccion_pdf("Materiales"))
    el.append(Spacer(1, 4))
    filas_mat = [[_resolver_nombre(m), m["cantidad"], m.get("estado", "")] for m in resumen["materiales"]]
    el.append(_tabla_pdf(["Material", "Cantidad", "Estado"], filas_mat, [PDF_ANCHO_UTIL - 190, 80, 110]))
    el.append(Spacer(1, 12))

    el.append(_seccion_pdf("Observaciones"))
    el.append(Spacer(1, 6))
    el.append(Paragraph(xml_escape(str(resumen["observaciones"] or "Sin observaciones.")), styles["Normal"]))
    el.append(Spacer(1, 12))

    el.append(_seccion_pdf("Asistencia"))
    el.append(Spacer(1, 4))
    filas_asi = [[a["nombre"], a["cargo"], a["estado"]] for a in resumen["asistencia"]]
    el.append(_tabla_pdf(["Trabajador", "Cargo", "Estado"], filas_asi, [PDF_ANCHO_UTIL - 220, 130, 90]))

    # Aprobaciones de SACYR y ADI (ITO) del aviso del reporte (para el Estado de Pago).
    aprobaciones = resumen.get("aprobaciones") or aprobaciones_de_reporte(resumen["reporte_id"])
    el.append(Spacer(1, 12))
    el.append(_seccion_pdf("Aprobaciones"))
    el.append(Spacer(1, 4))
    el.append(_tabla_pdf(["Perfil", "Estado", "Fecha", "Responsable", "Observación"],
                         [[a["rol"], a["estado"], a["fecha"], a["responsable"], a["obs"]] for a in aprobaciones],
                         [70, 60, 80, 110, PDF_ANCHO_UTIL - 320]))

    if resumen["fotos"]:
        el.append(Spacer(1, 12))
        el.append(_seccion_pdf("Fotografías"))
        el.append(Spacer(1, 8))
        for nombre, ruta in resumen["fotos"]:
            try:
                with PILImage.open(ruta) as im:
                    w, h = im.size
                ancho = 13 * cm
                alto = ancho * h / w
                el.append(RLImage(ruta, width=ancho, height=alto))
                el.append(Spacer(1, 8))
            except Exception:
                el.append(Paragraph(xml_escape(f"(No se pudo incrustar: {nombre})"), styles["Normal"]))

    pie_pagina = lambda c, d: _pie_pagina_pdf(c, d, resumen["reporte_id"], codigo)
    doc.title = codigo  # título del PDF (propiedades del documento)
    doc.build(el, onFirstPage=pie_pagina, onLaterPages=pie_pagina)
    return buf.getvalue()

def _excel_validado(generador, resumen: dict) -> bytes:
    """Genera el Excel y comprueba que se pueda volver a abrir. Si falla o sale inválido,
    reintenta sin fotos, y si vuelve a fallar, sin la hoja de durmientes."""
    for intento, variante in enumerate((resumen, {**resumen, "fotos": []}, {**resumen, "fotos": [], "colleras": []})):
        try:
            datos = generador(variante)
            if _validar_xlsx(datos):
                if intento:
                    print(f"[AVISO Excel] {resumen.get('reporte_id')}: generado en la variante {intento} (sin fotos/durmientes)", flush=True)
                return datos
        except Exception as error:
            print(f"[ERROR Excel] {resumen.get('reporte_id')} variante {intento}: {type(error).__name__}: {error}", flush=True)
    raise RuntimeError("No se pudo generar un Excel válido para el reporte.")

def generar_documentos_reporte(resumen: dict):
    """Genera el Excel y PDF individuales. Si una foto hace fallar la incrustación
    (formatos raros de cámara que a veces se cuelan), reintenta sin fotos para que
    el reporte —ya guardado en el libro maestro— nunca se pierda por esto."""
    excel_bytes = _excel_validado(generar_excel_reporte, resumen)
    try:
        pdf_bytes = generar_pdf_reporte(resumen)
    except Exception:
        pdf_bytes = generar_pdf_reporte({**resumen, "fotos": []})
    return excel_bytes, pdf_bytes

# -------------------------
# Reportes por mes y aprobaciones (Estado de Pago)
# El mes de un reporte se deriva de su Fecha (str(Fecha)[:7]): sirve igual para los reportes
# ya guardados, sin agregar columnas ni migrar datos.
# -------------------------
def _mes_de(fecha) -> str:
    """'AAAA-MM' de una fecha guardada (texto 'AAAA-MM-DD…' o número de serie antiguo)."""
    return str(_fecha_desde_serial(fecha) or "")[:7]

def _clave_mes(anio, mes) -> str | None:
    return f"{int(anio):04d}-{int(mes):02d}" if anio and mes else None

def nombre_mes(clave_mes: str) -> str:
    try:
        return f"{MESES_ES[int(clave_mes[5:7]) - 1]} {clave_mes[:4]}"
    except (ValueError, IndexError):
        return "Sin fecha"

def reportes_del_mes(anio=None, mes=None, ids=None) -> pd.DataFrame:
    """Reportes cuya Fecha cae en el mes dado (o todos si no se indica mes), y si se pasa
    `ids` solo esos ReporteID. Salen ordenados por fecha y cuadrilla (Grupo Vía)."""
    df = _leer_hoja_df("Reportes")
    if df.empty:
        return df
    clave = _clave_mes(anio, mes)
    if clave:
        df = df[df["Fecha"].map(_mes_de) == clave]
    if ids is not None:
        df = df[df["ReporteID"].astype(str).isin({str(i) for i in ids})]
    return df.assign(_f=df["Fecha"].map(lambda f: str(_fecha_desde_serial(f) or "")[:10]),
                     _g=df["GrupoVia"].astype(str)).sort_values(["_f", "_g", "ReporteID"]).drop(columns=["_f", "_g"])

def meses_con_reportes() -> list:
    """['AAAA-MM', …] con reportes, del más reciente al más antiguo."""
    df = _leer_hoja_df("Reportes")
    if df.empty:
        return []
    return sorted({m for m in df["Fecha"].map(_mes_de) if len(m) == 7}, reverse=True)

def aprobaciones_de_reporte(reporte_id: str, avisos: pd.DataFrame | None = None) -> list:
    """Estado de las aprobaciones de SACYR y ADI (ITO) del aviso ligado a un Reporte Diario:
    [{rol, estado, fecha, responsable, obs}]. Estados: Aprobado (flag Aprobado* activo),
    Rechazado (aviso Rechazado en ese nivel), Observado (aviso Observado y ese rol dejó
    observación) o Pendiente. Sin aviso: ambos Pendiente."""
    avisos = st.session_state.get("avisos") if avisos is None else avisos
    fila = None
    if avisos is not None and not avisos.empty and "ReporteID" in avisos.columns:
        coincide = avisos[avisos["ReporteID"].astype(str) == str(reporte_id)]
        if not coincide.empty:
            fila = coincide.iloc[-1]
    resultado = []
    for rol, sufijo in (("SACYR", "Sacyr"), ("ADI (ITO)", "ADI")):
        perfil = "Sacyr" if sufijo == "Sacyr" else "ADI (ITO)"
        dato = {"rol": rol, "estado": "Pendiente", "fecha": "", "responsable": "", "obs": ""}
        if fila is not None:
            obs = str(_limpiar_valor(fila.get(f"Obs{sufijo}")) or "").strip()
            if _a_bool(fila.get(f"Aprobado{sufijo}")):
                dato.update(estado="Aprobado", fecha=str(_limpiar_valor(fila.get(f"FechaVal{sufijo}")) or ""),
                            responsable=str(_limpiar_valor(fila.get(f"RespVal{sufijo}")) or ""), obs=obs)
            elif fila.get("Estado") == "Rechazado" and fila.get("ValidacionNivel") == perfil:
                dato.update(estado="Rechazado", obs=obs)
            elif fila.get("Estado") == "Observado" and obs:
                dato.update(estado="Observado", obs=obs)
        resultado.append(dato)
    return resultado

def _texto_aprobacion(a: dict) -> str:
    partes = [a["estado"]]
    if a["fecha"]:
        partes.append(a["fecha"])
    if a["responsable"]:
        partes.append(a["responsable"])
    return " · ".join(partes)

def _filas_aprobaciones_periodo(df_rep: pd.DataFrame) -> list:
    """[Reporte, Fecha, Grupo Vía, Sacyr, ADI] para la hoja/tabla de aprobaciones."""
    filas = []
    for _, rep in df_rep.iterrows():
        sacyr, adi = aprobaciones_de_reporte(str(rep["ReporteID"]))
        filas.append([rep["ReporteID"], str(rep["Fecha"])[:10], rep["GrupoVia"], _texto_aprobacion(sacyr), _texto_aprobacion(adi)])
    return filas

def _filas_respaldo_plano(anio=None, mes=None, ids=None) -> list:
    """Arma las filas planas del histórico (una fila por actividad, con Equipo/Materiales/
    Fotos-Observación/Asistencia condensados cada uno en una sola celda), opcionalmente solo
    de un mes según la Fecha del reporte -- compartido entre el Excel y el PDF de respaldo."""
    df_rep = reportes_del_mes(anio, mes, ids)
    if df_rep.empty:
        return []
    df_trab = _leer_hoja_df("Trabajos")
    df_equ = _leer_hoja_df("Equipos")
    df_mat = _leer_hoja_df("Materiales")
    df_asi = _leer_hoja_df("Asistencia")
    df_fot = _leer_hoja_df("Fotos")

    filas = []
    for _, rep in df_rep.iterrows():
        rid = rep["ReporteID"]
        trabajos_rep = df_trab[df_trab["ReporteID"] == rid]
        if trabajos_rep.empty:
            continue

        equipo_txt = ", ".join(
            f"{r['Equipo']} ({_num(r['Cantidad']):.0f})" for _, r in df_equ[df_equ["ReporteID"] == rid].iterrows()
        ) or "—"
        material_txt = ", ".join(
            f"{r['Material']} ({_num(r['Cantidad']):.0f}, {r.get('Estado') or '—'})"
            for _, r in df_mat[df_mat["ReporteID"] == rid].iterrows()
        ) or "—"
        fotos_lista = df_fot[df_fot["ReporteID"] == rid]["NombreArchivo"].tolist()
        partes_fo = []
        if fotos_lista:
            partes_fo.append("Fotos: " + ", ".join(fotos_lista))
        obs = rep.get("Observaciones")
        if isinstance(obs, str) and obs.strip():
            partes_fo.append(f"Obs: {obs}")
        fotos_obs_txt = " | ".join(partes_fo) or "—"
        asistencia_rep = df_asi[df_asi["ReporteID"] == rid]
        asistencia_txt = ", ".join(
            f"{r['Trabajador']} ({r['Cargo']}) - {r['Estado']}" for _, r in asistencia_rep.iterrows()
        ) or "—"

        ubicacion = rep.get("Ubicacion")
        ubicacion_txt = ubicacion if isinstance(ubicacion, str) and ubicacion.strip() else "—"

        for _, t in trabajos_rep.iterrows():
            filas.append([
                rep["GrupoVia"], jefe_de_grupo(asistencia_rep), rep["Fecha"], ubicacion_txt,
                t["Actividad"], t.get("ColleraDesdeID", ""), t.get("ColleraHastaID", ""), t["KmDesde"], t["KmHasta"], t["Unidad"], t["Cantidad"], t["HH"],
                equipo_txt, material_txt, fotos_obs_txt, asistencia_txt,
            ])
    return filas

def nombre_archivo_respaldo(extension: str, anio=None, mes=None, prefijo: str = "reportes") -> str:
    clave = _clave_mes(anio, mes)
    return f"{prefijo}_{clave}.{extension}" if clave else f"{prefijo}_diarios_respaldo.{extension}"

def _hoja_encabezada(wb, titulo: str, columnas: list, filas: list, anchos: list):
    ws = wb.create_sheet(titulo)
    ws.append(columnas)
    for fila in filas:
        _agregar_fila(ws, fila)
    for celda in ws[1]:
        celda.font = openpyxl.styles.Font(bold=True, color="FFFFFF")
        celda.fill = openpyxl.styles.PatternFill("solid", fgColor="0B3B8A")
    _ajustar_anchos_columnas(ws, anchos)

def excel_desde_tablas(tablas: dict) -> bytes:
    """.xlsx real con una hoja por tabla ({nombre_hoja: DataFrame}), encabezado azul y
    columnas separadas. Es lo que se descarga desde las pantallas con tablas: el «CSV» del
    menú de la tabla de Streamlit abre en Excel todo en una sola columna."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for nombre, df in tablas.items():
        df = df.fillna("")
        _hoja_encabezada(wb, nombre[:31], [str(c) for c in df.columns], df.values.tolist(),
                         [max(12, min(40, len(str(c)) + 4)) for c in df.columns])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def boton_excel_tablas(etiqueta: str, tablas: dict, nombre_archivo: str, clave: str):
    st.download_button(etiqueta, data=excel_desde_tablas(tablas), file_name=nombre_archivo,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       key=clave, width="stretch", on_click="ignore")

def _construir_respaldo_excel(anio=None, mes=None, con_extras: bool = True, ids=None, codigo: str | None = None) -> bytes | None:
    filas = _filas_respaldo_plano(anio, mes, ids)
    if not filas:
        return None
    clave = _clave_mes(anio, mes)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resumen"
    if codigo:  # informe diario (INF): el código de control documental va arriba
        wb.properties.title = codigo
        ws.append([f"Código: {codigo}"])
        ws["A1"].font = openpyxl.styles.Font(bold=True, color="0B3B8A")
        ws.append([])
    fila_encabezado = ws.max_row + 1 if codigo else 1
    ws.append(FLAT_HEADERS)
    for fila in filas:
        _agregar_fila(ws, fila)
    _ajustar_anchos_columnas(ws, FLAT_COL_WIDTHS)

    # Aprobaciones de SACYR y ADI de cada reporte del período (para el Estado de Pago).
    _hoja_encabezada(wb, "Aprobaciones", ["Reporte", "Fecha", "Grupo Vía", "SACYR", "ADI (ITO)"],
                     _filas_aprobaciones_periodo(reportes_del_mes(anio, mes, ids)), [12, 12, 10, 45, 45])
    ws.auto_filter.ref = f"A{fila_encabezado}:{get_column_letter(len(FLAT_HEADERS))}{ws.max_row}"
    ws.freeze_panes = f"A{fila_encabezado + 1}"

    if con_extras:
        # Inspecciones de colleras, en el formato del Excel de control (filtradas por mes si corresponde).
        df_insp = _leer_hoja_df("InspeccionColleras")
        if not df_insp.empty and clave:
            df_insp = df_insp[df_insp["Fecha"].map(_mes_de) == clave]
        if not df_insp.empty and ids is not None:
            df_insp = df_insp[df_insp["ReporteID"].astype(str).isin({str(i) for i in ids})]
        if not df_insp.empty:
            hoja_excel_durmientes(wb, colleras_desde_inspecciones(df_insp), con_reporte=True)

        # OTs y su bitácora (qué pasó, qué se hizo, qué queda pendiente en cada paso).
        df_ots = st.session_state.get("ots", pd.DataFrame())
        df_bit = _leer_hoja_df("OTHistorial")
        if ids is not None:  # selección de reportes: las OTs no cuelgan de un reporte, no se incluyen
            df_ots, df_bit = df_ots.iloc[0:0], df_bit.iloc[0:0]
        elif clave:
            if not df_ots.empty:
                df_ots = df_ots[df_ots["FechaProgramada"].map(_mes_de) == clave]
            if not df_bit.empty:
                df_bit = df_bit[df_bit["FechaHora"].map(_mes_de) == clave]
        for titulo, df_hoja, columnas, anchos in (
            ("OTs", df_ots, OTS_COLUMNS, [11, 11, 30, 18, 16, 13, 16, 18]),
            ("Bitácora OTs", df_bit, OT_HISTORIAL_COLUMNS, [11, 11, 16, 18, 14, 18, 13, 40, 40, 40, 30]),
        ):
            if df_hoja is not None and not df_hoja.empty:
                _hoja_encabezada(wb, titulo, columnas, df_hoja.reindex(columns=columnas).fillna("").values.tolist(), anchos)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generar_respaldo_plano(anio=None, mes=None, ids=None, codigo: str | None = None) -> bytes | None:
    """Resumen legible del histórico en Excel (todo, o solo un mes según la Fecha del
    reporte). El libro maestro sigue normalizado en hojas separadas para Power BI; esto es una
    vista aparte para leer rápido. Se valida antes de entregarlo: si sale inválido, se
    regenera sin las hojas de durmientes y OTs."""
    for con_extras in (True, False):
        try:
            datos = _construir_respaldo_excel(anio, mes, con_extras, ids, codigo)
        except Exception as error:
            print(f"[ERROR Excel histórico] extras={con_extras}: {type(error).__name__}: {error}", flush=True)
            continue
        if datos is None or _validar_xlsx(datos):
            return datos
    raise RuntimeError("No se pudo generar un Excel válido del histórico.")

def generar_respaldo_pdf(anio=None, mes=None, ids=None, codigo: str | None = None) -> bytes | None:
    """Misma información que generar_respaldo_plano() pero en PDF (apaisado, para que
    quepan las 16 columnas), organizada por fecha y, dentro de cada fecha, por cuadrilla
    (Grupo Vía), más la tabla de aprobaciones de SACYR y ADI al final. Con `codigo` es el
    informe diario (INF) de un día: el código va bajo el título y en el pie de página."""
    filas = _filas_respaldo_plano(anio, mes, ids)
    if not filas:
        return None
    clave = _clave_mes(anio, mes)
    titulo = f"REPORTES DIARIOS — {nombre_mes(clave).upper()}" if clave else "RESPALDO HISTÓRICO — REPORTES DIARIOS"
    if codigo:
        dia = str(_fecha_desde_serial(filas[0][2]) or "")[:10]
        titulo = f"INFORME DIARIO — {dia[8:10]}-{dia[5:7]}-{dia[:4]}" if len(dia) == 10 else "INFORME DIARIO"

    ancho_pagina = landscape(A4)
    ancho_util = ancho_pagina[0] - 2.4 * cm
    anchos = [32, 50, 42, 50, 72, 38, 38, 32, 32, 28, 28, 28, 58, 58, 58, 58]  # suma ~704, cabe en ~704pt

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=ancho_pagina, topMargin=1.2 * cm, bottomMargin=1.6 * cm,
                             leftMargin=1.2 * cm, rightMargin=1.2 * cm)

    estilo_banner = ParagraphStyle("banner_resp", fontName="Helvetica-Bold", fontSize=13, textColor=colors.white)
    banner = Table([[Paragraph(titulo, estilo_banner)]], colWidths=[ancho_util])
    banner.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#0B3B8A")),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
    ]))
    estilo_sub = ParagraphStyle("sub_resp", fontName="Helvetica", fontSize=8, textColor=colors.HexColor("#6c757d"))
    el = [
        banner,
        Spacer(1, 8),
        *([Paragraph(f"<b>Código:</b> {xml_escape(codigo)}", ParagraphStyle(
            "cod_resp", fontName="Helvetica", fontSize=9, textColor=colors.HexColor("#0B3B8A"))), Spacer(1, 3)]
          if codigo else []),
        Paragraph(f"{len(filas)} actividades registradas · Generado {ahora().strftime('%d-%m-%Y %H:%M')}", estilo_sub),
        Spacer(1, 6),
    ]
    estilo_fecha = ParagraphStyle("fecha_resp", fontName="Helvetica-Bold", fontSize=11, textColor=colors.HexColor("#0B3B8A"), spaceBefore=8)
    estilo_grupo = ParagraphStyle("grupo_resp", fontName="Helvetica-Bold", fontSize=9, textColor=colors.HexColor("#3D7DD9"), spaceBefore=4)
    fecha_ant = None
    for (fecha_txt, grupo), tramo in itertools.groupby(
            filas, key=lambda f: (str(_fecha_desde_serial(f[2]) or "")[:10], str(f[0]))):
        if fecha_txt != fecha_ant:
            el.append(Paragraph(f"Fecha: {xml_escape(fecha_txt or 'Sin fecha')}", estilo_fecha))
            fecha_ant = fecha_txt
        el.append(Paragraph(f"Cuadrilla {xml_escape(grupo)}", estilo_grupo))
        el.append(Spacer(1, 3))
        el.append(_tabla_pdf(FLAT_HEADERS, list(tramo), anchos))
    el += [
        Spacer(1, 14),
        Paragraph("<b>Aprobaciones SACYR y ADI (ITO)</b>", ParagraphStyle("t_ap", fontName="Helvetica-Bold", fontSize=10)),
        Spacer(1, 4),
        _tabla_pdf(["Reporte", "Fecha", "Grupo Vía", "SACYR", "ADI (ITO)"],
                   _filas_aprobaciones_periodo(reportes_del_mes(anio, mes, ids)), [70, 70, 60, 252, 252]),
    ]

    def _pie(c, d):
        c.saveState()
        c.setFont("Helvetica", 7)
        c.setFillColor(colors.HexColor("#8A8F98"))
        c.drawString(1.2 * cm, 0.9 * cm, (codigo or (nombre_mes(clave) if clave else 'Respaldo histórico'))
                     + f" · Generado {ahora().strftime('%d-%m-%Y %H:%M')}")
        c.drawRightString(ancho_pagina[0] - 1.2 * cm, 0.9 * cm, f"Página {d.page}")
        c.restoreState()

    if codigo:
        doc.title = codigo
    doc.build(el, onFirstPage=_pie, onLaterPages=_pie)
    return buf.getvalue()

def generar_respaldo_fotos_zip(anio=None, mes=None, ids=None) -> bytes | None:
    """ZIP con las fotos del histórico (todo o un mes), una carpeta por ReporteID. Las fotos
    que ya no están en el disco local (reinicio de Streamlit Cloud) se recuperan desde Sheets."""
    df_fot = _leer_hoja_df("Fotos")
    if df_fot.empty:
        return None
    if _clave_mes(anio, mes) or ids is not None:
        ids_mes = set(reportes_del_mes(anio, mes, ids)["ReporteID"].astype(str))
        df_fot = df_fot[df_fot["ReporteID"].astype(str).isin(ids_mes)]
    registros = [(str(f["ReporteID"]), str(f["NombreArchivo"]), f.get("RutaArchivo")) for _, f in df_fot.iterrows()]
    _restaurar_fotos_desde_sheets([(rid, nombre) for rid, nombre, _ in registros])
    buf = io.BytesIO()
    n = 0
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_STORED) as zf:  # JPEG ya viene comprimido
        for rid, nombre, ruta_original in dict.fromkeys(registros):
            ruta = _ubicar_foto(rid, nombre, ruta_original)
            if ruta:
                zf.write(ruta, arcname=f"{rid}/{nombre}")
                n += 1
    return buf.getvalue() if n else None

def preparar_paquete_respaldo(anio=None, mes=None, ids=None, codigo: str | None = None) -> dict:
    """Excel, PDF y ZIP de fotos del período o de los reportes `ids`. Cada archivo se genera
    por separado: si uno falla (p.ej. el Excel con muchos reportes) los otros se entregan igual
    y el motivo queda en «errores», en vez de que el botón desaparezca sin explicación.
    `codigo`: código de control documental del informe diario (INF), va dentro del Excel y PDF."""
    paquete = {"excel": None, "pdf": None, "zip": None, "errores": []}
    for clave, nombre, generador in (
            ("excel", "Excel", lambda a, m, i: generar_respaldo_plano(a, m, i, codigo)),
            ("pdf", "PDF", lambda a, m, i: generar_respaldo_pdf(a, m, i, codigo)),
            ("zip", "Fotos", generar_respaldo_fotos_zip)):
        try:
            paquete[clave] = generador(anio, mes, ids)
        except Exception as error:
            print(f"[ERROR descarga {nombre}] {type(error).__name__}: {error}", flush=True)
            paquete["errores"].append(f"{nombre}: {type(error).__name__}: {error}")
    return paquete

def mostrar_botones_respaldo(paquete: dict, clave: str):
    """Botones Excel / PDF / Fotos de un paquete de preparar_paquete_respaldo(). paquete debe
    traer «archivos» = (nombre xlsx, nombre pdf, nombre zip)."""
    for error in paquete.get("errores", []):
        st.error(f"No se pudo generar → {error}")
    if not (paquete["excel"] or paquete["pdf"] or paquete["zip"]) and not paquete.get("errores"):
        st.info("No hay Reportes Diarios en esta selección.")
    col_excel, col_pdf, col_fotos = st.columns(3)
    with col_excel:
        if paquete["excel"]:
            st.download_button("💾  Excel", data=paquete["excel"], file_name=paquete["archivos"][0],
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               key=f"{clave}_excel", width="stretch", on_click="ignore")
    with col_pdf:
        if paquete["pdf"]:
            st.download_button("📄  PDF", data=paquete["pdf"], file_name=paquete["archivos"][1],
                               mime="application/pdf", key=f"{clave}_pdf", width="stretch", on_click="ignore")
    with col_fotos:
        if paquete["zip"]:
            st.download_button("🖼️  Fotos (ZIP)", data=paquete["zip"], file_name=paquete["archivos"][2],
                               mime="application/zip", key=f"{clave}_fotos", width="stretch", on_click="ignore")
        elif not paquete.get("errores"):
            st.caption("Sin fotos disponibles en esta selección.")

def resumen_desde_historico(reporte_id: str) -> dict | None:
    """Arma el mismo 'resumen' que produce guardar_reporte(), pero leyendo un reporte ya
    guardado desde Sheets/Excel -- para volver a generar su Excel y PDF (con fotos)."""
    df_rep = _leer_hoja_df("Reportes")
    if df_rep.empty:
        return None
    fila_rep = df_rep[df_rep["ReporteID"].astype(str) == str(reporte_id)]
    if fila_rep.empty:
        return None
    rep = fila_rep.iloc[0]

    def _de(nombre_hoja):
        df = _leer_hoja_df(nombre_hoja)
        return df[df["ReporteID"].astype(str) == str(reporte_id)] if not df.empty else df

    def _txt(v):
        return "" if v is None or (isinstance(v, float) and pd.isna(v)) else v

    trabajos = [
        {"actividad": t["Actividad"], "collera_desde_id": _txt(t.get("ColleraDesdeID")),
         "collera_hasta_id": _txt(t.get("ColleraHastaID")), "km_desde": _txt(t["KmDesde"]),
         "km_hasta": _txt(t["KmHasta"]), "unidad": _txt(t["Unidad"]), "cantidad": _num(t["Cantidad"]),
         "hombres": int(_num(t["Hombres"])), "hh": _num(t["HH"])}
        for _, t in _de("Trabajos").iterrows()
    ]
    equipos = [{"nombre": e["Equipo"], "cantidad": _num(e["Cantidad"])} for _, e in _de("Equipos").iterrows()]
    materiales = [
        {"nombre": m["Material"], "cantidad": _num(m["Cantidad"]), "estado": _txt(m.get("Estado"))}
        for _, m in _de("Materiales").iterrows()
    ]
    asistencia = [
        {"nombre": a["Trabajador"], "cargo": a["Cargo"], "estado": a["Estado"]}
        for _, a in _de("Asistencia").iterrows()
    ]
    df_fot = _de("Fotos")
    _restaurar_fotos_desde_sheets([(reporte_id, n) for n in df_fot["NombreArchivo"].astype(str)] if not df_fot.empty else [])
    fotos = []
    for _, f in df_fot.iterrows():
        ruta = _ubicar_foto(reporte_id, f["NombreArchivo"], f.get("RutaArchivo"))
        if ruta:
            fotos.append((str(f["NombreArchivo"]), ruta))

    fecha = str(rep["Fecha"])[:10]
    try:
        horas_dia = horas_jornada_por_fecha(datetime.strptime(fecha, "%Y-%m-%d"))
    except ValueError:
        horas_dia = "—"
    return {
        "reporte_id": str(reporte_id), "fecha": fecha, "grupo_via": _txt(rep["GrupoVia"]),
        "usuario": _txt(rep["Usuario"]), "horas_dia": horas_dia,
        "ubicacion": _txt(rep.get("Ubicacion")), "observaciones": _txt(rep.get("Observaciones")),
        "trabajos": trabajos, "equipos": equipos, "materiales": materiales,
        "asistencia": asistencia, "fotos": fotos,
        "aprobaciones": aprobaciones_de_reporte(str(reporte_id)),
        "colleras": colleras_desde_inspecciones(inspecciones_filtradas(fecha, str(_txt(rep["Usuario"])), str(reporte_id))),
        "total_hh": sum(t["hh"] for t in trabajos),
        "codigo": codigo_reporte(reporte_id, fecha, rep["GrupoVia"], df_rep),
    }

def mostrar_detalle_reporte_diario(reporte_id: str):
    """Vista de solo lectura de un Reporte Diario, para que el validador vea exactamente
    lo que ingresó Personal de Terreno (sin poder editarlo desde acá)."""
    df_rep = _leer_hoja_df("Reportes")
    df_trab = _leer_hoja_df("Trabajos")
    df_equ = _leer_hoja_df("Equipos")
    df_mat = _leer_hoja_df("Materiales")
    df_asi = _leer_hoja_df("Asistencia")
    df_fot = _leer_hoja_df("Fotos")
    if df_rep.empty:
        st.info("No se encontró el archivo de Reportes Diarios.")
        return

    fila_rep = df_rep[df_rep["ReporteID"] == reporte_id]
    if fila_rep.empty:
        st.info("Este Reporte Diario ya no está disponible (puede haberse limpiado el respaldo).")
        return
    rep = fila_rep.iloc[0]

    codigo = codigo_reporte(reporte_id, rep["Fecha"], rep["GrupoVia"], df_rep)
    st.caption(f"📄 Reporte {reporte_id} · Grupo Vía {rep['GrupoVia']} · {rep['Fecha']} · "
               f"Jefe de Grupo: {jefe_de_grupo(df_asi[df_asi['ReporteID'] == reporte_id])} · "
               f"enviado desde la cuenta {rep['Usuario']}")
    st.caption(f"🗂️ Código: {codigo}")
    ubicacion = rep.get("Ubicacion")
    if isinstance(ubicacion, str) and ubicacion.strip():
        st.caption(f"📍 Ubicación: {ubicacion}")

    st.markdown("**🛠️ Trabajos**")
    trabajos_rep = df_trab[df_trab["ReporteID"] == reporte_id].drop(columns=["ReporteID"])
    if not trabajos_rep.empty:
        st.dataframe(trabajos_rep, hide_index=True, width="stretch")
    else:
        st.caption("Sin actividades registradas.")

    insp_rep = inspecciones_filtradas(str(rep["Fecha"])[:10], str(rep["Usuario"]), str(reporte_id))
    if not insp_rep.empty:
        st.markdown("**🛤️ Control de Durmientes por Collera**")
        for c in colleras_desde_inspecciones(insp_rep):
            with st.container(border=True):
                st.markdown(f"**Collera {c['collera_id']}** · {c['ubicacion']}")
                st.markdown(franja_durmientes(c["secuencia"]))
                badge(c["estado_general"], TIPO_BADGE_ESTADO.get(c["estado_general"], "info"))
                st.dataframe(tabla_indicadores_collera(c), hide_index=True, width="stretch")
        st.caption("🟩 Bueno · 🟥 Malo · 🟦 Nuevo · 🟪 Reemplazado · ⬜ sin inspeccionar")

    st.markdown("**🚜 Equipos**")
    equipos_rep = df_equ[df_equ["ReporteID"] == reporte_id].drop(columns=["ReporteID"])
    if not equipos_rep.empty:
        st.dataframe(equipos_rep, hide_index=True, width="stretch")
    else:
        st.caption("Sin equipos registrados.")

    st.markdown("**📦 Materiales**")
    materiales_rep = df_mat[df_mat["ReporteID"] == reporte_id].drop(columns=["ReporteID"])
    if not materiales_rep.empty:
        st.dataframe(materiales_rep, hide_index=True, width="stretch")
    else:
        st.caption("Sin materiales registrados.")

    st.markdown("**👷 Asistencia**")
    asistencia_rep = df_asi[df_asi["ReporteID"] == reporte_id]
    if not asistencia_rep.empty:
        st.dataframe(asistencia_rep[["Trabajador", "Cargo", "Estado"]], hide_index=True, width="stretch")
    else:
        st.caption("Sin asistencia registrada.")

    st.markdown("**📝 Observaciones**")
    obs = rep.get("Observaciones")
    st.write(obs if isinstance(obs, str) and obs.strip() else "—")

    st.markdown("**📷 Fotografías**")
    fotos_rep = df_fot[df_fot["ReporteID"] == reporte_id]
    if not fotos_rep.empty:
        _restaurar_fotos_desde_sheets([(reporte_id, n) for n in fotos_rep["NombreArchivo"].astype(str)])
        cols = st.columns(2)
        for i, (_, f) in enumerate(fotos_rep.iterrows()):
            ruta = _ubicar_foto(reporte_id, f["NombreArchivo"], f["RutaArchivo"])
            with cols[i % 2]:
                if ruta:
                    st.image(ruta, caption=f["NombreArchivo"], width="stretch")
                else:
                    st.caption(f"(No disponible: {f['NombreArchivo']})")
    else:
        st.caption("Sin fotografías.")

    st.markdown("**⬇️ Descargar este reporte**")
    clave_docs = f"docs_historico_{reporte_id}"
    if st.button("📄 Preparar Excel y PDF", key=f"btn_prep_docs_{reporte_id}", width="stretch"):
        with st.spinner("Generando documentos..."):
            resumen = resumen_desde_historico(reporte_id)
            docs = {"excel": None, "pdf": None, "errores": []}
            if resumen is None:
                docs["errores"].append("no se encontró el reporte en el histórico")
            else:
                # Por separado: si el Excel falla, el PDF se entrega igual y se ve el motivo.
                for clave, generador in (("excel", lambda r: _excel_validado(generar_excel_reporte, r)),
                                         ("pdf", generar_pdf_reporte)):
                    try:
                        docs[clave] = generador(resumen)
                    except Exception as error:
                        if clave == "pdf":
                            try:
                                docs[clave] = generar_pdf_reporte({**resumen, "fotos": []})
                                continue
                            except Exception as error_sin_fotos:
                                error = error_sin_fotos
                        print(f"[ERROR {clave} reporte {reporte_id}] {type(error).__name__}: {error}", flush=True)
                        docs["errores"].append(f"{clave.upper()}: {type(error).__name__}: {error}")
            st.session_state[clave_docs] = docs
    docs = st.session_state.get(clave_docs)
    if isinstance(docs, dict):
        for error in docs["errores"]:
            st.error(f"No se pudo generar → {error}")
        d1, d2 = st.columns(2)
        with d1:
            if docs["excel"]:
                st.download_button(
                    "⬇️ Excel", data=docs["excel"], file_name=f"{codigo}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    key=f"btn_dl_excel_{reporte_id}", width="stretch", on_click="ignore",
                )
        with d2:
            if docs["pdf"]:
                st.download_button(
                    "⬇️ PDF", data=docs["pdf"], file_name=f"{codigo}.pdf", mime="application/pdf",
                    key=f"btn_dl_pdf_{reporte_id}", width="stretch", on_click="ignore",
                )

# -------------------------
# Perfiles / roles
# -------------------------
ROLES_VALIDADORES = ["Sacyr", "ADI (ITO)", "EFE", "Supervisor Subcontrato"]  # también son niveles de validación, en orden
PERFILES = ["Personal Terreno"] + ROLES_VALIDADORES

init_db()

def init_data():
    if "perfil" not in st.session_state:
        st.session_state.perfil = None
    if "usuario" not in st.session_state:
        st.session_state.usuario = ""
    if "login_form_counter" not in st.session_state:
        st.session_state.login_form_counter = 0
    if "page" not in st.session_state:
        st.session_state.page = "Inicio"
    if "activos" not in st.session_state:
        st.session_state.activos = load_activos()
    # Avisos, OTs y durmientes se refrescan en cada recarga (desde la caché de Sheets, 60 s),
    # para que se vea lo que guardaron otros usuarios sin tener que volver a iniciar sesión.
    # Si Sheets falla en un REFRESCO, se conserva lo que ya había en la sesión. Si falla la
    # PRIMERA carga, se lanza la excepción (la app muestra un error con «Reintentar»): nunca
    # se sigue con tablas vacías, porque al guardar reescribirían las hojas reales.
    # Cada carga deja una copia base (_base_*) para guardar solo lo que cambió esta sesión.
    for clave, cargador in (("avisos", load_avisos), ("ots", load_ots), ("durmientes_estado", load_durmientes_estado)):
        if clave in st.session_state:
            try:
                st.session_state[clave] = cargador()
            except Exception:
                continue
        elif clave != "durmientes_estado":
            st.session_state[clave] = cargador()
        else:
            continue
        st.session_state[f"_base_{clave}"] = st.session_state[clave].copy()
    if "durmientes_estado" not in st.session_state:
        df_estado = load_durmientes_estado()
        if df_estado.empty:
            df_estado = _seed_durmientes_estado_inicial()
            st.session_state.durmientes_estado = df_estado
            if not df_estado.empty:
                save_all_durmientes_estado()
        else:
            st.session_state.durmientes_estado = df_estado
    if "selected_aviso" not in st.session_state:
        st.session_state.selected_aviso = None
    if "reporte_trabajos" not in st.session_state:
        st.session_state.reporte_trabajos = []
    if "reporte_equipos_catalogo" not in st.session_state:
        st.session_state.reporte_equipos_catalogo = {nombre: {"usado": False, "cantidad": 1.0} for nombre in EQUIPOS_CATALOGO}
    if "reporte_equipos_otros" not in st.session_state:
        st.session_state.reporte_equipos_otros = []
    if "equipo_otro_form_counter" not in st.session_state:
        st.session_state.equipo_otro_form_counter = 0
    if "reporte_materiales" not in st.session_state:
        st.session_state.reporte_materiales = []
    if "reporte_asistencia" not in st.session_state:
        st.session_state.reporte_asistencia = []
    if "asistencia_form_counter" not in st.session_state:
        st.session_state.asistencia_form_counter = 0
    if "reporte_fotos_counter" not in st.session_state:
        st.session_state.reporte_fotos_counter = 0
    if "rep_ubicacion_gps" not in st.session_state:
        st.session_state.rep_ubicacion_gps = ""
    if "ubicacion_texto_counter" not in st.session_state:
        st.session_state.ubicacion_texto_counter = 0
    if "aviso_form_counter" not in st.session_state:
        st.session_state.aviso_form_counter = 0
    if "last_reporte" not in st.session_state:
        st.session_state.last_reporte = None
    if "last_reporte_excel" not in st.session_state:
        st.session_state.last_reporte_excel = None
    if "last_reporte_pdf" not in st.session_state:
        st.session_state.last_reporte_pdf = None

try:
    init_data()
except Exception as _error_carga:
    # Primera carga fallida (p.ej. Google Sheets caído o credenciales mal puestas): NO se
    # sigue con tablas vacías (crear un aviso o guardar el plan reescribiría las hojas reales).
    print(f"[ERROR carga inicial] {_error_carga}", flush=True)
    st.error("⚠️ No se pudo cargar la información desde Google Sheets. La app no continúa para no "
             "arriesgar los datos guardados. Revisa la conexión e intenta de nuevo; si se repite, "
             "avisa al administrador.")
    with st.expander("Detalle técnico (para el administrador)"):
        st.code(f"{type(_error_carga).__name__}: {_error_carga}", language=None)
    if st.button("🔄 Reintentar", key="btn_reintentar_carga"):
        st.rerun()
    st.stop()

def next_aviso_id():
    df = st.session_state.avisos
    nums = []
    for x in df["AvisoID"].astype(str).tolist():
        try:
            nums.append(int(x.split("-")[1]))
        except Exception:
            pass
    n = (max(nums) + 1) if nums else 1
    return f"EFE-{n:05d}"

def next_ot_id():
    df = st.session_state.ots
    nums = []
    for x in df["OTID"].astype(str).tolist():
        try:
            nums.append(int(x.split("-")[1]))
        except Exception:
            pass
    n = (max(nums) + 1) if nums else 1
    return f"OT-{n:05d}"

def now_str():
    return ahora().strftime("%Y-%m-%d %H:%M")

def new_row_id():
    return uuid.uuid4().hex[:8]

def new_trabajo_row():
    return {"id": new_row_id(), "actividad": ACTIVIDADES_TRABAJO[0], "pk": 33,
            "collera_desde_id": "", "collera_hasta_id": "", "km_desde": "", "km_hasta": "",
            "unidad": UNIDADES_TRABAJO[0], "cantidad": 0.0, "hombres": 0}

def new_material_row():
    return {"id": new_row_id(), "nombre": MATERIALES_CATALOGO[0], "nombre_custom": "", "cantidad": 0.0,
            "estado": ESTADOS_MATERIAL[0]}

def recordar_widget(clave: str, por_defecto=None, clave_mem: str | None = None):
    """Antes de dibujar un widget: si Streamlit borró su valor (se salió de la pantalla, o
    la sesión es nueva tras una caída), lo repone desde su copia *_mem."""
    if clave not in st.session_state:
        valor = st.session_state.get(clave_mem or f"{clave}_mem", por_defecto)
        if valor is not None:
            st.session_state[clave] = valor

def memorizar_widget(clave_mem: str, valor):
    st.session_state[clave_mem] = valor

def reset_reporte_form():
    for campo in ("rep_fecha", "rep_observaciones", "rep_ubicacion_texto"):
        st.session_state.pop(f"{campo}_mem", None)  # el Grupo Vía y el modo de ubicación se mantienen
    st.session_state.reporte_trabajos = []
    st.session_state.reporte_equipos_catalogo = {nombre: {"usado": False, "cantidad": 1.0} for nombre in EQUIPOS_CATALOGO}
    st.session_state.reporte_equipos_otros = []
    st.session_state.reporte_materiales = []
    st.session_state.reporte_asistencia = []
    st.session_state.reporte_fotos_counter += 1
    st.session_state.rep_ubicacion_gps = ""
    st.session_state.ubicacion_texto_counter += 1

def elapsed_str(fecha_hora_str: str) -> str:
    try:
        dt = datetime.strptime(fecha_hora_str, "%Y-%m-%d %H:%M")
    except Exception:
        return ""
    delta = ahora() - dt
    total_min = max(int(delta.total_seconds() // 60), 0)
    h, m = divmod(total_min, 60)
    if h >= 48:  # antes mostraba «994hr35»
        return f"{h // 24} d"
    return f"{h}hr{m}" if h > 0 else f"{m}min"

# -------------------------
# UI helpers
# -------------------------
def _slug(label: str) -> str:
    return label.replace(" ", "_").replace("(", "").replace(")", "")

def _ir_a(pagina: str, **estado):
    """Callback de navegación. Cambia de pantalla ANTES de la ejecución que provoca el toque,
    así cada toque corre la app UNA sola vez (antes: toque -> ejecución -> st.rerun() ->
    segunda ejecución completa, el doble de espera en el celular)."""
    for clave, valor in estado.items():
        st.session_state[clave] = valor
    st.session_state.page = pagina

def badge(text, kind="info"):
    colors = {"ok": "#198754", "warn": "#E0A458", "bad": "#dc3545", "info": "#0d6efd", "muted": "#6c757d"}
    bg = colors.get(kind, "#0d6efd")
    st.markdown(f"<span class='pill' style='background:{bg};color:white;'>{text}</span>", unsafe_allow_html=True)

def priority_kind(p):
    if p in ["Alta", "Crítica"]:
        return "bad"
    if p == "Media":
        return "warn"
    return "ok"

def app_header(title: str, back_page: str | None = None, right_icon: str = ""):
    if back_page:
        with st.container(key="header_row"):
            col1, col2 = st.columns([1, 5])
            with col1:
                st.button("←", key="btn_back", on_click=_ir_a, args=(back_page,))
            with col2:
                st.markdown(
                    f"""<div class="app-header header-right">
                            <div class="title">{title}</div>
                            <div class="right-icon">{right_icon}</div>
                        </div>""",
                    unsafe_allow_html=True,
                )
    else:
        st.markdown(
            f"""<div class="app-header header-solo">
                    <div class="title">{title}</div>
                    <div class="right-icon">{right_icon}</div>
                </div>""",
            unsafe_allow_html=True,
        )
    st.write("")

def perfil_bar():
    c1, c2 = st.columns([4, 1])
    with c1:
        st.caption(f"Perfil: **{st.session_state.perfil}** · {st.session_state.usuario}")
    with c2:
        if st.button("Salir", key="btn_salir"):
            cerrar_sesion()
            st.rerun()

def render_pie_desarrollador():
    st.markdown(
        """
        <div class="pie-dev">
            <div class="pie-dev-nombre">👨‍💻 Desarrollado por Lukas Dyango Sanhueza Canales</div>
            <div class="pie-dev-contacto">
                <a href="mailto:lukassanhueza2000@gmail.com">lukassanhueza2000@gmail.com</a> · +56 9 2722 1163
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.link_button(
        "💬 Contactar por WhatsApp",
        "https://wa.me/56927221163",
        key="btn_footer_whatsapp", width="stretch",
    )

def bottom_nav(items):
    active_slug = _slug(st.session_state.page)
    st.markdown(
        f"<style>.st-key-navbtn_{active_slug} button {{ color:#0B3B8A !important; }}</style>",
        unsafe_allow_html=True,
    )
    with st.container(key="bottom_nav"):
        st.markdown("<div class='nav-brand'>SACYR</div>", unsafe_allow_html=True)
        cols = st.columns(len(items))
        for col, (label, icon) in zip(cols, items):
            with col:
                st.button(f"{icon} {label}", key=f"navbtn_{_slug(label)}", on_click=_ir_a, args=(label,))

def can_validate(role: str, aviso_row: dict) -> bool:
    if aviso_row["Estado"] in ["Rechazado", "Cerrado", "Validado", "OT creada"]:
        return False
    return aviso_row["ValidacionNivel"] == role

def final_cols(rol_final: str):
    """Columnas del tercer nivel de validación, según si el aviso lo cierra EFE o el Supervisor Subcontrato."""
    if rol_final == "Supervisor Subcontrato":
        return "AprobadoSubcontrato", "ObsSubcontrato", "FechaValSubcontrato", "RespValSubcontrato"
    return "AprobadoEFE", "ObsEFE", "FechaValEFE", "RespValEFE"

def move_to_next_level(aviso_id: str, current_level: str):
    df = st.session_state.avisos
    rol_final = df.loc[df["AvisoID"] == aviso_id, "RolFinal"].iloc[0] or "EFE"
    next_map = {"Sacyr": "ADI (ITO)", "ADI (ITO)": rol_final, rol_final: "Final"}
    nxt = next_map.get(current_level, "Final")
    if nxt == "Final":
        st.session_state.avisos.loc[df["AvisoID"] == aviso_id, "ValidacionNivel"] = "Final"
        st.session_state.avisos.loc[df["AvisoID"] == aviso_id, "Estado"] = "Validado"
    else:
        st.session_state.avisos.loc[df["AvisoID"] == aviso_id, "ValidacionNivel"] = nxt
        st.session_state.avisos.loc[df["AvisoID"] == aviso_id, "Estado"] = "En validación"

# -------------------------
# LOGIN
# -------------------------
def cargar_usuarios() -> dict:
    """Lee las 6 cuentas de acceso desde Secrets de Streamlit (nunca desde el código ni GitHub).
    En Streamlit Cloud: panel de la app -> Settings -> Secrets.
    En local: archivo .streamlit/secrets.toml (no se sube al repositorio)."""
    try:
        usuarios_raw = dict(st.secrets["usuarios"])
    except Exception:
        return {}
    usuarios = {}
    for datos in usuarios_raw.values():
        clave = str(datos.get("usuario", "")).strip().lower()
        if clave:
            usuarios[clave] = {
                "password": str(datos.get("password", "")),
                "nombre": datos.get("nombre", clave),
                "perfil": datos.get("perfil", "Personal Terreno"),
            }
    return usuarios

# -------------------------
# Sesión recordada en el celular (12 h): token firmado, guardado en el navegador.
# Si la página se cae o Streamlit se reinicia, al volver a abrirla entra solo, sin pedir
# usuario y contraseña. La firma usa las contraseñas de Secrets (o [app] clave_sesion si
# existe): cambiar contraseñas invalida todas las sesiones recordadas.
# -------------------------
HORAS_SESION_RECORDADA = 12

def _clave_firma_sesion() -> bytes:
    try:
        base = str(st.secrets["app"]["clave_sesion"])
    except Exception:
        base = json.dumps(sorted((u, c["password"]) for u, c in cargar_usuarios().items()))
    return hashlib.sha256(("gestion_vias|sesion|" + base).encode("utf-8")).digest()

def crear_token_sesion(clave_usuario: str) -> str:
    carga = base64.urlsafe_b64encode(json.dumps(
        {"u": clave_usuario, "exp": int(time.time()) + HORAS_SESION_RECORDADA * 3600}).encode("utf-8")).decode("ascii")
    firma = hmac.new(_clave_firma_sesion(), carga.encode("ascii"), hashlib.sha256).hexdigest()
    return f"{carga}.{firma}"

def validar_token_sesion(token) -> str | None:
    """Devuelve la clave de usuario si el token es auténtico y no venció; si no, None."""
    try:
        carga, firma = str(token).split(".", 1)
        esperada = hmac.new(_clave_firma_sesion(), carga.encode("ascii"), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(firma, esperada):
            return None
        datos = json.loads(base64.urlsafe_b64decode(carga.encode("ascii")))
        return datos["u"] if int(datos["exp"]) > time.time() else None
    except Exception:
        return None

def iniciar_sesion(clave_usuario: str, cuenta: dict, recordar: bool):
    st.session_state.perfil = cuenta["perfil"]
    st.session_state.usuario = cuenta["nombre"]
    st.session_state.page = "Inicio"
    st.session_state.sesion_token = crear_token_sesion(clave_usuario) if recordar else None
    restaurar_borradores_usuario()

def cerrar_sesion():
    st.session_state.perfil = None
    st.session_state.page = "Inicio"
    st.session_state.sesion_token = None  # «Salir» también olvida la sesión recordada

# -------------------------
# Borradores guardados en el celular (localStorage del navegador)
# Lo que aún no se guarda en Google Sheets -- colleras a medio marcar, Reporte Diario a
# medio llenar, pantalla actual -- se copia al navegador en cada interacción. Si la página
# se cae, se recarga o Streamlit se reinicia, al volver se recupera. Es por celular y por
# usuario (varias cuentas en el mismo celular no se mezclan). Las fotos no se guardan
# (el navegador no permite guardar archivos así): hay que volver a adjuntarlas.
# -------------------------
_almacen_local = components.declare_component(
    "almacen_local", path=os.path.join(os.path.dirname(os.path.abspath(__file__)), "almacen_local"))

# Campos del formulario del Reporte Diario que viven en widgets (se recuerdan en *_mem).
CAMPOS_REPORTE_MEM = ["rep_grupo_via", "rep_fecha", "rep_observaciones", "rep_ubicacion_modo", "rep_ubicacion_texto"]

def _a_json(valor):
    if isinstance(valor, (date, datetime)):
        return {"__fecha__": valor.isoformat()[:10]}
    if isinstance(valor, dict):
        return {str(k): _a_json(v) for k, v in valor.items()}
    if isinstance(valor, (list, tuple)):
        return [_a_json(v) for v in valor]
    if isinstance(valor, (str, int, float, bool)) or valor is None:
        return valor
    return str(valor)

def _desde_json(valor):
    if isinstance(valor, dict):
        if set(valor) == {"__fecha__"}:
            try:
                return date.fromisoformat(valor["__fecha__"])
            except ValueError:
                return None
        return {k: _desde_json(v) for k, v in valor.items()}
    if isinstance(valor, list):
        return [_desde_json(v) for v in valor]
    return valor

def _foto_borradores() -> dict:
    """Todo lo que todavía no está en Google Sheets, para copiarlo al navegador."""
    ss = st.session_state
    # Durante una corrección el formulario tiene el reporte ya enviado: el borrador que se
    # copia al celular es el reporte nuevo apartado (si la página se cae, se vuelve a él).
    form = ss.get("_borrador_nuevo") if ss.get("corr") else ss
    form = form or {}
    return _a_json({
        "page": "Mis Reportes" if ss.get("page") == "Corregir Reporte" else ss.get("page"),
        "guardado": now_str(),
        "reporte": {
            "trabajos": form.get("reporte_trabajos") or [],
            "equipos_catalogo": form.get("reporte_equipos_catalogo") or {},
            "equipos_otros": form.get("reporte_equipos_otros") or [],
            "materiales": form.get("reporte_materiales") or [],
            "asistencia": form.get("reporte_asistencia") or [],
            "ubicacion_gps": ss.get("rep_ubicacion_gps", ""),
            "campos": {c: ss.get(f"{c}_mem") for c in CAMPOS_REPORTE_MEM},
        },
        "control_durmientes": {
            "borradores": ss.get("cd_borradores", {}),
            "pk": ss.get("cd_pk_mem"), "sel": ss.get("cd_sel_mem"), "fecha": ss.get("cd_fecha_mem"),
        },
    })

def restaurar_borradores_usuario():
    """Recupera los borradores guardados en el celular para el usuario que acaba de entrar."""
    datos = (st.session_state.get("almacen_datos") or {}).get("usuarios", {}).get(st.session_state.get("usuario"))
    if not datos or st.session_state.get("borradores_restaurados_de") == st.session_state.get("usuario"):
        return
    st.session_state.borradores_restaurados_de = st.session_state.usuario
    datos = _desde_json(datos)
    rep = datos.get("reporte") or {}
    for clave, valor in (("reporte_trabajos", rep.get("trabajos")), ("reporte_equipos_otros", rep.get("equipos_otros")),
                         ("reporte_materiales", rep.get("materiales")), ("reporte_asistencia", rep.get("asistencia"))):
        if isinstance(valor, list):
            st.session_state[clave] = valor
    if isinstance(rep.get("equipos_catalogo"), dict):
        st.session_state.reporte_equipos_catalogo.update(
            {k: v for k, v in rep["equipos_catalogo"].items() if k in st.session_state.reporte_equipos_catalogo})
    st.session_state.rep_ubicacion_gps = rep.get("ubicacion_gps") or ""
    for campo, valor in (rep.get("campos") or {}).items():
        if valor is not None:
            st.session_state[f"{campo}_mem"] = valor
    cd = datos.get("control_durmientes") or {}
    if isinstance(cd.get("borradores"), dict):
        st.session_state.cd_borradores = {k: (list(v) + [None] * 23)[:23] for k, v in cd["borradores"].items() if isinstance(v, list)}
    for campo in ("pk", "sel", "fecha"):
        if cd.get(campo) is not None:
            st.session_state[f"cd_{campo}_mem"] = cd[campo]
    if datos.get("page"):
        st.session_state.page = datos["page"]
    hay_algo = rep.get("trabajos") or any(any(v) for v in st.session_state.get("cd_borradores", {}).values())
    if hay_algo:
        st.session_state.aviso_borradores = f"Se recuperó lo que tenías sin guardar (copia del {datos.get('guardado', '')})."

def procesar_almacen_local():
    """Primera vez que llega lo guardado en el navegador en esta sesión: entra solo si hay
    una sesión recordada válida y recupera los borradores."""
    if st.session_state.get("almacen_restaurado"):
        return
    valor = st.session_state.get("almacen_local")
    if not isinstance(valor, dict):
        return  # todavía no llega (el componente responde apenas se dibuja)
    cargado = valor.get("cargado") if isinstance(valor.get("cargado"), dict) else {}
    st.session_state.almacen_datos = {"sesion": cargado.get("sesion"),
                                      "usuarios": cargado.get("usuarios") if isinstance(cargado.get("usuarios"), dict) else {}}
    st.session_state.almacen_restaurado = True
    if st.session_state.perfil is None:
        clave = validar_token_sesion((cargado.get("sesion") or {}).get("token"))
        cuenta = cargar_usuarios().get(clave) if clave else None
        if cuenta and cuenta["perfil"] in PERFILES:
            st.session_state.perfil = cuenta["perfil"]
            st.session_state.usuario = cuenta["nombre"]
            st.session_state.sesion_token = cargado["sesion"]["token"]
    if st.session_state.perfil is not None:
        restaurar_borradores_usuario()

def sincronizar_almacen_local():
    datos = None
    if st.session_state.get("almacen_restaurado"):
        datos = st.session_state.almacen_datos
        token = st.session_state.get("sesion_token")
        datos["sesion"] = {"token": token} if token and st.session_state.perfil else None
        if st.session_state.perfil:
            datos.setdefault("usuarios", {})[st.session_state.usuario] = _foto_borradores()
    try:
        _almacen_local(datos=datos, restaurado=bool(st.session_state.get("almacen_restaurado")),
                       key="almacen_local", default=None)
    except Exception:
        pass  # sin almacenamiento del navegador la app funciona igual

def render_login():
    app_header("Bienvenido")
    st.caption("Ingresa con tu usuario y contraseña.")
    counter = st.session_state.login_form_counter
    usuario_input = st.text_input("Usuario", key=f"login_usuario_{counter}")
    password_input = st.text_input("Contraseña", type="password", key=f"login_password_{counter}")
    if st.button("Ingresar", key="btn_login"):
        usuarios = cargar_usuarios()
        if not usuarios:
            st.error("Todavía no se configuraron los usuarios de esta app. Avisa al administrador.")
        else:
            clave = usuario_input.strip().lower()
            cuenta = usuarios.get(clave)
            if cuenta and password_input == cuenta["password"] and cuenta["perfil"] in PERFILES:
                iniciar_sesion(clave, cuenta, recordar=True)  # siempre recordada 12 h (sin casilla visible)
                st.rerun()
            else:
                st.session_state.login_form_counter += 1
                st.error("Usuario o contraseña incorrectos.")

    render_anuncio_apk()
    st.markdown("<div style='text-align:center;opacity:.5;padding-top:10px;'>sacyr</div>", unsafe_allow_html=True)

def _dentro_del_apk() -> bool:
    """True si la página se abrió desde el APK (su WebView agrega «GestionViasApp/x.y» al
    User-Agent). El APK además oculta el anuncio por CSS, por si el encabezado no llega."""
    try:
        return "GestionViasApp" in str(st.context.headers.get("User-Agent") or "")
    except Exception:
        return False

@st.cache_data(show_spinner=False)
def _logo_b64(px: int = 128) -> str:
    try:
        img = PILImage.open(LOGO_APP_PATH)
        img.thumbnail((px, px))
        buf = io.BytesIO()
        img.save(buf, format="PNG", optimize=True)
        return base64.b64encode(buf.getvalue()).decode("ascii")
    except Exception:
        return ""

def render_anuncio_apk():
    """Anuncio bajo el login para descargar la app Android directamente."""
    if _dentro_del_apk():
        return
    logo = _logo_b64()
    with st.container(key="anuncio_apk"):
        st.markdown(
            f"""<div class="anuncio-apk">
                    {f'<img src="data:image/png;base64,{logo}" alt="Gestión de Vías">' if logo else ''}
                    <div>
                        <div class="anuncio-apk-titulo">📲 Descarga la app para Android</div>
                        <div class="anuncio-apk-texto">Instala <b>Gestión de Vías</b> en tu celular y entra
                        directo, sin abrir el navegador.</div>
                    </div>
                </div>""",
            unsafe_allow_html=True,
        )
        st.link_button("⬇️ Descargar APK", URL_DESCARGA_APK, type="primary", width="stretch")
        st.markdown("<div class='anuncio-apk-texto' style='font-size:11.5px;'>Si el celular lo pide, permite "
                    "instalar apps de esta fuente. Solo para Android.</div>", unsafe_allow_html=True)

# Contenedor fijo al inicio de la página: los componentes invisibles (almacenamiento del
# navegador e historial Atrás/Adelante) conservan siempre la misma posición y no se recrean.
_caja_componentes = st.container(key="nav_historial_box")
procesar_almacen_local()

if st.session_state.perfil is None:
    with _caja_componentes:
        sincronizar_almacen_local()
    if st.query_params.get("aviso"):
        st.info(f"🔗 Ingresa para abrir el aviso {st.query_params.get('aviso')}.")
    render_login()
    st.stop()

# Enlace «↗ Aparte» del Backlog (?aviso=EFE-xxxxx): la pestaña nueva entra con la sesión
# recordada y abre directo ese aviso. Se usa una sola vez y se quita de la URL.
_aviso_del_enlace = st.query_params.get("aviso")
if _aviso_del_enlace:
    del st.query_params["aviso"]
    if st.session_state.perfil in ROLES_VALIDADORES:
        st.session_state.selected_aviso = str(_aviso_del_enlace)
        st.session_state.page = "Detalle"

# -------------------------
# Pantalla: Crear Aviso (común a todos los perfiles)
# -------------------------
def page_crear_aviso(title="Crear Aviso"):
    app_header(title, back_page="Inicio")
    perfil_bar()

    counter = st.session_state.aviso_form_counter
    es_terreno = st.session_state.perfil == "Personal Terreno"

    if es_terreno:
        actividades_hoy = obtener_actividades_hoy(st.session_state.usuario)
        opciones_activo = actividades_hoy + ["Otro"]
        activo_sel = st.selectbox(
            "Actividad relacionada (reporte de hoy)", opciones_activo, key=f"aviso_activo_{counter}",
            help="Si la incidencia ocurrió durante una actividad ya registrada hoy en tu Reporte Diario, selecciónala. Si no, usa 'Otro'.",
        )
        if activo_sel == "Otro":
            activo_otro = st.text_input(
                "Especifica a qué corresponde la incidencia", key=f"aviso_activo_otro_{counter}",
                placeholder="Ej: Bus MF-177 / Vía km 23...",
            )
            activo = activo_otro.strip() or "Otro"
        else:
            activo = activo_sel
    else:
        activos_df = st.session_state.activos
        activos_list = (activos_df["CodigoActivo"] + " - " + activos_df["NombreActivo"]).tolist()
        if activos_list:
            activo = st.selectbox("Activo", activos_list, key=f"aviso_activo_{counter}")
        else:
            st.caption("Aún no hay activos registrados en el catálogo.")
            activo = st.text_input("Activo", key=f"aviso_activo_{counter}", placeholder="Escribe el activo o ubicación...")

    ubicacion = st.text_input("Ubicación", placeholder="Ej: Andén sur / Túnel interior...", key=f"aviso_ubic_{counter}")
    prioridad = st.selectbox("Prioridad", ["Baja", "Media", "Alta", "Crítica"], index=2, key=f"aviso_prio_{counter}")
    tipificacion = st.selectbox("Tipificación", ["Falla eléctrica", "Falla mecánica", "Frenos", "Puertas",
                                                   "Balasto", "Agujas/Desviador", "Rieles", "Vegetación", "Otro"],
                                 key=f"aviso_tipi_{counter}")
    descripcion = st.text_area("Descripción", height=100, placeholder="Describe el hallazgo o avería...", key=f"aviso_desc_{counter}")
    adjunto = st.file_uploader("Adjuntar foto o PDF (opcional)", type=["png", "jpg", "jpeg", "pdf"], key=f"aviso_adj_{counter}")

    if adjunto is not None and adjunto.name.lower().endswith(".pdf") and adjunto.size > ADJUNTO_PDF_MAX_BYTES:
        st.warning(f"El PDF pesa {adjunto.size / 1e6:.1f} MB: el máximo es 2 MB. Adjunta uno más liviano o una foto.")
    if st.button("Guardar", key="btn_guardar_aviso"):
        aviso_id = next_aviso_id()
        nombre_adjunto = guardar_adjunto_aviso(aviso_id, adjunto)
        new_row = {
            "AvisoID": aviso_id, "Activo": activo, "Ubicacion": ubicacion or "—",
            "Prioridad": prioridad, "Tipificacion": tipificacion,
            "FechaHora": now_str(), "Descripcion": descripcion or "—",
            "Adjunto": nombre_adjunto,
            "CreadoPor": st.session_state.usuario, "RolCreador": st.session_state.perfil,
            "Estado": "Nuevo", "OT_Creada": False,
            "ValidacionNivel": "Sacyr", "RolFinal": "EFE", "ReporteID": "",
            "AprobadoSacyr": False, "ObsSacyr": "", "FechaValSacyr": "", "RespValSacyr": "",
            "AprobadoADI": False, "ObsADI": "", "FechaValADI": "", "RespValADI": "",
            "AprobadoEFE": False, "ObsEFE": "", "FechaValEFE": "", "RespValEFE": "",
            "AprobadoSubcontrato": False, "ObsSubcontrato": "", "FechaValSubcontrato": "", "RespValSubcontrato": "",
        }
        st.session_state.avisos = pd.concat([st.session_state.avisos, pd.DataFrame([new_row])], ignore_index=True)
        save_all_avisos()
        st.session_state.aviso_form_counter = counter + 1
        st.success(f"Aviso {aviso_id} creado ✅")
        if st.session_state.perfil == "Personal Terreno":
            st.session_state.page = "Mis Avisos"
        else:
            st.session_state.selected_aviso = aviso_id
            st.session_state.page = "Detalle"
        st.rerun()

# -------------------------
# Aprobaciones por aviso, avisos por aprobar y agrupación por mes
# -------------------------
_SERIAL_EN_TEXTO = re.compile(r"\((\d{5})\)")

def texto_con_fechas(texto) -> str:
    """Los avisos recuperados del histórico traen en el texto la fecha como número de serie
    de Excel, p.ej. «(46235)»: se muestra como fecha real («(2026-08-01)»)."""
    return _SERIAL_EN_TEXTO.sub(lambda m: f"({_fecha_desde_serial(int(m.group(1)))})", str(texto or ""))

def estado_aprobaciones(row) -> dict:
    """Quién aprobó y quién falta en un aviso. Devuelve {"niveles": [{rol, estado, fecha,
    responsable}], "falta": [roles], "especial": texto|None}. Estado de cada nivel: «Aprobó»
    (con fecha y responsable), «Esperando» (es el nivel actual) o «En cola»."""
    rol_final = row.get("RolFinal") or "EFE"
    col_aprob, _, col_fecha, col_resp = final_cols(rol_final)
    niveles = []
    for rol, aprob, fecha, resp in (("Sacyr", "AprobadoSacyr", "FechaValSacyr", "RespValSacyr"),
                                    ("ADI (ITO)", "AprobadoADI", "FechaValADI", "RespValADI"),
                                    (rol_final, col_aprob, col_fecha, col_resp)):
        if _a_bool(row.get(aprob)):
            estado = "Aprobó"
        elif row.get("ValidacionNivel") == rol and row.get("Estado") not in ("Rechazado", "Cerrado", "Validado", "OT creada"):
            estado = "Esperando"
        else:
            estado = "En cola"
        niveles.append({"rol": rol, "estado": estado,
                        "fecha": str(_limpiar_valor(row.get(fecha)) or "") if estado == "Aprobó" else "",
                        "responsable": str(_limpiar_valor(row.get(resp)) or "") if estado == "Aprobó" else ""})
    estado_aviso = row.get("Estado")
    if estado_aviso == "Rechazado":
        especial = "⛔ Rechazado"
    elif estado_aviso == "Observado":
        especial = "🟨 Observado, vuelve a Sacyr"
    elif estado_aviso in ("Validado", "OT creada") or all(n["estado"] == "Aprobó" for n in niveles):
        especial = "✅ Completo"
    else:
        especial = None
    falta = [n["rol"] for n in niveles if n["estado"] != "Aprobó"]
    return {"niveles": niveles, "falta": falta, "especial": especial}

def avisos_visibles(perfil: str, df: pd.DataFrame) -> pd.DataFrame:
    """Avisos que se muestran a cada perfil. EFE no valida Reportes Diarios (esos los cierra
    el Supervisor Subcontrato: Sacyr → ADI → Subcontrato), solo incidencias: no ve los
    avisos de reportes en su Backlog ni en sus contadores."""
    if df is None or df.empty or perfil != "EFE":
        return df
    return df[df["ReporteID"].fillna("").astype(str).str.strip() == ""]

def avisos_por_aprobar(perfil: str, df: pd.DataFrame) -> pd.DataFrame:
    """Avisos que este perfil puede validar ahora (es su nivel y el aviso está abierto)."""
    if df is None or df.empty:
        return df
    return df[[can_validate(perfil, fila) for fila in df.to_dict("records")]]

def mes_de_aviso(row, fechas_reporte: dict) -> str:
    """'AAAA-MM' del aviso: la Fecha del Reporte Diario si tiene ReporteID (los avisos
    recuperados tienen todos FechaHora del día en que se recrearon y si no se mezclarían en
    un solo mes), si no su FechaHora."""
    rid = str(row.get("ReporteID") or "")
    if rid and rid in fechas_reporte:
        return _mes_de(fechas_reporte[rid])
    return _mes_de(row.get("FechaHora"))

def fechas_de_reportes() -> dict:
    """{ReporteID: Fecha}, una sola lectura por pantalla."""
    try:
        df = _leer_hoja_df("Reportes")
    except Exception:
        return {}
    return {} if df.empty else dict(zip(df["ReporteID"].astype(str), df["Fecha"]))

def _html_aprobaciones(row) -> str:
    info = estado_aprobaciones(row)
    clase = {"Aprobó": "chip-ok", "Esperando": "chip-espera", "En cola": "chip-cola"}
    chips = []
    for n in info["niveles"]:
        detalle = f" · {n['fecha']} · {n['responsable']}" if n["estado"] == "Aprobó" and (n["fecha"] or n["responsable"]) else ""
        icono = {"Aprobó": "✓", "Esperando": "⏳", "En cola": "·"}[n["estado"]]
        chips.append(f"<span class='chip-aprob {clase[n['estado']]}'>{icono} {html_escape(n['rol'])}"
                     f"{html_escape(detalle)}</span>")
    if info["especial"]:
        nota = info["especial"]
    else:
        nota = "Falta: " + ", ".join(info["falta"]) if info["falta"] else ""
    return (f"<div class='chips-aprob'>{''.join(chips)}</div>"
            + (f"<div class='aprob-nota'>{html_escape(nota)}</div>" if nota else ""))

# -------------------------
# Adjunto de los avisos (antes solo se guardaba el nombre y el archivo se perdía)
# -------------------------
ADJUNTO_PDF_MAX_BYTES = 2 * 1024 * 1024

def guardar_adjunto_aviso(aviso_id: str, adjunto) -> str:
    """Guarda el adjunto del aviso y lo respalda en Google Sheets (FotosData), igual que las
    fotos de los reportes, para que sobreviva a un reinicio. Devuelve el nombre guardado."""
    if adjunto is None:
        return ""
    if adjunto.name.lower().endswith(".pdf"):
        if adjunto.size > ADJUNTO_PDF_MAX_BYTES:
            return ""  # ya se avisó en pantalla; el aviso se guarda sin el PDF
        nombre = f"adj_{re.sub(r'[^A-Za-z0-9._-]', '_', adjunto.name)}"
        ruta = _ruta_foto_local(aviso_id, nombre)
        os.makedirs(os.path.dirname(ruta), exist_ok=True)
        with open(ruta, "wb") as f:
            f.write(adjunto.getbuffer())
        _respaldar_fotos_sheets(aviso_id, [(nombre, ruta)])
        return nombre
    guardadas = _guardar_fotos_evidencia(aviso_id, "adj", [adjunto])  # comprime y respalda
    return guardadas[0][0] if guardadas else ""

def mostrar_adjunto_aviso(row):
    """Muestra el adjunto del aviso (foto o botón de descarga del PDF), recuperándolo desde
    Sheets si ya no está en el disco. Avisos antiguos: solo había nombre, sin archivo."""
    nombre = str(row.get("Adjunto") or "").strip()
    if not nombre or nombre.lower() == "nan":
        return
    aviso_id = str(row["AvisoID"])
    _restaurar_fotos_desde_sheets([(aviso_id, nombre)])
    ruta = _ubicar_foto(aviso_id, nombre)
    if not ruta:
        st.caption(f"📎 Adjunto: {nombre} (archivo no disponible)")
    elif nombre.lower().endswith(".pdf"):
        with open(ruta, "rb") as f:
            st.download_button(f"📎 Descargar adjunto ({nombre[4:] if nombre.startswith('adj_') else nombre})",
                               data=f.read(), file_name=nombre, mime="application/pdf", key=f"adj_{aviso_id}", on_click="ignore")
    else:
        st.image(ruta, caption="📎 Adjunto", width="stretch")

def render_aviso_row(row):
    descripcion = texto_con_fechas(row["Descripcion"])
    te_toca = st.session_state.get("perfil") in ROLES_VALIDADORES and can_validate(st.session_state.perfil, row)
    st.markdown(
        f"""<div class="aviso-row">
                <div class="aviso-title">{html_escape(str(row['Activo']))}{' &nbsp;<span class="pill" style="background:#E0A458;color:#fff;">🔔 Te toca aprobar</span>' if te_toca else ''}</div>
                <div class="aviso-desc">{html_escape(descripcion[:90])}{'...' if len(descripcion) > 90 else ''}</div>
                <div class="aviso-meta">📄 {html_escape(str(row['AvisoID']))} · {html_escape(str(row['FechaHora']))} &nbsp; 🕐 {elapsed_str(row['FechaHora'])}</div>
                {_html_aprobaciones(row)}
            </div>""",
        unsafe_allow_html=True,
    )

# =========================================================
# Reporte Diario (Personal Terreno)
# =========================================================
def render_captura_ubicacion() -> str:
    """Ubicación donde se hace el reporte: por GPS del celular o escrita a mano. Devuelve el texto final."""
    recordar_widget("rep_ubicacion_modo")
    modo = st.radio(
        "¿Cómo quieres registrar la ubicación?",
        ["📍 Usar GPS del celular", "✏️ Escribir descripción"],
        key="rep_ubicacion_modo", horizontal=True,
    )
    memorizar_widget("rep_ubicacion_modo_mem", modo)

    if modo == "📍 Usar GPS del celular":
        if st.session_state.rep_ubicacion_gps:
            st.success(f"📍 {st.session_state.rep_ubicacion_gps}")
            if st.button("🔄 Volver a capturar", key="btn_gps_recapturar"):
                st.session_state.rep_ubicacion_gps = ""
                st.rerun()
            return st.session_state.rep_ubicacion_gps

        st.caption("Toca el botón 📍 y acepta el permiso de ubicación si tu navegador lo pide.")
        loc = streamlit_geolocation()
        lat = loc.get("latitude") if loc else None
        lon = loc.get("longitude") if loc else None
        if lat is not None and lon is not None:
            st.session_state.rep_ubicacion_gps = f"{lat:.6f}, {lon:.6f} (GPS)"
            st.rerun()
        return ""
    else:
        clave = f"rep_ubicacion_texto_{st.session_state.ubicacion_texto_counter}"
        recordar_widget(clave, clave_mem="rep_ubicacion_texto_mem")
        texto = st.text_input(
            "Descripción de la ubicación", key=clave,
            placeholder="Ej: Km 23.400, cerca de la estación Malloco...",
        )
        memorizar_widget("rep_ubicacion_texto_mem", texto)
        return texto

def render_trabajos_section():
    if not st.session_state.reporte_trabajos:
        st.caption("Aún no hay actividades agregadas.")
    for row in st.session_state.reporte_trabajos:
        rid = row["id"]
        with st.container(border=True):
            row["actividad"] = st.selectbox(
                "Actividad", ACTIVIDADES_TRABAJO,
                index=ACTIVIDADES_TRABAJO.index(row["actividad"]) if row["actividad"] in ACTIVIDADES_TRABAJO else 0,
                key=f"trab_act_{rid}",
            )
            row["pk"] = st.number_input(
                "PK", min_value=33, max_value=61, step=1, value=int(row.get("pk", 33)), key=f"trab_pk_{rid}",
            )
            colleras_pk = cargar_colleras_de_pk(row["pk"])
            idx_desde = idx_hasta = None
            if not colleras_pk:
                st.warning(f"No hay colleras registradas para el PK {row['pk']}.")
                row["km_desde"], row["km_hasta"] = "", ""
                row["collera_desde_id"], row["collera_hasta_id"] = "", ""
            else:
                opciones = [f"Collera {c['Collera']} (km {c['KmDesde']:.3f}–{c['KmHasta']:.3f})" for c in colleras_pk]
                ids_pk = [c["ColleraID"] for c in colleras_pk]
                # Al volver a la pantalla (o tras recuperar un borrador) se reabre con la collera ya elegida.
                idx_desde_prev = ids_pk.index(row["collera_desde_id"]) if row.get("collera_desde_id") in ids_pk else 0
                idx_hasta_prev = ids_pk.index(row["collera_hasta_id"]) if row.get("collera_hasta_id") in ids_pk else len(opciones) - 1
                cA, cB = st.columns(2)
                with cA:
                    collera_desde = st.selectbox("Collera Desde", opciones, index=idx_desde_prev, key=f"trab_coldesde_{rid}")
                with cB:
                    collera_hasta = st.selectbox(
                        "Collera Hasta", opciones, index=idx_hasta_prev, key=f"trab_colhasta_{rid}",
                    )
                idx_desde = opciones.index(collera_desde)
                idx_hasta = opciones.index(collera_hasta)
                row["km_desde"] = f"{colleras_pk[idx_desde]['KmDesde']:.3f}"
                row["km_hasta"] = f"{colleras_pk[idx_hasta]['KmHasta']:.3f}"
                row["collera_desde_id"] = colleras_pk[idx_desde]["ColleraID"]
                row["collera_hasta_id"] = colleras_pk[idx_hasta]["ColleraID"]

            c3, c4 = st.columns(2)
            with c3:
                row["unidad"] = st.selectbox(
                    "Unidad", UNIDADES_TRABAJO,
                    index=UNIDADES_TRABAJO.index(row["unidad"]) if row["unidad"] in UNIDADES_TRABAJO else 0,
                    key=f"trab_uni_{rid}",
                )
            with c4:
                row["cantidad"] = st.number_input("Cantidad", min_value=0.0, value=float(row["cantidad"]), step=1.0, key=f"trab_cant_{rid}")
            row["hombres"] = st.number_input("N° Trabajadores (Hombre)", min_value=0, value=int(row["hombres"]), step=1, key=f"trab_hom_{rid}")

            if row["actividad"] in ("Inspección Vía", "Reemplazo de Durmientes Común"):
                st.caption("🛤️ El estado de los durmientes se registra en la pantalla **Control de Durmientes** (botón en Inicio).")

            if st.button("🗑 Eliminar actividad", key=f"trab_del_{rid}"):
                st.session_state.reporte_trabajos = [r for r in st.session_state.reporte_trabajos if r["id"] != rid]
                st.rerun()

# -------------------------
# Control de Durmientes por Collera (pantalla propia del Jefe de Grupo, fuera del Reporte Diario)
# En terreno se trabaja con una hoja A4 con TODAS las colleras del PK: se va y vuelve entre
# colleras marcando. Por eso lo marcado se guarda en un borrador por collera (no en los
# widgets, que Streamlit borra al dejar de mostrarse), y cada collera se guarda sola en
# Sheets apenas tiene los 23 durmientes marcados.
# -------------------------
ETIQUETA_ESTADO = {"Bueno": "Bueno", "Malo": "Malo", "Nuevo": "Nuevo", "Reemplazado": "Reempl."}
CUADRO_ESTADO = {"Bueno": "🟩", "Malo": "🟥", "Nuevo": "🟦", "Reemplazado": "🟪"}
TIPO_BADGE_ESTADO = {"Cumple": "ok", "No Cumple": "bad", "No Cumple (racha)": "bad",
                     "Inspección Incompleta": "warn", "Sin Inspeccionar": "muted"}

def tabla_indicadores_collera(ev: dict) -> pd.DataFrame:
    """Indicadores de la hoja 'Control Durmientes' del Excel que aplican cuando en terreno
    solo se marca Bueno/Malo (sin Nuevos, Reemplazados ni % de renovación). N° Buenos =
    todo lo que no está malo (igual que la ficha: lo no tachado es bueno)."""
    return pd.DataFrame([
        ("N° BUENOS", ev["efectivos"]),
        ("N° MALOS", ev["n_malos"]),
        ("EFECTIVOS", ev["efectivos"]),
        ("MÍN. EFECTIVOS (≥10)", ev["min_efectivos"]),
        (f"RACHA CONSEC. (máx. {ev['limite_racha']} Malo)", f"{ev['racha_consec']} (racha {ev['racha_max']})"),
        ("ESTADO GENERAL", ev["estado_general"]),
    ], columns=["Indicador", "Valor"]).astype(str)

def franja_durmientes(secuencia: list) -> str:
    return "".join(CUADRO_ESTADO.get(e, "⬜") for e in secuencia)

def inspecciones_filtradas(fecha_str: str | None = None, usuario: str | None = None,
                           reporte_id: str | None = None) -> pd.DataFrame:
    """Inspecciones de colleras (hoja InspeccionColleras) de un usuario en una fecha y/o
    ligadas a un ReporteID. Si una collera se guardó más de una vez, queda la última."""
    df = _leer_hoja_df("InspeccionColleras")
    if df.empty:
        return df
    for col in ("ReporteID", "Usuario"):
        if col not in df.columns:
            df[col] = ""
    mascara = pd.Series(False, index=df.index)
    if reporte_id:
        mascara |= df["ReporteID"].astype(str) == str(reporte_id)
    if fecha_str and usuario:
        mascara |= (df["Fecha"].astype(str).str[:10] == str(fecha_str)[:10]) & (df["Usuario"].astype(str) == str(usuario))
    return df[mascara].drop_duplicates("ColleraID", keep="last")

# Igual que la "Ficha de Durmientes" en papel: cada collera parte con sus 23 durmientes en
# Bueno y el jefe de grupo solo toca los que están MALOS (los que tacha con X en la ficha).
# El borrador de cada collera (cd_borradores) es una lista de 23 con "Malo" o None.

def _cd_fecha_str() -> str:
    fecha = st.session_state.get("cd_fecha") or st.session_state.get("cd_fecha_mem") or ahora().date()
    return fecha.strftime("%Y-%m-%d")

def _cd_malos(secuencia) -> list:
    return [p for p, e in enumerate(secuencia or [], start=1) if e == "Malo"]

def _cd_guardadas_hoy() -> dict:
    """{ColleraID: secuencia} de lo ya guardado por este usuario en la fecha elegida
    (en Sheets, más lo guardado en esta sesión aunque la caché aún no lo muestre)."""
    guardadas = {}
    df = inspecciones_filtradas(_cd_fecha_str(), st.session_state.usuario)
    for _, r in df.iterrows():
        guardadas[str(r["ColleraID"])] = tuple(
            (r.get(f"D{p}") if isinstance(r.get(f"D{p}"), str) and r.get(f"D{p}") else None) for p in range(1, 24))
    guardadas.update(st.session_state.setdefault("cd_guardadas", {}).get(_cd_fecha_str(), {}))
    return guardadas

def _cd_info_collera(collera_id: str) -> dict | None:
    try:
        pk = int(str(collera_id).split("-")[0])
    except ValueError:
        return None
    return next((c for c in cargar_colleras_de_pk(pk) if c["ColleraID"] == collera_id), None)

def _cd_pendiente(collera_id: str, guardadas: dict | None = None) -> bool:
    """Se tocó la collera y lo marcado difiere de lo guardado hoy (o aún no se guarda)."""
    borradores = st.session_state.get("cd_borradores", {})
    if collera_id not in borradores:
        return False
    if guardadas is None:
        try:
            guardadas = _cd_guardadas_hoy()
        except Exception:  # sin conexión: se usa lo guardado en esta sesión (corre en callbacks)
            guardadas = st.session_state.get("cd_guardadas", {}).get(_cd_fecha_str(), {})
    return collera_id not in guardadas or _cd_malos(borradores[collera_id]) != _cd_malos(guardadas[collera_id])

def _cd_secuencia_final(collera_id: str) -> list:
    """Lo que se guarda: Malo donde se tocó; en el resto Bueno, salvo que el durmiente esté
    registrado como Nuevo o Reemplazado (en terreno solo se marca malo/bueno: así no se
    pierde la renovación que ya estaba registrada)."""
    malos = set(_cd_malos(st.session_state.get("cd_borradores", {}).get(collera_id)))
    vigente = cargar_estado_collera(collera_id)
    return ["Malo" if p in malos else (vigente.get(p) if vigente.get(p) in ("Nuevo", "Reemplazado") else "Bueno")
            for p in range(1, 24)]

def _cd_guardar(collera_id: str) -> bool:
    """Guarda una collera: foto de la inspección (InspeccionColleras) + cambios del
    historial (DurmientesEstado), en una sola operación atómica. Nunca lanza excepción
    (corre dentro de callbacks): si falla, deja un mensaje y el borrador intacto."""
    collera = _cd_info_collera(collera_id)
    if collera is None:
        return False
    try:
        secuencia = _cd_secuencia_final(collera_id)
        fecha_str = _cd_fecha_str()
        usuario = st.session_state.usuario
        filas_insp = [fila_inspeccion("", fecha_str, collera, secuencia, usuario)]
        cambios = filas_cambios_durmientes(f"CONTROL {usuario}", fecha_str, {collera_id: secuencia})
        if guardar_bloques({"InspeccionColleras": filas_insp, "DurmientesEstado": cambios}):
            persistir_cambios_durmientes_local(cambios)
            st.session_state.setdefault("cd_guardadas", {}).setdefault(fecha_str, {})[collera_id] = tuple(secuencia)
            st.session_state.setdefault("cd_borradores", {})[collera_id] = ["Malo" if e == "Malo" else None for e in secuencia]
            n_malos = secuencia.count("Malo")
            st.session_state.cd_mensaje = ("ok", f"Collera {collera['Collera']} guardada ✅ ({n_malos} malo{'s' if n_malos != 1 else ''})")
            return True
    except Exception:
        print(traceback.format_exc(), flush=True)
    st.session_state.cd_mensaje = ("error", f"No se pudo guardar la collera {collera['Collera']} (sin conexión). "
                                            "Lo marcado sigue acá: vuelve a tocar «Guardar y siguiente».")
    return False

def _cd_al_marcar(collera_id: str):
    malos = set(st.session_state.get(f"cdm_{collera_id}") or [])
    st.session_state.setdefault("cd_borradores", {})[collera_id] = ["Malo" if p in malos else None for p in range(1, 24)]

def _cd_ir_a(ids: list, destino: int):
    if 0 <= destino < len(ids):
        st.session_state.cd_sel = ids[destino]
        st.session_state.cd_sel_mem = ids[destino]

def _cd_anterior(ids: list, actual: str):
    if _cd_pendiente(actual):
        _cd_guardar(actual)  # al salir de una collera con cambios, se guarda sola
    _cd_ir_a(ids, ids.index(actual) - 1)

def _cd_guardar_y_siguiente(ids: list, actual: str):
    st.session_state.setdefault("cd_borradores", {}).setdefault(actual, [None] * 23)  # sin toques = todos Bueno
    if not _cd_pendiente(actual) or _cd_guardar(actual):
        _cd_ir_a(ids, ids.index(actual) + 1)

def _cd_al_elegir_collera():
    anterior = st.session_state.get("cd_sel_mem")
    if anterior and anterior != st.session_state.get("cd_sel") and _cd_pendiente(anterior):
        _cd_guardar(anterior)
    st.session_state.cd_sel_mem = st.session_state.get("cd_sel")

def page_control_durmientes_terreno():
    app_header("Control de Durmientes", back_page="Inicio")
    perfil_bar()

    # Streamlit borra el valor de los widgets al salir de la pantalla: se recuerda aparte
    # (en *_mem) para que al volver siga en el mismo PK, collera y fecha.
    for clave, por_defecto in (("cd_pk", 33), ("cd_fecha", ahora().date()), ("cd_sel", None)):
        if clave not in st.session_state and st.session_state.get(f"{clave}_mem", por_defecto) is not None:
            st.session_state[clave] = st.session_state.get(f"{clave}_mem", por_defecto)
    c1, c2 = st.columns(2)
    with c1:
        pk = st.number_input("PK", min_value=33, max_value=61, step=1, key="cd_pk")
    with c2:
        st.date_input("Fecha", key="cd_fecha")
    st.session_state.cd_pk_mem = int(pk)
    st.session_state.cd_fecha_mem = st.session_state.cd_fecha
    colleras_pk = cargar_colleras_de_pk(int(pk))
    if not colleras_pk:
        st.warning(f"No hay colleras registradas para el PK {pk}.")
        return
    por_id = {c["ColleraID"]: c for c in colleras_pk}
    ids = list(por_id)
    guardadas = _cd_guardadas_hoy()

    def estado_txt(cid):
        if _cd_pendiente(cid, guardadas):
            return "📝"
        return "✅" if cid in guardadas else "⬜"

    n_guardadas = sum(1 for cid in ids if cid in guardadas)
    st.progress(n_guardadas / len(ids), text=f"PK {pk}: {n_guardadas} de {len(ids)} colleras guardadas")

    if st.session_state.get("cd_sel") not in por_id:
        st.session_state.cd_sel = ids[0]
    # El texto de cada opción debe ser FIJO: si cambia (p.ej. mostrando el avance ✅/📝),
    # Streamlit lo toma como otro widget y vuelve a la primera collera.
    collera_id = st.selectbox(
        "Collera", ids, key="cd_sel", on_change=_cd_al_elegir_collera,
        format_func=lambda cid: (f"Collera {por_id[cid]['Collera']} · km {por_id[cid]['KmDesde']:.3f}–"
                                 f"{por_id[cid]['KmHasta']:.3f} · {por_id[cid]['Ubicacion']}"),
    )
    collera = por_id[collera_id]
    st.session_state.cd_sel_mem = collera_id

    mensaje = st.session_state.pop("cd_mensaje", None)
    if mensaje:
        (st.success if mensaje[0] == "ok" else st.error)(mensaje[1])

    # Lo marcado: el borrador si se tocó; si no, lo guardado hoy; si no, todo Bueno.
    borrador = st.session_state.get("cd_borradores", {}).get(collera_id)
    malos = _cd_malos(borrador if borrador is not None else guardadas.get(collera_id))
    clave_pills = f"cdm_{collera_id}"
    st.session_state[clave_pills] = malos
    with st.container(key="cd_pills_box"):
        st.pills(
            f"Toca los durmientes **MALOS** de la collera {collera['Collera']} (los demás quedan Buenos)",
            list(range(1, 24)), selection_mode="multi", key=clave_pills,
            on_change=_cd_al_marcar, args=(collera_id,),
        )

    # Los botones van justo bajo los números: en un celular chico no quedan tapados por la barra inferior.
    posicion = ids.index(collera_id)
    with st.container(key="cd_nav"):
        n1, n2 = st.columns([1, 2])
        with n1:
            st.button("‹", key="cd_anterior", on_click=_cd_anterior, args=(ids, collera_id),
                      disabled=posicion == 0, width="stretch")
        with n2:
            es_ultima = posicion == len(ids) - 1
            st.button("💾 Guardar" if es_ultima else "💾 Guardar y siguiente ›", key="cd_siguiente",
                      on_click=_cd_guardar_y_siguiente, args=(ids, collera_id), width="stretch")

    secuencia = _cd_secuencia_final(collera_id) if borrador is not None else (
        list(guardadas[collera_id]) if collera_id in guardadas else _cd_secuencia_final(collera_id))
    if borrador is None and collera_id not in guardadas:
        st.caption("⬜ Sin revisar. Si está toda buena, solo toca «Guardar y siguiente».")
    else:
        ev = evaluar_secuencia(secuencia, collera["Ubicacion"])
        badge(ev["estado_general"], TIPO_BADGE_ESTADO.get(ev["estado_general"], "info"))
        st.dataframe(tabla_indicadores_collera(ev), hide_index=True, width="stretch")

    with st.expander(f"📋 Resumen del PK {pk}"):
        filas = []
        for cid in ids:
            c = por_id[cid]
            b = st.session_state.get("cd_borradores", {}).get(cid)
            seq = b if b is not None else guardadas.get(cid)
            filas.append({"Collera": c["Collera"], "": estado_txt(cid),
                          "Malos": ", ".join(str(p) for p in _cd_malos(seq)) if seq is not None else "—",
                          "Estado": evaluar_secuencia(list(guardadas[cid]), c["Ubicacion"])["estado_general"]
                          if cid in guardadas and not _cd_pendiente(cid, guardadas) else "—"})
        st.dataframe(pd.DataFrame(filas), hide_index=True, width="stretch")
        st.caption("✅ guardada · 📝 con cambios sin guardar · ⬜ pendiente")

    # Descarga de la ficha del PK (lo guardado en la fecha elegida), con el formato de la ficha de papel.
    st.markdown(f"##### ⬇️ Ficha del PK {pk}")
    clave_ficha = f"ficha_{pk}_{_cd_fecha_str()}"
    if st.button("📄 Preparar ficha (PDF y Excel)", key="cd_preparar_ficha", width="stretch"):
        inspeccionadas = {cid: guardadas[cid] for cid in ids if cid in guardadas}
        st.session_state[clave_ficha] = (
            generar_pdf_ficha_durmientes(int(pk), _cd_fecha_str(), colleras_pk, inspeccionadas, st.session_state.usuario),
            generar_excel_ficha_durmientes(int(pk), _cd_fecha_str(), colleras_pk, inspeccionadas),
        )
    ficha = st.session_state.get(clave_ficha)
    if ficha:
        if any(_cd_pendiente(cid, guardadas) for cid in ids):
            st.caption("📝 Hay colleras con cambios sin guardar: guárdalas y vuelve a preparar la ficha para incluirlas.")
        d1, d2 = st.columns(2)
        with d1:
            st.download_button("📄 PDF", data=ficha[0], file_name=f"Ficha_Durmientes_PK{pk}_{_cd_fecha_str()}.pdf",
                               mime="application/pdf", key="cd_descargar_pdf", width="stretch", on_click="ignore")
        with d2:
            st.download_button("📊 Excel", data=ficha[1], file_name=f"Ficha_Durmientes_PK{pk}_{_cd_fecha_str()}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               key="cd_descargar_excel", width="stretch", on_click="ignore")

def render_equipos_section():
    st.caption("Marca los equipos utilizados durante la jornada e indica la cantidad.")
    for nombre in EQUIPOS_CATALOGO:
        item = st.session_state.reporte_equipos_catalogo[nombre]
        slug = _slug(nombre)
        c1, c2, c3 = st.columns([3, 1, 1.3])
        with c1:
            st.markdown(nombre)
        with c2:
            item["usado"] = st.toggle("Usado", value=item["usado"], key=f"equipo_usado_{slug}", label_visibility="collapsed")
        with c3:
            if item["usado"]:
                item["cantidad"] = st.number_input(
                    "Cantidad", min_value=0.0, value=float(item["cantidad"] or 1.0), step=1.0,
                    key=f"equipo_cant_{slug}", label_visibility="collapsed",
                )
            else:
                st.caption("—")

    st.divider()
    st.markdown("**Otro equipo no listado**")
    counter = st.session_state.equipo_otro_form_counter
    c1, c2 = st.columns([3, 2])
    with c1:
        nombre_nuevo = st.text_input("Nombre del equipo", key=f"equipo_otro_nombre_{counter}", placeholder="Ej: Compactadora manual")
    with c2:
        cantidad_nueva = st.number_input("Cantidad", min_value=0.0, value=1.0, step=1.0, key=f"equipo_otro_cant_{counter}")
    if st.button("➕ Agregar", key="btn_add_equipo_otro"):
        nombre_limpio = nombre_nuevo.strip()
        if not nombre_limpio:
            st.warning("Escribe el nombre del equipo antes de agregar.")
        else:
            st.session_state.reporte_equipos_otros.append({"id": new_row_id(), "nombre": nombre_limpio, "cantidad": cantidad_nueva})
            st.session_state.equipo_otro_form_counter += 1
            st.rerun()

    for row in st.session_state.reporte_equipos_otros:
        rid = row["id"]
        c1, c2, c3 = st.columns([3, 2, 1])
        with c1:
            st.markdown(f"**{row['nombre']}**")
        with c2:
            st.caption(f"Cantidad: {row['cantidad']:.0f}")
        with c3:
            if st.button("🗑", key=f"equipo_otro_del_{rid}"):
                st.session_state.reporte_equipos_otros = [r for r in st.session_state.reporte_equipos_otros if r["id"] != rid]
                st.rerun()

def render_materiales_section():
    if not st.session_state.reporte_materiales:
        st.caption("Aún no hay materiales agregados.")
    for row in st.session_state.reporte_materiales:
        rid = row["id"]
        with st.container(border=True):
            c1, c2 = st.columns([3, 2])
            with c1:
                row["nombre"] = st.selectbox(
                    "Material", MATERIALES_CATALOGO,
                    index=MATERIALES_CATALOGO.index(row["nombre"]) if row["nombre"] in MATERIALES_CATALOGO else 0,
                    key=f"material_nombre_{rid}",
                )
            with c2:
                row["cantidad"] = st.number_input("Cantidad", min_value=0.0, value=float(row["cantidad"]), step=1.0, key=f"material_cant_{rid}")
            if row["nombre"] == "Otro (especificar)":
                row["nombre_custom"] = st.text_input("Especificar material", value=row["nombre_custom"], key=f"material_custom_{rid}")
            row["estado"] = st.selectbox(
                "Estado del material", ESTADOS_MATERIAL,
                index=ESTADOS_MATERIAL.index(row["estado"]) if row.get("estado") in ESTADOS_MATERIAL else 0,
                key=f"material_estado_{rid}",
            )
            if st.button("🗑 Eliminar material", key=f"material_del_{rid}"):
                st.session_state.reporte_materiales = [r for r in st.session_state.reporte_materiales if r["id"] != rid]
                st.rerun()

def render_asistencia_section():
    counter = st.session_state.asistencia_form_counter
    c1, c2 = st.columns([3, 2])
    with c1:
        nombre_nuevo = st.text_input("Nombre del trabajador", key=f"asist_nombre_{counter}", placeholder="Escribe el nombre...")
    with c2:
        cargo_nuevo = st.selectbox("Cargo", CARGOS_TRABAJADOR, key=f"asist_cargo_{counter}")

    if st.button("➕ Agregar", key="btn_add_trabajador"):
        nombre_limpio = nombre_nuevo.strip()
        if not nombre_limpio:
            st.warning("Escribe el nombre del trabajador antes de agregar.")
        else:
            st.session_state.reporte_asistencia.append({"nombre": nombre_limpio, "cargo": cargo_nuevo, "estado": "Asistió"})
            st.session_state.asistencia_form_counter += 1
            st.rerun()

    st.write("")
    if not st.session_state.reporte_asistencia:
        st.caption("Aún no hay trabajadores agregados a la asistencia.")
    for idx, a in enumerate(st.session_state.reporte_asistencia):
        c1, c2, c3 = st.columns([3, 2, 1])
        with c1:
            st.markdown(f"**{a['nombre']}**")
            st.caption(a["cargo"])
        with c2:
            a["estado"] = st.selectbox(
                "Estado", ["Asistió", "No asistió"],
                index=0 if a["estado"] == "Asistió" else 1,
                key=f"asist_estado_{idx}_{a['nombre']}", label_visibility="collapsed",
            )
        with c3:
            if st.button("🗑", key=f"asist_del_{idx}_{a['nombre']}"):
                st.session_state.reporte_asistencia.pop(idx)
                st.rerun()

def crear_aviso_desde_reporte(reporte_id: str, grupo_via: str, ubicacion: str, resumen_texto: str, creado_por: str | None = None) -> str:
    """Al guardar un Reporte Diario, se levanta automáticamente un aviso para que lo validen
    Sacyr, la ITO y el Supervisor del Subcontrato (esta app es de uso exclusivo para Icafal)."""
    aviso_id = next_aviso_id()
    new_row = {
        "AvisoID": aviso_id, "Activo": f"Reporte Diario · Grupo Vía {grupo_via}",
        "Ubicacion": ubicacion or f"Grupo Vía {grupo_via}", "Prioridad": "Media", "Tipificacion": "Reporte Diario",
        "FechaHora": now_str(), "Descripcion": resumen_texto, "Adjunto": "",
        "CreadoPor": creado_por or st.session_state.usuario, "RolCreador": "Personal Terreno",
        "Estado": "Nuevo", "OT_Creada": False,
        "ValidacionNivel": "Sacyr", "RolFinal": "Supervisor Subcontrato", "ReporteID": reporte_id,
        "AprobadoSacyr": False, "ObsSacyr": "", "FechaValSacyr": "", "RespValSacyr": "",
        "AprobadoADI": False, "ObsADI": "", "FechaValADI": "", "RespValADI": "",
        "AprobadoEFE": False, "ObsEFE": "", "FechaValEFE": "", "RespValEFE": "",
        "AprobadoSubcontrato": False, "ObsSubcontrato": "", "FechaValSubcontrato": "", "RespValSubcontrato": "",
    }
    st.session_state.avisos = pd.concat([st.session_state.avisos, pd.DataFrame([new_row])], ignore_index=True)
    save_all_avisos()
    return aviso_id

def reconciliar_avisos_faltantes() -> int:
    """Recrea Avisos para Reportes Diarios que ya existen (en Sheets o excel local) pero no
    tienen Aviso asociado. Pasa con reportes guardados ANTES de que Avisos también quedara
    guardado en Sheets: el Aviso vivía solo en el SQLite efímero de Streamlit Cloud y se
    perdió en un reinicio, aunque el Reporte real (hojas Reportes/Trabajos) siguió intacto.
    Quedan como 'Nuevo' -- el estado de aprobación que hubieran tenido antes no es
    recuperable porque nunca quedó guardado de forma durable."""
    df_rep = _leer_hoja_df("Reportes")
    if df_rep.empty:
        return 0
    existentes = set(st.session_state.avisos["ReporteID"].astype(str)) if not st.session_state.avisos.empty else set()
    faltantes = df_rep[~df_rep["ReporteID"].astype(str).isin(existentes)]
    for _, rep in faltantes.iterrows():
        ubicacion = rep.get("Ubicacion")
        ubicacion = ubicacion if isinstance(ubicacion, str) and ubicacion.strip() else ""
        crear_aviso_desde_reporte(
            str(rep["ReporteID"]), str(rep.get("GrupoVia") or ""), ubicacion,
            f"Reporte Diario recuperado del histórico ({str(_fecha_desde_serial(rep.get('Fecha')))[:10]}).",
            creado_por=rep.get("Usuario") or "Personal Terreno",
        )
    return len(faltantes)

def equipos_seleccionados():
    seleccion = [
        {"nombre": nombre, "cantidad": item["cantidad"]}
        for nombre, item in st.session_state.reporte_equipos_catalogo.items()
        if item["usado"]
    ]
    seleccion += [{"nombre": o["nombre"], "cantidad": o["cantidad"]} for o in st.session_state.reporte_equipos_otros]
    return seleccion

def resumen_collera(collera: dict, secuencia: list) -> dict:
    """Datos de una collera inspeccionada, para el PDF/Excel del reporte."""
    return {"collera_id": collera["ColleraID"], "pk": int(collera["PK"]), "collera": int(collera["Collera"]),
            "ubicacion": collera["Ubicacion"], "secuencia": list(secuencia),
            **evaluar_secuencia(secuencia, collera["Ubicacion"])}

def _guardar_fotos_subidas(reporte_id: str, fotos_subidas, prefijo: str = "foto") -> list:
    """Guarda en el disco las fotos subidas de un reporte y devuelve [(nombre, ruta)].
    Nombres «{prefijo}_01.jpg», «{prefijo}_02.jpg»... (la corrección de un reporte usa otro
    prefijo para no repetir el nombre de una foto anterior ya respaldada en FotosData)."""
    fotos_guardadas = []
    if not fotos_subidas:
        return fotos_guardadas
    carpeta_fotos = os.path.join(FOTOS_DIR, reporte_id)
    os.makedirs(carpeta_fotos, exist_ok=True)
    for idx, foto in enumerate(fotos_subidas, start=1):
        nombre_final = f"{prefijo}_{idx:02d}.jpg"
        ruta = os.path.join(carpeta_fotos, nombre_final)
        try:
            # Normaliza a JPEG estándar: los celulares suelen entregar formatos
            # (MPO, HEIC, etc.) que PIL abre pero openpyxl no sabe incrustar al guardar.
            # Se achica a FOTO_MAX_LADO para que el respaldo en Sheets sea liviano.
            img = PILImage.open(foto)
            img = ImageOps.exif_transpose(img)
            img = img.convert("RGB")
            img.thumbnail((FOTO_MAX_LADO, FOTO_MAX_LADO))
            img.save(ruta, format="JPEG", quality=FOTO_CALIDAD, optimize=True)
        except Exception:
            nombre_final = foto.name if prefijo == "foto" else f"{prefijo}_{idx:02d}_{foto.name}"
            ruta = os.path.join(carpeta_fotos, nombre_final)
            with open(ruta, "wb") as f:
                f.write(foto.getbuffer())
        fotos_guardadas.append((nombre_final, ruta))
    return fotos_guardadas

def texto_resumen_reporte(resumen: dict) -> str:
    """Descripción del aviso ligado a un Reporte Diario."""
    texto_colleras = ""
    if resumen.get("colleras"):
        n_no = sum(1 for c in resumen["colleras"] if c["estado_general"] in ESTADOS_NO_CUMPLE)
        texto_colleras = f" {len(resumen['colleras'])} collera(s) inspeccionada(s), {n_no} no cumple(n) la norma."
    return (
        f"Reporte Diario {resumen['reporte_id']} · {resumen['fecha']} · {len(resumen['trabajos'])} actividad(es), "
        f"{len(resumen['equipos'])} equipo(s), {len(resumen['materiales'])} material(es), "
        f"{len(resumen['asistencia'])} trabajador(es) en asistencia, {resumen['total_hh']:.0f} HH totales."
        + texto_colleras
    )

def guardar_reporte(grupo_via, fecha_reporte, ubicacion, observaciones, fotos_subidas):
    trabajos = st.session_state.reporte_trabajos
    errores = errores_reporte_incompleto(trabajos, st.session_state.reporte_asistencia)
    if errores:
        return {"ok": False, "msg": "**Falta completar el reporte antes de guardarlo:**\n\n"
                                    + "\n".join(f"- {e}" for e in errores)}

    try:
        reporte_id = next_reporte_id()
    except Exception:
        return {"ok": False, "msg": "No se pudo conectar con Google Sheets para numerar el reporte. "
                                    "Revisa la señal e intenta de nuevo: lo que ingresaste sigue en el formulario."}
    horas_dia = horas_jornada_por_fecha(fecha_reporte)
    fecha_str = fecha_reporte.strftime("%Y-%m-%d")
    reporte_row = [reporte_id, fecha_str, grupo_via, st.session_state.usuario, observaciones or "", now_str(), ubicacion or ""]

    trabajos_calc = [{**t, "hh": t["hombres"] * horas_dia} for t in trabajos]
    trabajos_rows = [
        [reporte_id, t["actividad"], t["collera_desde_id"], t["collera_hasta_id"],
         t["km_desde"], t["km_hasta"], t["unidad"], t["cantidad"], t["hombres"], t["hh"]]
        for t in trabajos_calc
    ]
    # Colleras ya guardadas por este jefe de grupo en Control de Durmientes ese día: van en el PDF/Excel.
    colleras_del_dia = colleras_desde_inspecciones(inspecciones_filtradas(fecha_str, st.session_state.usuario))
    equipos_usados = equipos_seleccionados()
    equipos_rows = [[reporte_id, e["nombre"], e["cantidad"]] for e in equipos_usados]
    materiales_rows = [
        [reporte_id, _resolver_nombre(m), m["cantidad"], m.get("estado", "")]
        for m in st.session_state.reporte_materiales
    ]
    asistencia_rows = [
        [reporte_id, a["nombre"], a["cargo"], a["estado"], "", "", ""]
        for a in st.session_state.reporte_asistencia
    ]

    fotos_guardadas = _guardar_fotos_subidas(reporte_id, fotos_subidas)
    fotos_rows = [[reporte_id, nombre, ruta] for nombre, ruta in fotos_guardadas]

    guardado = guardar_bloques({
        "Reportes": [reporte_row], "Trabajos": trabajos_rows, "Equipos": equipos_rows,
        "Materiales": materiales_rows, "Asistencia": asistencia_rows, "Fotos": fotos_rows,
    })
    if not guardado:
        return {"ok": False, "msg": "No se pudo guardar el reporte en Google Sheets (sin conexión o Google no respondió). "
                                    "No se guardó nada a medias: lo que ingresaste sigue en el formulario, intenta de nuevo."}
    fotos_respaldo = _respaldar_fotos_sheets(reporte_id, fotos_guardadas)

    resumen = {
        "reporte_id": reporte_id, "fecha": fecha_str, "grupo_via": grupo_via,
        "usuario": st.session_state.usuario, "horas_dia": horas_dia,
        "ubicacion": ubicacion or "", "observaciones": observaciones or "",
        "trabajos": trabajos_calc,
        "equipos": equipos_usados,
        "materiales": list(st.session_state.reporte_materiales),
        "asistencia": list(st.session_state.reporte_asistencia),
        "fotos": fotos_guardadas,
        "fotos_respaldo": fotos_respaldo,
        "colleras": colleras_del_dia,
        "total_hh": sum(t["hh"] for t in trabajos_calc),
        "codigo": codigo_reporte(reporte_id, fecha_str, grupo_via),
    }

    resumen_texto = texto_resumen_reporte(resumen)
    # El reporte YA quedó guardado en Sheets: si algo de aquí en adelante falla, no se debe
    # mostrar como error (el jefe de grupo lo guardaría de nuevo y quedaría duplicado).
    try:
        resumen["aviso_id"] = crear_aviso_desde_reporte(reporte_id, grupo_via, ubicacion, resumen_texto)
    except Exception:
        print(traceback.format_exc(), flush=True)
        resumen["aviso_id"] = "(pendiente: se puede recuperar desde Avanzado)"
    resumen["aprobaciones"] = aprobaciones_de_reporte(reporte_id)  # recién creado: ambas «Pendiente»
    try:
        excel_bytes, pdf_bytes = generar_documentos_reporte(resumen)
    except Exception:
        print(traceback.format_exc(), flush=True)
        excel_bytes, pdf_bytes = None, None  # se pueden regenerar desde Mis Reportes

    return {"ok": True, "msg": f"Reporte {reporte_id} guardado ✅", "resumen": resumen,
            "excel_bytes": excel_bytes, "pdf_bytes": pdf_bytes}

def page_generar_reporte():
    app_header("Generar Reporte", back_page="Inicio")
    perfil_bar()

    st.markdown("#### Datos generales")
    c1, c2 = st.columns(2)
    recordar_widget("rep_grupo_via")
    recordar_widget("rep_fecha", ahora().date())
    with c1:
        grupo_via = st.selectbox("Grupo Vía", GRUPOS_VIA, key="rep_grupo_via")
    with c2:
        fecha_reporte = st.date_input("Fecha", key="rep_fecha")
    memorizar_widget("rep_grupo_via_mem", grupo_via)
    memorizar_widget("rep_fecha_mem", fecha_reporte)
    horas_dia = horas_jornada_por_fecha(fecha_reporte)
    st.caption(f"📅 {DIAS_ES[fecha_reporte.weekday()]} → jornada estándar: **{horas_dia} h por trabajador** "
               f"(se usará para calcular las Horas Hombre de cada actividad).")

    st.markdown("**Ubicación**")
    ubicacion = render_captura_ubicacion()

    st.divider()
    st.markdown("#### 🛠️ Trabajos")
    st.caption(AYUDA_TRABAJOS_OBLIGATORIO)
    render_trabajos_section()
    if st.button("➕ Agregar actividad", key="btn_add_trabajo"):
        st.session_state.reporte_trabajos.append(new_trabajo_row())
        st.rerun()

    st.divider()
    st.markdown("#### 🛤️ Control de Durmientes por Collera")
    n_colleras = len(inspecciones_filtradas(fecha_reporte.strftime("%Y-%m-%d"), st.session_state.usuario))
    st.caption(
        f"Se registra en la pantalla **Control de Durmientes** (botón en Inicio). Llevas **{n_colleras}** "
        f"collera(s) guardada(s) el {fecha_reporte:%d/%m/%Y}; se incluirán en el PDF y Excel de este reporte."
    )
    st.button("🛤️ Ir a Control de Durmientes", key="btn_ir_control_durmientes", on_click=_ir_a, args=("Control Durmientes",), kwargs={"cd_fecha_mem": fecha_reporte})

    st.divider()
    st.markdown("#### 🚜 Equipos")
    render_equipos_section()

    st.divider()
    st.markdown("#### 📦 Materiales")
    render_materiales_section()
    if st.button("➕ Agregar material", key="btn_add_material"):
        st.session_state.reporte_materiales.append(new_material_row())
        st.rerun()

    st.divider()
    st.markdown("#### 📷 Fotografías")
    fotos_subidas = st.file_uploader(
        "Adjuntar foto(s) del trabajo realizado", type=["png", "jpg", "jpeg"], accept_multiple_files=True,
        key=f"rep_fotos_{st.session_state.reporte_fotos_counter}",
    )

    st.divider()
    st.markdown("#### 📝 Observaciones")
    recordar_widget("rep_observaciones")
    observaciones = st.text_area("Observaciones", key="rep_observaciones", height=100, label_visibility="collapsed",
                                  placeholder="Comentarios, novedades o información relevante de la jornada...")
    memorizar_widget("rep_observaciones_mem", observaciones)

    st.divider()
    st.markdown("#### 👷 Control de Asistencia")
    st.caption(AYUDA_ASISTENCIA_OBLIGATORIO)
    render_asistencia_section()

    st.divider()
    if st.button("💾 Guardar Reporte", key="btn_guardar_reporte"):
        resultado = guardar_reporte(grupo_via, fecha_reporte, ubicacion, observaciones, fotos_subidas)
        if resultado["ok"]:
            st.session_state.last_reporte = resultado["resumen"]
            st.session_state.last_reporte_excel = resultado["excel_bytes"]
            st.session_state.last_reporte_pdf = resultado["pdf_bytes"]
            reset_reporte_form()
            st.session_state.page = "Reporte Guardado"
            st.rerun()
        else:
            st.error(resultado["msg"])

def render_boton_compartir_excel(excel_bytes: bytes, reporte_id: str, resumen: dict):
    """Boton que abre el panel nativo de 'Compartir' del celular (Correo, Gmail, WhatsApp, etc.)
    con el Excel del reporte ya adjunto. No requiere configurar ningun correo ni servidor propio."""
    b64 = base64.b64encode(excel_bytes).decode("utf-8")
    codigo = resumen.get("codigo") or f"Reporte_{reporte_id}"
    file_name = f"{codigo}.xlsx"
    asunto = f"{codigo} - Reporte Diario {reporte_id} - Grupo Via {resumen['grupo_via']} - {resumen['fecha']}"
    cuerpo = (
        f"Se adjunta el Reporte Diario {reporte_id} ({codigo}) del Grupo Via {resumen['grupo_via']}, "
        f"correspondiente al {resumen['fecha']}, emitido por {jefe_de_grupo(resumen['asistencia'], resumen['usuario'])}."
    )

    html_template = """
    <div style="font-family: -apple-system, sans-serif;">
      <button id="btnCompartirReporte" style="
          width:100%; padding:0.65rem 1rem; border-radius:10px; font-weight:600;
          background:#2FA84F; color:#fff; border:none; font-size:15px; cursor:pointer;">
        📤 Enviar / Compartir Excel
      </button>
      <p id="compartirStatus" style="font-size:12.5px; color:#888; margin-top:6px; min-height:16px;"></p>
    </div>
    <script>
    (function () {
      const b64Data = "__B64DATA__";
      const fileName = __FILENAME_JSON__;
      const subject = __SUBJECT_JSON__;
      const bodyText = __BODY_JSON__;

      const btn = document.getElementById('btnCompartirReporte');
      const statusEl = document.getElementById('compartirStatus');

      btn.addEventListener('click', async function () {
        statusEl.textContent = 'Preparando archivo...';
        try {
          const byteChars = atob(b64Data);
          const byteNumbers = new Array(byteChars.length);
          for (let i = 0; i < byteChars.length; i++) {
            byteNumbers[i] = byteChars.charCodeAt(i);
          }
          const byteArray = new Uint8Array(byteNumbers);
          const file = new File([byteArray], fileName, {
            type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
          });

          if (navigator.canShare && navigator.canShare({ files: [file] })) {
            await navigator.share({ files: [file], title: subject, text: bodyText });
            statusEl.textContent = 'Compartido';
          } else {
            statusEl.textContent = 'Este navegador no permite adjuntar directo. Se abrira tu correo: adjunta el Excel a mano (boton Descargar Excel de arriba).';
            window.location.href = 'mailto:?subject=' + encodeURIComponent(subject) + '&body=' + encodeURIComponent(bodyText);
          }
        } catch (err) {
          if (err && err.name === 'AbortError') {
            statusEl.textContent = 'Cancelado.';
          } else {
            statusEl.textContent = 'No se pudo compartir: ' + (err && err.message ? err.message : err);
          }
        }
      });
    })();
    </script>
    """

    html_code = (
        html_template
        .replace("__B64DATA__", b64)
        .replace("__FILENAME_JSON__", json.dumps(file_name))
        .replace("__SUBJECT_JSON__", json.dumps(asunto))
        .replace("__BODY_JSON__", json.dumps(cuerpo))
    )
    st.iframe(html_code, height=90)

def page_reporte_guardado():
    app_header("Reporte Guardado", back_page="Inicio")
    perfil_bar()
    resumen = st.session_state.last_reporte
    if not resumen:
        st.info("No hay un reporte reciente para mostrar.")
        return

    st.success(f"Reporte **{resumen['reporte_id']}** guardado correctamente ✅")
    st.markdown("#### Resumen de lo reportado")
    c1, c2 = st.columns(2)
    with c1:
        st.metric("Actividades", len(resumen["trabajos"]))
        st.metric("Materiales", len(resumen["materiales"]))
        st.metric("Fotografías", len(resumen["fotos"]))
    with c2:
        st.metric("Equipos", len(resumen["equipos"]))
        st.metric("Asistencia", len(resumen["asistencia"]))
        st.metric("HH totales", f"{resumen['total_hh']:.0f}")
    codigo = resumen.get("codigo") or f"Reporte_{resumen['reporte_id']}"
    st.caption(f"Grupo Vía {resumen['grupo_via']} · {resumen['fecha']} · "
               f"Jefe de Grupo: {jefe_de_grupo(resumen['asistencia'], resumen['usuario'])}")
    st.caption(f"🗂️ Código: {codigo}")
    if resumen.get("fotos_respaldo") is False:
        st.warning(
            "El reporte quedó guardado, pero alguna foto no se pudo respaldar en Google Sheets. "
            "Descarga el PDF ahora para no perderla, o avisa al administrador."
        )

    st.divider()
    st.markdown("#### Descargar reporte")
    if not (st.session_state.last_reporte_excel and st.session_state.last_reporte_pdf):
        st.info("El reporte quedó guardado, pero no se pudieron generar los archivos ahora. "
                "Descárgalos desde **Mis Reportes** → Ver → «Preparar Excel y PDF».")
    else:
        dl1, dl2 = st.columns(2)
        with dl1:
            st.download_button(
                "⬇️ Descargar Excel", data=st.session_state.last_reporte_excel,
                file_name=f"{codigo}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="btn_descargar_excel", width="stretch", on_click="ignore",
            )
        with dl2:
            st.download_button(
                "⬇️ Descargar PDF", data=st.session_state.last_reporte_pdf,
                file_name=f"{codigo}.pdf", mime="application/pdf",
                key="btn_descargar_pdf", width="stretch", on_click="ignore",
            )

        st.divider()
        st.markdown("#### Enviar por correo")
        render_boton_compartir_excel(st.session_state.last_reporte_excel, resumen["reporte_id"], resumen)
        st.caption(
            "Abre el panel de Compartir del celular (Correo, Gmail, WhatsApp, etc.) con el Excel ya adjunto. "
            "Si el navegador no lo permite, se abrirá el correo sin adjunto — usa el botón Descargar Excel de arriba y adjúntalo a mano."
        )

    st.divider()
    st.info(
        f"Se generó el aviso **{resumen['aviso_id']}** en el Backlog de Avisos para su validación por "
        "Sacyr, la ITO y el Supervisor del Subcontrato."
    )
    st.caption("Esta aplicación es de uso exclusivo para Icafal.")

    st.divider()
    st.button("🏠 Volver al Inicio", key="btn_volver_inicio_reporte", on_click=_ir_a, args=("Inicio",), kwargs={"last_reporte": None, "last_reporte_excel": None, "last_reporte_pdf": None})

# =========================================================
# FLUJO: PERSONAL TERRENO (solo reporte)
# =========================================================
def terreno_inicio():
    app_header("Inicio", right_icon="💬")
    perfil_bar()
    df = st.session_state.avisos
    mios = df[df["CreadoPor"] == st.session_state.usuario]
    pend = int(mios[mios["Estado"].isin(["Nuevo", "En validación", "Observado"])].shape[0])
    n_obs = int((mios["Estado"] == "Observado").sum())
    n_rech = int((mios["Estado"] == "Rechazado").sum())

    st.markdown("### Bienvenido")
    if n_obs or n_rech:
        partes = ([f"**{n_obs}** observado(s)"] if n_obs else []) + ([f"**{n_rech}** rechazado(s)"] if n_rech else [])
        st.warning(f"🔔 Tienes {' y '.join(partes)}. Revísalos en «Mis Avisos»; los Reportes Diarios "
                   "se corrigen en «Mis Reportes» (botón ✏️ Editar reporte).")
    c1, c2 = st.columns(2)
    with c1:
        st.button("➕  Crear Incidencia", key="btn_crear_aviso", on_click=_ir_a, args=("Crear Incidencia",))
    with c2:
        st.button("📝  Generar Reporte", key="btn_generar_reporte", on_click=_ir_a, args=("Generar Reporte",))
    c3, c4 = st.columns(2)
    with c3:
        st.button(f"📋  Mis Avisos · {pend} Pendientes", key="btn_mis_avisos", on_click=_ir_a, args=("Mis Avisos",))
    with c4:
        st.button("🛤️  Control de Durmientes", key="btn_control_durmientes_terreno", on_click=_ir_a, args=("Control Durmientes",))
    st.button("🗂️  Mis Reportes (histórico)", key="btn_mis_reportes", on_click=_ir_a, args=("Mis Reportes",))

def terreno_mis_reportes():
    """Los Reportes Diarios ya enviados por este usuario, leídos desde Google Sheets: quedan
    guardados aunque la app se reinicie, y se pueden abrir y volver a descargar."""
    app_header("Mis Reportes", back_page="Inicio")
    perfil_bar()
    df_rep = _leer_hoja_df("Reportes")
    mios = df_rep[df_rep["Usuario"].astype(str) == str(st.session_state.usuario)] if not df_rep.empty else df_rep
    if mios.empty:
        st.info("Aún no has enviado Reportes Diarios.")
        return
    mios = mios.assign(_fecha=mios["Fecha"].map(lambda f: str(_fecha_desde_serial(f) or "")[:10]))
    mios = mios.sort_values(["_fecha", "ReporteID"], ascending=False, key=lambda s: s.astype(str))
    mios = mios.assign(_mes=mios["_fecha"].map(_mes_de))
    mensaje = st.session_state.pop("mis_reportes_mensaje", None)
    if mensaje:
        st.success(mensaje)
    error = st.session_state.pop("mis_reportes_error", None)
    if error:
        st.error(error)

    # El aviso de cada reporte, una sola vez (antes se buscaba 3 veces por fila).
    avisos_por_reporte = {}
    df_av = st.session_state.avisos
    if not df_av.empty and "ReporteID" in df_av.columns:
        for _, fila in df_av.iterrows():
            avisos_por_reporte[str(fila["ReporteID"])] = fila.to_dict()
    estados = {str(r): avisos_por_reporte.get(str(r), {}).get("Estado") for r in mios["ReporteID"]}
    a_corregir = [r for r, e in estados.items() if e in ("Observado", "Rechazado")]
    if a_corregir:
        st.warning(f"🔔 {len(a_corregir)} reporte(s) observado(s) o rechazado(s) para corregir: " + ", ".join(a_corregir))

    # Buscador por número y filtro por día (en una sola fila también en el celular).
    with st.container(key="mr_filtros"):
        f1, f2 = st.columns([1, 1])
        with f1:
            texto = st.text_input("🔎 N° de reporte", key="mr_buscar", placeholder="Ej: 249")
        with f2:
            dia = st.date_input("📅 Día", value=None, key="mr_dia", format="DD/MM/YYYY")
    solo_corregir = bool(a_corregir) and st.toggle("Solo los que debo corregir", key="mr_solo_corregir")
    filtrando = bool(texto.strip()) or dia is not None or solo_corregir

    st.caption(f"{len(mios)} reporte(s) enviados. ✏️ Editar: mientras SACYR no lo apruebe, "
               "o cuando te lo observen o rechacen.")
    if filtrando:
        resultado = mios
        digitos = re.sub(r"\D", "", texto)
        if texto.strip():
            if digitos:
                numero = resultado["ReporteID"].astype(str).str.replace(r"\D", "", regex=True).str.lstrip("0")
                resultado = resultado[numero.str.contains(digitos.lstrip("0") or "0", regex=False)]
            else:
                resultado = resultado[resultado["ReporteID"].astype(str).str.contains(texto.strip(), case=False, regex=False)]
        if dia is not None:
            resultado = resultado[resultado["_fecha"] == dia.isoformat()]
        if solo_corregir:
            resultado = resultado[resultado["ReporteID"].astype(str).isin(a_corregir)]
        c1, c2 = st.columns([3, 2])
        with c1:
            st.markdown(f"**{len(resultado)}** resultado(s)")
        with c2:
            st.button("✖ Quitar filtros", key="mr_limpiar", on_click=_limpiar_filtros_mis_reportes, width="stretch")
        if resultado.empty:
            st.info("No hay reportes con ese número o en ese día.")
        MAX_RESULTADOS = 60
        for _, rep in resultado.head(MAX_RESULTADOS).iterrows():
            _tarjeta_mis_reporte(rep, avisos_por_reporte.get(str(rep["ReporteID"])))
        if len(resultado) > MAX_RESULTADOS:
            st.caption(f"Se muestran los {MAX_RESULTADOS} más recientes: afina la búsqueda para ver el resto.")
        return

    # Sin filtros: agrupados por mes (según la Fecha del reporte), el más reciente abierto.
    for i, mes in enumerate(sorted(mios["_mes"].unique(), reverse=True)):
        del_mes = mios[mios["_mes"] == mes]
        with st.expander(f"📅 {nombre_mes(mes)} · {len(del_mes)} reporte(s)", expanded=(i == 0)):
            for _, rep in del_mes.iterrows():
                _tarjeta_mis_reporte(rep, avisos_por_reporte.get(str(rep["ReporteID"])))

def _limpiar_filtros_mis_reportes():
    for clave in ("mr_buscar", "mr_dia", "mr_solo_corregir"):
        st.session_state.pop(clave, None)  # el widget vuelve a su valor por defecto

CHIP_ESTADO_REPORTE = {"Aprobado": "chip-ok", "Pendiente": "chip-cola", "Observado": "chip-espera", "Rechazado": "chip-mal"}

def _fecha_corta(valor) -> str:
    """'2026-11-26' -> '26-11-2026'; '2026-11-27 20:40' -> '27-11 20:40'."""
    txt = str(_fecha_desde_serial(valor) or "").strip()
    try:
        if len(txt) > 10:
            return datetime.strptime(txt[:16], "%Y-%m-%d %H:%M").strftime("%d-%m %H:%M")
        return datetime.strptime(txt[:10], "%Y-%m-%d").strftime("%d-%m-%Y")
    except ValueError:
        return txt

def _tarjeta_mis_reporte(rep, aviso: dict | None):
    """Un reporte en Mis Reportes: tarjeta compacta con su estado y, abajo en la misma fila,
    los botones Ver y Editar reporte."""
    rid = str(rep["ReporteID"])
    grupo = str(_limpiar_valor(rep["GrupoVia"])).strip()
    grupo = grupo.zfill(2) if grupo.isdigit() else grupo
    sacyr, adi = aprobaciones_de_reporte(rid)
    chips = "".join(
        f"<span class='chip-aprob {CHIP_ESTADO_REPORTE.get(a['estado'], 'chip-cola')}'>{html_escape(a['rol'])}: "
        f"{html_escape(a['estado'])}</span>" for a in (sacyr, adi))
    nota = ""
    if aviso and aviso.get("Estado") in ("Observado", "Rechazado"):
        obs = next((o for o in (str(_limpiar_valor(aviso.get(c)) or "").strip()
                                for c in ("ObsSacyr", "ObsADI", "ObsEFE", "ObsSubcontrato")) if o), "")
        nota = (f"<div class='rep-nota'>{'🟨 Observado' if aviso['Estado'] == 'Observado' else '⛔ Rechazado'}"
                + (f": {html_escape(obs)}" if obs else "") + "</div>")
    with st.container(key=f"repfila_{rid}", border=True):
        st.markdown(
            f"""<div class="rep-item">
                    <div class="rep-linea1"><span class="rep-id">{html_escape(rid)}</span>
                        <span class="rep-fecha">📅 {html_escape(_fecha_corta(rep['Fecha']))}</span></div>
                    <div class="rep-linea2">Grupo Vía {html_escape(grupo)} · enviado
                        {html_escape(_fecha_corta(rep.get('FechaCreacion', '')))}</div>
                    <div class="chips-aprob">{chips}</div>{nota}
                </div>""",
            unsafe_allow_html=True,
        )
        editable = motivo_bloqueo_correccion(aviso) is None
        with st.container(key=f"repbtns_{rid}"):
            c1, c2 = st.columns(2)
            with c1:
                st.button("👁 Ver", key=f"ver_rep_{rid}", width="stretch", on_click=_ir_a,
                          args=("Detalle Reporte",), kwargs={"selected_reporte": rid})
            with c2:
                if editable:
                    st.button("✏️ Editar reporte", key=f"corr_rep_{rid}", width="stretch",
                              on_click=abrir_correccion, args=(rid,))
                else:
                    st.markdown("<div class='rep-bloqueado'>🔒 Aprobado</div>", unsafe_allow_html=True)

def terreno_detalle_reporte():
    app_header("Detalle Reporte", back_page="Mis Reportes")
    perfil_bar()
    reporte_id = st.session_state.get("selected_reporte")
    if not reporte_id:
        st.info("Selecciona un reporte desde Mis Reportes.")
        return
    aviso = aviso_de_reporte(reporte_id)
    motivo = motivo_bloqueo_correccion(aviso)
    if motivo:
        st.caption(f"🔒 No se puede corregir: {motivo}.")
    else:
        st.button("✏️ Editar reporte", key=f"btn_corregir_det_{reporte_id}", width="stretch",
                  on_click=abrir_correccion, args=(reporte_id,))
    error = st.session_state.pop("mis_reportes_error", None)
    if error:
        st.error(error)
    mostrar_detalle_reporte_diario(reporte_id)

# -------------------------
# Corrección de Reportes Diarios (Personal Terreno)
# El jefe de grupo puede corregir un reporte que envió mientras SACYR no lo haya aprobado, o
# cuando se lo observan o rechazan. Se reutiliza el mismo formulario de «Generar Reporte»:
# lo que tuviera a medio llenar de un reporte nuevo se aparta y se repone al terminar.
# Al guardar, el reporte conserva su número (RPT-xxxxx), sus filas se reemplazan en Sheets
# y su aviso vuelve a validación desde SACYR (las aprobaciones anteriores se borran: los
# datos cambiaron y hay que volver a revisarlos).
# -------------------------
CLAVES_FORM_REPORTE = ("reporte_trabajos", "reporte_equipos_catalogo", "reporte_equipos_otros",
                       "reporte_materiales", "reporte_asistencia")
CLAVES_WIDGETS_CORRECCION = ("corr_grupo_via", "corr_fecha", "corr_ubicacion", "corr_observaciones")
HOJAS_REPORTE = ("Reportes", "Trabajos", "Equipos", "Materiales", "Asistencia", "Fotos")

def aviso_de_reporte(reporte_id: str, avisos: pd.DataFrame | None = None) -> dict | None:
    avisos = st.session_state.get("avisos") if avisos is None else avisos
    if avisos is None or avisos.empty or "ReporteID" not in avisos.columns:
        return None
    coincide = avisos[avisos["ReporteID"].astype(str) == str(reporte_id)]
    return coincide.iloc[-1].to_dict() if not coincide.empty else None

def motivo_bloqueo_correccion(aviso: dict | None) -> str | None:
    """None si el Reporte Diario se puede corregir; si no, el motivo para mostrar."""
    if aviso is None:
        return None
    estado = str(aviso.get("Estado") or "")
    if estado in ("Observado", "Rechazado"):
        return None
    if estado in ("Validado", "OT creada", "Cerrado"):
        return "ya terminó su validación"
    if _a_bool(aviso.get("AprobadoSacyr")) or _a_bool(aviso.get("AprobadoADI")):
        return "SACYR ya lo aprobó. Si tiene un error, pide que lo observen y podrás corregirlo"
    return None

def _fecha_de_texto(valor) -> date:
    try:
        return date.fromisoformat(str(_fecha_desde_serial(valor))[:10])
    except ValueError:
        return ahora().date()

def abrir_correccion(reporte_id: str):
    """Carga un reporte ya enviado en el formulario y abre la pantalla de edición. Se usa como
    on_click (igual que _ir_a): la pantalla cambia antes de dibujarse, en una sola ejecución."""
    _invalidar_cache_sheets()  # se corrige sobre lo último guardado, no sobre la caché
    df_rep = _leer_hoja_df("Reportes")
    fila = df_rep[df_rep["ReporteID"].astype(str) == str(reporte_id)] if not df_rep.empty else df_rep
    if fila.empty:
        st.session_state.mis_reportes_error = "No se encontró el reporte en el histórico."
        return
    rep = fila.iloc[0]
    if str(rep.get("Usuario")) != str(st.session_state.usuario):
        st.session_state.mis_reportes_error = "Solo quien envió el reporte puede editarlo."
        return

    def _de(nombre_hoja):
        df = _leer_hoja_df(nombre_hoja)
        return df[df["ReporteID"].astype(str) == str(reporte_id)] if not df.empty else df

    def _txt(v):
        v = _limpiar_valor(v)
        return "" if v is None else str(v).strip()

    # Se aparta lo que hubiera a medio llenar de un reporte nuevo (vuelve al terminar).
    st.session_state["_borrador_nuevo"] = {c: st.session_state.get(c) for c in CLAVES_FORM_REPORTE}
    _limpiar_widgets_form_reporte()

    pk_de_collera = {str(c["ColleraID"]): int(c["PK"]) for _, c in cargar_todas_colleras().iterrows()}
    trabajos = []
    for _, t in _de("Trabajos").iterrows():
        desde = _txt(t.get("ColleraDesdeID"))
        trabajos.append({
            "id": new_row_id(), "actividad": _txt(t.get("Actividad")) or ACTIVIDADES_TRABAJO[0],
            "pk": pk_de_collera.get(desde, 33), "collera_desde_id": desde,
            "collera_hasta_id": _txt(t.get("ColleraHastaID")), "km_desde": _txt(t.get("KmDesde")),
            "km_hasta": _txt(t.get("KmHasta")), "unidad": _txt(t.get("Unidad")) or UNIDADES_TRABAJO[0],
            "cantidad": _num(t.get("Cantidad")), "hombres": int(_num(t.get("Hombres"))),
        })
    catalogo = {nombre: {"usado": False, "cantidad": 1.0} for nombre in EQUIPOS_CATALOGO}
    otros = []
    for _, e in _de("Equipos").iterrows():
        nombre, cantidad = _txt(e.get("Equipo")), _num(e.get("Cantidad"), 1.0)
        if nombre in catalogo:
            catalogo[nombre] = {"usado": True, "cantidad": cantidad}
        elif nombre:
            otros.append({"id": new_row_id(), "nombre": nombre, "cantidad": cantidad})
    materiales = []
    for _, m in _de("Materiales").iterrows():
        nombre = _txt(m.get("Material"))
        en_catalogo = nombre in MATERIALES_CATALOGO
        estado = _txt(m.get("Estado"))
        materiales.append({"id": new_row_id(), "nombre": nombre if en_catalogo else "Otro (especificar)",
                           "nombre_custom": "" if en_catalogo else nombre, "cantidad": _num(m.get("Cantidad")),
                           "estado": estado if estado in ESTADOS_MATERIAL else ESTADOS_MATERIAL[0]})
    asistencia = [{"nombre": _txt(a.get("Trabajador")), "cargo": _txt(a.get("Cargo")),
                   "estado": "No asistió" if _txt(a.get("Estado")) == "No asistió" else "Asistió"}
                  for _, a in _de("Asistencia").iterrows()]
    df_fot = _de("Fotos")
    fotos = [{"nombre": _txt(f.get("NombreArchivo")), "ruta": _txt(f.get("RutaArchivo"))} for _, f in df_fot.iterrows()]

    st.session_state.reporte_trabajos = trabajos
    st.session_state.reporte_equipos_catalogo = catalogo
    st.session_state.reporte_equipos_otros = otros
    st.session_state.reporte_materiales = materiales
    st.session_state.reporte_asistencia = asistencia
    grupo = _txt(rep.get("GrupoVia"))
    grupo = (grupo.zfill(2) if grupo.isdigit() else grupo) or GRUPOS_VIA[0]
    # Valores de los widgets de la corrección, con copia propia (como los *_mem del reporte
    # nuevo): si Streamlit borra el valor de un widget, se repone desde acá.
    campos = {"corr_grupo_via": grupo, "corr_fecha": _fecha_de_texto(rep.get("Fecha")),
              "corr_ubicacion": _txt(rep.get("Ubicacion")), "corr_observaciones": _txt(rep.get("Observaciones"))}
    for clave in CLAVES_WIDGETS_CORRECCION:
        st.session_state.pop(clave, None)
    st.session_state.corr = {"reporte_id": str(reporte_id), "fecha_creacion": _txt(rep.get("FechaCreacion")),
                             "fotos": fotos, "contador": 0, "campos": campos}
    st.session_state.page = "Corregir Reporte"

def _limpiar_widgets_form_reporte():
    """Los widgets de Equipos y Asistencia tienen claves fijas (no por fila): si no se
    borran, al pasar entre el reporte nuevo y la corrección mostrarían los valores del otro."""
    for nombre in EQUIPOS_CATALOGO:
        st.session_state.pop(f"equipo_usado_{_slug(nombre)}", None)
        st.session_state.pop(f"equipo_cant_{_slug(nombre)}", None)
    for clave in [k for k in st.session_state.keys() if str(k).startswith("asist_estado_")]:
        st.session_state.pop(clave, None)

def terminar_correccion():
    """Sale de la corrección (guardada o cancelada) y repone el reporte nuevo apartado."""
    _limpiar_widgets_form_reporte()
    st.session_state.pop("corr", None)
    apartado = st.session_state.pop("_borrador_nuevo", None) or {}
    st.session_state.reporte_trabajos = apartado.get("reporte_trabajos") or []
    st.session_state.reporte_equipos_catalogo = apartado.get("reporte_equipos_catalogo") or {
        nombre: {"usado": False, "cantidad": 1.0} for nombre in EQUIPOS_CATALOGO}
    st.session_state.reporte_equipos_otros = apartado.get("reporte_equipos_otros") or []
    st.session_state.reporte_materiales = apartado.get("reporte_materiales") or []
    st.session_state.reporte_asistencia = apartado.get("reporte_asistencia") or []
    for clave in list(CLAVES_WIDGETS_CORRECCION) + [k for k in st.session_state.keys() if str(k).startswith("corr_quitar_")]:
        st.session_state.pop(clave, None)

def guardar_correccion_reporte(grupo_via, fecha_reporte, ubicacion, observaciones, quitar: set, fotos_nuevas) -> dict:
    corr = st.session_state.corr
    reporte_id = corr["reporte_id"]
    trabajos = st.session_state.reporte_trabajos
    errores = errores_reporte_incompleto(trabajos, st.session_state.reporte_asistencia)
    if errores:
        return {"ok": False, "msg": "**Falta completar el reporte antes de guardar los cambios:**\n\n"
                                    + "\n".join(f"- {e}" for e in errores)}
    # SACYR pudo aprobarlo mientras se corregía: se revisa con los avisos recién leídos.
    try:
        avisos_frescos = load_avisos(fresco=True)
    except Exception:
        return {"ok": False, "msg": "No se pudo conectar con Google Sheets. Revisa la señal e intenta de nuevo: "
                                    "lo que corregiste sigue en el formulario."}
    aviso = aviso_de_reporte(reporte_id, avisos_frescos)
    motivo = motivo_bloqueo_correccion(aviso)
    if motivo:
        return {"ok": False, "msg": f"Ya no se puede corregir: {motivo}."}

    horas_dia = horas_jornada_por_fecha(fecha_reporte)
    fecha_str = fecha_reporte.strftime("%Y-%m-%d")
    usuario = st.session_state.usuario
    trabajos_calc = [{**t, "hh": t["hombres"] * horas_dia} for t in trabajos]
    equipos_usados = equipos_seleccionados()
    fotos_quedan = [f for f in corr["fotos"] if f["nombre"] not in quitar]
    fotos_agregadas = _guardar_fotos_subidas(reporte_id, fotos_nuevas, prefijo=f"foto_c{ahora():%Y%m%d%H%M%S}")
    bloques = {
        "Reportes": [[reporte_id, fecha_str, grupo_via, usuario, observaciones or "",
                      corr["fecha_creacion"] or now_str(), ubicacion or ""]],
        "Trabajos": [[reporte_id, t["actividad"], t["collera_desde_id"], t["collera_hasta_id"],
                      t["km_desde"], t["km_hasta"], t["unidad"], t["cantidad"], t["hombres"], t["hh"]]
                     for t in trabajos_calc],
        "Equipos": [[reporte_id, e["nombre"], e["cantidad"]] for e in equipos_usados],
        "Materiales": [[reporte_id, _resolver_nombre(m), m["cantidad"], m.get("estado", "")]
                       for m in st.session_state.reporte_materiales],
        "Asistencia": [[reporte_id, a["nombre"], a["cargo"], a["estado"], "", "", ""]
                       for a in st.session_state.reporte_asistencia],
        "Fotos": [[reporte_id, f["nombre"], f["ruta"]] for f in fotos_quedan]
                 + [[reporte_id, nombre, ruta] for nombre, ruta in fotos_agregadas],
    }
    if not reemplazar_reporte(reporte_id, bloques):
        return {"ok": False, "msg": "No se pudo guardar la corrección en Google Sheets (sin conexión o Google no "
                                    "respondió). El reporte quedó como estaba; lo que corregiste sigue en el "
                                    "formulario, intenta de nuevo."}
    fotos_respaldo = _respaldar_fotos_sheets(reporte_id, fotos_agregadas)

    resumen = {"reporte_id": reporte_id, "fecha": fecha_str, "trabajos": trabajos_calc, "equipos": equipos_usados,
               "materiales": st.session_state.reporte_materiales, "asistencia": st.session_state.reporte_asistencia,
               "colleras": colleras_desde_inspecciones(inspecciones_filtradas(fecha_str, usuario, reporte_id)),
               "total_hh": sum(t["hh"] for t in trabajos_calc)}
    descripcion = f"{texto_resumen_reporte(resumen)} Corregido por {usuario} el {now_str()}."
    avisos_msg = ""
    try:
        if aviso is None:
            crear_aviso_desde_reporte(reporte_id, grupo_via, ubicacion, descripcion, creado_por=usuario)
        else:
            # Se parte de la fila recién leída (no de la sesión, que puede tener hasta 60 s).
            fila = {**aviso, "Estado": "Nuevo", "ValidacionNivel": "Sacyr",
                    "Activo": f"Reporte Diario · Grupo Vía {grupo_via}",
                    "Ubicacion": ubicacion or f"Grupo Vía {grupo_via}", "Descripcion": descripcion}
            for sufijo in ("Sacyr", "ADI", "EFE", "Subcontrato"):
                fila.update({f"Aprobado{sufijo}": False, f"FechaVal{sufijo}": "", f"RespVal{sufijo}": ""})
            mascara = st.session_state.avisos["AvisoID"].astype(str) == str(aviso["AvisoID"])
            if mascara.any():
                for col in AVISO_COLUMNS:
                    st.session_state.avisos.loc[mascara, col] = fila.get(col, "")
            else:
                st.session_state.avisos = pd.concat([st.session_state.avisos, pd.DataFrame([fila])], ignore_index=True)
            save_all_avisos()
    except Exception:
        print(traceback.format_exc(), flush=True)
        avisos_msg = (" Ojo: no se pudo devolver su aviso a validación; avisa a SACYR que el reporte "
                      "fue corregido.")
    st.session_state.pop(f"docs_historico_{reporte_id}", None)  # el Excel/PDF preparado ya no sirve
    msg = f"Reporte {reporte_id} editado ✅ Vuelve a validación de SACYR." + avisos_msg
    if fotos_respaldo is False:
        msg += " Alguna foto nueva no se pudo respaldar en Google Sheets."
    return {"ok": True, "msg": msg}

def page_corregir_reporte():
    corr = st.session_state.get("corr")
    if not corr:
        st.session_state.page = "Mis Reportes"
        st.rerun()
    reporte_id = corr["reporte_id"]
    app_header(f"Editar reporte {reporte_id}", back_page="Mis Reportes")
    perfil_bar()

    aviso = aviso_de_reporte(reporte_id)
    if aviso is not None and aviso.get("Estado") in ("Observado", "Rechazado"):
        obs = next((o for o in (str(_limpiar_valor(aviso.get(c)) or "").strip()
                                for c in ("ObsSacyr", "ObsADI", "ObsEFE", "ObsSubcontrato")) if o), "")
        st.warning(f"{'🟨 Observado' if aviso['Estado'] == 'Observado' else '⛔ Rechazado'}"
                   + (f": {obs}" if obs else ""))
    st.info("Corrige lo que esté malo y presiona **Guardar cambios**. El reporte mantiene su número "
            "y vuelve a validación desde SACYR.")

    campos = corr["campos"]
    for clave in CLAVES_WIDGETS_CORRECCION:
        if clave not in st.session_state:
            st.session_state[clave] = campos[clave]

    st.markdown("#### Datos generales")
    c1, c2 = st.columns(2)
    with c1:
        gv = campos["corr_grupo_via"]
        grupo_via = st.selectbox("Grupo Vía", GRUPOS_VIA if gv in GRUPOS_VIA else GRUPOS_VIA + [gv], key="corr_grupo_via")
    with c2:
        fecha_reporte = st.date_input("Fecha", key="corr_fecha")
    campos.update(corr_grupo_via=grupo_via, corr_fecha=fecha_reporte)
    horas_dia = horas_jornada_por_fecha(fecha_reporte)
    st.caption(f"📅 {DIAS_ES[fecha_reporte.weekday()]} → jornada estándar: **{horas_dia} h por trabajador**.")
    ubicacion = st.text_input("Ubicación", key="corr_ubicacion")
    campos["corr_ubicacion"] = ubicacion

    st.divider()
    st.markdown("#### 🛠️ Trabajos")
    st.caption(AYUDA_TRABAJOS_OBLIGATORIO)
    render_trabajos_section()
    if st.button("➕ Agregar actividad", key="btn_add_trabajo_corr"):
        st.session_state.reporte_trabajos.append(new_trabajo_row())
        st.rerun()
    st.caption("🛤️ Las colleras inspeccionadas se corrigen en **Control de Durmientes**.")

    st.divider()
    st.markdown("#### 🚜 Equipos")
    render_equipos_section()

    st.divider()
    st.markdown("#### 📦 Materiales")
    render_materiales_section()
    if st.button("➕ Agregar material", key="btn_add_material_corr"):
        st.session_state.reporte_materiales.append(new_material_row())
        st.rerun()

    st.divider()
    st.markdown("#### 📷 Fotografías")
    quitar = corr.setdefault("quitar", set())
    if corr["fotos"]:
        _restaurar_fotos_desde_sheets([(reporte_id, f["nombre"]) for f in corr["fotos"]])
        st.caption("Marca «Quitar» en las fotos que no correspondan.")
        cols = st.columns(2)
        for i, f in enumerate(corr["fotos"]):
            with cols[i % 2]:
                ruta = _ubicar_foto(reporte_id, f["nombre"], f["ruta"])
                if ruta:
                    st.image(ruta, width="stretch")
                else:
                    st.caption(f"(No disponible: {f['nombre']})")
                clave = f"corr_quitar_{i}_{f['nombre']}"
                if clave not in st.session_state:
                    st.session_state[clave] = f["nombre"] in quitar
                if st.checkbox("Quitar", key=clave):
                    quitar.add(f["nombre"])
                else:
                    quitar.discard(f["nombre"])
    fotos_nuevas = st.file_uploader("Agregar foto(s)", type=["png", "jpg", "jpeg"], accept_multiple_files=True,
                                    key=f"corr_fotos_{corr['contador']}")

    st.divider()
    st.markdown("#### 📝 Observaciones")
    observaciones = st.text_area("Observaciones", key="corr_observaciones", height=100, label_visibility="collapsed")
    campos["corr_observaciones"] = observaciones

    st.divider()
    st.markdown("#### 👷 Control de Asistencia")
    st.caption(AYUDA_ASISTENCIA_OBLIGATORIO)
    render_asistencia_section()

    st.divider()
    g1, g2 = st.columns(2)
    with g1:
        if st.button("💾 Guardar cambios", key="btn_guardar_correccion", type="primary", width="stretch"):
            with st.spinner("Guardando cambios..."):
                resultado = guardar_correccion_reporte(grupo_via, fecha_reporte, ubicacion, observaciones,
                                                       quitar, fotos_nuevas)
            if resultado["ok"]:
                terminar_correccion()
                st.session_state.mis_reportes_mensaje = resultado["msg"]
                st.session_state.selected_reporte = reporte_id
                st.session_state.page = "Mis Reportes"
                st.rerun()
            else:
                st.error(resultado["msg"])
    with g2:
        if st.button("Cancelar", key="btn_cancelar_correccion", width="stretch"):
            terminar_correccion()
            st.session_state.page = "Mis Reportes"
            st.rerun()

def terreno_mis_avisos():
    app_header("Mis Avisos", back_page="Inicio")
    perfil_bar()
    df = st.session_state.avisos
    mios = df[df["CreadoPor"] == st.session_state.usuario].sort_values("FechaHora", ascending=False)
    if mios.empty:
        st.info("Aún no has creado avisos.")
        return
    estado_kind = {"Nuevo": "info", "En validación": "info", "Observado": "warn",
                   "Validado": "ok", "OT creada": "ok", "Cerrado": "muted", "Rechazado": "bad"}
    for _, row in mios.iterrows():
        colA, colB = st.columns([5, 1])
        with colA:
            render_aviso_row(row)
        with colB:
            badge(row["Estado"], estado_kind.get(row["Estado"], "info"))
        adjunto = str(row.get("Adjunto") or "").strip()
        if adjunto and adjunto.lower() != "nan":
            with st.expander("📎 Ver adjunto"):
                mostrar_adjunto_aviso(row)
        if row["Estado"] == "Observado":
            obs = row["ObsSacyr"] or row["ObsADI"] or row["ObsEFE"] or row.get("ObsSubcontrato", "")
            if obs:
                st.warning(f"Observación: {obs}")
        if row["Estado"] == "Rechazado":
            motivo = row["ObsSacyr"] or row["ObsADI"] or row["ObsEFE"] or row.get("ObsSubcontrato", "")
            if motivo:
                st.caption(f"⛔ Motivo: {motivo}")
        # Seguimiento de la OT de la incidencia: en qué va y, al cerrarse, qué se hizo.
        for _, ot_r in st.session_state.ots[st.session_state.ots["AvisoID"] == row["AvisoID"]].iterrows():
            if ot_r["EstadoOT"] == "Cerrada":
                st.caption(f"🔧 {ot_r['OTID']} cerrada el {ot_r.get('FechaCierre', '')}")
            else:
                pendiente = ultimo_pendiente_ot(ot_r["OTID"])
                st.caption(f"🔧 {ot_r['OTID']} · {ot_r['EstadoOT']}" + (f" · ⏳ {pendiente}" if pendiente else ""))
        if row["Estado"] == "Cerrado" and isinstance(row.get("ObsCierre"), str) and row["ObsCierre"].strip():
            st.caption(f"🔒 {row['ObsCierre']}")

def flujo_terreno():
    page = st.session_state.page
    if st.session_state.get("corr") and page != "Corregir Reporte":
        terminar_correccion()  # salió de la corrección sin guardar (atrás, menú inferior...)
    if page == "Inicio":
        terreno_inicio()
    elif page == "Crear Incidencia":
        page_crear_aviso(title="Crear Incidencia")
    elif page == "Generar Reporte":
        page_generar_reporte()
    elif page == "Reporte Guardado":
        page_reporte_guardado()
    elif page == "Mis Avisos":
        terreno_mis_avisos()
    elif page == "Mis Reportes":
        terreno_mis_reportes()
    elif page == "Control Durmientes":
        page_control_durmientes_terreno()
    elif page == "Detalle Reporte":
        terreno_detalle_reporte()
    elif page == "Corregir Reporte":
        page_corregir_reporte()
    else:
        st.session_state.page = "Inicio"
        st.rerun()
    render_pie_desarrollador()
    bottom_nav([("Inicio", "🏠"), ("Crear Incidencia", "➕"), ("Generar Reporte", "📝"), ("Mis Avisos", "📋")])

# =========================================================
# FLUJO: VALIDADORES (Sacyr / ADI (ITO) / EFE)
# =========================================================
def validador_inicio():
    app_header("Inicio", right_icon="💬")
    perfil_bar()
    dfA = avisos_visibles(st.session_state.perfil, st.session_state.avisos)
    pend = int(dfA[~dfA["Estado"].isin(["OT creada", "Cerrado", "Rechazado"])].shape[0]) if not dfA.empty else 0
    ots_prog = int((st.session_state.ots["EstadoOT"] != "Cerrada").sum()) if not st.session_state.ots.empty else 0

    st.markdown("### Bienvenido")
    st.button("➕  Crear Aviso", key="btn_crear_aviso", on_click=_ir_a, args=("Crear Aviso",))
    n_por_aprobar = len(avisos_por_aprobar(st.session_state.perfil, dfA)) if not dfA.empty else 0
    etiqueta_backlog = f"ℹ️  Backlog de Avisos\n{pend} Pendientes" + (f" · 🔔 {n_por_aprobar} por aprobar" if n_por_aprobar else "")
    st.button(etiqueta_backlog, key="btn_backlog_avisos", on_click=_ir_a, args=("Backlog",))
    st.button(f"🔧  Backlog de OTs\n{ots_prog} Programadas", key="btn_backlog_ots", on_click=_ir_a, args=("OTs",))
    st.button("📅  Planificación (Plan vs Ejecutado)", key="btn_planificacion", on_click=_ir_a, args=("Planificación",))
    st.button("🛤️  Durmientes (Norma NS-01-01-00)", key="btn_durmientes", on_click=_ir_a, args=("Durmientes",))
    st.button("🗂️  Control de Colleras (administración)", key="btn_control_colleras", on_click=_ir_a, args=("Control Colleras",))
    if st.button("📊  Reportes (Demo)", key="btn_reportes"):
        st.info("Próximamente: dashboard de KPIs.")

    st.markdown("##### Descargar histórico")
    # Todo el histórico o un mes (para el Estado de Pago). El mes sale de la Fecha de cada
    # reporte, así que incluye también los reportes ya guardados. Se genera a pedido.
    try:
        opciones_periodo = ["Todo el histórico"] + meses_con_reportes()
    except Exception:
        opciones_periodo = ["Todo el histórico"]
    periodo = st.selectbox("Período", opciones_periodo, key="respaldo_periodo",
                           format_func=lambda p: p if p == "Todo el histórico" else nombre_mes(p))
    anio_mes = (None, None) if periodo == "Todo el histórico" else (int(periodo[:4]), int(periodo[5:7]))
    if st.button("📦  Preparar descarga", key="btn_preparar_respaldo"):
        with st.spinner("Leyendo el histórico desde Google Sheets..."):
            st.session_state.respaldo = {
                "periodo": periodo, **preparar_paquete_respaldo(*anio_mes), "generado": now_str(),
                "archivos": (nombre_archivo_respaldo("xlsx", *anio_mes), nombre_archivo_respaldo("pdf", *anio_mes),
                             nombre_archivo_respaldo("zip", *anio_mes, prefijo="fotos")),
            }
    respaldo = st.session_state.get("respaldo")
    if respaldo and respaldo["periodo"] == periodo:
        st.caption(f"{'Histórico completo' if periodo == 'Todo el histórico' else nombre_mes(periodo)} "
                   f"preparado el {respaldo['generado']}.")
        mostrar_botones_respaldo(respaldo, "backup")

    if st.session_state.perfil == "Sacyr":  # herramientas de recuperación: solo Sacyr (no ADI, EFE ni Subcontrato)
        render_avanzado_sacyr()

    st.markdown("<div style='text-align:center;opacity:.5;padding-top:10px;'>sacyr</div>", unsafe_allow_html=True)

def render_avanzado_sacyr():
    with st.expander("⚙️ Avanzado"):
        st.caption(
            "Si un Reporte Diario aparece en el respaldo pero no en el Backlog de Avisos, "
            "es porque el Aviso quedó atrapado antes de que Avisos también quedara guardado "
            "en Google Sheets. Este botón recrea los avisos que falten (quedan como 'Nuevo', "
            "listos para validar; el estado de aprobación anterior no es recuperable)."
        )
        if st.button("🔄 Recuperar avisos faltantes desde Reportes Diarios", key="btn_reconciliar_avisos"):
            n = reconciliar_avisos_faltantes()
            if n:
                st.success(f"Se recrearon {n} aviso(s) que faltaban ✅")
            else:
                st.info("No hay avisos faltantes por recuperar.")
            st.rerun()

        st.divider()
        st.caption(
            "Las fotos de reportes guardados antes del respaldo en Google Sheets existen solo "
            "en el disco del servidor (se pierden si Streamlit Cloud reinicia). Este botón sube "
            "a Sheets las que todavía estén en el disco."
        )
        if st.button("🖼️ Respaldar fotos locales en Google Sheets", key="btn_subir_fotos_locales"):
            with st.spinner("Subiendo fotos..."):
                n = subir_fotos_locales_faltantes()
            if n:
                st.success(f"Se respaldaron {n} foto(s) ✅")
            else:
                st.info("No hay fotos locales pendientes de respaldar (o Google Sheets no está configurado).")

        st.divider()
        render_firmar_aprobaciones_genericas()

def render_firmar_aprobaciones_genericas():
    """Las aprobaciones quedan firmadas con el `nombre` de la cuenta en Secrets. Mientras la
    cuenta de SACYR se llamaba «Sacyr», los PDF decían «Sacyr» en vez de la persona que
    aprobó. Esto reemplaza esa firma genérica por el nombre actual de la cuenta."""
    usuario = str(st.session_state.usuario).strip()
    df = st.session_state.avisos
    genericas = df["AprobadoSacyr"].apply(_a_bool) & (df["RespValSacyr"].astype(str).str.strip().str.lower() == "sacyr")
    n = int(genericas.sum())
    if usuario.lower() == "sacyr":
        st.caption("Las aprobaciones se firman con el nombre de esta cuenta («Sacyr»). Para que en los PDF salga "
                   "el nombre de la persona que aprueba, cambia `nombre` de la cuenta sacyr en Secrets.")
        return
    if not n:
        return
    st.caption(f"{n} aprobación(es) de SACYR quedaron firmadas como «Sacyr» (antes de que la cuenta tuviera "
               f"el nombre de la persona). Este botón las firma como **{usuario}**: queda así en los PDF y Excel.")
    if st.button(f"✍️ Firmar {n} aprobación(es) como {usuario}", key="btn_firmar_aprob_genericas"):
        st.session_state.avisos.loc[genericas, "RespValSacyr"] = usuario
        try:
            save_all_avisos()
        except ErrorGuardadoSheets:
            st.error("No se pudo guardar en Google Sheets. Intenta de nuevo.")
            return
        st.success(f"Listo: {n} aprobación(es) firmadas como {usuario} ✅")

def validar_aviso(aviso_id: str, accion: str, obs: str = "", guardar: bool = True) -> str:
    """Aprueba, observa o rechaza un aviso con el perfil actual (se usa desde el Backlog).
    Devuelve el mensaje para mostrar. Lanza ErrorGuardadoSheets si no se pudo guardar.
    guardar=False deja el cambio en memoria: en lote, quien llama guarda una sola vez."""
    role = st.session_state.perfil
    df = st.session_state.avisos
    mascara = df["AvisoID"] == aviso_id
    row = df[mascara].iloc[0].to_dict()
    if not can_validate(role, row):  # p.ej. otro usuario ya lo validó mientras tanto
        return f"⚠️ El aviso {aviso_id} ya no está esperando tu validación."
    rol_final = row.get("RolFinal") or "EFE"
    col_aprob, col_obs, col_fecha, col_resp = final_cols(rol_final)
    columnas = {"Sacyr": ("AprobadoSacyr", "ObsSacyr", "FechaValSacyr", "RespValSacyr"),
                "ADI (ITO)": ("AprobadoADI", "ObsADI", "FechaValADI", "RespValADI")}.get(role, (col_aprob, col_obs, col_fecha, col_resp))
    if accion == "aprobar":
        st.session_state.avisos.loc[mascara, list(columnas)] = [True, obs, now_str(), st.session_state.usuario]
        move_to_next_level(aviso_id, role)
        mensaje = f"✅ {aviso_id} aprobado."
    elif accion == "observar":
        st.session_state.avisos.loc[mascara, ["Estado", "ValidacionNivel", columnas[1]]] = ["Observado", "Sacyr", obs]
        mensaje = f"🟨 {aviso_id} observado: vuelve a Sacyr."
    else:
        st.session_state.avisos.loc[mascara, ["Estado", columnas[1]]] = ["Rechazado", obs]
        mensaje = f"⛔ {aviso_id} rechazado."
    if guardar:
        save_all_avisos()
    return mensaje

def acciones_validacion_backlog(aviso_id: str):
    """Botones de validación en la fila del Backlog (sin entrar al aviso). Observar y
    rechazar piden un comentario: es lo que el jefe de grupo ve como motivo."""
    with st.container(key=f"accav_{aviso_id}"):
        c1, c2 = st.columns(2)
        with c1:
            if st.button("✅ Aprobar", key=f"apr_{aviso_id}", width="stretch"):
                st.session_state.backlog_mensaje = validar_aviso(aviso_id, "aprobar")
                st.rerun()
        with c2:
            with st.popover("🟨 Observar / ⛔ Rechazar", width="stretch"):
                comentario = st.text_area("Comentario (obligatorio)", key=f"com_{aviso_id}", height=80,
                                          placeholder="Ej: falta la asistencia del día")
                o1, o2 = st.columns(2)
                for col, accion, etiqueta in ((o1, "observar", "🟨 Observar"), (o2, "rechazar", "⛔ Rechazar")):
                    with col:
                        if st.button(etiqueta, key=f"{accion}_{aviso_id}", width="stretch"):
                            if not comentario.strip():
                                st.error("Escribe el comentario.")
                            else:
                                st.session_state.backlog_mensaje = validar_aviso(aviso_id, accion, comentario.strip())
                                st.rerun()

def fecha_de_aviso(row, fechas_reporte: dict) -> str:
    """'AAAA-MM-DD' del aviso: la Fecha de su Reporte Diario, o la de creación si no tiene."""
    rid = str(row.get("ReporteID") or "")
    fecha = fechas_reporte[rid] if rid and rid in fechas_reporte else row.get("FechaHora")
    return str(_fecha_desde_serial(fecha) or "")[:10]

def _marcar_seleccion_backlog(ids: list, valor: bool):
    for i in ids:
        st.session_state[f"sel_{i}"] = valor

def panel_seleccion_backlog(df: pd.DataFrame, ids_por_aprobar: set, fechas_rep: dict, mes_sel: str):
    """Selección múltiple sobre lo que muestra el filtro actual: aprobar en lote y descargar
    (Excel, PDF y fotos) los Reportes Diarios de los avisos marcados."""
    if df is None or df.empty:
        return
    ids_visibles = df["AvisoID"].astype(str).tolist()
    elegidos = [i for i in ids_visibles if st.session_state.get(f"sel_{i}")]
    c1, c2 = st.columns(2)
    c1.button(f"☑ Seleccionar los {len(ids_visibles)} visibles", key="btn_sel_todos", width="stretch",
              on_click=_marcar_seleccion_backlog, args=(ids_visibles, True))
    c2.button("☐ Limpiar selección", key="btn_sel_ninguno", width="stretch",
              on_click=_marcar_seleccion_backlog, args=(ids_visibles, False))
    if not elegidos:
        st.caption("Marca los avisos con la casilla de su izquierda para aprobarlos o descargarlos en conjunto.")
        return
    aprobables = [i for i in elegidos if i in ids_por_aprobar]
    reportes = sorted({str(r) for r in df[df["AvisoID"].astype(str).isin(elegidos)]["ReporteID"].fillna("")
                       if str(r).strip()})
    st.info(f"{len(elegidos)} seleccionado(s) · {len(aprobables)} por aprobar por ti · {len(reportes)} con Reporte Diario")
    if aprobables:
        def _validar_lote(accion: str, comentario: str = ""):
            resultados = [validar_aviso(i, accion, comentario, guardar=False) for i in aprobables]
            save_all_avisos()  # una sola escritura a Sheets para todo el lote
            ok = sum(not r.startswith("⚠️") for r in resultados)
            _marcar_seleccion_backlog(aprobables, False)
            verbo = {"aprobar": "✅ aprobado(s)", "observar": "🟨 observado(s)", "rechazar": "⛔ rechazado(s)"}[accion]
            st.session_state.backlog_mensaje = f"{ok} aviso(s) {verbo}" + (
                f" · ⚠️ {len(resultados) - ok} ya no esperaban tu validación." if ok < len(resultados) else ".")
            st.rerun()

        a1, a2 = st.columns(2)
        with a1:
            with st.popover(f"✅ Aprobar seleccionados ({len(aprobables)})", width="stretch"):
                st.write(f"Se aprobarán {len(aprobables)} aviso(s) con tu perfil ({st.session_state.perfil}).")
                if st.button("Confirmar aprobación", key="btn_aprobar_lote", type="primary", width="stretch"):
                    _validar_lote("aprobar")
        with a2:
            with st.popover(f"🟨 Observar / ⛔ Rechazar ({len(aprobables)})", width="stretch"):
                comentario = st.text_area("Comentario para todos (obligatorio)", key="com_lote", height=80,
                                          placeholder="Ej: falta la asistencia del día")
                o1, o2 = st.columns(2)
                for col, accion, etiqueta in ((o1, "observar", "🟨 Observar"), (o2, "rechazar", "⛔ Rechazar")):
                    with col:
                        if st.button(etiqueta, key=f"btn_{accion}_lote", width="stretch"):
                            if not comentario.strip():
                                st.error("Escribe el comentario.")
                            else:
                                _validar_lote(accion, comentario.strip())
    if reportes:
        # Reportes de UN mismo día = Informe Diario (INF) con su código de control documental
        # como nombre de archivo; si son de varios días, nombre genérico de la selección.
        dias = {str(_fecha_desde_serial(fechas_rep.get(r)) or "")[:10] for r in reportes}
        codigo_inf = codigo_documento(dias.pop(), "INF") if len(dias) == 1 and "" not in dias else None
        etiqueta = codigo_inf or f"seleccion_{len(reportes)}_reportes"
        if codigo_inf:
            st.caption(f"📄 Informe diario: se descargará como **{codigo_inf}**")
        if st.button(f"📦 Preparar descarga de {len(reportes)} reporte(s)", key="btn_preparar_seleccion", width="stretch"):
            with st.spinner("Generando Excel, PDF y fotos..."):
                st.session_state.descarga_seleccion = {
                    "reportes": reportes, **preparar_paquete_respaldo(ids=reportes, codigo=codigo_inf),
                    "archivos": (f"{etiqueta}.xlsx", f"{etiqueta}.pdf",
                                 f"{etiqueta}_fotos.zip" if codigo_inf else f"fotos_{etiqueta}.zip"),
                }
        paquete = st.session_state.get("descarga_seleccion")
        if paquete and paquete["reportes"] == reportes:
            mostrar_botones_respaldo(paquete, "sel")
    else:
        st.caption("Los avisos marcados no tienen Reporte Diario asociado: no hay documentos que descargar.")

def validador_backlog():
    app_header("Backlog de Avisos", back_page="Inicio", right_icon="➕")
    perfil_bar()
    mensaje = st.session_state.pop("backlog_mensaje", None)
    if mensaje:
        (st.warning if mensaje.startswith("⚠️") else st.success)(mensaje)
    perfil = st.session_state.perfil
    df = avisos_visibles(perfil, st.session_state.avisos.copy())
    if perfil == "EFE":
        st.caption("Como EFE ves solo las incidencias: los avisos de Reportes Diarios los valida el Supervisor Subcontrato.")
    fechas_rep = fechas_de_reportes()  # una sola lectura para todos los avisos
    df = df.assign(_mes=[mes_de_aviso(f, fechas_rep) for f in df.to_dict("records")]) if not df.empty else df.assign(_mes=[])
    por_aprobar = avisos_por_aprobar(perfil, df)
    ids_por_aprobar = set(por_aprobar["AvisoID"].astype(str)) if not por_aprobar.empty else set()
    por_aprobar_mes = por_aprobar["_mes"].value_counts().to_dict() if not por_aprobar.empty else {}
    if not por_aprobar.empty:
        desglose = " · ".join(f"{nombre_mes(m)}: {n}" for m, n in sorted(por_aprobar_mes.items(), reverse=True))
        st.warning(f"🔔 Tienes **{len(por_aprobar)}** aviso(s) esperando tu aprobación — {desglose}")

    # Selector de mes: con muchos avisos, cargar solo un mes hace la pantalla legible y rápida.
    meses = sorted({m for m in df["_mes"] if m}, reverse=True) if not df.empty else []
    opciones = meses + ["Todos los meses"]
    total_mes = df["_mes"].value_counts().to_dict() if not df.empty else {}
    mes_sel = st.selectbox(
        "Mes", opciones, key="backlog_mes",
        format_func=lambda m: "Todos los meses" if m == "Todos los meses" else
        f"{nombre_mes(m)} · {total_mes.get(m, 0)} aviso(s)" + (f" · 🔔 {por_aprobar_mes[m]} por aprobar" if por_aprobar_mes.get(m) else ""),
    )
    if mes_sel != "Todos los meses":
        df = df[df["_mes"] == mes_sel]
        # Semana / día dentro del mes. La fecha es la del Reporte Diario (no la de creación del aviso).
        df = df.assign(_dia=[fecha_de_aviso(f, fechas_rep) for f in df.to_dict("records")]) if not df.empty else df.assign(_dia=[])
        vista = st.segmented_control("Ver", ["Todo el mes", "Por semana", "Por día"], default="Todo el mes",
                                     key="backlog_vista") or "Todo el mes"
        if vista == "Por semana":
            semanas = semanas_del_mes(int(mes_sel[:4]), int(mes_sel[5:7]))
            n_sem = [int(df["_dia"].between(a.isoformat(), b.isoformat()).sum()) for a, b in semanas]
            i_sem = st.selectbox("Semana", list(range(len(semanas))), key=f"backlog_semana_{mes_sel}",
                                 format_func=lambda i: f"Semana {i + 1} · {semanas[i][0]:%d/%m} al {semanas[i][1]:%d/%m} · {n_sem[i]} aviso(s)")
            df = df[df["_dia"].between(semanas[i_sem][0].isoformat(), semanas[i_sem][1].isoformat())]
        elif vista == "Por día":
            dias = sorted({d for d in df["_dia"] if d}, reverse=True)
            if dias:
                por_dia = df["_dia"].value_counts().to_dict()
                dia_sel = st.selectbox("Día", dias, key=f"backlog_dia_{mes_sel}",
                                       format_func=lambda d: f"{d[8:10]}/{d[5:7]}/{d[:4]} · {por_dia.get(d, 0)} aviso(s)")
                df = df[df["_dia"] == dia_sel]
    if st.toggle("Ver solo los que me tocan", key="backlog_solo_mios"):
        df = df[df["AvisoID"].astype(str).isin(ids_por_aprobar)]
    panel_seleccion_backlog(df, ids_por_aprobar, fechas_rep, mes_sel)
    if not _dentro_del_apk():
        st.caption("💡 Para abrir un aviso en otra pestaña: **ruedita del mouse** (o **Ctrl + clic**) sobre «Ver ›».")
    tab1, tab2, tab3 = st.tabs(["Pendientes", "OT Creada", "Cerrados"])

    def render_list(filtered_df):
        if filtered_df.empty:
            st.info("No hay registros para mostrar.")
            return
        meses_lista = sorted(filtered_df["_mes"].unique(), reverse=True)
        for i, mes in enumerate(meses_lista):
            del_mes = filtered_df[filtered_df["_mes"] == mes].sort_values("FechaHora", ascending=False)
            n_mios = int(del_mes["AvisoID"].astype(str).isin(ids_por_aprobar).sum())
            titulo = f"📅 {nombre_mes(mes)} · {len(del_mes)} aviso(s)" + (f" · 🔔 {n_mios} por aprobar" if n_mios else "")
            # Solo el mes más reciente abierto: abrir todos los meses con avisos por aprobar
            # dejaba la pantalla con cientos de avisos seguidos y no se notaba la agrupación.
            with st.expander(titulo, expanded=(i == 0)):
                for _, row in del_mes.iterrows():
                    colS, colA, colB = st.columns([0.6, 5, 1.3])
                    with colS:
                        st.checkbox("Seleccionar", key=f"sel_{row['AvisoID']}", label_visibility="collapsed")
                    with colA:
                        render_aviso_row(row)
                    with colB:
                        badge(row["Prioridad"], priority_kind(row["Prioridad"]))
                        # Enlace real (no st.button): clic normal abre el aviso aquí mismo (lo
                        # atrapa el componente nav_historial, sin recargar); ruedita del mouse o
                        # Ctrl + clic lo abre en otra pestaña con ?aviso=..., como cualquier enlace.
                        aviso_id = html_escape(str(row["AvisoID"]))
                        st.markdown(
                            f"<a class='ver-link' href='?aviso={url_quote(str(row['AvisoID']))}' data-aviso='{aviso_id}' "
                            f"target='_self' title='Ruedita del mouse o Ctrl + clic: abrir en otra pestaña'>Ver ›</a>",
                            unsafe_allow_html=True)
                    if str(row["AvisoID"]) in ids_por_aprobar:
                        acciones_validacion_backlog(str(row["AvisoID"]))

    with tab1:
        render_list(df[~df["Estado"].isin(["OT creada", "Cerrado", "Rechazado"])])
    with tab2:
        render_list(df[df["Estado"] == "OT creada"])
    with tab3:
        render_list(df[df["Estado"].isin(["Cerrado", "Rechazado"])])

def validador_detalle():
    app_header("Detalle Aviso / Crear OT", back_page="Backlog", right_icon="⋮")
    perfil_bar()
    aviso_id = st.session_state.selected_aviso
    if not aviso_id:
        st.info("Selecciona un aviso desde el Backlog primero.")
        return

    df = st.session_state.avisos
    filas_aviso = df[df["AvisoID"] == aviso_id]
    if filas_aviso.empty:  # p.ej. se llegó con el botón Atrás a un aviso que ya no está en la lista
        st.info(f"No se encontró el aviso {aviso_id}. Vuelve al Backlog y elígelo de nuevo.")
        return
    row = filas_aviso.iloc[0].to_dict()

    tiene_reporte = bool(row.get("ReporteID"))
    if tiene_reporte:
        tab_detalle, tab_reporte = st.tabs(["📋 Detalle del Aviso", "👁️ Ver Reporte Diario"])
    else:
        tab_detalle = st.container()
        tab_reporte = None

    with tab_detalle:
        estado_kind = {"Nuevo": "bad", "En validación": "info", "Observado": "warn",
                       "Validado": "ok", "OT creada": "ok", "Cerrado": "muted", "Rechazado": "bad"}
        c1, c2 = st.columns([3, 2])
        with c1:
            badge(row["Estado"], estado_kind.get(row["Estado"], "info"))
        with c2:
            st.markdown(f"<div style='text-align:right;color:#888;font-size:13px;'>ID: {row['AvisoID']}</div>", unsafe_allow_html=True)

        st.write("")
        st.markdown(
            f"""
            **Detectado:** {row['CreadoPor']} ({row['RolCreador']})
            **Activo:** {row['Activo']}
            **Ubicación:** {row['Ubicacion']}
            **Prioridad:** {row['Prioridad']}
            **Tipificación:** {row['Tipificacion']}
            """
        )
        mostrar_adjunto_aviso(row)
        if tiene_reporte:
            st.caption(f"🔗 Vinculado al Reporte Diario {row['ReporteID']} · ver pestaña 'Ver Reporte Diario'")
        st.caption(f"📄 {row['AvisoID']} · {row['FechaHora']} &nbsp; 🕐 {elapsed_str(row['FechaHora'])}")

        st.divider()

        rol_final = row.get("RolFinal") or "EFE"
        col_aprob, col_obs_name, col_fecha, col_resp = final_cols(rol_final)

        st.markdown(f"## Validación (Sacyr / ADI / {rol_final})")
        c1, c2, c3 = st.columns(3)
        with c1:
            badge("Sacyr", "ok" if row["AprobadoSacyr"] else "muted")
            st.caption(" · ".join(x for x in (row["FechaValSacyr"], row["RespValSacyr"]) if isinstance(x, str) and x) or "—")
        with c2:
            badge("ADI (ITO)", "ok" if row["AprobadoADI"] else "muted")
            st.caption(" · ".join(x for x in (row["FechaValADI"], row["RespValADI"]) if isinstance(x, str) and x) or "—")
        with c3:
            badge(rol_final, "ok" if row[col_aprob] else "muted")
            st.caption(" · ".join(x for x in (row[col_fecha], row[col_resp]) if isinstance(x, str) and x) or "—")

        st.write("")
        role = st.session_state.perfil
        # El detalle es solo para revisar: aprobar, observar y rechazar se hacen desde el Backlog.
        if can_validate(role, row):
            st.info("🔔 Te toca validar este aviso. Revísalo aquí y apruébalo, obsérvalo o recházalo desde el **Backlog**.")
            st.button("↩ Volver al Backlog para validar", key="btn_volver_backlog_validar", on_click=_ir_a, args=("Backlog",))

        st.divider()
        st.markdown("## Crear OT")
        df = st.session_state.avisos
        row = df[df["AvisoID"] == aviso_id].iloc[0].to_dict()

        if row["OT_Creada"]:
            ots_aviso = st.session_state.ots[st.session_state.ots["AvisoID"] == aviso_id]
            if ots_aviso.empty:
                st.info("Este aviso ya tiene una OT asociada. Ve a Backlog de OTs.")
            for _, ot_r in ots_aviso.iterrows():
                c1, c2 = st.columns([3, 2])
                with c1:
                    st.markdown(f"**{ot_r['OTID']}** · Responsable: {ot_r['Responsable']}")
                with c2:
                    badge(ot_r["EstadoOT"], ESTADO_KIND_OT.get(ot_r["EstadoOT"], "info"))
                with st.expander(f"📜 Bitácora de {ot_r['OTID']}", expanded=True):
                    mostrar_bitacora_ot(ot_r["OTID"], f"bitav_{ot_r['OTID']}")
            st.button("🔧 Ir a Backlog de OTs", key="btn_ir_ots", on_click=_ir_a, args=("OTs",))
        elif row["Estado"] != "Validado":
            st.info(f"⚠️ Para crear OT, el Aviso debe estar **Validado** (Sacyr → ADI → {rol_final}).")
        else:
            with st.form("form_ot"):
                responsable = st.selectbox("Responsable", RESPONSABLES_OT)
                fecha_prog_d = st.date_input("Fecha Programada (día)", ahora().date())
                fecha_prog_t = st.time_input("Hora Programada", ahora().time().replace(second=0, microsecond=0))
                submitted_ot = st.form_submit_button("Iniciar OT", key="btn_iniciar_ot")
            if submitted_ot:
                fecha_prog = datetime.combine(fecha_prog_d, fecha_prog_t)
                ot_id = next_ot_id()
                new_ot = {"OTID": ot_id, "AvisoID": row["AvisoID"], "Activo": row["Activo"],
                          "Responsable": responsable, "FechaProgramada": fecha_prog.strftime("%Y-%m-%d %H:%M"),
                          "EstadoOT": "Programada", "FechaCierre": "", "CerradoPor": ""}
                registrar_en_bitacora(new_ot, "Creada", "Programada",
                                      que_paso=f"Aviso {row['AvisoID']}: {row['Descripcion']} ({row['Prioridad']}, {row['Tipificacion']})",
                                      pendiente=f"Ejecutar el trabajo · responsable {responsable} · programada {fecha_prog:%d-%m-%Y %H:%M}")
                st.session_state.ots = pd.concat([st.session_state.ots, pd.DataFrame([new_ot])], ignore_index=True)
                st.session_state.avisos.loc[df["AvisoID"] == row["AvisoID"], "OT_Creada"] = True
                st.session_state.avisos.loc[df["AvisoID"] == row["AvisoID"], "Estado"] = "OT creada"
                save_all_avisos()
                save_all_ots()
                st.success(f"OT {ot_id} creada ✅")
                st.session_state.page = "OTs"
                st.rerun()

        # Cierre del aviso: si tiene OT, se cierra solo al cerrar la OT (con su bitácora). Sin OT
        # (p.ej. el aviso de un Reporte Diario ya validado), lo cierra el cliente con un comentario.
        if row["Estado"] == "Cerrado" and row.get("ObsCierre"):
            st.caption(f"🔒 Cerrado {row.get('FechaCierre', '')} por {row.get('CerradoPor', '')}: {row['ObsCierre']}")
        elif row["Estado"] == "Validado" and not row["OT_Creada"] and role in ROLES_CIERRAN_OT:
            st.write("")
            with st.expander("🔒 Cerrar aviso sin OT"):
                motivo = st.text_area("¿Por qué se cierra sin OT? *", key=f"motivo_cierre_{aviso_id}", height=70,
                                      placeholder="Ej: reporte diario revisado y conforme, no requiere trabajos")
                if st.button("✅ Cerrar Aviso", key="btn_cerrar"):
                    if not motivo.strip():
                        st.error("Escribe el motivo del cierre.")
                    else:
                        mascara = st.session_state.avisos["AvisoID"] == aviso_id
                        st.session_state.avisos.loc[mascara, ["Estado", "ObsCierre", "FechaCierre", "CerradoPor"]] = [
                            "Cerrado", motivo.strip(), now_str(), st.session_state.usuario]
                        save_all_avisos()
                        st.rerun()

    if tab_reporte is not None:
        with tab_reporte:
            st.caption("Solo lectura — esto es exactamente lo que ingresó Personal de Terreno.")
            mostrar_detalle_reporte_diario(row["ReporteID"])

# -------------------------
# Bitácora de OTs
# -------------------------
ESTADO_KIND_OT = {"Programada": "info", "En ejecución": "warn", "Cerrada": "muted"}
ICONO_ACCION_OT = {"Creada": "🆕", "Inicio de ejecución": "▶️", "Avance": "📝", "Cierre": "✅"}

def historial_ot(ot_id: str) -> pd.DataFrame:
    df = _leer_hoja_df("OTHistorial")
    if df.empty:
        return pd.DataFrame(columns=OT_HISTORIAL_COLUMNS)
    df = df[df["OTID"].astype(str) == str(ot_id)].copy()
    df["_orden"] = range(len(df))
    return df.sort_values(["FechaHora", "_orden"]).drop(columns="_orden")

def _guardar_fotos_evidencia(carpeta_id: str, prefijo: str, archivos) -> list:
    """Guarda fotos de evidencia (comprimidas, igual que las del Reporte Diario) en el disco y
    las respalda en Google Sheets (FotosData) para que sobrevivan a un reinicio."""
    guardadas = []
    if not archivos:
        return guardadas
    carpeta = os.path.join(FOTOS_DIR, carpeta_id)
    os.makedirs(carpeta, exist_ok=True)
    marca = ahora().strftime("%Y%m%d%H%M%S")
    for i, archivo in enumerate(archivos, start=1):
        nombre = f"{prefijo}_{marca}_{i:02d}.jpg"
        ruta = os.path.join(carpeta, nombre)
        try:
            img = ImageOps.exif_transpose(PILImage.open(archivo)).convert("RGB")
            img.thumbnail((FOTO_MAX_LADO, FOTO_MAX_LADO))
            img.save(ruta, format="JPEG", quality=FOTO_CALIDAD, optimize=True)
        except Exception:
            with open(ruta, "wb") as f:
                f.write(archivo.getbuffer())
        guardadas.append((nombre, ruta))
    _respaldar_fotos_sheets(carpeta_id, guardadas)
    return guardadas

def registrar_en_bitacora(ot: dict, accion: str, estado_ot: str, que_paso: str = "", que_se_hizo: str = "",
                          pendiente: str = "", fotos=None) -> bool:
    """Agrega un registro a la bitácora de la OT (nunca se sobrescribe ni se borra)."""
    nombres = [n for n, _ in _guardar_fotos_evidencia(str(ot["OTID"]), accion.split()[0].lower(), fotos)]
    fila = [ot["OTID"], ot["AvisoID"], now_str(), st.session_state.usuario, st.session_state.perfil, accion,
            estado_ot, que_paso.strip(), que_se_hizo.strip(), pendiente.strip(), ", ".join(nombres)]
    return guardar_bloques({"OTHistorial": [fila]})

def mostrar_bitacora_ot(ot_id: str, clave: str):
    """Línea de tiempo de la OT: qué pasó, qué se hizo, qué queda pendiente, con fotos."""
    df = historial_ot(ot_id)
    if df.empty:
        st.caption("Sin registros en la bitácora todavía.")
        return
    for _, h in df.iterrows():
        icono = ICONO_ACCION_OT.get(str(h["Accion"]), "•")
        st.markdown(f"{icono} **{h['Accion']}** · {h['FechaHora']} · {h['Usuario']} ({h['Perfil']}) · estado: {h['EstadoOT']}")
        for etiqueta, campo in (("Qué pasó", "QuePaso"), ("Qué se hizo", "QueSeHizo"), ("Pendiente", "Pendiente")):
            valor = h.get(campo)
            if isinstance(valor, str) and valor.strip():
                st.markdown(f"&nbsp;&nbsp;&nbsp;&nbsp;*{etiqueta}:* {valor}")
        fotos = [n.strip() for n in str(h.get("Fotos") or "").split(",") if n.strip()]
        if fotos:
            _restaurar_fotos_desde_sheets([(ot_id, n) for n in fotos])
            cols = st.columns(min(len(fotos), 3))
            for i, n in enumerate(fotos):
                ruta = _ubicar_foto(ot_id, n)
                with cols[i % len(cols)]:
                    if ruta:
                        st.image(ruta, width="stretch")
                    else:
                        st.caption(f"(foto no disponible: {n})")

def ultimo_pendiente_ot(ot_id: str) -> str:
    """Lo pendiente según el último avance/cierre. El pendiente de la creación («Ejecutar el
    trabajo…») solo vale mientras la OT no haya tenido otro movimiento."""
    df = historial_ot(ot_id)
    for i, (_, h) in enumerate(reversed(list(df.iterrows()))):
        valor = h.get("Pendiente")
        if isinstance(valor, str) and valor.strip():
            if h.get("Accion") == "Creada" and i > 0:
                return ""
            return valor.strip()
    return ""

def _form_bitacora_ot(ot: dict, tipo: str):
    """Formulario de Avance o Cierre. En el cierre, las tres preguntas son obligatorias:
    deja evidencia de qué pasó, qué se hizo y qué queda, para decidir y mantener mañana."""
    ot_id = ot["OTID"]
    cierre = tipo == "cierre"
    with st.form(f"form_{tipo}_{ot_id}", clear_on_submit=True):
        st.markdown(f"**{'✅ Cerrar' if cierre else '📝 Registrar avance de'} {ot_id}**")
        que_paso = st.text_area("¿Qué pasó? (diagnóstico / causa encontrada)" + (" *" if cierre else ""), height=70,
                                placeholder="Ej: riel con fisura transversal por fatiga en junta")
        que_se_hizo = st.text_area("¿Qué se hizo?" + " *", height=70,
                                   placeholder="Ej: se reemplazó 1 tramo de riel de 12 m y 4 eclisas")
        pendiente = st.text_area("¿Qué queda pendiente?" + (" *" if cierre else ""), height=60,
                                 placeholder="Ej: revisar nivelación en 30 días · o «Nada pendiente»")
        fotos = st.file_uploader("Fotos de evidencia (opcional)", type=["png", "jpg", "jpeg"], accept_multiple_files=True)
        c1, c2 = st.columns(2)
        with c1:
            enviar = st.form_submit_button("💾 Guardar cierre" if cierre else "💾 Guardar avance", width="stretch")
        with c2:
            cancelar = st.form_submit_button("Cancelar", width="stretch")
    if cancelar:
        st.session_state.ot_form = None
        st.rerun()
    if not enviar:
        return
    faltan = [n for n, v in (("qué se hizo", que_se_hizo),) if not v.strip()]
    if cierre:
        faltan = [n for n, v in (("qué pasó", que_paso), ("qué se hizo", que_se_hizo), ("qué queda pendiente", pendiente)) if not v.strip()]
    if faltan:
        st.error(f"Falta completar: {', '.join(faltan)}.")
        return
    nuevo_estado = "Cerrada" if cierre else ot["EstadoOT"]
    if not registrar_en_bitacora(ot, "Cierre" if cierre else "Avance", nuevo_estado, que_paso, que_se_hizo, pendiente, fotos):
        st.error("No se pudo guardar en Google Sheets (sin conexión). Intenta de nuevo.")
        return
    if cierre:
        mascara_ot = st.session_state.ots["OTID"] == ot_id
        st.session_state.ots.loc[mascara_ot, ["EstadoOT", "FechaCierre", "CerradoPor"]] = ["Cerrada", now_str(), st.session_state.usuario]
        save_all_ots()
        # Al cerrar la OT se cierra su aviso, con el resumen del cierre como observación.
        mascara_av = st.session_state.avisos["AvisoID"] == ot["AvisoID"]
        st.session_state.avisos.loc[mascara_av, ["Estado", "ObsCierre", "FechaCierre", "CerradoPor"]] = [
            "Cerrado", f"OT {ot_id} cerrada. Qué se hizo: {que_se_hizo.strip()} · Pendiente: {pendiente.strip()}",
            now_str(), st.session_state.usuario]
        save_all_avisos()
    st.session_state.ot_form = None
    st.session_state.ot_mensaje = f"{ot_id}: {'OT cerrada y aviso cerrado' if cierre else 'avance registrado'} ✅"
    st.rerun()

def tarjeta_ot(r: dict):
    ot_id = r["OTID"]
    perfil = st.session_state.perfil
    with st.container(border=True):
        c1, c2 = st.columns([3, 2])
        with c1:
            st.markdown(f"**{ot_id}** · {r['Activo']}")
        with c2:
            badge(r["EstadoOT"], ESTADO_KIND_OT.get(r["EstadoOT"], "info"))
        st.caption(f"Aviso {r['AvisoID']} · Responsable: {r['Responsable']} · Programada: {r['FechaProgramada']}"
                   + (f" · Cerrada {r['FechaCierre']} por {r['CerradoPor']}" if r["EstadoOT"] == "Cerrada" and r.get("FechaCierre") else ""))
        pendiente = ultimo_pendiente_ot(ot_id)
        if pendiente and r["EstadoOT"] != "Cerrada":
            st.caption(f"⏳ Pendiente: {pendiente}")

        if st.session_state.get("ot_form") and st.session_state.ot_form[0] == ot_id:
            _form_bitacora_ot(r, st.session_state.ot_form[1])
        elif r["EstadoOT"] != "Cerrada":
            b1, b2, b3 = st.container(key=f"otbtns_{ot_id}").columns(3)
            with b1:
                if r["EstadoOT"] == "Programada":
                    if st.button("▶ Iniciar", key=f"exec_{ot_id}", width="stretch"):
                        if not registrar_en_bitacora(r, "Inicio de ejecución", "En ejecución"):
                            # Sin registro en la bitácora no se cambia el estado (antes se ignoraba en silencio).
                            raise ErrorGuardadoSheets(f"No se pudo registrar el inicio de {ot_id} en la bitácora.")
                        st.session_state.ots.loc[st.session_state.ots["OTID"] == ot_id, "EstadoOT"] = "En ejecución"
                        save_all_ots()
                        st.rerun()
                else:
                    if st.button("📝 Avance", key=f"avance_{ot_id}", width="stretch"):
                        st.session_state.ot_form = (ot_id, "avance")
                        st.rerun()
            with b2:
                if st.button("✅ Cerrar", key=f"close_{ot_id}", width="stretch", disabled=perfil not in ROLES_CIERRAN_OT,
                             help=None if perfil in ROLES_CIERRAN_OT else "La OT la cierra el cliente (Sacyr, ADI o EFE)."):
                    st.session_state.ot_form = (ot_id, "cierre")
                    st.rerun()
            with b3:
                st.button("🧾 Aviso", key=f"seeav_{ot_id}", width="stretch", on_click=_ir_a, args=("Detalle",), kwargs={"selected_aviso": r["AvisoID"]})
        else:
            st.button("🧾 Ver aviso", key=f"seeav_{ot_id}", on_click=_ir_a, args=("Detalle",), kwargs={"selected_aviso": r["AvisoID"]})
        with st.expander(f"📜 Bitácora de {ot_id}"):
            mostrar_bitacora_ot(ot_id, f"bit_{ot_id}")

def validador_ots():
    app_header("Backlog de OTs", back_page="Inicio", right_icon="📊")
    perfil_bar()
    mensaje = st.session_state.pop("ot_mensaje", None)
    if mensaje:
        st.success(mensaje)
    df = st.session_state.ots.copy()
    if df.empty:
        st.info("Aún no hay OTs. Crea una desde un Aviso validado.")
        return
    abiertas = df[df["EstadoOT"] != "Cerrada"]
    cerradas = df[df["EstadoOT"] == "Cerrada"]
    tab1, tab2 = st.tabs([f"Abiertas ({len(abiertas)})", f"Cerradas ({len(cerradas)})"])
    with tab1:
        if abiertas.empty:
            st.info("No hay OTs abiertas.")
        for _, r in abiertas.iloc[::-1].iterrows():
            tarjeta_ot(r.to_dict())
    with tab2:
        if cerradas.empty:
            st.info("Aún no hay OTs cerradas.")
        for _, r in cerradas.iloc[::-1].iterrows():
            tarjeta_ot(r.to_dict())

def page_planificacion():
    app_header("Planificación", back_page="Inicio")
    perfil_bar()

    with st.expander("📤 Cargar planificación completa desde CSV (reemplaza TODO lo guardado)"):
        st.caption(
            "El archivo debe tener las columnas Actividad, Unidad, Anio, Mes, CantidadPlanificada "
            "(una fila por actividad y mes). Esto reemplaza toda la hoja PlanMensual — todos los "
            "años y meses guardados hasta ahora — no solo el mes que se ve más abajo."
        )
        archivo_csv = st.file_uploader("Archivo CSV", type=["csv"], key="plan_csv_uploader")
        if archivo_csv is not None:
            try:
                df_csv = pd.read_csv(archivo_csv)
                columnas_esperadas = {"Actividad", "Unidad", "Anio", "Mes", "CantidadPlanificada"}
                faltantes = columnas_esperadas - set(df_csv.columns)
                if faltantes:
                    st.error(f"Faltan columnas en el archivo: {', '.join(sorted(faltantes))}")
                else:
                    st.dataframe(df_csv.head(10), hide_index=True, width="stretch")
                    st.caption(f"{len(df_csv)} filas detectadas.")
                    if st.button("⚠️ Reemplazar toda la planificación con este archivo", key="btn_cargar_plan_csv"):
                        filas_csv = [
                            [r["Actividad"], r["Unidad"], int(r["Anio"]), int(r["Mes"]),
                             float(str(r["CantidadPlanificada"]).replace(",", "."))]
                            for _, r in df_csv.iterrows()
                        ]
                        guardar_plan_mensual(filas_csv)
                        st.success(f"Planificación cargada: {len(filas_csv)} filas ✅")
                        st.rerun()
            except Exception as e:
                st.error(f"No se pudo leer el archivo: {e}")

    hoy = ahora()
    c1, c2 = st.columns(2)
    with c1:
        anio = st.selectbox("Año", [2025, 2026, 2027], index=1, key="plan_anio")
    with c2:
        mes = st.selectbox(
            "Mes", list(range(1, 13)), index=hoy.month - 1,
            format_func=lambda m: MESES_ES[m - 1], key="plan_mes",
        )

    df_plan = _leer_hoja_df("PlanMensual")
    plan_mes_df = pd.DataFrame(columns=REPORTES_SHEETS["PlanMensual"])
    if not df_plan.empty:
        plan_mes_df = df_plan[
            (df_plan["Anio"].astype(str) == str(anio)) & (df_plan["Mes"].astype(str) == str(mes))
        ]
    plan_actual = dict(zip(plan_mes_df["Actividad"], plan_mes_df["CantidadPlanificada"].apply(_num)))
    unidad_actual = dict(zip(plan_mes_df["Actividad"], plan_mes_df["Unidad"]))

    st.markdown(f"#### Meta planificada — {MESES_ES[mes - 1]} {anio}")
    st.caption("Edita la cantidad planificada de cada actividad para este mes y guarda. Estos valores los define Sacyr según la programación real (no vienen precargados).")

    filas_editor = [
        {
            "Actividad": act,
            "Unidad": unidad_actual.get(act) or UNIDADES_TRABAJO[0],
            "Planificado": float(plan_actual.get(act, 0.0)),
        }
        for act in ACTIVIDADES_TRABAJO
    ]
    df_editado = st.data_editor(
        pd.DataFrame(filas_editor),
        hide_index=True, width="stretch", key=f"plan_editor_{anio}_{mes}",
        column_config={
            "Actividad": st.column_config.TextColumn(disabled=True),
            "Unidad": st.column_config.SelectboxColumn(options=UNIDADES_TRABAJO),
            "Planificado": st.column_config.NumberColumn(min_value=0.0, step=0.001, format="%.3f"),
        },
    )

    if st.button("💾 Guardar planificación del mes", key="btn_guardar_plan", width="stretch"):
        filas_mes = [
            [row["Actividad"], row["Unidad"], anio, mes, row["Planificado"]]
            for _, row in df_editado.iterrows()
        ]
        otras_filas = []
        if not df_plan.empty:
            resto = df_plan[~((df_plan["Anio"].astype(str) == str(anio)) & (df_plan["Mes"].astype(str) == str(mes)))]
            otras_filas = resto.values.tolist()
        guardar_plan_mensual(otras_filas + filas_mes)
        st.success("Planificación guardada ✅")
        st.rerun()

    st.divider()
    st.markdown("#### Plan vs Ejecutado")
    st.caption("«Ejecutado» se calcula automáticamente sumando lo registrado en los Reportes Diarios del período.")
    vista = st.segmented_control(
        "Período", ["Semanal", "Mensual", "Anual (Sep–Ago)"], default="Mensual", key="plan_vista",
    ) or "Mensual"

    if vista == "Semanal":
        semanas = semanas_del_mes(anio, mes)
        hoy_d = hoy.date()
        idx_hoy = next((i for i, (a, b) in enumerate(semanas) if a <= hoy_d <= b), 0)
        idx = st.selectbox(
            "Semana", list(range(len(semanas))), index=idx_hoy, key=f"plan_semana_{anio}_{mes}",
            format_func=lambda i: f"Semana {i + 1} · {semanas[i][0]:%d/%m} al {semanas[i][1]:%d/%m}",
        )
        desde, hasta = semanas[idx]
        st.caption(
            f"Planificado de la semana = plan de {MESES_ES[mes - 1]} prorrateado por día "
            f"({(hasta - desde).days + 1} de {calendar.monthrange(anio, mes)[1]} días)."
        )
        df_comp = tabla_plan_vs_ejecutado(plan_por_rango(df_plan, desde, hasta), ejecutado_por_rango(desde, hasta), unidad_actual)
        st.dataframe(df_comp, hide_index=True, width="stretch")

        st.markdown(f"##### Ejecutado por semana — {MESES_ES[mes - 1]} {anio}")
        st.caption("Cada celda: ejecutado / planificado de esa semana.")
        pivote = {"Actividad": []}
        datos_semanas = [(plan_por_rango(df_plan, a, b), ejecutado_por_rango(a, b)) for a, b in semanas]
        actividades = [a for a in df_comp["Actividad"]
                       if any(p.get(a, 0) or e.get(a, 0) for p, e in datos_semanas)]
        pivote["Actividad"] = actividades
        for i, (a, b) in enumerate(semanas):
            p, e = datos_semanas[i]
            pivote[f"S{i + 1} ({a:%d}–{b:%d})"] = [f"{e.get(act, 0.0):.2f} / {p.get(act, 0.0):.2f}" for act in actividades]
        if actividades:
            st.dataframe(pd.DataFrame(pivote), hide_index=True, width="stretch")
        else:
            st.caption("Sin planificación ni ejecución registradas en este mes.")

    elif vista == "Mensual":
        ejecutado = ejecutado_por_actividad(anio, mes)
        meta_anual = meta_anual_por_actividad(df_plan, anio, mes)
        df_comp = tabla_plan_vs_ejecutado(plan_actual, ejecutado, unidad_actual, extra={"Meta Anual": meta_anual})
        st.dataframe(df_comp, hide_index=True, width="stretch")

    else:
        ciclo = _ciclo_anual(anio, mes)
        desde = date(ciclo[0][0], 9, 1)
        hasta = date(ciclo[-1][0], 8, 31)
        corte = min(max(hoy.date(), desde), hasta)
        st.caption(
            f"Ciclo {desde:%m/%Y} – {hasta:%m/%Y}. «Planificado a la fecha» = plan acumulado hasta el "
            f"{corte:%d/%m/%Y}; el Avance % compara lo ejecutado contra eso. «% de la Meta» = ejecutado / meta anual."
        )
        meta_anual = plan_por_rango(df_plan, desde, hasta)
        ejecutado = ejecutado_por_rango(desde, corte)
        unidades_ciclo = {}
        if not df_plan.empty:
            unidades_ciclo = dict(zip(df_plan["Actividad"], df_plan["Unidad"]))
        df_comp = tabla_plan_vs_ejecutado(plan_por_rango(df_plan, desde, corte), ejecutado,
                                          unidades_ciclo, extra={"Meta Anual": meta_anual})
        df_comp = df_comp.rename(columns={"Planificado": "Planificado a la fecha"})
        df_comp["% de la Meta"] = [
            round(e / m * 100, 1) if m > 0 else 0.0 for e, m in zip(df_comp["Ejecutado"], df_comp["Meta Anual"])
        ]
        st.dataframe(df_comp, hide_index=True, width="stretch")
        df_comp = df_comp.rename(columns={"Planificado a la fecha": "Planificado"})

    tablas_excel = {f"Plan vs Ejecutado {vista}"[:31]: df_comp}
    if vista == "Semanal" and actividades:
        tablas_excel["Por semana"] = pd.DataFrame(pivote)
    periodo_txt = {"Semanal": f"{anio}-{mes:02d}_semana{idx + 1}" if vista == "Semanal" else "",
                   "Mensual": f"{anio}-{mes:02d}"}.get(vista, f"ciclo_{anio}")
    boton_excel_tablas("📊 Descargar Excel (Plan vs Ejecutado)", tablas_excel,
                       f"Plan_vs_Ejecutado_{vista.split()[0]}_{periodo_txt}.xlsx", "btn_excel_plan_vs_ejecutado")

    grafico = grafico_avance(df_comp)
    if grafico is not None:
        st.markdown("##### Avance por actividad")
        st.altair_chart(grafico, width="stretch")

def page_dashboard_durmientes():
    app_header("Control de Durmientes", back_page="Inicio")
    perfil_bar()
    st.caption("Cumplimiento de la Norma NS-01-01-00: mínimo 10 durmientes efectivos por collera y racha máxima de 'Malo' consecutivos (2 en curva, 3 en recta).")

    resumen = resumen_global_durmientes()
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Colleras registradas", resumen["total"])
    c2.metric("Cumplen", resumen["cumplen"])
    c3.metric("No cumplen", resumen["no_cumplen"])
    c4.metric("% cumplimiento", f"{resumen['pct_cumplimiento']:.0f}%")
    st.caption("% cumplimiento sobre colleras evaluables (Cumple + No Cumple). 'No cumplen' incluye 'No Cumple (racha)'.")
    d1, d2, d3, d4, d5 = st.columns(5)
    d1.metric("Buenos", resumen["total_buenos"])
    d2.metric("Malos", resumen["total_malos"])
    d3.metric("Nuevos", resumen["total_nuevos"])
    d4.metric("Reempl.", resumen["total_reempl"])
    d5.metric("% renov.", f"{resumen['pct_renov_global']:.1f}%")

    st.divider()
    st.markdown("#### Distribución de colleras")
    df_torta = pd.DataFrame({
        "Estado": ["Cumple", "No Cumple", "Sin datos suficientes"],
        "Colleras": [resumen["cumplen"], resumen["no_cumplen"], resumen["sin_datos"]],
    })
    grafico_torta = alt.Chart(df_torta).mark_arc(innerRadius=60).encode(
        theta=alt.Theta("Colleras:Q"),
        color=alt.Color("Estado:N", scale=alt.Scale(
            domain=["Cumple", "No Cumple", "Sin datos suficientes"],
            range=["#2FA84F", "#DC3545", "#B0B5BB"],
        ), legend=alt.Legend(title=None)),
        tooltip=["Estado:N", "Colleras:Q"],
    ).properties(height=260)
    st.altair_chart(grafico_torta, width="stretch")

    st.divider()
    st.button("🗂️ Ver / editar colleras por PK", key="btn_ir_control_colleras", width="stretch", on_click=_ir_a, args=("Control Colleras",))

    st.divider()
    st.markdown("#### Mapa de condición por PK")
    st.caption("Toca un PK para ir directo a sus colleras en Control de Colleras.")
    color = {"Bueno": "#2FA84F", "Regular": "#E0A458", "Malo": "#DC3545", "Sin Datos": "#B0B5BB"}
    filas = resumen_por_pk()
    css_mapa_pk = "".join(
        f".st-key-mapa_pk_{f['PK']} button {{ background:{color[f['Estado KM']]} !important; "
        f"color:#fff !important; border:none !important; padding:4px 0 !important; "
        f"font-size:14px !important; font-weight:700 !important; }}\n"
        for f in filas
    )
    st.markdown(f"<style>{css_mapa_pk}</style>", unsafe_allow_html=True)
    st.markdown(
        "<div class='mapa-pk-leyenda'>" + "".join(
            f"<span style='--c:{c}'>{n}</span>" for n, c in color.items()) + "</div>",
        unsafe_allow_html=True,
    )
    with st.container(key="mapa_pk_grid"):
        cols = st.columns(len(filas))
    for col, f in zip(cols, filas):
        with col:
            st.button(str(f["PK"]), key=f"mapa_pk_{f['PK']}", help=f"PK {f['PK']} · {f['Estado KM']}", on_click=_ir_a, args=("Control Colleras",), kwargs={"control_col_pk": f["PK"]})

    st.divider()
    st.markdown("#### Detalle por PK")
    st.dataframe(pd.DataFrame(filas), hide_index=True, width="stretch")
    boton_excel_tablas("📊 Descargar Excel (Distribución por PK)", {
        "Detalle por PK": pd.DataFrame(filas),
        "Distribución": df_torta.rename(columns={"Colleras": "N° Colleras"}),
    }, f"Distribucion_colleras_{ahora():%Y-%m-%d}.xlsx", "btn_excel_distribucion_colleras")

def page_control_colleras():
    """Pantalla de administración: edita el estado de durmientes de cualquier collera
    directamente (sin pasar por un Reporte Diario). Separada a propósito del flujo de
    terreno -- el Reporte Diario sigue registrando una collera puntual, ligada a su
    ReporteID, para mantener esa trazabilidad. Los cambios de acá quedan en el mismo
    historial (durmientes_estado), solo que con un 'ReporteID' de ajuste manual."""
    app_header("Control de Colleras", back_page="Durmientes")
    perfil_bar()
    st.caption("Edición directa del estado de durmientes por collera. Los cambios quedan en el historial igual que los reportados en terreno.")

    df_colleras = cargar_todas_colleras()
    if df_colleras.empty:
        st.info("El catálogo de colleras está vacío.")
        return
    pks_disponibles = sorted(int(p) for p in df_colleras["PK"].unique())
    pk_default = st.session_state.get("control_col_pk", pks_disponibles[0])
    if pk_default not in pks_disponibles:
        pk_default = pks_disponibles[0]
    if "control_col_pk" not in st.session_state:
        st.session_state.control_col_pk = pk_default
    pk_sel = st.selectbox("PK", pks_disponibles, key="control_col_pk")

    colleras_pk = df_colleras[df_colleras["PK"] == pk_sel].sort_values("Collera")
    df_vigente = _estado_vigente(st.session_state.durmientes_estado)

    opciones_estado = ["", "Bueno", "Malo", "Nuevo", "Reemplazado"]
    filas_editor = []
    for _, c in colleras_pk.iterrows():
        collera_id = c["ColleraID"]
        estados = {}
        if not df_vigente.empty:
            filas_c = df_vigente[df_vigente["ColleraID"] == collera_id]
            estados = {int(r["Posicion"]): r["Estado"] for _, r in filas_c.iterrows()}
        fila = {"Collera": collera_id, "N°": int(c["Collera"]), "Ubicación": c["Ubicacion"]}
        for pos in range(1, 24):
            fila[f"D{pos}"] = estados.get(pos, "")
        filas_editor.append(fila)

    column_config = {
        "Collera": st.column_config.TextColumn(disabled=True, width="small"),
        "N°": st.column_config.NumberColumn(disabled=True, width="small"),
        "Ubicación": st.column_config.TextColumn(disabled=True, width="small"),
    }
    for pos in range(1, 24):
        column_config[f"D{pos}"] = st.column_config.SelectboxColumn(options=opciones_estado, width="small")

    st.caption(f"{len(filas_editor)} colleras en el PK {pk_sel}. Deja en blanco lo no inspeccionado.")
    df_editado = st.data_editor(
        pd.DataFrame(filas_editor), hide_index=True, width="stretch",
        key=f"control_colleras_editor_{pk_sel}", column_config=column_config,
    )

    if st.button("💾 Guardar cambios de este PK", key="btn_guardar_control_colleras", width="stretch"):
        fecha_str = ahora().strftime("%Y-%m-%d")
        reporte_ajuste = f"AJUSTE-MANUAL-{st.session_state.usuario}"
        secuencias = {
            fila["Collera"]: [v if isinstance(v, str) and v else None for v in (fila.get(f"D{p}") for p in range(1, 24))]
            for _, fila in df_editado.iterrows()
        }
        filas_nuevas = filas_cambios_durmientes(reporte_ajuste, fecha_str, secuencias)
        if not filas_nuevas:
            st.info("No hay cambios nuevos que guardar.")
        elif guardar_bloques({"DurmientesEstado": filas_nuevas}):
            persistir_cambios_durmientes_local(filas_nuevas)
            st.success(f"{len(filas_nuevas)} cambio(s) guardado(s) ✅")
            st.rerun()
        else:
            st.error("No se pudo guardar en Google Sheets. Tus cambios siguen en la tabla: intenta de nuevo.")

    st.divider()
    st.markdown("#### Resumen del PK")
    st.caption("Mismas columnas que la hoja 'Control Durmientes' del Excel.")
    estados = _estados_por_collera(_estado_vigente(st.session_state.durmientes_estado))
    filas_resumen = []
    for _, c in colleras_pk.iterrows():
        ev = evaluar_collera(c["ColleraID"], c["Ubicacion"], estados_por_collera=estados)
        filas_resumen.append({
            "Collera": c["ColleraID"], "Ubicación": c["Ubicacion"],
            "TOTAL REGISTRADO": ev["total_registrado"], "N° BUENOS": ev["n_buenos"], "N° MALOS": ev["n_malos"],
            "N° NUEVOS": ev["n_nuevos"], "N° REEMPL.": ev["n_reempl"], "EFECTIVOS (B+N+R)": ev["efectivos"],
            "% RENOV. (N+R)": round(ev["pct_renovacion"] * 100, 1),
            "MÍN. EFECTIVOS": ev["min_efectivos"], "RACHA CONSEC.": ev["racha_consec"],
            "Racha máx. Malo": ev["racha_max"], "ESTADO GENERAL": ev["estado_general"],
        })
    st.dataframe(pd.DataFrame(filas_resumen), hide_index=True, width="stretch")

def flujo_validador():
    page = st.session_state.page
    if page == "Inicio":
        validador_inicio()
    elif page == "Crear Aviso":
        page_crear_aviso()
    elif page == "Backlog":
        validador_backlog()
    elif page == "Detalle":
        validador_detalle()
    elif page == "OTs":
        validador_ots()
    elif page == "Planificación":
        page_planificacion()
    elif page == "Durmientes":
        page_dashboard_durmientes()
    elif page == "Control Colleras":
        page_control_colleras()
    else:
        st.session_state.page = "Inicio"
        st.rerun()
    render_pie_desarrollador()
    bottom_nav([("Inicio", "🏠"), ("Crear Aviso", "➕"), ("Backlog", "📋"), ("OTs", "🔧")])

# -------------------------
# Botón Atrás/Adelante del navegador
# -------------------------
_nav_historial = components.declare_component(
    "nav_historial", path=os.path.join(os.path.dirname(os.path.abspath(__file__)), "nav_historial"))

def sincronizar_historial_navegador():
    """Cada pantalla queda como una entrada del historial del navegador, así el botón
    Atrás/Adelante (o el gesto de volver del celular) lleva a la pantalla anterior en vez
    de salir de la app. El componente avisa la pantalla elegida con un valor {pagina, t};
    se lee desde session_state ANTES de dibujar nada, para que el componente reciba ya la
    pantalla nueva y no la vuelva a apilar en el historial."""
    valor = st.session_state.get("nav_historial")
    if isinstance(valor, dict) and valor.get("pagina") and valor.get("t") != st.session_state.get("nav_historial_t"):
        st.session_state.nav_historial_t = valor.get("t")
        st.session_state.page = valor["pagina"]
        if valor.get("aviso"):  # clic en un enlace «Ver ›» del Backlog
            st.session_state.selected_aviso = str(valor["aviso"])
    # Contenedor fijo al inicio (_caja_componentes): el componente conserva siempre la misma
    # posición y no se vuelve a crear en cada cambio de pantalla (si se recreara, perdería el historial).
    with _caja_componentes:
        try:
            _nav_historial(pagina=st.session_state.page, key="nav_historial", default=None)
        except Exception:
            pass  # sin el componente la app funciona igual, solo sin botón Atrás

sincronizar_historial_navegador()

# -------------------------
# Errores inesperados: en vez de la pantalla roja de Streamlit, un aviso claro y la
# opción de reintentar o volver al Inicio. Lo ya guardado en Google Sheets no se pierde, y
# los borradores quedan en el celular. (st.rerun/st.stop no son Exception: no se atrapan.)
# -------------------------
def mostrar_error_amigable(error: Exception):
    detalle = traceback.format_exc()
    print(f"[ERROR {now_str()}] página={st.session_state.get('page')} usuario={st.session_state.get('usuario')}\n{detalle}", flush=True)
    if isinstance(error, ErrorGuardadoSheets):
        # Distinto del caso general: acá el cambio NO quedó guardado y hay que repetirlo.
        st.error(
            "⛔ **El cambio NO quedó guardado.** No se pudo escribir en Google Sheets (sin conexión o "
            "Google no respondió). Repite la acción en un momento; si se repite, avisa al administrador."
        )
    elif isinstance(error, ErrorConexionSheets):
        st.error(
            "⚠️ No se pudo conectar con Google Sheets para mostrar esta pantalla. No se guardó ningún "
            "cambio desde aquí. Prueba reintentar en un momento."
        )
    else:
        st.error(
            "⚠️ Ocurrió un problema al mostrar esta pantalla. **Lo que ya estaba guardado no se perdió** "
            "y lo que tenías sin guardar sigue respaldado en este celular. Prueba reintentar o volver al Inicio; "
            "si se repite, avisa al administrador con el detalle de abajo."
        )
    c1, c2 = st.columns(2)
    with c1:
        if st.button("🔄 Reintentar", key="btn_error_reintentar", width="stretch"):
            st.rerun()
    with c2:
        st.button("🏠 Ir al Inicio", key="btn_error_inicio", width="stretch", on_click=_ir_a, args=("Inicio",))
    with st.expander("Detalle técnico (para el administrador)"):
        st.code(f"{type(error).__name__}: {error}\n\n{detalle}", language=None)

aviso_borradores = st.session_state.pop("aviso_borradores", None)
if aviso_borradores:
    st.toast(f"💾 {aviso_borradores}")

# -------------------------
# Enrutamiento por perfil
# -------------------------
try:
    if st.session_state.perfil == "Personal Terreno":
        flujo_terreno()
    else:
        flujo_validador()
except Exception as error:
    mostrar_error_amigable(error)

# Al FINAL de cada interacción (no al inicio): así la copia en el celular incluye lo que
# se acaba de escribir en esta misma interacción.
with _caja_componentes:
    sincronizar_almacen_local()
