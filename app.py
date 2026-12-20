from pathlib import Path
import base64
import io
import json
import re
import time

import pandas as pd
import streamlit as st
from google import genai
from google.genai import types
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageOps
from pydantic import BaseModel

from amarillo import (
    clave_columna,
    filtrar_amarillos,
    leer_packing_list,
    normalizar_ean,
)


BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)

MASTER_FILE = DATA_DIR / "master.csv"

PACKING_DIR = DATA_DIR / "packing"
PACKING_DIR.mkdir(exist_ok=True)

PACKING_FILES = {
    "Equipo 1": PACKING_DIR / "equipo_1.csv",
    "Equipo 2": PACKING_DIR / "equipo_2.csv",
    "Equipo 3": PACKING_DIR / "equipo_3.csv",
    "Equipo 4": PACKING_DIR / "equipo_4.csv",
}

MODELOS = [
    "gemini-3.8-flash",
    "gemini-3.7-flash",
    "gemini-3.5-flash",
    "gemini-3.5-flash-lite",
]

# ---------------------------------------------------------
# Logo de la empresa
# Guarda tu logo como: assets/logo.png  (junto a app.py)
# Tambien funciona logo.jpg, logo.jpeg o logo.webp
# ---------------------------------------------------------
ASSETS_DIR = BASE_DIR / "assets"
LOGO_MIME = {
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".jpeg": "image/jpeg",
    ".webp": "image/webp",
}


def buscar_logo():
    for carpeta in (ASSETS_DIR, BASE_DIR):
        for extension in LOGO_MIME:
            ruta = carpeta / f"logo{extension}"
            if ruta.exists():
                return ruta
    return None


@st.cache_data(show_spinner=False)
def logo_data_uri(firma):
    ruta = buscar_logo()
    if ruta is None:
        return ""
    contenido = base64.b64encode(ruta.read_bytes()).decode("ascii")
    return f"data:{LOGO_MIME[ruta.suffix.lower()]};base64,{contenido}"


def logo_html(emoji="📋"):
    ruta = buscar_logo()
    if ruta is None:
        return emoji
    uri = logo_data_uri(f"{ruta}-{ruta.stat().st_mtime}")
    return f'<img src="{uri}" alt="MegaOutlet">'


def logo_icono_pagina():
    ruta = buscar_logo()
    if ruta is None:
        return "📋"
    try:
        return Image.open(ruta)
    except Exception:
        return "📋"


import streamlit as st


def cargar_estilos():
    st.markdown(
        """
        <style>
        /* =========================================================
           Tokens
           ========================================================= */
        :root {
            --mo-navy: #0b1f3a;
            --mo-navy-2: #12305a;
            --mo-blue: #1d4ed8;
            --mo-blue-dark: #1e40af;
            --mo-amber: #f5a524;
            --mo-ink: #0f172a;
            --mo-text: #334155;
            --mo-muted: #5b6b82;
            --mo-line: #dde3ec;
            --mo-bg: #f4f6fa;
            --mo-surface: #ffffff;

            --mo-r-sm: 6px;
            --mo-r-md: 8px;
            --mo-r-lg: 12px;

            --mo-shadow-sm: 0 1px 2px rgba(15,23,42,.06);
            --mo-shadow-md: 0 4px 14px rgba(15,23,42,.07);
        }

        html, body, [class*="css"] {
            font-family: "Segoe UI", "Inter", -apple-system,
                BlinkMacSystemFont, Roboto, Arial, sans-serif;
            color: var(--mo-text);
        }

        .stApp {
            background: var(--mo-bg);
        }

        header[data-testid="stHeader"] {
            background: transparent;
        }

        #MainMenu, footer {
            visibility: hidden;
        }

        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 3rem;
            max-width: 1240px;
        }

        h1, h2, h3, h4 {
            color: var(--mo-ink);
            letter-spacing: -0.01em;
            font-weight: 650;
        }

        /* Foco visible para teclado */
        :focus-visible {
            outline: 2px solid var(--mo-blue);
            outline-offset: 2px;
        }

        /* =========================================================
           Barra lateral
           ========================================================= */
        section[data-testid="stSidebar"] {
            background: var(--mo-navy);
            border-right: 0;
        }

        section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"] {
            padding: 1.25rem 1rem 2rem;
        }

        section[data-testid="stSidebar"] p,
        section[data-testid="stSidebar"] span,
        section[data-testid="stSidebar"] label {
            color: #c3d0e2;
        }

        section[data-testid="stSidebar"] hr {
            border-color: rgba(255,255,255,.10);
        }

        section[data-testid="stSidebar"] .stButton > button {
            width: 100%;
            background: transparent;
            border: 1px solid rgba(255,255,255,.22);
            color: #e6edf7;
        }

        section[data-testid="stSidebar"] .stButton > button:hover {
            background: rgba(255,255,255,.08);
            border-color: rgba(255,255,255,.40);
            color: #ffffff;
        }

        /* =========================================================
           Botones
           ========================================================= */
        .stButton > button,
        .stDownloadButton > button,
        [data-testid="stFormSubmitButton"] > button {
            border-radius: var(--mo-r-md);
            font-weight: 600;
            min-height: 2.6rem;
            transition: background-color .15s ease, border-color .15s ease;
        }

        .stButton > button[kind="primary"],
        .stDownloadButton > button[kind="primary"],
        [data-testid="stFormSubmitButton"] > button[kind="primary"] {
            background: var(--mo-blue);
            border: 1px solid var(--mo-blue);
            color: #ffffff;
            box-shadow: var(--mo-shadow-sm);
        }

        .stButton > button[kind="primary"]:hover,
        .stDownloadButton > button[kind="primary"]:hover,
        [data-testid="stFormSubmitButton"] > button[kind="primary"]:hover {
            background: var(--mo-blue-dark);
            border-color: var(--mo-blue-dark);
            color: #ffffff;
        }

        .stButton > button[kind="secondary"],
        .stDownloadButton > button[kind="secondary"] {
            background: var(--mo-surface);
            border: 1px solid var(--mo-line);
            color: var(--mo-ink);
        }

        .stButton > button[kind="secondary"]:hover,
        .stDownloadButton > button[kind="secondary"]:hover {
            border-color: #94a3b8;
            background: #f8fafc;
            color: var(--mo-ink);
        }

        .stButton > button:disabled,
        .stDownloadButton > button:disabled {
            opacity: .5;
        }

        /* =========================================================
           Campos
           ========================================================= */
        .stTextInput [data-baseweb="input"],
        .stNumberInput [data-baseweb="input"],
        .stTextArea [data-baseweb="textarea"],
        .stSelectbox [data-baseweb="select"] > div {
            border-radius: var(--mo-r-md);
            border-color: var(--mo-line);
            background: var(--mo-surface);
        }

        .stTextInput [data-baseweb="input"]:focus-within,
        .stNumberInput [data-baseweb="input"]:focus-within,
        .stTextArea [data-baseweb="textarea"]:focus-within {
            border-color: var(--mo-blue);
            box-shadow: 0 0 0 3px rgba(29,78,216,.14);
        }

        .stTextInput label p,
        .stNumberInput label p,
        .stSelectbox label p,
        .stFileUploader label p {
            color: var(--mo-ink);
            font-weight: 600;
            font-size: .88rem;
        }

        /* =========================================================
           Carga de archivos
           ========================================================= */
        [data-testid="stFileUploaderDropzone"] {
            border: 1.5px dashed #aab7cb;
            border-radius: var(--mo-r-lg);
            background: var(--mo-surface);
            padding: 1.1rem;
            transition: border-color .15s ease, background-color .15s ease;
        }

        [data-testid="stFileUploaderDropzone"]:hover {
            border-color: var(--mo-blue);
            background: #f5f8ff;
        }

        /* =========================================================
           Métricas
           ========================================================= */
        [data-testid="stMetric"] {
            background: var(--mo-surface);
            border: 1px solid var(--mo-line);
            border-top: 3px solid var(--mo-navy);
            border-radius: var(--mo-r-md);
            padding: .9rem 1.1rem 1rem;
            box-shadow: var(--mo-shadow-sm);
        }

        [data-testid="stMetricLabel"] p {
            color: var(--mo-muted);
            font-weight: 600;
            font-size: .84rem;
        }

        [data-testid="stMetricValue"] {
            color: var(--mo-ink);
            font-weight: 700;
            font-variant-numeric: tabular-nums;
        }

        /* =========================================================
           Tablas
           ========================================================= */
        [data-testid="stDataFrame"] {
            border: 1px solid var(--mo-line);
            border-radius: var(--mo-r-md);
            overflow: hidden;
            background: var(--mo-surface);
            box-shadow: var(--mo-shadow-sm);
        }

        /* =========================================================
           Expander
           ========================================================= */
        [data-testid="stExpander"] {
            border: 1px solid var(--mo-line);
            border-radius: var(--mo-r-md);
            background: var(--mo-surface);
            overflow: hidden;
        }

        /* =========================================================
           Alertas
           ========================================================= */
        [data-testid="stAlert"] {
            border-radius: var(--mo-r-md);
            border: 1px solid var(--mo-line);
        }

        /* =========================================================
           Pestañas (subrayado, más sobrio)
           ========================================================= */
        .stTabs [data-baseweb="tab-list"] {
            gap: 4px;
            background: transparent;
            padding: 0;
            border-bottom: 1px solid var(--mo-line);
        }

        .stTabs [data-baseweb="tab"] {
            padding: 10px 16px;
            font-weight: 600;
            color: var(--mo-muted);
            border-radius: var(--mo-r-sm) var(--mo-r-sm) 0 0;
        }

        .stTabs [data-baseweb="tab"]:hover {
            color: var(--mo-ink);
            background: rgba(15,23,42,.04);
        }

        .stTabs [aria-selected="true"] {
            color: var(--mo-ink) !important;
        }

        .stTabs [data-baseweb="tab-highlight"] {
            background: var(--mo-amber);
            height: 3px;
        }

        .stTabs [data-baseweb="tab-border"] {
            display: none;
        }

        /* =========================================================
           Opciones (radio)
           ========================================================= */
        div[role="radiogroup"] {
            gap: 8px;
        }

        div[role="radiogroup"] label {
            background: var(--mo-surface);
            border: 1px solid var(--mo-line);
            border-radius: var(--mo-r-md);
            padding: 8px 14px;
            transition: border-color .15s ease;
        }

        div[role="radiogroup"] label:hover {
            border-color: #94a3b8;
        }

        /* =========================================================
           Progreso
           ========================================================= */
        [data-testid="stProgress"] > div > div > div {
            background: var(--mo-blue);
        }

        /* =========================================================
           Encabezado principal
           ========================================================= */
        .mo-hero {
            position: relative;
            background: var(--mo-navy);
            border-radius: var(--mo-r-lg);
            padding: 1.6rem 2rem 1.5rem;
            color: #ffffff;
            box-shadow: var(--mo-shadow-md);
            margin-bottom: 1.5rem;
            border-bottom: 4px solid var(--mo-amber);
        }

        .mo-hero h1 {
            margin: .6rem 0 .3rem;
            color: #ffffff;
            font-size: 1.9rem;
            font-weight: 700;
            letter-spacing: -0.02em;
        }

        .mo-hero p {
            margin: 0;
            color: #b9c8de;
            font-size: .95rem;
            max-width: 62ch;
        }

        .mo-hero-top {
            display: flex;
            align-items: center;
            justify-content: space-between;
            gap: 16px;
            flex-wrap: wrap;
        }

        .mo-hero-logo {
            background: #ffffff;
            border-radius: var(--mo-r-md);
            padding: 6px 12px;
            display: flex;
            align-items: center;
        }

        .mo-hero-logo:empty {
            display: none;
        }

        .mo-hero-logo img {
            height: 44px;
            width: auto;
            max-width: 190px;
            object-fit: contain;
        }

        .mo-hero-pills {
            display: flex;
            gap: 8px;
            flex-wrap: wrap;
        }

        .mo-pill {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            background: rgba(255,255,255,.08);
            border: 1px solid rgba(255,255,255,.16);
            color: #e6edf7;
            font-size: .78rem;
            font-weight: 600;
            padding: 4px 11px;
            border-radius: 999px;
        }

        .mo-pill-amber {
            background: rgba(245,165,36,.14);
            border-color: rgba(245,165,36,.50);
            color: #ffd88a;
        }

        /* =========================================================
           Encabezado de sección
           ========================================================= */
        .mo-section {
            display: flex;
            align-items: center;
            gap: 12px;
            margin: .4rem 0 .8rem;
        }

        .mo-section-icon {
            flex: 0 0 auto;
            width: 38px;
            height: 38px;
            display: grid;
            place-items: center;
            border-radius: var(--mo-r-md);
            background: #fff4dd;
            border: 1px solid #f6dfae;
            font-size: 19px;
        }

        .mo-section h3 {
            margin: 0;
            font-size: 1.08rem;
            font-weight: 650;
            color: var(--mo-ink);
        }

        .mo-section p {
            margin: 2px 0 0;
            font-size: .85rem;
            color: var(--mo-muted);
        }

        /* =========================================================
           Tarjetas
           ========================================================= */
        div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .mo-card-anchor) {
            background: var(--mo-surface);
            border: 1px solid var(--mo-line);
            border-radius: var(--mo-r-lg);
            padding: 1.25rem 1.4rem 1.4rem;
            box-shadow: var(--mo-shadow-sm);
        }

        /* =========================================================
           Marca y usuario en la barra lateral
           ========================================================= */
        .mo-brand {
            display: flex;
            align-items: center;
            gap: 12px;
            padding: 0 2px 16px;
            border-bottom: 1px solid rgba(255,255,255,.10);
            margin-bottom: 16px;
        }

        .mo-brand-logo {
            height: 46px;
            min-width: 46px;
            max-width: 130px;
            border-radius: var(--mo-r-md);
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 21px;
            background: #ffffff;
            padding: 4px 6px;
            overflow: hidden;
        }

        .mo-brand-logo img {
            height: 100%;
            width: auto;
            max-width: 100%;
            object-fit: contain;
        }

        .mo-brand h2 {
            margin: 0;
            color: #ffffff;
            font-size: 1rem;
            line-height: 1.25;
        }

        .mo-brand span {
            color: #9fb3cc;
            font-size: .78rem;
            font-weight: 500;
        }

        .mo-user {
            display: flex;
            align-items: center;
            gap: 10px;
            background: rgba(255,255,255,.05);
            border: 1px solid rgba(255,255,255,.09);
            border-radius: var(--mo-r-md);
            padding: 10px 12px;
            margin-bottom: 14px;
        }

        .mo-avatar {
            flex: 0 0 auto;
            width: 36px;
            height: 36px;
            border-radius: 50%;
            display: grid;
            place-items: center;
            background: #dbe6f7;
            color: var(--mo-navy);
            font-weight: 700;
            font-size: .92rem;
        }

        .mo-user-info {
            min-width: 0;
            display: flex;
            flex-direction: column;
        }

        .mo-user-info strong {
            color: #ffffff;
            font-size: .86rem;
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
        }

        .mo-user-info span {
            color: #9fb3cc;
            font-size: .76rem;
            font-weight: 500;
        }

        .mo-status {
            display: flex;
            align-items: center;
            gap: 8px;
            font-size: .82rem;
            color: #c3d0e2;
            padding: 4px 2px;
        }

        .mo-status-dot {
            width: 8px;
            height: 8px;
            border-radius: 50%;
        }

        /* =========================================================
           Inicio de sesión
           ========================================================= */
        div[data-testid="stAppViewContainer"]:has(.login-anchor) .block-container {
            padding-top: 8vh;
        }

        div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .login-anchor) {
            background: var(--mo-surface);
            border: 1px solid var(--mo-line);
            border-top: 4px solid var(--mo-navy);
            border-radius: var(--mo-r-lg);
            padding: 2rem 2.2rem 1.6rem;
            box-shadow: 0 18px 48px rgba(15,23,42,.12);
        }

        div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .login-anchor)
        [data-testid="stFormSubmitButton"] > button {
            width: 100%;
            padding: .65rem 1rem;
        }

        .login-header {
            text-align: center;
            margin-bottom: 1.3rem;
        }

        .login-logo {
            width: 100%;
            margin: 0 auto 14px;
            display: flex;
            justify-content: center;
            align-items: center;
            font-size: 44px;
        }

        .login-logo img {
            width: auto;
            height: auto;
            max-width: 230px;
            max-height: 96px;
            object-fit: contain;
        }

        .login-header h1 {
            margin: 0;
            font-size: 1.5rem;
            color: var(--mo-ink);
        }

        .login-header p {
            margin: 4px 0 0;
            color: var(--mo-muted);
            font-size: .88rem;
        }

        [data-testid="stForm"] {
            border: 0;
            padding: 0;
        }

        .login-foot {
            text-align: center;
            color: var(--mo-muted);
            font-size: .78rem;
            margin-top: 1rem;
        }

        /* =========================================================
           Teléfonos y pantallas pequeñas
           ========================================================= */
        @media (max-width: 700px) {
            .block-container {
                padding-left: 1rem;
                padding-right: 1rem;
            }

            .mo-hero {
                padding: 1.2rem 1.15rem 1.1rem;
            }

            .mo-hero h1 {
                font-size: 1.45rem;
            }

            /* Áreas táctiles cómodas para capturar en piso */
            .stButton > button,
            .stDownloadButton > button,
            [data-testid="stFormSubmitButton"] > button {
                min-height: 3rem;
            }

            div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .login-anchor) {
                padding: 1.6rem 1.3rem 1.3rem;
            }
        }

        /* =========================================================
           Correcciones de contraste (texto sobre fondo claro)
           ========================================================= */
        .stApp [data-testid="stExpander"] summary,
        .stApp [data-testid="stExpander"] summary p,
        .stApp [data-testid="stExpander"] summary span {
            color: var(--mo-ink) !important;
            font-weight: 600;
        }

        .stApp [data-testid="stExpander"] summary svg {
            color: var(--mo-muted) !important;
            fill: var(--mo-muted) !important;
        }

        .stApp [data-testid="stFileUploaderDropzoneInstructions"] span,
        .stApp [data-testid="stFileUploaderDropzoneInstructions"] small,
        .stApp [data-testid="stFileUploaderDropzone"] small {
            color: var(--mo-muted) !important;
        }

        /* Botón "Upload" del cargador: claro, como un botón secundario */
        .stApp [data-testid="stFileUploaderDropzone"] button {
            background: var(--mo-surface);
            border: 1px solid #aab7cb;
            color: var(--mo-ink) !important;
            border-radius: var(--mo-r-md);
            font-weight: 600;
        }

        .stApp [data-testid="stFileUploaderDropzone"] button:hover {
            background: #f1f5ff;
            border-color: var(--mo-blue);
            color: var(--mo-blue) !important;
        }

        /* Archivo ya cargado */
        .stApp [data-testid="stFileUploaderFile"] * {
            color: var(--mo-ink) !important;
        }

        /* Etiquetas, ayudas y textos de los campos */
        .stApp [data-testid="stWidgetLabel"] p,
        .stApp [data-testid="stCaptionContainer"] {
            color: var(--mo-text) !important;
        }

        .stApp input,
        .stApp textarea {
            color: #FFFFFF !important;
        }

        .stApp input::placeholder,
        .stApp textarea::placeholder {
            color: #8a97aa !important;
        }

        /* =========================================================
   Botones: compatibilidad con versiones nuevas de Streamlit
   ========================================================= */
.stApp button[data-testid="stBaseButton-primary"],
.stApp button[data-testid="stBaseButton-primaryFormSubmit"],
.stApp button[kind="primaryFormSubmit"] {
    background: var(--mo-blue);
    border: 1px solid var(--mo-blue);
    color: #ffffff;
    border-radius: var(--mo-r-md);
    min-height: 2.9rem;
    padding: .55rem 1.4rem;
    box-shadow: var(--mo-shadow-sm);
}

.stApp button[data-testid="stBaseButton-primary"] p,
.stApp button[data-testid="stBaseButton-primaryFormSubmit"] p,
.stApp button[kind="primaryFormSubmit"] p {
    color: #ffffff !important;
    -webkit-text-fill-color: #ffffff !important;
    font-size: 1.1rem !important;
    font-weight: 800 !important;
    letter-spacing: .01em;
}

        .stApp button[data-testid="stBaseButton-primary"]:hover,
        .stApp button[data-testid="stBaseButton-primaryFormSubmit"]:hover,
        .stApp button[kind="primaryFormSubmit"]:hover {
            background: var(--mo-blue-dark);
            border-color: var(--mo-blue-dark);
            color: #ffffff;
        }

        .stApp button[data-testid="stBaseButton-primary"] p,
        .stApp button[data-testid="stBaseButton-primaryFormSubmit"] p {
            color: #ffffff !important;
        }

        .stApp button[data-testid="stBaseButton-secondary"],
        .stApp button[data-testid="stBaseButton-secondaryFormSubmit"] {
            background: var(--mo-surface);
            border: 1px solid var(--mo-line);
            color: var(--mo-ink);
            border-radius: var(--mo-r-md);
            font-weight: 600;
        }

        /* =========================================================
           Campos de texto claros (evita el fondo oscuro del tema)
           ========================================================= */
        .stApp [data-baseweb="base-input"],
        .stApp [data-baseweb="input"],
        .stApp [data-baseweb="textarea"] {
            background: var(--mo-surface) !important;
        }

        .stApp [data-baseweb="base-input"] input,
        .stApp [data-baseweb="textarea"] textarea {
            background: transparent !important;
            color: var(--mo-ink) !important;
            -webkit-text-fill-color: var(--mo-ink);
        }

        .stApp [data-baseweb="input"] button svg {
            color: var(--mo-muted);
            fill: var(--mo-muted);
        }

        /* =========================================================
           Inicio de sesión (refinado)
           ========================================================= */
        div[data-testid="stAppViewContainer"]:has(.login-anchor) .block-container {
            padding-top: 10vh;
        }

        div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .login-anchor) {
            width: 100%;
            max-width: 440px;
            margin-left: auto;
            margin-right: auto;
            gap: .9rem;
        }

        /* Quita el espacio del ícono de enlace que descentra el título */
        .login-header [data-testid="stHeaderActionElements"],
        .mo-hero [data-testid="stHeaderActionElements"],
        .login-header h1 a,
        .mo-hero h1 a {
            display: none !important;
        }

        .login-header {
            text-align: center;
            padding-bottom: 1.2rem;
            margin-bottom: .6rem;
            border-bottom: 1px solid var(--mo-line);
        }

        .login-header h1 {
            padding: 0;
            text-align: center;
            font-size: 1.45rem;
            line-height: 1.25;
        }

        .login-header p {
            text-align: center;
            font-size: .9rem;
        }

        div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .login-anchor)
        [data-baseweb="input"] {
            min-height: 2.8rem;
        }

        div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .login-anchor)
        [data-testid="stFormSubmitButton"],
        div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .login-anchor)
        [data-testid="stFormSubmitButton"] > button {
            width: 100%;
        }

        div[data-testid="stVerticalBlock"]:has(> div[data-testid="stElementContainer"] .login-anchor)
        [data-testid="stFormSubmitButton"] > button {
            min-height: 2.9rem;
            margin-top: .4rem;
        }

        .login-foot {
            margin-top: 1.1rem;
            padding-top: 1rem;
            border-top: 1px solid var(--mo-line);
        }

        /* =========================================================
           Campos de texto: fondo claro en TODAS las capas
           ========================================================= */
        .stApp .stTextInput div,
        .stApp .stNumberInput div,
        .stApp .stTextArea div,
        .stApp [data-testid="stTextInputRootElement"],
        .stApp [data-testid="stTextInputRootElement"] > div,
        .stApp [data-testid="stNumberInputContainer"],
        .stApp [data-testid="stTextAreaRootElement"] {
            background-color: #ffffff !important;
        }

        .stApp .stTextInput input,
        .stApp .stNumberInput input,
        .stApp .stTextArea textarea {
            background-color: #ffffff !important;
            color: var(--mo-ink) !important;
            -webkit-text-fill-color: var(--mo-ink) !important;
            caret-color: var(--mo-ink);
        }

        .stApp .stTextInput input::placeholder,
        .stApp .stNumberInput input::placeholder,
        .stApp .stTextArea textarea::placeholder {
            color: #8a97aa !important;
            -webkit-text-fill-color: #8a97aa !important;
        }

        /* Borde único en el contenedor exterior */
        .stApp [data-testid="stTextInputRootElement"] {
            border: 1px solid var(--mo-line) !important;
            border-radius: var(--mo-r-md) !important;
            overflow: hidden;
        }

        .stApp [data-testid="stTextInputRootElement"]:focus-within {
            border-color: var(--mo-blue) !important;
            box-shadow: 0 0 0 3px rgba(29,78,216,.14);
        }

        /* Botón del ojo (mostrar contraseña) */
        .stApp .stTextInput button {
            background-color: #ffffff !important;
            border: 0 !important;
        }

        .stApp .stTextInput button svg {
            color: var(--mo-muted) !important;
            fill: var(--mo-muted) !important;
        }

        /* =========================================================
           Botón "Ingresar" a ancho completo
           ========================================================= */
        .stApp [data-testid="stForm"] [data-testid="stElementContainer"]:has([data-testid="stFormSubmitButton"]),
        .stApp [data-testid="stForm"] [data-testid="stFormSubmitButton"] {
            width: 100% !important;
        }

        .stApp [data-testid="stForm"] [data-testid="stFormSubmitButton"] > button {
            width: 100% !important;
        }

        /* =========================================================
           Esquema claro y listas desplegables
           ========================================================= */
        html {
            color-scheme: light;
        }

        .stApp .stSelectbox [data-baseweb="select"] > div {
            background-color: #ffffff !important;
            border: 1px solid var(--mo-line) !important;
            border-radius: var(--mo-r-md) !important;
            min-height: 2.6rem;
        }

        .stApp .stSelectbox [data-baseweb="select"] div,
        .stApp .stSelectbox [data-baseweb="select"] span,
        .stApp .stSelectbox [data-baseweb="select"] input {
            color: var(--mo-ink) !important;
            -webkit-text-fill-color: var(--mo-ink) !important;
        }

        .stApp .stSelectbox [data-baseweb="select"]:focus-within > div {
            border-color: var(--mo-blue) !important;
            box-shadow: 0 0 0 3px rgba(29,78,216,.14);
        }

        .stApp .stSelectbox [data-baseweb="select"] svg {
            color: var(--mo-muted) !important;
            fill: var(--mo-muted) !important;
        }

        /* Menú que se abre (se dibuja fuera de .stApp) */
        div[data-baseweb="popover"] [data-baseweb="menu"],
        div[data-baseweb="popover"] ul[role="listbox"] {
            background-color: #ffffff !important;
            border: 1px solid var(--mo-line);
            border-radius: var(--mo-r-md);
        }

        div[data-baseweb="popover"] li[role="option"] {
            background-color: #ffffff !important;
            color: var(--mo-ink) !important;
        }

        div[data-baseweb="popover"] li[role="option"] * {
            color: var(--mo-ink) !important;
        }

        div[data-baseweb="popover"] li[role="option"]:hover,
        div[data-baseweb="popover"] li[role="option"][aria-selected="true"] {
            background-color: #eaf0ff !important;
        }

        /* =========================================================
           Alertas con colores claros y texto legible
           ========================================================= */
        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]) {
            background: #ecfdf3;
            border-color: #b7e4c7;
        }
        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]) * {
            color: #14532d !important;
        }

        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentInfo"]) {
            background: #eff6ff;
            border-color: #bfd7fb;
        }
        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentInfo"]) * {
            color: #1e3a8a !important;
        }

        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]) {
            background: #fffbeb;
            border-color: #f6dfae;
        }
        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]) * {
            color: #78350f !important;
        }

        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentError"]) {
            background: #fef2f2;
            border-color: #f5c2c2;
        }
        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentError"]) * {
            color: #7f1d1d !important;
        }

        /* Leyendas y textos pequeños */
        .stApp [data-testid="stCaptionContainer"],
        .stApp [data-testid="stCaptionContainer"] * {
            color: var(--mo-muted) !important;
        }

        /* =========================================================
           Fondo claro en TODAS las capas internas (selectbox y alertas)
           ========================================================= */
        .stApp .stSelectbox [data-baseweb="select"],
        .stApp .stSelectbox [data-baseweb="select"] div {
            background-color: #ffffff !important;
        }

        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]),
        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]) * {
            background-color: #ecfdf3 !important;
        }

        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentInfo"]),
        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentInfo"]) * {
            background-color: #eff6ff !important;
        }

        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]),
        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]) * {
            background-color: #fffbeb !important;
        }

        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentError"]),
        .stApp [data-testid="stAlert"]:has([data-testid="stAlertContentError"]) * {
            background-color: #fef2f2 !important;
        }

        /* =========================================================
           Campos y listas: fondo claro por atributo (sin depender de clases)
           ========================================================= */
        div[data-baseweb="select"],
        div[data-baseweb="select"] *:not(svg):not(path),
        div[data-baseweb="input"],
        div[data-baseweb="input"] *:not(svg):not(path),
        div[data-baseweb="base-input"],
        div[data-baseweb="base-input"] *:not(svg):not(path),
        div[data-baseweb="textarea"],
        div[data-baseweb="textarea"] *:not(svg):not(path),
        div[data-baseweb="datepicker"] *:not(svg):not(path) {
            background-color: #ffffff !important;
            color: var(--mo-ink) !important;
            -webkit-text-fill-color: var(--mo-ink) !important;
        }

        div[data-baseweb="select"] svg,
        div[data-baseweb="input"] svg {
            fill: var(--mo-muted) !important;
            color: var(--mo-muted) !important;
        }

        /* Borde y esquinas en el contenedor de la lista */
        div[data-baseweb="select"] > div {
            border: 1px solid var(--mo-line) !important;
            border-radius: var(--mo-r-md) !important;
            min-height: 2.6rem;
        }

        div[data-baseweb="select"]:focus-within > div {
            border-color: var(--mo-blue) !important;
            box-shadow: 0 0 0 3px rgba(29,78,216,.14);
        }

        /* Etiquetas de selección múltiple */
        div[data-baseweb="select"] [data-baseweb="tag"],
        div[data-baseweb="select"] [data-baseweb="tag"] *:not(svg):not(path) {
            background-color: #e0e9ff !important;
            color: #1e3a8a !important;
            -webkit-text-fill-color: #1e3a8a !important;
        }

        /* =========================================================
           Texto oscuro en el área principal (opciones, párrafos, listas)
           ========================================================= */
        .stApp {
            color: var(--mo-ink);
        }

        /* Opciones tipo botón: "Fotos de la hoja" / "Excel diligenciado" */
        .stApp div[role="radiogroup"] label,
        .stApp div[role="radiogroup"] label *,
        .stApp [data-testid="stRadio"] label p,
        .stApp [data-testid="stRadio"] label span {
            color: var(--mo-ink) !important;
            -webkit-text-fill-color: var(--mo-ink) !important;
            font-weight: 600;
        }

        .stApp div[role="radiogroup"] label {
            background-color: var(--mo-surface) !important;
            border: 1px solid #aab7cb !important;
        }

        .stApp div[role="radiogroup"] label[data-selected="true"] {
            background-color: #eaf0ff !important;
            border-color: var(--mo-blue) !important;
        }

        /* Párrafos y listas del área principal (no toca encabezado, avisos ni métricas) */
        [data-testid="stMain"] [data-testid="stMarkdownContainer"]:not(:has(.mo-hero)) p:not([data-testid="stMetricLabel"] *):not([data-testid="stAlert"] *):not(.mo-section p),
        [data-testid="stMain"] [data-testid="stMarkdownContainer"]:not(:has(.mo-hero)) li:not([data-testid="stAlert"] *) {
            color: var(--mo-text) !important;
        }

        .stApp .mo-section p {
            color: var(--mo-muted) !important;
        }

        @media (prefers-reduced-motion: reduce) {
            * {
                transition: none !important;
            }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def encabezado_seccion(icono, titulo, subtitulo=""):
    subtitulo_html = (
        f"<p>{subtitulo}</p>" if subtitulo else ""
    )

    st.markdown(
        f"""
        <div class="mo-section">
            <div class="mo-section-icon">{icono}</div>
            <div>
                <h3>{titulo}</h3>
                {subtitulo_html}
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def iniciar_sesion():
    if st.session_state.get("usuario"):
        return True

    _, centro, _ = st.columns([1, 1.2, 1])

    with centro:
        with st.container():
            st.markdown(
                '<span class="login-anchor"></span>',
                unsafe_allow_html=True,
            )

            st.markdown(
                f"""
                <div class="login-logo">
                    {logo_html()}
                </div>
                """,
                unsafe_allow_html=True,
            )

            with st.form("login_form"):
                usuario = st.text_input(
                    "Usuario",
                    placeholder="Escribe tu usuario",
                )
                contraseña = st.text_input(
                    "Contraseña",
                    type="password",
                    placeholder="Escribe tu contraseña",
                )

                ingresar = st.form_submit_button(
                    "Ingresar",
                    type="primary",
                )

            if ingresar:
                try:
                    admin_user = st.secrets["ADMIN_USER"]
                    admin_password = st.secrets["ADMIN_PASSWORD"]
                    manager_user = st.secrets["MANAGER_USER"]
                    manager_password = st.secrets["MANAGER_PASSWORD"]
                except Exception:
                    st.error(
                        "Falta configurar .streamlit/secrets.toml "
                        "con los usuarios y contraseñas."
                    )
                    st.stop()

                if (
                    usuario == admin_user
                    and contraseña == admin_password
                ):
                    st.session_state["usuario"] = usuario
                    st.session_state["rol"] = "admin"
                    st.rerun()

                elif (
                    usuario == manager_user
                    and contraseña == manager_password
                ):
                    st.session_state["usuario"] = usuario
                    st.session_state["rol"] = "gerente"
                    st.rerun()

                else:
                    st.error(
                        "Usuario o contraseña incorrectos"
                    )

            st.markdown(
                '<div class="login-foot">'
                "🔒 Acceso restringido al personal autorizado"
                "</div>",
                unsafe_allow_html=True,
            )

    return False


def normalizar_columnas(df):
    df = df.copy()

    df.columns = (
        df.columns.astype(str)
        .str.replace("\ufeff", "", regex=False)
        .str.strip()
    )

    for columna in list(df.columns):
        nombre = str(columna).upper().replace(" ", "")

        if nombre == "EAN":
            df = df.rename(columns={columna: "EAN"})
            break

        if nombre == "EAN13":
            df = df.rename(columns={columna: "EAN13"})
            break

    return df


def leer_archivo(archivo):
    nombre = archivo.name.lower()

    if nombre.endswith(".csv"):
        df = pd.read_csv(
            archivo,
            encoding="utf-8-sig",
            dtype=str,
        )
        df = normalizar_columnas(df)
    else:
        crudo = pd.read_excel(
            archivo,
            header=None,
            dtype=str,
        )

        fila_encabezado = None

        for indice, fila in crudo.iterrows():
            valores = (
                fila.fillna("")
                .astype(str)
                .str.strip()
                .str.upper()
            )

            normalizados = valores.str.replace(
                " ",
                "",
                regex=False,
            )

            if normalizados.isin(["EAN", "EAN13"]).any():
                fila_encabezado = indice
                break

        if fila_encabezado is None:
            return pd.DataFrame()

        encabezados = (
            crudo.iloc[fila_encabezado]
            .fillna("")
            .astype(str)
            .str.strip()
        )

        df = crudo.iloc[fila_encabezado + 1:].copy()
        df.columns = encabezados

        df = df.loc[
            :,
            df.columns.astype(str).str.strip() != "",
        ]

        df = df.loc[
            :,
            ~df.columns.astype(str).str.startswith("Unnamed"),
        ]

        df = normalizar_columnas(
            df.reset_index(drop=True)
        )

    # Elimina filas sin EAN. Esto quita la segunda tabla
    # que empieza con "Producto" y los datos que están debajo.
    columna_ean = None

    if "EAN" in df.columns:
        columna_ean = "EAN"
    elif "EAN13" in df.columns:
        columna_ean = "EAN13"

    if columna_ean:
        df = df[
            df[columna_ean].notna()
            & (
                df[columna_ean]
                .astype(str)
                .str.strip()
                != ""
            )
        ].copy()

    return df.reset_index(drop=True)


def _clave_orden(texto):
    return [
        int(parte) if parte.isdigit() else parte.lower()
        for parte in re.split(r"(\d+)", str(texto))
    ]


def unir_unicos(valores):
    textos = []

    for valor in valores:
        if pd.isna(valor):
            continue

        texto = str(valor).strip()

        if texto and texto not in textos:
            textos.append(texto)

    return ", ".join(
        sorted(textos, key=_clave_orden)
    )


def primer_texto(valores):
    for valor in valores:
        if pd.isna(valor):
            continue

        texto = str(valor).strip()

        if texto:
            return texto

    return ""


def unir_notas(valores):
    notas = []

    for valor in valores:
        if pd.isna(valor):
            continue

        texto = str(valor).strip()

        if texto and texto not in notas:
            notas.append(texto)

    return " | ".join(notas)


def buscar_columna_descripcion(columnas):
    for nombre in [
        "DESCRIPCIÓN LARGA",
        "DESCRIPCION LARGA",
        "DESCRIPCIÓN",
        "DESCRIPCION",
    ]:
        if nombre in columnas:
            return nombre

    return None


def buscar_columna_embarque(columnas):
    for columna in columnas:
        clave = clave_columna(columna)

        if "EMBARQUE" in clave:
            return columna

    return None


def centrar_hoja(hoja):
    centrado = Alignment(
        horizontal="center",
        vertical="center",
        wrap_text=True,
    )

    for fila in hoja.iter_rows():
        for celda in fila:
            celda.alignment = centrado


def contar_amarillos(packing):
    if "Camion" not in packing.columns:
        return 0

    valores = (
        packing["Camion"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    return int((valores != "").sum())


def resumen_camiones(packing):
    if "Camion" not in packing.columns:
        return ""

    valores = (
        packing["Camion"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    valores = valores[valores != ""]

    if valores.empty:
        return ""

    conteo = valores.value_counts()

    return " · ".join(
        f"{camion}: {cantidad:,}"
        for camion, cantidad in conteo.items()
    )


def resumen_packing(packing):
    total = len(packing)
    amarillos = contar_amarillos(packing)
    camiones = 0

    if "Camion" in packing.columns:
        valores = (
            packing["Camion"]
            .fillna("")
            .astype(str)
            .str.strip()
        )

        camiones = int(
            valores[valores != ""].nunique()
        )

    return total, amarillos, camiones


def vista_previa_packing(packing, filas=5):
    columnas = [
        columna
        for columna in [
            "Camion",
            "Embarque",
            "EAN13",
            "Producto",
            "Cantidad",
        ]
        if columna in packing.columns
    ]

    if not columnas:
        return packing.head(filas)

    return packing[columnas].head(filas)


def guardar_packing_list(archivo, destino):
    df = leer_packing_list(archivo, leer_archivo)
    df = normalizar_columnas(df)

    if "EAN13" not in df.columns and "EAN" in df.columns:
        df = df.rename(columns={"EAN": "EAN13"})

    col_embarque = buscar_columna_embarque(df.columns)

    if col_embarque is None:
        raise ValueError(
            "El Packing List debe tener la columna Embarque "
            "(lista de embarque)."
        )

    if col_embarque != "Embarque":
        df = df.rename(columns={col_embarque: "Embarque"})

    requeridas = [
        "Embarque",
        "EAN13",
        "Producto",
        "Cantidad",
        "Camion",
    ]

    faltantes = [
        columna
        for columna in requeridas
        if columna not in df.columns
    ]

    if faltantes:
        raise ValueError(
            "Faltan estas columnas: "
            + ", ".join(sorted(faltantes))
        )

    df["EAN13"] = normalizar_ean(df["EAN13"])
    df["Embarque"] = (
        df["Embarque"].fillna("").astype(str).str.strip()
    )
    df["Producto"] = (
        df["Producto"].fillna("").astype(str).str.strip()
    )
    df["Camion"] = (
        df["Camion"].fillna("").astype(str).str.strip()
    )
    df["Cantidad"] = pd.to_numeric(
        df["Cantidad"],
        errors="coerce",
    ).fillna(0)

    if "Tarima" in df.columns:
        df["Tarima"] = (
            df["Tarima"].fillna("").astype(str).str.strip()
        )

    df = df[df["EAN13"].notna()].copy()

    copia = destino.with_name(
        destino.stem + "_anterior.csv"
    )

    if destino.exists():
        destino.replace(copia)

    df.to_csv(
        destino,
        index=False,
        encoding="utf-8-sig",
    )

    return df


def crear_formato_conteo(packing, master):
    datos = filtrar_amarillos(packing)
    datos["EAN"] = normalizar_ean(datos["EAN13"])

    catalogo = master.copy()

    if "EAN" in catalogo.columns:
        catalogo["EAN"] = normalizar_ean(
            catalogo["EAN"]
        )
    elif "EAN13" in catalogo.columns:
        catalogo = catalogo.rename(
            columns={"EAN13": "EAN"}
        )
        catalogo["EAN"] = normalizar_ean(
            catalogo["EAN"]
        )
    else:
        raise ValueError(
            "El Master no tiene la columna EAN."
        )

    catalogo = catalogo.dropna(subset=["EAN"])
    desc_col = buscar_columna_descripcion(
        catalogo.columns
    )

    if desc_col:
        descripcion = catalogo[
            ["EAN", desc_col]
        ].drop_duplicates("EAN")

        datos = datos.merge(
            descripcion,
            on="EAN",
            how="left",
        )

        datos["DESCRIPCIÓN"] = (
            datos[desc_col]
            .fillna(datos["Producto"])
            .fillna("")
            .astype(str)
            .str.strip()
        )
    else:
        datos["DESCRIPCIÓN"] = (
            datos["Producto"]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    datos["Camion"] = (
        datos["Camion"].fillna("").astype(str)
    )

    col_embarque = buscar_columna_embarque(datos.columns)

    if col_embarque is None:
        raise ValueError(
            "El Packing List no tiene la columna Embarque. "
            "Vuelve a cargarlo desde el Excel original."
        )

    datos["Embarque"] = (
        datos[col_embarque].fillna("").astype(str)
    )

    salida = datos[
        ["Camion", "Embarque", "EAN", "DESCRIPCIÓN"]
    ].copy()

    salida["CONTEO 1"] = ""
    salida["CONTEO 2"] = ""

    buffer = io.BytesIO()

    with pd.ExcelWriter(
        buffer,
        engine="openpyxl",
    ) as writer:
        salida.to_excel(
            writer,
            index=False,
            sheet_name="Conteo",
        )

        hoja = writer.sheets["Conteo"]

        negro = PatternFill(
            "solid",
            fgColor="000000",
        )

        for celda in hoja[1]:
            celda.fill = negro
            celda.font = Font(
                color="FFFFFF",
                bold=True,
            )
            celda.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )

        hoja.auto_filter.ref = hoja.dimensions
        hoja.freeze_panes = "A2"

        anchos = {
            "A": 22,
            "B": 26,
            "C": 20,
            "D": 65,
            "E": 14,
            "F": 14,
        }

        for columna, ancho in anchos.items():
            hoja.column_dimensions[columna].width = ancho

        for fila in range(2, hoja.max_row + 1):
            hoja.cell(fila, 1).alignment = Alignment(
                vertical="top",
                wrap_text=True,
            )
            hoja.cell(fila, 2).alignment = Alignment(
                vertical="top",
            )
            hoja.cell(fila, 3).number_format = "@"
            hoja.cell(fila, 3).alignment = Alignment(
                vertical="top",
            )
            hoja.cell(fila, 4).alignment = Alignment(
                wrap_text=True,
                vertical="top",
            )

        hoja.row_dimensions[1].height = 28
        centrar_hoja(hoja)

    return buffer.getvalue()


class FilaConteo(BaseModel):
    embarque: str = ""
    ean: str = ""
    descripcion: str = ""
    conteo_1: int = 0
    conteo_2: int = 0
    dudosa: bool = False
    nota: str = ""


class HojaConteo(BaseModel):
    filas: list[FilaConteo]


PROMPT_CONTEO = """
La imagen es una hoja impresa de conteo de mercancía con las columnas:
Camion, Embarque, EAN, DESCRIPCIÓN, CONTEO 1 y CONTEO 2.

Transcribe TODAS las filas que tengan un EAN o cantidades, de arriba hacia abajo.

Reglas:
- La columna Camion es solo referencia; no la uses como Embarque.
- EAN: solo los dígitos visibles. No inventes ni corrijas. Si un dígito no se entiende,
  escribe ? en esa posición.
- Embarque: transcribe lo escrito.
- Descripción: transcribe el texto impreso aunque no esté completo.
- CONTEO 1 y CONTEO 2: números enteros escritos a mano. Si están vacíos, usa 0.
- Ignora encabezados, totales, filas vacías y texto fuera de la tabla.
- dudosa=true si el EAN, el embarque o algún conteo no se entiende.
- En nota explica qué dato es dudoso.
- No inventes productos, EAN ni cantidades.
"""


def preparar_imagen(imagen_bytes):
    imagen = Image.open(io.BytesIO(imagen_bytes))
    imagen = ImageOps.exif_transpose(imagen).convert("RGB")
    imagen.thumbnail((2000, 2000))

    salida = io.BytesIO()
    imagen.save(
        salida,
        format="JPEG",
        quality=90,
    )

    return salida.getvalue()


def leer_hoja_conteo(imagen_bytes):
    try:
        api_key = st.secrets.get("GEMINI_API_KEY")
    except Exception:
        api_key = None

    if not api_key:
        raise ValueError(
            "Falta GEMINI_API_KEY en .streamlit/secrets.toml"
        )

    cliente = genai.Client(api_key=api_key)
    jpg = preparar_imagen(imagen_bytes)

    configuracion = types.GenerateContentConfig(
        response_mime_type="application/json",
        response_schema=HojaConteo,
        temperature=0,
    )

    ultimo_error = RuntimeError(
        "No se pudo leer la hoja."
    )

    for modelo in MODELOS:
        for _ in range(2):
            try:
                respuesta = cliente.models.generate_content(
                    model=modelo,
                    contents=[
                        types.Part.from_bytes(
                            data=jpg,
                            mime_type="image/jpeg",
                        ),
                        PROMPT_CONTEO,
                    ],
                    config=configuracion,
                )

                if not respuesta.text:
                    raise ValueError(
                        "La IA no devolvió datos."
                    )

                return json.loads(respuesta.text)

            except Exception as error:
                ultimo_error = error
                texto = str(error)

                if "404" in texto or "NOT_FOUND" in texto:
                    break

                if "429" in texto or "RESOURCE_EXHAUSTED" in texto:
                    if "PerDay" in texto or "per day" in texto.lower():
                        break
                    time.sleep(20)
                    continue

                if "503" in texto or "UNAVAILABLE" in texto:
                    time.sleep(10)
                    continue

                raise

    raise ultimo_error


def leer_conteo_digital(archivo):
    df = leer_archivo(archivo)

    if df.empty:
        raise ValueError(
            "El Excel no contiene filas con EAN."
        )

    columnas = {
        clave_columna(columna): columna
        for columna in df.columns
    }

    col_ean = columnas.get("EAN")

    if col_ean is None:
        col_ean = columnas.get("EAN13")

    col_conteo_1 = columnas.get("CONTEO1")
    col_conteo_2 = columnas.get("CONTEO2")
    col_embarque = columnas.get("EMBARQUE")
    col_descripcion = columnas.get("DESCRIPCION")
    col_camion = columnas.get("CAMION")

    if col_embarque is None:
        col_embarque = columnas.get("LISTADEEMBARQUE")

    if col_embarque is None:
        for clave, columna in columnas.items():
            if "EMBARQUE" in clave:
                col_embarque = columna
                break

    if col_ean is None:
        raise ValueError(
            "No se encontró la columna EAN."
        )

    if col_conteo_1 is None or col_conteo_2 is None:
        raise ValueError(
            "El Excel debe tener las columnas CONTEO 1 y CONTEO 2."
        )

    salida = pd.DataFrame(
        {
            "Hoja": 1,
            "Archivo": archivo.name,
            "Camion": (
                df[col_camion]
                if col_camion is not None
                else ""
            ),
            "Embarque": (
                df[col_embarque]
                if col_embarque is not None
                else ""
            ),
            "EAN": df[col_ean],
            "Descripcion": (
                df[col_descripcion]
                if col_descripcion is not None
                else ""
            ),
            "Conteo 1": df[col_conteo_1],
            "Conteo 2": df[col_conteo_2],
            "Dudosa": False,
            "Nota": "",
        }
    )

    salida["Camion"] = (
        salida["Camion"].fillna("").astype(str)
    )
    salida["Embarque"] = (
        salida["Embarque"].fillna("").astype(str)
    )
    salida["EAN"] = salida["EAN"].astype("string")
    salida["Descripcion"] = (
        salida["Descripcion"].fillna("").astype(str)
    )
    salida["Conteo 1"] = pd.to_numeric(
        salida["Conteo 1"],
        errors="coerce",
    ).fillna(0).astype(int)
    salida["Conteo 2"] = pd.to_numeric(
        salida["Conteo 2"],
        errors="coerce",
    ).fillna(0).astype(int)

    return salida


def construir_resultado(escaneado, packing, master):
    escaneado = escaneado.copy()
    packing = filtrar_amarillos(packing)
    master = master.copy()

    escaneado["EAN"] = normalizar_ean(escaneado["EAN"])
    escaneado["Embarque"] = (
        escaneado["Embarque"].fillna("").astype(str)
    )
    escaneado["Descripcion"] = (
        escaneado["Descripcion"].fillna("").astype(str)
    )
    escaneado["Conteo 1"] = pd.to_numeric(
        escaneado["Conteo 1"],
        errors="coerce",
    ).fillna(0).astype(int)
    escaneado["Conteo 2"] = pd.to_numeric(
        escaneado["Conteo 2"],
        errors="coerce",
    ).fillna(0).astype(int)
    escaneado["Dudosa"] = (
        escaneado["Dudosa"].fillna(False).astype(bool)
    )
    escaneado["Nota"] = (
        escaneado["Nota"].fillna("").astype(str)
    )

    escaneado["EAN válido"] = (
        escaneado["EAN"]
        .astype("string")
        .str.fullmatch(r"\d{12,14}", na=False)
        .fillna(False)
        .astype(bool)
    )

    packing["EAN"] = normalizar_ean(packing["EAN13"])

    col_embarque = buscar_columna_embarque(packing.columns)

    if col_embarque is None:
        raise ValueError(
            "El Packing List no tiene la columna Embarque. "
            "Vuelve a cargarlo desde el Excel original."
        )

    packing["Embarque"] = (
        packing[col_embarque].fillna("").astype(str)
    )
    packing["Camion"] = (
        packing["Camion"].fillna("").astype(str)
    )
    packing["Producto"] = (
        packing["Producto"].fillna("").astype(str)
    )
    packing["Cantidad"] = pd.to_numeric(
        packing["Cantidad"],
        errors="coerce",
    ).fillna(0)

    if "EAN" in master.columns:
        master["EAN"] = normalizar_ean(master["EAN"])
    elif "EAN13" in master.columns:
        master["EAN"] = normalizar_ean(master["EAN13"])
    else:
        raise ValueError(
            "El Master no tiene la columna EAN."
        )

    master = master.dropna(subset=["EAN"])

    desc_col = buscar_columna_descripcion(
        master.columns
    )

    columnas_master = ["EAN"]

    if desc_col:
        columnas_master.append(desc_col)

    if "MARCA" in master.columns:
        columnas_master.append("MARCA")

    catalogo = (
        master[columnas_master]
        .drop_duplicates("EAN")
        .copy()
    )

    if desc_col:
        catalogo = catalogo.rename(
            columns={desc_col: "Descripción Master"}
        )
    else:
        catalogo["Descripción Master"] = ""

    if "MARCA" not in catalogo.columns:
        catalogo["MARCA"] = ""

    packing_group = (
        packing.groupby("EAN", as_index=False)
        .agg(
            {
                "Embarque": unir_unicos,
                "Camion": unir_unicos,
                "Producto": primer_texto,
                "Cantidad": "sum",
            }
        )
        .rename(
            columns={"Cantidad": "Cantidad Packing List"}
        )
    )

    escaneado_valido = escaneado[
        escaneado["EAN válido"]
    ].copy()

    if escaneado_valido.empty:
        escaneado_group = pd.DataFrame(
            columns=[
                "EAN",
                "Embarque escaneado",
                "Descripción escaneada",
                "Conteo 1",
                "Conteo 2",
                "Dudosa",
                "Nota",
            ]
        )
    else:
        escaneado_group = (
            escaneado_valido.groupby("EAN", as_index=False)
            .agg(
                {
                    "Embarque": unir_unicos,
                    "Descripcion": primer_texto,
                    "Conteo 1": "sum",
                    "Conteo 2": "sum",
                    "Dudosa": "any",
                    "Nota": unir_notas,
                }
            )
            .rename(
                columns={
                    "Embarque": "Embarque escaneado",
                    "Descripcion": "Descripción escaneada",
                }
            )
        )

    resultado = packing_group.merge(
        escaneado_group,
        on="EAN",
        how="outer",
    )

    resultado["Escaneado"] = (
        resultado["Conteo 1"].notna()
    )

    resultado = resultado.merge(
        catalogo,
        on="EAN",
        how="left",
    )

    resultado["Cantidad Packing List"] = (
        resultado["Cantidad Packing List"]
        .fillna(0)
        .astype(int)
    )
    resultado["Conteo 1"] = (
        resultado["Conteo 1"].fillna(0).astype(int)
    )
    resultado["Conteo 2"] = (
        resultado["Conteo 2"].fillna(0).astype(int)
    )
    resultado["Dudosa"] = (
        resultado["Dudosa"].fillna(False).astype(bool)
    )
    resultado["Nota"] = (
        resultado["Nota"].fillna("").astype(str)
    )
    resultado["Camion"] = (
        resultado["Camion"].fillna("").astype(str)
    )
    resultado["Embarque"] = (
        resultado["Embarque"].fillna("").astype(str)
    )
    resultado["Embarque escaneado"] = (
        resultado["Embarque escaneado"]
        .fillna("")
        .astype(str)
    )
    resultado["Producto"] = (
        resultado["Producto"].fillna("").astype(str)
    )
    resultado["Descripción escaneada"] = (
        resultado["Descripción escaneada"]
        .fillna("")
        .astype(str)
    )
    resultado["Descripción Master"] = (
        resultado["Descripción Master"]
        .fillna("")
        .astype(str)
    )
    resultado["MARCA"] = (
        resultado["MARCA"].fillna("").astype(str)
    )

    eans_master = set(
        catalogo["EAN"].dropna().astype(str)
    )
    eans_packing = set(
        packing_group["EAN"].dropna().astype(str)
    )

    resultado["En Master"] = (
        resultado["EAN"]
        .astype(str)
        .isin(eans_master)
        .map({True: "Sí", False: "No"})
    )
    resultado["En Conteo a Ciegas"] = (
        resultado["EAN"]
        .astype(str)
        .isin(eans_packing)
        .map({True: "Sí", False: "No"})
    )

    resultado["Embarque"] = resultado.apply(
        lambda fila: (
            fila["Embarque"]
            if fila["Embarque"]
            else fila["Embarque escaneado"]
        ),
        axis=1,
    )

    resultado["Descripción"] = (
        resultado["Descripción Master"]
    )

    resultado.loc[
        resultado["Descripción"] == "",
        "Descripción",
    ] = resultado["Producto"]

    resultado.loc[
        resultado["Descripción"] == "",
        "Descripción",
    ] = resultado["Descripción escaneada"]

    resultado["Diferencia"] = (
        resultado["Conteo 2"]
        - resultado["Cantidad Packing List"]
    )

    def estado_fila(fila):
        if fila["En Master"] == "No":
            return "❌ EAN no existe en Master"

        if fila["En Conteo a Ciegas"] == "No":
            return "⚠️ No está en Conteo a ciegas"

        if not fila["Escaneado"]:
            if fila["Cantidad Packing List"] == 0:
                return "⚠️ Sin lectura"
            return "⚠️ Faltante (no contado)"

        if fila["Dudosa"]:
            return "⚠️ Revisar lectura"

        if fila["Diferencia"] == 0:
            return "✅ Correcto"

        if fila["Diferencia"] < 0:
            return "⚠️ Faltante"

        return "⚠️ Sobrante"

    resultado["Estado"] = resultado.apply(
        estado_fila,
        axis=1,
    )

    mask_sin_lectura = (
        (~resultado["Escaneado"])
        & (resultado["Nota"] == "")
    )

    resultado.loc[
        mask_sin_lectura,
        "Nota",
    ] = "No se encontró en la lectura"

    invalidos = escaneado[
        ~escaneado["EAN válido"]
    ].copy()

    if not invalidos.empty:
        invalidos_out = pd.DataFrame(
            {
                "Camion": "",
                "Embarque": invalidos["Embarque"],
                "EAN": (
                    invalidos["EAN"]
                    .fillna("?")
                    .astype(str)
                ),
                "MARCA": "",
                "Descripción": (
                    invalidos["Descripcion"]
                ),
                "Cantidad Packing List": 0,
                "Conteo 1": invalidos["Conteo 1"],
                "Conteo 2": invalidos["Conteo 2"],
                "Diferencia": invalidos["Conteo 2"],
                "En Master": "No",
                "En Conteo a Ciegas": "No",
                "Estado": "❌ EAN ilegible",
                "Nota": invalidos["Nota"],
            }
        )

        resultado = pd.concat(
            [resultado, invalidos_out],
            ignore_index=True,
            sort=False,
        )

    resultado["Camion"] = (
        resultado["Camion"].fillna("").astype(str)
    )

    columnas = [
        "Camion",
        "Embarque",
        "EAN",
        "MARCA",
        "Descripción",
        "Cantidad Packing List",
        "Conteo 1",
        "Conteo 2",
        "Diferencia",
        "En Master",
        "En Conteo a Ciegas",
        "Estado",
        "Nota",
    ]

    resultado = resultado[columnas].copy()
    resultado = resultado.rename(
        columns={"MARCA": "Marca"}
    )

    orden_estado = {
        "❌ EAN no existe en Master": 0,
        "❌ EAN ilegible": 1,
        "⚠️ No está en Conteo a ciegas": 2,
        "⚠️ Faltante (no contado)": 3,
        "⚠️ Faltante": 4,
        "⚠️ Sobrante": 5,
        "⚠️ Revisar lectura": 6,
        "⚠️ Sin lectura": 7,
        "✅ Correcto": 8,
    }

    resultado["_orden"] = (
        resultado["Estado"]
        .map(orden_estado)
        .fillna(99)
    )

    resultado = (
        resultado.sort_values(["_orden", "EAN"])
        .drop(columns="_orden")
        .reset_index(drop=True)
    )

    return resultado


def crear_excel_resultado(resultado):
    columnas = list(resultado.columns)
    buffer = io.BytesIO()

    with pd.ExcelWriter(
        buffer,
        engine="openpyxl",
    ) as writer:
        resultado.to_excel(
            writer,
            index=False,
            sheet_name="Resultado",
        )

        hoja = writer.sheets["Resultado"]

        negro = PatternFill(
            "solid",
            fgColor="000000",
        )

        for celda in hoja[1]:
            celda.fill = negro
            celda.font = Font(
                color="FFFFFF",
                bold=True,
            )
            celda.alignment = Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )

        hoja.row_dimensions[1].height = 32
        hoja.freeze_panes = "A2"

        ultima_columna = get_column_letter(
            len(columnas)
        )

        hoja.auto_filter.ref = (
            f"A1:{ultima_columna}{len(resultado) + 1}"
        )

        anchos = {
            "Camion": 26,
            "Embarque": 28,
            "EAN": 18,
            "Marca": 18,
            "Descripción": 55,
            "Cantidad Packing List": 18,
            "Conteo 1": 12,
            "Conteo 2": 12,
            "Diferencia": 12,
            "En Master": 12,
            "En Conteo a Ciegas": 18,
            "Estado": 32,
            "Nota": 45,
        }

        for indice, columna in enumerate(
            columnas,
            start=1,
        ):
            letra = get_column_letter(indice)
            hoja.column_dimensions[letra].width = (
                anchos.get(columna, 18)
            )

        for fila in range(
            2,
            len(resultado) + 2,
        ):
            for celda in hoja[fila]:
                celda.font = Font(
                    name="Arial",
                    size=10,
                )
                celda.alignment = Alignment(
                    vertical="top"
                )

            hoja.cell(
                fila,
                columnas.index("EAN") + 1,
            ).number_format = "@"

            for columna in [
                "Cantidad Packing List",
                "Conteo 1",
                "Conteo 2",
                "Diferencia",
            ]:
                hoja.cell(
                    fila,
                    columnas.index(columna) + 1,
                ).number_format = "0"

            for columna in [
                "Descripción",
                "Nota",
                "Camion",
                "Embarque",
            ]:
                hoja.cell(
                    fila,
                    columnas.index(columna) + 1,
                ).alignment = Alignment(
                    wrap_text=True,
                    vertical="top",
                )

            estado = hoja.cell(
                fila,
                columnas.index("Estado") + 1,
            ).value

            if str(estado).startswith("✅"):
                relleno = PatternFill(
                    "solid",
                    fgColor="C6EFCE",
                )
            elif str(estado).startswith("❌"):
                relleno = PatternFill(
                    "solid",
                    fgColor="FFC7CE",
                )
            else:
                relleno = PatternFill(
                    "solid",
                    fgColor="FFEB9C",
                )

            for celda in hoja[fila]:
                celda.fill = relleno

        fila_total = len(resultado) + 2

        hoja.cell(
            fila_total,
            columnas.index("Descripción") + 1,
            "TOTAL",
        ).font = Font(bold=True)

        for columna in [
            "Cantidad Packing List",
            "Conteo 1",
            "Conteo 2",
            "Diferencia",
        ]:
            indice = columnas.index(columna) + 1
            letra = get_column_letter(indice)

            celda = hoja.cell(
                fila_total,
                indice,
                f"=SUM({letra}2:{letra}{len(resultado) + 1})",
            )
            celda.font = Font(bold=True)
            celda.number_format = "0"

        resumen = (
            resultado["Estado"]
            .value_counts(dropna=False)
            .rename_axis("Estado")
            .reset_index(name="Cantidad")
        )

        resumen.to_excel(
            writer,
            index=False,
            sheet_name="Resumen",
        )

        hoja_resumen = writer.sheets["Resumen"]

        for celda in hoja_resumen[1]:
            celda.fill = negro
            celda.font = Font(
                color="FFFFFF",
                bold=True,
            )
            celda.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )

        hoja_resumen.column_dimensions["A"].width = 38
        hoja_resumen.column_dimensions["B"].width = 12
        hoja_resumen.freeze_panes = "A2"

        centrar_hoja(hoja)
        centrar_hoja(hoja_resumen)

    return buffer.getvalue()


def barra_lateral():
    rol = st.session_state.get("rol", "gerente")
    usuario = st.session_state.get("usuario", "")
    rol_texto = (
        "Administrador" if rol == "admin" else "Gerente"
    )
    inicial = (usuario or "U")[0].upper()

    listos = sum(
        1
        for destino in PACKING_FILES.values()
        if destino.exists()
    )
    master_ok = MASTER_FILE.exists()

    master_color = "#22c55e" if master_ok else "#f59e0b"
    master_texto = (
        "Master cargado" if master_ok else "Master pendiente"
    )
    listas_color = (
        "#22c55e" if listos == 4 else "#f59e0b"
    )

    with st.sidebar:
        st.markdown(
            f"""
            <div class="mo-brand">
                <div class="mo-brand-logo">{logo_html()}</div>
                <div>
                    <h2>Control de Militares</h2>
                    <span>MegaOutlet</span>
                </div>
            </div>
            <div class="mo-user">
                <div class="mo-avatar">{inicial}</div>
                <div class="mo-user-info">
                    <strong title="{usuario}">{usuario}</strong>
                    <span>{rol_texto}</span>
                </div>
            </div>
            <div class="mo-status">
                <span class="mo-status-dot" style="background:{master_color}"></span>
                {master_texto}
            </div>
            <div class="mo-status">
                <span class="mo-status-dot" style="background:{listas_color}"></span>
                Listas de embarque: {listos}/4
            </div>
            """,
            unsafe_allow_html=True,
        )

        st.divider()

        if st.button(
            "Cerrar sesión",
            key="cerrar_sesion",
        ):
            st.session_state.clear()
            st.rerun()


def hero_principal(rol):
    rol_texto = (
        "Administrador" if rol == "admin" else "Gerente"
    )

    st.markdown(
        f"""
        <div class="mo-hero">
            <div class="mo-hero-top">
                <div class="mo-hero-pills">
                    <span class="mo-pill">📦 MegaOutlet</span>
                    <span class="mo-pill mo-pill-amber">👤 {rol_texto}</span>
                </div>
                <div class="mo-hero-logo">{logo_html('')}</div>
            </div>
            <h1>Conteo de Militares</h1>
            <p>Control de embarques, conteo a ciegas y auditoría de resultados.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def panel_admin():
    master = None

    if MASTER_FILE.exists():
        master = pd.read_csv(
            MASTER_FILE,
            dtype={"EAN": "string"},
        )

    equipos_listos = 0
    total_productos = 0
    total_amarillos = 0

    for destino in PACKING_FILES.values():
        if not destino.exists():
            continue

        equipos_listos += 1

        try:
            packing = pd.read_csv(
                destino,
                dtype={"EAN13": "string"},
            )
        except Exception:
            continue

        total_productos += len(packing)
        total_amarillos += contar_amarillos(packing)

    c1, c2, c3, c4 = st.columns(4)

    c1.metric(
        "Productos en Master",
        f"{len(master):,}" if master is not None else "—",
    )
    c2.metric(
        "Equipos con lista",
        f"{equipos_listos}/4",
    )
    c3.metric(
        "Productos en listas",
        f"{total_productos:,}",
    )
    c4.metric(
        "Para conteo a ciegas",
        f"{total_amarillos:,}",
    )

    st.write("")
    encabezado_seccion(
        "🗂️",
        "Master de productos",
        "Catálogo base para validar EAN y descripciones.",
    )

    if master is not None:
        st.success(
            f"Master cargado: {len(master):,} productos "
            "listos para validar."
        )

        with st.expander("Ver primeras filas del Master"):
            st.dataframe(
                master.head(20),
                use_container_width=True,
                hide_index=True,
            )
    else:
        st.warning(
            "Aún no hay Master cargado. "
            "Súbelo para poder validar los conteos."
        )

    with st.container():
        st.markdown(
            '<span class="mo-card-anchor"></span>',
            unsafe_allow_html=True,
        )
        encabezado_seccion(
            "⬆️",
            "Actualizar Master",
            "Importa el catálogo en CSV o Excel.",
        )

        archivo_master = st.file_uploader(
            "Importar o reemplazar Master",
            type=["csv", "xlsx"],
            key="master_uploader",
        )

        if archivo_master:
            st.caption(
                f"Archivo seleccionado: {archivo_master.name}"
            )

        if archivo_master and st.button(
            "Guardar Master",
            type="primary",
            key="guardar_master",
        ):
            try:
                nuevo_master = leer_archivo(
                    archivo_master
                )

                if (
                    "EAN" not in nuevo_master.columns
                    and "EAN13" in nuevo_master.columns
                ):
                    nuevo_master = nuevo_master.rename(
                        columns={"EAN13": "EAN"}
                    )

                if "EAN" not in nuevo_master.columns:
                    st.error(
                        "El archivo debe tener una columna "
                        "llamada EAN."
                    )
                else:
                    nuevo_master["EAN"] = normalizar_ean(
                        nuevo_master["EAN"]
                    )

                    copia = (
                        DATA_DIR / "master_anterior.csv"
                    )

                    if MASTER_FILE.exists():
                        MASTER_FILE.replace(copia)

                    nuevo_master.to_csv(
                        MASTER_FILE,
                        index=False,
                        encoding="utf-8-sig",
                    )

                    st.success(
                        "Master guardado correctamente: "
                        f"{len(nuevo_master):,} productos."
                    )

                    st.rerun()

            except Exception as error:
                st.error(
                    f"No se pudo leer el Master: {error}"
                )

    st.write("")
    encabezado_seccion(
        "🚚",
        "Listas de embarque por equipo",
        "Carga el Excel original para conservar el "
        "amarillo de 'Conteo a ciegas'.",
    )

    tabs = st.tabs(list(PACKING_FILES.keys()))

    for (equipo, destino), tab in zip(
        PACKING_FILES.items(),
        tabs,
    ):
        with tab:
            with st.container():
                st.markdown(
                    '<span class="mo-card-anchor"></span>',
                    unsafe_allow_html=True,
                )

                packing = None

                if destino.exists():
                    try:
                        packing = pd.read_csv(
                            destino,
                            dtype={"EAN13": "string"},
                        )
                    except Exception as error:
                        st.error(
                            f"No se pudo leer la lista de "
                            f"{equipo}: {error}"
                        )

                if packing is not None:
                    total, amarillos, camiones = (
                        resumen_packing(packing)
                    )

                    m1, m2, m3 = st.columns(3)
                    m1.metric(
                        "Productos",
                        f"{total:,}",
                    )
                    m2.metric(
                        "Conteo a ciegas",
                        f"{amarillos:,}",
                    )
                    m3.metric(
                        "Camiones",
                        f"{camiones:,}",
                    )

                    if (
                        "Camion" not in packing.columns
                        or "Embarque" not in packing.columns
                    ):
                        st.warning(
                            "Este Packing List es de la versión "
                            "anterior. Vuelve a cargarlo desde "
                            "el Excel original para leer el "
                            "color amarillo y el embarque."
                        )
                    else:
                        camiones_resumen = resumen_camiones(
                            packing
                        )

                        if camiones_resumen:
                            st.caption(
                                f"Camiones: {camiones_resumen}"
                            )
                        else:
                            st.caption(
                                "La lista no tiene camiones "
                                "marcados."
                            )

                    with st.expander(
                        "Ver primeras filas de la lista"
                    ):
                        st.dataframe(
                            vista_previa_packing(packing),
                            use_container_width=True,
                            hide_index=True,
                        )
                else:
                    st.info(
                        f"Aún no hay lista de embarque "
                        f"cargada para {equipo}."
                    )

                st.divider()
                encabezado_seccion(
                    "📤",
                    f"Cargar lista · {equipo}",
                    "Formatos CSV o Excel.",
                )

                archivo_packing = st.file_uploader(
                    "Cargar o reemplazar Packing List - "
                    f"{equipo}",
                    type=["csv", "xlsx"],
                    key=f"packing_{equipo}",
                )

                if archivo_packing:
                    st.caption(
                        "Archivo seleccionado: "
                        f"{archivo_packing.name}"
                    )

                if archivo_packing and st.button(
                    f"Guardar Packing List {equipo}",
                    type="primary",
                    key=f"guardar_{equipo}",
                ):
                    try:
                        packing = guardar_packing_list(
                            archivo_packing,
                            destino,
                        )

                        total_conteo = contar_amarillos(
                            packing
                        )

                        if total_conteo == 0:
                            st.warning(
                                f"{equipo} se guardó, pero no se "
                                "encontraron productos amarillos "
                                "en 'Conteo a ciegas'."
                            )
                        else:
                            st.success(
                                f"{equipo} guardado "
                                "correctamente: "
                                f"{len(packing):,} productos "
                                f"({total_conteo:,} para conteo "
                                "a ciegas)."
                            )

                        st.rerun()

                    except Exception as error:
                        st.error(
                            f"No se pudo guardar {equipo}: "
                            f"{error}"
                        )


def panel_gerente():
    encabezado_seccion(
        "👥",
        "Equipo de trabajo",
        "Selecciona el equipo que realizará el conteo.",
    )

    equipo = st.selectbox(
        "Selecciona el equipo",
        [
            "Equipo 1",
            "Equipo 2",
            "Equipo 3",
            "Equipo 4",
        ],
    )

    st.session_state["equipo"] = equipo
    packing_file = PACKING_FILES[equipo]

    if not packing_file.exists():
        st.warning(
            f"No hay Packing List guardado para {equipo}."
        )
        return

    if not MASTER_FILE.exists():
        st.warning(
            "No hay Master de productos guardado."
        )
        return

    master_actual = pd.read_csv(
        MASTER_FILE,
        dtype={"EAN": "string"},
    )

    packing_actual = pd.read_csv(
        packing_file,
        dtype={"EAN13": "string"},
    )

    if "Camion" not in packing_actual.columns:
        st.error(
            "El Packing List guardado es de la versión anterior "
            "y no tiene la columna Camion. Vuelve a cargarlo "
            "desde el Excel original en el usuario administrador."
        )
        return

    if "Embarque" not in packing_actual.columns:
        st.error(
            "El Packing List guardado es de la versión anterior "
            "y no tiene la columna Embarque. Vuelve a cargarlo "
            "desde el Excel original en el usuario administrador."
        )
        return

    total_conteo = contar_amarillos(packing_actual)

    if total_conteo == 0:
        st.error(
            "El Packing List no tiene productos amarillos en "
            "'Conteo a ciegas'. Vuelve a cargarlo desde el "
            "Excel original en el usuario administrador."
        )
        return

    total_productos, _, numero_camiones = resumen_packing(
        packing_actual
    )

    m1, m2, m3 = st.columns(3)
    m1.metric(
        "Productos en lista",
        f"{total_productos:,}",
    )
    m2.metric(
        "Para conteo a ciegas",
        f"{total_conteo:,}",
    )
    m3.metric(
        "Camiones",
        f"{numero_camiones:,}",
    )

    st.success(
        f"Lista de embarque disponible para {equipo}."
    )

    camiones = resumen_camiones(packing_actual)

    if camiones:
        st.caption(f"Camiones: {camiones}")

    st.write("")
    with st.container():
        st.markdown(
            '<span class="mo-card-anchor"></span>',
            unsafe_allow_html=True,
        )
        encabezado_seccion(
            "🖨️",
            "Paso 1 · Formato para imprimir",
            "Descarga la hoja de conteo con Camión, "
            "Embarque, EAN y descripción.",
        )

        try:
            formato = crear_formato_conteo(
                packing_actual,
                master_actual,
            )
        except Exception as error:
            st.error(
                f"No se pudo generar el formato: {error}"
            )
            return

        st.download_button(
            "Descargar formato para imprimir",
            data=formato,
            file_name=(
                f"formato_"
                f"{equipo.replace(' ', '_').lower()}.xlsx"
            ),
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            type="primary",
            key=f"descargar_formato_{equipo}",
        )

    st.write("")
    with st.container():
        st.markdown(
            '<span class="mo-card-anchor"></span>',
            unsafe_allow_html=True,
        )
        encabezado_seccion(
            "📷",
            "Paso 2 · Analizar hoja llenada",
            "Sube fotos o el Excel diligenciado con "
            "CONTEO 1 y CONTEO 2.",
        )

        modo_analisis = st.radio(
            "¿Cómo vas a analizar el conteo?",
            [
                "Fotos de la hoja",
                "Excel diligenciado",
            ],
            horizontal=True,
            key=f"modo_analisis_{equipo}",
        )

        if modo_analisis == "Fotos de la hoja":
            st.caption(
                "Sube una foto por hoja, sin repetir la misma "
                "hoja. La IA leerá Camión, Embarque, EAN, "
                "CONTEO 1 y CONTEO 2."
            )

            fotos = st.file_uploader(
                "Fotos de la hoja llenada",
                type=["jpg", "jpeg", "png"],
                accept_multiple_files=True,
                key=f"fotos_conteo_{equipo}",
            )

            if fotos and st.button(
                "Analizar fotos",
                type="primary",
                key=f"analizar_fotos_{equipo}",
            ):
                filas = []
                errores = []

                barra = st.progress(
                    0.0,
                    text="Leyendo hojas...",
                )

                for i, foto in enumerate(fotos):
                    barra.progress(
                        i / len(fotos),
                        text=f"Leyendo {foto.name}...",
                    )

                    try:
                        datos = leer_hoja_conteo(
                            foto.getvalue()
                        )

                        for fila in datos.get("filas", []):
                            filas.append(
                                {
                                    "Hoja": i + 1,
                                    "Archivo": foto.name,
                                    "Embarque": fila.get(
                                        "embarque",
                                        "",
                                    ),
                                    "EAN": fila.get(
                                        "ean",
                                        "",
                                    ),
                                    "Descripcion": fila.get(
                                        "descripcion",
                                        "",
                                    ),
                                    "Conteo 1": fila.get(
                                        "conteo_1",
                                        0,
                                    ),
                                    "Conteo 2": fila.get(
                                        "conteo_2",
                                        0,
                                    ),
                                    "Dudosa": fila.get(
                                        "dudosa",
                                        False,
                                    ),
                                    "Nota": fila.get(
                                        "nota",
                                        "",
                                    ),
                                }
                            )

                    except Exception as error:
                        errores.append(
                            f"{foto.name}: {error}"
                        )

                    barra.progress(
                        (i + 1) / len(fotos),
                        text=f"Leído {i + 1}/{len(fotos)}",
                    )

                barra.empty()

                if filas:
                    escaneado = pd.DataFrame(filas)

                    try:
                        resultado = construir_resultado(
                            escaneado,
                            packing_actual,
                            master_actual,
                        )
                        errores_resultado = []
                    except Exception as error:
                        resultado = pd.DataFrame()
                        errores_resultado = [
                            "No se pudo comparar el conteo: "
                            f"{error}"
                        ]

                    st.session_state["resultado_analisis"] = {
                        "equipo": equipo,
                        "resultado": resultado,
                        "lectura": escaneado,
                        "errores": (
                            errores + errores_resultado
                        ),
                    }
                else:
                    st.session_state["resultado_analisis"] = {
                        "equipo": equipo,
                        "resultado": pd.DataFrame(),
                        "lectura": pd.DataFrame(),
                        "errores": errores
                        + [
                            "No se encontraron filas con datos "
                            "en las fotos."
                        ],
                    }

        else:
            st.caption(
                "Sube el mismo formato de Excel ya llenado "
                "en CONTEO 1 y CONTEO 2."
            )

            archivo_conteo = st.file_uploader(
                "Excel diligenciado",
                type=["xlsx", "csv"],
                key=f"excel_conteo_{equipo}",
            )

            if archivo_conteo and st.button(
                "Analizar Excel",
                type="primary",
                key=f"analizar_excel_{equipo}",
            ):
                try:
                    escaneado = leer_conteo_digital(
                        archivo_conteo
                    )

                    if escaneado.empty:
                        raise ValueError(
                            "El Excel no contiene filas con EAN."
                        )

                    resultado = construir_resultado(
                        escaneado,
                        packing_actual,
                        master_actual,
                    )

                    st.session_state["resultado_analisis"] = {
                        "equipo": equipo,
                        "resultado": resultado,
                        "lectura": escaneado,
                        "errores": [],
                    }

                except Exception as error:
                    st.session_state["resultado_analisis"] = {
                        "equipo": equipo,
                        "resultado": pd.DataFrame(),
                        "lectura": pd.DataFrame(),
                        "errores": [
                            f"No se pudo leer el Excel: {error}"
                        ],
                    }

    guardado = st.session_state.get(
        "resultado_analisis"
    )

    if guardado and guardado.get("equipo") == equipo:
        st.write("")
        encabezado_seccion(
            "📈",
            "Resultados del conteo",
            "Comparación de lo contado contra la lista "
            "de embarque.",
        )

        for error in guardado.get("errores", []):
            st.error(error)

        resultado = guardado.get("resultado")
        lectura = guardado.get("lectura")

        if (
            isinstance(resultado, pd.DataFrame)
            and not resultado.empty
        ):
            total_pl = int(
                resultado[
                    "Cantidad Packing List"
                ].sum()
            )
            total_c1 = int(
                resultado["Conteo 1"].sum()
            )
            total_c2 = int(
                resultado["Conteo 2"].sum()
            )
            diferencia_total = int(
                resultado["Diferencia"].sum()
            )
            por_revisar = int(
                (
                    resultado["Estado"]
                    != "✅ Correcto"
                ).sum()
            )

            c1, c2, c3, c4 = st.columns(4)

            c1.metric(
                "Piezas a contar",
                f"{total_pl:,}",
            )
            c2.metric(
                "Conteo 1",
                f"{total_c1:,}",
            )
            c3.metric(
                "Conteo 2",
                f"{total_c2:,}",
            )
            c4.metric(
                "Diferencia total",
                f"{diferencia_total:+,}",
            )

            if por_revisar == 0:
                st.success(
                    "Todo correcto: no hay filas por revisar."
                )
            else:
                st.warning(
                    f"Hay {por_revisar:,} fila(s) por revisar "
                    f"de {len(resultado):,}."
                )

            st.caption(
                "Solo se analizan los productos amarillos de "
                "'Conteo a ciegas'. Diferencia = CONTEO 2 - "
                "Cantidad del Packing List. El resultado agrupa "
                "por EAN; si el mismo EAN aparece en varios "
                "camiones o embarques, las cantidades se suman."
            )

            st.dataframe(
                resultado,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Camion": st.column_config.TextColumn(
                        "Camión"
                    ),
                    "Embarque": st.column_config.TextColumn(
                        "Embarque"
                    ),
                    "EAN": st.column_config.TextColumn(
                        "EAN"
                    ),
                    "Cantidad Packing List": (
                        st.column_config.NumberColumn(
                            "Cantidad Packing List",
                            format="%d",
                        )
                    ),
                    "Conteo 1": (
                        st.column_config.NumberColumn(
                            "Conteo 1",
                            format="%d",
                        )
                    ),
                    "Conteo 2": (
                        st.column_config.NumberColumn(
                            "Conteo 2",
                            format="%d",
                        )
                    ),
                    "Diferencia": (
                        st.column_config.NumberColumn(
                            "Diferencia",
                            format="%d",
                        )
                    ),
                },
            )

            if (
                isinstance(lectura, pd.DataFrame)
                and not lectura.empty
            ):
                with st.expander(
                    "Ver lectura realizada por la IA"
                ):
                    st.dataframe(
                        lectura,
                        use_container_width=True,
                        hide_index=True,
                    )

            st.download_button(
                "Descargar Excel final",
                data=crear_excel_resultado(
                    resultado
                ),
                file_name=(
                    f"resultado_"
                    f"{equipo.replace(' ', '_').lower()}"
                    ".xlsx"
                ),
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                type="primary",
                key=f"descargar_resultado_{equipo}",
            )

        elif isinstance(resultado, pd.DataFrame):
            st.warning(
                "No se encontraron filas para comparar. "
                "Revisa las fotos y vuelve a intentarlo."
            )


def main():
    st.set_page_config(
        page_title="Control de Militares · MegaOutlet",
        page_icon=logo_icono_pagina(),
        layout="wide",
    )

    cargar_estilos()

    if not iniciar_sesion():
        st.stop()

    rol = st.session_state["rol"]

    barra_lateral()
    hero_principal(rol)

    if rol == "admin":
        panel_admin()
    else:
        panel_gerente()


if __name__ == "__main__":
    main()