# ------------------------------------------------------------
# ENCUENTRA TU PRÓXIMOS CURSOS DE FACU
# Proyecto académico de Pensamiento Computacional
# Página web interactiva desarrollada con GitHub + Streamlit
# ------------------------------------------------------------

# ------------------------------------------------------------
# 1. IMPORTACIÓN DE LIBRERÍAS
# ------------------------------------------------------------

import unicodedata
import requests
import pandas as pd
import plotly.express as px
import streamlit as st
from streamlit_option_menu import option_menu


# ------------------------------------------------------------
# 2. CONFIGURACIÓN GENERAL DE LA PÁGINA
# ------------------------------------------------------------

st.set_page_config(
  page_title="Encuentra tus próximos cursos de comunica",
  page_icon="👩🏽‍💻",
  layout="wide"
)



# ------------------------------------------------------------
# 3. ESTILOS VISUALES
# ------------------------------------------------------------

st.markdown(
  """
  <style>
  @import url('https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700;800&display=swap');

  html, body, [class*="css"] {
    font-family: 'Poppins', sans-serif;
  }

  .stApp {
    background: linear-gradient(135deg, #fff0f7 0%, #ffe4ef 45%, #fff9fc 100%);
  }

  .hero {
    background: rgba(255, 255, 255, 0.88);
    padding: 42px 48px;
    border-radius: 34px;
    border: 1px solid #ffd3e5;
    box-shadow: 0px 10px 32px rgba(168, 64, 118, 0.12);
    margin-bottom: 32px;
    text-align: center;
  }

  .main-title {
    font-family: 'Poppins', sans-serif;
    font-size: 66px;
    line-height: 1.08;
    font-weight: 800;
    color: #7a2950;
    margin-bottom: 14px;
    letter-spacing: -1.2px;
    text-align: center;
  }

  .subtitle {
    font-family: 'Poppins', sans-serif;
    font-size: 22px;
    color: #8a5570;
    font-weight: 500;
    max-width: 900px;
    margin: auto;
    line-height: 1.6;
    text-align: center;
  }

  .section-card {
    background-color: rgba(255, 255, 255, 0.96);
    padding: 30px;
    border-radius: 26px;
    border: 1px solid #ffd3e5;
    box-shadow: 0px 8px 26px rgba(168, 64, 118, 0.13);
    margin-bottom: 20px;
  }

  .cover-card {
    width: 265px;
    min-height: 380px;
    background: linear-gradient(160deg, #f7b7cf, #e98ab3);
    border-radius: 24px;
    padding: 32px;
    border: 2px solid white;
    box-shadow: 0px 12px 28px rgba(168, 64, 118, 0.22);
    display: flex;
    flex-direction: column;
    justify-content: center;
    align-items: center;
    text-align: center;
  }

  .cover-title {
    font-size: 24px;
    font-weight: 800;
    color: #6d2145;
    line-height: 1.25;
    word-break: break-word;
  }

  .cover-footer {
    margin-top: 35px;
    font-size: 13px;
    letter-spacing: 1px;
    color: #934f70;
    font-weight: 600;
  }

  div.stButton > button:first-child {
    background: linear-gradient(135deg, #ec6dad, #b83270);
    color: white;
    border: none;
    border-radius: 18px;
    padding: 0.85rem 1.35rem;
    font-weight: 800;
    font-size: 18px;
    box-shadow: 0px 7px 20px rgba(184, 50, 112, 0.25);
  }

  div.stButton > button:first-child:hover {
    background: linear-gradient(135deg, #f47eb9, #c13f7d);
    color: white;
    border: none;
    transform: translateY(-1px);
  }

  h1, h2, h3 {
    color: #573145;
    font-family: 'Poppins', sans-serif;
  }

  .stSelectbox label {
    color: #573145 !important;
    font-weight: 700 !important;
  }

  .metric-box {
    background-color: rgba(255,255,255,0.92);
    padding: 18px;
    border-radius: 20px;
    border: 1px solid #ffd3e5;
    text-align: center;
    box-shadow: 0px 5px 16px rgba(168, 64, 118, 0.10);
  }

  .footer {
    color: #8a5570;
    font-size: 14px;
  }
  </style>
  """,
  unsafe_allow_html=True
)


st.markdown(
    """
    <style>
    .titulo{
        text-align:center;
        color:#ED1C2E;
        font-size:110px;
        font-weight:900;
        letter-spacing:12px;
        text-shadow:
            0 0 8px #ff2d4d,
            0 0 25px rgba(237,28,46,.9);
    }

    .subtitulo{
        text-align:center;
        color:#ED1C2E;
        font-size:80px;
        font-weight:900;
        letter-spacing:20px;
        margin-top:-35px;
    }
    </style>
    """,
    unsafe_allow_html=True
)

st.markdown('<div class="titulo">MODO MATRÍCULA</div>', unsafe_allow_html=True)
st.markdown('<div class="subtitulo">FCAC</div>', unsafe_allow_html=True)

# Aplicamos la imagen como fondo general de la página.
st.markdown(
    f"""
    <style>

    .stApp {{
        background-image:
            linear-gradient(
                rgba(5, 1, 8, 0.60),
                rgba(5, 1, 8, 0.88)
            ),
           url("data:image/png;base64,{imagen_codificada}");
        background-size: cover;
        background-position: center top;
        background-attachment: fixed;
    }}

    </style>
    """,
    unsafe_allow_html=True
)

# Cargamos la hoja "base de datos " del archivo Excel.
# header=0 indica que los nombres de las columnas se encuentran en la primera fila.
datos = pd.read_excel(
    "base de datos .xlsx",
    sheet_name="Tabla",
    header=0
)


