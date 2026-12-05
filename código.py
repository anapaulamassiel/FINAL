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
import streamlit as st
from streamlit_option_menu import option_menu


# ------------------------------------------------------------
# 2. CONFIGURACIÓN GENERAL DE LA PÁGINA
# ------------------------------------------------------------

st.set_page_config(
  page_title="Buscador de cursos FCAC 2026-2",
  page_icon="👩🏽‍💻",
  layout="wide")

# Título de la página
st.title("Buscador de cursos FCAC 2026-2")
st.write("Encuentra tus cursos, docentes y horarios de la Facultad de Ciencias y Artes de la Comunicación.")



# ---------- 3. LEER LA BASE DE DATOS ----------
ARCHIVO = "base de datos .xlsx"                       
hojas = pd.ExcelFile(ARCHIVO).sheet_names            
datos = pd.read_excel(ARCHIVO, sheet_name=hojas[0])  
# la primera hoja tiene los cursos

# Nombres de las columnas tal como están en el Excel (algunas tienen un espacio al final)
COL_CODIGO = "nombre de curso"
COL_ESPECIALIDAD = "especialidad "
COL_PRACTICA = "clase práctica"
COL_JP = "jp "
COL_HORARIO_JP = "horario "     

# Columnas que tienen un valor por cada docente, separados por comas
COLUMNAS_DOCENTE = ["docente", "horario", "calificación docente", "promedio ", "correo docente", "foto profesor"]

# Diccionario: lo que ve el usuario : cómo está escrito en el Excel
ESPECIALIDADES = {
    "Comunicación Audiovisual": "audiovisual",
    "Comunicación para el Desarrollo": "comdes",
    "Periodismo": "periodismo",
    "Publicidad": "publicidad",
}
NIVELES_VALIDOS = [5, 6, 7, 8, 9, 10]


# Valores que significan "sin calificación" en el Excel
SIN_DATO = ["NT", "NA", "-", "", "nan"]


# ---------- 4. PREGUNTA 1: ESPECIALIDAD ----------
st.header("1. Tu especialidad")
# selectbox solo muestra opciones válidas, así el usuario no puede escribir una especialidad que no esté en el diccionario
especialidad_elegida = st.selectbox("¿Cuál es tu especialidad?", list(ESPECIALIDADES.keys()))
especialidad_excel = ESPECIALIDADES[especialidad_elegida]   
# responderá según a la información disponible del Excel


# ---------- 5. PREGUNTA 2: NIVEL O NIVELES ----------
st.header("2. Tu nivel")
# multiselect permite elegir uno o varios niveles
niveles_elegidos = st.multiselect("¿En qué nivel(es) estás?", NIVELES_VALIDOS, default=[5])

# Si el usuario borró todos los niveles, detenemos la página hasta que elija uno
if len(niveles_elegidos) == 0:
    st.warning("Elige al menos un nivel.")
    st.stop()



# ---------- 5. FILTRAR LOS CURSOS ----------

filas_elegidas = []   
# aquí guardaremos los números de fila de los cursos que sirven

for indice, fila in datos.iterrows():                      # recorremos cada curso del Excel
    especialidad_curso = str(fila[COL_ESPECIALIDAD]).strip()

    # ¿El curso es de mi especialidad o es común para todos?
    es_de_mi_especialidad = especialidad_curso == especialidad_excel or especialidad_curso == "todos"

    # ¿El curso es de alguno de mis niveles?
    if "nivel" in datos.columns:                            # solo si el Excel ya tiene la columna "nivel"
        niveles_curso = str(fila["nivel"]).split(",")       # un curso puede tener varios niveles: "7, 8"
        es_de_mi_nivel = False
        for nivel in niveles_curso:
            nivel = nivel.strip().replace(".0", "")         # "5.0" -> "5"
            if nivel.isdigit() and int(nivel) in niveles_elegidos:
                es_de_mi_nivel = True
    else:
        es_de_mi_nivel = True                               # sin columna "nivel" se muestran todos

    # El curso se muestra si cumple las dos condiciones a la vez
    if es_de_mi_especialidad and es_de_mi_nivel:
        filas_elegidas.append(indice)

cursos_filtrados = datos.loc[filas_elegidas]   # tabla solo con los cursos que cumplen

# Aviso si el Excel todavía no tiene la columna "nivel"
if "nivel" not in datos.columns:
    st.info("Tu Excel aún no tiene la columna 'nivel', por eso se muestran los cursos de todos los niveles.")


