# ------------------------------------------------------------
# ENCUENTRA TU PRÓXIMOS CURSOS DE FACU
# Proyecto académico de Pensamiento Computacional
# Página web interactiva desarrollada con GitHub + Streamlit
# ------------------------------------------------------------

# ------------------------------------------------------------
# 1. IMPORTACIÓN DE LIBRERÍAS
# ------------------------------------------------------------

import matplotlib.pyplot as plt
import folium
import pandas as pd
import streamlit as st
from streamlit_folium import st_folium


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
COL_REQUISITO = "curso requisito "
# Columnas que tienen un valor por cada docente, separados por comas
COLUMNAS_DOCENTE = ["docente", "horario", "calificación docente", "promedio ", "correo docente", "foto profesor"]

# Diccionario: lo que ve el usuario : cómo está escrito en el Excel
ESPECIALIDADES = {
    "Comunicación Audiovisual": "audiovisual",
    "Comunicación para el Desarrollo": "comdes",
    "Periodismo": "periodismo",
    "Publicidad": "publicidad",
}


# Valores que significan "sin calificación" en el Excel
SIN_DATO = ["NT", "NA", "-", "", "nan"]


# ---------- 4. PREGUNTA 1: ESPECIALIDAD ----------
st.header("1. Tu especialidad")
# selectbox solo muestra opciones válidas, así el usuario no puede escribir una especialidad que no esté en el diccionario
especialidad_elegida = st.selectbox("¿Cuál es tu especialidad?", list(ESPECIALIDADES.keys()))
especialidad_excel = ESPECIALIDADES[especialidad_elegida]   
# responderá según a la información disponible del Excel


# ---------- 5. PREGUNTA 2: CURSOS QUE YA APROBASTE ----------
st.header("2. Cursos que ya aprobaste")

# Armamos la lista de todos los códigos posibles:
# los de la columna de cursos y también los que solo aparecen como requisito (ej. CCO131)
todos_los_codigos = []
for codigo in datos[COL_CODIGO]:
    codigo = str(codigo).strip().upper()
    if " " not in codigo and codigo not in todos_los_codigos:
        todos_los_codigos.append(codigo)

for requisito in datos[COL_REQUISITO]:
    for parte in str(requisito).split("/"):            # "CCE220 / 1CCE11" -> ["CCE220 ", " 1CCE11"]
        parte = parte.strip().upper()
        if parte != "-" and parte != "NAN" and " " not in parte and parte not in todos_los_codigos:
            todos_los_codigos.append(parte)

todos_los_codigos.sort()                                # orden alfabético para encontrarlos fácil

# multiselect permite marcar varios cursos a la vez
aprobados = st.multiselect("Marca los cursos que ya aprobaste:", todos_los_codigos)


# ---------- 6. FILTRAR LOS CURSOS ----------

filas_elegidas = []   
filas_especiales = []     
# aquí guardaremos los números de fila de los cursos que sí puedes llevar y los que tienen requisito pero escrito como texto

for indice, fila in datos.iterrows():                       # recorremos cada curso del Excel
    codigo = str(fila[COL_CODIGO]).strip().upper()
    especialidad_curso = str(fila[COL_ESPECIALIDAD]).strip()
    requisito = str(fila[COL_REQUISITO]).strip()

    # ¿El curso que deseo llevar es de mi especialidad o es común para todos?
    es_de_mi_especialidad = especialidad_curso == especialidad_excel or especialidad_curso == "todos"

    # ¿Ya aprobé este curso? Si es así, no lo muestro
    ya_aprobado = codigo in aprobados

    if es_de_mi_especialidad and not ya_aprobado:
        if requisito == "-" or requisito == "nan":
            # No tiene requisito: se puede llevar siempre
            filas_elegidas.append(indice)
        elif " " in requisito.replace(" / ", "/"):
            # Tiene espacios aunque quitemos los " / ": es un texto como "Todos los OE hasta 9no"
            filas_especiales.append(indice)
        else:
            # Uno o varios códigos separados por "/": revisamos que TODOS estén aprobados
            cumple_requisitos = True
            for parte in requisito.split("/"):
                if parte.strip().upper() not in aprobados:
                    cumple_requisitos = False
            if cumple_requisitos:
                filas_elegidas.append(indice)


# ---------- 6. LISTA DE CURSOS DISPONIBLES ----------
st.header("3. Cursos que puedes llevar")

if len(filas_elegidas) == 0 and len(filas_especiales) == 0:
    st.warning("No se encontraron cursos. Revisa tu especialidad o marca los cursos que ya aprobaste.")
    st.stop()

# Elegimos qué columnas mostrar en la lista (solo las que existen en el Excel)
columnas_lista = []
for columna in [COL_CODIGO, "nombre", "tipo", "crédito", COL_REQUISITO]:
    if columna in datos.columns:
        columnas_lista.append(columna)

st.write("✅ Cumples el requisito de estos cursos:")
st.dataframe(datos.loc[filas_elegidas][columnas_lista], hide_index=True)

if len(filas_especiales) > 0:
    st.write("⚠️ Estos cursos tienen un requisito especial. Verifica en tu plan de estudios si ya lo cumples:")
    st.dataframe(datos.loc[filas_especiales][columnas_lista], hide_index=True)

# Juntamos las dos listas: se puede consultar cualquiera de esos cursos
cursos_filtrados = datos.loc[filas_elegidas + filas_especiales]

# Guardamos los códigos válidos en una lista (para luego verificar con "in")
codigos_validos = []
for codigo in cursos_filtrados[COL_CODIGO]:
    codigos_validos.append(str(codigo).strip().upper())

    filas_jp = []
    # Recorremos según la cantidad de horarios de práctica
    for i in range(len(horarios_jp)):
        fila_jp = {"Horario de práctica": horarios_jp[i].strip()}
        # Si faltan datos en alguna columna, usamos "-"
        if i < len(jps):
            fila_jp["Jefe de práctica"] = jps[i].strip()
        else:
            fila_jp["Jefe de práctica"] = "-"
        if i < len(calificaciones_jp):
            fila_jp["Calificación JP"] = calificaciones_jp[i].strip()
        else:
            fila_jp["Calificación JP"] = "-"
        if i < len(correos_jp):
            fila_jp["Correo JP"] = correos_jp[i].strip()
        else:
            fila_jp["Correo JP"] = "-"
        filas_jp.append(fila_jp)
 
    st.dataframe(pd.DataFrame(filas_jp), hide_index=True)
elif practica == 0:
    st.write("Este curso no tiene clase práctica.")
else:
    st.write("No hay información de clase práctica para este curso.")
 
 
# ---------- 13. GRÁFICOS DE PASTEL: PESO DE LAS EVALUACIONES ----------
st.header("7. ¿Cómo evalúa cada docente?")
 
# Revisamos si el Excel ya tiene las columnas de pesos
tiene_pesos = False
for columna in COLUMNAS_PESOS:
    if columna in datos.columns:
        tiene_pesos = True
 
if tiene_pesos == False:
    st.info("Agrega al Excel las columnas 'peso pc', 'peso entregas', 'peso parcial' y 'peso final' para ver los gráficos.")
else:
    # Una figura con un gráfico de pastel por docente, uno al lado del otro
    figura, ejes = plt.subplots(1, cantidad_docentes, figsize=(4 * cantidad_docentes, 4.5), squeeze=False)
 
    numero = 0
    for indice, docente in tabla_docentes.iterrows():
        eje = ejes[0][numero]
        valores = []
        colores = []
        # Solo dibujamos las evaluaciones que tienen peso mayor a 0
        for j in range(len(COLUMNAS_PESOS)):
            peso = docente[COLUMNAS_PESOS[j]]
            if peso.replace(".", "", 1).isdigit() and float(peso) > 0:
                valores.append(float(peso))
                colores.append(COLORES_PESOS[j])
 
        if len(valores) > 0:
            eje.pie(valores, colors=colores, autopct="%1.0f%%", startangle=90,
                    textprops={"color": "white", "weight": "bold"})
        else:
            eje.text(0.5, 0.5, "Sin datos", ha="center")
            eje.axis("off")
        eje.set_title(f"{docente['horario']}\n{docente['docente']}", fontsize=9)
        numero = numero + 1
 
    # Leyenda con los mismos colores para todos los gráficos
    cuadros = []
    for j in range(len(ETIQUETAS_PESOS)):
        cuadros.append(plt.Rectangle((0, 0), 1, 1, color=COLORES_PESOS[j]))
    figura.legend(cuadros, ETIQUETAS_PESOS, loc="lower center", ncol=4)
 
    st.pyplot(figura)
 
 
# ---------- 14. MAPA DE LA FACULTAD ----------
st.header("8. Lugares importantes de la facultad")
 
if "ubicaciones" in hojas:                                       # solo si existe la hoja "ubicaciones"
    lugares = pd.read_excel(ARCHIVO, sheet_name="ubicaciones")
    st.dataframe(lugares.drop(columns=["latitud", "longitud"]), hide_index=True)
 
    # Centramos el mapa en el promedio de todas las coordenadas
    mapa = folium.Map(location=[lugares["latitud"].mean(), lugares["longitud"].mean()], zoom_start=18)
 
    # Un marcador con ventana emergente por cada lugar
    for indice, lugar in lugares.iterrows():
        texto_popup = (f"<b>{lugar['servicio']}</b><br>"
                       f"🕒 {lugar['horario de atención']}<br>"
                       f"☎️ {lugar['teléfono']} anexo {lugar['anexo']}<br>"
                       f"✉️ {lugar['correo']}")
        folium.Marker(
            location=[lugar["latitud"], lugar["longitud"]],
            popup=folium.Popup(texto_popup, max_width=250),
            tooltip=lugar["servicio"],
        ).add_to(mapa)
 
    st_folium(mapa, width=700, height=450)
else:
    st.info("Agrega al Excel una hoja llamada 'ubicaciones' para ver el mapa.")
 

