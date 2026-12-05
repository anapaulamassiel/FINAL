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


# ---------- 7. LISTA DE CURSOS DISPONIBLES ----------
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


# ---------- 8. PREGUNTA 3: CÓDIGO DEL CURSO ----------
st.header("4. Elige un curso")
codigo_escrito = st.text_input("Escribe el código del curso (ej. CCO202):").strip().upper()

# Streamlit vuelve a ejecutar el archivo cada vez que el usuario escribe,
# por eso la pregunta se "repite" sola hasta que el código sea válido
if codigo_escrito == "":
    st.info("Escribe un código de la lista de arriba.")
    st.stop()
elif codigo_escrito not in codigos_validos:
    # Buscamos el código en TODA la base de datos para explicar por qué no aparece en tu lista
    encontrado = False
    for indice, fila in datos.iterrows():
        if str(fila[COL_CODIGO]).strip().upper() == codigo_escrito:
            encontrado = True
            especialidad_curso = str(fila[COL_ESPECIALIDAD]).strip()
            requisito = str(fila[COL_REQUISITO]).strip()

# Mostramos el motivo según el caso
    if encontrado == False:
        st.error("Ese código no existe en la base de datos. Revisa que esté bien escrito.")
    elif codigo_escrito in aprobados:
        st.error("Marcaste este curso como aprobado, por eso no aparece en tu lista.")
    elif especialidad_curso != especialidad_excel and especialidad_curso != "todos":
        st.error(f"Ese curso es de otra especialidad ({especialidad_curso}).")
    else:
        st.error(f"Aún no cumples el requisito de este curso: {requisito}. "
                 "Si ya lo aprobaste, márcalo en la pregunta 2.")
    st.stop()

# ---------- 9. FICHA DEL CURSO ----------
# Buscamos la fila del curso elegido
for indice, fila in cursos_filtrados.iterrows():
    if str(fila[COL_CODIGO]).strip().upper() == codigo_escrito:
        curso = fila

st.subheader(codigo_escrito)
if "nombre" in datos.columns:
    st.write("**Curso:**", curso["nombre"])
st.write("**Tipo:**", curso["tipo"], " | **Créditos:**", curso["crédito"], " | **Requisito:**", curso[COL_REQUISITO])
st.write("**Sumilla:**", curso["sumilla"])
if "silabo" in datos.columns and str(curso["silabo"]) not in SIN_DATO:
    st.link_button("📄 Ver sílabo (PDF)", str(curso["silabo"]))

# ---------- 10. SEPARAR LOS DATOS POR COMAS ----------
# Ejemplo: "Ana, Jorge" -> ["Ana", "Jorge"]
# Cada posición de la lista corresponde al mismo docente en todas las columnas
listas = {}   # diccionario: nombre de columna -> lista de valores

for columna in COLUMNAS_DOCENTE:
    valores = []
    if columna in datos.columns:                 # solo si la columna existe en el Excel
        texto = str(curso[columna])
        if texto != "nan":                       # celda vacía
            for parte in texto.split(","):
                valores.append(parte.strip())    # quitamos los espacios de cada valor
    listas[columna] = valores

cantidad_docentes = len(listas["docente"])

if cantidad_docentes == 0:
    st.warning("⚠️ Este curso no tiene horarios disponibles en 2026-2.")
    st.stop()


# ---------- 11. ARMAR UNA TABLA CON UN DOCENTE POR FILA ----------
tabla_docentes = []   # lista de diccionarios, uno por docente

for i in range(cantidad_docentes):
    docente = {}
    for columna in COLUMNAS_DOCENTE:
        # si a una columna le faltan valores, ponemos "-" para que no haya error
        if i < len(listas[columna]):
            docente[columna] = listas[columna][i]
        else:
            docente[columna] = "-"

    # Convertimos la calificación a número; "NT" o "NA" o "-" quedan como 0 para el ranking
    calificacion = docente["calificación docente"]
    if calificacion not in SIN_DATO and calificacion.replace(".", "", 1).isdigit():
        docente["puntaje"] = float(calificacion)
    else:
        docente["puntaje"] = 0

    tabla_docentes.append(docente)

# Pasamos la lista a un DataFrame de pandas y lo ordenamos de mayor a menor calificación
tabla_docentes = pd.DataFrame(tabla_docentes)
tabla_docentes = tabla_docentes.sort_values("puntaje", ascending=False)


# ---------- 12. RANKING DE DOCENTES ----------
st.header("5. Docentes y horarios (ranking según encuesta docente)")

mejor = tabla_docentes.iloc[0]   # la primera fila es la de mayor calificación
if mejor["puntaje"] > 0:
    st.success(f"⭐ Mejor calificado: {mejor['docente']} – horario {mejor['horario']} ({mejor['calificación docente']})")
else:
    st.info("Ningún docente de este curso tiene calificación publicada (NT/NA).")

puesto = 1
for indice, docente in tabla_docentes.iterrows():
    st.markdown("---")
    st.markdown(f"**#{puesto} · {docente['docente']}**")

    # Foto del profesor (solo si hay un enlace)
    if docente["foto profesor"].startswith("http"):
        st.image(docente["foto profesor"], width=120)

    st.write("🕒 **Horario:**", docente["horario"])
    st.write("⭐ **Calificación docente:**", docente["calificación docente"])
    st.write("📊 **Promedio del ciclo pasado:**", docente["promedio "])
    st.write("✉️ **Correo:**", docente["correo docente"])
    puesto = puesto + 1

# ---------- 13. CLASE PRÁCTICA (if / elif / else) ----------
st.header("6. Clase práctica")
practica = curso[COL_PRACTICA]

if practica == 1:
    # Separamos jefes de práctica, horarios, calificaciones y correos por comas
    jps = str(curso[COL_JP]).split(",")
    horarios_jp = str(curso[COL_HORARIO_JP]).split(",")
    calificaciones_jp = str(curso["calificación jp"]).split(",")
    correos_jp = str(curso["correo jp"]).split(",")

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


# ---------- 14. MAPA DE LA FACULTAD ----------

st.header("8. Lugares importantes de la facultad")

#Leemos nuestra segunda base de datos de las ubicaciones/servicios de la facultad
lugares = pd.read_excel("ubicaciones.xlsx")

# Quitamos los espacios al inicio y final de los nombres de columnas ("latitud " -> "latitud")
lugares.columns = lugares.columns.str.strip()

# Nombres de columnas de tu Excel
COL_SERVICIO = "servicios de comunica"
COL_IMAGEN = "imagen"
COL_HORARIO = "horario de atención"
COL_ANEXO = "anexo"
COL_CORREO = "correo institucional"
COL_LATITUD = "latitud"
COL_LONGITUD = "longitud"
COL_UBICACIÓN = "ubicación"
COL_DESCRIPCION = "descripción"

# Diccionario: columna del Excel : texto que se verá en la ventana emergente
EMOJIS = {
    "horario de atención": "🕒 <b>Horario:</b>",
    "anexo": "☎️ <b>Anexo:</b>",
    "correo institucional": "✉️ <b>Correo:</b>",
    "ubicación": "📍 <b>Ubicación:</b>",
    "descripción": "📝",
}

# Creamos el mapa centrado en la Facultad de Comunicaciones (PUCP)
mapa = folium.Map(location=[-12.0688, -77.0808], zoom_start=17)

# Un marcador por cada servicio (bucle for)
for indice, lugar in lugares.iterrows():
    latitud = lugar["latitud"]
    longitud = lugar["longitud"]

    # Solo ponemos el marcador si la fila tiene coordenadas
    if not pd.isna(latitud) and not pd.isna(longitud):

        # dividimos entre 10 hasta que sea una coordenada válida (bucle while)
        while latitud < -90 or latitud > 90:
            latitud = latitud / 10
        while longitud < -180 or longitud > 180:
            longitud = longitud / 10

        #Añadimos el contenido de la ventana emergente
        texto_popup = f"<h4>🐦‍⬛ {lugar[COL_SERVICIO]}</h4>"

        # Foto del servicio (solo si hay un enlace)
        if str(lugar[COL_IMAGEN]).startswith("http"):
            texto_popup = texto_popup + f'<img src="{lugar[COL_IMAGEN]}" width="260" style="border-radius:8px;"><br><br>'

        # Agregamos cada dato con su emoji, solo si la celda no está vacía
        for columna in EMOJIS:
            if columna in lugares.columns and not pd.isna(lugar[columna]):
                texto_popup = texto_popup + f"{EMOJIS[columna]} {lugar[columna]}<br><br>"

        # Caja con barra de desplazamiento, por si la descripción es larga
        texto_popup = f'<div style="max-height:320px; overflow-y:auto; font-size:13px;">{texto_popup}</div>'

        # Marcador azul con un cuervo blanco adentro
        folium.Marker(
            location=[latitud, longitud],
            popup=folium.Popup(texto_popup, max_width=300),   # se abre al hacer clic
            tooltip=lugar[COL_SERVICIO],                      # se ve al pasar el mouse
            icon=folium.Icon(color="blue", icon="crow", prefix="fa", icon_color="white"),
        ).add_to(mapa)

# Mostramos el mapa dentro de la página
# returned_objects=[] evita que la página se recargue cada vez que se hace clic en el mapa
st_folium(mapa, width=700, height=500, returned_objects=[])

