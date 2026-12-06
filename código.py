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
ARCHIVO = "database.xlsx"                       
hojas = pd.ExcelFile(ARCHIVO).sheet_names            
datos = pd.read_excel(ARCHIVO, sheet_name=hojas[0])  
# la primera hoja tiene los cursos

# Nombres de las columnas tal como están en el Excel 
COL_CODIGO = "código"
COL_NOMBRE = "nombre"
COL_ESPECIALIDAD = "especialidad "
COL_PRACTICA = "clase práctica"
COL_JP = "jp "
COL_HORARIO_JP = "horario "     
COL_REQUISITO = "curso requisito "

# Columnas que tienen un valor por cada docente, separados por comas
COLUMNAS_DOCENTE = ["docente", "horario", "calificación docente", "promedio ", "correo docente", "foto profesor"]

# Columnas de los pesos de evaluación (también separadas por comas, una por docente)
COLUMNAS_PESOS = ["peso pc", "peso entregas", "peso parcial", "peso final"]
ETIQUETAS_PESOS = ["Prácticas (PC)", "Entregas / trabajos", "Parcial", "Final"]
COLORES_PESOS = ["#4C78A8", "#F58518", "#54A24B", "#E45756"]   # mismos colores en todos los gráficos

# Diccionario: lo que ve el usuario : cómo está escrito en el Excel
ESPECIALIDADES = {
    "Comunicación Audiovisual": "audiovisual",
    "Comunicación para el Desarrollo": "comdes",
    "Periodismo": "periodismo",
    "Publicidad": "publicidad",
}


# Valores que significan "sin calificación" en el Excel
SIN_DATO = ["NT", "NA", "-", "", "nan"]

# Diccionario para quitar tildes, útil para cuando el usuario escriba su output sobre nombres del curso que quiera llevar
TILDES = {"á": "a", "é": "e", "í": "i", "ó": "o", "ú": "u", "ü": "u"}

# Creamos una columna nueva "busqueda" con el código + el nombre del curso,
# todo en minúsculas y sin tildes. Sobre esta columna se harán las búsquedas.
textos_busqueda = []
for indice, fila in datos.iterrows():
    texto = str(fila[COL_CODIGO])
    if COL_NOMBRE in datos.columns:                 
        texto = texto + " " + str(fila[COL_NOMBRE])
    texto = texto.lower()                            # todo a minúsculas
    for letra in TILDES:                             # quitamos las tildes una por una
        texto = texto.replace(letra, TILDES[letra])
    textos_busqueda.append(texto)
datos["busqueda"] = textos_busqueda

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


# ---------- 8. PREGUNTA 3: BUSCAR EL CURSO (por código o por nombre) ----------

st.header("4. Elige un curso")
busqueda = st.text_input("Escribe el código o el nombre del curso (ej. 1CCO19 o pensamiento computacional):")

# Pasamos lo que escribió el usuario a minúsculas y sin tildes,
# así "Pensamiento", "PENSAMIENTO" y "pensamiento" se buscan igual
busqueda = busqueda.strip().lower()
for letra in TILDES:
    busqueda = busqueda.replace(letra, TILDES[letra])

# Streamlit vuelve a ejecutar el archivo cada vez que el usuario escribe,
# por eso la pregunta se repetirá sola hasta que la búsqueda sea válida
if busqueda == "":
    st.info("Escribe el código o parte del nombre de un curso de la lista de arriba.")
    st.stop()

# Buscamos el texto dentro de los cursos que el alumno puede llevar 
coincidencias = []
for indice, fila in cursos_filtrados.iterrows():
    if busqueda in fila["busqueda"]:
        coincidencias.append(indice)

if len(coincidencias) == 0:
    # No está en su lista: lo buscamos en TODA la base de datos para explicar por qué
    encontrados = []
    for indice, fila in datos.iterrows():
        if busqueda in fila["busqueda"]:
            encontrados.append(indice)

    if len(encontrados) == 0:
        st.error("No encontramos ningún curso con ese código o nombre. Revisa que esté bien escrito.")
    else:
        st.error("Ese curso existe, pero no está en tu lista:")
        for indice in encontrados:
            fila = datos.loc[indice]
            codigo = str(fila[COL_CODIGO]).strip().upper()
            especialidad_curso = str(fila[COL_ESPECIALIDAD]).strip()
            requisito = str(fila[COL_REQUISITO]).strip()
            # Mostramos el motivo según el caso
            if codigo in aprobados:
                st.write(f"- **{codigo}**: lo marcaste como aprobado.")
            elif especialidad_curso != especialidad_excel and especialidad_curso != "todos":
                st.write(f"- **{codigo}**: es de otra especialidad ({especialidad_curso}).")
            else:
                st.write(f"- **{codigo}**: aún no cumples el requisito ({requisito}). "
                         "Si ya lo aprobaste, márcalo en la pregunta 2.")
    st.stop()
elif len(coincidencias) == 1:
    # Un solo curso coincide: ese es el elegido
    indice_elegido = coincidencias[0]
else:
    # Si varios cursos coinciden, el usuario elige uno de la lista
    opciones = []
    for indice in coincidencias:
        fila = datos.loc[indice]
        if COL_NOMBRE in datos.columns:
            opciones.append(f"{fila[COL_CODIGO]} – {fila[COL_NOMBRE]}")
        else:
            opciones.append(str(fila[COL_CODIGO]))
    elegido = st.selectbox("Encontramos varios cursos, elige uno:", opciones)
    indice_elegido = coincidencias[opciones.index(elegido)]   # posición del curso elegido


# ---------- 9. FICHA DEL CURSO ----------
# Tomamos la fila del curso elegido en la búsqueda
curso = datos.loc[indice_elegido]
codigo_escrito = str(curso[COL_CODIGO]).strip().upper()

st.subheader(codigo_escrito)
if COL_NOMBRE in datos.columns:
    st.write("**Curso:**", curso[COL_NOMBRE])
st.write("**Tipo:**", curso["tipo"], " | **Créditos:**", curso["crédito"], " | **Requisito:**", curso[COL_REQUISITO])
st.write("**Sumilla:**", curso["sumilla"])
if "silabo" in datos.columns and str(curso["silabo"]) not in SIN_DATO:
    st.link_button("📄 Ver sílabo (PDF)", str(curso["silabo"]))

# ---------- 10. SEPARAR LOS DATOS POR COMAS ----------
# Ejemplo: "Ana, Jorge" -> ["Ana", "Jorge"]
# Cada posición de la lista corresponde al mismo docente en todas las columnas
listas = {}   # diccionario: nombre de columna -> lista de valores

for columna in COLUMNAS_DOCENTE + COLUMNAS_PESOS:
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
    for columna in COLUMNAS_DOCENTE + COLUMNAS_PESOS:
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

# ---------- 13. CLASE PRÁCTICA ----------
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

# ---------- 14. GRÁFICOS DE PASTEL: pesos de cada evaluación ----------
#Aplica para cursos con mas de un horario, no para los de un solo horario

st.header("7. ¿Cómo evalúa cada docente?")

tiene_pesos = False
for columna in COLUMNAS_PESOS:
    if columna in datos.columns:
        tiene_pesos = True

if tiene_pesos == False:
    st.info("Agrega al Excel las columnas 'peso pc', 'peso entregas', 'peso parcial' y 'peso final' para ver los gráficos.")
else:
    # Ordenamos los gráficos en filas de 3 (si hay menos de 3 docentes, una sola fila)
    if cantidad_docentes < 3:
        columnas_grafico = cantidad_docentes
    else:
        columnas_grafico = 3
    filas_grafico = (cantidad_docentes + columnas_grafico - 1) // columnas_grafico   # redondeo hacia arriba

    figura, ejes = plt.subplots(filas_grafico, columnas_grafico,
                                figsize=(4 * columnas_grafico, 4 * filas_grafico + 0.6), squeeze=False)

    numero = 0
    for indice, docente in tabla_docentes.iterrows():
        eje = ejes[numero // columnas_grafico][numero % columnas_grafico]   # fila y columna del gráfico
        valores = []
        colores = []
        # Solo dibujamos las evaluaciones que tienen peso mayor a 0 ("?" o vacío se ignoran)
        for j in range(len(COLUMNAS_PESOS)):
            peso = docente[COLUMNAS_PESOS[j]]
            if peso.replace(".", "", 1).isdigit() and float(peso) > 0:
                valores.append(float(peso))
                colores.append(COLORES_PESOS[j])

        if len(valores) > 0:
            eje.pie(valores, colors=colores, autopct="%1.0f%%", startangle=90,
                    textprops={"color": "white", "weight": "bold"})
        else:
            # Pastel gris para los horarios sin información
            eje.pie([1], colors=["#DDDDDD"])
            eje.text(0, 0, "Sin datos", ha="center", va="center", color="#555555")
        eje.set_title(f"{docente['horario']}\n{docente['docente']}", fontsize=9)
        numero = numero + 1

    # Ocultamos los espacios vacíos que sobran en la última fila
    while numero < filas_grafico * columnas_grafico:
        ejes[numero // columnas_grafico][numero % columnas_grafico].axis("off")
        numero = numero + 1

    # Leyenda con los mismos colores para todos los gráficos
    cuadros = []
    for j in range(len(ETIQUETAS_PESOS)):
        cuadros.append(plt.Rectangle((0, 0), 1, 1, color=COLORES_PESOS[j]))
    figura.legend(cuadros, ETIQUETAS_PESOS, loc="lower center", ncol=4)

    st.pyplot(figura)

# ---------- 15. MAPA DE LA FACULTAD ----------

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

