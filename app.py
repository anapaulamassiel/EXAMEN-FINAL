# ==========================================================
# BUSCADOR DE CURSOS FCAC 2026-2
# Flujo: especialidad -> nivel(es) -> lista de cursos -> código
#        -> docentes, horarios, ranking, jefes de práctica, gráficos
#        -> mapa de la facultad
# ==========================================================

# ---------- 1. LIBRERÍAS ----------
import streamlit as st                      # para crear la página web
import pandas as pd                         # para leer y manejar el Excel
import matplotlib.pyplot as plt             # para los gráficos de pastel
import folium                               # para el mapa interactivo
from streamlit_folium import st_folium      # para mostrar el mapa de folium dentro de streamlit

# Título de la página
st.title("Buscador de cursos FCAC 2026-2")
st.write("Encuentra tus cursos, docentes y horarios de la Facultad de Ciencias y Artes de la Comunicación.")


# ---------- 2. LEER LA BASE DE DATOS ----------
ARCHIVO = "base_de_datos.xlsx"                       # el Excel debe estar en GitHub junto a este archivo
hojas = pd.ExcelFile(ARCHIVO).sheet_names            # lista con los nombres de las hojas del Excel
datos = pd.read_excel(ARCHIVO, sheet_name=hojas[0])  # la primera hoja tiene los cursos

# Nombres de las columnas tal como están en el Excel (algunas tienen un espacio al final)
COL_CODIGO = "nombre de curso"
COL_ESPECIALIDAD = "especialidad "
COL_PRACTICA = "clase práctica"
COL_JP = "jp "
COL_HORARIO_JP = "horario "      # horario de práctica (con espacio al final)

# Columnas que tienen un valor por cada docente, separados por comas
COLUMNAS_DOCENTE = ["docente", "horario", "calificación docente", "promedio ", "correo docente", "foto profesor"]

# Columnas de los pesos de evaluación (también separadas por comas, una por docente)
COLUMNAS_PESOS = ["peso pc", "peso entregas", "peso parcial", "peso final"]
ETIQUETAS_PESOS = ["Prácticas (PC)", "Entregas / trabajos", "Parcial", "Final"]
COLORES_PESOS = ["#4C78A8", "#F58518", "#54A24B", "#E45756"]   # mismos colores en todos los gráficos

# Diccionario: lo que ve el usuario -> cómo está escrito en el Excel
ESPECIALIDADES = {
    "Comunicación Audiovisual": "audiovisual",
    "Comunicación para el Desarrollo": "comdes",
    "Periodismo": "periodismo",
    "Publicidad": "publicidad",
}
NIVELES_VALIDOS = [5, 6, 7, 8, 9, 10]

# Valores que significan "sin calificación" en el Excel
SIN_DATO = ["NT", "NA", "-", "", "nan"]


# ---------- 3. PREGUNTA 1: ESPECIALIDAD ----------
st.header("1. Tu especialidad")
# selectbox solo muestra opciones válidas, así el usuario no puede escribir una especialidad incorrecta
especialidad_elegida = st.selectbox("¿Cuál es tu especialidad?", list(ESPECIALIDADES.keys()))
especialidad_excel = ESPECIALIDADES[especialidad_elegida]   # traducimos al texto del Excel


# ---------- 4. PREGUNTA 2: NIVEL O NIVELES ----------
st.header("2. Tu nivel")
# multiselect permite elegir uno o varios niveles
niveles_elegidos = st.multiselect("¿En qué nivel(es) estás?", NIVELES_VALIDOS, default=[5])

# Si el usuario borró todos los niveles, detenemos la página hasta que elija uno
if len(niveles_elegidos) == 0:
    st.warning("Elige al menos un nivel.")
    st.stop()


# ---------- 5. FILTRAR LOS CURSOS (for + if + and/or + in) ----------
filas_elegidas = []   # aquí guardaremos los números de fila de los cursos que sirven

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


# ---------- 6. LISTA DE CURSOS DISPONIBLES ----------
st.header("3. Cursos que puedes llevar")

if len(cursos_filtrados) == 0:
    st.warning("No se encontraron cursos para esa especialidad y nivel.")
    st.stop()

# Elegimos qué columnas mostrar en la lista (solo las que existen en el Excel)
columnas_lista = []
for columna in [COL_CODIGO, "nombre", "nivel", "tipo", "crédito", "curso requisito "]:
    if columna in cursos_filtrados.columns:
        columnas_lista.append(columna)

st.dataframe(cursos_filtrados[columnas_lista], hide_index=True)

# Guardamos los códigos válidos en una lista (para luego verificar con "in")
codigos_validos = []
for codigo in cursos_filtrados[COL_CODIGO]:
    codigos_validos.append(str(codigo).strip().upper())


# ---------- 7. PREGUNTA 3: CÓDIGO DEL CURSO ----------
st.header("4. Elige un curso")
codigo_escrito = st.text_input("Escribe el código del curso (ej. CCO202):").strip().upper()

# Streamlit vuelve a ejecutar el archivo cada vez que el usuario escribe,
# por eso la pregunta se "repite" sola hasta que el código sea válido
if codigo_escrito == "":
    st.info("Escribe un código de la lista de arriba.")
    st.stop()
elif codigo_escrito not in codigos_validos:
    st.error("Ese código no está en tu lista. Revisa e intenta de nuevo.")
    st.stop()


# ---------- 8. FICHA DEL CURSO ----------
# Buscamos la fila del curso elegido
for indice, fila in cursos_filtrados.iterrows():
    if str(fila[COL_CODIGO]).strip().upper() == codigo_escrito:
        curso = fila

st.subheader(codigo_escrito)
if "nombre" in datos.columns:
    st.write("**Curso:**", curso["nombre"])
st.write("**Tipo:**", curso["tipo"], " | **Créditos:**", curso["crédito"], " | **Requisito:**", curso["curso requisito "])
st.write("**Sumilla:**", curso["sumilla"])
if "silabo" in datos.columns and str(curso["silabo"]) not in SIN_DATO:
    st.link_button("📄 Ver sílabo (PDF)", str(curso["silabo"]))


# ---------- 9. SEPARAR LOS DATOS POR COMAS ----------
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


# ---------- 10. ARMAR UNA TABLA CON UN DOCENTE POR FILA ----------
tabla_docentes = []   # lista de diccionarios, uno por docente

for i in range(cantidad_docentes):
    docente = {}
    for columna in COLUMNAS_DOCENTE + COLUMNAS_PESOS:
        # si a una columna le faltan valores, ponemos "-" para que no haya error
        if i < len(listas[columna]):
            docente[columna] = listas[columna][i]
        else:
            docente[columna] = "-"

    # Convertimos la calificación a número; "NT" o "NA" quedan como 0 para el ranking
    calificacion = docente["calificación docente"]
    if calificacion not in SIN_DATO and calificacion.replace(".", "", 1).isdigit():
        docente["puntaje"] = float(calificacion)
    else:
        docente["puntaje"] = 0

    tabla_docentes.append(docente)

# Pasamos la lista a un DataFrame de pandas y lo ordenamos de mayor a menor calificación
tabla_docentes = pd.DataFrame(tabla_docentes)
tabla_docentes = tabla_docentes.sort_values("puntaje", ascending=False)


# ---------- 11. RANKING DE DOCENTES ----------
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


# ---------- 12. CLASE PRÁCTICA (if / elif / else) ----------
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
