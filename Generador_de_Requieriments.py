import streamlit as st
import ast
import importlib
import os
import sys
import pkgutil

st.set_page_config(page_title="Generador de Requirements", page_icon="📦")

st.title("📦 Generador de requirements.txt")
st.write("Analiza un archivo o carpeta completa para generar un requirements.txt con versiones exactas.")


# ---- 1. Obtener librerías estándar ----
def obtener_librerias_estandar():
    std_libs = set(sys.builtin_module_names)
    for module_info in pkgutil.iter_modules():
        if module_info.module_finder is None:
            std_libs.add(module_info.name)
    return std_libs

librerias_estandar = obtener_librerias_estandar()


# ---- 2. Extraer importaciones de un archivo ----
def extraer_librerias_desde_codigo(code_text):
    try:
        tree = ast.parse(code_text)
    except:
        return set()
    libs = set()
    for node in ast.walk(tree):
        if isinstance(node, ast.Import):
            for n in node.names:
                libs.add(n.name.split('.')[0])
        elif isinstance(node, ast.ImportFrom):
            if node.module:
                libs.add(node.module.split('.')[0])
    return libs


# ---- 3. Analizar carpeta completa ----
def analizar_carpeta(path):
    librerias = set()
    for root, _, files in os.walk(path):
        for f in files:
            if f.endswith(".py"):
                with open(os.path.join(root, f), "r", encoding="utf-8", errors="ignore") as file:
                    librerias |= extraer_librerias_desde_codigo(file.read())
    return librerias


# ---- 4. Obtener versión instalada ----
def obtener_version(lib):
    try:
        mod = importlib.import_module(lib)
        return getattr(mod, "__version__", None)
    except:
        return None


# ---- 5. Interfaz ----
modo = st.radio("Selecciona el modo de análisis:", ["Archivo .py", "Carpeta completa"])

librerias_detectadas = set()
ruta_guardado = ""

# Modo archivo
if modo == "Archivo .py":
    archivo = st.file_uploader("Sube tu archivo .py", type=["py"])
    if archivo:
        code = archivo.read().decode("utf-8")
        librerias_detectadas = extraer_librerias_desde_codigo(code)

        ruta_guardado = st.text_input(
            "📁 Ingresa la carpeta donde guardar requirements.txt:",
            placeholder="Ejemplo: C:/Users/Juan/Desktop/MiProyecto"
        )

# Modo carpeta
else:
    carpeta = st.text_input("Ruta absoluta de la carpeta a analizar:")
    if carpeta and os.path.isdir(carpeta):
        librerias_detectadas = analizar_carpeta(carpeta)
        ruta_guardado = carpeta  # guardar directamente allí
    elif carpeta:
        st.error("❌ La ruta no existe")


# ---- 6. Procesar librerías y generar requirements ----
if librerias_detectadas:

    st.subheader("📚 Librerías encontradas (importadas en tu código):")
    st.write(", ".join(sorted(librerias_detectadas)))

    # Filtrar librerías estándar
    librerias_externas = [lib for lib in librerias_detectadas if lib not in librerias_estandar]

    st.subheader("📦 Librerías externas detectadas (para requirements.txt):")

    requirements = []

    for lib in sorted(librerias_externas):
        version = obtener_version(lib)
        if version:
            st.write(f"✔ **{lib}** → versión `{version}`")
            requirements.append(f"{lib}=={version}")
        else:
            st.write(f"⚠ **{lib}** → No instalada o sin __version__")
            requirements.append(lib)

    txt = "\n".join(requirements)

    # Guardar en la carpeta indicada
    if ruta_guardado:
        if os.path.isdir(ruta_guardado):
            path_final = os.path.join(ruta_guardado, "requirements.txt")
            with open(path_final, "w", encoding="utf-8") as f:
                f.write(txt)
            st.success(f"✔ Guardado en: {path_final}")
        else:
            st.warning("⚠ La ruta indicada no existe. El archivo se puede descargar manualmente.")

    st.subheader("📝 requirements.txt generado:")
    st.code(txt)

    st.download_button(
        label="📥 Descargar requirements.txt",
        data=txt,
        file_name="requirements.txt",
        mime="text/plain",
    )

else:
    st.info("Sube un archivo o ingresa la ruta de una carpeta para comenzar.")
