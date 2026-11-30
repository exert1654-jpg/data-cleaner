import io
import os
import pandas as pd
import streamlit as st
from google import genai

# Configuración de la página
st.set_page_config(page_title="Limpiador y Analizador de Datos", page_icon="📊", layout="wide")

st.title("📊 Limpiador y Analizador de Excel / CSV con IA")
st.markdown("Sube tu archivo desordenado, aplica limpieza automática, obtén un análisis y descarga el resultado listo para usar.")

# --- BARRA LATERAL: CONFIGURACIÓN ---
with st.sidebar:
    st.header("⚙️ Opciones de Limpieza")
    eliminar_filas_vacias = st.checkbox("Eliminar filas completamente vacías", value=True)
    eliminar_duplicados = st.checkbox("Eliminar filas duplicadas", value=True)
    limpiar_espacios = st.checkbox("Quitar espacios extra en textos", value=True)
    normalizar_columnas = st.checkbox("Normalizar nombres de columnas (minúsculas y sin espacios)", value=False)
    rellenar_nulos = st.selectbox(
        "¿Qué hacer con celdas vacías?",
        ["Dejar como están (NaN)", "Rellenar textos con 'Sin dato' y números con 0", "Eliminar filas con algún dato faltante"]
    )

    st.divider()
    st.header("🤖 Análisis con IA (Opcional)")
    api_key = st.text_input(
        "API Key de Google Gemini (Gratis)",
        type="password",
        help="Obtén una gratis en Google AI Studio (aistudio.google.com)"
    )

# --- FUNCIONES AUXILIARES ---
def cargar_archivo(archivo):
    nombre = archivo.name.lower()
    if nombre.endswith(".csv"):
        # Intentar UTF-8 y si falla, usar Latin-1 (común en Excel en español)
        try:
            return pd.read_csv(archivo, encoding="utf-8")
        except UnicodeDecodeError:
            archivo.seek(0)
            return pd.read_csv(archivo, encoding="latin-1", sep=None, engine="python")
    elif nombre.endswith((".xlsx", ".xls")):
        return pd.read_excel(archivo)
    return None

def limpiar_dataframe(df):
    df_limpio = df.copy()
    registro = []

    filas_iniciales = len(df_limpio)

    # 1. Normalizar nombres de columnas
    if normalizar_columnas:
        df_limpio.columns = (
            df_limpio.columns.astype(str)
            .str.strip()
            .str.lower()
            .str.replace(" ", "_", regex=False)
        )
        registro.append("Nombres de columnas normalizados.")

    # 2. Quitar espacios extra en columnas de texto
    if limpiar_espacios:
        cols_texto = df_limpio.select_dtypes(include=["object", "string"]).columns
        for col in cols_texto:
            df_limpio[col] = df_limpio[col].apply(
                lambda x: " ".join(str(x).split()) if pd.notna(x) else x
            )
        registro.append("Espacios innecesarios eliminados en columnas de texto.")

    # 3. Eliminar filas completamente vacías
    if eliminar_filas_vacias:
        antes = len(df_limpio)
        df_limpio = df_limpio.dropna(how="all")
        eliminadas = antes - len(df_limpio)
        if eliminadas > 0:
            registro.append(f"Se eliminaron {eliminadas} filas completamente vacías.")

    # 4. Eliminar duplicados
    if eliminar_duplicados:
        antes = len(df_limpio)
        df_limpio = df_limpio.drop_duplicates()
        eliminadas = antes - len(df_limpio)
        if eliminadas > 0:
            registro.append(f"Se eliminaron {eliminadas} filas duplicadas.")

    # 5. Manejo de valores nulos
    if rellenar_nulos == "Rellenar textos con 'Sin dato' y números con 0":
        for col in df_limpio.columns:
            if pd.api.types.is_numeric_dtype(df_limpio[col]):
                df_limpio[col] = df_limpio[col].fillna(0)
            else:
                df_limpio[col] = df_limpio[col].fillna("Sin dato")
        registro.append("Valores vacíos rellenados ('Sin dato' / 0).")
    elif rellenar_nulos == "Eliminar filas con algún dato faltante":
        antes = len(df_limpio)
        df_limpio = df_limpio.dropna()
        eliminadas = antes - len(df_limpio)
        registro.append(f"Se eliminaron {eliminadas} filas incompletas.")

    if not registro:
        registro.append("No se aplicaron modificaciones estructurales.")

    return df_limpio, registro, filas_iniciales

def convertir_a_excel(df_datos, df_resumen):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_datos.to_excel(writer, index=False, sheet_name="Datos_Limpios")
        df_resumen.to_excel(writer, index=True, sheet_name="Resumen_Estadistico")
    return buffer.getvalue()

def analizar_con_ia(df, key):
    client = genai.Client(api_key=key)
    muestra = df.head(15).to_csv(index=False)
    info_columnas = str(df.dtypes)
    nulos = str(df.isnull().sum())

    prompt = f"""
    Eres un analista de datos experto. Analiza el siguiente resumen de un dataset ya limpio:
    
    Dimensiones: {df.shape[0]} filas y {df.shape[1]} columnas.
    Tipos de datos por columna:
    {info_columnas}
    
    Valores nulos restantes:
    {nulos}
    
    Primeras 15 filas en formato CSV:
    {muestra}
    
    Por favor entrega en español y de forma clara y concisa:
    1. De qué trata este conjunto de datos.
    2. 3 hallazgos o patrones clave que observes.
    3. Posibles anomalías o recomendaciones adicionales de mejora.
    """
    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=prompt,
    )
    return response.text

# --- INTERFAZ PRINCIPAL ---
archivo_subido = st.file_uploader("Sube tu archivo (.csv o .xlsx)", type=["csv", "xlsx", "xls"])

if archivo_subido is not None:
    try:
        df_original = cargar_archivo(archivo_subido)
        df_limpio, registro_cambios, filas_orig = limpiar_dataframe(df_original)

        # Opción para ordenar por una columna
        st.subheader("1. Ordenar y revisar resultados")
        col1, col2 = st.columns([2, 1])
        with col1:
            columna_orden = st.selectbox(
                "Ordenar tabla por columna (opcional):",
                ["(Sin ordenar)"] + list(df_limpio.columns)
            )
        with col2:
            ascendente = st.radio("Dirección:", ["Ascendente (A-Z / 0-9)", "Descendente (Z-A / 9-0)"], horizontal=True)

        if columna_orden != "(Sin ordenar)":
            df_limpio = df_limpio.sort_values(
                by=columna_orden,
                ascending=(ascendente == "Ascendente (A-Z / 0-9)"),
                na_position="last"
            )

        # Métricas rápidas
        m1, m2, m3 = st.columns(3)
        m1.metric("Filas originales", filas_orig)
        m2.metric("Filas limpias", len(df_limpio), delta=len(df_limpio) - filas_orig)
        m3.metric("Columnas", df_limpio.shape[1])

        with st.expander("📋 Ver registro de limpieza aplicado", expanded=True):
            for paso in registro_cambios:
                st.write(f"- {paso}")

        # Pestañas de visualización
        tab1, tab2, tab3 = st.tabs(["✅ Datos Limpios", "📈 Estadísticas", "🔍 Datos Originales"])
        with tab1:
            st.dataframe(df_limpio, use_container_width=True)
        with tab2:
            resumen_estadistico = df_limpio.describe(include="all").transpose()
            st.dataframe(resumen_estadistico, use_container_width=True)
        with tab3:
            st.dataframe(df_original, use_container_width=True)

        # Sección de IA
        st.subheader("2. Análisis Inteligente con IA")
        if api_key:
            if st.button("✨ Generar diagnóstico con Gemini"):
                with st.spinner("Analizando estructura y patrones de tus datos..."):
                    try:
                        analisis = analizar_con_ia(df_limpio, api_key)
                        st.markdown(analisis)
                    except Exception as e:
                        st.error(f"Error al conectar con la IA: {e}")
        else:
            st.info("Ingresa tu API Key gratuita de Google Gemini en la barra lateral izquierda si deseas un análisis redactado por IA.")

        # Sección de descarga
        st.subheader("3. Descargar archivo ordenado")
        d1, d2 = st.columns(2)
        with d1:
            excel_bytes = convertir_a_excel(df_limpio, resumen_estadistico)
            st.download_button(
                label="📥 Descargar Excel limpio (.xlsx)",
                data=excel_bytes,
                file_name="datos_limpios_ordenados.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
        with d2:
            csv_bytes = df_limpio.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                label="📥 Descargar CSV limpio (.csv)",
                data=csv_bytes,
                file_name="datos_limpios_ordenados.csv",
                mime="text/csv",
                use_container_width=True
            )

    except Exception as e:
        st.error(f"No se pudo procesar el archivo. Detalle del error: {e}")