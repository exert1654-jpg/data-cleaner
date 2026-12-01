import io
import re
import pandas as pd
import streamlit as st
from google import genai

# Configuración de la página
st.set_page_config(
    page_title="Limpiador y Analizador de Datos",
    page_icon="📊",
    layout="wide"
)

st.title("📊 Limpiador y Analizador de Excel / CSV con IA")
st.markdown(
    "Sube tu archivo desordenado: la app detecta automáticamente si tiene valores separados por '|', "
    "texto concatenado en una columna, matriz cruzada o tabla normal, limpia y ordena los datos, "
    "y te deja descargar el archivo listo."
)

# --- BARRA LATERAL: CONFIGURACIÓN ---
with st.sidebar:
    st.header("⚙️ Opciones de Limpieza")

    modo_deteccion = st.selectbox(
        "Modo de estructura",
        [
            "Detección automática (recomendado)",
            "Forzar: Valores separados por '|' en celdas (ej. Category / Amount)",
            "Forzar: Texto concatenado en una columna (Name / Address / Age / Gender)",
            "Forzar: Matriz cruzada (Segmento / Ship Mode / Order ID)",
            "Forzar: Tabla normal (limpieza estándar)"
        ]
    )

    ordenar_auto_az = st.checkbox(
        "Ordenar automáticamente de la A a la Z",
        value=True,
        help="Desmárcalo si prefieres mantener el orden original de las filas/facturas."
    )

    eliminar_filas_vacias = st.checkbox("Eliminar filas completamente vacías", value=True)
    eliminar_duplicados = st.checkbox("Eliminar filas duplicadas", value=True)
    limpiar_espacios = st.checkbox("Quitar espacios extra y saltos de línea en textos", value=True)

    estilo_mayusculas = st.selectbox(
        "Formato de mayúsculas en textos",
        [
            "No modificar",
            "Tipo Título (Ej: Juan Pérez)",
            "Todo minúsculas (ej: juan pérez)",
            "TODO MAYÚSCULAS (EJ: JUAN PÉREZ)"
        ],
        index=1
    )

    normalizar_columnas = st.checkbox(
        "Normalizar nombres de columnas (minúsculas y sin espacios)",
        value=False
    )

    unificar_fechas = st.checkbox("Detectar y unificar formatos de fecha", value=True)
    formato_fecha_salida = st.selectbox(
        "Formato de fecha final",
        ["%Y-%m-%d (2026-11-30)", "%d/%m/%Y (30/11/2026)", "%d-%m-%Y (30-11-2026)"],
        disabled=not unificar_fechas
    )

    limpiar_numeros_texto = st.checkbox(
        "Limpiar números guardados como texto (ej. '$ 1.250,50' o '1,250.50')",
        value=False
    )

    rellenar_nulos = st.selectbox(
        "¿Qué hacer con celdas vacías?",
        [
            "Dejar como están",
            "Rellenar textos con 'Sin dato' y números con 0",
            "Eliminar filas con algún dato faltante"
        ]
    )

    st.divider()
    st.header("🤖 Análisis con IA (Opcional)")
    api_key = st.text_input(
        "API Key de Google Gemini (Gratis)",
        type="password",
        help="Obtén una gratis en Google AI Studio (aistudio.google.com)"
    )


# --- FUNCIONES AUXILIARES ---
def leer_crudo_sin_encabezado(archivo, max_filas=15):
    nombre = archivo.name.lower()
    if nombre.endswith(".csv"):
        try:
            archivo.seek(0)
            return pd.read_csv(archivo, encoding="utf-8", sep=None, engine="python", header=None, nrows=max_filas)
        except UnicodeDecodeError:
            archivo.seek(0)
            return pd.read_csv(archivo, encoding="latin-1", sep=None, engine="python", header=None, nrows=max_filas)
    elif nombre.endswith((".xlsx", ".xls")):
        archivo.seek(0)
        return pd.read_excel(archivo, header=None, nrows=max_filas)
    raise ValueError("Formato no soportado. Sube un archivo .csv, .xlsx o .xls.")


def cargar_archivo(archivo, sin_encabezado=False):
    nombre = archivo.name.lower()
    header_param = None if sin_encabezado else 0
    if nombre.endswith(".csv"):
        try:
            archivo.seek(0)
            return pd.read_csv(archivo, encoding="utf-8", sep=None, engine="python", header=header_param)
        except UnicodeDecodeError:
            archivo.seek(0)
            return pd.read_csv(archivo, encoding="latin-1", sep=None, engine="python", header=header_param)
    elif nombre.endswith((".xlsx", ".xls")):
        archivo.seek(0)
        return pd.read_excel(archivo, header=header_param)
    raise ValueError("Formato no soportado. Sube un archivo .csv, .xlsx o .xls.")


def detectar_estructura_automatica(archivo):
    """
    Detecta entre:
    - 'texto_concatenado': una columna con textos tipo 'Name ... Address ... Age ... Gender ...'
    - 'matriz': tabla cruzada tipo Segment / Ship Mode / Order ID
    - 'filas_delimitadas': tabla con múltiples valores separados por '|' en celdas
    - 'normal': tabla tabular estándar
    """
    try:
        muestra = leer_crudo_sin_encabezado(archivo, max_filas=15)
        if muestra.empty:
            return "normal"

        # 1. Texto concatenado en una columna
        cols_no_vacias = [c for c in muestra.columns if muestra[c].notna().any()]
        if len(cols_no_vacias) == 1:
            serie = muestra[cols_no_vacias[0]].dropna().astype(str).str.strip()
            patron_kv = re.compile(
                r"\bName\b.+\bAddress\b.+\bAge\b.+\bGender\b",
                re.IGNORECASE
            )
            if len(serie) >= 2 and serie.str.contains(patron_kv).mean() >= 0.5:
                return "texto_concatenado"

        # 2. Matriz cruzada
        if muestra.shape[0] >= 4 and muestra.shape[1] >= 3:
            texto_superior = " ".join(
                muestra.iloc[:3, :].fillna("").astype(str).values.flatten()
            ).lower()

            tiene_segment_o_ship = ("segment" in texto_superior) or ("ship mode" in texto_superior)
            tiene_total_col = "total" in " ".join(muestra.iloc[0, :].fillna("").astype(str).values).lower()

            col0 = muestra.iloc[2:, 0].dropna().astype(str).str.strip()
            tiene_order_ids = col0.str.contains(r"^[A-Za-z]{2}-\d{4}-\d+", regex=True).any()

            if (tiene_segment_o_ship and tiene_order_ids) or (tiene_total_col and tiene_order_ids):
                return "matriz"

        # 3. Celdas con valores separados por '|'
        if muestra.shape[0] >= 2 and muestra.shape[1] >= 2:
            cuerpo = muestra.iloc[1:, :].fillna("").astype(str)
            con_pipe = cuerpo.apply(lambda col: col.str.contains(r"\|", regex=True).any())
            if con_pipe.sum() >= 1:
                return "filas_delimitadas"

        return "normal"
    except Exception:
        return "normal"


def aplicar_formato_texto(valor, estilo):
    if pd.isna(valor):
        return valor
    texto = str(valor)
    if estilo == "Tipo Título (Ej: Juan Pérez)":
        return texto.title()
    elif estilo == "Todo minúsculas (ej: juan pérez)":
        return texto.lower()
    elif estilo == "TODO MAYÚSCULAS (EJ: JUAN PÉREZ)":
        return texto.upper()
    return texto


def transformar_filas_delimitadas(df_in):
    """
    Expande filas donde una o más columnas contienen valores separados por '|',
    emparejando los elementos 1 a 1 por posición y conservando el resto de columnas.
    """
    df = df_in.copy()
    cols_pipe = [
        col for col in df.columns
        if df[col].dropna().astype(str).str.contains(r"\|", regex=True).any()
    ]
    if not cols_pipe:
        return df, []

    filas_expandidas = []
    for _, row in df.iterrows():
        listas_por_col = {}
        max_len = 1
        for col in cols_pipe:
            val = row[col]
            if pd.isna(val):
                partes = []
            else:
                partes = [p.strip() for p in str(val).split("|")]
            listas_por_col[col] = partes
            if len(partes) > max_len:
                max_len = len(partes)

        for i in range(max_len):
            nueva_fila = {}
            for col in df.columns:
                if col in cols_pipe:
                    partes = listas_por_col[col]
                    nueva_fila[col] = partes[i] if i < len(partes) else None
                else:
                    nueva_fila[col] = row[col]
            filas_expandidas.append(nueva_fila)

    df_exp = pd.DataFrame(filas_expandidas, columns=df.columns)

    # Convertir a numérico las columnas expandidas que representen números
    cols_convertidas_num = []
    for col in cols_pipe:
        muestra = df_exp[col].dropna().astype(str).str.strip()
        if not muestra.empty:
            limpios_num = muestra.str.replace(",", "", regex=False)
            num_serie = pd.to_numeric(limpios_num, errors="coerce")
            if num_serie.notna().mean() >= 0.8:
                df_exp[col] = pd.to_numeric(
                    df_exp[col].astype(str).str.strip().str.replace(",", "", regex=False),
                    errors="coerce"
                )
                cols_convertidas_num.append(str(col))

    return df_exp, cols_pipe


def transformar_texto_concatenado_a_limpio(df_raw):
    cols_no_vacias = [c for c in df_raw.columns if df_raw[c].notna().any()]
    if not cols_no_vacias:
        raise ValueError("El archivo está vacío.")

    serie = df_raw[cols_no_vacias[0]].dropna().astype(str)
    patron = re.compile(
        r"Name\s+(?P<Name>.*?)\s+Address\s+(?P<Address>.*?)\s+Age\s+(?P<Age>\d+)\s+Gender\s+(?P<Gender>\S+)",
        re.IGNORECASE
    )

    registros = []
    for texto in serie:
        texto_limpio = " ".join(texto.split())
        match = patron.search(texto_limpio)
        if match:
            fila = match.groupdict()
            fila["Name"] = fila["Name"].strip()
            fila["Address"] = fila["Address"].strip()
            fila["Age"] = int(fila["Age"])
            fila["Gender"] = fila["Gender"].strip()
            registros.append(fila)

    if not registros:
        raise ValueError(
            "No se encontraron filas con el patrón 'Name ... Address ... Age ... Gender ...'."
        )

    return pd.DataFrame(registros, columns=["Name", "Address", "Age", "Gender"])


def transformar_matriz_a_limpio(df_raw):
    df = df_raw.copy()
    if len(df) < 3 or len(df.columns) < 2:
        raise ValueError("El archivo no tiene suficientes filas o columnas para el modo Matriz cruzada.")

    segmentos = df.iloc[0].ffill()
    modos_envio = df.iloc[1]
    col_id = df.columns[0]

    filas_datos = df.iloc[2:].copy()
    filas_datos = filas_datos[filas_datos[col_id].notna()]
    filas_datos[col_id] = filas_datos[col_id].astype(str).str.strip()
    filas_datos = filas_datos[filas_datos[col_id].str.contains(r"^[A-Za-z]{2}-\d{4}-\d+", regex=True)]

    registros = []
    for _, fila in filas_datos.iterrows():
        order_id = fila[col_id]
        for idx_col in range(1, len(df.columns)):
            col_name = df.columns[idx_col]
            seg_val = str(segmentos.iloc[idx_col]).strip() if pd.notna(segmentos.iloc[idx_col]) else ""
            ship_val = str(modos_envio.iloc[idx_col]).strip() if pd.notna(modos_envio.iloc[idx_col]) else ""

            if (
                "total" in seg_val.lower()
                or "total" in str(col_name).lower()
                or not ship_val
                or ship_val.lower() in ("none", "nan")
            ):
                continue

            valor_raw = fila.iloc[idx_col]
            if pd.isna(valor_raw) or str(valor_raw).strip() == "":
                continue

            valor_num = pd.to_numeric(str(valor_raw).replace(",", "").strip(), errors="coerce")
            if pd.notna(valor_num):
                registros.append({
                    "Segment": seg_val,
                    "Ship Mode": ship_val,
                    "OrderID": order_id,
                    "Sales": round(float(valor_num), 4)
                })

    return pd.DataFrame(registros, columns=["Segment", "Ship Mode", "OrderID", "Sales"])


def limpiar_columna_numerica(serie):
    if pd.api.types.is_numeric_dtype(serie):
        return serie, False

    muestra = serie.dropna().astype(str).head(30)
    if muestra.empty:
        return serie, False

    candidatos = muestra.str.replace(r"[$€£ARSU$s\s]", "", regex=True)
    convertidos_prueba = pd.to_numeric(candidatos.str.replace(",", "", regex=False), errors="coerce")
    if convertidos_prueba.notna().mean() < 0.7:
        return serie, False

    limpia = serie.astype(str).str.replace(r"[$€£ARSU$s\s]", "", regex=True)

    def parse_num(val):
        if val in ("", "nan", "None", "NaN"):
            return None
        if "," in val and "." in val:
            if val.rfind(",") > val.rfind("."):
                val = val.replace(".", "").replace(",", ".")
            else:
                val = val.replace(",", "")
        elif "," in val:
            partes = val.split(",")
            if len(partes) == 2 and len(partes[1]) in (1, 2):
                val = val.replace(",", ".")
            else:
                val = val.replace(",", "")
        return pd.to_numeric(val, errors="coerce")

    nueva_serie = limpia.apply(parse_num)
    if nueva_serie.notna().sum() > 0:
        return nueva_serie, True
    return serie, False


def unificar_fechas_en_columna(serie, formato_str):
    if pd.api.types.is_datetime64_any_dtype(serie):
        fechas = serie
    else:
        if not (pd.api.types.is_object_dtype(serie) or pd.api.types.is_string_dtype(serie)):
            return serie, False

        muestra = serie.dropna().astype(str).str.strip().head(30)
        if muestra.empty:
            return serie, False

        solo_numeros = muestra.str.fullmatch(r"\d+(\.\d+)?")
        if solo_numeros.mean() > 0.8:
            return serie, False

        fechas = pd.to_datetime(serie, errors="coerce", dayfirst=True)
        if fechas.notna().sum() < max(2, int(len(muestra) * 0.6)):
            fechas_alt = pd.to_datetime(serie, errors="coerce", dayfirst=False)
            if fechas_alt.notna().sum() > fechas.notna().sum():
                fechas = fechas_alt

        if fechas.notna().sum() < max(2, int(len(muestra) * 0.6)):
            return serie, False

    codigo_formato = formato_str.split(" ")[0]
    resultado = serie.copy().astype("object")
    mask = fechas.notna()
    resultado.loc[mask] = fechas.loc[mask].dt.strftime(codigo_formato)
    return resultado, True


def limpiar_dataframe(df_original, tipo_estructura):
    registro = []
    filas_iniciales = len(df_original)

    if tipo_estructura == "texto_concatenado":
        df_limpio = transformar_texto_concatenado_a_limpio(df_original)
        registro.append("Estructura detectada/aplicada: Texto concatenado -> columnas Name, Address, Age, Gender.")
    elif tipo_estructura == "matriz":
        df_limpio = transformar_matriz_a_limpio(df_original)
        registro.append("Estructura detectada/aplicada: Matriz cruzada -> Segment, Ship Mode, OrderID, Sales.")
        registro.append("Columnas de totales (como * Total) y celdas vacías omitidas.")
    else:
        df_limpio = df_original.copy()

        if eliminar_filas_vacias:
            antes = len(df_limpio)
            df_limpio = df_limpio.dropna(how="all")
            eliminadas = antes - len(df_limpio)
            if eliminadas > 0:
                registro.append(f"Se eliminaron {eliminadas} filas completamente vacías.")

        if tipo_estructura == "filas_delimitadas":
            df_limpio, cols_pipe = transformar_filas_delimitadas(df_limpio)
            if cols_pipe:
                registro.append(
                    f"Estructura detectada/aplicada: Valores separados por '|' expandidos en columnas: {', '.join(str(c) for c in cols_pipe)}."
                )
            else:
                registro.append("Estructura detectada/aplicada: Tabla normal.")
        else:
            registro.append("Estructura detectada/aplicada: Tabla normal.")

        if normalizar_columnas:
            df_limpio.columns = (
                df_limpio.columns.astype(str)
                .str.strip()
                .str.lower()
                .str.replace(r"[^\w\s]", "", regex=True)
                .str.replace(r"\s+", "_", regex=True)
            )
            registro.append("Nombres de columnas normalizados.")

        cols_fecha_actualizadas = []
        if unificar_fechas:
            for col in df_limpio.columns:
                nueva_col, es_fecha = unificar_fechas_en_columna(df_limpio[col], formato_fecha_salida)
                if es_fecha:
                    df_limpio[col] = nueva_col
                    cols_fecha_actualizadas.append(str(col))
            if cols_fecha_actualizadas:
                registro.append(f"Fechas unificadas en columnas: {', '.join(cols_fecha_actualizadas)}.")

        if limpiar_numeros_texto:
            cols_num_actualizadas = []
            for col in df_limpio.columns:
                if col in cols_fecha_actualizadas:
                    continue
                nueva_col, es_num = limpiar_columna_numerica(df_limpio[col])
                if es_num:
                    df_limpio[col] = nueva_col
                    cols_num_actualizadas.append(str(col))
            if cols_num_actualizadas:
                registro.append(f"Valores numéricos limpiados en columnas: {', '.join(cols_num_actualizadas)}.")

    if limpiar_espacios:
        cols_texto = df_limpio.select_dtypes(include=["object", "string"]).columns
        for col in cols_texto:
            df_limpio[col] = df_limpio[col].apply(
                lambda x: " ".join(str(x).replace("\r", " ").replace("\n", " ").split())
                if pd.notna(x) else x
            )
        if len(cols_texto) > 0:
            registro.append("Espacios innecesarios y saltos de línea eliminados en textos.")

    if tipo_estructura == "normal" and estilo_mayusculas != "No modificar":
        cols_texto = df_limpio.select_dtypes(include=["object", "string"]).columns
        cols_aplicadas = []
        for col in cols_texto:
            df_limpio[col] = df_limpio[col].apply(lambda x: aplicar_formato_texto(x, estilo_mayusculas))
            cols_aplicadas.append(str(col))
        if cols_aplicadas:
            registro.append(f"Formato '{estilo_mayusculas}' aplicado a: {', '.join(cols_aplicadas)}.")

    if eliminar_duplicados:
        antes = len(df_limpio)
        df_limpio = df_limpio.drop_duplicates()
        eliminadas = antes - len(df_limpio)
        if eliminadas > 0:
            registro.append(f"Se eliminaron {eliminadas} filas duplicadas.")

    if tipo_estructura not in ("matriz", "texto_concatenado"):
        if rellenar_nulos == "Rellenar textos con 'Sin dato' y números con 0":
            for col in df_limpio.columns:
                if pd.api.types.is_numeric_dtype(df_limpio[col]):
                    df_limpio[col] = df_limpio[col].fillna(0)
                else:
                    df_limpio[col] = df_limpio[col].fillna("Sin dato")
            registro.append("Celdas vacías rellenadas ('Sin dato' en texto / 0 en números).")
        elif rellenar_nulos == "Eliminar filas con algún dato faltante":
            antes = len(df_limpio)
            df_limpio = df_limpio.dropna()
            eliminadas = antes - len(df_limpio)
            registro.append(f"Se eliminaron {eliminadas} filas con algún dato faltante.")

    if not registro:
        registro.append("No se aplicaron cambios.")

    return df_limpio.reset_index(drop=True), registro, filas_iniciales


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
archivo_subido = st.file_uploader("Sube tu archivo (.csv, .xlsx o .xls)", type=["csv", "xlsx", "xls"])

if archivo_subido is not None:
    try:
        if modo_deteccion == "Detección automática (recomendado)":
            tipo_estructura = detectar_estructura_automatica(archivo_subido)
        elif modo_deteccion == "Forzar: Valores separados por '|' en celdas (ej. Category / Amount)":
            tipo_estructura = "filas_delimitadas"
        elif modo_deteccion == "Forzar: Texto concatenado en una columna (Name / Address / Age / Gender)":
            tipo_estructura = "texto_concatenado"
        elif modo_deteccion == "Forzar: Matriz cruzada (Segmento / Ship Mode / Order ID)":
            tipo_estructura = "matriz"
        else:
            tipo_estructura = "normal"

        sin_encabezado = tipo_estructura in ("matriz", "texto_concatenado")
        df_original = cargar_archivo(archivo_subido, sin_encabezado=sin_encabezado)
        df_limpio, registro_cambios, filas_orig = limpiar_dataframe(df_original, tipo_estructura)

        st.subheader("1. Ordenar y revisar resultados")

        if tipo_estructura == "matriz":
            cols_defecto = [c for c in ["Segment", "Ship Mode", "OrderID"] if c in df_limpio.columns]
        elif tipo_estructura == "texto_concatenado":
            cols_defecto = ["Name"] if "Name" in df_limpio.columns else []
        elif tipo_estructura == "filas_delimitadas":
            cols_defecto = []
        else:
            cols_texto = list(df_limpio.select_dtypes(include=["object", "string"]).columns)
            cols_defecto = cols_texto[:2] if cols_texto else [list(df_limpio.columns)[0]]

        col1, col2 = st.columns([2, 1])
        with col1:
            columnas_orden_az = st.multiselect(
                "Columnas para ordenar de la A a la Z (en orden de prioridad):",
                options=list(df_limpio.columns),
                default=cols_defecto if ordenar_auto_az else []
            )
        with col2:
            ascendente = st.radio(
                "Dirección:",
                ["Ascendente (A-Z / 0-9)", "Descendente (Z-A / 9-0)"],
                horizontal=True
            )

        if columnas_orden_az:
            df_limpio = df_limpio.sort_values(
                by=columnas_orden_az,
                ascending=(ascendente == "Ascendente (A-Z / 0-9)"),
                na_position="last"
            ).reset_index(drop=True)
            registro_cambios.append(
                f"Ordenado ({'A-Z' if ascendente == 'Ascendente (A-Z / 0-9)' else 'Z-A'}) por: {', '.join(columnas_orden_az)}."
            )

        m1, m2, m3 = st.columns(3)
        m1.metric("Filas originales", filas_orig)
        m2.metric("Filas limpias", len(df_limpio), delta=len(df_limpio) - filas_orig)
        m3.metric("Columnas", df_limpio.shape[1])

        with st.expander("📋 Ver registro de limpieza aplicado", expanded=True):
            for paso in registro_cambios:
                st.write(f"- {paso}")

        resumen_estadistico = df_limpio.describe(include="all").transpose()

        tab1, tab2, tab3 = st.tabs(["✅ Datos Limpios", "📈 Estadísticas", "🔍 Datos Originales"])
        with tab1:
            st.dataframe(df_limpio, use_container_width=True)
        with tab2:
            st.dataframe(resumen_estadistico, use_container_width=True)
        with tab3:
            st.dataframe(df_original, use_container_width=True)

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
            st.info(
                "Ingresa tu API Key gratuita de Google Gemini en la barra lateral izquierda "
                "si deseas un análisis redactado por IA."
            )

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
