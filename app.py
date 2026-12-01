import streamlit as st
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from datetime import datetime, date
from io import BytesIO
import hashlib
import gspread

st.set_page_config(page_title="Extractor de materiales - Tingo María", page_icon="🧰", layout="wide")

HOJA_ORIGEN_PREDETERMINADA = "11-12-13-14 Actividad CP "
FILA_ENCABEZADOS = 5
PRIMERA_FILA_DATOS = 6

# Columnas de materiales del archivo Tingo María:
# Electrocentro: CB:CU (80 a 99)
# Menudos GlobalEnergy: CW:EL (101 a 142)
COLUMNAS_ELECTROCENTRO = range(80, 100)
COLUMNAS_GLOBAL_MICHA = range(101, 143)
COLUMNAS_PRECINTOS = set()  # Las cantidades de precintos ya están en las columnas CT y CU

COLUMNAS_SALIDA = [
    "unidad_negocio", "periodo", "fecha", "suministro", "cuadrilla", "sector",
    "material electrocentro", "cantidad",
    "material menudos global micha", "cantidad menudos",
    "hoja_origen",
]


def texto_limpio(valor):
    if valor is None:
        return ""
    return " ".join(str(valor).replace("\n", " ").split()).strip()


def tiene_valor(valor):
    if valor is None:
        return False
    if isinstance(valor, str):
        return bool(valor.strip())
    if isinstance(valor, (int, float)):
        return valor != 0
    return True


def cantidad_material(columna, valor):
    # FZ y GA contienen códigos/números de identificación del precinto,
    # por lo que en el detalle se registra una unidad por cada precinto.
    if columna in COLUMNAS_PRECINTOS:
        return 1
    if isinstance(valor, (int, float)):
        return valor
    try:
        return float(str(valor).replace(",", "").strip())
    except (TypeError, ValueError):
        return valor


def extraer_materiales(archivo, nombre_hoja, periodo_digitado):
    archivo.seek(0)
    es_xlsm = archivo.name.lower().endswith(".xlsm")
    libro = load_workbook(archivo, data_only=True, read_only=True, keep_vba=es_xlsm)

    if nombre_hoja not in libro.sheetnames:
        libro.close()
        raise ValueError(f"No se encontró la hoja '{nombre_hoja}'.")

    hoja = libro[nombre_hoja]
    encabezados_electro = [
        (col, texto_limpio(hoja.cell(FILA_ENCABEZADOS, col).value))
        for col in COLUMNAS_ELECTROCENTRO
        if texto_limpio(hoja.cell(FILA_ENCABEZADOS, col).value)
    ]
    encabezados_menudos = [
        (col, texto_limpio(hoja.cell(FILA_ENCABEZADOS, col).value))
        for col in COLUMNAS_GLOBAL_MICHA
        if texto_limpio(hoja.cell(FILA_ENCABEZADOS, col).value)
    ]

    registros = []
    filas_vacias_consecutivas = 0
    # La hoja puede reportar más de un millón de filas por formato residual.
    # Se detiene después de 50 filas consecutivas sin datos, evitando recorrerlas todas.
    for fila in hoja.iter_rows(min_row=PRIMERA_FILA_DATOS, max_col=247, values_only=True):
        fecha = fila[1]       # B
        suministro = fila[4]  # E
        cuadrilla = fila[7]   # H
        sector = fila[8]      # I

        fila_con_datos = any(v is not None and str(v).strip() for v in (fila[0], fecha, suministro, cuadrilla, sector))
        if not fila_con_datos:
            filas_vacias_consecutivas += 1
            if filas_vacias_consecutivas >= 50:
                break
            continue
        filas_vacias_consecutivas = 0

        materiales_electro = []
        for col, nombre in encabezados_electro:
            valor = fila[col - 1]
            if tiene_valor(valor):
                materiales_electro.append((nombre, cantidad_material(col, valor)))

        materiales_menudos = []
        for col, nombre in encabezados_menudos:
            valor = fila[col - 1]
            if tiene_valor(valor):
                materiales_menudos.append((nombre, cantidad_material(col, valor)))

        if not materiales_electro and not materiales_menudos:
            continue

        # Se replica el orden del Libro1: una fila por posición de material,
        # emparejando ambos grupos y dejando vacío el grupo que tenga menos ítems.
        cantidad_filas = max(len(materiales_electro), len(materiales_menudos))
        for indice in range(cantidad_filas):
            nombre_e, cantidad_e = materiales_electro[indice] if indice < len(materiales_electro) else (None, None)
            nombre_m, cantidad_m = materiales_menudos[indice] if indice < len(materiales_menudos) else (None, None)
            registros.append({
                "unidad_negocio": "Tingo Maria",
                "periodo": int(periodo_digitado),
                "fecha": fecha,
                "suministro": suministro,
                "cuadrilla": cuadrilla,
                "sector": sector,
                "material electrocentro": nombre_e,
                "cantidad": cantidad_e,
                "material menudos global micha": nombre_m,
                "cantidad menudos": cantidad_m,
                "hoja_origen": nombre_hoja,
            })

    libro.close()
    detalle = pd.DataFrame(registros, columns=COLUMNAS_SALIDA)

    def resumen(col_material, col_cantidad, nombre_cantidad):
        if detalle.empty:
            return pd.DataFrame(columns=["material", nombre_cantidad])
        datos = detalle.loc[detalle[col_material].notna() & (detalle[col_material].astype(str).str.strip() != ""), [col_material, col_cantidad]].copy()
        datos[col_cantidad] = pd.to_numeric(datos[col_cantidad], errors="coerce").fillna(0)
        return (datos.groupby(col_material, as_index=False)[col_cantidad]
                .sum().rename(columns={col_material: "material", col_cantidad: nombre_cantidad})
                .sort_values("material").reset_index(drop=True))

    resumen_electro = resumen("material electrocentro", "cantidad", "cantidad total")
    resumen_menudos = resumen("material menudos global micha", "cantidad menudos", "cantidad total")
    return detalle, resumen_electro, resumen_menudos


def dar_formato(hoja, anchos=None):
    azul = "17365D"
    borde = Side(style="thin", color="B7C9D6")
    for celda in hoja[1]:
        celda.font = Font(bold=True, color="FFFFFF")
        celda.fill = PatternFill("solid", fgColor=azul)
        celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        celda.border = Border(bottom=borde)
    hoja.freeze_panes = "A2"
    if hoja.max_row > 1 and hoja.max_column > 0:
        hoja.auto_filter.ref = hoja.dimensions
    hoja.row_dimensions[1].height = 32
    if anchos:
        for columna, ancho in anchos.items():
            hoja.column_dimensions[columna].width = ancho
    for fila in hoja.iter_rows(min_row=2):
        for celda in fila:
            celda.alignment = Alignment(vertical="center", wrap_text=True)
            if celda.row % 2 == 0:
                celda.fill = PatternFill("solid", fgColor="F3F7FA")


def generar_excel(detalle, electro, menudos):
    salida = BytesIO()
    libro = Workbook()

    hojas = [
        ("Detalle materiales", detalle, {"A": 16, "B": 12, "C": 21, "D": 14, "E": 12,
                                         "F": 16, "G": 38, "H": 12, "I": 48, "J": 16, "K": 32}),
        ("Resumen Electrocentro", electro, {"A": 62, "B": 20}),
        ("Resumen Global Micha", menudos, {"A": 70, "B": 20}),
    ]
    for indice, (nombre, datos, anchos) in enumerate(hojas):
        ws = libro.active if indice == 0 else libro.create_sheet()
        ws.title = nombre
        encabezados = COLUMNAS_SALIDA if nombre == "Detalle materiales" else list(datos.columns)
        ws.append(encabezados)
        for registro in datos.itertuples(index=False, name=None):
            # Convertir valores faltantes (NaN/NaT/None) en celdas realmente vacías.
            fila_excel = []
            for valor in registro:
                if pd.isna(valor):
                    fila_excel.append(None)
                else:
                    fila_excel.append(valor)
            ws.append(fila_excel)
        dar_formato(ws, anchos)
        if nombre == "Detalle materiales":
            # Mantener fecha y hora tal como se visualiza en la tabla de referencia.
            for celda in ws["C"][1:]:
                if isinstance(celda.value, (datetime, date)):
                    celda.number_format = "yyyy-mm-dd hh:mm:ss"
            for celda in ws["B"][1:]:
                celda.number_format = "0"
        else:
            for celda in ws["B"][1:]:
                celda.number_format = "#,##0.####"

    libro.save(salida)
    salida.seek(0)
    return salida.getvalue()




# Configuración del destino Google Sheets
GOOGLE_SHEET_ID = "1gNq2nuNGfogcgcq7gsIqmQ5BZmMuWiSgAbDLpytJTIY"
GOOGLE_WORKSHEET_NAME = "MATERIALES"
GOOGLE_SHEETS_URL = (
    "https://docs.google.com/spreadsheets/d/"
    "1gNq2nuNGfogcgcq7gsIqmQ5BZmMuWiSgAbDLpytJTIY/"
    "edit?gid=1959921993#gid=1959921993"
)


def guardar_materiales_google_sheets(detalle, modo_guardado):
    """Agrega registros o reemplaza únicamente los del periodo seleccionado."""
    if detalle.empty:
        raise ValueError("No hay registros para guardar en Google Sheets.")

    if "gcp_service_account" not in st.secrets:
        raise RuntimeError(
            "No se encontraron las credenciales gcp_service_account en Streamlit Secrets. "
            "Configúralas en Settings > Secrets."
        )

    credenciales = dict(st.secrets["gcp_service_account"])
    cliente = gspread.service_account_from_dict(credenciales)
    documento = cliente.open_by_key(GOOGLE_SHEET_ID)
    try:
        hoja = documento.worksheet(GOOGLE_WORKSHEET_NAME)
    except gspread.WorksheetNotFound:
        hoja = documento.add_worksheet(
            title=GOOGLE_WORKSHEET_NAME, rows=1000, cols=len(COLUMNAS_SALIDA)
        )

    encabezados_existentes = hoja.row_values(1)

    if modo_guardado == "Reemplazar toda la hoja":
        # Reemplaza el contenido completo de MATERIALES y crea encabezados TM.
        hoja.clear()
        hoja.append_row(COLUMNAS_SALIDA, value_input_option="RAW")
    else:
        # En modo agregar, conserva datos y encabezados que ya existen.
        if not encabezados_existentes:
            hoja.append_row(COLUMNAS_SALIDA, value_input_option="RAW")
        else:
            encabezados_normalizados = list(encabezados_existentes[:len(COLUMNAS_SALIDA)])
            encabezados_esperados = list(COLUMNAS_SALIDA)

            # Huánuco puede usar "zona" y Tingo María usa "sector" en la columna F.
            # Se acepta cualquiera de los dos sin cambiar el encabezado existente.
            if len(encabezados_normalizados) >= 6:
                encabezados_normalizados[5] = "sector/zona"
                encabezados_esperados[5] = "sector/zona"

            if encabezados_normalizados != encabezados_esperados:
                raise ValueError(
                    "Los encabezados de MATERIALES no coinciden con el formato de 11 columnas. "
                    "Se acepta 'sector' o 'zona' en la columna F. No se agregaron datos."
                )

    filas = []
    for registro in detalle[COLUMNAS_SALIDA].itertuples(index=False, name=None):
        fila = []
        for valor in registro:
            if pd.isna(valor):
                fila.append("")
            elif isinstance(valor, (datetime, date, pd.Timestamp)):
                fila.append(valor.strftime("%Y-%m-%d %H:%M:%S"))
            else:
                fila.append(valor.item() if hasattr(valor, "item") else valor)
        filas.append(fila)

    # Inserta todas las filas juntas, respetando el orden exacto de COLUMNAS_SALIDA.
    if filas:
        hoja.append_rows(filas, value_input_option="USER_ENTERED")
    return len(filas)


st.title("🧰 Extracción de materiales – Tingo María")
st.write("Aplicativo de Tingo María. Extrae materiales de Electrocentro y GlobalEnergy desde la hoja 11-12-13-14 Actividad CP y genera el Excel con el formato TM.xlsx.")

with st.container(border=True):
    archivo = st.file_uploader("1. Carga el archivo de valorización", type=["xlsm", "xlsx"])
    if archivo:
        try:
            archivo.seek(0)
            libro_info = load_workbook(archivo, read_only=True, data_only=True, keep_vba=archivo.name.lower().endswith(".xlsm"))
            hojas = libro_info.sheetnames
            libro_info.close()
            indice = hojas.index(HOJA_ORIGEN_PREDETERMINADA) if HOJA_ORIGEN_PREDETERMINADA in hojas else 0
            hoja_seleccionada = st.selectbox("2. Hoja de origen", hojas, index=indice)
            periodo_digitado = st.text_input(
                "3. Digita el periodo (formato AAAAMM)",
                placeholder="Ejemplo: 202610",
                max_chars=6,
                help="Ingresa año y mes en seis dígitos, por ejemplo 202610 o 202611."
            ).strip()
            periodo_valido = (
                len(periodo_digitado) == 6
                and periodo_digitado.isdigit()
                and 1 <= int(periodo_digitado[4:6]) <= 12
            )
            if st.button("Extraer materiales", type="primary", use_container_width=True):
                if not periodo_valido:
                    st.error("Digita un periodo válido de seis dígitos, por ejemplo 202610 o 202611.")
                else:
                    with st.spinner("Extrayendo materiales de las actividades..."):
                        detalle, electro, menudos = extraer_materiales(archivo, hoja_seleccionada, periodo_digitado)
                        st.session_state["detalle_materiales"] = detalle
                        st.session_state["resumen_electro"] = electro
                        st.session_state["resumen_menudos"] = menudos
                        st.session_state["nombre_archivo"] = archivo.name
        except Exception as error:
            st.error(f"No se pudo procesar el archivo: {error}")

if "detalle_materiales" in st.session_state:
    detalle = st.session_state["detalle_materiales"]
    electro = st.session_state["resumen_electro"]
    menudos = st.session_state["resumen_menudos"]

    st.success(f"Extracción completada: {len(detalle):,} filas de detalle.")
    a, b, c = st.columns(3)
    a.metric("Filas de detalle", f"{len(detalle):,}")
    b.metric("Materiales Electrocentro", f"{len(electro):,}")
    c.metric("Materiales Global Micha", f"{len(menudos):,}")

    pestaña1, pestaña2, pestaña3 = st.tabs(["Detalle tipo Libro1", "Resumen Electrocentro", "Resumen Global Micha"])
    with pestaña1:
        st.dataframe(detalle, use_container_width=True, height=440, hide_index=True)
    with pestaña2:
        st.dataframe(electro, use_container_width=True, hide_index=True)
    with pestaña3:
        st.dataframe(menudos, use_container_width=True, hide_index=True)

    st.subheader("Almacenamiento en Google Sheets")
    st.caption("Destino: pestaña MATERIALES. Elige cómo deseas guardar los registros.")

    modo_guardado = st.radio(
        "Modo de almacenamiento",
        ["Reemplazar toda la hoja", "Agregar al final"],
        horizontal=True,
        help=(
            "Agregar: conserva todo lo existente y añade las nuevas filas. "
            "Reemplazar: elimina únicamente las filas cuyo periodo coincide con el periodo "
            "digitado y luego inserta los datos nuevos."
        )
    )
    if modo_guardado == "Agregar al final":
        st.info("Se conservará todo el contenido actual y los nuevos registros se añadirán al final.")
    else:
        st.warning(
            f"Se borrará todo el contenido actual de la pestaña MATERIALES "
            f"(incluidos los registros de todos los periodos) y se cargarán "
            f"{len(detalle):,} registros nuevos con sus encabezados."
        )
        confirmar_reemplazo = st.checkbox(
            "Confirmo que deseo reemplazar toda la hoja MATERIALES",
            key="confirmar_reemplazo_hoja"
        )

    huella = hashlib.sha256(
        (st.session_state.get("nombre_archivo", "") + "|" +
         modo_guardado + "|" + detalle.to_csv(index=False)).encode("utf-8")
    ).hexdigest()
    clave_guardado = "materiales_enviados_" + huella

    # El botón permanece visible aunque la misma extracción ya se haya enviado.
    # Así el usuario puede volver a ejecutar el guardado si lo necesita.
    if st.session_state.get(clave_guardado):
        st.info(
            "Esta extracción ya se guardó durante esta sesión. "
            "Si vuelves a pulsar el botón, se enviará nuevamente y podría duplicar registros "
            "cuando el modo sea «Agregar al final»."
        )

    puede_guardar = (modo_guardado == "Agregar al final") or st.session_state.get(
        "confirmar_reemplazo_hoja", False
    )
    if st.button(
        "☁️ Guardar en Google Sheets – MATERIALES",
        type="secondary",
        use_container_width=True,
        disabled=not puede_guardar
    ):
        try:
            with st.spinner("Conectando con Google Sheets y guardando los registros..."):
                total_guardado = guardar_materiales_google_sheets(detalle, modo_guardado)
            st.session_state[clave_guardado] = True
            if modo_guardado == "Agregar al final":
                st.success(f"Se agregaron {total_guardado:,} registros al final de MATERIALES.")
            else:
                st.success(
                    f"Se reemplazó toda la hoja MATERIALES. "
                    f"Se cargaron {total_guardado:,} registros nuevos."
                )
            st.markdown(f"[Abrir Google Sheets]({GOOGLE_SHEETS_URL})")
        except Exception as error:
            st.error(f"No se pudo guardar en Google Sheets: {error}")

    contenido = generar_excel(detalle, electro, menudos)
    nombre_salida = "Extraccion_Materiales_" + st.session_state["nombre_archivo"].rsplit(".", 1)[0] + ".xlsx"
    st.download_button("⬇️ Descargar Excel de materiales", data=contenido,
                       file_name=nombre_salida,
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       type="primary", use_container_width=True)

st.caption("Origen: hoja '11-12-13-14 Actividad CP '. Los materiales se extraen de las columnas CB:CU y CW:EL, según el formato TM.xlsx.")
