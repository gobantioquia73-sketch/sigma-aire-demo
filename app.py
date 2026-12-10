
import streamlit as st
import pandas as pd
from pathlib import Path

# ==========================================
# CONFIGURACIÓN GENERAL
# ==========================================

# Enlace directo para el formulario: ?vista=tecnico
# Esto simplifica la navegación, NO sustituye la autenticación.
modo_tecnico = st.query_params.get("vista", "").lower() == "tecnico"

st.set_page_config(
    page_title="SIGMA-AIRE | Checklist técnico" if modo_tecnico else "SIGMA-AIRE | Gobernación de Antioquia",
    layout="wide",
    initial_sidebar_state="collapsed" if modo_tecnico else "expanded"
)

# ==========================================
# COLORES Y ESTILOS INSTITUCIONALES
# ==========================================

st.markdown("""
<style>

    /* FONDO GENERAL */
    .stApp {
        background-color: #F5F8F6;
        color: #24352B;
    }

    /* MENÚ LATERAL */
    [data-testid="stSidebar"] {
        background-color: #075B36;
    }

    [data-testid="stSidebar"] * {
        color: white;
    }

    /* BOTONES DEL MENÚ LATERAL */
    [data-testid="stSidebar"] .stButton button {
        width: 100%;
        background-color: transparent !important;
        color: #FFFFFF !important;
        border: 1px solid transparent !important;
        border-radius: 8px !important;
        padding: 12px 14px !important;
        text-align: left !important;
        justify-content: flex-start !important;
        box-shadow: none !important;
        transition: background-color 0.2s;
    }

    [data-testid="stSidebar"] .stButton button p {
        color: inherit !important;
        font-size: 14px;
    }

    /* EFECTO AL PASAR EL CURSOR */
    [data-testid="stSidebar"] .stButton button:hover {
        background-color: #187249 !important;
        color: white !important;
    }

    /* SECCIÓN ACTIVA */
    [data-testid="stSidebar"]
    button[data-testid="stBaseButton-primary"] {
        background-color: #A9D18E !important;
        color: #173F29 !important;
        border-left: 4px solid #FFFFFF !important;
        font-weight: 700 !important;
    }

    [data-testid="stSidebar"]
    button[data-testid="stBaseButton-primary"]:hover {
        background-color: #C0E2AA !important;
        color: #173F29 !important;
    }

    /* TÍTULOS GENERALES */
    h1, h2, h3 {
        color: #075B36;
        font-family: Arial, sans-serif;
    }

    /* TÍTULOS DEL MENÚ LATERAL */
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3 {
        color: #FFFFFF !important;
    }

    /* TARJETAS DE INDICADORES */
    div[data-testid="stMetric"] {
        background-color: #FFFFFF;
        border: 1px solid #DCE7DF;
        border-left: 4px solid #018D38;
        padding: 20px;
        border-radius: 10px;
    }

    div[data-testid="stMetricValue"] {
        color: #075B36;
    }

    /* BOTONES GENERALES */
    div.stButton > button {
        border-radius: 8px;
    }

    /* TARJETAS DE MÓDULOS */
    .modulo {
        background-color: #FFFFFF;
        padding: 22px;
        border-radius: 10px;
        border: 1px solid #DCE7DF;
        border-top: 4px solid #018D38;
        min-height: 110px;
        margin-bottom: 15px;
    }

    .modulo h3 {
        font-size: 17px;
        color: #075B36;
        margin: 0 0 8px 0;
    }

    .modulo p {
        color: #637469;
        font-size: 13px;
        margin: 0;
    }

</style>
""", unsafe_allow_html=True)


# ==========================================
# CONFIGURACIÓN DE NAVEGACIÓN
# ==========================================

opciones_menu = [
     "Inicio",
    "Inventario de equipos",
    "Documentación técnica",
    "Cronograma de mantenimiento",
    "Checklists digitales",
    "Histórico de intervenciones",
    "Indicadores de cumplimiento"
]

# El enlace técnico siempre abre el checklist, también después de recargar.
if modo_tecnico:
    st.session_state.menu_actual = "Checklists digitales"
elif "menu_actual" not in st.session_state:
    st.session_state.menu_actual = "Inicio"


def cambiar_pagina(pagina):
    st.session_state.menu_actual = pagina


# ==========================================
# MENÚ LATERAL INSTITUCIONAL
# ==========================================

if not modo_tecnico:
    with st.sidebar:

        logo = Path(__file__).resolve().parent / "logo_gobernacion.png"

        if logo.exists():
            st.image(str(logo), width=180)

        st.title("SIGMA-AIRE")
        st.caption("Gestión de mantenimiento")

        st.divider()

        st.markdown("**MENÚ PRINCIPAL**")

        for numero, opcion in enumerate(opciones_menu):

            activo = st.session_state.menu_actual == opcion

            st.button(
                opcion,
                key=f"nav_{numero}",
                type="primary" if activo else "secondary",
                use_container_width=True,
                on_click=cambiar_pagina,
                args=(opcion,)
            )

        st.divider()

        st.caption("Gobernación de Antioquia")
        st.caption("Dirección de Servicios Generales")


# ==========================================
# ENCABEZADO INSTITUCIONAL
# ==========================================

st.title("SIGMA-AIRE")

if modo_tecnico:
    st.subheader("Formulario de mantenimiento")
    st.caption("Acceso directo para el registro técnico · Prueba piloto")
else:
    st.subheader("Sistema de Gestión de Mantenimiento de Aire Acondicionado")
    st.caption("Gobernación de Antioquia | Dirección de Servicios Generales")

st.divider()

# ==========================================
# ALMACENAMIENTO EN DRIVE (PRUEBA)
# ==========================================
# La cuenta de Gmail se autoriza mediante Streamlit Secrets.
# Si la conexion falla, detenemos la app para evitar guardar datos
# solo en el disco temporal de Streamlit Cloud.
from google_drive_storage import descargar_datos
try:
    descargar_datos(Path(__file__).resolve().parent)
except Exception as error_drive:
    st.error("SIGMA-AIRE no pudo acceder a Google Drive. Por seguridad, no se permiten registros locales.")
    st.caption(f"Detalle tecnico: {error_drive}")
    st.stop()

# Reconstruir el Excel historico a partir de los registros persistidos.
from tecnico import sincronizar_historial
try:
    sincronizar_historial()
except Exception as error_hist:
    st.warning(f"No se pudo actualizar el Excel historico temporal: {error_hist}")


# ==========================================
# PÁGINAS DEL SISTEMA
# ==========================================

menu = st.session_state.menu_actual


# ------------------------------------------
# PÁGINA: INICIO
# ------------------------------------------

if menu == "Inicio":

    st.header("Panel principal")

    st.write(
        "Plataforma para la programación, seguimiento y control "
        "de las actividades de mantenimiento de los sistemas "
        "de aire acondicionado."
    )

    st.markdown("### Resumen general")

    col1, col2, col3 = st.columns(3)

    with col1:
        st.metric(
            label="Equipos registrados",
            value="Pendiente"
        )

    with col2:
        st.metric(
            label="Mantenimientos programados",
            value=0
        )

    with col3:
        st.metric(
            label="Mantenimientos ejecutados",
            value=0
        )

    st.markdown("### Módulos del sistema")

    modulos = [
        (
            "Inventario de equipos",
            "Consulta y clasificación de equipos por sede."
        ),
        (
            "Cronograma de mantenimiento",
            "Programación y seguimiento de actividades."
        ),
        (
            "Checklists digitales",
            "Registro de actividades y evidencias fotográficas."
        ),
        (
            "Histórico de intervenciones",
            "Consulta de mantenimientos ejecutados."
        ),
        (
            "Indicadores de cumplimiento",
            "Seguimiento a los resultados del proceso."
        )
    ]

    for i in range(0, len(modulos), 2):

        columnas = st.columns(2)

        for j, columna in enumerate(columnas):

            posicion = i + j

            if posicion < len(modulos):

                titulo, descripcion = modulos[posicion]

                with columna:

                    st.markdown(
                        f"""
                        <div class="modulo">
                            <h3>{titulo}</h3>
                            <p>{descripcion}</p>
                        </div>
                        """,
                        unsafe_allow_html=True
                    )


# ------------------------------------------
# PÁGINA: INVENTARIO
# ------------------------------------------

elif menu == "Inventario de equipos":

    st.header("Inventario de equipos")

    st.write(
        "Consulta de los equipos registrados en las "
        "diferentes sedes de la Gobernación de Antioquia."
    )

    archivo = Path(__file__).resolve().parent / "Inventario.xlsx"

    if not archivo.exists():
        st.warning(
            "No se encontró el archivo Inventario.xlsx "
            "en la carpeta del proyecto."
        )

    else:

        # Relación de sedes con las hojas del inventario
        sedes = {
            "CAD José María Córdova": [
                "Aire CAD",
                "Pasaportes",
                "Bombas UMAs",
                "Extractor"
            ],
            "Palacio de la Cultura": [
                "Aire Palacio",
                "Bombas Palacio"
            ]
        }

        sede = st.selectbox(
            "Seleccione la sede",
            list(sedes.keys())
        )

        hojas = sedes[sede]

        tipo_inventario = st.selectbox(
            "Seleccione el inventario",
            ["Todos"] + hojas
        )

        tablas = []

        hojas_consultar = (
            hojas if tipo_inventario == "Todos"
            else [tipo_inventario]
        )

        for hoja in hojas_consultar:

            try:
                # Los encabezados están en la fila 5
                df = pd.read_excel(
                    archivo,
                    sheet_name=hoja,
                    header=4,
                    usecols="B:G"
                )

                # Normalizar nombres de columnas
                df.columns = [
                    "Zona",
                    "Equipo",
                    "Ubicación",
                    "Marca",
                    "Modelo",
                    "Nomenclatura"
                ]

                # Evitar filas vacías y títulos internos
                df = df.dropna(subset=["Equipo"])

                df["Inventario"] = hoja

                tablas.append(df)

            except Exception as error:
                st.error(
                    f"No se pudo leer la hoja {hoja}: {error}"
                )

        if tablas:

            inventario = pd.concat(
                tablas,
                ignore_index=True
            )

            inventario = inventario.fillna("")

            # Indicador de equipos registrados
            st.metric(
                "Equipos registrados",
                len(inventario)
            )

            # Buscador
            busqueda = st.text_input(
                "Buscar equipo",
                placeholder=(
                    "Nomenclatura, equipo, marca o ubicación"
                )
            )

            if busqueda:

                columnas_busqueda = [
                    "Zona",
                    "Equipo",
                    "Ubicación",
                    "Marca",
                    "Modelo",
                    "Nomenclatura"
                ]

                filtro = inventario[
                    columnas_busqueda
                ].astype(str).apply(
                    lambda columna:
                    columna.str.contains(
                        busqueda,
                        case=False,
                        na=False,
                        regex=False
                    )
                ).any(axis=1)

                inventario = inventario[filtro]

            st.subheader("Equipos registrados")

            st.dataframe(
                inventario,
                use_container_width=True,
                hide_index=True
            )

             
            # ======================================
            # FICHA TÉCNICA INDIVIDUAL
            # ======================================

            st.divider()
            st.subheader("Ficha técnica del equipo")

            if not inventario.empty:

                opciones = inventario.index.tolist()

                seleccion = st.selectbox(
                    "Seleccione el equipo que desea consultar",
                    opciones,
                    format_func=lambda i: (
                        f"{inventario.loc[i, 'Nomenclatura']} | "
                        f"{inventario.loc[i, 'Equipo']} | "
                        f"{inventario.loc[i, 'Ubicación']}"
                    ),
                    key="selector_ficha"
                )

                equipo = inventario.loc[seleccion]

                def mostrar_dato(valor):
                    if pd.isna(valor) or str(valor).strip() == "":
                        return "No registrado"
                    return str(valor)

                def campo_ficha(nombre, valor):
                    st.markdown(
                        f"**{nombre}**\n\n"
                        f"{mostrar_dato(valor)}"
                    )

                st.markdown("### Identificación del equipo")

                st.success(
                    f"Nomenclatura: "
                    f"{mostrar_dato(equipo['Nomenclatura'])}"
                )

                st.markdown("### Información general")

                col1, col2, col3 = st.columns(3)

                with col1:
                    campo_ficha("Equipo", equipo["Equipo"])
                    campo_ficha("Zona", equipo["Zona"])

                with col2:
                    campo_ficha("Ubicación", equipo["Ubicación"])
                    campo_ficha("Marca", equipo["Marca"])

                with col3:
                    campo_ficha("Modelo", equipo["Modelo"])
                    campo_ficha("Inventario de origen", equipo["Inventario"])

                st.divider()

                st.markdown("### Gestión de mantenimiento")

                st.info(
                    "Próximamente se podrán consultar aquí "
                    "las actividades programadas, los checklists "
                    "y el histórico de mantenimiento de este equipo."
                )

            else:
                st.warning(
                    "No hay equipos disponibles para consultar."
                )

# ------------------------------------------
# PÁGINA: DOCUMENTACIÓN TÉCNICA
# ------------------------------------------

elif menu == "Documentación técnica":

    import json
    import re
    import uuid
    import pandas as pd
    from datetime import datetime
    from zoneinfo import ZoneInfo

    st.header("Documentación técnica")
    st.write(
        "Registro y consulta de manuales, hojas de vida, "
        "fichas técnicas y documentos asociados a los equipos."
    )

    # CARPETAS DEL PROYECTO
    base = Path(__file__).resolve().parent
    carpeta_documentos = base / "Documentos"
    archivo_registros = carpeta_documentos / "registro.json"
    archivo_inventario = base / "Inventario.xlsx"

    carpeta_documentos.mkdir(exist_ok=True)

    def nombre_seguro(texto):
        return re.sub(
            r'[<>:"/\\|?*#]+',
            "_",
            str(texto)
        ).strip().rstrip(". ") or "Sin_nombre"

    def leer_registros():
        if archivo_registros.exists():
            try:
                return json.loads(
                    archivo_registros.read_text(encoding="utf-8")
                )
            except (json.JSONDecodeError, OSError):
                st.error("No se pudo leer el registro documental.")
                st.stop()
        return []

    # LEER EL INVENTARIO ORIGINAL
    if not archivo_inventario.exists():
        st.warning("No se encontró Inventario.xlsx.")

    else:
        sedes = {
            "CAD José María Córdova": [
                "Aire CAD",
                "Pasaportes",
                "Bombas UMAs",
                "Extractor"
            ],
            "Palacio de la Cultura": [
                "Aire Palacio",
                "Bombas Palacio"
            ]
        }

        inventarios = []

        for sede_nombre, hojas in sedes.items():
            for hoja in hojas:
                try:
                    tabla = pd.read_excel(
                        archivo_inventario,
                        sheet_name=hoja,
                        header=4,
                        usecols="B:G"
                    )

                    tabla.columns = [
                        "Zona",
                        "Equipo",
                        "Ubicación",
                        "Marca",
                        "Modelo",
                        "Nomenclatura"
                    ]

                    tabla = tabla.dropna(
                        subset=["Equipo", "Nomenclatura"]
                    ).copy()

                    tabla["Sede"] = sede_nombre
                    inventarios.append(tabla)

                except Exception as error:
                    st.warning(
                        f"No se pudo leer {hoja}: {error}"
                    )

        if not inventarios:
            st.error("No se encontraron equipos en el inventario.")
            st.stop()

        inventario_docs = pd.concat(
            inventarios,
            ignore_index=True
        ).fillna("")

        # PESTAÑAS
        registrar, consultar = st.tabs([
            "Registrar documento",
            "Consultar documentos"
        ])

        # ===================================
        # REGISTRAR DOCUMENTO
        # ===================================
        with registrar:

            st.subheader("Nuevo documento técnico")

            sede = st.selectbox(
                "Sede",
                list(sedes.keys()),
                key="doc_sede"
            )

            equipos_sede = inventario_docs[
                inventario_docs["Sede"] == sede
            ].copy()

            opciones = equipos_sede.index.tolist()

            seleccionado = st.selectbox(
                "Seleccione el equipo",
                opciones,
                format_func=lambda i: (
                    f"{inventario_docs.loc[i, 'Nomenclatura']} | "
                    f"{inventario_docs.loc[i, 'Equipo']} | "
                    f"{inventario_docs.loc[i, 'Ubicación']}"
                ),
                key="doc_equipo"
            )

            equipo = inventario_docs.loc[seleccionado]

            st.markdown("### Información del equipo")

            col1, col2 = st.columns(2)

            with col1:
                st.text_input(
                    "Nomenclatura",
                    str(equipo["Nomenclatura"]),
                    disabled=True
                )
                st.text_input(
                    "Zona",
                    str(equipo["Zona"]),
                    disabled=True
                )

            with col2:
                st.text_input(
                    "Equipo",
                    str(equipo["Equipo"]),
                    disabled=True
                )
                st.text_input(
                    "Ubicación",
                    str(equipo["Ubicación"]),
                    disabled=True
                )

            st.caption(
                "El piso se incorporará cuando esté "
                "identificado en el inventario."
            )

            tipo = st.selectbox(
                "Tipo de documento",
                [
                    "Manual del fabricante",
                    "Hoja de vida",
                    "Ficha técnica",
                    "Informe técnico",
                    "Otro documento"
                ]
            )

            descripcion = st.text_area(
                "Descripción del documento",
                placeholder="Indique el contenido o versión"
            )

            archivo = st.file_uploader(
                "Adjuntar documento",
                type=["pdf", "xlsx", "docx"],
                key="subir_documento"
            )

            if st.button(
                "Guardar documento",
                type="primary",
                key="guardar_documento"
            ):

                if archivo is None:
                    st.warning("Seleccione un documento.")

                else:
                    identificador = uuid.uuid4().hex[:12]

                    carpeta_equipo = (
                        carpeta_documentos
                        / nombre_seguro(sede)
                        / nombre_seguro(equipo["Nomenclatura"])
                        / nombre_seguro(tipo)
                    )

                    carpeta_equipo.mkdir(
                        parents=True,
                        exist_ok=True
                    )

                    nombre_archivo = (
                        identificador + "_" +
                        nombre_seguro(Path(archivo.name).stem) +
                        Path(archivo.name).suffix.lower()
                    )

                    destino = carpeta_equipo / nombre_archivo

                    try:
                        destino.write_bytes(archivo.getvalue())

                        registros = leer_registros()

                        registros.append({
                            "ID": identificador,
                            "Sede": sede,
                            "Nomenclatura": str(
                                equipo["Nomenclatura"]
                            ),
                            "Equipo": str(equipo["Equipo"]),
                            "Zona": str(equipo["Zona"]),
                            "Ubicación": str(equipo["Ubicación"]),
                            "Tipo": tipo,
                            "Descripción": descripcion,
                            "Nombre": archivo.name,
                            "Ruta": str(
                                destino.relative_to(base)
                            ),
                            "Fecha": datetime.now(
                                ZoneInfo("America/Bogota")
                            ).strftime("%d/%m/%Y %H:%M")
                        })

                        archivo_registros.write_text(
                            json.dumps(
                                registros,
                                ensure_ascii=False,
                                indent=2
                            ),
                            encoding="utf-8"
                        )
                        from google_drive_storage import subir_documento_y_indice
                        subir_documento_y_indice(destino, archivo_registros, base)
                        st.success("Documento registrado y guardado en Google Drive.")

                    except Exception as error:
                        st.error(f"No se pudo confirmar el documento en Google Drive: {error}")
                        st.warning("No consideres el documento guardado hasta confirmar la subida.")

        # ===================================
        # CONSULTAR DOCUMENTOS
        # ===================================
        with consultar:

            st.subheader("Biblioteca documental")

            registros = leer_registros()

            if not registros:
                st.info(
                    "Todavía no hay documentos registrados."
                )

            else:
                tabla_docs = pd.DataFrame(registros)

                sede_filtro = st.selectbox(
                    "Filtrar por sede",
                    ["Todas"] + sorted(
                        tabla_docs["Sede"].unique().tolist()
                    ),
                    key="filtro_sede_docs"
                )

                if sede_filtro != "Todas":
                    tabla_docs = tabla_docs[
                        tabla_docs["Sede"] == sede_filtro
                    ]

                busqueda = st.text_input(
                    "Buscar por nomenclatura o equipo"
                )

                if busqueda:
                    tabla_docs = tabla_docs[
                        tabla_docs["Nomenclatura"].str.contains(
                            busqueda, case=False,
                            regex=False, na=False
                        )
                        |
                        tabla_docs["Equipo"].str.contains(
                            busqueda, case=False,
                            regex=False, na=False
                        )
                    ]

                st.dataframe(
                    tabla_docs[
                        ["Sede", "Nomenclatura", "Equipo",
                         "Tipo", "Nombre", "Fecha"]
                    ],
                    hide_index=True,
                    use_container_width=True
                )

                if not tabla_docs.empty:

                    indice = st.selectbox(
                        "Seleccione un documento para visualizar",
                        tabla_docs.index.tolist(),
                        format_func=lambda i: (
                            f"{tabla_docs.loc[i, 'Nomenclatura']}"
                            f" | {tabla_docs.loc[i, 'Nombre']}"
                        )
                    )

                    documento = tabla_docs.loc[indice]
                    ruta = base / documento["Ruta"]

                    if ruta.exists():

                        datos = ruta.read_bytes()
                        extension = ruta.suffix.lower()

                        if extension == ".pdf":
                            st.pdf(datos)

                        elif extension == ".xlsx":
                            vista = pd.read_excel(ruta)
                            st.dataframe(
                                vista,
                                use_container_width=True
                            )

                        else:
                            st.info(
                                "Documento disponible para descargar."
                            )

                        st.download_button(
                            "Descargar documento",
                            data=datos,
                            file_name=documento["Nombre"],
                            mime="application/octet-stream"
                        )

                    else:
                        st.warning(
                            "El archivo no está disponible "
                            "en la carpeta de documentos."
                        )

    st.caption(
        "Versión de prueba con almacenamiento Google Drive. "
        "No usar para información institucional real sin autorización."
    )


# ------------------------------------------
# PÁGINA: CRONOGRAMA
# ------------------------------------------

elif menu == "Cronograma de mantenimiento":
    from pathlib import Path
    import pandas as pd
    from programacion import (
        COLUMNA_ID, archivo_cronograma, asignar_actividad, consultar_programacion,
        leer_cronograma, rutinas_del_equipo,
    )

    st.header("Cronograma de mantenimiento")
    carpeta = Path(__file__).resolve().parent
    try:
        archivo = archivo_cronograma(carpeta)
        rutinas = leer_cronograma(archivo)
        filas, omitidos, pendientes, alertas, por_asignar = consultar_programacion(
            rutinas, carpeta / "Registros_Mantenimiento"
        )
        if filas:
            cronograma = pd.DataFrame(filas)
            st.caption("La próxima fecha se calcula desde la fecha registrada en el checklist vinculado.")
            st.dataframe(cronograma, use_container_width=True, hide_index=True)
        else:
            st.info("El cronograma está vacío.")
        if pendientes:
            st.info(f"Checklists pendientes de vincular con una actividad: {pendientes}.")
        if por_asignar:
            with st.expander("Vincular checklist a una actividad", expanded=True):
                def etiqueta_checklist(ruta):
                    registro = por_asignar[ruta]
                    equipo = registro["Datos del equipo"]["Nomenclatura"]
                    fecha = registro["Fecha y hora"][:10]
                    return f"{equipo} · {fecha} · {registro['ID interno']}"

                ruta = st.selectbox(
                    "Checklist guardado", list(por_asignar), index=None,
                    format_func=etiqueta_checklist,
                )
                if ruta is not None:
                    opciones = {
                        r[COLUMNA_ID]: r for r in rutinas_del_equipo(rutinas, por_asignar[ruta])
                    }
                    actividad = st.selectbox(
                        "Actividad que se realizó", list(opciones), index=None,
                        format_func=lambda clave: (
                            f"{opciones[clave]['_periodicidad'] or 'Sin periodicidad'} · "
                            f"{opciones[clave]['_actividad']}"
                        ),
                        key=f"actividad_para_{ruta.relative_to(carpeta)}",
                    )
                    if actividad:
                        rutina = opciones[actividad]
                        st.write(rutina["_actividad"])
                        if not rutina["_meses"]:
                            st.info("Se guardará la ejecución. La próxima fecha requiere una periodicidad de calendario.")
                        if st.button("Confirmar actividad y actualizar fechas"):
                            asignar_actividad(carpeta, ruta, actividad)
                            st.session_state["asignacion_confirmada"] = etiqueta_checklist(ruta)
                            st.rerun()
        confirmada = st.session_state.pop("asignacion_confirmada", None)
        if confirmada:
            st.success(f"Checklist vinculado: {confirmada}.")
        if alertas:
            st.warning(f"Checklists con alertas de revisión: {len(alertas)}.")
            with st.expander("Ver alertas de revisión"):
                st.dataframe(pd.DataFrame(alertas), use_container_width=True, hide_index=True)
        if omitidos:
            st.warning(f"Registros que no se pudieron leer: {omitidos}.")
    except Exception as error:
        st.error(f"No fue posible mostrar el cronograma: {error}")


# ------------------------------------------
# PÁGINA: CHECKLISTS
# ------------------------------------------

elif menu == "Checklists digitales":
    from tecnico import mostrar_checklist

    mostrar_checklist()


# ------------------------------------------
# PÁGINA: HISTÓRICO
# ------------------------------------------


elif menu == "Histórico de intervenciones":

    st.header("Histórico de intervenciones")
    st.write("Consulta de mantenimientos ejecutados, resultados y evidencias.")

    from pathlib import Path
    import pandas as pd

    base = Path(__file__).resolve().parent
    archivo = base / "Historial_Checklists_SIGMA_AIRE.xlsx"
    st.caption(f"Archivo del historial: {archivo}")
    st.caption(f"Existe el archivo: {archivo.exists()}")
    carpeta_registros = base / "Registros_Mantenimiento"

    if not archivo.exists():
        st.warning("Todavía no se encontró el historial de mantenimientos.")

    else:
        try:
            mantenimientos = pd.read_excel(
                archivo, sheet_name="Mantenimientos", dtype=str
            ).fillna("")
            st.write("Registros encontrados en Excel:", len(mantenimientos))

            respuestas = pd.read_excel(
                archivo, sheet_name="Respuestas", dtype=str
            ).fillna("")

            if mantenimientos.empty:
                st.info("Todavía no hay mantenimientos registrados.")

            else:
                st.subheader("Resumen de mantenimientos")
                st.metric("Mantenimientos registrados", len(mantenimientos))

                busqueda = st.text_input(
                    "Buscar por nomenclatura, equipo, técnico o ID"
                )

                datos = mantenimientos.copy()

                if busqueda.strip():
                    coincidencias = datos.astype(str).apply(
                        lambda columna: columna.str.contains(
                            busqueda.strip(), case=False, regex=False, na=False
                        )
                    )
                    datos = datos[coincidencias.any(axis=1)]

                st.dataframe(
                    datos,
                    use_container_width=True,
                    hide_index=True
                )

                st.subheader("Detalle del mantenimiento")

                if datos.empty:
                    st.info("No se encontraron registros con esa búsqueda.")

                else:
                    ids = datos["ID mantenimiento"].tolist() if (
                        "ID mantenimiento" in datos.columns
                    ) else datos.iloc[:, 0].tolist()

                    seleccionado = st.selectbox(
                        "Seleccione un mantenimiento",
                        ids
                    )

                    id_columna = mantenimientos.columns[0]
                    detalle = mantenimientos[
                        mantenimientos[id_columna] == seleccionado
                    ]

                    if not detalle.empty:
                        registro = detalle.iloc[0]

                        for campo in [
                            "Fecha", "Hora", "Técnico", "Sede",
                            "Piso", "Zona", "Ubicación", "Equipo",
                            "Categoría", "Nomenclatura", "Observaciones"
                        ]:
                            if campo in registro.index:
                                st.write(
                                    f"**{campo}:** {registro[campo]}"
                                )

                    st.subheader("Resultados del checklist")

                    id_respuestas = respuestas.columns[0]

                    resultado = respuestas[
                        respuestas[id_respuestas] == seleccionado
                    ]

                    if resultado.empty:
                        st.info("No hay respuestas para este mantenimiento.")
                    else:
                        st.dataframe(
                            resultado,
                            use_container_width=True,
                            hide_index=True
                        )

                    st.subheader("Informe técnico")

                    informes = list(
                        carpeta_registros.rglob(
                            f"Informe_{seleccionado}.pdf"
                        )
                    ) if carpeta_registros.exists() else []

                    if informes:
                        informe = informes[0]

                        st.download_button(
                            "Descargar informe de mantenimiento (PDF)",
                            data=informe.read_bytes(),
                            file_name=informe.name,
                            mime="application/pdf",
                            use_container_width=True
                        )
                    else:
                        st.info(
                            "No se encontró un informe PDF para este registro."
                        )

        except Exception as error:
            st.error(
                f"No fue posible cargar el historial: {error}"
            )


# ------------------------------------------
# PÁGINA: INDICADORES
# ------------------------------------------
   
elif menu == "Indicadores de cumplimiento":

    st.header("Indicadores de cumplimiento")
    st.write("Seguimiento a la ejecución de mantenimientos y resultados técnicos.")

    from pathlib import Path
    import pandas as pd
    import unicodedata

    base = Path(__file__).resolve().parent
    archivo = base / "Historial_Checklists_SIGMA_AIRE.xlsx"

    def normalizar_columna(valor):
        texto = str(valor).strip().lower()
        return "".join(
            c for c in unicodedata.normalize("NFD", texto)
            if unicodedata.category(c) != "Mn"
        )

    def buscar_columna(tabla, nombres):
        columnas = {
            normalizar_columna(c): c for c in tabla.columns
        }
        for nombre in nombres:
            if normalizar_columna(nombre) in columnas:
                return columnas[normalizar_columna(nombre)]
        return None

    if not archivo.exists():
        st.warning(
            "No se encontró el historial de checklists. "
            "Verifica el archivo Excel en la carpeta SIGMA-AIRE."
        )

    else:
        try:
            historial = pd.read_excel(
                archivo,
                sheet_name="Mantenimientos",
                dtype=str
            ).fillna("")

            respuestas = pd.read_excel(
                archivo,
                sheet_name="Respuestas",
                dtype=str
            ).fillna("")

            if historial.empty:
                st.info(
                    "Aún no hay mantenimientos en el historial "
                    "para calcular los indicadores."
                )

            else:
                col_id = buscar_columna(
                    historial,
                    ["ID mantenimiento", "ID", "Identificador"]
                )
                col_equipo = buscar_columna(
                    historial,
                    ["Nomenclatura"]
                )
                col_fecha = buscar_columna(
                    historial,
                    ["Fecha", "Fecha ejecución",
                     "Fecha de ejecución", "Fecha y hora"]
                )
                col_sede = buscar_columna(
                    historial,
                    ["Sede"]
                )

                datos = historial.copy()

                # Convertir fechas para los filtros
                if col_fecha:
                    datos["_fecha"] = pd.to_datetime(
                        datos[col_fecha],
                        errors="coerce",
                        dayfirst=True,
                        utc=True,
                        format="mixed"
                    ).dt.tz_convert("America/Bogota").dt.tz_localize(None)
                else:
                    datos["_fecha"] = pd.NaT

                datos["_anio"] = datos["_fecha"].dt.year
                datos["_mes"] = datos["_fecha"].dt.month

                st.subheader("Filtros de consulta")

                c1, c2 = st.columns(2)

                with c1:
                    # El selector combina años del histórico y años del cronograma.
                    from datetime import date as fecha_actual
                    from programacion import archivo_cronograma, leer_cronograma
                    anios_disponibles = set(datos["_anio"].dropna().astype(int).tolist())
                    anios_disponibles.add(fecha_actual.today().year)
                    try:
                        for rutina_anio in leer_cronograma(archivo_cronograma(base)):
                            primera_fecha = rutina_anio.get("Fecha programada")
                            meses_ciclo = rutina_anio.get("_meses")
                            if primera_fecha is not None and isinstance(meses_ciclo, int) and meses_ciclo > 0:
                                for año_disponible in range(primera_fecha.year, min(primera_fecha.year + 6, 2035)):
                                    anios_disponibles.add(año_disponible)
                    except (OSError, ValueError, KeyError) as error_anios:
                        st.warning(f"No se pudieron consultar los años del cronograma: {error_anios}")
                    anios = sorted(anios_disponibles, reverse=True)
                    anio = st.selectbox(
                        "Seleccione el año",
                        ["Todos"] + anios,
                        index=(1 + anios.index(fecha_actual.today().year)) if fecha_actual.today().year in anios else 0
                    )

                with c2:
                    if col_sede:
                        sedes = sorted(
                            s for s in datos[col_sede].unique()
                            if str(s).strip()
                        )

                        sede = st.selectbox(
                            "Seleccione la sede",
                            ["Todas"] + sedes
                        )
                    else:
                        sede = "Todas"

                if anio != "Todos":
                    datos = datos[datos["_anio"] == anio]

                if col_sede and sede != "Todas":
                    datos = datos[datos[col_sede] == sede]

                # Indicadores principales
                if col_id:
                    total = datos[col_id][
                        datos[col_id].str.strip() != ""
                    ].nunique()
                    ids_filtrados = set(datos[col_id].astype(str))
                else:
                    total = len(datos)
                    ids_filtrados = set()

                if col_equipo:
                    equipos = datos[col_equipo][
                        datos[col_equipo].str.strip() != ""
                    ].nunique()
                else:
                    equipos = 0

                # Contar respuestas desfavorables
                col_resultado = buscar_columna(
                    respuestas,
                    ["Respuesta", "Resultado", "Valor"]
                )
                id_respuesta = buscar_columna(
                    respuestas,
                    ["ID mantenimiento", "ID", "Identificador"]
                )

                novedades = None

                if col_resultado and id_respuesta and col_id:
                    respuestas_filtradas = respuestas[
                        respuestas[id_respuesta].isin(ids_filtrados)
                    ]

                    valores = respuestas_filtradas[
                        col_resultado
                    ].map(normalizar_columna)

                    novedades = int(
                        valores.isin([
                            "no realizada",
                            "no realizado",
                            "regular",
                            "malo",
                            "mala",
                            "no conforme"
                        ]).sum()
                    )

                # El indicador se calcula desde el cronograma y los JSON
                # persistidos en Drive, no desde el Excel de respuestas.
                from indicador_cumplimiento import calcular_cumplimiento
                from datetime import date
                anio_indicador = int(anio) if anio != "Todos" else date.today().year
                try:
                    cumplimiento = calcular_cumplimiento(base, anio_indicador, sede)
                    valor_cumplimiento = (
                        f"{cumplimiento['porcentaje']:.1f}%"
                        if cumplimiento['porcentaje'] is not None
                        else "Sin fechas"
                    )
                except Exception as error_cumplimiento:
                    cumplimiento = None
                    valor_cumplimiento = "No disponible"
                    st.warning(f"No se pudo calcular el cumplimiento del cronograma: {error_cumplimiento}")

                st.subheader("Resultados generales")

                m1, m2, m3, m4 = st.columns(4)

                m1.metric("Mantenimientos ejecutados", total)
                m2.metric("Equipos intervenidos", equipos)
                m3.metric(f"Cumplimiento {anio_indicador}", valor_cumplimiento)
                m4.metric(
                    "Respuestas desfavorables",
                    novedades if novedades is not None else "Sin datos"
                )

                st.subheader("Ejecución mensual")

                fechas_validas = datos.dropna(
                    subset=["_fecha"]
                )

                if fechas_validas.empty:
                    st.info(
                        "No hay fechas válidas para generar "
                        "la gráfica mensual."
                    )
                else:
                    if col_id:
                        mensual = fechas_validas.groupby(
                            fechas_validas["_fecha"].dt.to_period("M")
                        )[col_id].nunique()
                    else:
                        mensual = fechas_validas.groupby(
                            fechas_validas["_fecha"].dt.to_period("M")
                        ).size()

                    mensual.index = mensual.index.astype(str)

                    st.bar_chart(
                        mensual.rename("Mantenimientos"),
                        color="#075B36"
                    )

                st.subheader("Cumplimiento del cronograma")
                if cumplimiento:
                    corte = cumplimiento["corte"].strftime("%d/%m/%Y")
                    st.caption(
                        f"Año {anio_indicador} · Fecha de corte: {corte}. "
                        "Porcentaje = ejecuciones vinculadas / actividades programadas "
                        "hasta la fecha de corte × 100 (solo actividades exigibles). Cuenta cada ejecución una vez "
                        "por actividad y limita los ejecutados a los programados. "
                        "Mide cobertura, no puntualidad ni conformidad técnica."
                    )
                    st.metric("Actividades programadas en el año", cumplimiento["programados_anio"])
                    p1, p2, p3, p4 = st.columns(4)
                    p1.metric("Exigibles al corte", cumplimiento["programados"])
                    p2.metric("Ejecutadas vinculadas", cumplimiento["ejecutados"])
                    p3.metric("Pendientes al corte", max(0, cumplimiento["programados"] - cumplimiento["ejecutados"]))
                    p4.metric("Futuras", cumplimiento["futuras"])
                    if cumplimiento["porcentaje"] is not None:
                        st.progress(cumplimiento["porcentaje"] / 100)
                        st.metric("Cumplimiento de ejecución al corte", f"{cumplimiento['porcentaje']:.1f}%")
                    else:
                        st.info("Todavía no hay actividades exigibles a esta fecha. Las futuras se muestran separadas y no cuentan como incumplidas.")
                    for aviso in cumplimiento["advertencias"]:
                        st.warning(aviso)
                    if cumplimiento["detalle"]:
                        with st.expander("Detalle por equipo y actividad", expanded=True):
                            st.dataframe(pd.DataFrame(cumplimiento["detalle"]), use_container_width=True, hide_index=True)
                    if anio == "Todos":
                        st.caption("Selecciona un año específico para consultar su cumplimiento; con 'Todos' se muestra el año actual.")

                st.subheader("Registros utilizados")
                st.dataframe(
                    datos.drop(
                        columns=["_fecha", "_anio", "_mes"]
                    ),
                    hide_index=True,
                    use_container_width=True
                )

        except Exception as error:
            st.error(
                f"No fue posible calcular los indicadores: {error}"
            )
