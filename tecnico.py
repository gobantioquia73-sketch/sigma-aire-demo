"""SIGMA-AIRE: registro técnico con historial acumulativo en Excel.
Instalar: streamlit pandas openpyxl. No publicar sin autenticación.
"""
from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
import json
import re
import unicodedata
import uuid
from io import BytesIO
from tempfile import TemporaryDirectory
from xml.sax.saxutils import escape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, KeepTogether, Image as PDFImage, PageBreak
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
import os
import time
from contextlib import contextmanager
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

import pandas as pd
import streamlit as st
from programacion import (
    COLUMNA_ID, ESTADO_VARIAS_RUTINAS, archivo_cronograma, leer_cronograma,
    rutinas_del_equipo, vincular_checklist,
)

BASE = Path(__file__).resolve().parent
CARPETA_REGISTROS = BASE / "Registros_Mantenimiento"
HISTORIAL_EXCEL = BASE / "Historial_Checklists_SIGMA_AIRE.xlsx"
ARCHIVO_BLOQUEO = BASE / ".historial_checklists.lock"

SEDES = {
    "CAD José María Córdova": ["Aire CAD", "Pasaportes", "Bombas UMAs", "Extractor", "Bombas  Sis Hidraulico"],
    "Palacio de la Cultura": ["Aire Palacio", "Bombas Palacio"],
}


def archivo_excel(nombre):
    """Acepta el nombre definitivo y la variante descargada '(1)'."""
    directo = BASE / f"{nombre}.xlsx"
    if directo.exists():
        return directo
    copias = sorted(BASE.glob(f"{nombre} (*).xlsx"))
    return copias[0] if copias else directo


def texto(valor):
    if valor is None or pd.isna(valor):
        return ""
    return str(valor).strip()


def normalizado(valor):
    valor = unicodedata.normalize("NFKD", texto(valor))
    valor = valor.encode("ascii", "ignore").decode("ascii").lower()
    return re.sub(r"\s+", " ", valor).strip()


def categoria(nombre):
    n = normalizado(nombre)
    if "fancoil tipo cassette" in n or "fancoil tipo casette" in n:
        return "Casette"
    if "fancoil" in n:
        return "Fancoil"
    if "cassette" in n or "casette" in n:
        return "Casette"
    if "piso techo" in n:
        return "Piso Techo"
    if "mini split" in n or "minisplit" in n:
        return "Mini split"
    if "precision" in n:
        return "Unidad manejadora de precision"
    if "acondicionadora aire estacion central" in n or n.startswith("uma") or "unidad manejadora" in n:
        return "UMA"
    if "hidroflo" in n:
        return "Hidroflo"
    if "manometro" in n:
        return "Manometro"
    if "motor" in n:
        return "Motor"
    if "bomba" in n:
        return "Bomba"
    if "extractor" in n:
        return "Extractor"
    if "paquete" in n:
        return "Unidad tipo paquete"
    return nombre


def cargar_inventario(ruta):
    libro = pd.ExcelFile(ruta)
    elementos = []
    for sede, hojas in SEDES.items():
        for hoja in hojas:
            if hoja not in libro.sheet_names:
                continue
            tabla = pd.read_excel(libro, sheet_name=hoja, header=None, usecols="B:G")
            piso_actual = "Por confirmar"
            for i, fila in tabla.iterrows():
                if i < 7:
                    continue
                zona, equipo, ubicacion, marca, modelo, nomenclatura = [texto(x) for x in fila.tolist()]
                if zona and not equipo and not nomenclatura:
                    z = normalizado(zona)
                    if "piso" in z or "sotano" in z or "subsuelo" in z or z == "pasaportes":
                        piso_actual = zona
                if not equipo or not nomenclatura:
                    continue
                elementos.append({
                    "Sede": sede,
                    "Piso": piso_actual,
                    "Zona": zona or "Por confirmar",
                    "Ubicación": ubicacion or "Por confirmar",
                    "Equipo": equipo,
                    "Nomenclatura": nomenclatura,
                    "Marca": marca,
                    "Modelo": modelo,
                    "Categoría": categoria(equipo),
                })
    if not elementos:
        return pd.DataFrame()
    return pd.DataFrame(elementos).drop_duplicates(subset=["Sede", "Nomenclatura"])


def cargar_checklists(ruta):
    # Estructura real del archivo de la usuaria: A=tipo, D=sección,
    # G=pregunta, K:M=opciones de respuesta.
    tabla = pd.read_excel(ruta, sheet_name="Checklist", header=0, dtype=str).fillna("")
    if tabla.shape[1] < 7:
        raise ValueError("En la hoja 'Checklist' deben existir las columnas A, D y G.")
    preguntas = {}
    tipo_actual = ""
    seccion_actual = "Verificaciones"
    for _, fila in tabla.iterrows():
        a = texto(fila.iloc[0])
        d = texto(fila.iloc[3])
        g = texto(fila.iloc[6])
        if a:
            tipo_actual = normalizado(a)
            seccion_actual = "Verificaciones"
        if d:
            seccion_actual = d
        if not g or not tipo_actual:
            continue
        # Preferir las opciones reales de K:M (también N si existe).
        opciones = []
        for pos in range(10, min(len(fila), 14)):
            opcion = texto(fila.iloc[pos])
            if opcion and normalizado(opcion) != "no aplica" and opcion not in opciones:
                opciones.append(opcion)
        if not opciones:
            opciones = ["Realizada", "No realizada"] if normalizado(seccion_actual) == "labores realizadas" else ["Bueno", "Regular", "Malo"]
        preguntas.setdefault(tipo_actual, []).append({
            "Sección": seccion_actual,
            "Pregunta": g,
            "Opciones": opciones,
        })
    return preguntas


def selector(etiqueta, opciones, clave):
    valores = ["Seleccione una opción"] + sorted(set(opciones), key=normalizado)
    elegido = st.selectbox(etiqueta, valores, key=clave)
    return None if elegido == valores[0] else elegido


# Un solo archivo Excel acumulativo. Los JSON originales son respaldos para
# reconstruir el historial si Excel está abierto o se interrumpe una escritura.
COLUMNAS_MANTENIMIENTOS = [
    "ID mantenimiento", "Fecha", "Hora", "Técnico", "Sede", "Piso", "Zona",
    "Ubicación", "Equipo", "Categoría", "Nomenclatura", "Marca", "Modelo",
    "Observaciones", "Fotografía antes", "Fotografía durante",
    "Fotografía después", "Cantidad de preguntas"
]
COLUMNAS_RESPUESTAS = [
    "ID mantenimiento", "Fecha", "Hora", "Nomenclatura", "Técnico",
    "N.º pregunta", "Sección", "Pregunta", "Respuesta"
]


def seguro_excel(valor):
    """Evita interpretar entradas del técnico como fórmulas de Excel."""
    if valor is None:
        return ""
    contenido = str(valor)
    if contenido.lstrip().startswith(("=", "+", "-", "@")):
        return "'" + contenido
    return contenido[:32767]


@contextmanager
def bloqueo_historial():
    """Impide que dos técnicos actualicen el mismo Excel simultáneamente."""
    descriptor = None
    for intento in range(50):
        try:
            descriptor = os.open(str(ARCHIVO_BLOQUEO), os.O_CREAT | os.O_EXCL | os.O_WRONLY)
            os.write(descriptor, f"{os.getpid()}".encode())
            break
        except FileExistsError:
            time.sleep(0.1)
    if descriptor is None:
        raise RuntimeError("El historial está ocupado por otra escritura. Intenta actualizar nuevamente.")
    try:
        yield
    finally:
        os.close(descriptor)
        ARCHIVO_BLOQUEO.unlink(missing_ok=True)


def configurar_hoja(hoja, columnas):
    hoja.append(columnas)
    hoja.freeze_panes = "A2"
    hoja.auto_filter.ref = f"A1:{hoja.cell(1, len(columnas)).coordinate}"
    for celda in hoja[1]:
        celda.fill = PatternFill("solid", fgColor="075B36")
        celda.font = Font(bold=True, color="FFFFFF")
        celda.alignment = Alignment(wrap_text=True)
    for col in hoja.columns:
        letra = col[0].column_letter
        hoja.column_dimensions[letra].width = 34 if col[0].value in ("Pregunta", "Observaciones") else 23


def sincronizar_historial():
    """Agrega TODOS los JSON no incorporados aún al mismo Excel, sin borrar filas."""
    CARPETA_REGISTROS.mkdir(parents=True, exist_ok=True)
    with bloqueo_historial():
        # Los libros anteriores incluyen Estado entre Observaciones y Fotografía antes.
        # Retirar solo esa columna y conservar todos los registros previos.
        if HISTORIAL_EXCEL.exists():
            libro = load_workbook(HISTORIAL_EXCEL)
            if "Mantenimientos" not in libro.sheetnames or "Respuestas" not in libro.sheetnames:
                raise ValueError("El Excel histórico no contiene las hojas requeridas. No se modificó.")
        else:
            libro = Workbook()
            libro.active.title = "Mantenimientos"
            configurar_hoja(libro.active, COLUMNAS_MANTENIMIENTOS)
            configurar_hoja(libro.create_sheet("Respuestas"), COLUMNAS_RESPUESTAS)

        hoja_m = libro["Mantenimientos"]
        hoja_r = libro["Respuestas"]
        cabeceras = [hoja_m.cell(1, col).value for col in range(1, hoja_m.max_column + 1)]
        if "Estado" in cabeceras:
            hoja_m.delete_cols(cabeceras.index("Estado") + 1, 1)
            hoja_m.auto_filter.ref = f"A1:{hoja_m.cell(1, hoja_m.max_column).coordinate}"
            cambio_esquema = True
        else:
            cambio_esquema = False
        ids_existentes = {str(hoja_m.cell(fila, 1).value) for fila in range(2, hoja_m.max_row + 1)}
        nuevos = 0
        for ruta in sorted(CARPETA_REGISTROS.rglob("registro.json")):
            registro = json.loads(ruta.read_text(encoding="utf-8"))
            identificador = str(registro.get("ID interno", ""))
            if not identificador or identificador in ids_existentes:
                continue
            datos = registro.get("Datos del equipo", {})
            fecha_hora = str(registro.get("Fecha y hora", ""))
            fecha = fecha_hora[:10]
            hora = fecha_hora[11:19]
            tecnico = registro.get("Técnico", "")
            nomenclatura = datos.get("Nomenclatura", "")
            evidencias = registro.get("Fotografías", {})
            respuestas = registro.get("Respuestas", [])
            fila = [
                identificador, fecha, hora, tecnico, datos.get("Sede"), datos.get("Piso"),
                datos.get("Zona"), datos.get("Ubicación"), datos.get("Equipo"),
                datos.get("Categoría"), nomenclatura, datos.get("Marca"), datos.get("Modelo"),
                registro.get("Observaciones", ""),
                evidencias.get("Antes", ""), evidencias.get("Durante", ""),
                evidencias.get("Despues", ""), len(respuestas)
            ]
            hoja_m.append([seguro_excel(v) for v in fila])
            for numero, item in enumerate(respuestas, start=1):
                hoja_r.append([seguro_excel(v) for v in [
                    identificador, fecha, hora, nomenclatura, tecnico, numero,
                    item.get("Sección", ""), item.get("Pregunta", ""), item.get("Respuesta", "")
                ]])
            ids_existentes.add(identificador)
            nuevos += 1

        # Guardar en archivo temporal y reemplazar una sola vez para evitar
        # dañar el historial si Excel está abierto o hay un corte de escritura.
        if nuevos or cambio_esquema or not HISTORIAL_EXCEL.exists():
            temporal = HISTORIAL_EXCEL.with_name(".historial_tmp.xlsx")
            try:
                libro.save(temporal)
                temporal.replace(HISTORIAL_EXCEL)
            finally:
                temporal.unlink(missing_ok=True)
        libro.close()
        return nuevos


def nombre_carpeta(valor):
    """Elimina caracteres peligrosos en nombres de carpetas Windows."""
    valor = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", str(valor)).strip(" .")
    return (valor or "Sin_nomenclatura")[:65]


def fuente_pdf():
    """Permite tildes y caracteres españoles en PDF."""
    if "SigmaDejaVu" not in pdfmetrics.getRegisteredFontNames():
        rutas = [
            BASE / "DejaVuSans.ttf",  # opcional, no hace falta descargarlo
            Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
            Path("C:/Windows/Fonts/arial.ttf"),
        ]
        for ruta in rutas:
            if ruta.exists():
                pdfmetrics.registerFont(TTFont("SigmaDejaVu", str(ruta)))
                return "SigmaDejaVu"
        return "Helvetica"
    return "SigmaDejaVu"


def crear_informe_pdf(registro, destino):
    """Informe narrativo trazable al checklist, con anexo completo y evidencias."""
    nombre_fuente = fuente_pdf()
    estilos = getSampleStyleSheet()
    estilos.add(ParagraphStyle(name="SigmaTitulo", fontName=nombre_fuente, fontSize=16,
        leading=21, textColor=colors.HexColor("#075B36"), spaceAfter=8))
    estilos.add(ParagraphStyle(name="SigmaSubtitulo", fontName=nombre_fuente, fontSize=10,
        leading=15, textColor=colors.HexColor("#24352B"), spaceAfter=6))
    estilos.add(ParagraphStyle(name="SigmaCuerpo", fontName=nombre_fuente, fontSize=9,
        leading=14, spaceAfter=8))
    estilos.add(ParagraphStyle(name="SigmaCelda", fontName=nombre_fuente, fontSize=7.5,
        leading=11))
    estilos.add(ParagraphStyle(name="SigmaSeccion", fontName=nombre_fuente, fontSize=10.5,
        leading=15, textColor=colors.HexColor("#075B36"), spaceBefore=13, spaceAfter=7))

    def par(valor, estilo="SigmaCuerpo"):
        return Paragraph(escape(str(valor or "-")).replace("\n", "<br/>"), estilos[estilo])

    def describir_pregunta(pregunta):
        """Conserva el texto técnico original: no presume labores no reportadas."""
        frase = str(pregunta or "verificación sin descripción").strip().strip("¿? ")
        if frase:
            frase = frase[0].lower() + frase[1:]
        return frase.rstrip(".")

    def unir_frases(frases):
        if not frases:
            return ""
        if len(frases) == 1:
            return frases[0]
        return "; ".join(frases[:-1]) + "; y " + frases[-1]

    datos = registro.get("Datos del equipo", {})
    respuestas = registro.get("Respuestas", [])
    marcas = registro.get("Fotografías", {})
    documento = SimpleDocTemplate(str(destino), pagesize=(595.28, 841.89),
        rightMargin=42, leftMargin=42, topMargin=42, bottomMargin=45,
        title=f"Informe de mantenimiento {registro['ID interno']}", author="SIGMA-AIRE")
    elementos = []
    logo = BASE / "logo_gobernacion.png"
    if logo.exists():
        try:
            im = ImageReader(str(logo))
            ancho, alto = im.getSize()
            elementos.append(PDFImage(str(logo), width=80, height=80 * alto / ancho))
            elementos.append(Spacer(1, 8))
        except Exception:
            pass

    elementos.append(par("SIGMA-AIRE | INFORME TÉCNICO DE MANTENIMIENTO", "SigmaTitulo"))
    elementos.append(par("Gobernación de Antioquia · Dirección de Servicios Generales", "SigmaSubtitulo"))
    elementos.append(par("Registro: " + registro["ID interno"] + "    |    Fecha y hora: " + registro.get("Fecha y hora", "")))
    elementos.append(par("1. Identificación de la intervención", "SigmaSeccion"))
    filas = [
        ("Sede", datos.get("Sede")), ("Piso", datos.get("Piso")),
        ("Zona", datos.get("Zona")), ("Ubicación", datos.get("Ubicación")),
        ("Equipo", datos.get("Equipo")), ("Nomenclatura", datos.get("Nomenclatura")),
        ("Marca", datos.get("Marca")), ("Modelo", datos.get("Modelo")),
        ("Técnico responsable", registro.get("Técnico")),
    ]
    tabla = Table([[par(k, "SigmaCelda"), par(v, "SigmaCelda")] for k, v in filas],
        colWidths=[130, 380], hAlign="LEFT")
    tabla.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#E8F2EC")),
        ("LINEBELOW", (0, 0), (-1, -1), 0.35, colors.HexColor("#D8E5DD")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 8),
        ("RIGHTPADDING", (0, 0), (-1, -1), 8),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]))
    elementos.append(tabla)

    elementos.append(par("2. Descripción y alcance", "SigmaSeccion"))
    equipo = datos.get("Equipo", "equipo")
    nomenclatura = datos.get("Nomenclatura", "sin nomenclatura")
    zona = datos.get("Zona", "zona no especificada")
    sede = datos.get("Sede", "sede no especificada")
    elementos.append(par(
        f"Se documentó la intervención de mantenimiento del equipo {equipo}, identificado con la "
        f"nomenclatura {nomenclatura}, ubicado en {zona}, sede {sede}. El presente informe fue "
        f"elaborado a partir de las verificaciones registradas por {registro.get('Técnico', 'el personal técnico')} "
        f"en SIGMA-AIRE. Las actividades y condiciones descritas corresponden únicamente a las respuestas consignadas."
    ))

    elementos.append(par("3. Desarrollo de la intervención", "SigmaSeccion"))
    secciones = {}
    for item in respuestas:
        seccion = str(item.get("Sección") or "Verificaciones generales")
        secciones.setdefault(seccion, []).append(item)

    respuestas_adversas = {"no realizada", "regular", "malo", "no conforme", "no", "deficiente"}
    se_detectaron_novedades = []
    for seccion, items in secciones.items():
        elementos.append(par(seccion, "SigmaSubtitulo"))
        grupos = {}
        for item in items:
            valor = normalizado(item.get("Respuesta", ""))
            grupos.setdefault(valor, []).append(describir_pregunta(item.get("Pregunta")))
            if valor in respuestas_adversas:
                se_detectaron_novedades.append(item)
        actividades = grupos.get("realizada", []) + grupos.get("realizado", [])
        if actividades:
            elementos.append(par(
                "De acuerdo con el registro técnico, se reportaron como realizadas las siguientes actividades: "
                + unir_frases(actividades) + "."
            ))
        buenas = grupos.get("bueno", []) + grupos.get("conforme", []) + grupos.get("si", [])
        if buenas:
            elementos.append(par(
                "Las siguientes verificaciones recibieron una valoración favorable: "
                + unir_frases(buenas) + "."
            ))
        observadas = [(clave, preguntas) for clave, preguntas in grupos.items()
                      if clave not in {"realizada", "realizado", "bueno", "conforme", "si"}]
        for valor, preguntas in observadas:
            etiqueta = valor or "sin respuesta"
            elementos.append(par(
                f"Se registró la calificación «{etiqueta}» para: " + unir_frases(preguntas) + "."
            ))
    if not respuestas:
        elementos.append(par("El registro no contiene verificaciones técnicas documentadas."))

    elementos.append(par("4. Hallazgos y observaciones", "SigmaSeccion"))
    if se_detectaron_novedades:
        elementos.append(par(
            f"Se identificaron {len(se_detectaron_novedades)} respuesta(s) que requieren revisión o seguimiento:"
        ))
        for item in se_detectaron_novedades:
            elementos.append(par(
                f"{item.get('Sección', 'Verificaciones')}: {describir_pregunta(item.get('Pregunta'))} "
                f"(respuesta: {item.get('Respuesta', 'sin respuesta')})."
            ))
    else:
        elementos.append(par(
            "No se registraron respuestas calificadas como «No realizada», «Regular», «Malo» o «No conforme». "
            "Esto describe el diligenciamiento del checklist y no constituye, por sí solo, una certificación técnica."
        ))
    observacion = str(registro.get("Observaciones") or "").strip()
    if observacion and normalizado(observacion) not in {"ninguna", "ninguno", "sin observaciones", "no", "n/a"}:
        elementos.append(par("Observaciones consignadas por el técnico: " + observacion))
    else:
        elementos.append(par("El técnico no consignó observaciones adicionales."))

    elementos.append(par("5. Conclusión técnica y seguimiento", "SigmaSeccion"))
    if se_detectaron_novedades:
        elementos.append(par(
            "Con base en las respuestas del checklist, la intervención presenta hallazgos que deben "
            "ser evaluados por el responsable del mantenimiento. Se recomienda verificar las condiciones "
            "reportadas, definir las acciones correspondientes y documentar su cierre cuando proceda. "
            "No es posible concluir que todos los componentes se encuentran conformes."
        ))
    else:
        elementos.append(par(
            "Según las respuestas registradas, no se reportaron actividades omitidas ni componentes "
            "calificados en estado regular o malo. Se recomienda conservar este informe como evidencia "
            "documental y continuar con el seguimiento conforme al plan de mantenimiento. "
            "La condición operativa final solo puede confirmarse mediante las pruebas técnicas aplicables."
        ))

    elementos.append(par("6. Anexo de trazabilidad: respuestas del checklist", "SigmaSeccion"))
    elementos.append(par(
        "Se presenta la relación completa de preguntas y respuestas para consulta y verificación de la información que sustenta el informe."
    ))
    seccion_actual = None
    for numero, resp in enumerate(respuestas, 1):
        seccion = resp.get("Sección", "Verificaciones")
        if seccion != seccion_actual:
            seccion_actual = seccion
            elementos.append(par(seccion_actual, "SigmaSubtitulo"))
        pregunta = f"{numero}. {resp.get('Pregunta', '')}"
        respuesta = resp.get("Respuesta", "")
        t = Table([[par(pregunta, "SigmaCelda"), par(respuesta, "SigmaCelda")]],
                  colWidths=[400, 110], hAlign="LEFT")
        t.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LINEBELOW", (0, 0), (-1, -1), 0.3, colors.HexColor("#DFE8E2")),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        elementos.append(t)

    elementos.append(par("7. Evidencia fotográfica", "SigmaSeccion"))
    for clave, titulo in (("Antes", "Antes de la intervención"),
                          ("Durante", "Durante la intervención"),
                          ("Despues", "Después de la intervención")):
        ruta = BASE / marcas.get(clave, "")
        if not ruta.is_file():
            elementos.append(par(f"{titulo}: fotografía no disponible"))
            continue
        try:
            im = ImageReader(str(ruta))
            ancho, alto = im.getSize()
            escala = min(420 / ancho, 230 / alto)
            elementos.append(KeepTogether([
                par(titulo, "SigmaSubtitulo"),
                PDFImage(str(ruta), width=ancho * escala, height=alto * escala),
                Spacer(1, 12),
            ]))
        except Exception:
            elementos.append(par(f"{titulo}: no se pudo insertar la fotografía"))

    def pie(canvas, doc):
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#B7CDBD"))
        canvas.line(42, 33, 553, 33)
        canvas.setFont("Helvetica", 8)
        canvas.setFillColor(colors.HexColor("#56685E"))
        canvas.drawString(42, 22, "SIGMA-AIRE  |  Registro técnico de mantenimiento")
        canvas.drawRightString(553, 22, f"Página {doc.page}")
        canvas.restoreState()
    documento.build(elementos, onFirstPage=pie, onLaterPages=pie)


def guardar_checklist(borrador, datos, tecnico, respuestas, observaciones, fotos, id_actividad=None):
    """Confirma un solo registro por formulario, aun si se repite el envío."""
    identificador = borrador["id"]
    carpeta_equipo = CARPETA_REGISTROS / nombre_carpeta(datos["Nomenclatura"])
    carpeta = carpeta_equipo / f"{borrador['fecha']}_{identificador}"

    registro = {
        "ID interno": identificador,
        "Datos del equipo": datos,
        "Técnico": tecnico.strip(),
        "Fecha y hora": datetime.now(ZoneInfo("America/Bogota")).isoformat(timespec="seconds"),
        "Respuestas": respuestas,
        "Observaciones": observaciones.strip(),
    }
    with bloqueo_historial():
        archivo_json = carpeta / "registro.json"
        if archivo_json.is_file():
            return carpeta, json.loads(archivo_json.read_text(encoding="utf-8")), False

        enlace = vincular_checklist(BASE, registro, id_actividad)
        estado = enlace["Estado"]
        if estado == ESTADO_VARIAS_RUTINAS:
            raise ValueError("Selecciona la actividad que se realizó antes de guardar.")
        if id_actividad is not None and estado != "Vinculado":
            raise ValueError(estado)
        registro["Programación"] = enlace

        carpeta_equipo.mkdir(parents=True, exist_ok=True)
        with TemporaryDirectory(dir=BASE, prefix=".checklist-") as temporal:
            provisional = Path(temporal) / "intervencion"
            provisional.mkdir()
            evidencias = {}
            for etapa, foto in fotos.items():
                extension = Path(foto.name).suffix.lower()
                nombre = f"{etapa}_{nombre_carpeta(datos['Nomenclatura'])}{extension}"
                (provisional / nombre).write_bytes(foto.getvalue())
                evidencias[etapa] = str((carpeta / nombre).relative_to(BASE))

            registro["Fotografías"] = evidencias
            (provisional / "registro.json").write_text(
                json.dumps(registro, ensure_ascii=False, indent=2), encoding="utf-8"
            )
            provisional.rename(carpeta)

    return carpeta, registro, True


def mostrar_checklist(*, independiente=False):
    # Mantener contenido visible incluso mientras falta seleccionar un equipo.
    st.markdown("""<style>
    h1, h2, h3 {color: #075B36;}
    div[data-testid="stFormSubmitButton"] button {background-color:#075B36 !important; border-color:#075B36 !important; color:#fff !important;}
    div[data-testid="stFormSubmitButton"] button:hover {background-color:#06472B !important; border-color:#06472B !important; color:#fff !important;}
    input[type="checkbox"] {accent-color:#075B36 !important;}
    </style>""", unsafe_allow_html=True)

    if independiente:
        logo = BASE / "logo_gobernacion.png"
        if logo.exists():
            st.image(str(logo), width=135)
        st.title("SIGMA-AIRE")
        st.caption("Gobernación de Antioquia | Dirección de Servicios Generales")
    st.header("Registro de mantenimiento preventivo")

    try:
        sincronizar_historial()
    except Exception as error_historial:
        st.warning("Hay registros pendientes de sincronizar al Excel histórico. Verifica que el archivo no esté abierto en Excel.")
        st.caption(str(error_historial))

    comprobante = st.session_state.get("checklist_enviado")
    if comprobante:
        identificador = comprobante["id"]
        carpeta = Path(comprobante["carpeta"])
        if comprobante.get("drive_ok"):
            st.success("Mantenimiento guardado en Google Drive.")
        else:
            st.error("El mantenimiento NO se ha confirmado en Google Drive.")
            st.warning("Conserva esta sesion abierta y usa Reintentar subida.")
            st.caption(comprobante.get("error_drive", "Pendiente de subir."))
            if st.button("Reintentar subida a Google Drive"):
                try:
                    archivo_pdf = carpeta / f"Informe_{identificador}.pdf"
                    if not archivo_pdf.exists():
                        registro = json.loads((carpeta / "registro.json").read_text(encoding="utf-8"))
                        crear_informe_pdf(registro, archivo_pdf)
                    from google_drive_storage import subir_mantenimiento_completo
                    subir_mantenimiento_completo(carpeta, BASE)
                    comprobante["drive_ok"] = True
                    comprobante.pop("error_drive", None)
                    st.rerun()
                except Exception as e:
                    st.error(f"No se pudo sincronizar: {e}")
        st.caption(f"ID del mantenimiento: {identificador}")
        programacion = comprobante.get("programacion", {})
        proxima_fecha = programacion.get("Próxima fecha")
        if proxima_fecha:
            st.metric("Próxima fecha de mantenimiento", datetime.fromisoformat(proxima_fecha).strftime("%d/%m/%Y"))
        elif programacion.get("Estado") == "Vinculado":
            st.info("La ejecución quedó registrada. La próxima fecha requiere una periodicidad de calendario.")
        elif programacion:
            st.info(programacion["Estado"])
        if programacion.get("Seguimiento por horas"):
            st.info(programacion["Seguimiento por horas"])
        if programacion.get("Alerta de revisión"):
            st.warning(programacion["Alerta de revisión"])
        st.caption(f"Carpeta de evidencias: {carpeta.relative_to(BASE)}")

        archivo_pdf = carpeta / f"Informe_{identificador}.pdf"
        if archivo_pdf.is_file():
            st.download_button(
                "Descargar informe de mantenimiento (PDF)",
                data=archivo_pdf.read_bytes(),
                file_name=archivo_pdf.name,
                mime="application/pdf",
                use_container_width=True,
            )
        elif comprobante.get("error_pdf"):
            st.warning("El mantenimiento se guardó. No se pudo generar el PDF: " + comprobante["error_pdf"])

        if st.button("Registrar otro mantenimiento", disabled=not comprobante.get("drive_ok")):
            st.session_state.pop("checklist_enviado")
            st.session_state.pop("borrador_checklist", None)
            st.rerun()
        return

    ruta_inventario = archivo_excel("Inventario")
    ruta_checklists = archivo_excel("Checklists")
    if not ruta_inventario.exists() or not ruta_checklists.exists():
        st.error("Faltan archivos Excel en la misma carpeta de tecnico.py.")
        st.write("Inventario:", ruta_inventario.name, "—", "Encontrado" if ruta_inventario.exists() else "NO ENCONTRADO")
        st.write("Checklists:", ruta_checklists.name, "—", "Encontrado" if ruta_checklists.exists() else "NO ENCONTRADO")
    else:
        try:
            inventario = cargar_inventario(ruta_inventario)
            banco = cargar_checklists(ruta_checklists)
        except Exception as error:
            st.error("No fue posible leer los archivos Excel.")
            st.exception(error)
        else:
            if inventario.empty:
                st.warning("No se encontraron equipos con nomenclatura en el inventario.")
            else:
                st.header("1. Identificación del equipo")
                sede = selector("Sede", inventario["Sede"].tolist(), "sede")
                if sede:
                    d = inventario[inventario["Sede"] == sede]
                    piso = selector("Piso o nivel", d["Piso"].tolist(), "piso")
                    if piso:
                        d = d[d["Piso"] == piso]
                        zona = selector("Zona o dependencia", d["Zona"].tolist(), "zona")
                        if zona:
                            d = d[d["Zona"] == zona]
                            equipo = selector("Tipo de equipo", d["Equipo"].tolist(), "equipo")
                            if equipo:
                                d = d[d["Equipo"] == equipo]
                                nomenclatura = selector("Nomenclatura", d["Nomenclatura"].tolist(), "nomenclatura")
                                if nomenclatura:
                                    datos = d[d["Nomenclatura"] == nomenclatura].iloc[0].to_dict()
                                    st.success(f"Equipo seleccionado: {nomenclatura}")
                                    st.write(f"**Ubicación física:** {datos['Ubicación']}")
                                    st.write(f"**Marca:** {datos['Marca'] or 'No registrada'} | **Modelo:** {datos['Modelo'] or 'No registrado'}")
                                    lista = banco.get(normalizado(datos["Categoría"]), [])
                                    if not lista:
                                        st.warning(f"Checklist pendiente de configurar para: {datos['Categoría']}. Puedes seleccionar el equipo, pero todavía no registrar su mantenimiento.")
                                    else:
                                        st.header("2. Checklist técnico")
                                        st.caption(f"{len(lista)} preguntas cargadas desde {ruta_checklists.name}.")
                                        equipo_actual = (sede, nomenclatura)
                                        borrador = st.session_state.get("borrador_checklist")
                                        if borrador is None or borrador["equipo"] != equipo_actual:
                                            hoy = datetime.now(ZoneInfo("America/Bogota"))
                                            borrador = {
                                                "equipo": equipo_actual,
                                                "id": f"M-{hoy:%y%m%d}-{uuid.uuid4().hex[:6].upper()}",
                                                "fecha": hoy.date().isoformat(),
                                            }
                                            st.session_state["borrador_checklist"] = borrador
                                        clave = borrador["id"]
                                        try:
                                            rutinas = leer_cronograma(archivo_cronograma(BASE))
                                            candidatas = rutinas_del_equipo(rutinas, {"Datos del equipo": datos})
                                        except (OSError, ValueError, KeyError):
                                            candidatas = []
                                        actividades = {r[COLUMNA_ID]: r for r in candidatas}
                                        descripciones = [r["_actividad"] for r in candidatas]
                                        etiquetas = {
                                            k: (
                                                f"{r['_actividad']} ({r['_periodicidad']})"
                                                if descripciones.count(r["_actividad"]) > 1
                                                else r["_actividad"]
                                            )
                                            for k, r in actividades.items()
                                        }
                                        with st.form(f"form_{clave}"):
                                            actividad = None
                                            if len(candidatas) > 1:
                                                actividad = st.selectbox(
                                                    "Actividad realizada", list(actividades),
                                                    index=None, format_func=etiquetas.__getitem__,
                                                )
                                            tecnico = st.text_input("Nombre completo del técnico")
                                            respuestas = []
                                            seccion_previa = ""
                                            for i, item in enumerate(lista):
                                                if item["Sección"] != seccion_previa:
                                                    st.markdown(f"#### {item['Sección']}")
                                                    seccion_previa = item["Sección"]
                                                respuesta = st.radio(
                                                    f"{i+1}. {item['Pregunta']}", item["Opciones"],
                                                    index=None, key=f"{clave}_p_{i}",
                                                )
                                                respuestas.append({"Sección": item["Sección"], "Pregunta": item["Pregunta"], "Respuesta": respuesta})
                                            st.header("3. Evidencias del mantenimiento")
                                            antes = st.file_uploader("Fotografía antes", type=["jpg", "jpeg", "png"])
                                            durante = st.file_uploader("Fotografía durante", type=["jpg", "jpeg", "png"])
                                            despues = st.file_uploader("Fotografía después", type=["jpg", "jpeg", "png"])
                                            observaciones = st.text_area("Observaciones técnicas")
                                            conforme = st.checkbox("Confirmo que los datos corresponden al equipo intervenido")
                                            enviar = st.form_submit_button("Registrar mantenimiento", type="primary", use_container_width=True)
                                        if enviar:
                                            fotos = {"Antes": antes, "Durante": durante, "Despues": despues}
                                            novedad = any(normalizado(x["Respuesta"]) in {"no realizada", "regular", "malo", "no conforme"} for x in respuestas)
                                            if len(candidatas) > 1 and actividad is None:
                                                st.error("Selecciona la actividad que se realizó.")
                                            elif not tecnico.strip():
                                                st.error("Ingresa el nombre del técnico.")
                                            elif any(x["Respuesta"] is None for x in respuestas):
                                                st.error("Responde todas las preguntas del checklist.")
                                            elif any(f is None for f in fotos.values()):
                                                st.error("Debes adjuntar las tres fotografías: antes, durante y después.")
                                            elif any(f.size > 5 * 1024 * 1024 for f in fotos.values()):
                                                st.error("Cada fotografía debe pesar máximo 5 MB.")
                                            elif novedad and not observaciones.strip():
                                                st.error("Debes describir las novedades encontradas.")
                                            elif not conforme:
                                                st.error("Debes confirmar la información del registro.")
                                            else:
                                                try:
                                                    carpeta, registro, nuevo = guardar_checklist(
                                                        borrador, datos, tecnico, respuestas, observaciones, fotos, actividad
                                                    )
                                                except Exception as error:
                                                    st.error("No se pudo guardar el mantenimiento.")
                                                    st.exception(error)
                                                else:
                                                    identificador = registro["ID interno"]
                                                    comprobante = {
                                                        "id": identificador, "carpeta": str(carpeta),
                                                        "programacion": registro.get("Programación", {}),
                                                    }
                                                    st.session_state["checklist_enviado"] = comprobante
                                                    if nuevo:
                                                        archivo_pdf = carpeta / f"Informe_{identificador}.pdf"
                                                        temporal_pdf = carpeta / f".Informe_{identificador}.tmp"
                                                        try:
                                                            crear_informe_pdf(registro, temporal_pdf)
                                                            temporal_pdf.replace(archivo_pdf)
                                                        except Exception as error:
                                                            comprobante["error_pdf"] = str(error)
                                                    # La intervencion solo se confirma cuando JSON,
                                                    # fotografias e informe han llegado a Drive.
                                                    try:
                                                        from google_drive_storage import subir_mantenimiento_completo
                                                        if comprobante.get("error_pdf"):
                                                            raise RuntimeError("No se pudo crear el informe PDF; reintenta la sincronización.")
                                                        subir_mantenimiento_completo(carpeta, BASE)
                                                        comprobante["drive_ok"] = True
                                                    except Exception as error_nube:
                                                        comprobante["drive_ok"] = False
                                                        comprobante["error_drive"] = str(error_nube)
                                                    st.rerun()
                else:
                    st.caption("Selecciona una sede para comenzar.")


if __name__ == "__main__":
    st.set_page_config(page_title="SIGMA-AIRE | Checklist técnico", layout="centered")
    mostrar_checklist(independiente=True)
