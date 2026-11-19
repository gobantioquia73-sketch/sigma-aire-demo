"""Asocia checklists con rutinas del cronograma y calcula fechas de calendario."""
from calendar import monthrange
from datetime import date, datetime
from functools import lru_cache
from hashlib import sha256
import json
from pathlib import Path
import re
from tempfile import TemporaryDirectory
import unicodedata

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel

NOMBRE_CRONOGRAMA = "Cronograma.xlsx"
FRECUENCIAS = {"mensual": 1, "bimestral": 2, "trimestral": 3, "semestral": 6, "anual": 12}
RESPUESTAS_COMPLETAS = {"realizada", "realizado", "bueno", "buena", "conforme", "si"}
ESTADO_REVISION_ANTERIOR = "Pendiente: el checklist contiene resultados que requieren revisión."
ESTADO_VARIAS_RUTINAS = "Pendiente: el equipo tiene varias filas. Se requiere identificar la actividad realizada."
COLUMNA_ID = "ID de actividad"
AVISO_HOROMETRO = "Verificar también las horas acumuladas en el horómetro."


def normalizar(valor):
    texto = unicodedata.normalize("NFD", str(valor if valor is not None else ""))
    return " ".join("".join(c for c in texto if not unicodedata.combining(c)).casefold().split())


def archivo_cronograma(base):
    ruta = base / NOMBRE_CRONOGRAMA
    if ruta.is_file():
        return ruta
    opciones = [p for p in base.glob("*.xlsx") if not p.name.startswith("~$")
                and "cronograma" in p.stem.lower() and p.is_file()]
    if len(opciones) == 1:
        return opciones[0]
    if opciones:
        raise ValueError(f"Hay varias versiones del cronograma. Nombra la versión vigente {NOMBRE_CRONOGRAMA}.")
    raise FileNotFoundError(f"Guarda {NOMBRE_CRONOGRAMA} junto a app.py y tecnico.py.")


def fecha_excel(valor, epoca):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    if isinstance(valor, (float, int)) and not isinstance(valor, bool):
        convertido = from_excel(valor, epoca)
        return convertido.date() if isinstance(convertido, datetime) else None
    if isinstance(valor, str):
        for formato in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
            try:
                return datetime.strptime(valor.strip(), formato).date()
            except ValueError:
                continue
    return None


@lru_cache(maxsize=2)
def _leer_cronograma(ruta, version, tamano):
    libro = load_workbook(ruta, read_only=True, data_only=True)
    try:
        hoja = libro["CRONOGRAMA"]
        filas = iter(hoja.values)
        encabezados = next(filas)
        columnas = {normalizar(valor): i for i, valor in enumerate(encabezados) if valor}
        claves = {
            "Sede": ("sede",), "Nomenclatura": ("nomenclatura",),
            "Actividad": ("actividad concreta", "actividades de mantenimiento", "actividad"),
            "Periodicidad": ("periodicidad", "periodicidades por actividad"),
            "Fecha programada": ("fecha programada",),
        }
        indices = {campo: next((columnas[n] for n in nombres if n in columnas), None)
                   for campo, nombres in claves.items()}
        faltantes = [campo for campo, indice in indices.items() if indice is None]
        if faltantes:
            raise ValueError("Faltan columnas en CRONOGRAMA: " + ", ".join(faltantes))

        rutinas = []
        for fila in filas:
            sede, codigo = (normalizar(fila[indices[c]]) for c in ("Sede", "Nomenclatura"))
            if not sede or not codigo:
                continue
            datos = {str(c).strip(): v for c, v in zip(encabezados, fila) if c}
            actividad = normalizar(fila[indices["Actividad"]])
            frecuencia = normalizar(fila[indices["Periodicidad"]])
            identidad = json.dumps([sede, codigo, actividad, frecuencia], ensure_ascii=False)
            datos[COLUMNA_ID] = "ACT-" + sha256(identidad.encode()).hexdigest()[:16].upper()
            datos["Fecha programada"] = fecha_excel(fila[indices["Fecha programada"]], libro.epoch)
            datos["_equipo"] = (sede, codigo)
            datos["_actividad"] = str(fila[indices["Actividad"]] or "").strip()
            datos["_periodicidad"] = str(fila[indices["Periodicidad"]] or "").strip()
            meses = FRECUENCIAS.get(frecuencia)
            indice_meses = columnas.get("meses ciclo", columnas.get("meses ciclo*"))
            ciclo = fila[indice_meses] if indice_meses is not None else None
            ciclo_explicito = ciclo not in (None, "")
            if ciclo_explicito:
                try:
                    if float(ciclo) != meses:
                        meses = None
                except (TypeError, ValueError):
                    meses = None
            por_horas = bool(re.search(r"\d[\d., ]*\s*(?:horas|hrs?\b)", actividad))
            if por_horas and not ciclo_explicito:
                meses = None
            datos["_por_horas"] = por_horas
            datos["_meses"] = meses if actividad else None
            rutinas.append(datos)
        return rutinas
    finally:
        libro.close()


def leer_cronograma(ruta):
    estado = ruta.stat()
    return _leer_cronograma(ruta, estado.st_mtime_ns, estado.st_size)


def vincular_checklist(base, registro, id_actividad=None):
    """Vincula el envío con su rutina y conserva la alerta de revisión."""
    alerta = alerta_revision(registro)
    try:
        rutinas = leer_cronograma(archivo_cronograma(base))
    except (OSError, ValueError, KeyError) as error:
        return {"Estado": f"Pendiente: {error}", "Alerta de revisión": alerta}
    enlace = vincular_rutina(rutinas, registro, id_actividad)
    enlace["Alerta de revisión"] = alerta
    return enlace


def alerta_revision(registro):
    respuestas = {normalizar(r.get("Respuesta")): r.get("Respuesta") for r in registro["Respuestas"]}
    hallazgos = sorted(respuestas[clave] for clave in respuestas.keys()
                       - RESPUESTAS_COMPLETAS - {"no aplica", ""})
    if hallazgos:
        return "Revisar respuestas: " + ", ".join(hallazgos) + "."
    if not respuestas.keys() & RESPUESTAS_COMPLETAS:
        return "Revisar: el checklist no contiene respuestas conformes."
    return ""


def rutinas_del_equipo(rutinas, registro):
    equipo = registro["Datos del equipo"]
    clave = (normalizar(equipo.get("Sede")), normalizar(equipo.get("Nomenclatura")))
    return [r for r in rutinas if r["_equipo"] == clave]


def vincular_rutina(rutinas, registro, id_actividad=None):
    candidatas = rutinas_del_equipo(rutinas, registro)
    if id_actividad is not None:
        candidatas = [r for r in candidatas if r[COLUMNA_ID] == id_actividad]
        if len(candidatas) != 1:
            return {"Estado": "Pendiente: la actividad seleccionada no identifica una sola rutina del equipo."}
    if not candidatas:
        return {"Estado": "Pendiente: el equipo no figura en el cronograma."}
    if len(candidatas) != 1:
        return {"Estado": ESTADO_VARIAS_RUTINAS}
    rutina = candidatas[0]
    ejecucion = datetime.fromisoformat(registro["Fecha y hora"]).date()
    enlace = {
        "Estado": "Vinculado",
        COLUMNA_ID: rutina[COLUMNA_ID],
        "Fecha de ejecución": ejecucion.isoformat(),
    }
    if rutina["Fecha programada"]:
        enlace["Fecha programada inicial"] = rutina["Fecha programada"].isoformat()
    if rutina["_meses"]:
        enlace["Próxima fecha"] = sumar_meses(ejecucion, rutina["_meses"]).isoformat()
    if rutina["_por_horas"]:
        enlace["Seguimiento por horas"] = AVISO_HOROMETRO
    return enlace


def asignar_actividad(base, ruta, id_actividad):
    """Confirma una rutina para un checklist guardado que requiere selección."""
    candado = ruta.with_name(".asignacion.lock")
    try:
        candado.touch(exist_ok=False)
    except FileExistsError as error:
        raise ValueError("Otro usuario está vinculando este checklist. Actualiza el cronograma.") from error
    try:
        registro = json.loads(ruta.read_text(encoding="utf-8"))
        enlace_anterior = registro.get("Programación", {})
        if enlace_anterior.get("Estado") != ESTADO_VARIAS_RUTINAS:
            raise ValueError("El checklist ya no requiere asignación. Actualiza el cronograma.")
        rutinas = leer_cronograma(archivo_cronograma(base))
        enlace = vincular_rutina(rutinas, registro, id_actividad)
        if enlace["Estado"] != "Vinculado":
            raise ValueError(enlace["Estado"])
        enlace["Alerta de revisión"] = alerta_revision(registro)
        registro["Programación"] = enlace
        with TemporaryDirectory(dir=ruta.parent) as carpeta_temporal:
            temporal = Path(carpeta_temporal) / "registro.tmp"
            temporal.write_text(json.dumps(registro, ensure_ascii=False, indent=2), encoding="utf-8")
            temporal.replace(ruta)
    finally:
        candado.unlink(missing_ok=True)


def sumar_meses(fecha, meses):
    anio, indice = divmod(fecha.year * 12 + fecha.month - 1 + meses, 12)
    mes = indice + 1
    return date(anio, mes, min(fecha.day, monthrange(anio, mes)[1]))


def consultar_programacion(rutinas, carpeta_registros):
    ultimas = {}
    alertas = []
    omitidos = 0
    pendientes = 0
    por_asignar = {}
    for ruta in carpeta_registros.rglob("registro.json"):
        try:
            registro = json.loads(ruta.read_text(encoding="utf-8"))
            enlace = registro.get("Programación", {})
            if enlace.get("Estado") == ESTADO_REVISION_ANTERIOR:
                # Recuperar registros detenidos por la regla anterior al consultar.
                enlace = vincular_rutina(rutinas, registro)
                enlace["Alerta de revisión"] = alerta_revision(registro)
            if enlace.get("Alerta de revisión"):
                alertas.append({
                    "Fecha": datetime.fromisoformat(registro["Fecha y hora"]).date(),
                    "ID del mantenimiento": registro.get("ID interno", ""),
                    "Nomenclatura": registro["Datos del equipo"].get("Nomenclatura", ""),
                    "Alerta": enlace["Alerta de revisión"],
                })
            if enlace.get("Estado") == "Vinculado":
                clave = enlace[COLUMNA_ID]
                fecha = date.fromisoformat(enlace["Fecha de ejecución"])
                actual = ultimas.get(clave)
                if actual is None or fecha > actual:
                    ultimas[clave] = fecha
            elif enlace:
                pendientes += 1
                if registro.get("Programación", {}).get("Estado") == ESTADO_VARIAS_RUTINAS:
                    por_asignar[ruta] = registro
        except (OSError, ValueError, KeyError, AttributeError, TypeError):
            omitidos += 1

    filas = []
    for rutina in rutinas:
        ultima = ultimas.get(rutina[COLUMNA_ID])
        meses = rutina["_meses"]
        fila = {k: v for k, v in rutina.items() if not k.startswith("_")}
        fila["Última ejecución registrada"] = ultima
        fila["Próxima fecha"] = sumar_meses(ultima, meses) if ultima and meses else None
        fila["Seguimiento por horas"] = AVISO_HOROMETRO if rutina["_por_horas"] else ""
        filas.append(fila)
    alertas.sort(key=lambda alerta: alerta["Fecha"], reverse=True)
    return filas, omitidos, pendientes, alertas, por_asignar
