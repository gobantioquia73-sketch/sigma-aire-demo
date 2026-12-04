"""Indicador de cobertura de ejecución de actividades programadas de SIGMA-AIRE.

Fuentes: Cronograma.xlsx (hoja CRONOGRAMA) y archivos registro.json de Drive
(descargados al inicio por app.py). No modifica el cronograma ni el histórico.
"""
from collections import defaultdict
from datetime import date, datetime
import json
from pathlib import Path

from programacion import COLUMNA_ID, archivo_cronograma, leer_cronograma, sumar_meses


def calcular_cumplimiento(base, anio, sede="Todas", hoy=None):
    """Devuelve el avance de ejecución sobre vencimientos hasta la fecha de corte.

    Es cobertura de actividades (NO puntualidad ni conformidad técnica). Cada
    intervención válida suma como máximo una ejecución de su actividad; el
    numerador se limita al número de vencimientos de esa actividad.
    """
    base = Path(base)
    hoy = hoy or date.today()
    corte = min(date(int(anio), 12, 31), hoy)
    comienzo = date(int(anio), 1, 1)
    rutinas = leer_cronograma(archivo_cronograma(base))
    por_id = {}
    sin_calendario = 0
    inconsistentes = set()
    for rutina in rutinas:
        if sede != "Todas" and str(rutina.get("Sede", "")).strip() != sede:
            continue
        clave = rutina[COLUMNA_ID]
        primera = rutina.get("Fecha programada")
        meses = rutina.get("_meses")
        if not isinstance(primera, date) or not isinstance(meses, int) or meses <= 0:
            sin_calendario += 1
            continue
        if clave in por_id:
            previa = por_id[clave]
            if previa["Fecha programada"] != primera or previa["_meses"] != meses:
                inconsistentes.add(clave)
            continue
        por_id[clave] = rutina
    for clave in inconsistentes:
        por_id.pop(clave, None)

    ejecuciones = defaultdict(set)
    sin_vinculo = 0
    carpeta = base / "Registros_Mantenimiento"
    for ruta in carpeta.rglob("registro.json") if carpeta.exists() else []:
        try:
            registro = json.loads(ruta.read_text(encoding="utf-8"))
            id_mantenimiento = str(registro.get("ID interno", "")).strip()
            vinculo = registro.get("Programación", {})
            clave = vinculo.get(COLUMNA_ID)
            fecha_txt = vinculo.get("Fecha de ejecución") or str(registro["Fecha y hora"])[:10]
            fecha = date.fromisoformat(str(fecha_txt)[:10])
            if not (comienzo <= fecha <= corte) or not id_mantenimiento:
                continue
            if vinculo.get("Estado") == "Vinculado" and clave in por_id:
                ejecuciones[clave].add(id_mantenimiento)
            else:
                sin_vinculo += 1
        except (ValueError, KeyError, TypeError, OSError, AttributeError):
            continue

    detalle = []
    for clave, rutina in por_id.items():
        fecha = rutina["Fecha programada"]
        fechas_anuales = set()
        # También contamos el plan futuro del año seleccionado, sin llamarlo incumplimiento.
        fin_anio = date(int(anio), 12, 31)
        for _ in range(5000):
            if fecha > fin_anio:
                break
            if fecha >= comienzo:
                fechas_anuales.add(fecha)
            proxima = sumar_meses(fecha, rutina["_meses"])
            if proxima <= fecha:
                break
            fecha = proxima
        if not fechas_anuales:
            continue
        programados = sum(1 for f in fechas_anuales if f <= corte)
        futuras = len(fechas_anuales) - programados
        ejecutados = min(programados, len(ejecuciones[clave]))
        detalle.append({
            "Sede": str(rutina.get("Sede", "")),
            "Nomenclatura": str(rutina.get("Nomenclatura", "")),
            "Actividad": rutina["_actividad"],
            "Periodicidad": rutina["_periodicidad"],
            "Programados en el año": len(fechas_anuales),
            "Programados al corte": programados,
            "Futuros": futuras,
            "Ejecutados vinculados": ejecutados,
            "Pendientes": programados - ejecutados,
            "ID de actividad": clave,
        })
    detalle.sort(key=lambda r: (r["Sede"], r["Nomenclatura"], r["Actividad"]))
    programados = sum(r["Programados al corte"] for r in detalle)
    programados_anio = sum(r["Programados en el año"] for r in detalle)
    futuras = sum(r["Futuros"] for r in detalle)
    ejecutados = sum(r["Ejecutados vinculados"] for r in detalle)
    advertencias = []
    if corte < comienzo:
        advertencias.append("El año seleccionado todavía no comienza: las actividades se muestran como futuras.")
    if sin_calendario:
        advertencias.append(f"{sin_calendario} fila(s) sin fecha o periodicidad de calendario válida, excluidas del indicador.")
    if inconsistentes:
        advertencias.append(f"{len(inconsistentes)} actividad(es) duplicadas con fechas incompatibles; revisar el cronograma.")
    if sin_vinculo:
        advertencias.append(f"{sin_vinculo} registro(s) del periodo sin actividad vinculada al cronograma; no se sumaron como ejecutados.")
    return {"programados": programados, "programados_anio": programados_anio,
            "futuras": futuras, "ejecutados": ejecutados,
            "porcentaje": round(ejecutados * 100 / programados, 1) if programados else None,
            "detalle": detalle, "sin_calendario": sin_calendario,
            "sin_vinculo": sin_vinculo, "corte": corte,
            "advertencias": advertencias}
