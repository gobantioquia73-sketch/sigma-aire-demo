"""Sincronizacion de prueba SIGMA-AIRE -> Drive mediante OAuth drive.file.

El sistema crea su propia carpeta en Mi unidad; NO puede acceder a una carpeta
preexistente por su ID solo con drive.file. Mueva la carpeta creada en Drive
manualmente dentro de SIGMA-AIRE/Pruebas si desea organizarla alli.
"""
from __future__ import annotations

from io import BytesIO
import json
import mimetypes
from pathlib import Path

from google.oauth2.credentials import Credentials
from google.auth.transport.requests import Request
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload, MediaIoBaseDownload

SCOPES = ["https://www.googleapis.com/auth/drive.file"]
FOLDER_MIME = "application/vnd.google-apps.folder"
ROOT_NAME = "SIGMA-AIRE - Datos de prueba"


def _config():
    import streamlit as st
    try:
        cfg = st.secrets["google_drive"]
        datos = {clave: str(cfg[clave]) for clave in ("client_id", "client_secret", "refresh_token")}
    except (KeyError, FileNotFoundError) as exc:
        raise RuntimeError("No se han configurado las credenciales de Google Drive en Streamlit Secrets.") from exc
    return datos


def servicio():
    cfg = _config()
    cred = Credentials(
        token=None,
        refresh_token=cfg["refresh_token"],
        token_uri="https://oauth2.googleapis.com/token",
        client_id=cfg["client_id"],
        client_secret=cfg["client_secret"],
        scopes=SCOPES,
    )
    cred.refresh(Request())
    return build("drive", "v3", credentials=cred, cache_discovery=False)


def _escape(nombre):
    return nombre.replace("\\", "\\\\").replace("'", "\\'")


def _buscar(srv, padre, nombre, tipo=None):
    filtro = (f"name = '{_escape(nombre)}' and trashed = false "
              f"and '{_escape(padre)}' in parents")
    if tipo:
        filtro += f" and mimeType = '{tipo}'"
    r = srv.files().list(q=filtro, fields="nextPageToken,files(id,name,mimeType)",
                         page_size=100).execute()
    return next((item for item in r.get("files", []) if item["name"] == nombre), None)


def _carpeta(srv, padre, nombre):
    actual = _buscar(srv, padre, nombre, FOLDER_MIME)
    if actual:
        return actual["id"]
    return srv.files().create(body={"name": nombre, "mimeType": FOLDER_MIME,
                                    "parents": [padre]}, fields="id").execute()["id"]


def carpeta_raiz(srv):
    return _carpeta(srv, "root", ROOT_NAME)


def _ruta_padre(srv, raiz, partes):
    padre = raiz
    for nombre in partes:
        padre = _carpeta(srv, padre, nombre)
    return padre


def subir_archivo(srv, raiz, origen, base):
    origen, base = Path(origen), Path(base)
    relativo = origen.relative_to(base)
    padre = _ruta_padre(srv, raiz, relativo.parts[:-1])
    actual = _buscar(srv, padre, origen.name)
    tipo = mimetypes.guess_type(origen.name)[0] or "application/octet-stream"
    contenido = MediaIoBaseUpload(BytesIO(origen.read_bytes()), mimetype=tipo,
                                  resumable=False)
    if actual:
        return srv.files().update(fileId=actual["id"], media_body=contenido,
                                  fields="id").execute()["id"]
    return srv.files().create(body={"name": origen.name, "parents": [padre]},
                              media_body=contenido, fields="id").execute()["id"]


def subir_carpeta(local, raiz_local):
    """Sube todos los archivos de una carpeta, incluida su estructura."""
    local, raiz_local = Path(local), Path(raiz_local)
    srv = servicio()
    raiz = carpeta_raiz(srv)
    archivos = sorted(p for p in local.rglob("*") if p.is_file()
                      and not p.name.startswith("."))
    for archivo in archivos:
        subir_archivo(srv, raiz, archivo, raiz_local)
    return len(archivos)


def subir_documento_y_indice(local, indice, raiz_local):
    srv = servicio()
    raiz = carpeta_raiz(srv)
    # Primero el archivo, despues el indice. No indicar exito si alguna subida falla.
    subir_archivo(srv, raiz, local, raiz_local)
    subir_archivo(srv, raiz, indice, raiz_local)


def _listar_hijos(srv, padre):
    token = None
    while True:
        resp = srv.files().list(q=f"'{_escape(padre)}' in parents and trashed = false",
                                fields="nextPageToken,files(id,name,mimeType,size)",
                                page_size=1000, page_token=token).execute()
        yield from resp.get("files", [])
        token = resp.get("nextPageToken")
        if not token:
            break


def _descargar_carpeta(srv, folder_id, destino, *, overwrite=False):
    destino = Path(destino)
    destino.mkdir(parents=True, exist_ok=True)
    for item in _listar_hijos(srv, folder_id):
        nombre = item["name"]
        if nombre in (".", "..") or "/" in nombre or "\\" in nombre:
            continue
        salida = destino / nombre
        if item["mimeType"] == FOLDER_MIME:
            _descargar_carpeta(srv, item["id"], salida, overwrite=overwrite)
        elif overwrite or not salida.exists():
            # Limite de seguridad por archivo: 40 MB, suficiente para fotos y PDF de prueba.
            if int(item.get("size", "0")) > 40 * 1024 * 1024:
                continue
            bio = BytesIO()
            descargar = MediaIoBaseDownload(bio, srv.files().get_media(fileId=item["id"]))
            terminado = False
            while not terminado:
                _, terminado = descargar.next_chunk()
            temporal = salida.with_name(".descarga_" + salida.name)
            temporal.write_bytes(bio.getvalue())
            temporal.replace(salida)


def descargar_datos(base):
    """Copia la informacion persistida en Drive hacia el disco temporal Streamlit."""
    base = Path(base)
    srv = servicio()
    raiz = carpeta_raiz(srv)
    # Listamos las carpetas de datos, sin eliminar copias locales pendientes.
    for nombre in ("Registros_Mantenimiento", "Documentos"):
        carpeta = _buscar(srv, raiz, nombre, FOLDER_MIME)
        if carpeta:
            _descargar_carpeta(srv, carpeta["id"], base / nombre)
    return raiz


def url_carpeta_raiz():
    srv = servicio()
    raiz = carpeta_raiz(srv)
    return f"https://drive.google.com/drive/folders/{raiz}"


def subir_mantenimiento_completo(carpeta, base):
    """Sincroniza evidencias y copia Excel historico consolidado a Drive."""
    subir_carpeta(carpeta, base)
    from tecnico import sincronizar_historial, HISTORIAL_EXCEL
    sincronizar_historial()
    srv = servicio()
    raiz = carpeta_raiz(srv)
    subir_archivo(srv, raiz, HISTORIAL_EXCEL, base)
