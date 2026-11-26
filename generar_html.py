#!/usr/bin/env python3  # Línea "shebang": permite ejecutar el archivo directamente con Python 3 en Linux/macOS
"""Genera un HTML "Moduladores Atmosféricos" con las imágenes de Lista_de_Insumos.xlsx incrustadas.

Reglas de consulta: fecha de hoy en las URL "variable", retroceso de días con 404, reintentos,
validación de imagen y logs de auditoría. Cada imagen se incrusta (base64) dentro de un único archivo HTML.

Salida:  <salida>/Moduladores_Atmosfericos_<YYYYMMDD>.html   (se sobrescribe si ya existe)

Distribución de la página:
  - Un título central por cada Variable (en el orden de la tabla).
  - Columna izquierda: filas con Carpeta = Seguimiento.
  - Columna derecha:   filas con Carpeta = Pronostico o Seguim_Pronos.
  - Si una Variable tiene un solo tipo de información, sus mapas van en filas de máximo 4 mapas (la última
    fila queda centrada) bajo el título que corresponde: Seguimiento, Pronóstico o Seguimiento-Pronóstico.
  - Al hacer clic en un mapa se amplía (clic de nuevo: tamaño real; otro clic o Esc: cerrar) sin duplicar la imagen en el archivo.
  - Al inicio hay un índice con el diseño Capítulo > Subcapítulo > Título (columnas Capitulo, Subcapitulo y
    Titulo de la tabla): cada Capítulo es un encabezado, cada Subcapítulo una tarjeta con sus Títulos como
    enlaces y, si no hay Subcapítulo, los Títulos van como botones. Cada Título lleva a la sección de su
    Variable. Cada Variable y un botón flotante permiten volver al índice.
  - El título de cada mapa es la columna Insumo. Solo se incluyen filas con Descargar = "si".
"""
import argparse  # Para leer los argumentos de la línea de comandos
import base64  # Para incrustar las imágenes dentro del HTML (data URI)
import getpass  # Para registrar el usuario que ejecuta el script (auditoría)
import hashlib  # Para calcular el SHA-256 de cada imagen (auditoría)
import html  # Para escapar los textos de la tabla antes de ponerlos en el HTML
import json  # Para escribir los registros de auditoría en formato JSON
import logging  # Para el log de ejecución (archivo + pantalla)
import os  # Para reemplazar archivos de forma atómica
import platform  # Para registrar versión de Python y sistema operativo
import re  # Para limpiar los nombres al crear identificadores de enlace
import socket  # Para registrar el nombre del equipo (auditoría)
import sys  # Para stdout y el código de salida del programa
import time  # Para medir duración y esperar entre reintentos
import urllib.error  # Excepciones HTTP/red de urllib
import urllib.request  # Cliente HTTP de la librería estándar (sin dependencias)
import unicodedata  # Para quitar acentos al crear identificadores de enlace
import uuid  # Para generar un identificador único por ejecución
from datetime import date, datetime, timedelta, timezone  # Manejo de fechas y horas
from pathlib import Path  # Manejo de rutas de forma portable

BASE = Path(__file__).resolve().parent  # Carpeta donde vive este script (rutas por defecto)
FECHA_RE = re.compile(r"(?<!\d)(\d{8})(?!\d)")  # Busca exactamente 8 dígitos seguidos (YYYYMMDD) en una URL
USER_AGENT = "Mozilla/5.0 (compatible; moduladores-climaticos/1.0)"  # Identificación enviada al servidor
log = logging.getLogger("moduladores")  # Logger principal de la aplicación
TITULO = "Moduladores Atmosféricos"  # Título principal de la página
IZQUIERDA = {"seguimiento"}  # Valores de Carpeta que van en la columna izquierda
ETIQUETAS = {"seguimiento": "Seguimiento", "pronostico": "Pronóstico", "pronóstico": "Pronóstico", "seguim_pronos": "Seguimiento-Pronóstico"}  # Título que corresponde a cada tipo de Carpeta
DERECHA = {"pronostico", "pronóstico", "seguim_pronos"}  # Valores de Carpeta que van en la columna derecha (junto a los pronósticos)

CSS = """
:root{--bg:#f4f6f8;--card:#fff;--txt:#1d2733;--sub:#5b6b7b;--line:#d8dee4;--acc:#0b5cad;--warn:#b45309}
@media (prefers-color-scheme:dark){:root{--bg:#10151b;--card:#1a222b;--txt:#e6ebf0;--sub:#9aa9b8;--line:#2b3744;--acc:#6ab0f3;--warn:#f0b35a}}
*{box-sizing:border-box}
body{margin:0;background:var(--bg);color:var(--txt);font:16px/1.4 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif}
header{padding:28px 16px 8px;text-align:center}
h1{margin:0;font-size:2rem}
.meta{color:var(--sub);font-size:.9rem;margin-top:6px}
main{max-width:1500px;margin:0 auto;padding:0 16px 40px}
html{scroll-behavior:smooth}
@media (prefers-reduced-motion:reduce){html{scroll-behavior:auto}}
section{scroll-margin-top:12px}
h2{position:relative;text-align:center;margin:40px 0 12px;padding:10px 96px;background:var(--acc);color:#fff;border-radius:8px;font-size:1.4rem}
.cols{display:grid;grid-template-columns:1fr 1fr;gap:16px;align-items:start}
.gtitulo,.col h4{margin:0 0 8px;color:var(--sub);font-size:.85rem;text-transform:uppercase;letter-spacing:.06em;text-align:center}
figure{margin:0 0 16px;padding:12px;background:var(--card);border:1px solid var(--line);border-radius:8px}
figure h3{margin:0 0 8px;font-size:1rem;text-align:center}
figure img{display:block;width:80%;max-width:560px;height:auto;margin:0 auto}
.nota{margin-top:6px;font-size:.8rem;color:var(--warn)}
.fallo{padding:24px 12px;text-align:center;color:var(--warn);border:1px dashed var(--warn);border-radius:6px}
#indice{margin:20px 0 0;padding:14px 16px;background:var(--card);border:1px solid var(--line);border-radius:8px}
#indice h2{all:unset;display:block;margin-bottom:4px;text-align:center;color:var(--sub);font-size:.85rem;font-weight:700;text-transform:uppercase;letter-spacing:.06em}
#indice .cap{margin:16px 0 12px;padding:8px 12px;background:var(--acc);color:#fff;text-align:center;border-radius:8px;font-size:1.15rem}
.tarjetas{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:16px}
.tarjeta{padding:12px;background:var(--card);border:1px solid var(--line);border-radius:8px}
.tarjeta h4{margin:0 0 8px;padding-bottom:8px;border-bottom:1px solid var(--line);color:var(--sub);text-align:center;font-size:.85rem;text-transform:uppercase;letter-spacing:.06em}
.tarjeta ul{list-style:none;margin:0;padding:0}
.tarjeta a{display:block;padding:8px;border-radius:6px;color:var(--acc);text-align:center;text-decoration:none;font-weight:600}
.tarjeta a:hover{background:var(--bg);background:color-mix(in srgb,var(--acc) 12%,transparent);text-decoration:underline}
.botones{display:flex;flex-wrap:wrap;justify-content:center;gap:16px}
.boton{flex:0 1 190px;padding:12px 10px;background:var(--card);color:var(--acc);border:1px solid var(--line);border-radius:8px;text-align:center;text-decoration:none;font-weight:600}
.boton:hover{background:var(--acc);border-color:var(--acc);color:#fff}
@media (max-width:600px){.boton{flex:1 1 100%}}
.volver{position:absolute;right:12px;top:50%;transform:translateY(-50%);color:#fff;font-size:.8rem;font-weight:400;text-decoration:none;opacity:.9}
.volver:hover{text-decoration:underline}
.subir{position:fixed;right:16px;bottom:16px;padding:10px 14px;background:var(--acc);color:#fff;border-radius:999px;text-decoration:none;font-weight:600;box-shadow:0 2px 8px rgba(0,0,0,.3)}
@media print{.subir,.volver,#zoom{display:none}}
figure img{cursor:zoom-in}
#zoom{position:fixed;inset:0;z-index:20;display:flex;overflow:auto;background:rgba(0,0,0,.88);cursor:zoom-out}
#zoom[hidden]{display:none}
#zoom img{margin:auto;max-width:96vw;max-height:90vh;width:auto;height:auto;background:#fff}
#zoom.real img{max-width:none;max-height:none}
#zoom p{position:fixed;left:0;right:0;bottom:0;margin:0;padding:8px 12px;text-align:center;color:#fff;background:rgba(0,0,0,.65);font-size:.9rem;pointer-events:none}
#zoom p:empty{display:none}
.fila{display:flex;flex-wrap:wrap;justify-content:center;gap:16px}
.fila figure{flex:0 0 calc((100% - 48px)/4);margin:0;min-width:0}
.fila figure img{width:100%;max-width:none}
@media (max-width:1100px){.fila figure{flex-basis:calc((100% - 16px)/2)}}
@media (max-width:600px){.fila figure{flex-basis:100%}}
@media (max-width:900px){.cols{grid-template-columns:1fr}h2{padding:10px 12px}.volver{position:static;display:block;transform:none;margin-top:4px}}
"""  # Estilos de la página (claro/oscuro; en pantallas angostas las columnas se apilan)

JS = """
(function(){
var z=document.getElementById('zoom'),zi=z.querySelector('img'),zp=z.querySelector('p');
function cerrar(){z.hidden=true;z.classList.remove('real');zi.removeAttribute('src');document.body.style.overflow='';}
document.addEventListener('click',function(e){
  var t=e.target;
  if(t.matches&&t.matches('figure img')){ // clic en un mapa: abre la ampliación con esa misma imagen
    zi.src=t.src;zi.alt=t.alt;zp.textContent=t.alt;z.hidden=false;z.scrollTop=0;z.scrollLeft=0;
    document.body.style.overflow='hidden';return;}
  if(!z.hidden&&z.contains(t)){ // clic sobre la ampliación: tamaño real y luego cerrar
    if(z.classList.contains('real')||(zi.naturalWidth<=zi.clientWidth+1&&zi.naturalHeight<=zi.clientHeight+1)){cerrar();}
    else{z.classList.add('real');}}
});
document.addEventListener('keydown',function(e){if(e.key==='Escape'&&!z.hidden){cerrar();}}); // Esc cierra
})();
"""  # Script del zoom (una sola capa que reutiliza la imagen ya incrustada; no duplica imágenes)


def slug(texto: str, usados: set) -> str:  # Crea un identificador de enlace único a partir del nombre de una Variable
    base = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("ascii").lower()  # Quita acentos y pasa a minúsculas
    base = "var-" + (re.sub(r"[^a-z0-9]+", "-", base).strip("-") or "sin-nombre")  # Solo letras, números y guiones, con prefijo "var-"
    ident, n = base, 2  # Identificador candidato y contador para repetidos
    while ident in usados:  # Si ya existe uno igual...
        ident, n = f"{base}-{n}", n + 1  # ...se le agrega -2, -3, ...
    usados.add(ident)  # Se registra como usado
    return ident  # Identificador único


# ----------------------------------------------------------------- lectura de la tabla y consulta de imágenes
def norm(s) -> str:  # Normaliza un texto para comparar encabezados
    return re.sub(r"\s+", " ", str(s or "")).strip().lower()  # Minúsculas, sin espacios dobles ni extremos


def quiere_descargar(valor) -> bool:  # Interpreta el contenido de la columna "Descargar"
    return norm(valor) in ("si", "sí", "s", "yes", "true", "1")  # Solo un "sí" explícito activa la descarga; "no" o vacío = no descargar


def leer_tabla(ruta: Path):  # Lee el Excel y devuelve la lista de imágenes a descargar
    """Lee el Excel y devuelve filas con carpeta, variable y capítulo (heredados de celdas vacías)."""
    import openpyxl  # Se importa aquí para que --help funcione aunque no esté instalado
    ws = openpyxl.load_workbook(ruta, data_only=True).worksheets[0]  # Abre la primera hoja del libro
    filas = ws.iter_rows(values_only=True)  # Iterador de filas con solo los valores de las celdas
    cab = [norm(c) for c in next(filas)]  # Primera fila = encabezados, normalizados
    req = ["carpeta", "variable", "capitulo", "subcapitulo", "titulo", "filename_type", "filename", "link de imagen", "descargar"]  # Columnas obligatorias
    faltan = [c for c in req if c not in cab]  # Detecta las columnas obligatorias ausentes
    if faltan:  # Si falta alguna...
        raise SystemExit(f"Faltan columnas en {ruta.name}: {faltan}")  # ...termina con un mensaje claro
    idx = {c: cab.index(c) for c in req + (["insumo"] if "insumo" in cab else [])}  # Posición de cada columna (y "insumo" si existe)
    out, carpeta, variable, capitulo = [], None, None, None  # Lista de resultados, y carpeta/variable/capítulo vigentes (para celdas vacías)
    for n, fila in enumerate(filas, start=2):  # Recorre los datos; n = número de fila en Excel
        g = lambda k: (str(fila[idx[k]]).strip() if k in idx and fila[idx[k]] else "")  # Obtiene el texto de una columna ("" si vacía)
        if g("carpeta"):  # Si la celda Carpeta trae valor...
            carpeta = g("carpeta")  # ...pasa a ser la carpeta vigente (las vacías heredan la anterior)
        if g("variable"):  # Si la celda Variable trae valor...
            variable = g("variable")  # ...pasa a ser la variable vigente (las vacías heredan la anterior)
        if g("capitulo"):  # Si la celda Capitulo trae valor...
            capitulo = g("capitulo")  # ...pasa a ser el capítulo vigente (las vacías heredan el anterior)
        if not (g("filename") and g("link de imagen")):  # Si falta nombre o enlace...
            continue  # ...se omite la fila
        out.append(dict(fila=n, carpeta=carpeta or "sin_carpeta",  # Guarda la fila y su carpeta
                        variable=variable or "sin_variable",  # y su variable
                        capitulo=capitulo or "Otros", subcapitulo=g("subcapitulo"),  # Capítulo y Subcapítulo del índice (el Subcapítulo puede ir vacío)
                        titulo=g("titulo") or variable or "sin_variable",  # Título del índice (si está vacío usa la Variable)
                        insumo=g("insumo"), tipo=norm(g("filename_type")),  # Descripción y tipo (fijo/variable)
                        descargar_valor=g("descargar"),  # Texto original de la columna Descargar (para el log)
                        descargar=quiere_descargar(g("descargar")),  # True si debe descargarse
                        filename=g("filename"), url=g("link de imagen")))  # Nombre base y URL de la imagen
    return out  # Devuelve todas las imágenes a procesar


def url_para_fecha(url: str, d: date) -> str:  # Ajusta la fecha dentro de una URL "variable"
    return FECHA_RE.sub(d.strftime("%Y%m%d"), url)  # Reemplaza el YYYYMMDD de la URL por la fecha indicada


def descargar(url: str, timeout: int, reintentos: int):  # Descarga una URL con reintentos
    """GET con reintentos. Devuelve (bytes, info). Lanza HTTPError si 4xx."""
    ultimo = None  # Guarda el último error para relanzarlo si se agotan los intentos
    for intento in range(1, reintentos + 1):  # Repite hasta el número de reintentos
        t0 = time.monotonic()  # Marca de tiempo para medir la duración
        try:  # Intenta la petición
            req = urllib.request.Request(url, headers={"User-Agent": USER_AGENT})  # Construye la petición con User-Agent
            with urllib.request.urlopen(req, timeout=timeout) as r:  # Abre la conexión con tiempo límite
                datos = r.read()  # Lee todo el contenido (los bytes de la imagen)
                return datos, dict(  # Devuelve los bytes y metadatos para auditoría
                    http=r.status, url_final=r.geturl(), intentos=intento,  # Código HTTP, URL final tras redirecciones, nº de intento
                    content_type=(r.headers.get_content_type() or "").lower(),  # Tipo de contenido devuelto
                    last_modified=r.headers.get("Last-Modified"),  # Fecha de modificación según el servidor
                    etag=r.headers.get("ETag"),  # Identificador de versión del servidor
                    ms=int((time.monotonic() - t0) * 1000))  # Duración de la descarga en milisegundos
        except urllib.error.HTTPError as e:  # El servidor respondió con un error HTTP
            if e.code < 500:  # Errores 4xx (p. ej. 404): reintentar no sirve
                e.intentos = intento  # Anota cuántos intentos se hicieron
                raise  # Se propaga al llamador
            ultimo = e  # Errores 5xx: se recuerda y se reintenta
        except (urllib.error.URLError, TimeoutError, ConnectionError, OSError) as e:  # Fallos de red/timeout
            ultimo = e  # Se recuerda el error y se reintenta
        log.warning("Intento %d/%d falló para %s: %s", intento, reintentos, url, ultimo)  # Deja constancia del fallo en el log
        if intento < reintentos:  # Si quedan intentos...
            time.sleep(2 ** intento)  # ...espera 2, 4, 8... segundos (espera exponencial)
    raise ultimo  # Se agotaron los intentos: relanza el último error


def guardar_atomico(destino: Path, datos: bytes):  # Guarda el archivo sin dejar archivos a medias
    destino.parent.mkdir(parents=True, exist_ok=True)  # Crea las carpetas de destino si no existen
    tmp = destino.with_name(destino.name + ".part")  # Archivo temporal junto al destino
    tmp.write_bytes(datos)  # Escribe primero en el temporal
    os.replace(tmp, destino)  # Lo renombra al nombre final de forma atómica


# ----------------------------------------------------------------- construcción de la página
def armar_indice(entradas: list) -> dict:  # Ordena las entradas del índice como {capítulo: {subcapítulo: [(título, id de sección)]}}
    est, vistos = {}, set()  # Estructura resultante y entradas ya agregadas (para no repetir un mismo Título)
    for cap, sub, titulo, ident in entradas:  # Recorre las entradas en el orden de la tabla
        if (cap, sub, titulo) in vistos:  # Si ese Título ya está en el índice...
            continue  # ...no se repite
        vistos.add((cap, sub, titulo))  # Se registra como agregado
        est.setdefault(cap, {}).setdefault(sub, []).append((titulo, ident))  # Se coloca bajo su Capítulo y Subcapítulo (conserva el orden)
    return est  # Estructura lista para dibujar


def html_indice(est: dict) -> str:  # Construye el HTML del índice (Capítulo > Subcapítulo > Título)
    bloques = []  # Un bloque por Capítulo
    for cap, subs in est.items():  # Recorre los Capítulos en orden
        tarjetas, botones = [], []  # Subcapítulos (tarjetas) y Títulos sin Subcapítulo (botones)
        for sub, titulos in subs.items():  # Recorre los Subcapítulos del Capítulo
            if sub:  # Con Subcapítulo: una tarjeta con sus Títulos como enlaces
                enlaces = "".join(f'<li><a href="#{i}">{html.escape(t)}</a></li>' for t, i in titulos)  # Lista de enlaces
                tarjetas.append(f'<div class="tarjeta"><h4>{html.escape(sub)}</h4><ul>{enlaces}</ul></div>')  # Tarjeta con su encabezado
            else:  # Sin Subcapítulo: los Títulos van como botones
                botones += [f'<a class="boton" href="#{i}">{html.escape(t)}</a>' for t, i in titulos]  # Un botón por Título
        interior = f'<h3 class="cap">{html.escape(cap)}</h3>'  # Encabezado del Capítulo
        if tarjetas:  # Si hay tarjetas...
            interior += f'<div class="tarjetas">{"".join(tarjetas)}</div>'  # ...se muestran en cuadrícula
        if botones:  # Si hay botones...
            interior += f'<div class="botones">{"".join(botones)}</div>'  # ...se muestran en fila centrada
        bloques.append(f'<div class="capitulo">{interior}</div>')  # Bloque completo del Capítulo
    return "".join(bloques)  # HTML del índice


def lado_de(carpeta: str) -> str:  # Decide en qué columna va una fila según su Carpeta
    n = norm(carpeta)  # Normaliza el texto (minúsculas, sin espacios extra)
    if n in IZQUIERDA:  # Seguimiento...
        return "izq"  # ...van a la izquierda
    if n not in DERECHA:  # Si no es un valor conocido...
        log.warning("Carpeta desconocida %r: se coloca en la columna derecha", carpeta)  # ...se avisa en el log
    return "der"  # Pronostico (y cualquier otro valor) va a la derecha


def obtener_imagen(f, hoy, a, audit, base):  # Descarga una imagen con las reglas de siempre y la devuelve en memoria
    if f["tipo"] == "variable":  # URL que cambia cada día
        if not FECHA_RE.search(f["url"]):  # Si la URL no contiene una fecha YYYYMMDD...
            log.warning("[%s] fila %d es 'variable' pero la URL no contiene YYYYMMDD", f["filename"], f["fila"])  # ...se avisa
        cand = [(url_para_fecha(f["url"], hoy - timedelta(days=k)), hoy - timedelta(days=k))  # Candidatas: hoy y días previos
                for k in range(a.retroceso + 1)]
    else:  # URL fija
        cand = [(f["url"], None)]  # Una sola candidata: la URL tal cual
    motivo = "sin imagen disponible"  # Motivo del fallo (si ninguna candidata sirve)
    for url, fecha_url in cand:  # Prueba cada URL candidata en orden
        log.info("[%s/%s/%s] GET %s", f["carpeta"], f["variable"], f["filename"], url)  # Registra la descarga que se intenta
        try:  # Intenta descargar
            datos, info = descargar(url, a.timeout, a.reintentos)  # GET con reintentos
        except urllib.error.HTTPError as e:  # El servidor devolvió un error HTTP
            log.warning("[%s] HTTP %s en %s", f["filename"], e.code, url)  # Lo registra en el log
            audit(**base, url_solicitada=url, resultado="http_error", http=e.code)  # Y en la auditoría
            motivo = f"HTTP {e.code}"  # Guarda el motivo para mostrarlo en la página
            if e.code == 404 and len(cand) > 1:  # 404 en fila variable: la imagen del día aún no existe
                continue  # Prueba con el día anterior
            break  # Otro error HTTP: se da por fallida
        except Exception as e:  # Fallo de red u otro error inesperado
            log.error("[%s] fallo de red en %s: %s", f["filename"], url, e)  # Lo registra en el log
            audit(**base, url_solicitada=url, resultado="error_red", error=repr(e))  # Y en la auditoría
            motivo = "error de red o certificado"  # Motivo para mostrar en la página
            break  # Se da por fallida
        if not info["content_type"].startswith("image/") or not datos:  # Valida que sea realmente una imagen y no esté vacía
            log.error("[%s] respuesta no es imagen (content-type=%s, %d bytes)", f["filename"], info["content_type"], len(datos))  # Registra el problema
            audit(**base, url_solicitada=url, resultado="no_es_imagen", http=info["http"], content_type=info["content_type"], bytes=len(datos))  # Auditoría
            motivo = "la respuesta no es una imagen"  # Motivo para mostrar en la página
            break  # Se da por fallida
        sha = hashlib.sha256(datos).hexdigest()  # Huella SHA-256 del contenido descargado
        if fecha_url and fecha_url != hoy:  # Si se usó la imagen de un día anterior...
            log.warning("[%s] la imagen de hoy no existía; se usó la del %s", f["filename"], fecha_url)  # ...se deja constancia
        log.info("[%s] OK (%d bytes, sha256=%s…)", f["filename"], len(datos), sha[:12])  # Registra la descarga exitosa
        audit(**base, url_solicitada=url, resultado="ok", bytes=len(datos), sha256=sha, fecha_en_url=str(fecha_url) if fecha_url else None, **info)  # Auditoría completa
        uri = "data:%s;base64,%s" % (info["content_type"], base64.b64encode(datos).decode("ascii"))  # Imagen incrustada como data URI
        return {"ok": True, "uri": uri, "fecha_url": fecha_url, "bytes": len(datos)}  # Devuelve la imagen lista para el HTML
    log.error("[%s] sin imagen disponible tras probar %d fecha(s)", f["filename"], len(cand))  # Registra el fallo definitivo
    return {"ok": False, "motivo": motivo}  # Devuelve el motivo para mostrar el aviso en la página


def figura(f, img, hoy) -> str:  # Construye el bloque HTML de un mapa (título + imagen o aviso)
    titulo = html.escape(f["insumo"])  # Título del mapa = columna Insumo (escapado); si está vacía, el mapa queda sin título
    if img["ok"]:  # Si la imagen se pudo obtener...
        cuerpo = f'<img src="{img["uri"]}" alt="{titulo}">'  # ...se incrusta
        if img["fecha_url"] and img["fecha_url"] != hoy:  # Si es de un día anterior...
            cuerpo += f'<div class="nota">Imagen del {img["fecha_url"]:%d-%m-%Y}</div>'  # ...se avisa con la fecha de la imagen
    else:  # Si no se pudo obtener...
        cuerpo = f'<div class="fallo">Imagen no disponible ({html.escape(img["motivo"])})</div>'  # ...se muestra un aviso
    encabezado = f"<h3>{titulo}</h3>" if titulo else ""  # Solo se escribe el título si la columna Insumo tiene texto
    return f"<figure>{encabezado}{cuerpo}</figure>"  # Bloque completo del mapa


def grilla(nombre: str, figuras: list) -> str:  # Construye una cuadrícula de mapas (máx. 4 por fila) para una Variable de un solo tipo
    return f'<h4 class="gtitulo">{nombre}</h4><div class="fila">{"".join(figuras)}</div>'  # Encabezado centrado y filas de hasta 4 mapas


def columna(nombre: str, figuras: list) -> str:  # Construye una columna (izquierda o derecha) de una Variable
    contenido = "".join(figuras)  # Los mapas de la columna, uno debajo de otro
    return f'<div class="col"><h4>{nombre}</h4>{contenido}</div>'  # Columna con su encabezado pequeño


def construir_html(grupos: dict, hoy: date, generado: datetime) -> str:  # Arma la página completa
    secciones, entradas, usados = [], [], set()  # Secciones (una por Variable), entradas del índice e identificadores de enlace ya usados
    for variable, lados in grupos.items():  # Recorre las Variables en el orden de la tabla
        if lados["izq"] and lados["der"]:  # Hay seguimiento y pronóstico: dos columnas
            cols = f'<div class="cols">{columna("Seguimiento", lados["izq"])}{columna("Pronóstico", lados["der"])}</div>'  # Izquierda y derecha
        else:  # Un solo tipo de información: filas de hasta 4 mapas
            lado = "izq" if lados["izq"] else "der"  # Lado que tiene los mapas
            if len(lados["tipos"]) == 1:  # Un único tipo (Seguimiento, Pronostico o Seguim_Pronos)...
                titulo = ETIQUETAS.get(next(iter(lados["tipos"])), "Pronóstico")  # ...su título correspondiente
            else:  # Varios tipos del mismo lado...
                titulo = "Seguimiento" if lado == "izq" else "Pronóstico"  # ...título genérico del lado
            cols = grilla(titulo, lados[lado])  # Cuadrícula de mapas con su título
        ident = slug(variable, usados)  # Identificador de enlace de esta Variable
        entradas.append((lados["capitulo"], lados["subcapitulo"], lados["titulo"], ident))  # Entrada del índice: Capítulo, Subcapítulo, Título y sección a la que lleva
        secciones.append(f'<section id="{ident}"><h2>{html.escape(variable)}<a class="volver" href="#indice">↑ Índice</a></h2>{cols}</section>')  # Sección con título central y enlace para volver
    return (  # Documento HTML completo
        '<!DOCTYPE html><html lang="es"><head><meta charset="utf-8">'  # Cabecera: codificación UTF-8
        '<meta name="viewport" content="width=device-width,initial-scale=1">'  # Adaptable a celulares
        f"<title>{TITULO}</title><style>{CSS}</style></head><body>"  # Título de la pestaña y estilos
        f"<header><h1>{TITULO}</h1>"  # Título principal
        f'<div class="meta">Generado el {generado:%d-%m-%Y %H:%M}</div></header>'  # Fecha y hora
        f'<main><nav id="indice"><h2>Índice</h2>{html_indice(armar_indice(entradas))}</nav>'  # Índice con el diseño Capítulo > Subcapítulo > Título
        f"{''.join(secciones)}</main>"  # Secciones de las Variables
        '<a class="subir" href="#indice">↑ Índice</a>'  # Botón flotante para volver al índice
        '<div id="zoom" hidden><img alt=""><p></p></div>'  # Capa única para ampliar el mapa (imagen y título se rellenan al hacer clic)
        f"<script>{JS}</script></body></html>")  # Script del zoom


def main():  # Función principal del programa
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)  # Argumentos de línea de comandos
    ap.add_argument("--tabla", type=Path, default=BASE / "Lista_de_Insumos.xlsx")  # Ruta del Excel con los insumos
    ap.add_argument("--salida", type=Path, default=BASE / "informes")  # Carpeta donde se guarda el HTML
    ap.add_argument("--logs", type=Path, default=BASE / "logs")  # Carpeta donde se guardan los logs
    ap.add_argument("--fecha", help="AAAA-MM-DD (por defecto: hoy)")  # Permite simular otra fecha
    ap.add_argument("--retroceso", type=int, default=3, help="filas 'variable': días anteriores a probar si la URL da 404 (defecto 3)")  # Retroceso
    ap.add_argument("--timeout", type=int, default=60)  # Segundos máximos de espera por descarga
    ap.add_argument("--reintentos", type=int, default=3)  # Intentos por URL ante fallos de red/5xx
    a = ap.parse_args()  # Lee y valida los argumentos recibidos

    hoy = datetime.strptime(a.fecha, "%Y-%m-%d").date() if a.fecha else date.today()  # Fecha de trabajo: la indicada o la de hoy
    a.logs.mkdir(parents=True, exist_ok=True)  # Crea la carpeta de logs si no existe
    run_id = uuid.uuid4().hex[:8]  # Identificador corto único de esta ejecución

    fmt = logging.Formatter(f"%(asctime)s [%(levelname)s] [{run_id}] %(message)s")  # Formato de cada línea del log
    log.setLevel(logging.DEBUG)  # Registra todos los niveles
    for h in (logging.FileHandler(a.logs / "ejecucion.log", encoding="utf-8"), logging.StreamHandler(sys.stdout)):  # Archivo (append) y pantalla
        h.setFormatter(fmt)  # Aplica el formato al manejador
        log.addHandler(h)  # Registra el manejador en el logger
    auditoria = open(a.logs / "auditoria.jsonl", "a", encoding="utf-8")  # Abre el archivo de auditoría en modo append

    def audit(**kw):  # Escribe un registro de auditoría
        kw = dict(run_id=run_id, ts=datetime.now(timezone.utc).isoformat(), **kw)  # Agrega id de ejecución y marca de tiempo UTC
        auditoria.write(json.dumps(kw, ensure_ascii=False) + "\n")  # Una línea JSON por registro
        auditoria.flush()  # Fuerza el guardado en disco

    log.info("=== INICIO HTML run=%s fecha=%s host=%s usuario=%s python=%s so=%s", run_id, hoy, socket.gethostname(), getpass.getuser(), platform.python_version(), platform.platform())  # Contexto
    log.info("tabla=%s salida=%s", a.tabla, a.salida)  # Registra la tabla de entrada y la carpeta de salida
    try:  # Intenta leer el Excel
        filas = leer_tabla(a.tabla)  # Carga la lista de imágenes
    except Exception:  # Si falla (archivo inexistente, dañado, etc.)
        log.exception("No se pudo leer la tabla")  # Registra el error con su traza completa
        return 2  # Termina con código 2 (error de configuración)

    grupos, cuentas = {}, {"ok": 0, "omitido": 0, "error": 0}  # Mapas agrupados por Variable y contadores del resumen
    for f in filas:  # Procesa cada fila de la tabla
        base = {"fecha_ejecucion": str(hoy), "carpeta": f["carpeta"], "variable": f["variable"], "insumo": f["insumo"], "fila_excel": f["fila"], "filename_type": f["tipo"], "filename": f["filename"]}  # Datos comunes de auditoría
        if not f["descargar"]:  # Si la columna Descargar no dice "si"...
            log.info("[%s/%s/%s] Descargar=%r: no se incluye", f["carpeta"], f["variable"], f["filename"], f["descargar_valor"])  # ...se informa
            audit(**base, resultado="omitido_descargar_no", descargar=f["descargar_valor"])  # Y se registra en la auditoría
            cuentas["omitido"] += 1  # Se cuenta como omitida (no es un error)
            continue  # Pasa a la siguiente fila
        img = obtener_imagen(f, hoy, a, audit, base)  # Obtiene la imagen (con retroceso, reintentos y validación)
        cuentas["ok" if img["ok"] else "error"] += 1  # Suma al contador correspondiente
        lados = grupos.setdefault(f["variable"], {"izq": [], "der": [], "tipos": set(), "capitulo": f["capitulo"], "subcapitulo": f["subcapitulo"], "titulo": f["titulo"]})  # Crea la Variable si es la primera vez que aparece
        lados[lado_de(f["carpeta"])].append(figura(f, img, hoy))  # Agrega el mapa a la columna que le corresponde
        lados["tipos"].add(norm(f["carpeta"]))  # Recuerda qué tipos de información tiene la Variable

    destino = a.salida / f"Moduladores_Atmosfericos_{hoy:%Y%m%d}.html"  # Ruta del HTML de salida
    pagina = construir_html(grupos, hoy, datetime.now()).encode("utf-8")  # Página completa en bytes UTF-8
    guardar_atomico(destino, pagina)  # Guarda el HTML (reemplaza si ya existía)
    sha = hashlib.sha256(pagina).hexdigest()  # Huella SHA-256 del HTML generado
    log.info("HTML generado: %s (%.1f MB, sha256=%s…)", destino, len(pagina) / 1e6, sha[:12])  # Registra el archivo generado
    audit(evento="html_generado", ruta=str(destino), bytes=len(pagina), sha256=sha)  # Auditoría del archivo generado
    log.info("=== FIN HTML run=%s ok=%d omitidos=%d errores=%d", run_id, cuentas["ok"], cuentas["omitido"], cuentas["error"])  # Resumen final
    audit(evento="resumen", **cuentas)  # Resumen final en la auditoría
    auditoria.close()  # Cierra el archivo de auditoría
    return 1 if cuentas["error"] else 0  # Código de salida: 1 si alguna imagen falló, 0 si todo bien


if __name__ == "__main__":  # Solo se ejecuta si el archivo se corre directamente (no si se importa)
    sys.exit(main())  # Termina el proceso con el código que devuelve main()
