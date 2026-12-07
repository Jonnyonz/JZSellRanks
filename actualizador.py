"""
Actualización desde la app: consulta la última release publicada en GitHub, baja su instalador,
comprueba el SHA-256 contra el SHA256SUMS.txt de la misma release y lo ejecuta. Solo biblioteca
estándar. Es lo único de la app que usa la red; no envía ningún dato del negocio.
"""
import hashlib
import json
import os
import re
import subprocess
import urllib.request

# La versión de la app. Tiene que coincidir con MyAppVersion de installer/setup.iss y con la
# primera entrada del CHANGELOG (lo controla tests/test_actualizador.py).
VERSION = "1.4.0"

REPO = "Jonnyonz/JZSellRanks"
URL_ULTIMA = f"https://api.github.com/repos/{REPO}/releases/latest"
PREFIJO_DESCARGA = f"https://github.com/{REPO}/releases/download/"


def _numeros(version):
    return tuple(int(n) for n in re.findall(r'\d+', version))


def elegir_release(datos, version_actual=VERSION, prefijo=PREFIJO_DESCARGA):
    """De la respuesta de GitHub (releases/latest) devuelve {'version', 'nombre', 'url', 'url_sumas'}
    si es más nueva que la instalada y trae el instalador y SHA256SUMS.txt; si no, None.
    Solo acepta descargas de las releases de este repositorio."""
    version = str(datos.get('tag_name', '')).lstrip('v')
    if not version or _numeros(version) <= _numeros(version_actual):
        return None
    adjuntos = {a.get('name'): str(a.get('browser_download_url', '')) for a in datos.get('assets', [])}
    nombre = f"RankingVentas_Setup_{version}.exe"
    url, url_sumas = adjuntos.get(nombre, ''), adjuntos.get('SHA256SUMS.txt', '')
    if not (url.startswith(prefijo) and url_sumas.startswith(prefijo)):
        return None
    return {'version': version, 'nombre': nombre, 'url': url, 'url_sumas': url_sumas}


def hash_esperado(sumas, nombre):
    """El SHA-256 de `nombre` en el texto de un SHA256SUMS.txt ('hash  nombre' o 'hash *nombre')."""
    for linea in sumas.splitlines():
        partes = linea.split()
        if len(partes) == 2 and partes[1].lstrip('*') == nombre:
            return partes[0].lower()
    raise ValueError(f"SHA256SUMS.txt no trae el hash de {nombre}.")


def _abrir(url):
    return urllib.request.urlopen(urllib.request.Request(url, headers={'User-Agent': 'RankingVentas'}), timeout=20)


def buscar():
    """La release más nueva que la instalada (ver elegir_release) o None. Lanza OSError sin conexión."""
    with _abrir(URL_ULTIMA) as r:
        return elegir_release(json.load(r))


def descargar(release, carpeta, progreso=lambda hecho, total: None):
    """Baja el instalador a `carpeta` y devuelve su ruta. Si el SHA-256 no coincide con el publicado,
    borra el archivo y lanza ValueError: un instalador sin verificar no se ejecuta nunca."""
    with _abrir(release['url_sumas']) as r:
        esperado = hash_esperado(r.read().decode('utf-8', 'replace'), release['nombre'])
    ruta = os.path.join(carpeta, release['nombre'])
    sha = hashlib.sha256()
    with _abrir(release['url']) as r, open(ruta, 'wb') as f:
        total = int(r.headers.get('Content-Length') or 0)
        hecho = 0
        while bloque := r.read(1 << 16):
            f.write(bloque)
            sha.update(bloque)
            hecho += len(bloque)
            progreso(hecho, total)
    if sha.hexdigest() != esperado:
        os.remove(ruta)
        raise ValueError("El instalador descargado no coincide con el SHA-256 publicado. No se instaló nada.")
    return ruta


def instalar(ruta_instalador):
    """Lanza el instalador sin preguntas (muestra su barra de progreso y sus errores). Reusa la
    carpeta de la instalación anterior, cierra la app si sigue abierta y la vuelve a abrir al
    terminar. Quien llama tiene que cerrar la app enseguida."""
    # PYINSTALLER_RESET_ENVIRONMENT: la app que el instalador abre al final hereda este entorno; sin
    # esto el .exe nuevo se creería hijo del viejo y buscaría sus archivos temporales, ya borrados.
    subprocess.Popen([ruta_instalador, '/SILENT', '/CLOSEAPPLICATIONS'],
                     env=dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT='1'), close_fds=True)
