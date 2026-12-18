"""Servicio HTTP interno que usa n8n: recibe los adjuntos de los correos y devuelve el listado generado.

Solo escucha dentro de la red de Docker. No guarda nada: cada pedido trabaja en una carpeta temporal que se borra.
"""
from __future__ import annotations

import base64
import binascii
import hmac
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

from lector_xml import TAMANO_MAXIMO

GENERADOR = Path(__file__).resolve().with_name('generar_listado.py')
COMPRIMIDOS = ('.zip', '.rar', '.7z')
CUERPO_MAXIMO = 60_000_000          # JSON con base64; n8n corta en 45 M caracteres de base64 (~34 MB de adjuntos).
ADJUNTO_MAXIMO = 20_000_000
XML_POR_ARCHIVO = 200
LISTADO_MAXIMO = 2_000_000          # bytes del índice de un comprimido (bsdtar -tf).
DESCOMPRIMIDO_MAXIMO = 150_000_000  # XML extraídos por pedido; el /tmp del contenedor es de 512 MB.
# Extracción + generador quedan por debajo del timeout de "Generar listado" en n8n (600 s, construir_flujo.py).
SEGUNDOS_EXTRACCION = 180           # para todos los comprimidos de un pedido.
SEGUNDOS_GENERADOR = 240
TIPOS = {'.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', '.csv': 'text/csv'}
COMODINES = {ord(c): '\\' + c for c in '\\*?[]'}


class PedidoInvalido(ValueError):
    """Error del contenido enviado por n8n; se informa por adjunto o con un 400."""


class Presupuesto:
    """Tiempo y bytes descomprimidos que puede consumir un pedido, sumando todos sus adjuntos."""

    AGOTADO = 'se agotó el tiempo para descomprimir los adjuntos del lote'

    def __init__(self, segundos: float = SEGUNDOS_EXTRACCION, bytes_maximos: int = DESCOMPRIMIDO_MAXIMO):
        self.limite = time.monotonic() + segundos
        self.bytes_maximos = bytes_maximos
        self.bytes_restantes = bytes_maximos

    def segundos(self) -> float:
        restante = self.limite - time.monotonic()
        if restante <= 0:
            raise PedidoInvalido(self.AGOTADO)
        return restante

    def gastar(self, cantidad: int) -> None:
        self.bytes_restantes -= cantidad
        if self.bytes_restantes < 0:
            raise PedidoInvalido(f'los XML descomprimidos del lote superan {self.bytes_maximos} bytes')


def ruta_bsdtar() -> str:
    return os.environ.get('BSDTAR') or shutil.which('bsdtar') or 'bsdtar'


def nombre_seguro(nombre: str) -> str:
    """Nombre de archivo sin rutas ni caracteres raros, conservando la extensión."""
    base = Path(nombre.replace('\\', '/').strip()).name
    sufijo = Path(base).suffix
    if not sufijo and base.startswith('.'):
        sufijo = base  # '.xml' a secas: es la extensión, no un nombre oculto.
    extension = sufijo if re.fullmatch(r'\.[A-Za-z0-9]{1,5}', sufijo) else ''
    raiz = re.sub(r'[^\w.\- ]', '_', base[:len(base) - len(extension)]).strip(' .')
    return (raiz[:80] or 'adjunto') + extension.lower()


def _bsdtar(argumentos: list[str], maximo: int, presupuesto: Presupuesto) -> bytes:
    """Corre bsdtar y devuelve su salida; lo mata si se pasa de tiempo o de bytes."""
    segundos = presupuesto.segundos()  # antes de lanzar el proceso: sin tiempo, no se lanza.
    with tempfile.TemporaryFile() as errores, subprocess.Popen(
            [ruta_bsdtar(), *argumentos], stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, stderr=errores) as proceso:
        vencido = threading.Event()

        def matar() -> None:
            vencido.set()
            proceso.kill()

        vigilante = threading.Timer(segundos, matar)
        vigilante.start()
        assert proceso.stdout is not None  # stdout=PIPE
        try:
            salida = proceso.stdout.read(maximo + 1)
            excedido = len(salida) > maximo
            if excedido:
                proceso.kill()
            codigo = proceso.wait()
        finally:
            vigilante.cancel()
            proceso.kill()
        if vencido.is_set():
            raise PedidoInvalido(Presupuesto.AGOTADO)
        if excedido:
            raise PedidoInvalido(f'contenido mayor a {maximo} bytes')
        if codigo != 0:
            errores.seek(max(0, errores.seek(0, os.SEEK_END) - 300))
            lineas = errores.read().decode('utf-8', 'replace').strip().splitlines()
            raise PedidoInvalido(f'comprimido dañado, cifrado o no admitido ({lineas[-1] if lineas else codigo})')
    return salida


def _miembros_xml(archivo: Path, presupuesto: Presupuesto) -> list[str]:
    texto = _bsdtar(['-tf', str(archivo)], LISTADO_MAXIMO, presupuesto).decode('utf-8', 'replace')
    # Solo el salto de línea separa entradas (un nombre puede traer otros separadores Unicode);
    # el bsdtar de Windows agrega retorno de carro.
    entradas = [linea.removesuffix('\r') for linea in texto.split('\n')]
    entradas = [e for e in entradas if e]
    # bsdtar extrae por patrón: 'a.xml' también trae './a.xml', otra entrada 'a.xml' y todo lo que cuelgue de
    # 'a.xml/'. Si los nombres colisionan, el contenido saldría mezclado: se rechaza el comprimido.
    # Solo importan los nombres .xml: un PDF repetido no afecta a ninguna factura.
    normales = [e.removeprefix('./').rstrip('/') for e in entradas]
    xml = [n for n in normales if n.lower().endswith('.xml')]
    carpetas = set()
    for n in normales:
        partes = n.split('/')[:-1]
        carpetas.update('/'.join(partes[:i]) for i in range(1, len(partes) + 1))
    if len(set(xml)) != len(xml) or any(n in carpetas for n in xml):
        raise PedidoInvalido('el comprimido tiene nombres repetidos o que se pisan entre sí')
    # Metadatos de macOS (__MACOSX/, ._x.xml) no son facturas.
    miembros = [m for m in entradas if m.lower().endswith('.xml')
                and m.removeprefix('./').split('/', 1)[0] != '__MACOSX' and not m.rsplit('/', 1)[-1].startswith('._')]
    if any('�' in m for m in miembros):
        raise PedidoInvalido('un XML del comprimido tiene un nombre ilegible (codificación no UTF-8)')
    if len(miembros) > XML_POR_ARCHIVO:
        raise PedidoInvalido(f'{len(miembros)} XML en un solo comprimido (máximo {XML_POR_ARCHIVO})')
    return miembros


def extraer_xml(archivo: Path, destino: Path, presupuesto: Presupuesto | None = None) -> tuple[int, list[str]]:
    """Copia a destino solo los XML del comprimido, con nombre propio: nunca usa las rutas internas.

    Devuelve (XML escritos, miembros vacíos omitidos). Un error de lectura descarta el comprimido entero.
    """
    presupuesto = presupuesto or Presupuesto()
    destino.mkdir(parents=True, exist_ok=True)
    escritos, vacios = 0, []
    for n, miembro in enumerate(_miembros_xml(archivo, presupuesto), 1):
        # bsdtar toma el nombre como patrón: se escapan comodines y '--' evita que '-x.xml' sea una opción.
        datos = _bsdtar(['-xOf', str(archivo), '--', miembro.translate(COMODINES)], TAMANO_MAXIMO, presupuesto)
        if not datos.strip():
            vacios.append(miembro)
            continue
        presupuesto.gastar(len(datos))
        (destino / f'{n:03d}_{nombre_seguro(miembro)}').write_bytes(datos)
        escritos += 1
    return escritos, vacios


def preparar(adjuntos: object, carpeta: Path) -> tuple[int, list[dict], list[str]]:
    """Escribe los XML de los adjuntos en carpeta. Devuelve (XML, adjuntos con error, adjuntos ignorados)."""
    if not isinstance(adjuntos, list):
        raise PedidoInvalido('adjuntos debe ser una lista')
    total, errores, ignorados = 0, [], []
    presupuesto = Presupuesto()
    for i, adjunto in enumerate(adjuntos, 1):
        if not isinstance(adjunto, dict) or not isinstance(adjunto.get('nombre'), str) \
                or not isinstance(adjunto.get('contenido'), str):
            raise PedidoInvalido(f'adjunto {i}: faltan nombre o contenido')
        nombre, origen = nombre_seguro(adjunto['nombre']), str(adjunto.get('origen', ''))[:200]
        extension = Path(nombre).suffix
        if extension != '.xml' and extension not in COMPRIMIDOS:
            ignorados.append(nombre)
            continue
        subcarpeta = carpeta / f'{i:03d}_{nombre}'
        try:
            datos = base64.b64decode(adjunto['contenido'], validate=True)
            if len(datos) > ADJUNTO_MAXIMO:
                raise PedidoInvalido(f'supera {ADJUNTO_MAXIMO} bytes')
            if extension == '.xml':
                presupuesto.gastar(len(datos))
                subcarpeta.mkdir()
                (subcarpeta / nombre).write_bytes(datos)
                total += 1
                continue
            comprimido = carpeta.parent / 'comprimidos' / f'{i:03d}{extension}'
            comprimido.parent.mkdir(exist_ok=True)
            comprimido.write_bytes(datos)
            try:
                escritos, vacios = extraer_xml(comprimido, subcarpeta, presupuesto)
            finally:
                comprimido.unlink()
            total += escritos
            errores += [{'adjunto': f'{nombre} → {m}', 'origen': origen, 'detalle': 'XML vacío, omitido'}
                        for m in vacios]
        except (binascii.Error, PedidoInvalido, OSError) as error:
            # Un comprimido que falla a medias no aporta ningún XML: o entran todos o ninguno.
            shutil.rmtree(subcarpeta, ignore_errors=True)
            detalle = 'contenido no es base64' if isinstance(error, binascii.Error) else str(error)
            errores.append({'adjunto': nombre, 'origen': origen, 'detalle': detalle})
    return total, errores, ignorados


def procesar_pedido(pedido: dict) -> dict:
    periodo, lote = pedido.get('periodo') or None, pedido.get('lote') or None
    if periodo is not None and not (isinstance(periodo, str) and re.fullmatch(r'20[0-9]{2}(0[1-9]|1[0-2])', periodo)):
        raise PedidoInvalido('periodo debe ser AAAAMM')
    if lote is not None and not (isinstance(lote, str) and re.fullmatch(r'[0-9A-Za-z][0-9A-Za-z -]{0,39}', lote)):
        raise PedidoInvalido('lote admite letras, números, espacios y guiones (máximo 40)')
    with tempfile.TemporaryDirectory(prefix='lote-') as temporal:
        base = Path(temporal)
        xml, salida = base / 'xml', base / 'salida'
        xml.mkdir()
        total, errores, ignorados = preparar(pedido.get('adjuntos'), xml)
        respuesta = {'estado': 'sin_xml', 'resumen': None, 'archivos': [], 'xml_recibidos': total,
                     'adjuntos_con_error': errores, 'adjuntos_ignorados': ignorados}
        if not total:
            return respuesta
        # Proceso aparte: si un XML raro lo cuelga, el timeout lo corta sin tumbar el servicio.
        comando = [sys.executable, str(GENERADOR), '--entrada', str(xml), '--salida', str(salida)]
        comando += (['--periodo', periodo] if periodo else []) + (['--lote', lote] if lote else [])
        corrida = subprocess.run(comando, capture_output=True, stdin=subprocess.DEVNULL, timeout=SEGUNDOS_GENERADOR,
                                 cwd=GENERADOR.parent)
        if corrida.returncode != 0:
            # Solo la última línea: el detalle completo puede traer datos de proveedores.
            ultima = corrida.stderr.decode('utf-8', 'replace').strip().splitlines()[-1:] or ['']
            raise RuntimeError(f'generar_listado terminó con código {corrida.returncode}: {ultima[0][:300]}')
        resumen = json.loads(corrida.stdout)
        archivos = [Path(ruta) for ruta in resumen.pop('archivos')]
        respuesta.update(estado='ok', resumen=resumen, archivos=[
            {'nombre': ruta.name, 'tipo': TIPOS.get(ruta.suffix, 'application/octet-stream'),
             'contenido': base64.b64encode(ruta.read_bytes()).decode()}
            for ruta in archivos])
        return respuesta


class Manejador(BaseHTTPRequestHandler):
    timeout = 120
    token = ''
    # Un lote a la vez: el trabajo pesado no se solapa y /salud sigue respondiendo mientras tanto.
    ocupado = threading.BoundedSemaphore(1)

    def _responder(self, codigo: int, cuerpo: dict) -> None:
        datos = json.dumps(cuerpo, ensure_ascii=False).encode('utf-8')
        try:
            self.send_response(codigo)
            self.send_header('Content-Type', 'application/json; charset=utf-8')
            self.send_header('Content-Length', str(len(datos)))
            if codigo >= 400:
                self.send_header('Connection', 'close')
                self.close_connection = True
            self.end_headers()
            self.wfile.write(datos)
        except (BrokenPipeError, ConnectionResetError):
            print(f'n8n cortó la conexión antes de recibir la respuesta {codigo}', file=sys.stderr, flush=True)

    def do_GET(self) -> None:
        if self.path == '/salud':
            self._responder(200, {'estado': 'ok'})
        else:
            self._responder(404, {'error': 'no existe'})

    def do_POST(self) -> None:
        if self.path != '/procesar':
            self._responder(404, {'error': 'no existe'})
            return
        recibido = self.headers.get('Authorization', '').encode()
        if not hmac.compare_digest(recibido, f'Bearer {self.token}'.encode()):
            self._responder(401, {'error': 'token inválido'})
            return
        try:
            largo = int(self.headers.get('Content-Length', ''))
        except ValueError:
            self._responder(411, {'error': 'falta Content-Length'})
            return
        if not 0 < largo <= CUERPO_MAXIMO:
            self._responder(413, {'error': f'el pedido debe pesar entre 1 y {CUERPO_MAXIMO} bytes'})
            return
        if not self.ocupado.acquire(blocking=False):
            self._responder(503, {'error': 'ya se está procesando otro lote; reintentar en unos minutos'})
            return
        try:
            pedido = json.loads(self.rfile.read(largo))
            if not isinstance(pedido, dict):
                raise PedidoInvalido('se esperaba un objeto JSON')
            self._responder(200, procesar_pedido(pedido))
        except (PedidoInvalido, json.JSONDecodeError, UnicodeDecodeError) as error:
            self._responder(400, {'error': str(error)})
        except Exception as error:  # noqa: BLE001 - n8n necesita una respuesta para avisar a contabilidad.
            print(f'Error procesando el lote: {type(error).__name__}: {error}', file=sys.stderr, flush=True)
            self._responder(500, {'error': 'falló la generación del listado; ver el log del servicio'})
        finally:
            self.ocupado.release()


def main() -> None:
    token = os.environ.get('SERVICIO_TOKEN', '')
    if len(token) < 32:
        sys.exit('Definir SERVICIO_TOKEN con al menos 32 caracteres')
    Manejador.token = token
    puerto = int(os.environ.get('PUERTO', '8080'))
    servidor = ThreadingHTTPServer(('0.0.0.0', puerto), Manejador)
    servidor.daemon_threads = True
    print(f'Escuchando en el puerto {puerto}', flush=True)
    servidor.serve_forever()


if __name__ == '__main__':
    main()
