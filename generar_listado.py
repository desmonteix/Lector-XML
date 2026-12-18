"""Genera el listado de compras que consume el generador de TXT de detracciones, a partir de XML SUNAT.

No envía, no paga y no modifica los XML. Lo que el XML no trae queda marcado para el personal operativo.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import re
import shutil
import sys
from dataclasses import dataclass, field
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from openpyxl import Workbook

from lector_xml import TAMANO_MAXIMO, Comprobante, ComprobanteInvalido, leer_comprobante

EMPRESAS = {'20547196636': 'CARAT', '20521395118': 'LATIN', '20603517459': 'HUMANS'}
TASAS = {'019': Decimal('10'), '022': Decimal('12'), '037': Decimal('12')}
MONEDAS = {'PEN': 'S', 'USD': 'D'}
UMBRAL = Decimal('700')
CENTIMO = Decimal('0.01')
CERO = Decimal('0.00')
# Fuera de este rango el T/C deducido delata un monto de detracción mal declarado (p. ej. dólares marcados como soles).
TC_MINIMO, TC_MAXIMO = Decimal('2.5'), Decimal('5.0')
# Tributos que el listado sabe ubicar. 9996 (gratuito) no suma al total y no tiene columna.
TRIBUTOS_CONOCIDOS = {'1000', '2000', '7152', '9995', '9996', '9997', '9998', '9999'}
_ENCABEZADOS_LISTADO = ('O.', 'Vou', 'Mes', 'Fecha', 'Doc', 'Serie', 'Número', 'R.Fecha', 'R.Doc', 'R.Número',
                        'DT', 'Número', 'Razón Social', 'B.I. A', 'B.I. B', 'B.I. C', 'A.no.G.', 'I.S.C.',
                        'I.G.V. A 18%', 'I.G.V. A 10.5%', 'I.G.V. B', 'I.G.V. C', 'OTROS T.', 'IMP.BOLSA', 'Total',
                        'M', 'T/C', 'D. Fecha', 'D. Número', 'Fecha Ven.', 'T.Bien', 'Glosa')
# 'Número' se repite en el listado (columna 7 = comprobante, 12 = RUC): cada columna tiene una clave interna única.
_CLAVE_DISTINTA = {6: 'Comprobante', 11: 'RUC'}
COLUMNAS = tuple((_CLAVE_DISTINTA.get(i, encabezado), encabezado) for i, encabezado in enumerate(_ENCABEZADOS_LISTADO))
CLAVES = tuple(clave for clave, _ in COLUMNAS)
ENCABEZADOS = tuple(encabezado for _, encabezado in COLUMNAS)
# El generador de TXT lee solo hasta la columna 32 (AF); estas columnas son para el personal operativo.
ENCABEZADOS_REVISION = ('Origen DT', 'Alertas', 'Archivo XML')
HOJAS = ('CARAT', 'LATIN', 'HUMANS')
FECHA_VACIA = '/  /'
ALERTA_DT_VACIA = 'SIN CÓDIGO DE DETRACCIÓN EN XML: completar DT; si se deja vacío el programa asume 022'


@dataclass
class Fila:
    comprobante: Comprobante
    hoja: str
    archivo: str
    celdas: dict = field(default_factory=dict)
    origen_dt: str = ''
    alertas: list[str] = field(default_factory=list)

    def valores(self, vou: int) -> list:
        desconocidas = set(self.celdas) - set(CLAVES)
        if desconocidas:
            raise KeyError(f'Columnas inexistentes en el listado: {sorted(desconocidas)}')
        celdas = dict(self.celdas, Vou=str(vou))
        return [celdas.get(clave) for clave in CLAVES]


@dataclass
class Resultado:
    filas: list[Fila]
    cuentas: dict[str, dict]
    incidencias: list[tuple[str, str, str]]
    archivos_xml: int = 0


def _dinero(valor: Decimal) -> Decimal:
    return valor.quantize(CENTIMO, rounding=ROUND_HALF_UP)


def _fecha(valor) -> str:
    return valor.strftime('%d/%m/%Y') if valor else FECHA_VACIA


def _porcentaje(valor: Decimal | None) -> Decimal | None:
    # Los proveedores escriben 12, 12.00 o 0.12; ninguna tasa de detracción vigente es 1% o menos.
    if valor is None:
        return None
    return valor * 100 if valor <= 1 else valor


def cuenta_bn(valor: str) -> str | None:
    # Solo dígitos con separadores habituales (00-068-248191); cualquier otro texto no es una cuenta.
    if not re.fullmatch(r'[0-9][0-9 .\-]*', (valor or '').strip()):
        return None
    digitos = re.sub(r'[^0-9]', '', valor)
    if not 1 <= len(digitos) <= 11 or int(digitos) == 0:
        return None
    return digitos.zfill(11)


def ruc_valido(ruc: str) -> bool:
    if not re.fullmatch(r'(10|15|17|20)[0-9]{9}', ruc):
        return False
    suma = sum(int(n) * p for n, p in zip(ruc[:10], [5, 4, 3, 2, 7, 6, 5, 4, 3, 2]))
    return (11 - suma % 11) % 10 == int(ruc[-1])


def tipo_cambio_deducido(c: Comprobante) -> Decimal | None:
    """T/C implícito en el monto de detracción en soles que declaró el proveedor, solo si lo reproduce exacto."""
    det = c.detraccion
    pct = _porcentaje(det.porcentaje) if det else None
    if not det or det.moneda_monto != 'PEN' or not det.monto or not pct or c.total <= 0:
        return None
    tc = (det.monto / (c.total * pct / 100)).quantize(Decimal('0.001'), rounding=ROUND_HALF_UP)
    if _dinero(c.total * tc * pct / 100) != det.monto or not TC_MINIMO <= tc <= TC_MAXIMO:
        return None
    return tc


def _tasa_igv(c: Comprobante) -> Decimal | None:
    base = c.bases.get('1000', CERO)
    return c.impuestos.get('1000', CERO) / base if base else None


def _igv_reducido(c: Comprobante) -> bool:
    tasa = _tasa_igv(c)
    return tasa is not None and abs(tasa - Decimal('0.105')) < Decimal('0.005')


def _no_gravado(c: Comprobante) -> Decimal:
    return sum((c.bases.get(k, CERO) for k in ('9995', '9997', '9998')), CERO)


def validar_importes(c: Comprobante, alertas: list[str]):
    """Coherencia de bases e impuestos en la moneda del comprobante; no depende de tener T/C."""
    igv, base_igv, tasa = c.impuestos.get('1000', CERO), c.bases.get('1000', CERO), _tasa_igv(c)
    if igv and (tasa is None or not (_igv_reducido(c) or abs(tasa - Decimal('0.18')) < Decimal('0.005'))):
        alertas.append(f'IGV {igv} SOBRE BASE {base_igv} NO ES 18% NI 10.5%: revisar columnas de IGV')
    desconocidos = sorted(set(c.bases) - TRIBUTOS_CONOCIDOS)
    if desconocidos:
        alertas.append(f'TRIBUTOS {", ".join(desconocidos)} SIN COLUMNA EN EL LISTADO: revisar')
    otros = c.impuestos.get('2000', CERO) + c.impuestos.get('7152', CERO) + c.impuestos.get('9999', CERO)
    if abs(base_igv + _no_gravado(c) + igv + otros - c.total) > Decimal('0.05'):
        alertas.append(f'BASES E IMPUESTOS NO SUMAN EL TOTAL {c.total}: revisar descuentos, cargos o anticipos')


def _montos(c: Comprobante, factor: Decimal) -> dict[str, Decimal]:
    def soles(valor):
        return _dinero(valor * factor)
    igv, reducida = c.impuestos.get('1000', CERO), _igv_reducido(c)
    return {
        'B.I. A': soles(c.bases.get('1000', CERO)), 'B.I. B': CERO, 'B.I. C': CERO, 'A.no.G.': soles(_no_gravado(c)),
        'I.S.C.': soles(c.impuestos.get('2000', CERO)),
        'I.G.V. A 18%': CERO if reducida else soles(igv), 'I.G.V. A 10.5%': soles(igv) if reducida else CERO,
        'I.G.V. B': CERO, 'I.G.V. C': CERO, 'OTROS T.': soles(c.impuestos.get('9999', CERO)),
        'IMP.BOLSA': soles(c.impuestos.get('7152', CERO)), 'Total': soles(c.total),
    }


def _glosa(texto: str) -> str:
    limpio = re.sub(r'%5D|[\r\n\t]+', ' / ', texto)
    limpio = re.sub(r'\s+', ' ', limpio).strip(' /')
    return limpio[:120]


def _moneda(c: Comprobante, fila: Fila) -> tuple[Decimal | None, dict | None]:
    """Devuelve el T/C y los montos en soles; None si no pueden expresarse en soles sin intervención."""
    if c.moneda not in MONEDAS:
        fila.alertas.append(f'MONEDA {c.moneda} NO ADMITIDA: el programa rechazará la fila')
        return None, None
    if c.moneda == 'PEN':
        return None, _montos(c, Decimal(1))
    tc = tipo_cambio_deducido(c)
    if tc is None:
        fila.alertas.append(f'T/C PENDIENTE: el XML no lo trae o el monto de detracción no permite deducirlo '
                            f'entre {TC_MINIMO} y {TC_MAXIMO}; completar T/C y montos en soles '
                            f'(total USD {_dinero(c.total)})')
        return None, None
    fila.alertas.append(f'T/C {tc} deducido del monto de detracción del proveedor; verificar con el PDF')
    return tc, _montos(c, tc)


def _codigo_detraccion(c: Comprobante, fila: Fila, montos: dict | None) -> str:
    det, alertas = c.detraccion, fila.alertas
    if not det:
        fila.origen_dt = 'SIN DETRACCIÓN EN XML'
        # Sin montos en soles no se sabe si supera el umbral: se alerta igual.
        if c.tipo == '01' and (montos is None or montos['Total'] > UMBRAL or c.leyenda_detraccion):
            alertas.append(ALERTA_DT_VACIA)
        return ''
    codigo = det.codigo.zfill(3) if det.codigo.isascii() and det.codigo.isdigit() else det.codigo
    pct = _porcentaje(det.porcentaje)
    if cuenta_bn(det.cuenta) is None:
        alertas.append(f'CUENTA BN DEL XML INVÁLIDA O AUSENTE ({det.cuenta!r})')
    if not codigo:
        # DT vacía equivale a 022 en el programa: nunca dejarla pasar sin la alerta explícita.
        fila.origen_dt = 'XML SIN CÓDIGO'
        alertas.append(ALERTA_DT_VACIA + (f' (el XML declara {pct}%)' if pct is not None else ''))
        return ''
    fila.origen_dt = 'XML'
    if codigo not in TASAS:
        alertas.append(f'CÓDIGO {codigo} NO ADMITIDO por el programa (solo 019, 022, 037)')
    elif pct is not None and pct != TASAS[codigo]:
        alertas.append(f'PORCENTAJE {pct}% NO CORRESPONDE AL CÓDIGO {codigo} ({TASAS[codigo]}%)')
    if det.monto is not None and det.moneda_monto != 'PEN':
        alertas.append(f'MONTO DE DETRACCIÓN EN MONEDA {det.moneda_monto or "SIN INDICAR"}: no se pudo verificar')
    elif codigo in TASAS and montos and det.monto is not None:
        calculado = montos['Total'] * TASAS[codigo] / 100
        # Tolerancia de S/1: muchos proveedores ya declaran el depósito redondeado al sol.
        if abs(calculado - det.monto) > 1:
            alertas.append(f'MONTO DE DETRACCIÓN DEL PROVEEDOR S/ {det.monto} NO CUADRA CON '
                           f'S/ {_dinero(calculado)} calculado')
    return codigo


def construir_fila(c: Comprobante, hoja: str, archivo: str) -> Fila:
    fila = Fila(comprobante=c, hoja=hoja, archivo=archivo)
    if not ruc_valido(c.ruc_emisor):
        fila.alertas.append(f'RUC DEL PROVEEDOR {c.ruc_emisor} INVÁLIDO')
    validar_importes(c, fila.alertas)
    tc, montos = _moneda(c, fila)
    if c.total_con_impuestos is not None and c.total_pagable is not None and c.total_con_impuestos != c.total_pagable:
        fila.alertas.append(f'TOTAL CON IMPUESTOS ({c.total_con_impuestos}) DISTINTO DEL IMPORTE A PAGAR '
                            f'({c.total_pagable}): revisar anticipos o descuentos')
    codigo = _codigo_detraccion(c, fila, montos)
    ref = c.referencias[0] if c.referencias else None
    if len(c.referencias) > 1:
        fila.alertas.append(f'{len(c.referencias)} DOCUMENTOS REFERENCIADOS: solo se muestra el primero')
    fila.celdas = {
        'Mes': c.emision.strftime('%m'), 'Fecha': _fecha(c.emision), 'Doc': c.tipo, 'Serie': c.serie,
        'Comprobante': c.numero, 'R.Fecha': _fecha(ref.fecha) if ref else FECHA_VACIA,
        'R.Doc': ref.tipo if ref else None, 'R.Número': ref.serie_numero if ref else None, 'DT': codigo or None,
        'RUC': c.ruc_emisor, 'Razón Social': c.razon_emisor, 'M': MONEDAS.get(c.moneda, c.moneda), 'T/C': tc,
        'D. Fecha': FECHA_VACIA, 'Fecha Ven.': _fecha(c.vencimiento), 'Glosa': _glosa(c.descripcion),
        **(montos or {}),
    }
    return fila


def procesar(archivos, raiz: Path, periodo: str | None = None) -> Resultado:
    filas, incidencias, vistos = [], [], {}
    for ruta in sorted(archivos):
        rel = str(ruta.relative_to(raiz))
        try:
            c = leer_comprobante(ruta)
            hoja = EMPRESAS.get(c.ruc_adquiriente)
            if hoja is None:
                incidencias.append((rel, 'OMITIDO', f'adquiriente {c.ruc_adquiriente} no es CARAT, LATIN ni HUMANS'))
                continue
            if periodo and c.emision.strftime('%Y%m') != periodo:
                incidencias.append((rel, 'OMITIDO', f'emitido el {_fecha(c.emision)}, fuera del periodo {periodo}'))
                continue
            previo = vistos.get(c.clave)
            if previo and previo.comprobante == c:
                incidencias.append((rel, 'OMITIDO', f'mismo comprobante que {previo.archivo}'))
                continue
            fila = construir_fila(c, hoja, rel)
        except ComprobanteInvalido as error:
            incidencias.append((rel, 'ERROR', str(error)))
            continue
        except Exception as error:  # noqa: BLE001 - un XML imprevisto no debe tumbar el lote de las tres empresas.
            incidencias.append((rel, 'ERROR', f'Error inesperado {type(error).__name__}: {error}'))
            continue
        if previo:
            mensaje = 'MISMO COMPROBANTE CON DATOS DISTINTOS EN OTRO XML: el programa rechazará ambas filas'
            fila.alertas.append(mensaje)
            if mensaje not in previo.alertas:
                previo.alertas.append(mensaje)
        else:
            vistos[c.clave] = fila
        filas.append(fila)
    filas.sort(key=lambda f: (HOJAS.index(f.hoja), f.comprobante.emision, f.comprobante.ruc_emisor,
                              f.comprobante.serie, int(f.comprobante.numero)))
    cuentas, conflictos = _cuentas(filas)
    return Resultado(filas=filas, cuentas=cuentas, incidencias=incidencias + conflictos,
                     archivos_xml=len(archivos))


def _cuentas(filas: list[Fila]) -> tuple[dict[str, dict], list[tuple[str, str, str]]]:
    por_ruc: dict[str, list[tuple[str, Fila]]] = {}
    for fila in filas:
        c, det = fila.comprobante, fila.comprobante.detraccion
        cuenta = cuenta_bn(det.cuenta) if det else None
        if cuenta and ruc_valido(c.ruc_emisor):
            por_ruc.setdefault(c.ruc_emisor, []).append((cuenta, fila))
    cuentas, conflictos = {}, []
    for ruc, usos in por_ruc.items():
        distintas = sorted({cuenta for cuenta, _ in usos})
        if len(distintas) > 1:
            conflictos.append(('', 'CUENTA EN CONFLICTO', f'{ruc} declara cuentas {", ".join(distintas)}; no se exporta'))
            for _, fila in usos:
                fila.alertas.append(f'EL PROVEEDOR DECLARA CUENTAS BN DISTINTAS ({", ".join(distintas)})')
            continue
        primera = usos[0][1].comprobante
        cuentas[ruc] = {'cuenta': distintas[0], 'razon': primera.razon_emisor,
                        'fuente': f'XML {primera.serie}-{primera.numero} ({usos[0][1].archivo})'}
    return cuentas, conflictos


def _texto_seguro(valor):
    """Evita que un texto del proveedor se abra como fórmula en Excel."""
    if isinstance(valor, str) and valor[:1] in ('=', '+', '-', '@', '\t', '\r'):
        return "'" + valor
    return valor


def _hoja_excel(libro: Workbook, hoja: str, filas: list[Fila]):
    s = libro.create_sheet(hoja)
    s.append(ENCABEZADOS + ENCABEZADOS_REVISION)
    for vou, fila in enumerate((f for f in filas if f.hoja == hoja), 1):
        s.append(fila.valores(vou) + [fila.origen_dt, ' | '.join(fila.alertas), fila.archivo])
        for celda in s[s.max_row]:
            # openpyxl trata '=...' como fórmula y '#N/A' como error; aquí todo es dato.
            if celda.data_type in ('f', 'e'):
                celda.data_type = 's'


def _csv(ruta: Path, encabezado: list[str], filas):
    with ruta.open('x', encoding='utf-8-sig', newline='') as archivo:
        w = csv.writer(archivo, delimiter=';')
        w.writerow(encabezado)
        w.writerows([_texto_seguro(v) for v in fila] for fila in filas)


def escribir(resultado: Resultado, salida: Path, nombre: str) -> list[Path]:
    """Escribe los resultados en una carpeta nueva; falla si ya existe, para no sobrescribir nunca."""
    carpeta = salida / nombre
    salida.mkdir(parents=True, exist_ok=True)
    carpeta.mkdir()
    destinos = [carpeta / f'{nombre}.xlsx', carpeta / f'{nombre} - cuentas BN.csv',
                carpeta / f'{nombre} - incidencias.csv']
    try:
        libro = Workbook()
        libro.remove(libro.active)
        for hoja in HOJAS:
            _hoja_excel(libro, hoja, resultado.filas)
        libro.save(destinos[0])
        _csv(destinos[1], ['RUC', 'Cuenta BN', 'Razón social', 'Fuente'],
             [(ruc, d['cuenta'], d['razon'], d['fuente']) for ruc, d in sorted(resultado.cuentas.items())])
        _csv(destinos[2], ['Archivo', 'Resultado', 'Detalle'], resultado.incidencias)
    except BaseException:
        shutil.rmtree(carpeta, ignore_errors=True)
        raise
    return destinos


def resumen(resultado: Resultado, destinos: list[Path]) -> dict:
    conteo = {}
    for _, tipo, _ in resultado.incidencias:
        conteo[tipo] = conteo.get(tipo, 0) + 1
    return {
        'archivos_xml': resultado.archivos_xml,
        'filas': {h: sum(1 for f in resultado.filas if f.hoja == h) for h in HOJAS},
        'filas_con_alertas': sum(1 for f in resultado.filas if f.alertas),
        'cuentas_bn': len(resultado.cuentas),
        'incidencias': conteo,
        'archivos': [str(d) for d in destinos],
    }


def huella(archivos: list[Path], raiz: Path) -> str:
    h = hashlib.sha256()
    for ruta in sorted(archivos):
        h.update(str(ruta.relative_to(raiz)).encode('utf-8') + b'\0')
        try:
            if ruta.stat().st_size <= TAMANO_MAXIMO:
                h.update(hashlib.sha256(ruta.read_bytes()).digest())
            else:
                h.update(str(ruta.stat().st_size).encode())
        except OSError:
            h.update(b'ilegible')  # procesar() ya lo registra como ERROR en incidencias.
    return h.hexdigest()[:10]


def main(argv=None) -> int:
    p = argparse.ArgumentParser(description='Genera el listado de compras desde XML SUNAT; sin envíos ni pagos')
    p.add_argument('--entrada', type=Path, required=True, help='Carpeta con los XML (se recorre completa)')
    p.add_argument('--salida', type=Path, required=True, help='Carpeta donde se crea la subcarpeta de resultados')
    p.add_argument('--periodo', help='AAAAMM de emisión; los demás quedan en incidencias')
    p.add_argument('--lote', help='Nombre del lote para los archivos, por ejemplo "LOTE 2026-12-14"')
    a = p.parse_args(argv)
    if a.periodo and not re.fullmatch(r'20[0-9]{2}(0[1-9]|1[0-2])', a.periodo):
        p.error('--periodo debe ser AAAAMM, por ejemplo 202611')
    if a.lote and not re.fullmatch(r'[0-9A-Za-z][0-9A-Za-z -]{0,39}', a.lote):
        p.error('--lote admite letras, números, espacios y guiones (máximo 40)')
    raiz = a.entrada.resolve()
    if not raiz.is_dir():
        p.error(f'No existe la carpeta {raiz}')
    archivos = [r for r in raiz.rglob('*') if r.is_file() and r.suffix.lower() == '.xml']
    if not archivos:
        print(f'No hay archivos XML en {raiz}', file=sys.stderr)
        return 1
    resultado = procesar(archivos, raiz, a.periodo)
    nombre = f'LISTADO XML {a.lote or a.periodo or "SIN PERIODO"} {huella(archivos, raiz)}'
    try:
        destinos = escribir(resultado, a.salida, nombre)
    except FileExistsError:
        print(f'Ya existe un resultado para exactamente estos XML: {a.salida / nombre}', file=sys.stderr)
        return 2
    print(json.dumps(resumen(resultado, destinos), ensure_ascii=False, indent=2))
    return 0


if __name__ == '__main__':
    sys.exit(main())
