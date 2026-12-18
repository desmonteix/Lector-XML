"""Lectura de comprobantes electrónicos SUNAT (UBL 2.1) sin interpretar reglas de negocio."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal, InvalidOperation
from pathlib import Path

from defusedxml import ElementTree as ET

NS = {
    'cbc': 'urn:oasis:names:specification:ubl:schema:xsd:CommonBasicComponents-2',
    'cac': 'urn:oasis:names:specification:ubl:schema:xsd:CommonAggregateComponents-2',
}
TAMANO_MAXIMO = 5_000_000
TIPO_POR_RAIZ ={'CreditNote': '07', 'DebitNote': '08'}
LINEA_POR_RAIZ = {'Invoice': 'InvoiceLine', 'CreditNote': 'CreditNoteLine', 'DebitNote': 'DebitNoteLine'}
TOTAL_POR_RAIZ = {'Invoice': 'LegalMonetaryTotal', 'CreditNote': 'LegalMonetaryTotal',
                  'DebitNote': 'RequestedMonetaryTotal'}


class ComprobanteInvalido(ValueError):
    """El archivo no es un comprobante UBL legible o le falta un dato obligatorio."""


@dataclass(frozen=True)
class Detraccion:
    codigo: str
    porcentaje: Decimal | None
    monto: Decimal | None
    moneda_monto: str
    cuenta: str


@dataclass(frozen=True)
class Referencia:
    tipo: str
    serie_numero: str
    fecha: date | None


@dataclass(frozen=True)
class Comprobante:
    tipo: str
    serie: str
    numero: str
    emision: date
    vencimiento: date | None
    moneda: str
    ruc_emisor: str
    razon_emisor: str
    ruc_adquiriente: str
    total: Decimal
    total_con_impuestos: Decimal | None
    total_pagable: Decimal | None
    bases: dict[str, Decimal] = field(default_factory=dict)
    impuestos: dict[str, Decimal] = field(default_factory=dict)
    detraccion: Detraccion | None = None
    leyenda_detraccion: bool = False
    descripcion: str = ''
    referencias: tuple[Referencia, ...] = ()

    @property
    def clave(self):
        return (self.ruc_adquiriente, self.ruc_emisor, self.tipo, self.serie, self.numero)


def _nombre(tag):
    return tag.rpartition('}')[2]


def _texto(elemento, ruta):
    nodo = elemento.find(ruta, NS) if elemento is not None else None
    if nodo is None or nodo.text is None:
        return ''
    return nodo.text.strip()


def _decimal(valor, campo):
    if valor == '':
        return None
    # Solo notación decimal simple: evita exponentes (1E999999), guiones bajos y separadores de miles.
    if not re.fullmatch(r'-?[0-9]{1,15}(\.[0-9]{1,10})?', valor):
        raise ComprobanteInvalido(f'{campo} no es un número: {valor!r}')
    try:
        return Decimal(valor)
    except InvalidOperation:
        raise ComprobanteInvalido(f'{campo} no es un número: {valor!r}') from None


def _fecha(valor, campo):
    if valor == '':
        return None
    try:
        return date.fromisoformat(valor)
    except ValueError:
        raise ComprobanteInvalido(f'{campo} no es una fecha AAAA-MM-DD: {valor!r}') from None


def _obligatorio(valor, campo):
    if valor in ('', None):
        raise ComprobanteInvalido(f'Falta {campo}')
    return valor


def _impuestos(raiz):
    bases, montos = {}, {}
    for sub in raiz.findall('cac:TaxTotal/cac:TaxSubtotal', NS):
        esquema = _obligatorio(_texto(sub, 'cac:TaxCategory/cac:TaxScheme/cbc:ID'), 'código de tributo')
        base = _decimal(_texto(sub, 'cbc:TaxableAmount'), f'base del tributo {esquema}') or Decimal(0)
        monto = _decimal(_texto(sub, 'cbc:TaxAmount'), f'monto del tributo {esquema}') or Decimal(0)
        bases[esquema] = bases.get(esquema, Decimal(0)) + base
        montos[esquema] = montos.get(esquema, Decimal(0)) + monto
    return bases, montos


def _detraccion(raiz):
    terminos = [t for t in raiz.findall('cac:PaymentTerms', NS)
                if _texto(t, 'cbc:ID').lower() == 'detraccion']
    if not terminos:
        return None
    if len(terminos) > 1:
        raise ComprobanteInvalido('El XML trae más de un bloque de detracción')
    termino = terminos[0]
    monto_nodo = termino.find('cbc:Amount', NS)
    medios = [m for m in raiz.findall('cac:PaymentMeans', NS)
              if _texto(m, 'cbc:ID').lower() == 'detraccion']
    cuenta = _texto(medios[0], 'cac:PayeeFinancialAccount/cbc:ID') if len(medios) == 1 else ''
    return Detraccion(
        codigo=_texto(termino, 'cbc:PaymentMeansID'),
        porcentaje=_decimal(_texto(termino, 'cbc:PaymentPercent'), 'porcentaje de detracción'),
        monto=_decimal(_texto(termino, 'cbc:Amount'), 'monto de detracción'),
        moneda_monto='' if monto_nodo is None else (monto_nodo.get('currencyID') or '').strip(),
        cuenta=cuenta,
    )


def _vencimiento(raiz):
    directo = _fecha(_texto(raiz, 'cbc:DueDate'), 'fecha de vencimiento')
    if directo:
        return directo
    cuotas = [_fecha(_texto(t, 'cbc:PaymentDueDate'), 'vencimiento de cuota')
              for t in raiz.findall('cac:PaymentTerms', NS)]
    cuotas = [c for c in cuotas if c]
    return min(cuotas) if cuotas else None


def _referencias(raiz):
    refs = []
    for doc in raiz.findall('cac:BillingReference/cac:InvoiceDocumentReference', NS):
        refs.append(Referencia(tipo=_texto(doc, 'cbc:DocumentTypeCode'), serie_numero=_texto(doc, 'cbc:ID'),
                               fecha=_fecha(_texto(doc, 'cbc:IssueDate'), 'fecha de referencia')))
    return tuple(refs)


def leer_comprobante(ruta: Path) -> Comprobante:
    try:
        if Path(ruta).stat().st_size > TAMANO_MAXIMO:
            raise ComprobanteInvalido(f'Archivo mayor a {TAMANO_MAXIMO // 1_000_000} MB; no parece un comprobante')
        contenido = Path(ruta).read_bytes()
    except OSError as error:
        raise ComprobanteInvalido(f'No se pudo leer el archivo: {error}') from None
    try:
        raiz = ET.fromstring(contenido)
    except ET.ParseError as error:
        raise ComprobanteInvalido(f'XML mal formado: {error}') from None
    except ValueError as error:
        # defusedxml rechaza DTD y entidades con subclases de ValueError; expat, algunas codificaciones.
        raise ComprobanteInvalido(f'XML rechazado (DTD, entidades o codificación no admitida): {error}') from None
    except LookupError as error:
        raise ComprobanteInvalido(f'Codificación desconocida: {error}') from None
    except RecursionError:
        raise ComprobanteInvalido('XML con anidamiento excesivo') from None
    nombre_raiz = _nombre(raiz.tag)
    if nombre_raiz not in LINEA_POR_RAIZ:
        raise ComprobanteInvalido(f'No es factura ni nota (raíz {nombre_raiz})')
    tipo = TIPO_POR_RAIZ.get(nombre_raiz) or _obligatorio(_texto(raiz, 'cbc:InvoiceTypeCode'), 'tipo de comprobante')
    serie_numero = _obligatorio(_texto(raiz, 'cbc:ID'), 'serie y número')
    partes = serie_numero.split('-')
    if len(partes) != 2 or not re.fullmatch(r'[0-9]{1,8}', partes[1]):
        raise ComprobanteInvalido(f'Serie-número con formato inesperado: {serie_numero!r}')
    totales = raiz.find(f'cac:{TOTAL_POR_RAIZ[nombre_raiz]}', NS)
    con_impuestos = _decimal(_texto(totales, 'cbc:TaxInclusiveAmount'), 'total con impuestos')
    pagable = _decimal(_texto(totales, 'cbc:PayableAmount'), 'importe a pagar')
    total = _obligatorio(con_impuestos if con_impuestos is not None else pagable, 'importe total')
    bases, impuestos = _impuestos(raiz)
    emisor = 'cac:AccountingSupplierParty/cac:Party/'
    adquiriente = 'cac:AccountingCustomerParty/cac:Party/'
    return Comprobante(
        tipo=tipo.zfill(2),
        serie=partes[0].strip().upper(),
        numero=str(int(partes[1])),
        emision=_obligatorio(_fecha(_texto(raiz, 'cbc:IssueDate'), 'fecha de emisión'), 'fecha de emisión'),
        vencimiento=_vencimiento(raiz),
        moneda=_obligatorio(_texto(raiz, 'cbc:DocumentCurrencyCode'), 'moneda').upper(),
        ruc_emisor=_obligatorio(_texto(raiz, emisor + 'cac:PartyIdentification/cbc:ID'), 'RUC del emisor'),
        razon_emisor=_texto(raiz, emisor + 'cac:PartyLegalEntity/cbc:RegistrationName'),
        ruc_adquiriente=_obligatorio(_texto(raiz, adquiriente + 'cac:PartyIdentification/cbc:ID'),
                                     'RUC del adquiriente'),
        total=total,
        total_con_impuestos=con_impuestos,
        total_pagable=pagable,
        bases=bases,
        impuestos=impuestos,
        detraccion=_detraccion(raiz),
        leyenda_detraccion=any(n.get('languageLocaleID') == '2006' for n in raiz.findall('cbc:Note', NS)),
        descripcion=_texto(raiz, f'cac:{LINEA_POR_RAIZ[nombre_raiz]}/cac:Item/cbc:Description'),
        referencias=_referencias(raiz),
    )
