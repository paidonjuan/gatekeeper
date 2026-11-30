"""
Módulo SUAF - Carga y persistencia del Reporte de Devengado (CSV diario)

El reporte se baja una vez por día de SUAF y es un acumulado del ejercicio,
por lo que cada archivo nuevo REEMPLAZA al anterior.

- Las columnas se buscan por NOMBRE de encabezado (no por letra de Excel).
- Se guardan en la base compartida (tabla suaf_filas) solo las columnas que usa el
  sistema, así lo ven todos los usuarios y sobrevive a reinicios. El CSV no se guarda.
- En memoria se arma un índice para buscar rápido; si otro usuario carga un reporte
  nuevo, cada instancia lo trae de la base (ver AlmacenSuaf.sincronizar).
  Para sumar otra columna basta con agregarla a esa lista.
"""

import csv
import hashlib
import io
import logging
import re
import time
import unicodedata
from collections import Counter
from datetime import date
from decimal import Decimal, InvalidOperation
from threading import Lock

from sqlalchemy import delete, select, update

import db

logger = logging.getLogger("gatekeeper.suaf")

# ============================================================
# Configuración
# ============================================================

DELIMITADOR = ';'

# Columnas a analizar (letra de Excel solo a título informativo).
COLUMNAS_SUAF = {
    'ESTADO_CAB_DEVENGADO':      'L',
    'NRO_OBJETO_GASTO':          'S',
    'IMPORTE_ITEM_EJER_VIGENTE': 'AX',
    'CUIT_BENEFICIARIO_PAGO':    'BR',
    'BENEFICIARIO_PAGO':         'BS',
    'FECHA_CONFORMACION':        'CJ',
}

# Columnas para unir una factura con el CSV: N° de comprobante + CUIT del beneficiario.
# NRO_REFERENCIA_DEVENGADO identifica el devengado (una factura puede ocupar varias filas).
COLUMNAS_CLAVE = ['NRO_REFERENCIA_DEVENGADO', 'NRO_COMPROBANTE']
COLUMNA_COMPROBANTE = 'NRO_COMPROBANTE'
COLUMNA_DEVENGADO = 'NRO_REFERENCIA_DEVENGADO'
COLUMNA_CUIT = 'CUIT_BENEFICIARIO_PAGO'

COLUMNA_ESTADO = 'ESTADO_CAB_DEVENGADO'
COLUMNA_IMPORTE = 'IMPORTE_ITEM_EJER_VIGENTE'

# Estados que se analizan (columna L). El resto (Anulado, Generado) se descarta.
# Se compara sin mayúsculas, sin tildes y sin espacios, porque SUAF escribe
# "Ordenado Apagar" (junto) y "Enviada A Visar" (femenino).
ESTADOS_VALIDOS = {
    'enviadaavisar',
    'enviadoavisar',
    'ordenadoapagar',
    'pagado',
    'pagadoparcial',
}

SEGUNDOS_CHEQUEO = 20

ENCODINGS = ('utf-8-sig', 'cp1252')


class ErrorSuaf(Exception):
    """Archivo SUAF inválido (se informa al usuario tal cual)."""


# ============================================================
# Utilidades
# ============================================================

def normalizar_estado(valor):
    """'Ordenado Apagar' / 'ordenado a pagar' -> 'ordenadoapagar'."""
    if valor is None:
        return ''
    s = unicodedata.normalize('NFKD', str(valor))
    s = ''.join(c for c in s if not unicodedata.combining(c))
    return re.sub(r'\s+', '', s).lower()


def estado_es_valido(valor):
    return normalizar_estado(valor) in ESTADOS_VALIDOS


def limpiar_celda(valor):
    """SUAF exporta algunos campos como texto de Excel: ="24500,00000" / ="00003-00002278".
    Devuelve el contenido sin la envoltura (=" ... ")."""
    t = str(valor if valor is not None else '').strip()
    if t.startswith('=') and len(t) >= 2:
        t = t[1:].strip()
    if len(t) >= 2 and t[0] == '"' and t[-1] == '"':
        t = t[1:-1]
    return t.strip()


def parsear_importe(texto):
    """'1932362,25000' -> Decimal('1932362.25000'). Vacío/ilegible -> None."""
    if texto is None:
        return None
    t = limpiar_celda(texto)
    if not t:
        return None
    t = t.replace('.', '').replace(',', '.') if ',' in t else t
    try:
        return Decimal(t)
    except InvalidOperation:
        return None


def parsear_fecha(texto):
    """'18/03/2026' (o con hora) -> date. None si no se puede leer."""
    m = re.match(r'\s*(\d{1,2})/(\d{1,2})/(\d{4})', str(texto or ''))
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


def clave_comprobante(valor):
    """'00003-00000535' / '3-535' -> (3, 535). Tolera ceros perdidos al pasar por Excel."""
    m = re.search(r'(\d{1,5})\D+(\d{1,8})', str(valor or ''))
    return (int(m.group(1)), int(m.group(2))) if m else None


def cuit_digitos(valor):
    d = re.sub(r'\D', '', str(valor or ''))
    return d if len(d) == 11 else None


# ============================================================
# Parseo
# ============================================================

def parsear_csv(fuente):
    """
    Lee el CSV de SUAF y devuelve (filas, resumen, descartados, filas_descartadas).
    fuente: bytes o un archivo binario (se lee de a partes, sin cargarlo entero en memoria).
    filas: lista de dicts solo con las columnas necesarias, ya filtrada por estado.
    descartados: {(comprobante, cuit): Counter(estado)} de las filas que no se analizan.
    filas_descartadas: esas filas (mismas columnas), para guardarlas en la base.
    Lanza ErrorSuaf si el archivo no tiene la estructura esperada.
    """
    if isinstance(fuente, (bytes, bytearray)):
        fuente = io.BytesIO(fuente)
    for enc in ENCODINGS:
        fuente.seek(0)
        texto = io.TextIOWrapper(fuente, encoding=enc, newline='')
        try:
            return _parsear_texto(texto, enc)
        except UnicodeDecodeError:
            continue
        finally:
            texto.detach()      # no cerrar el archivo original
    raise ErrorSuaf("No se pudo leer el archivo: codificación no reconocida.")


def _parsear_texto(texto, encoding):
    lector = csv.reader(texto, delimiter=DELIMITADOR)

    try:
        encabezado = next(lector)
    except StopIteration:
        raise ErrorSuaf("El archivo está vacío.")

    encabezado = [h.strip().lstrip('﻿') for h in encabezado]
    indice = {nombre: i for i, nombre in enumerate(encabezado)}

    obligatorias = list(COLUMNAS_SUAF) + [c for c in COLUMNAS_CLAVE if c not in COLUMNAS_SUAF]
    faltantes = [c for c in obligatorias if c not in indice]
    if faltantes:
        detalle = ', '.join(f"{c} (col. {COLUMNAS_SUAF[c]})" if c in COLUMNAS_SUAF else c for c in faltantes)
        raise ErrorSuaf(
            f"El archivo no tiene las columnas esperadas: {detalle}. "
            f"Verificá que sea el Reporte de Devengado de SUAF "
            f"(separado por punto y coma)."
        )

    columnas_leer = obligatorias
    pos = {c: indice[c] for c in columnas_leer}
    if 'NOMBRE_OBJETO_GASTO' in indice:      # opcional: solo para mostrar el nombre del objeto
        pos['NOMBRE_OBJETO_GASTO'] = indice['NOMBRE_OBJETO_GASTO']
    ancho = len(encabezado)

    total_filas = 0
    descartadas_estado = Counter()
    por_estado = Counter()
    devengados = set()
    devengados_validos = set()
    filas = []
    filas_descartadas = []
    descartados = {}   # (comprobante, cuit) -> Counter(estado) de las filas descartadas
    col_dev = indice[COLUMNA_DEVENGADO]

    for fila in lector:
        if not fila or not any(fila):
            continue
        total_filas += 1
        if len(fila) < ancho:
            fila = fila + [''] * (ancho - len(fila))

        devengados.add(fila[col_dev])

        estado = fila[pos[COLUMNA_ESTADO]].strip()
        if not estado_es_valido(estado):
            descartadas_estado[estado or '(vacío)'] += 1
            k = (clave_comprobante(fila[pos[COLUMNA_COMPROBANTE]]), cuit_digitos(fila[pos[COLUMNA_CUIT]]))
            descartados.setdefault(k, Counter())[estado or '(vacío)'] += 1
            filas_descartadas.append({c: limpiar_celda(fila[p]) for c, p in pos.items()})
            continue

        registro = {c: limpiar_celda(fila[p]) for c, p in pos.items()}
        registro['_importe'] = parsear_importe(registro[COLUMNA_IMPORTE])
        filas.append(registro)
        por_estado[estado] += 1
        devengados_validos.add(fila[col_dev])

    if total_filas == 0:
        raise ErrorSuaf("El archivo tiene encabezado pero no tiene filas de datos.")

    resumen = {
        'encoding': encoding,
        'columnas_archivo': len(encabezado),
        'filas_totales': total_filas,
        'filas_analizadas': len(filas),
        'filas_descartadas': total_filas - len(filas),
        'devengados_totales': len(devengados),
        'devengados_analizados': len(devengados_validos),
        'por_estado': dict(por_estado),
        'descartadas_por_estado': dict(descartadas_estado),
        'importes_ilegibles': sum(1 for f in filas if f['_importe'] is None),
    }
    return filas, resumen, descartados, filas_descartadas


# ============================================================
# Almacén (memoria + disco)
# ============================================================

def _agrupar_por_devengado(filas):
    """Agrupa filas (ítems) por devengado y suma los importes."""
    grupos = {}
    for f in filas:
        grupos.setdefault(f[COLUMNA_DEVENGADO], []).append(f)
    salida = []
    for dev, items in grupos.items():
        por_obj = {}
        for i in items:
            clave = i['NRO_OBJETO_GASTO'] or '(sin objeto)'
            o = por_obj.setdefault(clave, {'objeto': clave, 'nombre': '', 'importe': Decimal('0')})
            if not o['nombre']:
                o['nombre'] = i.get('NOMBRE_OBJETO_GASTO', '') or ''
            if i['_importe'] is not None:
                o['importe'] += i['_importe']
        importe_por_objeto = [
            {'objeto': o['objeto'], 'nombre': o['nombre'], 'importe': float(round(o['importe'], 2))}
            for o in sorted(por_obj.values(), key=lambda x: x['objeto'])
        ]
        suma = sum((i['_importe'] for i in items if i['_importe'] is not None), Decimal('0'))
        salida.append({
            'nro_devengado': dev,
            'estado': items[0][COLUMNA_ESTADO],
            'importe_total': float(round(suma, 2)),
            'filas': len(items),
            'importes_ilegibles': sum(1 for i in items if i['_importe'] is None),
            'importe_por_objeto': importe_por_objeto,
            'objetos_gasto': sorted({i['NRO_OBJETO_GASTO'] for i in items if i['NRO_OBJETO_GASTO']}),
            'nro_comprobante': items[0][COLUMNA_COMPROBANTE],
            'cuit': items[0][COLUMNA_CUIT],
            'beneficiario': items[0]['BENEFICIARIO_PAGO'],
            'fechas_conformacion': sorted({i['FECHA_CONFORMACION'] for i in items if i['FECHA_CONFORMACION']}),
        })
    return salida


class AlmacenSuaf:
    def __init__(self):
        self._lock = Lock()
        self._filas = []
        self._meta = None
        self._por_comp_cuit = {}   # (comprobante, cuit) -> [filas]
        self._por_comp = {}        # comprobante -> [filas]
        self._por_dev = {}         # N° devengado -> [filas] (solo estados válidos)
        self._descartados = {}     # (comprobante, cuit) -> Counter(estado)
        self._reporte_id = None    # id en la base del reporte que está en memoria
        self._ultimo_chequeo = 0.0

    # -- sincronización con la base compartida --
    def sincronizar(self, forzar=False):
        """Si otro usuario cargó un reporte nuevo, lo trae de la base. Barato: consulta
        solo el id del reporte vigente, como mucho una vez cada SEGUNDOS_CHEQUEO."""
        ahora = time.time()
        with self._lock:
            if not forzar and ahora - self._ultimo_chequeo < SEGUNDOS_CHEQUEO:
                return
            self._ultimo_chequeo = ahora
            reporte_actual = self._reporte_id
        try:
            with db.engine.connect() as cx:
                rep = cx.execute(select(db.suaf_reportes.c.id, db.suaf_reportes.c.meta)
                                 .where(db.suaf_reportes.c.vigente.is_(True))
                                 .order_by(db.suaf_reportes.c.id.desc()).limit(1)).first()
                if rep is None or rep.id == reporte_actual:
                    return
                filas_db = cx.execute(select(db.suaf_filas)
                                      .where(db.suaf_filas.c.reporte_id == rep.id)).mappings().all()
        except Exception as e:
            logger.error("No se pudo leer el SUAF de la base: %s", e)
            return
        filas, descartados = [], {}
        for f in filas_db:
            r = _fila_desde_db(f)
            if f['analizada']:
                r['_importe'] = parsear_importe(r[COLUMNA_IMPORTE])
                filas.append(r)
            else:
                k = (clave_comprobante(r[COLUMNA_COMPROBANTE]), cuit_digitos(r[COLUMNA_CUIT]))
                descartados.setdefault(k, Counter())[r[COLUMNA_ESTADO] or '(vacío)'] += 1
        self._instalar(filas, db.de_json(rep.meta, {}), descartados, rep.id)
        logger.info("SUAF traído de la base: reporte %s (%d filas analizadas)", rep.id, len(filas))

    # -- consulta --
    def cargado(self):
        self.sincronizar()
        with self._lock:
            return self._meta is not None

    def estado(self):
        self.sincronizar()
        with self._lock:
            if self._meta is None:
                return {'cargado': False}
            return {'cargado': True, **self._meta}

    def filas(self):
        """Copia superficial de la lista (los dicts no se deben modificar)."""
        with self._lock:
            return list(self._filas)

    def buscar_devengado(self, nro_devengado):
        """Datos agrupados de un devengado (solo estados válidos) o None si no figura."""
        self.sincronizar()
        with self._lock:
            filas = list(self._por_dev.get(nro_devengado, []))
        if not filas:
            return None
        return _agrupar_por_devengado(filas)[0]

    def meta_reporte(self):
        """Copia de los datos de la carga actual (o None)."""
        self.sincronizar()
        with self._lock:
            return dict(self._meta) if self._meta else None

    def buscar_comprobante(self, nro_comprobante, cuit):
        """Ubica una factura en el reporte por N° de comprobante + CUIT.
        Devuelve los datos de la(s) fila(s) agrupados por devengado."""
        self.sincronizar()
        with self._lock:
            if self._meta is None:
                return {'suaf_cargado': False}
            c = clave_comprobante(nro_comprobante)
            q = cuit_digitos(cuit)
            if c is None:
                return {'suaf_cargado': True, 'encontrado': False, 'devengados': [],
                        'mensaje': 'La factura no tiene un N° de comprobante legible.'}
            if q is not None:
                filas = list(self._por_comp_cuit.get((c, q), []))
                otros = [f for f in self._por_comp.get(c, []) if cuit_digitos(f[COLUMNA_CUIT]) != q]
                descartados = dict(self._descartados.get((c, q), {}))
            else:
                filas = list(self._por_comp.get(c, []))
                otros = []
                descartados = {}
                for (cc, _), cont in self._descartados.items():
                    if cc == c:
                        for e, n in cont.items():
                            descartados[e] = descartados.get(e, 0) + n

        devengados = _agrupar_por_devengado(filas)
        res = {
            'suaf_cargado': True,
            'encontrado': bool(devengados),
            'devengados': devengados,
            'varios_devengados': len(devengados) > 1,
            'solo_descartados': sorted(descartados) if not devengados else [],
            'otro_cuit': _agrupar_por_devengado(otros) if not devengados else [],
            'busqueda_sin_cuit': q is None,
        }
        if devengados:
            res['mensaje'] = (f"Figura en {len(devengados)} devengados" if len(devengados) > 1
                              else "Figura en SUAF")
            if q is None:
                res['mensaje'] += " (búsqueda solo por N° de comprobante: la factura no tiene CUIT legible)"
        elif descartados:
            res['mensaje'] = "Solo figura en SUAF en estado no analizado: " + ', '.join(sorted(descartados))
        elif otros:
            res['mensaje'] = "Hay un comprobante con ese número en SUAF, pero de otro CUIT"
        else:
            res['mensaje'] = "No figura en el reporte SUAF cargado"
        return res

    # -- carga --
    def _instalar(self, filas, meta, descartados, reporte_id):
        por_cc, por_c, por_d = {}, {}, {}
        for f in filas:
            por_d.setdefault(f[COLUMNA_DEVENGADO], []).append(f)
            c = clave_comprobante(f[COLUMNA_COMPROBANTE])
            if c is None:
                continue
            por_cc.setdefault((c, cuit_digitos(f[COLUMNA_CUIT])), []).append(f)
            por_c.setdefault(c, []).append(f)
        with self._lock:
            self._filas = filas
            self._meta = meta
            self._por_comp_cuit = por_cc
            self._por_comp = por_c
            self._por_dev = por_d
            self._descartados = descartados
            self._reporte_id = reporte_id
            self._ultimo_chequeo = time.time()

    def cargar(self, fuente, nombre_original, usuario=None):
        """Valida el CSV, lo guarda en la base compartida y reemplaza el reporte vigente.
        fuente: bytes o archivo binario. Si el archivo es inválido NO se pierde lo anterior."""
        if isinstance(fuente, (bytes, bytearray)):
            fuente = io.BytesIO(fuente)
        sha, tamano = hashlib.sha256(), 0
        fuente.seek(0)
        for parte in iter(lambda: fuente.read(1 << 20), b''):
            sha.update(parte)
            tamano += len(parte)

        filas, resumen, descartados, filas_descartadas = parsear_csv(fuente)

        ahora = db.ahora_ar()
        meta = {
            'nombre_original': nombre_original,
            'fecha_carga': ahora.isoformat(timespec='seconds'),
            'cargado_por': usuario,
            'tamano_bytes': tamano,
            'sha256': sha.hexdigest(),
            **resumen,
        }

        # Todo en una sola transacción: si algo falla, queda el reporte anterior.
        with db.engine.begin() as cx:
            reporte_id = cx.execute(db.suaf_reportes.insert().values(
                nombre_original=nombre_original, fecha_carga=ahora, usuario=usuario,
                meta=db.a_json(meta), vigente=False)).inserted_primary_key[0]
            lote = []
            for analizada, grupo in ((True, filas), (False, filas_descartadas)):
                for r in grupo:
                    lote.append(_fila_para_db(r, reporte_id, analizada))
                    if len(lote) >= 2000:
                        cx.execute(db.suaf_filas.insert(), lote)
                        lote = []
            if lote:
                cx.execute(db.suaf_filas.insert(), lote)
            cx.execute(delete(db.suaf_filas).where(db.suaf_filas.c.reporte_id != reporte_id))
            cx.execute(update(db.suaf_reportes).values(vigente=False))
            cx.execute(update(db.suaf_reportes).where(db.suaf_reportes.c.id == reporte_id)
                       .values(vigente=True))

        self._instalar(filas, meta, descartados, reporte_id)
        logger.info("SUAF cargado por %s: %s (%d filas analizadas de %d)",
                    usuario, nombre_original, len(filas), resumen['filas_totales'])
        return meta


# Columnas del CSV <-> columnas de la tabla suaf_filas
_MAPA_DB = {
    COLUMNA_DEVENGADO: 'devengado',
    COLUMNA_COMPROBANTE: 'comprobante',
    COLUMNA_CUIT: 'cuit',
    COLUMNA_ESTADO: 'estado',
    'NRO_OBJETO_GASTO': 'objeto',
    'NOMBRE_OBJETO_GASTO': 'nombre_objeto',
    COLUMNA_IMPORTE: 'importe',
    'BENEFICIARIO_PAGO': 'beneficiario',
    'FECHA_CONFORMACION': 'fecha_conformacion',
}


def _fila_para_db(registro, reporte_id, analizada):
    d = {col: (registro.get(csv_col) or '') for csv_col, col in _MAPA_DB.items()}
    d['reporte_id'] = reporte_id
    d['analizada'] = analizada
    return d


def _fila_desde_db(fila):
    return {csv_col: (fila[col] or '') for csv_col, col in _MAPA_DB.items()}


almacen_suaf = AlmacenSuaf()
