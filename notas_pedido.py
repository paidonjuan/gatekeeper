"""
Módulo de Notas de Pedido (SUAF) para Gatekeeper v3.0.

Flujo diseñado para trabajar junto a un bot local (o carga manual de archivo):
1. El bot descarga el reporte de Notas de Pedido de SUAF y lo envía a /api/notas-pedido/sync.
2. Gatekeeper inserta/actualiza la tabla `notas_de_pedido` y registra automáticamente
   `fecha_ultimo_cambio_estado` (solo cambia cuando el estado realmente cambia).
3. El bot consulta /api/notas-pedido/sin-observaciones, entra nota por nota en SUAF y sube
   las observaciones a /api/notas-pedido/observaciones.
4. Al evaluar alertas (automáticamente tras el sync o desde la pantalla):
   - Estado "A autorizar" con más de 1 día hábil -> alerta por mail.
   - Estado "Autorizado" con más de 2 días hábiles -> alerta por mail (anular).
"""

import csv
import html
import io
import logging
import os
import re
import smtplib
import unicodedata
from datetime import date, datetime, timedelta
from email.message import EmailMessage

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from sqlalchemy import select, update
from sqlalchemy.exc import IntegrityError

import db
from extractor import normalizar_monto
from suaf import limpiar_celda

logger = logging.getLogger('gatekeeper.notas_pedido')

CLAVE_DESTINATARIOS = 'np_destinatarios_alerta'
CLAVE_ULTIMA_SYNC = 'np_ultima_sync'
CLAVE_REENCOLAR_BANNER = 'np_reencolar_banner_v1'
CLAVE_PADRON_INICIAL = 'np_padron_inicial_v1'

DIAS_ALERTA_GENERADO = 5.0
DIAS_ALERTA_A_AUTORIZAR = 5.0
DIAS_ALERTA_ANULAR = 10.0

ESTADOS_GENERADO = {
    'generado',
    'generada',
}

ESTADOS_A_AUTORIZAR = {
    'a autorizar',
    'p/autorizar',
    'p/ autorizar',
    'p autorizar',
    'por autorizar',
    'pendiente de autorizacion',
    'pendiente autorizacion',
    'pendiente autorizar',
    'para autorizar',
    'en autorizacion',
}

ESTADOS_AUTORIZADO = {
    'autorizado',
    'autorizada',
}

ESTADOS_INACTIVOS = {
    'cerrada',
    'cerrado',
    'anulado',
    'anulada',
    'rechazado',
    'rechazada',
}

_RE_EMAIL = re.compile(r'^[^@\s]+@[^@\s]+\.[^@\s]+$')
_RE_BANNER_SUAF = re.compile(
    r'^\s*(?:advertencia!\s*usted\s+est[aá]\s+en\s+el\s+sitio\s+de\s+prueba|bienvenido\s*:)',
    re.IGNORECASE,
)


def es_banner_suaf(texto):
    """Detecta encabezados de sesión/advertencia de SUAF capturados por error cuando Observaciones está vacío."""
    s = str(texto or '').replace('\xa0', ' ').strip()
    return bool(s and _RE_BANNER_SUAF.match(s))


class ErrorNotasPedido(Exception):
    """Error de validación de archivo o datos de Notas de Pedido."""


def normalizar_cuit(valor):
    """Devuelve CUIT como 11 dígitos, o None cuando está vacío."""
    digitos = re.sub(r'[\s.-]', '', str(valor or ''))
    if not digitos:
        return None
    if not digitos.isdigit() or len(digitos) != 11:
        raise ErrorNotasPedido('El CUIT del solicitante debe tener 11 dígitos.')
    return digitos


def _normalizar_dni(valor):
    """Devuelve DNI como dígitos, o None cuando está vacío."""
    digitos = re.sub(r'[\s.-]', '', str(valor or ''))
    if not digitos:
        return None
    if not digitos.isdigit() or not 7 <= len(digitos) <= 8:
        raise ErrorNotasPedido('El DNI debe tener 7 u 8 dígitos.')
    return digitos


# ============================================================
# Normalización, fechas y días hábiles
# ============================================================

def _norm_texto(valor):
    """Sin tildes, minúsculas y espacios simples."""
    s = unicodedata.normalize('NFKD', str(valor or ''))
    s = ''.join(c for c in s if not unicodedata.combining(c))
    return re.sub(r'\s+', ' ', s).strip().lower()


def _norm_clave_col(valor):
    """Normaliza encabezados de CSV/Excel para mapeo flexible."""
    s = _norm_texto(valor)
    return re.sub(r'[^a-z0-9]+', '_', s).strip('_')


def normalizar_estado_np(estado):
    return _norm_texto(estado)


def clasificar_estado(estado_norm):
    if estado_norm in ESTADOS_GENERADO:
        return 'generado'
    if estado_norm in ESTADOS_A_AUTORIZAR:
        return 'a_autorizar'
    if estado_norm in ESTADOS_AUTORIZADO:
        return 'autorizado'
    return 'otro'


def parsear_fecha_hora(valor):
    """Acepta datetime, ISO o DD/MM/YYYY [HH:MM[:SS]] y devuelve datetime naive o None."""
    if not valor:
        return None
    if isinstance(valor, datetime):
        return valor.replace(tzinfo=None, microsecond=0)
    txt = limpiar_celda(valor)
    if not txt:
        return None
    for fmt in (
        '%Y-%m-%dT%H:%M:%S',
        '%Y-%m-%d %H:%M:%S',
        '%Y-%m-%d %H:%M',
        '%Y-%m-%d',
        '%d/%m/%Y %H:%M:%S',
        '%d/%m/%Y %H:%M',
        '%d/%m/%Y',
        '%d-%m-%Y %H:%M:%S',
        '%d-%m-%Y',
    ):
        try:
            return datetime.strptime(txt[:19], fmt)
        except ValueError:
            continue
    try:
        return datetime.fromisoformat(txt).replace(tzinfo=None, microsecond=0)
    except ValueError:
        return None


def dias_habiles_desde(inicio, fin=None):
    """
    Calcula la cantidad exacta de días hábiles (lunes a viernes) transcurridos
    entre `inicio` y `fin`, excluyendo sábados y domingos.
    Ej.: viernes 10:00 -> lunes 10:00 = 1.0 día hábil.
    """
    if not inicio:
        return 0.0
    fin = fin or db.ahora_ar()
    if fin <= inicio:
        return 0.0

    segundos_habiles = 0.0
    actual = inicio
    while actual.date() < fin.date():
        siguiente_dia = datetime.combine(actual.date() + timedelta(days=1), datetime.min.time())
        if actual.weekday() < 5:  # lunes=0 .. viernes=4
            segundos_habiles += (siguiente_dia - actual).total_seconds()
        actual = siguiente_dia
    if actual.weekday() < 5:
        segundos_habiles += (fin - actual).total_seconds()
    return segundos_habiles / 86400.0


def tipo_alerta(estado_norm, fecha_cambio, ahora=None):
    """Devuelve ('generado' | 'a_autorizar' | 'anular' | None, dias_habiles)."""
    dias = dias_habiles_desde(fecha_cambio, ahora)
    cat = clasificar_estado(estado_norm)
    if cat == 'generado' and dias > DIAS_ALERTA_GENERADO:
        return 'generado', dias
    if cat == 'a_autorizar' and dias > DIAS_ALERTA_A_AUTORIZAR:
        return 'a_autorizar', dias
    if cat == 'autorizado' and dias > DIAS_ALERTA_ANULAR:
        return 'anular', dias
    return None, dias


# ============================================================
# Parseo flexible de reportes (CSV, Excel .xlsx, JSON)
# ============================================================

_SINONIMOS_COLUMNAS = {
    'nro_nota': {
        'nro_nota', 'nro_nota_pedido', 'nro_nota_de_pedido', 'numero_nota_pedido',
        'numero_nota_de_pedido', 'numero_nota', 'nro_np', 'nota_pedido', 'nota_de_pedido',
        'nro_documento', 'numero_documento', 'numero', 'nro', 'id_nota', 'nro_comprobante',
        'comprobante', 'nro_referencia', 'referencia',
    },
    'ejercicio': {'ejercicio', 'anio', 'ano', 'periodo'},
    'estado': {
        'estado', 'estado_nota', 'estado_np', 'estado_nota_pedido', 'estado_cab',
        'estado_documento', 'situacion',
    },
    'observaciones': {'observaciones', 'observacion', 'obs', 'detalle_observaciones'},
    'fecha_nota': {
        'fecha', 'fecha_de_generacion', 'fecha_generacion', 'fecha_nota', 'fecha_emision',
        'fecha_alta', 'fecha_creacion', 'fecha_documento', 'fecha_np', 'fecha_pedido',
    },
    'fecha_estado': {
        'fecha_ultimo_cambio_estado', 'fecha_cambio_estado', 'fecha_estado',
        'fecha_modificacion', 'fecha_actualizacion',
    },
    'area': {
        'area', 'reparticion', 'dependencia', 'oficina', 'oficina_solicitante', 'saf',
        'unidad_ejecutora', 'servicio_administrativo', 'organismo', 'jurisdiccion',
        'direccion', 'sector',
    },
    'solicitante': {'solicitante', 'usuario', 'usuario_solicitante', 'usuario_alta', 'agente', 'responsable'},
    'solicitante_dni': {'solicitante_dni', 'dni_solicitante', 'dni_creador', 'dni_usuario'},
    'solicitante_cuit': {
        'solicitante_cuit', 'cuit_solicitante', 'cuit_creador', 'cuit_usuario',
        'cuit_usuario_alta', 'cuit_agente',
    },
    'descripcion': {'descripcion', 'concepto', 'objeto', 'detalle', 'asunto', 'motivo', 'glosa'},
    'importe': {
        'importe', 'monto', 'total', 'importe_total', 'monto_total', 'monto_estimado',
        'importe_estimado', 'imp_total_estimado', 'importe_total_estimado',
    },
    'expediente': {'expediente', 'nro_expediente', 'expte', 'numero_expediente'},
}


def _formatear_fecha_celda(valor):
    """Convierte datetime/date o número serial de Excel (ej. 46356.0 -> '30/11/2026') a DD/MM/YYYY."""
    if valor is None or valor == '':
        return ''
    if isinstance(valor, datetime):
        return valor.strftime('%d/%m/%Y')
    if isinstance(valor, date):
        return valor.strftime('%d/%m/%Y')
    txt = limpiar_celda(valor)
    if not txt:
        return ''
    # Número serial de fecha de Excel (sistema 1900): ej. 46356 o 46356.0 -> 30/11/2026
    if re.fullmatch(r'\d{5}(?:\.\d+)?', txt):
        try:
            serial = float(txt)
            if 20000 <= serial <= 80000:
                dt = datetime(1899, 12, 30) + timedelta(days=int(serial))
                return dt.strftime('%d/%m/%Y')
        except (ValueError, OverflowError):
            pass
    return txt


def _mapear_columnas(encabezados):
    """Asocia cada campo estándar con el índice de columna encontrado en el encabezado."""
    norm = [_norm_clave_col(h) for h in encabezados]
    mapa = {}
    usados = set()
    for campo, sinonimos in _SINONIMOS_COLUMNAS.items():
        for i, col in enumerate(norm):
            if i not in usados and col in sinonimos:
                mapa[campo] = i
                usados.add(i)
                break
    return mapa, norm


def _buscar_fila_encabezado(filas, max_buscar=40):
    """Ubica automáticamente la fila de encabezados (ej. fila 12 en el reporte de SUAF)."""
    for idx, fila in enumerate(filas[:max_buscar]):
        if not fila:
            continue
        enc = [str(c or '').strip().lstrip('\ufeff') for c in fila]
        mapa, _ = _mapear_columnas(enc)
        if 'nro_nota' in mapa and 'estado' in mapa:
            return idx, enc, mapa
    return None, None, None


def _fila_a_nota(encabezados, valores, mapa):
    def _raw(campo):
        idx = mapa.get(campo)
        if idx is None or idx >= len(valores):
            return None
        return valores[idx]

    def _val(campo):
        v = _raw(campo)
        if v is None:
            return ''
        if isinstance(v, datetime):
            return v.strftime('%d/%m/%Y %H:%M:%S')
        if isinstance(v, date):
            return v.strftime('%d/%m/%Y')
        return limpiar_celda(v)

    nro = _val('nro_nota')
    estado = _val('estado')
    if not nro or not estado:
        return None
    # Descartar posibles filas repetidas de encabezado o totales
    if _norm_clave_col(nro) in _SINONIMOS_COLUMNAS['nro_nota']:
        return None

    ejercicio = _val('ejercicio')
    if not ejercicio:
        m_ej = re.match(r'^(\d{4})[/\-]', nro)
        if m_ej:
            ejercicio = m_ej.group(1)

    usados = set(mapa.values())
    extra = {}
    for i, h in enumerate(encabezados):
        if i not in usados and i < len(valores):
            v = limpiar_celda(valores[i])
            if v:
                extra[str(h).strip()] = v

    imp_raw = _raw('importe')
    if isinstance(imp_raw, (int, float)):
        importe = round(float(imp_raw), 2)
    else:
        imp_txt = limpiar_celda(imp_raw)
        importe = normalizar_monto(imp_txt) if imp_txt else None

    return {
        'nro_nota': nro,
        'ejercicio': ejercicio,
        'estado': estado,
        'observaciones': _val('observaciones'),
        'fecha_nota': _formatear_fecha_celda(_raw('fecha_nota')),
        'fecha_estado': _val('fecha_estado'),
        'area': _val('area'),
        'solicitante': _val('solicitante'),
        'solicitante_dni': _val('solicitante_dni'),
        'solicitante_cuit': _val('solicitante_cuit'),
        'descripcion': _val('descripcion'),
        'importe': importe,
        'expediente': _val('expediente'),
        'datos_extra': extra or None,
    }


def _leer_filas_xls(raw):
    try:
        import xlrd
    except ImportError as e:
        raise ErrorNotasPedido(
            'El archivo es Excel antiguo (.xls) y falta la librería xlrd en el servidor. '
            'Guardalo como .xlsx o .csv, o instalá xlrd>=2.0.1.'
        ) from e
    libro = xlrd.open_workbook(file_contents=raw)
    hoja = libro.sheet_by_index(0)
    filas = []
    for r in range(hoja.nrows):
        fila = []
        for c in range(hoja.ncols):
            celda = hoja.cell(r, c)
            if celda.ctype == xlrd.XL_CELL_DATE:
                dt = xlrd.xldate_as_datetime(celda.value, libro.datemode)
                fila.append(dt)
            else:
                fila.append(celda.value)
        filas.append(fila)
    return filas


def _leer_filas_csv(raw):
    texto = None
    for enc in ('utf-8-sig', 'cp1252', 'latin-1'):
        try:
            texto = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    if texto is None:
        raise ErrorNotasPedido('No se pudo leer la codificación del archivo CSV.')

    mejor_filas = None
    for delim in (',', ';', '\t'):
        filas = list(csv.reader(io.StringIO(texto), delimiter=delim))
        idx, _, _ = _buscar_fila_encabezado(filas)
        if idx is not None:
            return filas
        if mejor_filas is None:
            mejor_filas = filas
    return mejor_filas or []


def _extraer_dni_y_nombre_suaf(valor):
    """
    Extrae (dni, nombre) de un usuario SUAF como 'D30327921-,' o 'D23197735-Olmedo Parry,Amalia'.
    Si no tiene prefijo D+DNI, devuelve (None, texto_limpio).
    """
    txt = limpiar_celda(valor)
    if not txt:
        return None, ''
    m = re.match(r'^D(\d{7,8})(?:\s*-\s*(.*))?$', txt, re.IGNORECASE)
    if m:
        dni = m.group(1)
        nombre = (m.group(2) or '').strip(' ,-')
        return dni, nombre
    if txt.isdigit() and 7 <= len(txt) <= 8:
        return txt, ''
    return None, txt


def _es_reporte_estado_documentos(encabezados):
    """Detecta el reporte de SUAF 'REPORTE ESTADO DE DOCUMENTOS' (historial por documento)."""
    norm = {_norm_clave_col(h) for h in encabezados}
    return (
        'estado' in norm
        and 'fecha' in norm
        and 'usuario' in norm
        and ('numero_documento' in norm or 'nro_documento' in norm)
        and 'importe' not in norm
        and 'imp_total_estimado' not in norm
    )


def _parsear_reporte_estado_documentos(encabezados, datos):
    """
    Consolida el reporte 'REPORTE ESTADO DE DOCUMENTOS' (múltiples filas por nota):
    - Creador (`solicitante_dni` / `solicitante`): USUARIO de la primera fila GENERADO
      (o de la primera fila cronológica si no tiene GENERADO).
    - Estado actual y `fecha_estado`: última fila cronológica de la nota.
    """
    norm = [_norm_clave_col(h) for h in encabezados]
    idx_tipo = norm.index('tipo_documento') if 'tipo_documento' in norm else None
    idx_nro = norm.index('numero_documento') if 'numero_documento' in norm else norm.index('nro_documento')
    idx_est = norm.index('estado')
    idx_fecha = norm.index('fecha')
    idx_usr = norm.index('usuario')

    por_nota = {}
    for orden, fila in enumerate(datos):
        if not fila or not any(str(x or '').strip() for x in fila):
            continue
        if idx_tipo is not None and idx_tipo < len(fila):
            tipo = _norm_texto(fila[idx_tipo])
            if tipo and 'nota de pedido' not in tipo:
                continue
        nro = limpiar_celda(fila[idx_nro]) if idx_nro < len(fila) else ''
        estado = limpiar_celda(fila[idx_est]) if idx_est < len(fila) else ''
        if not nro or not estado:
            continue
        if _norm_clave_col(nro) in _SINONIMOS_COLUMNAS['nro_nota']:
            continue

        raw_fecha = fila[idx_fecha] if idx_fecha < len(fila) else None
        dt_fecha = parsear_fecha_hora(raw_fecha)
        fecha_str = raw_fecha.strftime('%d/%m/%Y %H:%M:%S') if isinstance(raw_fecha, datetime) else limpiar_celda(raw_fecha)
        usuario_raw = limpiar_celda(fila[idx_usr]) if idx_usr < len(fila) else ''
        por_nota.setdefault(nro, []).append((dt_fecha or datetime.min, orden, estado, fecha_str, usuario_raw))

    salida = []
    for nro, eventos in por_nota.items():
        eventos.sort(key=lambda e: (e[0], e[1]))
        primero_gen = next((e for e in eventos if normalizar_estado_np(e[2]) in ESTADOS_GENERADO), eventos[0])
        ultimo = eventos[-1]
        dni, nombre = _extraer_dni_y_nombre_suaf(primero_gen[4])
        m_ej = re.match(r'^(\d{4})[/\-]', nro)
        salida.append({
            'nro_nota': nro,
            'ejercicio': m_ej.group(1) if m_ej else '',
            'estado': ultimo[2],
            'observaciones': '',
            'fecha_nota': '',
            'fecha_estado': ultimo[3],
            'area': '',
            'solicitante': nombre,
            'solicitante_dni': dni or '',
            'solicitante_cuit': '',
            'descripcion': '',
            'importe': None,
            'expediente': '',
            'datos_extra': None,
        })
    return salida


def parsear_archivo_notas(fuente, nombre_archivo=''):
    """
    Lee un reporte de Notas de Pedido en formato .xlsx, .xls o .csv (detecta por firma binaria
    y extensión) y ubica automáticamente la fila de encabezados (ej. fila 12 en SUAF).
    """
    nombre_lower = (nombre_archivo or '').lower()
    if isinstance(fuente, (bytes, bytearray)):
        raw = bytes(fuente)
    else:
        raw = fuente.read()

    if not raw:
        raise ErrorNotasPedido('El archivo está vacío.')

    if raw[:4] == b'PK\x03\x04' or (nombre_lower.endswith('.xlsx') and raw[:4] != b'\xd0\xcf\x11\xe0'):
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        ws = wb.active
        filas_iter = list(ws.iter_rows(values_only=True))
        wb.close()
    elif raw[:4] == b'\xd0\xcf\x11\xe0' or nombre_lower.endswith('.xls'):
        filas_iter = _leer_filas_xls(raw)
    else:
        filas_iter = _leer_filas_csv(raw)

    if not filas_iter:
        raise ErrorNotasPedido('El archivo no tiene filas.')

    idx_enc, encabezados, mapa = _buscar_fila_encabezado(filas_iter)
    if idx_enc is None:
        muestra = [str(c or '').strip() for c in (filas_iter[0] or []) if str(c or '').strip()][:8]
        raise ErrorNotasPedido(
            'No encontré la fila de encabezados con N° de Nota de Pedido y Estado '
            f'(se buscaron las primeras 40 filas). Primera fila: {", ".join(muestra)}'
        )

    datos = filas_iter[idx_enc + 1:]
    if _es_reporte_estado_documentos(encabezados):
        notas = _parsear_reporte_estado_documentos(encabezados, datos)
    else:
        notas = []
        for fila in datos:
            if not fila or not any(str(x or '').strip() for x in fila):
                continue
            nota = _fila_a_nota(encabezados, fila, mapa)
            if nota:
                notas.append(nota)
    if not notas:
        raise ErrorNotasPedido('No se encontraron filas válidas con número de nota y estado.')
    return notas


def normalizar_notas_json(lista):
    """Normaliza una lista de dicts enviada por el bot vía JSON."""
    if not isinstance(lista, list):
        raise ErrorNotasPedido('El campo "notas" debe ser una lista.')
    salida = []
    for item in lista:
        if not isinstance(item, dict):
            continue
        # Permitir también claves con sinónimos (por si el bot manda encabezados crudos de SUAF).
        claves = list(item.keys())
        valores = [item[k] for k in claves]
        mapa, _ = _mapear_columnas(claves)
        nota = _fila_a_nota(claves, valores, mapa)
        if nota:
            if isinstance(item.get('datos_extra'), dict):
                base_extra = nota.get('datos_extra') or {}
                base_extra.update(item['datos_extra'])
                nota['datos_extra'] = base_extra
            if item.get('importe') is not None and isinstance(item.get('importe'), (int, float)):
                nota['importe'] = round(float(item['importe']), 2)
            salida.append(nota)
    return salida


# ============================================================
# Persistencia y sincronización
# ============================================================

def _guardar_sistema(cx, clave, valor):
    stmt = db.dialect_insert(cx, db.sistema).values(clave=clave, valor=valor).on_conflict_do_update(
        index_elements=['clave'],
        set_={'valor': valor},
    )
    cx.execute(stmt)


def _leer_sistema(clave, defecto=None):
    with db.engine.connect() as cx:
        fila = cx.execute(select(db.sistema.c.valor).where(db.sistema.c.clave == clave)).first()
    return fila.valor if fila else defecto


def sincronizar_notas(notas, origen='bot', nombre_archivo=None):
    """
    Inserta o actualiza notas en `notas_de_pedido`.
    - Si la nota es nueva: fija `fecha_ultimo_cambio_estado` (del reporte o ahora_ar) y registra historial.
    - Si ya existe y cambió `estado_norm`: actualiza `fecha_ultimo_cambio_estado = ahora_ar()` y registra historial.
    - Si ya existe y NO cambió el estado: conserva intacta `fecha_ultimo_cambio_estado`.
    - Nunca borra observaciones ya guardadas si el nuevo reporte las trae vacías.
    """
    ahora = db.ahora_ar()
    t = db.notas_de_pedido
    h = db.notas_pedido_historial

    # Deduplicar por nro_nota dentro del mismo lote (gana la última aparición)
    por_nro = {}
    for n in notas:
        nro = str(n.get('nro_nota') or '').strip()
        estado = str(n.get('estado') or '').strip()
        if not nro or not estado:
            continue
        por_nro[nro] = n

    if not por_nro:
        raise ErrorNotasPedido('No hay notas de pedido válidas para sincronizar.')

    nuevas = actualizadas = sin_cambios = cambios_estado = 0
    lote_inserts = []
    lote_hist = []
    with db.engine.begin() as cx:
        existentes = {
            row['nro_nota']: dict(row)
            for row in cx.execute(select(t).where(t.c.nro_nota.in_(list(por_nro.keys())))).mappings()
        }
        dnis_buscar = set()
        dnis_por_nro = {}
        nombres_por_nro = {}
        for nro, n in por_nro.items():
            dni_raw = _normalizar_dni(n.get('solicitante_dni')) if n.get('solicitante_dni') else None
            dni_sol, nombre_sol = _extraer_dni_y_nombre_suaf(n.get('solicitante'))
            dni = dni_raw or dni_sol
            if dni:
                dnis_buscar.add(dni)
                dnis_por_nro[nro] = dni
            if nombre_sol:
                nombres_por_nro[nro] = nombre_sol

        contactos_por_dni = {}
        if dnis_buscar:
            s_t = db.solicitantes_notas
            for row in cx.execute(select(s_t).where(s_t.c.dni.in_(list(dnis_buscar)))).mappings():
                contactos_por_dni[row['dni']] = dict(row)

        for nro, n in por_nro.items():
            estado = str(n['estado']).strip()
            estado_norm = normalizar_estado_np(estado)
            obs_nueva = str(n.get('observaciones') or '').strip()
            fecha_est_reporte = parsear_fecha_hora(n.get('fecha_estado'))
            extra_json = db.a_json(n['datos_extra']) if n.get('datos_extra') else None
            importe_nuevo = float(n['importe']) if n.get('importe') is not None else None
            prev = existentes.get(nro)

            cuit_solicitante = normalizar_cuit(n.get('solicitante_cuit')) if n.get('solicitante_cuit') else None
            solicitante_txt = ''
            dni_nota = dnis_por_nro.get(nro)
            contacto = contactos_por_dni.get(dni_nota) if dni_nota else None
            if contacto:
                if not cuit_solicitante:
                    cuit_solicitante = contacto['cuit']
                solicitante_txt = f"{contacto['apellido']}, {contacto['nombre']}".strip(', ')
            elif dni_nota:
                solicitante_txt = dni_nota
            elif nombres_por_nro.get(nro):
                solicitante_txt = nombres_por_nro[nro]

            if prev is None:
                fecha_cambio = fecha_est_reporte or ahora
                lote_inserts.append({
                    'nro_nota': nro,
                    'ejercicio': str(n.get('ejercicio') or ''),
                    'estado': estado,
                    'estado_norm': estado_norm,
                    'fecha_ultimo_cambio_estado': fecha_cambio,
                    'observaciones': obs_nueva,
                    'observaciones_completas': bool(obs_nueva),
                    'fecha_nota': str(n.get('fecha_nota') or ''),
                    'area': str(n.get('area') or ''),
                    'solicitante': solicitante_txt,
                    'solicitante_cuit': cuit_solicitante,
                    'descripcion': str(n.get('descripcion') or ''),
                    'importe': importe_nuevo,
                    'expediente': str(n.get('expediente') or ''),
                    'datos_extra': extra_json,
                    'primera_vez_vista': ahora,
                    'ultima_actualizacion': ahora,
                })
                lote_hist.append({
                    'nro_nota': nro,
                    'estado_anterior': None,
                    'estado_nuevo': estado,
                    'fecha': fecha_cambio,
                    'origen': origen,
                })
                nuevas += 1
            else:
                cambio = prev['estado_norm'] != estado_norm
                valores = {}
                if prev['estado'] != estado or cambio:
                    valores['estado'] = estado
                    valores['estado_norm'] = estado_norm
                for campo in ('ejercicio', 'fecha_nota', 'area', 'descripcion', 'expediente'):
                    v = str(n.get(campo) or '').strip()
                    if v and (prev.get(campo) or '') != v:
                        valores[campo] = v
                if solicitante_txt and (prev.get('solicitante') or '') != solicitante_txt:
                    valores['solicitante'] = solicitante_txt
                if cuit_solicitante and prev.get('solicitante_cuit') != cuit_solicitante:
                    valores['solicitante_cuit'] = cuit_solicitante
                if importe_nuevo is not None and prev.get('importe') != importe_nuevo:
                    valores['importe'] = importe_nuevo
                if extra_json is not None and prev.get('datos_extra') != extra_json:
                    valores['datos_extra'] = extra_json
                if obs_nueva and ((prev.get('observaciones') or '') != obs_nueva or not prev.get('observaciones_completas')):
                    valores['observaciones'] = obs_nueva
                    valores['observaciones_completas'] = True
                if cambio:
                    fecha_cambio = fecha_est_reporte or ahora
                    valores['fecha_ultimo_cambio_estado'] = fecha_cambio
                    valores['ultima_alerta_generado'] = None
                    valores['ultima_alerta_a_autorizar'] = None
                    valores['ultima_alerta_anular'] = None
                    obs_prev = str(prev.get('observaciones') or '').strip()
                    if (
                        not obs_nueva
                        and estado_norm not in ESTADOS_INACTIVOS
                        and (obs_prev in ('', '-') or es_banner_suaf(obs_prev))
                    ):
                        valores['observaciones'] = ''
                        valores['observaciones_completas'] = False
                    lote_hist.append({
                        'nro_nota': nro,
                        'estado_anterior': prev['estado'],
                        'estado_nuevo': estado,
                        'fecha': fecha_cambio,
                        'origen': origen,
                    })
                    cambios_estado += 1

                if valores:
                    valores['ultima_actualizacion'] = ahora
                    cx.execute(update(t).where(t.c.nro_nota == nro).values(**valores))
                    actualizadas += 1
                else:
                    sin_cambios += 1

        if lote_inserts:
            for i in range(0, len(lote_inserts), 500):
                cx.execute(t.insert(), lote_inserts[i:i + 500])
        if lote_hist:
            for i in range(0, len(lote_hist), 500):
                cx.execute(h.insert(), lote_hist[i:i + 500])

        meta_sync = {
            'fecha': ahora.isoformat(timespec='seconds'),
            'origen': origen,
            'archivo': nombre_archivo or '',
            'procesadas': len(por_nro),
            'nuevas': nuevas,
            'actualizadas': actualizadas,
            'sin_cambios': sin_cambios,
            'cambios_estado': cambios_estado,
        }
        _guardar_sistema(cx, CLAVE_ULTIMA_SYNC, db.a_json(meta_sync))

    logger.info(
        'Sync Notas de Pedido (%s): %d procesadas (%d nuevas, %d actualizadas, %d sin cambios, %d cambios de estado)',
        origen, len(por_nro), nuevas, actualizadas, sin_cambios, cambios_estado,
    )
    return meta_sync


def notas_sin_observaciones(incluir_vacias=False, solo_activas=False):
    """Lista las notas de pedido a las que el bot todavía debe copiarles las observaciones.
    Prioriza P/AUTORIZAR y AUTORIZADO primero, luego las más recientes por número."""
    t = db.notas_de_pedido
    with db.engine.connect() as cx:
        q = select(t.c.nro_nota, t.c.ejercicio, t.c.estado, t.c.estado_norm, t.c.fecha_nota, t.c.area)
        if incluir_vacias:
            q = q.where((t.c.observaciones_completas.is_(False)) | (t.c.observaciones == ''))
        else:
            q = q.where(t.c.observaciones_completas.is_(False))
        filas = [dict(f) for f in cx.execute(q).mappings().all()]

    if solo_activas:
        filas = [f for f in filas if f['estado_norm'] not in ESTADOS_INACTIVOS]

    def _prioridad(f):
        cat = clasificar_estado(f['estado_norm'])
        if cat == 'a_autorizar':
            p = 0
        elif cat == 'autorizado':
            p = 1
        elif f['estado_norm'] not in ESTADOS_INACTIVOS:
            p = 2
        else:
            p = 3
        return (p, f['nro_nota'])

    # Ordenar por prioridad ascendente y dentro de cada grupo las notas más nuevas primero
    filas.sort(key=lambda f: f['nro_nota'], reverse=True)
    filas.sort(key=lambda f: _prioridad(f)[0])
    return [{k: f[k] for k in ('nro_nota', 'ejercicio', 'estado', 'fecha_nota', 'area')} for f in filas]


def actualizar_observaciones(items, origen='bot'):
    """Actualiza el campo `observaciones` de una o varias notas y marca `observaciones_completas=True`."""
    if isinstance(items, dict):
        items = [items]
    if not isinstance(items, list):
        raise ErrorNotasPedido('Formato inválido para observaciones.')

    ahora = db.ahora_ar()
    t = db.notas_de_pedido
    actualizadas = 0
    no_encontradas = []
    with db.engine.begin() as cx:
        for it in items:
            if not isinstance(it, dict):
                continue
            nro = str(it.get('nro_nota') or '').strip()
            if not nro:
                continue
            obs = str(it.get('observaciones') or '').replace('\xa0', ' ').strip()
            completa = bool(it.get('observaciones_completas', True))
            if es_banner_suaf(obs):
                obs = '-'
            elif completa and not obs and str(origen or '').lower().startswith('bot'):
                obs = '-'
            res = cx.execute(
                update(t).where(t.c.nro_nota == nro).values(
                    observaciones=obs,
                    observaciones_completas=completa,
                    ultima_actualizacion=ahora,
                )
            )
            if res.rowcount:
                actualizadas += 1
            else:
                no_encontradas.append(nro)
    logger.info('Observaciones actualizadas por %s: %d ok, %d no encontradas',
                origen, actualizadas, len(no_encontradas))
    return {'actualizadas': actualizadas, 'no_encontradas': no_encontradas}


def sanear_observaciones_banner():
    """
    Re-encola para el bot (observaciones='', observaciones_completas=False) las notas
    que hayan guardado por error el banner BIENVENIDO/Advertencia de SUAF.
    Además, una sola vez (np_reencolar_banner_v1), re-encola las filas convertidas
    previamente a '-' para que el bot corregido verifique si tienen observaciones reales.
    """
    ahora = db.ahora_ar()
    t = db.notas_de_pedido
    with db.engine.begin() as cx:
        ya_reencolo_guion = cx.execute(
            select(db.sistema.c.valor).where(db.sistema.c.clave == CLAVE_REENCOLAR_BANNER)
        ).first() is not None

        candidatas = cx.execute(
            select(t.c.nro_nota, t.c.observaciones).where(
                t.c.observaciones.ilike('%BIENVENIDO:%')
                | t.c.observaciones.ilike('%Advertencia! Usted%')
                | (t.c.observaciones == '-')
            )
        ).all()

        nros = []
        for r in candidatas:
            obs = str(r.observaciones or '').strip()
            if es_banner_suaf(obs) or (not ya_reencolo_guion and obs == '-'):
                nros.append(r.nro_nota)

        if nros:
            cx.execute(
                update(t).where(t.c.nro_nota.in_(nros)).values(
                    observaciones='',
                    observaciones_completas=False,
                    ultima_actualizacion=ahora,
                )
            )
        if not ya_reencolo_guion:
            _guardar_sistema(cx, CLAVE_REENCOLAR_BANNER, '1')
    if nros:
        logger.info('Re-encoladas %d observaciones afectadas por banner SUAF para re-lectura del bot', len(nros))
    return len(nros)


def obtener_historial_nota(nro_nota):
    h = db.notas_pedido_historial
    with db.engine.connect() as cx:
        filas = cx.execute(
            select(h).where(h.c.nro_nota == nro_nota).order_by(h.c.fecha.desc(), h.c.id.desc())
        ).mappings().all()
    return [{
        'estado_anterior': f['estado_anterior'],
        'estado_nuevo': f['estado_nuevo'],
        'fecha': f['fecha'].strftime('%d/%m/%Y %H:%M') if f['fecha'] else '',
        'origen': f['origen'] or '',
    } for f in filas]


def _serializar_nota(f, ahora, correos_por_cuit=None):
    alerta, dias = tipo_alerta(f['estado_norm'], f['fecha_ultimo_cambio_estado'], ahora)
    extra = db.de_json(f.get('datos_extra'), {}) or {}
    abierta = ''
    for k, v in extra.items():
        if _norm_clave_col(k) == 'abierta':
            abierta = str(v)
            break
    cuit_sol = f.get('solicitante_cuit') or ''
    mail_sol = (correos_por_cuit or {}).get(cuit_sol, '') if cuit_sol else ''
    return {
        'nro_nota': f['nro_nota'],
        'ejercicio': f['ejercicio'] or '',
        'estado': f['estado'],
        'estado_norm': f['estado_norm'],
        'categoria': clasificar_estado(f['estado_norm']),
        'fecha_ultimo_cambio_estado': (
            f['fecha_ultimo_cambio_estado'].strftime('%d/%m/%Y %H:%M')
            if f['fecha_ultimo_cambio_estado'] else ''
        ),
        'fecha_ultimo_cambio_iso': (
            f['fecha_ultimo_cambio_estado'].isoformat(timespec='seconds')
            if f['fecha_ultimo_cambio_estado'] else ''
        ),
        'dias_habiles': round(dias, 1),
        'alerta': alerta,
        'observaciones': f['observaciones'] or '',
        'observaciones_completas': bool(f['observaciones_completas']),
        'fecha_nota': f['fecha_nota'] or '',
        'area': f['area'] or '',
        'solicitante': f['solicitante'] or '',
        'solicitante_cuit': cuit_sol,
        'solicitante_mail': mail_sol,
        'descripcion': f['descripcion'] or '',
        'importe': f['importe'],
        'expediente': f['expediente'] or '',
        'abierta': abierta,
        'ultima_actualizacion': (
            f['ultima_actualizacion'].strftime('%d/%m/%Y %H:%M')
            if f['ultima_actualizacion'] else ''
        ),
        'ultima_alerta_generado': (
            f['ultima_alerta_generado'].strftime('%d/%m/%Y %H:%M')
            if f.get('ultima_alerta_generado') else ''
        ),
        'ultima_alerta_a_autorizar': (
            f['ultima_alerta_a_autorizar'].strftime('%d/%m/%Y %H:%M')
            if f['ultima_alerta_a_autorizar'] else ''
        ),
        'ultima_alerta_anular': (
            f['ultima_alerta_anular'].strftime('%d/%m/%Y %H:%M')
            if f['ultima_alerta_anular'] else ''
        ),
    }


def listar_notas(estado=None, alerta=None, sin_obs=False, busqueda=None, ahora=None):
    ahora = ahora or db.ahora_ar()
    t = db.notas_de_pedido
    s_t = db.solicitantes_notas
    with db.engine.connect() as cx:
        filas = cx.execute(
            select(t).order_by(t.c.fecha_ultimo_cambio_estado.asc(), t.c.nro_nota.asc())
        ).mappings().all()
        correos_por_cuit = {
            row['cuit']: row['mail']
            for row in cx.execute(select(s_t.c.cuit, s_t.c.mail)).mappings().all()
        }

    todas = [_serializar_nota(f, ahora, correos_por_cuit) for f in filas]
    resumen = {
        'total': len(todas),
        'generado': sum(1 for n in todas if n['categoria'] == 'generado'),
        'alerta_generado': sum(1 for n in todas if n['alerta'] == 'generado'),
        'a_autorizar': sum(1 for n in todas if n['categoria'] == 'a_autorizar'),
        'alerta_a_autorizar': sum(1 for n in todas if n['alerta'] == 'a_autorizar'),
        'autorizado': sum(1 for n in todas if n['categoria'] == 'autorizado'),
        'alerta_anular': sum(1 for n in todas if n['alerta'] == 'anular'),
        'sin_observaciones': sum(1 for n in todas if not n['observaciones_completas']),
        'sin_mail': sum(1 for n in todas if not n['solicitante_mail']),
    }
    estados_disponibles = sorted({n['estado'] for n in todas if n['estado']})

    filtradas = todas
    if estado:
        est_norm = normalizar_estado_np(estado)
        filtradas = [n for n in filtradas if n['estado_norm'] == est_norm]
    if alerta == 'generado':
        filtradas = [n for n in filtradas if n['alerta'] == 'generado']
    elif alerta == 'a_autorizar':
        filtradas = [n for n in filtradas if n['alerta'] == 'a_autorizar']
    elif alerta == 'anular':
        filtradas = [n for n in filtradas if n['alerta'] == 'anular']
    elif alerta == 'todas':
        filtradas = [n for n in filtradas if n['alerta'] is not None]
    if sin_obs:
        filtradas = [n for n in filtradas if not n['observaciones_completas']]
    if busqueda:
        q = _norm_texto(busqueda)
        filtradas = [
            n for n in filtradas
            if any(q in _norm_texto(n[c]) for c in (
                'nro_nota', 'estado', 'area', 'solicitante', 'descripcion', 'observaciones', 'expediente'
            ))
        ]

    # Ordenar primero las que tienen alerta (anular -> a_autorizar -> generado), luego mayor antigüedad.
    prioridad = {'anular': 0, 'a_autorizar': 1, 'generado': 2, None: 3}
    filtradas.sort(key=lambda n: (prioridad[n['alerta']], -n['dias_habiles'], n['nro_nota']))

    return {
        'notas': filtradas,
        'resumen': resumen,
        'estados': estados_disponibles,
        'ultima_sync': db.de_json(_leer_sistema(CLAVE_ULTIMA_SYNC), None),
        'destinatarios': obtener_destinatarios(),
        'smtp': estado_smtp(),
        'bot_configurado': bool(os.environ.get('BOT_API_KEY', '').strip()),
    }


# ============================================================
# Configuración de destinatarios y alertas por mail (SMTP)
# ============================================================

def obtener_destinatarios():
    raw = _leer_sistema(CLAVE_DESTINATARIOS, '') or ''
    return [e.strip() for e in re.split(r'[,;\n]+', raw) if e.strip()]


def guardar_destinatarios(texto, usuario):
    lista = []
    vistos = set()
    for parte in re.split(r'[,;\n]+', str(texto or '')):
        email = parte.strip().lower()
        if not email:
            continue
        if not _RE_EMAIL.match(email):
            raise ErrorNotasPedido(f'Dirección de correo no válida: "{email}".')
        if email not in vistos:
            vistos.add(email)
            lista.append(email)
    with db.engine.begin() as cx:
        _guardar_sistema(cx, CLAVE_DESTINATARIOS, ', '.join(lista))
    logger.info('%s actualizó destinatarios de alertas NP (%d correos)', usuario, len(lista))
    return lista


def _validar_solicitante(item):
    if not isinstance(item, dict):
        raise ErrorNotasPedido('Cada solicitante debe ser un objeto.')
    cuit = normalizar_cuit(item.get('cuit'))
    if not cuit:
        raise ErrorNotasPedido('Falta el CUIT del solicitante.')
    dni = _normalizar_dni(item.get('dni'))
    nombre = str(item.get('nombre') or '').strip()
    apellido = str(item.get('apellido') or '').strip()
    mail = str(item.get('mail') or '').strip().lower()
    if not nombre or not apellido:
        raise ErrorNotasPedido('El nombre y el apellido del solicitante son obligatorios.')
    if len(nombre) > 120 or len(apellido) > 120:
        raise ErrorNotasPedido('El nombre y el apellido no pueden superar 120 caracteres.')
    if len(mail) > 254 or not _RE_EMAIL.match(mail):
        raise ErrorNotasPedido('La dirección de mail del solicitante no es válida.')
    return {'cuit': cuit, 'dni': dni, 'nombre': nombre, 'apellido': apellido, 'mail': mail}


def guardar_solicitantes(solicitantes, usuario):
    """Crea o actualiza solicitantes por CUIT; acepta un objeto o una lista."""
    if isinstance(solicitantes, dict):
        solicitantes = [solicitantes]
    if not isinstance(solicitantes, list) or not solicitantes:
        raise ErrorNotasPedido('Enviá un solicitante o una lista de solicitantes.')
    filas = [_validar_solicitante(item) for item in solicitantes]
    t = db.solicitantes_notas
    try:
        with db.engine.begin() as cx:
            for fila in filas:
                stmt = db.dialect_insert(cx, t).values(**fila).on_conflict_do_update(
                    index_elements=['cuit'],
                    set_={k: v for k, v in fila.items() if k != 'cuit'},
                )
                cx.execute(stmt)
                if fila.get('dni'):
                    cx.execute(
                        update(db.notas_de_pedido)
                        .where(
                            (db.notas_de_pedido.c.solicitante.in_([fila['dni'], f"DNI {fila['dni']}"]))
                            & (db.notas_de_pedido.c.solicitante_cuit.is_(None))
                        )
                        .values(
                            solicitante_cuit=fila['cuit'],
                            solicitante=f"{fila['apellido']}, {fila['nombre']}".strip(', '),
                        )
                    )
    except IntegrityError as e:
        raise ErrorNotasPedido('El DNI ya está registrado con otro CUIT.') from e
    logger.info('%s guardó %d solicitante/s de Notas de Pedido', usuario, len(filas))
    return filas


def listar_solicitantes():
    with db.engine.connect() as cx:
        filas = cx.execute(
            select(db.solicitantes_notas).order_by(
                db.solicitantes_notas.c.apellido, db.solicitantes_notas.c.nombre
            )
        ).mappings().all()
    return [dict(fila) for fila in filas]


def eliminar_solicitante(cuit, usuario):
    """Elimina un solicitante del padrón por CUIT."""
    cuit_norm = normalizar_cuit(cuit)
    if not cuit_norm:
        raise ErrorNotasPedido('CUIT inválido.')
    t = db.solicitantes_notas
    with db.engine.begin() as cx:
        res = cx.execute(t.delete().where(t.c.cuit == cuit_norm))
    if not res.rowcount:
        raise ErrorNotasPedido(f'No se encontró un contacto con CUIT {cuit_norm}.')
    logger.info('%s eliminó solicitante CUIT %s', usuario, cuit_norm)
    return cuit_norm


def sembrar_solicitante_inicial():
    """Carga el contacto inicial del padrón una sola vez (si aún no se sembró)."""
    with db.engine.begin() as cx:
        ya = cx.execute(
            select(db.sistema.c.valor).where(db.sistema.c.clave == CLAVE_PADRON_INICIAL)
        ).first()
        if ya is not None:
            return False
        _guardar_sistema(cx, CLAVE_PADRON_INICIAL, '1')
    guardar_solicitantes([{
        'cuit': '20389871258',
        'dni': '38987125',
        'nombre': 'Santiago',
        'apellido': 'Apostoli',
        'mail': 'santiapostoli95@gmail.com',
    }], usuario='sistema_inicial')
    return True


def importar_solicitantes_archivo(fuente, nombre_archivo, usuario):
    """Importa solicitantes desde un archivo .xlsx, .xls o .csv con columnas CUIT, DNI, Nombre, Apellido y Mail."""
    nombre_lower = (nombre_archivo or '').lower()
    raw = bytes(fuente) if isinstance(fuente, (bytes, bytearray)) else fuente.read()
    if not raw:
        raise ErrorNotasPedido('El archivo está vacío.')

    alias = {
        'cuit': {'cuit', 'cuil', 'cuit_cuil'},
        'dni': {'dni', 'documento', 'nro_documento'},
        'nombre': {'nombre', 'nombres'},
        'apellido': {'apellido', 'apellidos'},
        'mail': {'mail', 'email', 'correo', 'e_mail'},
    }

    def _buscar_enc_padron(lista_filas):
        for i, fila in enumerate(lista_filas[:20]):
            norm = [_norm_clave_col(c) for c in (fila or [])]
            m = {}
            for campo, sin in alias.items():
                for j, col in enumerate(norm):
                    if col in sin and campo not in m:
                        m[campo] = j
                        break
            if 'cuit' in m and 'mail' in m and ('nombre' in m or 'apellido' in m):
                return i, m
        return None, {}

    if raw[:4] == b'PK\x03\x04' or (nombre_lower.endswith('.xlsx') and raw[:4] != b'\xd0\xcf\x11\xe0'):
        wb = load_workbook(io.BytesIO(raw), read_only=True, data_only=True)
        ws = wb.active
        filas = list(ws.iter_rows(values_only=True))
        wb.close()
        idx_enc, mapa = _buscar_enc_padron(filas)
    elif raw[:4] == b'\xd0\xcf\x11\xe0' or nombre_lower.endswith('.xls'):
        filas = _leer_filas_xls(raw)
        idx_enc, mapa = _buscar_enc_padron(filas)
    else:
        texto = None
        for enc in ('utf-8-sig', 'cp1252', 'latin-1'):
            try:
                texto = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if texto is None:
            raise ErrorNotasPedido('No se pudo leer la codificación del archivo CSV.')
        filas, idx_enc, mapa = [], None, {}
        for delim in (',', ';', '\t'):
            cand = list(csv.reader(io.StringIO(texto), delimiter=delim))
            idx_enc, mapa = _buscar_enc_padron(cand)
            if idx_enc is not None:
                filas = cand
                break

    if not filas and idx_enc is None:
        raise ErrorNotasPedido('El archivo debe tener encabezados: CUIT, DNI, Nombre, Apellido y Mail.')
    if idx_enc is None:
        raise ErrorNotasPedido('El archivo debe tener encabezados: CUIT, DNI, Nombre, Apellido y Mail.')

    items = []
    for fila in filas[idx_enc + 1:]:
        if not fila or not any(str(x or '').strip() for x in fila):
            continue
        def _c(campo):
            j = mapa.get(campo)
            if j is None or j >= len(fila) or fila[j] is None:
                return ''
            v = fila[j]
            if isinstance(v, float) and v.is_integer():
                return str(int(v))
            return limpiar_celda(v)
        cuit = _c('cuit')
        if not cuit:
            continue
        items.append({
            'cuit': cuit,
            'dni': _c('dni'),
            'nombre': _c('nombre'),
            'apellido': _c('apellido'),
            'mail': _c('mail'),
        })
    if not items:
        raise ErrorNotasPedido('No se encontraron filas válidas para importar.')
    guardados = guardar_solicitantes(items, usuario)
    return len(guardados)


def notas_con_destinatario():
    """Devuelve notas cuyo CUIT de creador coincide con un contacto del padrón."""
    notas = db.notas_de_pedido
    contactos = db.solicitantes_notas
    with db.engine.connect() as cx:
        filas_notas = cx.execute(
            select(notas.c.nro_nota, notas.c.estado, notas.c.solicitante_cuit)
            .where(notas.c.solicitante_cuit.is_not(None))
            .order_by(notas.c.nro_nota)
        ).mappings().all()
    cuits = {fila['solicitante_cuit'] for fila in filas_notas}
    if not cuits:
        return []
    with db.engine.connect() as cx:
        filas_contactos = cx.execute(
            select(contactos).where(contactos.c.cuit.in_(cuits))
        ).mappings().all()
    por_cuit = {fila['cuit']: dict(fila) for fila in filas_contactos}
    return [
        {
            'nro_nota': fila['nro_nota'],
            'estado': fila['estado'],
            'solicitante_cuit': fila['solicitante_cuit'],
            **{k: por_cuit[fila['solicitante_cuit']][k] for k in ('dni', 'nombre', 'apellido', 'mail')},
        }
        for fila in filas_notas if fila['solicitante_cuit'] in por_cuit
    ]


def estado_smtp():
    host = os.environ.get('SMTP_HOST', '').strip()
    user = os.environ.get('SMTP_USER', '').strip()
    pwd = os.environ.get('SMTP_PASS', '').strip()
    port = os.environ.get('SMTP_PORT', '587').strip() or '587'
    remitente = os.environ.get('SMTP_FROM', '').strip() or user
    return {
        'configurado': bool(host and user and pwd),
        'host': host,
        'puerto': port,
        'remitente': remitente,
    }


def _enviar_smtp(destinatarios, asunto, cuerpo_texto, cuerpo_html):
    host = os.environ.get('SMTP_HOST', '').strip()
    user = os.environ.get('SMTP_USER', '').strip()
    pwd = os.environ.get('SMTP_PASS', '').strip()
    port = int(os.environ.get('SMTP_PORT', '587').strip() or '587')
    remitente = os.environ.get('SMTP_FROM', '').strip() or user
    usar_tls = os.environ.get('SMTP_TLS', '1').strip() not in ('0', 'false', 'False', 'no')

    if not (host and user and pwd):
        raise ErrorNotasPedido(
            'SMTP no configurado en el servidor (definí SMTP_HOST, SMTP_USER y SMTP_PASS en Render).'
        )

    msg = EmailMessage()
    msg['Subject'] = asunto
    msg['From'] = remitente
    msg['To'] = ', '.join(destinatarios)
    msg.set_content(cuerpo_texto)
    msg.add_alternative(cuerpo_html, subtype='html')

    if port == 465:
        with smtplib.SMTP_SSL(host, port, timeout=30) as srv:
            srv.login(user, pwd)
            srv.send_message(msg)
    else:
        with smtplib.SMTP(host, port, timeout=30) as srv:
            if usar_tls:
                srv.starttls()
            srv.login(user, pwd)
            srv.send_message(msg)


def _armar_correo(tipo, notas, ahora):
    n = len(notas)
    if tipo == 'anular':
        asunto = f"[Gatekeeper] ANULAR: {n} nota(s) de pedido en 'Autorizado' hace más de 10 días hábiles"
        intro = (
            f"Las siguientes {n} nota(s) de pedido llevan más de 10 días hábiles en estado "
            "'Autorizado' y deben revisarse/anularse:"
        )
        color = '#c62828'
    elif tipo == 'generado':
        asunto = f"[Gatekeeper] Alerta: {n} nota(s) de pedido en 'Generado' hace más de 5 días hábiles"
        intro = (
            f"Las siguientes {n} nota(s) de pedido llevan más de 5 días hábiles en estado 'Generado':"
        )
        color = '#0369a1'
    else:
        asunto = f"[Gatekeeper] Alerta: {n} nota(s) de pedido en 'P/Autorizar' hace más de 5 días hábiles"
        intro = (
            f"Las siguientes {n} nota(s) de pedido llevan más de 5 días hábiles en estado 'P/Autorizar':"
        )
        color = '#b45309'

    lineas_txt = [intro, '']
    filas_html = []
    for it in notas:
        imp = f"${it['importe']:,.2f}" if it['importe'] is not None else '—'
        obs = it['observaciones'] or '(sin observaciones)'
        ref = it['expediente'] or it['area'] or '—'
        sol = it.get('solicitante') or '—'
        lineas_txt.append(
            f"- NP {it['nro_nota']} ({it['fecha_nota'] or '—'}) | {it['estado']} | Cambio: {it['fecha_ultimo_cambio_estado']} "
            f"({it['dias_habiles']} días hábiles) | Solicitante: {sol} | Expte: {ref} | Importe: {imp} | Obs: {obs}"
        )
        filas_html.append(
            '<tr>'
            f"<td style='padding:6px 8px;border:1px solid #ddd;font-family:monospace'><b>{html.escape(it['nro_nota'])}</b></td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd'>{html.escape(it['fecha_nota'] or '—')}</td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd'>{html.escape(it['estado'])}</td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd'>{html.escape(it['fecha_ultimo_cambio_estado'])}</td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd;text-align:right'><b>{it['dias_habiles']}</b></td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd'>{html.escape(sol)}</td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd;font-family:monospace'>{html.escape(ref)}</td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd;text-align:right'>{html.escape(imp)}</td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd'>{html.escape(obs)}</td>"
            '</tr>'
        )

    cuerpo_html = (
        '<html><body style="font-family:Arial,sans-serif;color:#222">'
        f'<h3 style="color:{color}">{html.escape(asunto)}</h3>'
        f'<p>{html.escape(intro)}</p>'
        '<table style="border-collapse:collapse;width:100%;font-size:13px">'
        '<thead><tr style="background:#1a5f7a;color:#fff">'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:left">N° Nota</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:left">Generación</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:left">Estado</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:left">Último cambio</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:right">Días hábiles</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:left">Solicitante</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:left">N° Expediente</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:right">Importe</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:left">Observaciones</th>'
        '</tr></thead><tbody>'
        + ''.join(filas_html)
        + '</tbody></table>'
        f'<p style="color:#666;font-size:12px;margin-top:16px">Generado por Gatekeeper el {ahora:%d/%m/%Y %H:%M} (hora Argentina).</p>'
        '</body></html>'
    )
    return asunto, '\n'.join(lineas_txt), cuerpo_html


def _armar_correo_individual(notas, ahora):
    n = len(notas)
    nombre = next((it.get('solicitante') for it in notas if it.get('solicitante')), '')
    asunto = f"[Gatekeeper] Recordatorio: tenés {n} nota(s) de pedido demorada(s)"
    saludo = f"Hola {nombre}," if nombre else "Hola,"
    intro = (
        f"{saludo} las siguientes {n} nota(s) de pedido a tu nombre superaron el plazo de seguimiento:"
    )
    ordenadas = sorted(notas, key=lambda it: (-int(it.get('dias_habiles') or 0), it.get('nro_nota') or ''))
    lineas_txt = [intro, '']
    filas_html = []
    for it in ordenadas:
        lineas_txt.append(
            f"- NP {it['nro_nota']} | Estado: {it['estado']} | {it['dias_habiles']} días hábiles demorados"
        )
        filas_html.append(
            '<tr>'
            f"<td style='padding:6px 8px;border:1px solid #ddd;font-family:monospace'><b>{html.escape(it['nro_nota'])}</b></td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd'>{html.escape(it['estado'])}</td>"
            f"<td style='padding:6px 8px;border:1px solid #ddd;text-align:right'><b>{it['dias_habiles']} días hábiles</b></td>"
            '</tr>'
        )

    cuerpo_html = (
        '<html><body style="font-family:Arial,sans-serif;color:#222">'
        f'<h3 style="color:#1a5f7a">{html.escape(asunto)}</h3>'
        f'<p>{html.escape(intro)}</p>'
        '<table style="border-collapse:collapse;width:100%;max-width:600px;font-size:13px">'
        '<thead><tr style="background:#1a5f7a;color:#fff">'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:left">N° Nota de Pedido</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:left">Estado</th>'
        '<th style="padding:7px 8px;border:1px solid #ddd;text-align:right">Días demorados</th>'
        '</tr></thead><tbody>'
        + ''.join(filas_html)
        + '</tbody></table>'
        f'<p style="color:#666;font-size:12px;margin-top:16px">Generado por Gatekeeper el {ahora:%d/%m/%Y %H:%M} (hora Argentina).</p>'
        '</body></html>'
    )
    return asunto, '\n'.join(lineas_txt), cuerpo_html


def evaluar_alertas(ahora=None, solo_pendientes_hoy=True):
    """Devuelve las notas que hoy disparan cada tipo de alerta."""
    ahora = ahora or db.ahora_ar()
    hoy = ahora.date()
    t = db.notas_de_pedido
    s_t = db.solicitantes_notas
    with db.engine.connect() as cx:
        filas = cx.execute(select(t).order_by(t.c.fecha_ultimo_cambio_estado.asc())).mappings().all()
        correos_por_cuit = {
            row['cuit']: row['mail']
            for row in cx.execute(select(s_t.c.cuit, s_t.c.mail)).mappings().all()
        }

    generado, a_autorizar, anular = [], [], []
    for f in filas:
        alerta, _ = tipo_alerta(f['estado_norm'], f['fecha_ultimo_cambio_estado'], ahora)
        if alerta == 'generado':
            ya_hoy = f.get('ultima_alerta_generado') and f['ultima_alerta_generado'].date() == hoy
            if not solo_pendientes_hoy or not ya_hoy:
                generado.append(_serializar_nota(f, ahora, correos_por_cuit))
        elif alerta == 'a_autorizar':
            ya_hoy = f['ultima_alerta_a_autorizar'] and f['ultima_alerta_a_autorizar'].date() == hoy
            if not solo_pendientes_hoy or not ya_hoy:
                a_autorizar.append(_serializar_nota(f, ahora, correos_por_cuit))
        elif alerta == 'anular':
            ya_hoy = f['ultima_alerta_anular'] and f['ultima_alerta_anular'].date() == hoy
            if not solo_pendientes_hoy or not ya_hoy:
                anular.append(_serializar_nota(f, ahora, correos_por_cuit))
    return {'generado': generado, 'a_autorizar': a_autorizar, 'anular': anular}


def enviar_alertas(origen='sistema', forzar=False, ahora=None, _enviador=None):
    """
    Evalúa y envía:
    1) Correos resumen generales (por categoría) a los destinatarios configurados:
       - 'generado': notas con > 5 días hábiles en estado "Generado"
       - 'a_autorizar': notas con > 5 días hábiles en estado "P/Autorizar"
       - 'anular': notas con > 10 días hábiles en estado "Autorizado"
    2) Un correo individual a cada solicitante (según su mail en el padrón) con
       el listado de sus notas demoradas, estado y cantidad de días hábiles.
    Si `forzar=False`, evita reenviar en el mismo día alertas ya enviadas hoy.
    """
    ahora = ahora or db.ahora_ar()
    destinatarios = obtener_destinatarios()
    pendientes = evaluar_alertas(ahora=ahora, solo_pendientes_hoy=not forzar)

    if not pendientes['generado'] and not pendientes['a_autorizar'] and not pendientes['anular']:
        return {
            'ok': True,
            'enviados': 0,
            'enviados_generales': 0,
            'enviados_individuales': 0,
            'generado': 0,
            'a_autorizar': 0,
            'anular': 0,
            'mensaje': 'No hay notas pendientes de alerta para enviar en este momento.',
        }

    grupos = (
        ('generado', pendientes['generado'], 'ultima_alerta_generado'),
        ('a_autorizar', pendientes['a_autorizar'], 'ultima_alerta_a_autorizar'),
        ('anular', pendientes['anular'], 'ultima_alerta_anular'),
    )
    por_mail = {}
    for _, lista, col_marca in grupos:
        for n in lista:
            mail_sol = (n.get('solicitante_mail') or '').strip().lower()
            if mail_sol:
                por_mail.setdefault(mail_sol, []).append((n, col_marca))

    if not destinatarios and not por_mail:
        raise ErrorNotasPedido('No hay destinatarios configurados para las alertas por mail.')

    enviador = _enviador or _enviar_smtp
    enviados_generales = 0
    enviados_individuales = 0
    errores = []
    dest_txt = ', '.join(destinatarios)
    t = db.notas_de_pedido
    log_t = db.notas_pedido_alertas_log
    marcadas_por_col = {
        'ultima_alerta_generado': set(),
        'ultima_alerta_a_autorizar': set(),
        'ultima_alerta_anular': set(),
    }

    if destinatarios:
        for tipo, lista, col_marca in grupos:
            if not lista:
                continue
            asunto, txt, html_body = _armar_correo(tipo, lista, ahora)
            try:
                enviador(destinatarios, asunto, txt, html_body)
                marcadas_por_col[col_marca].update(n['nro_nota'] for n in lista)
                with db.engine.begin() as cx:
                    cx.execute(log_t.insert().values(
                        fecha=ahora, tipo=tipo, destinatarios=dest_txt, cantidad=len(lista),
                        enviado_ok=True, detalle=asunto, origen=origen,
                    ))
                enviados_generales += 1
            except Exception as e:
                logger.error('Error enviando alerta %s: %s', tipo, e)
                with db.engine.begin() as cx:
                    cx.execute(log_t.insert().values(
                        fecha=ahora, tipo=tipo, destinatarios=dest_txt, cantidad=len(lista),
                        enviado_ok=False, detalle=str(e)[:500], origen=origen,
                    ))
                errores.append(f'{tipo}: {e}')

    for mail_sol, items_usuario in por_mail.items():
        notas_usuario = [n for n, _ in items_usuario]
        asunto, txt, html_body = _armar_correo_individual(notas_usuario, ahora)
        try:
            enviador([mail_sol], asunto, txt, html_body)
            for n, col_marca in items_usuario:
                marcadas_por_col[col_marca].add(n['nro_nota'])
            with db.engine.begin() as cx:
                cx.execute(log_t.insert().values(
                    fecha=ahora, tipo='individual', destinatarios=mail_sol, cantidad=len(notas_usuario),
                    enviado_ok=True, detalle=asunto, origen=origen,
                ))
            enviados_individuales += 1
        except Exception as e:
            logger.error('Error enviando alerta individual a %s: %s', mail_sol, e)
            with db.engine.begin() as cx:
                cx.execute(log_t.insert().values(
                    fecha=ahora, tipo='individual', destinatarios=mail_sol, cantidad=len(notas_usuario),
                    enviado_ok=False, detalle=str(e)[:500], origen=origen,
                ))
            errores.append(f'individual ({mail_sol}): {e}')

    with db.engine.begin() as cx:
        for col_marca, nros in marcadas_por_col.items():
            if nros:
                cx.execute(update(t).where(t.c.nro_nota.in_(sorted(nros))).values(**{col_marca: ahora}))

    if errores:
        raise ErrorNotasPedido('Error al enviar correo: ' + '; '.join(errores))

    enviados = enviados_generales + enviados_individuales
    return {
        'ok': True,
        'enviados': enviados,
        'enviados_generales': enviados_generales,
        'enviados_individuales': enviados_individuales,
        'generado': len(pendientes['generado']),
        'a_autorizar': len(pendientes['a_autorizar']),
        'anular': len(pendientes['anular']),
        'destinatarios': destinatarios,
        'mensaje': (
            f"Se enviaron {enviados} correo(s) de alerta "
            f"({enviados_generales} resumen general, {enviados_individuales} individuales; "
            f"Generado: {len(pendientes['generado'])}, P/Autorizar: {len(pendientes['a_autorizar'])}, "
            f"Autorizado: {len(pendientes['anular'])})."
        ),
    }


def historial_alertas(limite=30):
    log_t = db.notas_pedido_alertas_log
    with db.engine.connect() as cx:
        filas = cx.execute(
            select(log_t).order_by(log_t.c.fecha.desc(), log_t.c.id.desc()).limit(limite)
        ).mappings().all()
    etiquetas = {
        'generado': 'Generado (>5 días hábiles)',
        'a_autorizar': 'P/Autorizar (>5 días hábiles)',
        'anular': 'Autorizado (>10 días hábiles)',
        'individual': 'Aviso individual al solicitante',
    }
    return [{
        'fecha': f['fecha'].strftime('%d/%m/%Y %H:%M') if f['fecha'] else '',
        'tipo': etiquetas.get(f['tipo'], f['tipo'] or ''),
        'destinatarios': f['destinatarios'],
        'cantidad': f['cantidad'],
        'enviado_ok': bool(f['enviado_ok']),
        'detalle': f['detalle'] or '',
        'origen': f['origen'] or '',
    } for f in filas]


# ============================================================
# Exportación a Excel (en memoria)
# ============================================================

def generar_excel_notas(notas):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Notas de pedido'

    hf = Font(bold=True, color='FFFFFF', size=11)
    hfill = PatternFill(start_color='1a5f7a', end_color='1a5f7a', fill_type='solid')
    gen_fill = PatternFill(start_color='e0f2fe', end_color='e0f2fe', fill_type='solid')
    warn_fill = PatternFill(start_color='fff9c4', end_color='fff9c4', fill_type='solid')
    err_fill = PatternFill(start_color='ffcdd2', end_color='ffcdd2', fill_type='solid')
    brd = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin'),
    )

    headers = [
        'N° Nota', 'Fecha generación', 'Estado', 'Último cambio de estado', 'Días hábiles',
        'Alerta', 'Solicitante', 'Mail usuario', 'N° Expediente', 'Abierta',
        'Importe estimado', 'Observaciones',
    ]
    ws.merge_cells('A1:L1')
    ws['A1'] = f"GATEKEEPER v3.0 — NOTAS DE PEDIDO — {db.ahora_ar().strftime('%d/%m/%Y %H:%M')}"
    ws['A1'].font = Font(bold=True, size=13)
    ws['A1'].alignment = Alignment(horizontal='center')

    for col, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=col, value=h)
        c.font = hf
        c.fill = hfill
        c.alignment = Alignment(horizontal='center', wrap_text=True)
        c.border = brd

    for row, n in enumerate(notas, 4):
        alerta_txt = (
            'AUTORIZADO (>10 días hábiles)' if n['alerta'] == 'anular'
            else 'P/AUTORIZAR (>5 días hábiles)' if n['alerta'] == 'a_autorizar'
            else 'GENERADO (>5 días hábiles)' if n['alerta'] == 'generado'
            else ''
        )
        vals = [
            n['nro_nota'], n['fecha_nota'], n['estado'], n['fecha_ultimo_cambio_estado'],
            n['dias_habiles'], alerta_txt, n.get('solicitante', ''), n.get('solicitante_mail', ''),
            n['expediente'], n.get('abierta', ''), n['importe'], n['observaciones'],
        ]
        for col, v in enumerate(vals, 1):
            c = ws.cell(row=row, column=col, value=v)
            c.border = brd
            if col == 11 and v is not None:
                c.number_format = '"$"#,##0.00'
            if col == 6:
                if n['alerta'] == 'anular':
                    c.fill = err_fill
                    c.font = Font(bold=True, color='c62828')
                elif n['alerta'] == 'a_autorizar':
                    c.fill = warn_fill
                    c.font = Font(bold=True, color='b45309')
                elif n['alerta'] == 'generado':
                    c.fill = gen_fill
                    c.font = Font(bold=True, color='0369a1')

    anchos = [16, 16, 16, 22, 13, 26, 28, 32, 24, 10, 20, 50]
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A4'

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
