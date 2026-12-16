"""
Base de datos compartida del Gatekeeper.

- En producción (Render) se conecta a Supabase (PostgreSQL) con la variable DATABASE_URL.
- Sin DATABASE_URL usa un archivo SQLite local (gatekeeper_local.db), útil para probar.

Todos los usuarios leen y escriben la misma base: por eso el registro de firmantes y el
consumo de los últimos 30 días suman lo que audita todo el equipo.
"""

import json
import os
from datetime import datetime, timedelta, timezone

from sqlalchemy import (
    Boolean, Column, DateTime, Float, ForeignKey, Integer, MetaData, String, Table, Text,
    create_engine, select,
)
from sqlalchemy.engine import make_url
from sqlalchemy.dialects.postgresql import insert as _pg_insert
from sqlalchemy.dialects.sqlite import insert as _sqlite_insert

try:
    from zoneinfo import ZoneInfo, ZoneInfoNotFoundError
    try:
        TZ_ARGENTINA = ZoneInfo('America/Argentina/Cordoba')
    except ZoneInfoNotFoundError:
        TZ_ARGENTINA = timezone(timedelta(hours=-3))
except ImportError:
    TZ_ARGENTINA = timezone(timedelta(hours=-3))


def ahora_ar():
    """Fecha y hora actual de Argentina (UTC-3), sin tzinfo para columnas DateTime."""
    return datetime.now(TZ_ARGENTINA).replace(tzinfo=None, microsecond=0)


def hoy_ar():
    """Fecha actual de Argentina (UTC-3)."""
    return ahora_ar().date()


def dialect_insert(cx, tabla):
    """Devuelve el constructor INSERT con soporte on_conflict_do_update para el dialecto activo."""
    return _sqlite_insert(tabla) if cx.dialect.name == 'sqlite' else _pg_insert(tabla)

_DIR = os.path.dirname(os.path.abspath(__file__))


def _normalizar_url(url):
    url = (url or '').strip()
    if not url:
        return ''
    # Supabase entrega "postgresql://..." o "postgres://...": se usa el driver psycopg 3.
    if url.startswith('postgres://'):
        url = 'postgresql://' + url[len('postgres://'):]
    if url.startswith('postgresql://'):
        url = 'postgresql+psycopg://' + url[len('postgresql://'):]
    # Algunas redes bloquean el puerto 5432 del pooler de Supabase: se usa el 6543
    # (modo "transaction"), que funciona desde cualquier lado, incluido Render.
    url = url.replace('pooler.supabase.com:5432/', 'pooler.supabase.com:6543/')
    return url


def _url_base():
    url = _normalizar_url(os.environ.get('DATABASE_URL'))
    return url or 'sqlite:///' + os.path.join(_DIR, 'gatekeeper_local.db').replace('\\', '/')


def _url_padron():
    url = _normalizar_url(os.environ.get('PADRON_DATABASE_URL'))
    if url:
        return url
    if URL.startswith('sqlite:'):
        base = make_url(URL).database
        if not base or base == ':memory:':
            return 'sqlite:///:memory:'
        raiz, extension = os.path.splitext(base)
        return 'sqlite:///' + (raiz + '_padron' + (extension or '.db')).replace('\\', '/')
    raise RuntimeError(
        'Falta PADRON_DATABASE_URL: configurá una base PostgreSQL separada para el padrón.'
    )


URL = _url_base()
ES_SQLITE = URL.startswith('sqlite')
PADRON_URL = _url_padron()
PADRON_ES_SQLITE = PADRON_URL.startswith('sqlite')
_sqlite_memoria_separada = ES_SQLITE and make_url(URL).database == ':memory:'
if PADRON_URL == URL and not _sqlite_memoria_separada:
    raise RuntimeError('PADRON_DATABASE_URL debe apuntar a una base distinta de DATABASE_URL.')


def _crear_engine(url, es_sqlite):
    return create_engine(
        url,
        pool_pre_ping=True,
        pool_recycle=300,
        # SQLite: varios hilos. PostgreSQL por el pooler en modo transaction.
        connect_args=({'check_same_thread': False} if es_sqlite else {'prepare_threshold': None}),
    )


engine = _crear_engine(URL, ES_SQLITE)
padron_engine = _crear_engine(PADRON_URL, PADRON_ES_SQLITE)

metadata = MetaData()
padron_metadata = MetaData()

usuarios = Table(
    'usuarios', metadata,
    Column('id', Integer, primary_key=True),
    Column('usuario', String(60), nullable=False, unique=True),
    Column('nombre', String(120), nullable=False, default=''),
    Column('clave_hash', String(255), nullable=False),
    Column('es_admin', Boolean, nullable=False, default=False),
    Column('activo', Boolean, nullable=False, default=True),
    Column('creado', DateTime, nullable=False, default=ahora_ar),
    Column('ultimo_ingreso', DateTime),
)

# Cada auditoría (individual o lote). 'resultado' guarda lo necesario para volver a
# generar el Excel en cualquier momento.
auditorias = Table(
    'auditorias', metadata,
    Column('id', String(16), primary_key=True),
    Column('usuario', Text, nullable=False, index=True),
    Column('modo', Text, nullable=False),
    Column('estado', Text, nullable=False),
    Column('resumen', Text),
    Column('proveedor', Text),
    Column('monto', Float),
    Column('nro_duee', Text),
    Column('fecha', DateTime, nullable=False, default=ahora_ar, index=True),
    Column('detalle_lote', Text),
    Column('resultado', Text, nullable=False),
)

# Registro permanente: quién conformó cada factura, por N° de devengado de SUAF.
firmantes = Table(
    'firmantes', metadata,
    Column('nro_devengado', String(30), primary_key=True),
    Column('firmante', Text, nullable=False),
    Column('cargo', Text),
    Column('cuil', Text),
    Column('fecha_firma', Text),
    Column('nro_comprobante', Text),
    Column('cuit', Text),
    Column('proveedor', Text),
    Column('archivo', Text),
    Column('carpeta', Text),
    Column('estado_lote', Text),
    Column('monto_factura', Float),
    Column('computa', Boolean, nullable=False, default=False),
    Column('fecha_auditoria', DateTime, nullable=False, default=ahora_ar),
    Column('usuario', Text),
    Column('auditoria_id', Text),
)

# Registro de firmantes por FACTURA (clave: comprobante + CUIT). Reemplaza a 'firmantes':
# el devengado se busca en el SUAF vigente al emitir cada reporte.
facturas_firmadas = Table(
    'facturas_firmadas', metadata,
    Column('clave', String(80), primary_key=True),
    Column('nro_comprobante', Text),
    Column('cuit', Text),
    Column('firmante', Text, nullable=False),
    Column('cargo', Text),
    Column('cuil', Text),
    Column('fecha_firma', Text),
    Column('proveedor', Text),
    Column('archivo', Text),
    Column('carpeta', Text),
    Column('estado_lote', Text),
    Column('monto_factura', Float),
    Column('computa', Boolean, nullable=False, default=False),
    Column('fecha_auditoria', DateTime, nullable=False, default=ahora_ar, index=True),
    Column('usuario', Text),
    Column('auditoria_id', Text),
)

# Decisión manual de cada factura: computa o no en el consumo del firmante. Si no hay fila,
# vale el criterio automático (lote APROBADO). La ve todo el equipo.
decisiones_computa = Table(
    'decisiones_computa', metadata,
    Column('clave', String(80), primary_key=True),      # misma clave que facturas_firmadas
    Column('computa', Boolean, nullable=False),
    Column('usuario', Text),
    Column('fecha', DateTime, nullable=False, default=ahora_ar),
)

# Tope de consumo por cargo (parámetro editable). Cargo normalizado: mayúsculas, sin tildes.
topes_cargo = Table(
    'topes_cargo', metadata,
    Column('cargo', String(200), primary_key=True),
    Column('tope', Float, nullable=False),
    Column('usuario', Text),
    Column('fecha', DateTime, nullable=False, default=ahora_ar),
)

# Marcas de mantenimiento (por ejemplo, migraciones ya hechas).
sistema = Table(
    'sistema', metadata,
    Column('clave', String(80), primary_key=True),
    Column('valor', Text),
)

# Reportes SUAF cargados (se conservan los datos de cada carga; las filas, solo del vigente).
suaf_reportes = Table(
    'suaf_reportes', metadata,
    Column('id', Integer, primary_key=True),
    Column('nombre_original', String(300)),
    Column('fecha_carga', DateTime, nullable=False, default=ahora_ar),
    Column('usuario', String(60)),
    Column('meta', Text, nullable=False),
    Column('vigente', Boolean, nullable=False, default=False, index=True),
)

# Filas del reporte SUAF vigente, solo con las columnas que usa el sistema.
suaf_filas = Table(
    'suaf_filas', metadata,
    Column('id', Integer, primary_key=True),
    Column('reporte_id', Integer, ForeignKey('suaf_reportes.id', ondelete='CASCADE'),
           nullable=False, index=True),
    Column('analizada', Boolean, nullable=False),
    Column('devengado', Text),
    Column('comprobante', Text),
    Column('cuit', Text),
    Column('estado', Text),
    Column('objeto', Text),
    Column('nombre_objeto', Text),
    Column('importe', Text),
    Column('beneficiario', Text),
    Column('fecha_conformacion', Text),
)

# Notas de pedido sincronizadas desde SUAF (vía bot local o carga manual).
notas_de_pedido = Table(
    'notas_de_pedido', metadata,
    Column('nro_nota', String(60), primary_key=True),
    Column('ejercicio', String(10)),
    Column('estado', Text, nullable=False),
    Column('estado_norm', String(60), nullable=False, index=True),
    Column('fecha_ultimo_cambio_estado', DateTime, nullable=False, default=ahora_ar, index=True),
    Column('observaciones', Text, nullable=False, default=''),
    Column('observaciones_completas', Boolean, nullable=False, default=False, index=True),
    Column('fecha_nota', Text),
    Column('area', Text),
    Column('solicitante', Text),
    Column('solicitante_cuit', String(11), index=True),
    Column('descripcion', Text),
    Column('importe', Float),
    Column('expediente', Text),
    Column('datos_extra', Text),
    Column('primera_vez_vista', DateTime, nullable=False, default=ahora_ar),
    Column('ultima_actualizacion', DateTime, nullable=False, default=ahora_ar),
    Column('ultima_alerta_generado', DateTime),
    Column('ultima_alerta_a_autorizar', DateTime),
    Column('ultima_alerta_anular', DateTime),
)

# Datos de contacto para quienes crean las notas de pedido. El CUIT de la nota
# relaciona este padrón con su destinatario de correo.
solicitantes_notas = Table(
    'solicitantes_notas', padron_metadata,
    Column('cuit', String(11), primary_key=True),
    Column('dni', String(8), unique=True),
    Column('nombre', String(120), nullable=False),
    Column('apellido', String(120), nullable=False),
    Column('mail', String(254), nullable=False),
)

# Historial de cambios de estado de cada nota de pedido.
notas_pedido_historial = Table(
    'notas_pedido_historial', metadata,
    Column('id', Integer, primary_key=True),
    Column('nro_nota', String(60), ForeignKey('notas_de_pedido.nro_nota', ondelete='CASCADE'),
           nullable=False, index=True),
    Column('estado_anterior', Text),
    Column('estado_nuevo', Text, nullable=False),
    Column('fecha', DateTime, nullable=False, default=ahora_ar, index=True),
    Column('origen', Text),
)

# Registro de correos de alerta enviados para Notas de pedido.
notas_pedido_alertas_log = Table(
    'notas_pedido_alertas_log', metadata,
    Column('id', Integer, primary_key=True),
    Column('fecha', DateTime, nullable=False, default=ahora_ar, index=True),
    Column('tipo', String(30), nullable=False),
    Column('destinatarios', Text, nullable=False),
    Column('cantidad', Integer, nullable=False, default=0),
    Column('enviado_ok', Boolean, nullable=False, default=False),
    Column('detalle', Text),
    Column('origen', Text),
)


def crear_tablas():
    """Crea las tablas que falten (no toca las que ya existen) y agrega columnas nuevas si faltan."""
    metadata.create_all(engine)
    padron_metadata.create_all(padron_engine)
    from sqlalchemy import inspect, text
    cols = {c['name'] for c in inspect(engine).get_columns('notas_de_pedido')}
    if 'ultima_alerta_generado' not in cols:
        with engine.begin() as cx:
            if ES_SQLITE:
                cx.execute(text('ALTER TABLE notas_de_pedido ADD COLUMN ultima_alerta_generado DATETIME'))
            else:
                cx.execute(text('ALTER TABLE notas_de_pedido ADD COLUMN IF NOT EXISTS ultima_alerta_generado TIMESTAMP'))
    if 'solicitante_cuit' not in cols:
        with engine.begin() as cx:
            if ES_SQLITE:
                cx.execute(text('ALTER TABLE notas_de_pedido ADD COLUMN solicitante_cuit VARCHAR(11)'))
            else:
                cx.execute(text('ALTER TABLE notas_de_pedido ADD COLUMN IF NOT EXISTS solicitante_cuit VARCHAR(11)'))
    with engine.begin() as cx:
        cx.execute(text(
            'CREATE INDEX IF NOT EXISTS ix_notas_de_pedido_solicitante_cuit '
            'ON notas_de_pedido (solicitante_cuit)'
        ))
    _migrar_padron_heredado()


def _migrar_padron_heredado():
    """Traslada los contactos de la tabla anterior en la base principal y la elimina."""
    from sqlalchemy import inspect

    if not inspect(engine).has_table('solicitantes_notas'):
        return
    antigua = Table('solicitantes_notas', MetaData(), autoload_with=engine)
    with engine.connect() as cx:
        filas = cx.execute(select(antigua)).mappings().all()
    if filas:
        with padron_engine.begin() as cx:
            for fila in filas:
                valores = {k: fila[k] for k in ('cuit', 'dni', 'nombre', 'apellido', 'mail')}
                stmt = dialect_insert(cx, solicitantes_notas).values(**valores).on_conflict_do_update(
                    index_elements=['cuit'],
                    set_={k: v for k, v in valores.items() if k != 'cuit'},
                )
                cx.execute(stmt)
    antigua.drop(engine)


def a_json(valor):
    return json.dumps(valor, ensure_ascii=False, default=str)


def de_json(texto, defecto=None):
    if not texto:
        return defecto
    try:
        return json.loads(texto)
    except (TypeError, ValueError):
        return defecto


def descripcion():
    """Texto para el log: a qué base se conectó (sin la contraseña)."""
    if ES_SQLITE:
        return 'SQLite local'
    return 'PostgreSQL ' + engine.url.render_as_string(hide_password=True).split('@')[-1]
