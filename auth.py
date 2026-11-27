"""
Usuarios y login del Gatekeeper.

- Cada persona entra con su usuario y contraseña (las contraseñas se guardan cifradas).
- Los administradores pueden crear usuarios, resetear contraseñas y desactivar cuentas
  desde la pantalla /usuarios.
- El primer administrador se crea con:  python usuarios.py crear <usuario> --admin
"""

import logging
import time
from datetime import datetime
from functools import wraps

from flask import (Blueprint, abort, g, jsonify, redirect, render_template, request, session,
                   url_for)
from sqlalchemy import func, select, update
from werkzeug.security import check_password_hash, generate_password_hash

import db

logger = logging.getLogger('gatekeeper.auth')

bp = Blueprint('auth', __name__)

LARGO_MINIMO_CLAVE = 8
RUTAS_LIBRES = {'auth.login', 'static', 'salud'}

# Freno simple contra adivinar contraseñas: 5 intentos fallidos -> 5 minutos de espera.
_fallidos = {}
MAX_FALLIDOS = 5
ESPERA_SEGUNDOS = 300


# ============================================================
# Operaciones con usuarios (también las usa usuarios.py)
# ============================================================

def buscar_usuario(usuario):
    with db.engine.connect() as cx:
        return cx.execute(select(db.usuarios).where(
            func.lower(db.usuarios.c.usuario) == (usuario or '').strip().lower())).mappings().first()


def crear_usuario(usuario, nombre, clave, es_admin=False):
    usuario = (usuario or '').strip().lower()
    if not usuario or not usuario.replace('.', '').replace('_', '').isalnum():
        raise ValueError('El usuario solo puede tener letras, números, punto o guion bajo.')
    if len(clave or '') < LARGO_MINIMO_CLAVE:
        raise ValueError(f'La contraseña debe tener al menos {LARGO_MINIMO_CLAVE} caracteres.')
    if buscar_usuario(usuario):
        raise ValueError(f'Ya existe el usuario "{usuario}".')
    with db.engine.begin() as cx:
        cx.execute(db.usuarios.insert().values(
            usuario=usuario, nombre=(nombre or usuario).strip(),
            clave_hash=generate_password_hash(clave), es_admin=bool(es_admin), activo=True,
            creado=datetime.now().replace(microsecond=0)))
    return usuario


def cambiar_clave(usuario, clave):
    if len(clave or '') < LARGO_MINIMO_CLAVE:
        raise ValueError(f'La contraseña debe tener al menos {LARGO_MINIMO_CLAVE} caracteres.')
    with db.engine.begin() as cx:
        r = cx.execute(update(db.usuarios).where(db.usuarios.c.usuario == usuario)
                       .values(clave_hash=generate_password_hash(clave)))
    if r.rowcount == 0:
        raise ValueError(f'No existe el usuario "{usuario}".')


def _cambiar(usuario, **valores):
    with db.engine.begin() as cx:
        cx.execute(update(db.usuarios).where(db.usuarios.c.usuario == usuario).values(**valores))


def listar_usuarios():
    with db.engine.connect() as cx:
        return cx.execute(select(db.usuarios).order_by(db.usuarios.c.usuario)).mappings().all()


def cantidad_admins_activos():
    with db.engine.connect() as cx:
        return cx.execute(select(func.count()).select_from(db.usuarios).where(
            db.usuarios.c.es_admin.is_(True), db.usuarios.c.activo.is_(True))).scalar_one()


# ============================================================
# Protección de rutas
# ============================================================

def proteger(app):
    """Exige login en todas las rutas salvo login, archivos estáticos y /salud."""

    @app.before_request
    def _exigir_login():
        g.usuario = None
        nombre = session.get('usuario')
        if nombre:
            u = buscar_usuario(nombre)
            if u and u['activo']:
                g.usuario = u
            else:
                session.clear()
        if g.usuario is None and request.endpoint not in RUTAS_LIBRES:
            if request.path.startswith('/api/'):
                return jsonify({'error': 'Tu sesión terminó. Volvé a ingresar.', 'login': True}), 401
            return redirect(url_for('auth.login', siguiente=request.path))

    @app.context_processor
    def _usuario_en_plantillas():
        return {'usuario_actual': g.get('usuario')}


def usuario_actual():
    u = g.get('usuario')
    return u['usuario'] if u else None


def solo_admin(f):
    @wraps(f)
    def envoltura(*a, **kw):
        if not g.get('usuario') or not g.usuario['es_admin']:
            abort(403)
        return f(*a, **kw)
    return envoltura


# ============================================================
# Pantallas
# ============================================================

@bp.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    siguiente = request.values.get('siguiente') or '/'
    if not siguiente.startswith('/') or siguiente.startswith('//'):
        siguiente = '/'
    if request.method == 'POST':
        usuario = (request.form.get('usuario') or '').strip().lower()
        clave = request.form.get('clave') or ''
        intentos, desde = _fallidos.get(usuario, (0, 0))
        if intentos >= MAX_FALLIDOS and time.time() - desde < ESPERA_SEGUNDOS:
            error = 'Demasiados intentos fallidos. Esperá unos minutos y probá de nuevo.'
        else:
            u = buscar_usuario(usuario)
            if u and u['activo'] and check_password_hash(u['clave_hash'], clave):
                _fallidos.pop(usuario, None)
                session.clear()
                session.permanent = True
                session['usuario'] = u['usuario']
                _cambiar(u['usuario'], ultimo_ingreso=datetime.now().replace(microsecond=0))
                logger.info("Ingresó %s", u['usuario'])
                return redirect(siguiente)
            _fallidos[usuario] = (intentos + 1 if intentos < MAX_FALLIDOS else 1, time.time())
            error = 'Usuario o contraseña incorrectos.'
    return render_template('login.html', error=error, siguiente=siguiente)


@bp.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('auth.login'))


@bp.route('/mi-clave', methods=['GET', 'POST'])
def mi_clave():
    mensaje, error = None, None
    if request.method == 'POST':
        actual = request.form.get('actual') or ''
        nueva = request.form.get('nueva') or ''
        if not check_password_hash(g.usuario['clave_hash'], actual):
            error = 'La contraseña actual no es correcta.'
        elif nueva != (request.form.get('repetir') or ''):
            error = 'Las contraseñas nuevas no coinciden.'
        else:
            try:
                cambiar_clave(g.usuario['usuario'], nueva)
                mensaje = 'Contraseña cambiada.'
            except ValueError as e:
                error = str(e)
    return render_template('mi_clave.html', mensaje=mensaje, error=error)


@bp.route('/usuarios', methods=['GET', 'POST'])
@solo_admin
def usuarios():
    mensaje, error = None, None
    if request.method == 'POST':
        accion = request.form.get('accion')
        objetivo = (request.form.get('usuario') or '').strip().lower()
        try:
            if accion == 'crear':
                crear_usuario(objetivo, request.form.get('nombre'), request.form.get('clave'),
                              request.form.get('es_admin') == 'on')
                mensaje = f'Usuario "{objetivo}" creado.'
            elif accion == 'clave':
                cambiar_clave(objetivo, request.form.get('clave'))
                mensaje = f'Contraseña de "{objetivo}" cambiada.'
            elif accion in ('desactivar', 'activar', 'quitar_admin', 'hacer_admin'):
                u = buscar_usuario(objetivo)
                if not u:
                    raise ValueError(f'No existe el usuario "{objetivo}".')
                quita_admin = (accion == 'quitar_admin' or (accion == 'desactivar' and u['es_admin']))
                if quita_admin and u['es_admin'] and u['activo'] and cantidad_admins_activos() <= 1:
                    raise ValueError('Tiene que quedar al menos un administrador activo.')
                valores = {'desactivar': {'activo': False}, 'activar': {'activo': True},
                           'quitar_admin': {'es_admin': False}, 'hacer_admin': {'es_admin': True}}[accion]
                _cambiar(u['usuario'], **valores)
                mensaje = f'Usuario "{objetivo}" actualizado.'
            logger.info("%s hizo '%s' sobre %s", g.usuario['usuario'], accion, objetivo)
        except ValueError as e:
            error = str(e)
    return render_template('usuarios.html', usuarios=listar_usuarios(), mensaje=mensaje,
                           error=error, largo_minimo=LARGO_MINIMO_CLAVE)
