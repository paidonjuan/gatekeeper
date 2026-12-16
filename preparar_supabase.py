"""
Prepara la base de Supabase por primera vez. Pregunta todo en ventanitas de Windows:
  1. la cadena de conexión (oculta al pegarla),
  2. prueba la conexión y crea las tablas,
  3. crea el usuario administrador (pide su contraseña),
  4. pasa los datos de la versión 2.3 (firmantes y SUAF).

Uso:  .venv\\Scripts\\python preparar_supabase.py
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog

CARPETA_V23_DEFECTO = os.environ.get('GATEKEEPER_CARPETA_V23', '')
ADMIN_DEFECTO = os.environ.get('GATEKEEPER_ADMIN', 'admin')
ADMIN_NOMBRE_DEFECTO = os.environ.get('GATEKEEPER_ADMIN_NOMBRE', 'Administrador')
TITULO = 'Gatekeeper - Preparar Supabase'

_raiz = tk.Tk()
_raiz.withdraw()
_raiz.attributes('-topmost', True)


def preguntar(texto, oculto=True):
    v = simpledialog.askstring(TITULO, texto, show='*' if oculto else None, parent=_raiz)
    if v is None:
        terminar('Cancelado: no se hizo ningún cambio más.', error=True)
    return v.strip()


def avisar(texto):
    print(texto, flush=True)


def terminar(texto, error=False):
    print(texto, flush=True)
    (messagebox.showerror if error else messagebox.showinfo)(TITULO, texto, parent=_raiz)
    sys.exit(1 if error else 0)


def main():
    avisar('PASO 1 de 4 - Conexión con Supabase')
    url = preguntar('Pegá acá la cadena de conexión de Supabase\n'
                    '(clic en el casillero y Ctrl+V). Después tocá OK.\n\n'
                    'Se ven asteriscos en lugar del texto: es a propósito.')
    url = url.strip('"').strip("'")
    if not url.startswith('postgresql://'):
        terminar('La cadena tiene que empezar con postgresql://\nVolvé a intentarlo.', error=True)
    if 'YOUR-PASSWORD' in url:
        terminar('La cadena todavía dice [YOUR-PASSWORD]: reemplazalo por tu contraseña.', error=True)
    os.environ['DATABASE_URL'] = url
    url_padron = preguntar('Pegá la cadena de conexión de OTRA base PostgreSQL, exclusiva para el padrón\n'
                           '(debe ser distinta de la base principal de Gatekeeper).')
    url_padron = url_padron.strip('"').strip("'")
    if not url_padron.startswith('postgresql://') or 'YOUR-PASSWORD' in url_padron:
        terminar('La conexión del padrón debe ser una cadena postgresql:// válida.', error=True)
    if url_padron == url:
        terminar('La base del padrón debe ser distinta de la base principal.', error=True)
    os.environ['PADRON_DATABASE_URL'] = url_padron

    import db
    from sqlalchemy import text
    try:
        with db.engine.connect() as cx:
            cx.execute(text('select 1'))
    except Exception as e:
        msg = str(e).lower()
        if 'password' in msg or 'authentication' in msg:
            terminar('Supabase rechazó la contraseña que está dentro de la cadena.\n'
                     'Revisala (recordá: ! se escribe %21 y " se escribe %22).', error=True)
        terminar(f'No me pude conectar a Supabase:\n{str(e).splitlines()[0][:300]}', error=True)
    try:
        with db.padron_engine.connect() as cx:
            cx.execute(text('select 1'))
    except Exception as e:
        terminar(f'No me pude conectar a la base del padrón:\n{str(e).splitlines()[0][:300]}', error=True)
    avisar(f'  Conectado a {db.descripcion()}')
    db.crear_tablas()
    avisar('  Tablas creadas (o ya existían).')

    avisar('PASO 2 de 4 - Usuario administrador')
    import auth
    admin_usuario = simpledialog.askstring(
        TITULO, 'Nombre de usuario del administrador:', initialvalue=ADMIN_DEFECTO, parent=_raiz
    )
    if admin_usuario is None or not admin_usuario.strip():
        terminar('Cancelado: no se creó usuario administrador.', error=True)
    admin_usuario = admin_usuario.strip().lower()
    if auth.buscar_usuario(admin_usuario):
        avisar(f'  El usuario "{admin_usuario}" ya existe.')
    else:
        admin_nombre = simpledialog.askstring(
            TITULO, f'Nombre completo para "{admin_usuario}":',
            initialvalue=ADMIN_NOMBRE_DEFECTO, parent=_raiz
        )
        if admin_nombre is None:
            terminar('Cancelado: no se creó usuario administrador.', error=True)
        while True:
            c1 = preguntar(f'Ahora elegí la contraseña con la que vas a ENTRAR al Gatekeeper.\n'
                           f'Tu usuario va a ser: {admin_usuario}\n\n'
                           f'Es distinta de la de Supabase. Mínimo {auth.LARGO_MINIMO_CLAVE} caracteres.')
            c2 = preguntar('Escribí de nuevo esa misma contraseña, para confirmarla.')
            if c1 != c2:
                messagebox.showwarning(TITULO, 'Las dos contraseñas no coinciden. Probemos de nuevo.',
                                       parent=_raiz)
                continue
            try:
                auth.crear_usuario(admin_usuario, admin_nombre.strip() or admin_usuario, c1, True)
                avisar(f'  Usuario "{admin_usuario}" creado como administrador.')
                break
            except ValueError as e:
                messagebox.showwarning(TITULO, str(e), parent=_raiz)

    carpeta_v23 = CARPETA_V23_DEFECTO
    if not carpeta_v23:
        if messagebox.askyesno(
            TITULO, '¿Querés importar datos (firmantes y SUAF) desde una carpeta de Gatekeeper v2.3?',
            parent=_raiz
        ):
            carpeta_v23 = filedialog.askdirectory(
                title='Seleccioná la carpeta de Gatekeeper v2.3 (contiene datos_registro y datos_suaf)',
                parent=_raiz
            ) or ''

    avisar('PASO 3 de 4 - Registro de firmantes de la versión 2.3')
    import importar_local
    reg = os.path.join(carpeta_v23, 'datos_registro', 'registro_firmantes.json') if carpeta_v23 else ''
    if reg and os.path.exists(reg):
        importar_local.importar_registro(reg, admin_usuario)
    else:
        avisar('  No se importó registro de la v2.3 (se saltea).')

    avisar('PASO 4 de 4 - Reporte SUAF vigente')
    csv_ = os.path.join(carpeta_v23, 'datos_suaf', 'suaf_actual.csv') if carpeta_v23 else ''
    if csv_ and os.path.exists(csv_):
        importar_local.importar_suaf(csv_, os.path.join(carpeta_v23, 'datos_suaf', 'suaf_actual.json'), admin_usuario)
    else:
        avisar('  No se importó CSV de SUAF de la v2.3 (se puede cargar después desde la pantalla).')

    terminar('¡Listo! La base de Supabase quedó preparada con tu usuario y tus datos.')


if __name__ == '__main__':
    import logging
    logging.disable(logging.INFO)
    main()
