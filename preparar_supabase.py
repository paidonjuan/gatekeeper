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
from tkinter import messagebox, simpledialog

CARPETA_V23 = r"G:\Mi unidad\Gestión MSP - 02.06.25\Tema Analia DUEE\Gatekeeper 07.07.26\v2.3_suaf"
ADMIN = 'juan'
ADMIN_NOMBRE = 'Juan'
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
    avisar(f'  Conectado a {db.descripcion()}')
    db.crear_tablas()
    avisar('  Tablas creadas (o ya existían).')

    avisar('PASO 2 de 4 - Usuario administrador')
    import auth
    if auth.buscar_usuario(ADMIN):
        avisar(f'  El usuario "{ADMIN}" ya existe.')
    else:
        while True:
            c1 = preguntar(f'Ahora elegí la contraseña con la que vas a ENTRAR al Gatekeeper.\n'
                           f'Tu usuario va a ser: {ADMIN}\n\n'
                           f'Es distinta de la de Supabase. Mínimo {auth.LARGO_MINIMO_CLAVE} caracteres.')
            c2 = preguntar('Escribí de nuevo esa misma contraseña, para confirmarla.')
            if c1 != c2:
                messagebox.showwarning(TITULO, 'Las dos contraseñas no coinciden. Probemos de nuevo.',
                                       parent=_raiz)
                continue
            try:
                auth.crear_usuario(ADMIN, ADMIN_NOMBRE, c1, True)
                avisar(f'  Usuario "{ADMIN}" creado como administrador.')
                break
            except ValueError as e:
                messagebox.showwarning(TITULO, str(e), parent=_raiz)

    avisar('PASO 3 de 4 - Registro de firmantes de la versión 2.3')
    import importar_local
    reg = os.path.join(CARPETA_V23, 'datos_registro', 'registro_firmantes.json')
    if os.path.exists(reg):
        importar_local.importar_registro(reg, ADMIN)
    else:
        avisar('  No encontré el registro de la v2.3 (se saltea).')

    avisar('PASO 4 de 4 - Reporte SUAF vigente')
    csv_ = os.path.join(CARPETA_V23, 'datos_suaf', 'suaf_actual.csv')
    if os.path.exists(csv_):
        importar_local.importar_suaf(csv_, os.path.join(CARPETA_V23, 'datos_suaf', 'suaf_actual.json'), ADMIN)
    else:
        avisar('  No encontré el CSV de SUAF de la v2.3 (se puede cargar después desde la pantalla).')

    terminar('¡Listo! La base de Supabase quedó preparada con tu usuario y tus datos.')


if __name__ == '__main__':
    import logging
    logging.disable(logging.INFO)
    main()
