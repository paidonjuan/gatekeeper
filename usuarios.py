"""
Administración de usuarios desde la terminal (para crear el primer administrador).

Uso:
    python usuarios.py crear <usuario> [--admin] [--nombre "Nombre Apellido"]
    python usuarios.py clave <usuario>
    python usuarios.py listar

Se conecta a la base indicada en DATABASE_URL (o a la base local si no está definida).
Para crear usuarios en Supabase desde tu computadora, definí DATABASE_URL antes de correrlo.
"""

import argparse
import getpass
import sys

import db
from auth import cambiar_clave, crear_usuario, listar_usuarios


def _pedir_clave():
    c1 = getpass.getpass('Contraseña: ')
    c2 = getpass.getpass('Repetir contraseña: ')
    if c1 != c2:
        sys.exit('Las contraseñas no coinciden.')
    return c1


def main():
    p = argparse.ArgumentParser(description='Usuarios del Gatekeeper')
    sub = p.add_subparsers(dest='cmd', required=True)
    c = sub.add_parser('crear')
    c.add_argument('usuario')
    c.add_argument('--admin', action='store_true')
    c.add_argument('--nombre', default='')
    k = sub.add_parser('clave')
    k.add_argument('usuario')
    sub.add_parser('listar')
    a = p.parse_args()

    db.crear_tablas()
    print(f'Base: {db.descripcion()}')
    try:
        if a.cmd == 'crear':
            u = crear_usuario(a.usuario, a.nombre, _pedir_clave(), a.admin)
            print(f'Usuario "{u}" creado' + (' (administrador).' if a.admin else '.'))
        elif a.cmd == 'clave':
            cambiar_clave(a.usuario.strip().lower(), _pedir_clave())
            print('Contraseña cambiada.')
        else:
            for u in listar_usuarios():
                print(f"{u['usuario']:20} {u['nombre']:30} {'admin' if u['es_admin'] else '':6} "
                      f"{'activo' if u['activo'] else 'INACTIVO'}")
    except ValueError as e:
        sys.exit(str(e))


if __name__ == '__main__':
    main()
