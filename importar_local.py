"""
Pasa a la base compartida los datos que el Gatekeeper v2.x guardaba en archivos:

- datos_registro/registro_firmantes.json  -> tabla firmantes
- datos_suaf/suaf_actual.csv              -> reporte SUAF vigente

Uso (la carpeta es la de la versión vieja, la que tiene datos_registro y datos_suaf):
    python importar_local.py "G:\\Mi unidad\\...\\v2.3_suaf" [--usuario juan]

No borra nada de la carpeta vieja. Si un devengado ya está en la base, se queda con la
auditoría más reciente.
"""

import argparse
import json
import os
import sys
from datetime import datetime

from sqlalchemy import select

import db
from registro import registro_firmantes
from suaf import almacen_suaf, ErrorSuaf


def importar_registro(ruta, usuario):
    with open(ruta, encoding='utf-8') as f:
        entradas = json.load(f).get('entradas', {})
    with db.engine.connect() as cx:
        existentes = {r.nro_devengado: r.fecha_auditoria for r in cx.execute(
            select(db.firmantes.c.nro_devengado, db.firmantes.c.fecha_auditoria))}
    nuevos = salteados = 0
    for dev, e in entradas.items():
        try:
            fecha = datetime.fromisoformat(e.get('fecha_auditoria'))
        except (TypeError, ValueError):
            fecha = None
        previa = existentes.get(dev)
        if previa and fecha and previa >= fecha:
            salteados += 1
            continue
        ok = registro_firmantes.registrar(
            dev, e.get('firmante'), e.get('cargo'), e.get('cuil'), e.get('fecha_firma'),
            e.get('nro_comprobante'), e.get('cuit'), e.get('proveedor'), e.get('archivo'),
            e.get('carpeta'), e.get('estado_lote'), e.get('monto_factura'),
            usuario=usuario, fecha_auditoria=fecha)
        nuevos += ok
    print(f'Registro de firmantes: {nuevos} importados, {salteados} ya estaban (más nuevos) en la base.')


def importar_suaf(ruta_csv, ruta_meta, usuario):
    nombre = os.path.basename(ruta_csv)
    if os.path.exists(ruta_meta):
        with open(ruta_meta, encoding='utf-8') as f:
            nombre = json.load(f).get('nombre_original') or nombre
    with open(ruta_csv, 'rb') as f:
        meta = almacen_suaf.cargar(f, nombre, usuario)
    print(f"SUAF: {meta['nombre_original']} -> {meta['filas_analizadas']} filas analizadas, "
          f"{meta['devengados_analizados']} devengados.")


def main():
    p = argparse.ArgumentParser(description='Importar datos del Gatekeeper v2.x')
    p.add_argument('carpeta')
    p.add_argument('--usuario', default='importado')
    p.add_argument('--sin-suaf', action='store_true', help='no importar el CSV de SUAF')
    a = p.parse_args()

    db.crear_tablas()
    print(f'Base: {db.descripcion()}')
    reg = os.path.join(a.carpeta, 'datos_registro', 'registro_firmantes.json')
    csv_ = os.path.join(a.carpeta, 'datos_suaf', 'suaf_actual.csv')
    meta = os.path.join(a.carpeta, 'datos_suaf', 'suaf_actual.json')
    if not os.path.exists(reg) and not os.path.exists(csv_):
        sys.exit('No encontré datos_registro ni datos_suaf en esa carpeta.')
    if os.path.exists(reg):
        importar_registro(reg, a.usuario)
    if os.path.exists(csv_) and not a.sin_suaf:
        try:
            importar_suaf(csv_, meta, a.usuario)
        except ErrorSuaf as e:
            sys.exit(f'SUAF: {e}')


if __name__ == '__main__':
    main()
