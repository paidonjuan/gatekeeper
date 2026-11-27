"""
Registro permanente de firmantes (conformantes) por devengado.

El reporte SUAF no dice quién conformó cada factura. Ese dato solo se conoce al auditar la
factura (firma digital). Este módulo lo guarda en la base compartida, con el N° de devengado
de SUAF como clave, para cruzarlo después con el reporte de cada día (importe, fecha de
conformación y estado salen siempre del reporte SUAF vigente).

Como la base es compartida, el registro junta lo auditado por TODOS los usuarios.
"""

import logging
from datetime import datetime

from sqlalchemy import select, delete, func

import db

logger = logging.getLogger('gatekeeper.registro')

_CAMPOS = ('nro_devengado', 'firmante', 'cargo', 'cuil', 'fecha_firma', 'nro_comprobante', 'cuit',
           'proveedor', 'archivo', 'carpeta', 'estado_lote', 'monto_factura', 'computa',
           'fecha_auditoria', 'usuario', 'auditoria_id')


class RegistroFirmantes:

    # -- escritura --
    def registrar(self, nro_devengado, firmante, cargo, cuil, fecha_firma, nro_comprobante,
                  cuit, proveedor, archivo, carpeta, estado_lote, monto_factura=None,
                  usuario=None, auditoria_id=None, fecha_auditoria=None):
        """Alta o actualización (gana la última auditoría) de un devengado."""
        if not nro_devengado or not firmante:
            return False
        fila = {
            'nro_devengado': nro_devengado,
            'firmante': firmante,
            'cargo': cargo or '',
            'cuil': cuil or '',
            'fecha_firma': fecha_firma or '',
            'nro_comprobante': nro_comprobante or '',
            'cuit': cuit or '',
            'proveedor': proveedor or '',
            'archivo': archivo or '',
            'carpeta': carpeta or '',
            'estado_lote': estado_lote or '',
            'monto_factura': monto_factura,
            'computa': estado_lote == 'APROBADO',
            'fecha_auditoria': fecha_auditoria or datetime.now().replace(microsecond=0),
            'usuario': usuario,
            'auditoria_id': auditoria_id,
        }
        try:
            with db.engine.begin() as cx:
                cx.execute(delete(db.firmantes).where(db.firmantes.c.nro_devengado == nro_devengado))
                cx.execute(db.firmantes.insert().values(**fila))
        except Exception as e:
            logger.error("No se pudo guardar el firmante del devengado %s: %s", nro_devengado, e)
            return False
        return True

    # -- lectura --
    def entradas(self):
        with db.engine.connect() as cx:
            filas = cx.execute(select(db.firmantes)).mappings().all()
        salida = []
        for f in filas:
            e = {k: f[k] for k in _CAMPOS}
            if isinstance(e['fecha_auditoria'], datetime):
                e['fecha_auditoria'] = e['fecha_auditoria'].isoformat(timespec='seconds')
            salida.append(e)
        return salida

    def cantidad(self):
        with db.engine.connect() as cx:
            return cx.execute(select(func.count()).select_from(db.firmantes)).scalar_one()


registro_firmantes = RegistroFirmantes()
