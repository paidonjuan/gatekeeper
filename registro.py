"""
Registro permanente de firmantes (conformantes) por FACTURA.

El reporte SUAF no dice quién conformó cada factura: eso solo se sabe al auditar el PDF
(firma digital). Como las facturas se auditan ANTES del visado, muchas todavía no figuran en
SUAF en ese momento. Por eso el firmante se guarda por factura (N° de comprobante + CUIT) y el
devengado se busca recién al emitir cada reporte, en el SUAF vigente: cuando la factura aparece
en un reporte posterior, entra sola al consumo por firmante.

La base es compartida: el registro junta lo auditado por TODOS los usuarios.
"""

import logging
from datetime import datetime

from sqlalchemy import func, select

import db
from suaf import clave_comprobante, cuit_digitos

logger = logging.getLogger('gatekeeper.registro')

_CAMPOS = ('clave', 'nro_comprobante', 'cuit', 'firmante', 'cargo', 'cuil', 'fecha_firma',
           'proveedor', 'archivo', 'carpeta', 'estado_lote', 'monto_factura', 'computa',
           'fecha_auditoria', 'usuario', 'auditoria_id')


def clave_factura(nro_comprobante, cuit):
    """'00003-00002861' + '20-24367377-2' -> '3-2861|20243673772'. None si no se puede armar."""
    c = clave_comprobante(nro_comprobante)
    if c is None:
        return None
    return f"{c[0]}-{c[1]}|{cuit_digitos(cuit) or ''}"


def _a_fecha(valor):
    if isinstance(valor, datetime):
        return valor.replace(microsecond=0)
    try:
        return datetime.fromisoformat(str(valor)).replace(microsecond=0)
    except (TypeError, ValueError):
        return None


class RegistroFirmantes:

    # -- escritura --
    def registrar(self, nro_comprobante, cuit, firmante, cargo=None, cuil=None, fecha_firma=None,
                  proveedor=None, archivo=None, carpeta=None, estado_lote=None, monto_factura=None,
                  usuario=None, auditoria_id=None, fecha_auditoria=None):
        """Alta o actualización de una factura. Gana la auditoría más reciente."""
        clave = clave_factura(nro_comprobante, cuit)
        if not clave or not firmante:
            return False
        fecha = _a_fecha(fecha_auditoria) or datetime.now().replace(microsecond=0)
        fila = {
            'clave': clave,
            'nro_comprobante': nro_comprobante or '',
            'cuit': cuit_digitos(cuit) or (cuit or ''),
            'firmante': firmante,
            'cargo': cargo or '',
            'cuil': cuil or '',
            'fecha_firma': fecha_firma or '',
            'proveedor': proveedor or '',
            'archivo': archivo or '',
            'carpeta': carpeta or '',
            'estado_lote': estado_lote or '',
            'monto_factura': float(monto_factura) if monto_factura is not None else None,
            'computa': estado_lote == 'APROBADO',
            'fecha_auditoria': fecha,
            'usuario': usuario,
            'auditoria_id': auditoria_id,
        }
        t = db.facturas_firmadas
        try:
            with db.engine.begin() as cx:
                previa = cx.execute(select(t.c.fecha_auditoria).where(t.c.clave == clave)).first()
                if previa is not None:
                    if previa.fecha_auditoria and previa.fecha_auditoria > fecha:
                        return False          # ya hay una auditoría más nueva de esta factura
                    cx.execute(t.delete().where(t.c.clave == clave))
                cx.execute(t.insert().values(**fila))
        except Exception as e:
            logger.error("No se pudo guardar el firmante de la factura %s: %s", clave, e)
            return False
        return True

    def registrar_cruce(self, cruce, carpeta=None, usuario=None, auditoria_id=None,
                        fecha_auditoria=None):
        """Registra las facturas de un cruce que tienen un único firmante legible.
        No depende de que la factura figure en SUAF."""
        n = 0
        for item in cruce or []:
            conf = item.get('conformantes') or []
            if len(conf) != 1 or not conf[0].get('nombre'):
                continue
            c = conf[0]
            n += self.registrar(
                item.get('nro_comprobante'), item.get('cuit'), c['nombre'], c.get('cargo'),
                c.get('cuil'), c.get('fecha_firma'), item.get('razon_social'), item.get('archivo'),
                carpeta, item.get('estado_lote'), item.get('monto'), usuario=usuario,
                auditoria_id=auditoria_id, fecha_auditoria=fecha_auditoria)
        return n

    # -- lectura --
    def entradas(self):
        """Todas las facturas registradas, la auditoría más nueva primero."""
        t = db.facturas_firmadas
        with db.engine.connect() as cx:
            filas = cx.execute(select(t).order_by(t.c.fecha_auditoria.desc())).mappings().all()
        salida = []
        for f in filas:
            e = {k: f[k] for k in _CAMPOS}
            if isinstance(e['fecha_auditoria'], datetime):
                e['fecha_auditoria'] = e['fecha_auditoria'].isoformat(timespec='seconds')
            salida.append(e)
        return salida

    def cantidad(self):
        with db.engine.connect() as cx:
            return cx.execute(select(func.count()).select_from(db.facturas_firmadas)).scalar_one()

    # -- migración (una sola vez) --
    def migrar(self):
        """Arma el registro por factura a partir de lo que ya había:
        1) el registro viejo por devengado (tabla firmantes),
        2) el historial de auditorías (recupera las facturas que al auditarlas no figuraban
           en SUAF y por eso no se habían registrado)."""
        marca = 'registro_por_factura_v1'
        with db.engine.connect() as cx:
            if cx.execute(select(db.sistema.c.clave).where(db.sistema.c.clave == marca)).first():
                return 0
            viejos = cx.execute(select(db.firmantes)).mappings().all()
            auditorias = cx.execute(select(db.auditorias.c.id, db.auditorias.c.usuario,
                                           db.auditorias.c.fecha, db.auditorias.c.resultado)
                                    .order_by(db.auditorias.c.fecha)).all()
        n = 0
        for v in viejos:
            n += self.registrar(v['nro_comprobante'], v['cuit'], v['firmante'], v['cargo'], v['cuil'],
                                v['fecha_firma'], v['proveedor'], v['archivo'], v['carpeta'],
                                v['estado_lote'], v['monto_factura'], usuario=v['usuario'],
                                auditoria_id=v['auditoria_id'], fecha_auditoria=v['fecha_auditoria'])
        for a in auditorias:
            res = db.de_json(a.resultado, {}) or {}
            if res.get('tipo') == 'lotes':
                grupos = [(r.get('carpeta'), r.get('cruce_suaf')) for r in res.get('resultados', [])]
            else:
                grupos = [(None, res.get('cruce_suaf'))]
            for carpeta, cruce in grupos:
                n += self.registrar_cruce(cruce, carpeta, a.usuario, a.id, a.fecha)
        with db.engine.begin() as cx:
            cx.execute(db.sistema.insert().values(clave=marca,
                                                  valor=datetime.now().isoformat(timespec='seconds')))
        logger.info("Registro por factura armado: %d altas/actualizaciones", n)
        return n


registro_firmantes = RegistroFirmantes()
