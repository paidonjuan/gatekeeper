"""Pruebas automatizadas del sistema Gatekeeper v3.0.

Ejecutar con:
    python -m unittest discover -s tests -v
"""

import io
import os
import re
import sys
import tempfile
import unittest
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path
from unittest import mock

from openpyxl import load_workbook

# Asegurar que la raíz del proyecto esté en sys.path y usar SQLite temporal.
_ROOT = str(Path(__file__).resolve().parent.parent)
if _ROOT not in sys.path:
    sys.path.insert(0, _ROOT)

_TMP_DIR = tempfile.mkdtemp(prefix='gatekeeper_test_')
os.environ['DATABASE_URL'] = f"sqlite:///{os.path.join(_TMP_DIR, 'test.db')}"
os.environ['SECRET_KEY'] = 'clave-de-prueba-para-tests-unitarios'

import app as gk_app  # noqa: E402
import auth  # noqa: E402
import db  # noqa: E402
import extractor  # noqa: E402
import registro as reg  # noqa: E402
import suaf  # noqa: E402
import validador  # noqa: E402


def _extraer_csrf(html_bytes):
    texto = html_bytes.decode('utf-8')
    m = re.search(r'name="csrf_token"\s+value="([^"]+)"', texto)
    if not m:
        m = re.search(r'name="csrf-token"\s+content="([^"]+)"', texto)
    assert m, 'No se encontró token CSRF en el HTML'
    return m.group(1)


def _login_cliente(client, usuario='admin', clave='Password123', es_admin=True):
    if not auth.buscar_usuario(usuario):
        auth.crear_usuario(usuario, 'Admin Test', clave, es_admin=es_admin)
    r_get = client.get('/login')
    token = _extraer_csrf(r_get.data)
    r_post = client.post(
        '/login',
        data={'usuario': usuario, 'clave': clave, 'csrf_token': token},
        follow_redirects=False,
    )
    assert r_post.status_code == 302
    r_home = client.get('/')
    assert r_home.status_code == 200
    return _extraer_csrf(r_home.data)


def _carpeta_base():
    return {
        'DUEE': {
            'contenido_valido': True, 'archivo': 'duee.pdf',
            'cuit': '30712345678', 'monto': 1000.0, 'nro_duee': '123',
        },
        'FACTURAS': [{
            'contenido_valido': True, 'archivo': 'fac.pdf',
            'cuit': '30712345678', 'monto': 1000.0, 'nro_comprobante': '00001-00000001',
            'tiene_firma_digital': True, 'info_firma': {'firmantes': ['Juan Perez']},
        }],
        'JUSTIFICACIONES': [{
            'contenido_valido': True, 'archivo': 'just.pdf',
            'nro_comprobante': '00001-00000001',
            'tiene_firma_digital': True, 'info_firma': {'firmantes': ['Juan Perez']},
        }],
        'ANEXO2': {
            'contenido_valido': True, 'archivo': 'anexo2.pdf',
            'total_general': 1000.0,
            'comprobantes': [{'nro_comprobante': '00001-00000001', 'importe': 1000.0}],
        },
    }


class TestGatekeeper(unittest.TestCase):
    def setUp(self):
        with db.engine.begin() as cx:
            for tabla in (
                db.suaf_filas, db.suaf_reportes, db.decisiones_computa,
                db.topes_cargo, db.facturas_firmadas, db.auditorias, db.usuarios,
            ):
                cx.execute(tabla.delete())
        with auth._fallidos_lock:
            auth._fallidos.clear()
            auth._fallidos_ip.clear()
        with suaf.almacen_suaf._lock:
            suaf.almacen_suaf._filas = []
            suaf.almacen_suaf._meta = None
            suaf.almacen_suaf._por_comp_cuit = {}
            suaf.almacen_suaf._por_comp = {}
            suaf.almacen_suaf._por_dev = {}
            suaf.almacen_suaf._descartados = {}
            suaf.almacen_suaf._reporte_id = None
            suaf.almacen_suaf._ultimo_chequeo = 0.0

    # ---- Zona horaria Argentina ----
    def test_ahora_y_hoy_argentina(self):
        ahora = db.ahora_ar()
        esperado = datetime.now(timezone(timedelta(hours=-3))).replace(tzinfo=None, microsecond=0)
        self.assertIsNone(ahora.tzinfo)
        self.assertLess(abs((ahora - esperado).total_seconds()), 5)
        self.assertEqual(db.hoy_ar(), esperado.date())

    # ---- Extractor ----
    def test_normalizar_monto_incluye_cero_y_formatos(self):
        self.assertEqual(extractor.normalizar_monto(0), 0.0)
        self.assertEqual(extractor.normalizar_monto('0,00'), 0.0)
        self.assertEqual(extractor.normalizar_monto('$ 1.234.567,89'), 1234567.89)
        self.assertEqual(extractor.normalizar_monto('1,234,567.89'), 1234567.89)
        self.assertIsNone(extractor.normalizar_monto(''))
        self.assertIsNone(extractor.normalizar_monto(None))

    def test_extraer_factura_monto_menor_a_100(self):
        texto = (
            "FACTURA B\n"
            "CUIT: 30-71234567-8\n"
            "N° 00001-00000123\n"
            "Fecha: 10/03/2026\n"
            "TOTAL: $ 45,50\n"
        )
        datos = extractor.extraer_datos_factura(texto)
        self.assertEqual(datos['monto'], 45.50)
        self.assertEqual(datos['cuit'], '30712345678')
        self.assertEqual(datos['nro_comprobante'], '00001-00000123')

    def test_procesar_carpeta_acepta_pdf_mayusculas(self):
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp)
            (p / 'FACTURA_01.PDF').write_bytes(b'%PDF-1.4')
            (p / 'duee.pdf').write_bytes(b'%PDF-1.4')
            vistos = []

            def fake_procesar(path):
                vistos.append(path.name)
                return {'tipo': 'DESCONOCIDO', 'archivo': path.name}

            with mock.patch.object(extractor, 'procesar_documento', side_effect=fake_procesar):
                extractor.procesar_carpeta(p)
            self.assertEqual(sorted(vistos), ['FACTURA_01.PDF', 'duee.pdf'])

    # ---- Validador ----
    def test_validador_aprobado_completo(self):
        rep = validador.ejecutar_auditoria(_carpeta_base())
        self.assertEqual(rep.estado_final, validador.EstadoValidacion.APROBADO)

    def test_validador_nivel2_advierte_si_falta_cuit(self):
        datos = _carpeta_base()
        datos['DUEE']['cuit'] = None
        rep = validador.ejecutar_auditoria(datos)
        self.assertEqual(rep.estado_final, validador.EstadoValidacion.ADVERTENCIA)
        r2 = [v for v in rep.validaciones if 'Nivel 2' in v.nivel][0]
        self.assertEqual(r2.estado, validador.EstadoValidacion.ADVERTENCIA)

    def test_validador_nivel3_advierte_si_falta_total_anexo(self):
        datos = _carpeta_base()
        datos['ANEXO2']['total_general'] = None
        rep = validador.ejecutar_auditoria(datos)
        self.assertEqual(rep.estado_final, validador.EstadoValidacion.ADVERTENCIA)
        r3 = [v for v in rep.validaciones if 'Nivel 3' in v.nivel][0]
        self.assertEqual(r3.estado, validador.EstadoValidacion.ADVERTENCIA)

    # ---- Registro (UPSERT) y SUAF ----
    def test_registro_upsert_respeta_fecha_mas_reciente(self):
        t1 = datetime(2026, 3, 10, 10, 0, 0)
        t2 = datetime(2026, 3, 12, 10, 0, 0)
        t0 = datetime(2026, 3, 8, 10, 0, 0)

        self.assertTrue(reg.registro_firmantes.registrar(
            '00001-00000010', '30-71234567-8', 'Ana Lopez', cargo='DIRECTOR',
            estado_lote='RECHAZADO', fecha_auditoria=t1,
        ))
        self.assertFalse(reg.registro_firmantes.registrar(
            '00001-00000010', '30-71234567-8', 'Otro Firmante', cargo='OTRO',
            estado_lote='APROBADO', fecha_auditoria=t0,
        ))
        self.assertTrue(reg.registro_firmantes.registrar(
            '00001-00000010', '30-71234567-8', 'Ana Lopez', cargo='SUBSECRETARIO',
            estado_lote='APROBADO', fecha_auditoria=t2,
        ))

        entradas = reg.registro_firmantes.entradas()
        self.assertEqual(len(entradas), 1)
        self.assertEqual(entradas[0]['cargo'], 'SUBSECRETARIO')
        self.assertTrue(entradas[0]['computa'])

    def test_decisiones_y_topes_upsert(self):
        reg.registro_firmantes.registrar('00001-00000011', '30712345678', 'Carlos Ruiz', cargo='Director')
        clave = reg.clave_factura('00001-00000011', '30712345678')
        reg.decidir(clave, True, 'admin')
        reg.decidir(clave, False, 'admin2')
        decs = reg.decisiones()
        self.assertFalse(decs[clave]['computa'])
        self.assertEqual(decs[clave]['usuario'], 'admin2')
        reg.decidir(clave, None, 'admin2')
        self.assertNotIn(clave, reg.decisiones())

        reg.guardar_tope('Director', 100000, 'admin')
        reg.guardar_tope('DIRECTOR', 250000, 'admin2')
        topes = reg.topes()
        self.assertEqual(topes['DIRECTOR']['tope'], 250000.0)
        reg.guardar_tope('Director', None, 'admin2')
        self.assertNotIn('DIRECTOR', reg.topes())

    def test_resumen_30_dias_deshabilita_importe_suaf_ilegible(self):
        hoy = db.hoy_ar()
        fecha_txt = hoy.strftime('%d/%m/%Y')
        csv_bytes = (
            "NRO_REFERENCIA_DEVENGADO;NRO_COMPROBANTE;ESTADO_CAB_DEVENGADO;"
            "NRO_OBJETO_GASTO;IMPORTE_ITEM_EJER_VIGENTE;CUIT_BENEFICIARIO_PAGO;"
            "BENEFICIARIO_PAGO;FECHA_CONFORMACION\n"
            f'DEV-999;="00001-00000055";Pagado;211;NO_ES_NUMERO;30712345678;PROVEEDOR SA;{fecha_txt}\n'
        ).encode('utf-8')
        suaf.almacen_suaf.cargar(csv_bytes, 'suaf.csv', 'admin')
        reg.registro_firmantes.registrar(
            '00001-00000055', '30712345678', 'Maria Gomez', cargo='DIRECTOR',
            estado_lote='APROBADO',
        )
        res = gk_app._resumen_30_dias(hoy=hoy)
        self.assertEqual(len(res['facturas']), 1)
        fac = res['facturas'][0]
        self.assertFalse(fac['computa'])
        self.assertFalse(fac['se_puede_sumar'])
        self.assertIn('ilegible', fac['motivo'].lower())

    # ---- Seguridad HTTP, CSRF, Logout POST, Excel en memoria ----
    def test_seguridad_csrf_logout_y_rate_limit(self):
        client = gk_app.app.test_client()

        self.assertEqual(client.get('/salud').status_code, 200)
        self.assertEqual(client.get('/api/historial').status_code, 401)

        auth.crear_usuario('juan', 'Juan Test', 'ClaveSegura1', es_admin=True)
        r_sin_csrf = client.post('/login', data={'usuario': 'juan', 'clave': 'ClaveSegura1'})
        self.assertEqual(r_sin_csrf.status_code, 200)
        self.assertIn('venció', r_sin_csrf.data.decode('utf-8'))

        # Rate limit por (IP, usuario): bloquea IP 1 sin bloquear IP 2
        r_get = client.get('/login')
        tok = _extraer_csrf(r_get.data)
        for _ in range(auth.MAX_FALLIDOS):
            client.post(
                '/login',
                data={'usuario': 'juan', 'clave': 'incorrecta', 'csrf_token': tok},
                headers={'X-Forwarded-For': '10.0.0.1'},
            )
        r_bloqueado = client.post(
            '/login',
            data={'usuario': 'juan', 'clave': 'ClaveSegura1', 'csrf_token': tok},
            headers={'X-Forwarded-For': '10.0.0.1'},
        )
        self.assertEqual(r_bloqueado.status_code, 200)
        self.assertIn('Demasiados intentos', r_bloqueado.data.decode('utf-8'))

        r_otra_ip = client.post(
            '/login',
            data={'usuario': 'juan', 'clave': 'ClaveSegura1', 'csrf_token': tok},
            headers={'X-Forwarded-For': '10.0.0.2'},
        )
        self.assertEqual(r_otra_ip.status_code, 302)

        r_home = client.get('/')
        api_csrf = _extraer_csrf(r_home.data)
        self.assertEqual(
            client.post('/api/topes', json={'cargo': 'DIRECTOR', 'tope': 5000}).status_code, 403
        )
        r_ok = client.post(
            '/api/topes',
            json={'cargo': 'DIRECTOR', 'tope': 5000},
            headers={'X-CSRF-Token': api_csrf},
        )
        self.assertEqual(r_ok.status_code, 200)

        self.assertEqual(client.get('/logout').status_code, 405)
        self.assertEqual(client.post('/logout').status_code, 403)
        r_out = client.post('/logout', data={'csrf_token': api_csrf})
        self.assertEqual(r_out.status_code, 302)
        self.assertEqual(client.get('/api/historial').status_code, 401)

    def test_excel_en_memoria_y_zip_mayusculas(self):
        client = gk_app.app.test_client()
        csrf = _login_cliente(client)

        r_xlsx = client.get('/api/consumo30/exportar')
        self.assertEqual(r_xlsx.status_code, 200)
        wb = load_workbook(io.BytesIO(r_xlsx.data))
        self.assertIn('Últimos 30 días', wb.sheetnames)

        buf_ind = gk_app.generar_excel_individual({}, 'APROBADO', 'abc12345')
        wb_ind = load_workbook(buf_ind)
        self.assertIn('v3.0', wb_ind['Auditoría DUEE']['A1'].value)

        buf_lot = gk_app.generar_excel_consolidado([], 'abc12345')
        wb_lot = load_workbook(buf_lot)
        self.assertIn('v3.0', wb_lot['Resumen']['A1'].value)

        zbuf = io.BytesIO()
        with zipfile.ZipFile(zbuf, 'w'):
            pass
        zbuf.seek(0)
        r_zip = client.post(
            '/api/auditar_lotes',
            data={'zip_file': (zbuf, 'LOTE.ZIP')},
            headers={'X-CSRF-Token': csrf},
            content_type='multipart/form-data',
        )
        self.assertEqual(r_zip.status_code, 200)
        self.assertEqual(r_zip.get_json()['resultados'], [])

    def test_plantilla_index_corregida(self):
        client = gk_app.app.test_client()
        _login_cliente(client)
        html = client.get('/').data.decode('utf-8')
        self.assertNotIn('ondragover="ev.preventDefault()', html)
        self.assertIn('ondragover="event.preventDefault()', html)
        self.assertIn('<meta name="csrf-token"', html)
        self.assertIn('action="/logout"', html)
        self.assertIn('${_esc(f.name)}', html)
        self.assertIn('${_esc(r.carpeta)}', html)

    def test_formularios_usuarios_y_mi_clave_con_csrf(self):
        client = gk_app.app.test_client()
        _login_cliente(client, usuario='admin', clave='Password123', es_admin=True)

        # /usuarios: crear usuario requiere CSRF
        r_u = client.get('/usuarios')
        self.assertEqual(r_u.status_code, 200)
        tok = _extraer_csrf(r_u.data)
        self.assertEqual(
            client.post('/usuarios', data={'accion': 'crear', 'usuario': 'pepe', 'nombre': 'Pepe', 'clave': 'Clave1234'}).status_code,
            403,
        )
        r_ok = client.post('/usuarios', data={
            'csrf_token': tok, 'accion': 'crear', 'usuario': 'pepe',
            'nombre': 'Pepe', 'clave': 'Clave1234',
        })
        self.assertEqual(r_ok.status_code, 200)
        self.assertIsNotNone(auth.buscar_usuario('pepe'))

        # /mi-clave: cambiar contraseña propia con CSRF
        r_mc = client.get('/mi-clave')
        self.assertEqual(r_mc.status_code, 200)
        tok_mc = _extraer_csrf(r_mc.data)
        r_mc_ok = client.post('/mi-clave', data={
            'csrf_token': tok_mc, 'actual': 'Password123',
            'nueva': 'NuevaClave456', 'repetir': 'NuevaClave456',
        })
        self.assertEqual(r_mc_ok.status_code, 200)
        self.assertIn('Contraseña cambiada', r_mc_ok.data.decode('utf-8'))


if __name__ == '__main__':
    unittest.main()
