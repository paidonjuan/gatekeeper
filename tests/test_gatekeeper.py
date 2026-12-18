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
from sqlalchemy import inspect, select, text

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
import notas_pedido as np_mod  # noqa: E402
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
                db.notas_pedido_alertas_log, db.notas_pedido_historial, db.notas_de_pedido,
                db.solicitantes_notas, db.sistema, db.suaf_filas, db.suaf_reportes,
                db.decisiones_computa, db.topes_cargo, db.facturas_firmadas,
                db.auditorias, db.usuarios,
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

    # ---- Notas de pedido (días hábiles, sync, observaciones, alertas y bot API) ----
    def test_dias_habiles_excluye_fin_de_semana(self):
        # Viernes 06/03/2026 10:00 -> Lunes 09/03/2026 10:00 = 1.0 día hábil exacto
        viernes = datetime(2026, 3, 6, 10, 0, 0)
        lunes_10 = datetime(2026, 3, 9, 10, 0, 0)
        lunes_11 = datetime(2026, 3, 9, 11, 0, 0)
        martes_11 = datetime(2026, 3, 10, 11, 0, 0)
        self.assertAlmostEqual(np_mod.dias_habiles_desde(viernes, lunes_10), 1.0, places=4)
        self.assertGreater(np_mod.dias_habiles_desde(viernes, lunes_11), 1.0)
        self.assertGreater(np_mod.dias_habiles_desde(viernes, martes_11), 2.0)

        # Jueves 05/03/2026 10:00 -> Lunes 09/03/2026 11:00 > 2 días hábiles
        jueves = datetime(2026, 3, 5, 10, 0, 0)
        self.assertGreater(np_mod.dias_habiles_desde(jueves, lunes_11), 2.0)

    def test_notas_pedido_sync_cambios_estado_y_observaciones(self):
        t0 = datetime(2026, 3, 2, 9, 0, 0)  # lunes
        csv1 = (
            "NRO_NOTA_PEDIDO;ESTADO;AREA;IMPORTE;FECHA_ESTADO\n"
            "NP-100;A autorizar;Compras;125000,50;02/03/2026 09:00:00\n"
            "NP-200;Autorizado;Obras;80000,00;02/03/2026 09:00:00\n"
        ).encode('utf-8')
        notas = np_mod.parsear_archivo_notas(csv1, 'reporte_np.csv')
        res1 = np_mod.sincronizar_notas(notas, origen='bot_suaf', nombre_archivo='reporte_np.csv')
        self.assertEqual(res1['nuevas'], 2)
        self.assertEqual(res1['cambios_estado'], 0)

        # Ambas aparecen pendientes de observaciones para el bot
        pend = np_mod.notas_sin_observaciones()
        self.assertEqual({p['nro_nota'] for p in pend}, {'NP-100', 'NP-200'})

        # El bot carga observaciones (una con texto y otra vacía en SUAF)
        np_mod.actualizar_observaciones([
            {'nro_nota': 'NP-100', 'observaciones': 'Urgente para hospital'},
            {'nro_nota': 'NP-200', 'observaciones': ''},
        ], origen='bot_suaf')
        self.assertEqual(np_mod.notas_sin_observaciones(), [])

        # Re-sync: NP-100 sigue en 'A autorizar' (no debe pisar fecha ni obs), NP-200 pasa a 'Anulada'
        csv2 = (
            "NRO_NOTA_PEDIDO;ESTADO;AREA;IMPORTE\n"
            "NP-100;A autorizar;Compras;125000,50\n"
            "NP-200;Anulada;Obras;80000,00\n"
        ).encode('utf-8')
        res2 = np_mod.sincronizar_notas(np_mod.parsear_archivo_notas(csv2, 'rep2.csv'), origen='bot_suaf')
        self.assertEqual(res2['nuevas'], 0)
        self.assertEqual(res2['cambios_estado'], 1)

        lista = {n['nro_nota']: n for n in np_mod.listar_notas(ahora=t0 + timedelta(days=2))['notas']}
        self.assertEqual(lista['NP-100']['fecha_ultimo_cambio_iso'], '2026-03-02T09:00:00')
        self.assertEqual(lista['NP-100']['observaciones'], 'Urgente para hospital')
        self.assertEqual(len(np_mod.obtener_historial_nota('NP-200')), 2)

    def test_notas_pedido_alertas_mail_y_no_duplica_en_el_dia(self):
        # Ahora: Miércoles 18/03/2026 10:00
        # - 02/03 09:00 -> 18/03 10:00 = 12+ días hábiles (>10 -> alerta 'anular')
        # - 10/03 09:00 -> 18/03 10:00 = 6+ días hábiles (>5 -> alerta 'a_autorizar' / 'generado')
        # - 13/03 09:00 -> 18/03 10:00 = 3+ días hábiles (<=5 -> sin alerta)
        # - 09/03 09:00 -> 18/03 10:00 = 7+ días hábiles (Autorizado <=10 -> sin alerta)
        np_mod.sincronizar_notas([
            {'nro_nota': 'NP-GEN', 'estado': 'Generado', 'fecha_estado': '10/03/2026 09:00:00', 'area': 'A0'},
            {'nro_nota': 'NP-AUT', 'estado': 'P/Autorizar', 'fecha_estado': '10/03/2026 09:00:00', 'area': 'A1'},
            {'nro_nota': 'NP-ANU', 'estado': 'Autorizado', 'fecha_estado': '02/03/2026 09:00:00', 'area': 'A2'},
            {'nro_nota': 'NP-OK-GEN', 'estado': 'Generado', 'fecha_estado': '13/03/2026 09:00:00', 'area': 'A3'},
            {'nro_nota': 'NP-OK-AUT', 'estado': 'P/Autorizar', 'fecha_estado': '13/03/2026 09:00:00', 'area': 'A4'},
            {'nro_nota': 'NP-OK-ANU', 'estado': 'Autorizado', 'fecha_estado': '09/03/2026 09:00:00', 'area': 'A5'},
        ], origen='bot')
        np_mod.guardar_destinatarios('destino1@cba.gov.ar, destino2@cba.gov.ar', 'admin')

        enviados = []

        def fake_smtp(dest, asunto, txt, html_body):
            enviados.append((dest, asunto, txt, html_body))

        ahora = datetime(2026, 3, 18, 10, 0, 0)  # miércoles
        r1 = np_mod.enviar_alertas(origen='bot', forzar=False, ahora=ahora, _enviador=fake_smtp)
        self.assertEqual(r1['enviados'], 3)
        self.assertEqual(r1['generado'], 1)
        self.assertEqual(r1['a_autorizar'], 1)
        self.assertEqual(r1['anular'], 1)
        self.assertEqual(len(enviados), 3)
        self.assertIn('NP-GEN', enviados[0][2])
        self.assertIn('NP-AUT', enviados[1][2])
        self.assertIn('NP-ANU', enviados[2][2])
        for _, _, txt, _ in enviados:
            self.assertNotIn('NP-OK-GEN', txt)
            self.assertNotIn('NP-OK-AUT', txt)
            self.assertNotIn('NP-OK-ANU', txt)

        # Segundo intento el mismo día sin forzar -> 0 correos
        r2 = np_mod.enviar_alertas(origen='bot', forzar=False, ahora=ahora + timedelta(hours=2), _enviador=fake_smtp)
        self.assertEqual(r2['enviados'], 0)
        self.assertEqual(len(enviados), 3)

        # Con forzar=True -> vuelve a enviar los tres
        r3 = np_mod.enviar_alertas(origen='admin', forzar=True, ahora=ahora + timedelta(hours=3), _enviador=fake_smtp)
        self.assertEqual(r3['enviados'], 3)
        self.assertEqual(len(np_mod.historial_alertas()), 6)

    def test_alertas_envia_resumen_general_e_individual_por_solicitante(self):
        np_mod.guardar_solicitantes([
            {
                'cuit': '20-11111111-1',
                'dni': '11111111',
                'nombre': 'Ana',
                'apellido': 'Perez',
                'mail': 'ana.perez@cba.gov.ar',
            },
            {
                'cuit': '27-22222222-2',
                'dni': '22222222',
                'nombre': 'Luis',
                'apellido': 'Gomez',
                'mail': 'luis.gomez@cba.gov.ar',
            },
        ], 'admin')
        np_mod.sincronizar_notas([
            {
                'nro_nota': 'NP-ANA-1', 'estado': 'Generado',
                'fecha_estado': '10/03/2026 09:00:00', 'solicitante_cuit': '20-11111111-1',
            },
            {
                'nro_nota': 'NP-ANA-2', 'estado': 'Autorizado',
                'fecha_estado': '02/03/2026 09:00:00', 'solicitante_cuit': '20-11111111-1',
            },
            {
                'nro_nota': 'NP-LUIS-1', 'estado': 'P/Autorizar',
                'fecha_estado': '10/03/2026 09:00:00', 'solicitante_cuit': '27-22222222-2',
            },
        ], origen='bot')
        np_mod.guardar_destinatarios('admin.alertas@cba.gov.ar', 'admin')

        enviados = []

        def fake_smtp(dest, asunto, txt, html_body):
            enviados.append((dest, asunto, txt, html_body))

        ahora = datetime(2026, 3, 18, 10, 0, 0)
        res = np_mod.enviar_alertas(origen='bot', forzar=False, ahora=ahora, _enviador=fake_smtp)

        self.assertEqual(res['enviados_generales'], 3)
        self.assertEqual(res['enviados_individuales'], 2)
        self.assertEqual(res['enviados'], 5)

        por_dest = {tuple(dest): (asunto, txt, html_body) for dest, asunto, txt, html_body in enviados}
        asunto_ana, txt_ana, html_ana = por_dest[('ana.perez@cba.gov.ar',)]
        self.assertIn('2 nota(s)', asunto_ana)
        self.assertIn('NP-ANA-1', txt_ana)
        self.assertIn('Generado', txt_ana)
        self.assertIn('NP-ANA-2', txt_ana)
        self.assertIn('Autorizado', txt_ana)
        self.assertIn('días hábiles demorados', txt_ana)
        self.assertNotIn('NP-LUIS-1', html_ana)

        _, txt_luis, _ = por_dest[('luis.gomez@cba.gov.ar',)]
        self.assertIn('NP-LUIS-1', txt_luis)
        self.assertIn('P/Autorizar', txt_luis)
        self.assertNotIn('NP-ANA-1', txt_luis)

        # No duplica en el mismo día
        res2 = np_mod.enviar_alertas(origen='bot', forzar=False, ahora=ahora + timedelta(hours=1), _enviador=fake_smtp)
        self.assertEqual(res2['enviados'], 0)

    def test_solicitantes_notas_se_relacionan_por_cuit(self):
        np_mod.sincronizar_notas([
            {'nro_nota': 'NP-CUIT', 'estado': 'Generado', 'solicitante_cuit': '20-12345678-9'},
            {'nro_nota': 'NP-SIN-CONTACTO', 'estado': 'Generado', 'solicitante_cuit': '27-12345678-6'},
        ], origen='bot')
        filas = np_mod.guardar_solicitantes([{
            'cuit': '20-12345678-9',
            'dni': '12.345.678',
            'nombre': 'Ana',
            'apellido': 'Pérez',
            'mail': 'ANA@EXAMPLE.COM',
        }], 'admin')

        self.assertEqual(filas[0], {
            'cuit': '20123456789', 'dni': '12345678', 'nombre': 'Ana',
            'apellido': 'Pérez', 'mail': 'ana@example.com',
        })
        destinatarios = np_mod.notas_con_destinatario()
        self.assertEqual(len(destinatarios), 1)
        self.assertEqual(destinatarios[0]['nro_nota'], 'NP-CUIT')
        self.assertEqual(destinatarios[0]['mail'], 'ana@example.com')

        actualizadas = np_mod.sincronizar_notas([
            {'nro_nota': 'NP-CUIT', 'estado': 'A autorizar', 'solicitante_cuit': '20123456789'},
        ], origen='bot')
        self.assertEqual(actualizadas['actualizadas'], 1)
        self.assertEqual(np_mod.notas_con_destinatario()[0]['estado'], 'A autorizar')

        with self.assertRaises(np_mod.ErrorNotasPedido):
            np_mod.guardar_solicitantes([{
                'cuit': '20-12345678-9', 'dni': '1', 'nombre': 'Ana',
                'apellido': 'Pérez', 'mail': 'no-es-mail',
            }], 'admin')

    def test_padron_vive_en_la_misma_base_de_datos(self):
        self.assertTrue(inspect(db.engine).has_table('solicitantes_notas'))
        self.assertTrue(inspect(db.engine).has_table('notas_de_pedido'))
        np_mod.guardar_solicitantes([{
            'cuit': '20-12345678-9',
            'dni': '12345678',
            'nombre': 'Ana',
            'apellido': 'Pérez',
            'mail': 'ana@example.com',
        }], 'admin')
        with db.engine.connect() as cx:
            contacto = cx.execute(
                select(db.solicitantes_notas).where(db.solicitantes_notas.c.cuit == '20123456789')
            ).mappings().one()
        self.assertEqual(contacto['mail'], 'ana@example.com')

    def test_reporte_estado_documentos_resuelve_creador_por_dni(self):
        np_mod.guardar_solicitantes([{
            'cuit': '20-30327921-9',
            'dni': '30327921',
            'nombre': 'Juan',
            'apellido': 'Creador',
            'mail': 'juan.creador@example.com',
        }], 'admin')

        csv_estado = (
            "REPORTE ESTADO DE DOCUMENTOS\n"
            "TIPO DOCUMENTO;NÚMERO DOCUMENTO;ESTADO;FECHA;USUARIO\n"
            "Nota de Pedido;2026/001622;GENERADO;11/12/2026 12:59:36;D30327921-,\n"
            "Nota de Pedido;2026/001622;P/AUTORIZAR;12/12/2026 09:00:00;D29062193-,\n"
            "Nota de Pedido;2026/001622;AUTORIZADO;12/12/2026 10:15:00;D16083138-THEILER,DARIO\n"
            "Nota de Pedido;2026/001699;GENERADO;12/12/2026 11:00:00;D99999999-,\n"
        ).encode('utf-8')

        notas = np_mod.parsear_archivo_notas(csv_estado, 'estado_docs.csv')
        self.assertEqual(len(notas), 2)
        n_ok = next(n for n in notas if n['nro_nota'] == '2026/001622')
        self.assertEqual(n_ok['estado'], 'AUTORIZADO')
        self.assertEqual(n_ok['solicitante_dni'], '30327921')

        np_mod.sincronizar_notas(notas, origen='admin')
        dest = np_mod.notas_con_destinatario()
        self.assertEqual(len(dest), 1)
        self.assertEqual(dest[0]['solicitante_cuit'], '20303279219')
        self.assertEqual(dest[0]['mail'], 'juan.creador@example.com')

        listado = np_mod.listar_notas(busqueda='2026/001622')
        self.assertEqual(listado['notas'][0]['solicitante'], 'Creador, Juan')
        self.assertEqual(listado['notas'][0]['solicitante_mail'], 'juan.creador@example.com')

        sin_padron = np_mod.listar_notas(busqueda='2026/001699')['notas'][0]
        self.assertEqual(sin_padron['solicitante'], '99999999')
        self.assertEqual(sin_padron['solicitante_mail'], '')

        # Al agregar luego al padrón, se completa automáticamente la nota pendiente
        np_mod.guardar_solicitantes([{
            'cuit': '20-99999999-1',
            'dni': '99999999',
            'nombre': 'María',
            'apellido': 'Nueva',
            'mail': 'maria.nueva@example.com',
        }], 'admin')
        ya_vinculada = np_mod.listar_notas(busqueda='2026/001699')['notas'][0]
        self.assertEqual(ya_vinculada['solicitante'], 'Nueva, María')
        self.assertEqual(ya_vinculada['solicitante_mail'], 'maria.nueva@example.com')

    def test_notas_pedido_api_bot_token_y_pantalla(self):
        client = gk_app.app.test_client()
        with mock.patch.dict(os.environ, {'BOT_API_KEY': 'secreto-bot-123'}):
            # Token inválido -> 401
            self.assertEqual(
                client.get('/api/notas-pedido/sin-observaciones', headers={'X-Bot-Token': 'malo'}).status_code,
                401,
            )
            # Bot con token válido sincroniza JSON sin login ni CSRF
            r_sync = client.post(
                '/api/notas-pedido/sync',
                json={'notas': [{
                    'nro_nota': 'NP-500', 'estado': 'A autorizar', 'area': 'Sistemas',
                    'solicitante_cuit': '20-12345678-9',
                }]},
                headers={'X-Bot-Token': 'secreto-bot-123'},
            )
            self.assertEqual(r_sync.status_code, 200)
            self.assertEqual(r_sync.get_json()['sync']['nuevas'], 1)
            self.assertEqual(
                np_mod.notas_con_destinatario(),
                [],
            )
            with db.engine.connect() as cx:
                cuit_nota = cx.execute(
                    select(db.notas_de_pedido.c.solicitante_cuit)
                    .where(db.notas_de_pedido.c.nro_nota == 'NP-500')
                ).scalar_one()
            self.assertEqual(cuit_nota, '20123456789')

            # Bot consulta pendientes y sube observaciones
            r_pend = client.get(
                '/api/notas-pedido/sin-observaciones',
                headers={'Authorization': 'Bearer secreto-bot-123'},
            )
            self.assertEqual(r_pend.status_code, 200)
            self.assertEqual(r_pend.get_json()['total'], 1)

            r_obs = client.post(
                '/api/notas-pedido/observaciones',
                json={'nro_nota': 'NP-500', 'observaciones': 'Copiado desde SUAF'},
                headers={'X-Bot-Token': 'secreto-bot-123'},
            )
            self.assertEqual(r_obs.status_code, 200)
            self.assertEqual(r_obs.get_json()['actualizadas'], 1)

            # El bot NO puede modificar destinatarios (solo admin) ni acceder a /api/historial
            self.assertEqual(
                client.post(
                    '/api/notas-pedido/config',
                    json={'destinatarios': 'otro@cba.gov.ar'},
                    headers={'X-Bot-Token': 'secreto-bot-123'},
                ).status_code,
                403,
            )
            self.assertEqual(
                client.get(
                    '/api/notas-pedido/solicitantes',
                    headers={'X-Bot-Token': 'secreto-bot-123'},
                ).status_code,
                403,
            )
            self.assertEqual(
                client.get('/api/historial', headers={'X-Bot-Token': 'secreto-bot-123'}).status_code,
                401,
            )

        # Usuario admin en web: puede ver módulo, guardar destinatarios y bajar Excel
        csrf = _login_cliente(client)
        html = client.get('/').data.decode('utf-8')
        self.assertIn('screenNotasPedido', html)
        self.assertIn("selectModule('notas_pedido')", html)

        r_cfg = client.post(
            '/api/notas-pedido/config',
            json={'destinatarios': 'alertas@cba.gov.ar'},
            headers={'X-CSRF-Token': csrf},
        )
        self.assertEqual(r_cfg.status_code, 200)

        r_solicitante = client.post(
            '/api/notas-pedido/solicitantes',
            json={'cuit': '20-12345678-9', 'dni': '12345678', 'nombre': 'Ana',
                  'apellido': 'Pérez', 'mail': 'ana@example.com'},
            headers={'X-CSRF-Token': csrf},
        )
        self.assertEqual(r_solicitante.status_code, 200)
        self.assertEqual(
            client.get('/api/notas-pedido/solicitantes').get_json()['solicitantes'][0]['cuit'],
            '20123456789',
        )

        # Eliminar solicitante (solo admin)
        r_del = client.delete(
            '/api/notas-pedido/solicitantes/20-12345678-9',
            headers={'X-CSRF-Token': csrf},
        )
        self.assertEqual(r_del.status_code, 200)
        self.assertEqual(client.get('/api/notas-pedido/solicitantes').get_json()['solicitantes'], [])

        # Importar CSV al padrón y verificar contacto inicial
        csv_padron = io.BytesIO(
            'CUIT;DNI;Nombre;Apellido;Mail\n27-30111222-3;30111222;Laura;Gomez;laura@cba.gov.ar\n'.encode('utf-8')
        )
        r_imp = client.post(
            '/api/notas-pedido/solicitantes/importar',
            data={'archivo': (csv_padron, 'padron.csv')},
            headers={'X-CSRF-Token': csrf},
            content_type='multipart/form-data',
        )
        self.assertEqual(r_imp.status_code, 200)
        self.assertEqual(r_imp.get_json()['guardados'], 1)

        self.assertTrue(np_mod.sembrar_solicitante_inicial())
        self.assertFalse(np_mod.sembrar_solicitante_inicial())  # idempotente
        cuits = {s['cuit']: s for s in np_mod.listar_solicitantes()}
        self.assertIn('20389871258', cuits)
        self.assertEqual(cuits['20389871258']['mail'], 'santiapostoli95@gmail.com')

        self.assertIn('npTabSolicitantes', html)
        self.assertIn('np-tp-solicitantes', html)

        # Usuario no administrador recibe 403 en DELETE e importar
        auth.crear_usuario('lector', 'Lector', 'Clave1234', es_admin=False)
        c_lector = gk_app.app.test_client()
        csrf_l = _login_cliente(c_lector, usuario='lector', clave='Clave1234', es_admin=False)
        self.assertEqual(
            c_lector.delete('/api/notas-pedido/solicitantes/20389871258', headers={'X-CSRF-Token': csrf_l}).status_code,
            403,
        )

        r_xls = client.get('/api/notas-pedido/exportar')
        self.assertEqual(r_xls.status_code, 200)
        wb = load_workbook(io.BytesIO(r_xls.data))
        self.assertIn('Notas de pedido', wb.sheetnames)

    def test_reporte_real_suaf_fila_12_p_autorizar_y_fecha_excel(self):
        reporte_suaf = (
            '"REPORTE NOTA DE PEDIDO\n'
            'Parámetros de Confección\n'
            'Unidad Administrativa: 75 - Ministerio De Infraestructura Y Servicios Públicos\n'
            'Fecha de impresión: 01/12/2026\n'
            '",,,,,\n'
            + ',,,,,\n' * 10
            + 'FECHA DE GENERACIÓN,NRO. NOTA DE PEDIDO,IMP. TOTAL ESTIMADO,NRO. EXPEDIENTE,ESTADO,ABIERTA\n'
            + '46356.0,2026/001537,0.0,0660-005080/2026,AUTORIZADO,NO\n'
            + '46353.0,2026/001530,642512.0,,P/AUTORIZAR,NO\n'
            + '46352.0,2026/001525,2878530.11,,CERRADA,NO\n'
            + '46330.0,2026/001437,,0672-004107/2026,ANULADO,SI\n'
            + '46356.0,2026/001535,115000.0,,GENERADO,NO\n'
        ).encode('utf-8')

        notas = np_mod.parsear_archivo_notas(reporte_suaf, 'REPORTE_NP.csv')
        self.assertEqual(len(notas), 5)
        por_nro = {n['nro_nota']: n for n in notas}

        self.assertEqual(por_nro['2026/001537']['fecha_nota'], '30/11/2026')
        self.assertEqual(por_nro['2026/001537']['ejercicio'], '2026')
        self.assertEqual(por_nro['2026/001537']['expediente'], '0660-005080/2026')
        self.assertEqual(por_nro['2026/001537']['importe'], 0.0)
        self.assertEqual(por_nro['2026/001530']['importe'], 642512.0)
        self.assertIsNone(por_nro['2026/001437']['importe'])

        res = np_mod.sincronizar_notas(notas, origen='bot_suaf', nombre_archivo='REPORTE_NP.csv')
        self.assertEqual(res['nuevas'], 5)

        # 18 días corridos después (~12-13 días hábiles): superan >5 (GENERADO y P/AUTORIZAR) y >10 (AUTORIZADO)
        listado = np_mod.listar_notas(ahora=db.ahora_ar() + timedelta(days=18))
        self.assertEqual(listado['resumen']['generado'], 1)
        self.assertEqual(listado['resumen']['alerta_generado'], 1)
        self.assertEqual(listado['resumen']['a_autorizar'], 1)
        self.assertEqual(listado['resumen']['alerta_a_autorizar'], 1)
        self.assertEqual(listado['resumen']['autorizado'], 1)
        self.assertEqual(listado['resumen']['alerta_anular'], 1)
        por_nro_ui = {n['nro_nota']: n for n in listado['notas']}
        self.assertEqual(por_nro_ui['2026/001437']['abierta'], 'SI')
        self.assertEqual(por_nro_ui['2026/001535']['alerta'], 'generado')
        self.assertEqual(por_nro_ui['2026/001530']['alerta'], 'a_autorizar')
        self.assertEqual(por_nro_ui['2026/001537']['alerta'], 'anular')

        activas = np_mod.notas_sin_observaciones(solo_activas=True)
        self.assertEqual([n['nro_nota'] for n in activas], ['2026/001530', '2026/001537', '2026/001535'])

        client = gk_app.app.test_client()
        _login_cliente(client)
        r_hist = client.get('/api/notas-pedido/historial?nro_nota=2026/001537')
        self.assertEqual(r_hist.status_code, 200)
        self.assertEqual(len(r_hist.get_json()['historial']), 1)

    def test_sanear_observaciones_banner_y_vacias_bot(self):
        np_mod.sincronizar_notas([
            {'nro_nota': '2026/000168', 'estado': 'ANULADO'},
            {'nro_nota': '2026/000187', 'estado': 'GENERADO'},
            {'nro_nota': '2026/000188', 'estado': 'CERRADA'},
            {'nro_nota': '2026/000199', 'estado': 'P/AUTORIZAR'},
        ], origen='bot')

        # 1) Al recibir banner SUAF o vacío desde el bot, guarda '-'
        np_mod.actualizar_observaciones([
            {'nro_nota': '2026/000168', 'observaciones': 'BIENVENIDO: D38987125 - APOSTOLI,SANTIAGO TOMAS'},
            {'nro_nota': '2026/000187', 'observaciones': ''},
            {'nro_nota': '2026/000188', 'observaciones': 'COMPRA DE INSUMOS'},
        ], origen='bot')

        por_nro = {n['nro_nota']: n for n in np_mod.listar_notas()['notas']}
        self.assertEqual(por_nro['2026/000168']['observaciones'], '-')
        self.assertTrue(por_nro['2026/000168']['observaciones_completas'])
        self.assertEqual(por_nro['2026/000187']['observaciones'], '-')
        self.assertTrue(por_nro['2026/000187']['observaciones_completas'])
        self.assertEqual(por_nro['2026/000188']['observaciones'], 'COMPRA DE INSUMOS')

        # 2) Primera ejecución de sanear_observaciones_banner re-encola banners y '-' previos una sola vez
        from sqlalchemy import update as sq_update
        with db.engine.begin() as cx:
            cx.execute(
                sq_update(db.notas_de_pedido)
                .where(db.notas_de_pedido.c.nro_nota == '2026/000199')
                .values(
                    observaciones='BIENVENIDO: D38987125 - APOSTOLI,SANTIAGO TOMAS',
                    observaciones_completas=True,
                )
            )
        cant = np_mod.sanear_observaciones_banner()
        self.assertEqual(cant, 3)  # 000168 ('-'), 000187 ('-'), 000199 (banner)
        por_nro2 = {n['nro_nota']: n for n in np_mod.listar_notas()['notas']}
        self.assertFalse(por_nro2['2026/000199']['observaciones_completas'])
        self.assertEqual(por_nro2['2026/000188']['observaciones'], 'COMPRA DE INSUMOS')

        # 3) Un '-' guardado luego por el bot ya NO se vuelve a re-encolar en futuros reinicios
        np_mod.actualizar_observaciones([
            {'nro_nota': '2026/000168', 'observaciones': '-'},
            {'nro_nota': '2026/000187', 'observaciones': '-'},
            {'nro_nota': '2026/000199', 'observaciones': 'ADQUISICION REAL'},
        ], origen='bot')
        self.assertEqual(np_mod.sanear_observaciones_banner(), 0)

        # 4) Si una nota con '-' pasa de GENERADO a P/AUTORIZAR, se re-encola automáticamente para el bot
        np_mod.sincronizar_notas([
            {'nro_nota': '2026/000187', 'estado': 'P/AUTORIZAR'},
        ], origen='bot')
        pend_nros = [p['nro_nota'] for p in np_mod.notas_sin_observaciones()]
        self.assertEqual(pend_nros, ['2026/000187'])


if __name__ == '__main__':
    unittest.main()
