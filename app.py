"""
Aplicación Web - Sistema Gatekeeper
Auditoría Pre-Visado de DUEE
Versión 3.0 - Plataforma multiusuario: base de datos compartida (Supabase/PostgreSQL o
SQLite local), login de usuarios, historial permanente y reporte SUAF común a todos.
"""

import io
import os
import re
import logging
import tempfile
import shutil
import uuid
import zipfile
from datetime import datetime, date, timedelta

from flask import Flask, render_template, request, jsonify, send_file, g
from werkzeug.utils import secure_filename
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule

from extractor import procesar_carpeta
from validador import ejecutar_auditoria, EstadoValidacion
from suaf import almacen_suaf, ErrorSuaf, parsear_fecha
import registro as reg
import notas_pedido as np_mod
from sqlalchemy import select
import db
import auth

# ============================================================
# Configuración
# ============================================================

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(name)s] %(levelname)s: %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)
logger = logging.getLogger("gatekeeper.app")

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024

_secret = os.environ.get('SECRET_KEY')
if not _secret:
    # Solo para probar en la compu: en Render SECRET_KEY es obligatoria (si no, cada reinicio
    # cierra la sesión de todos).
    logger.warning("SECRET_KEY no definida: se usa una clave temporal (solo para pruebas locales).")
    _secret = os.urandom(32).hex()
app.config.update(
    SECRET_KEY=_secret,
    PERMANENT_SESSION_LIFETIME=timedelta(hours=12),
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE='Lax',
    SESSION_COOKIE_SECURE=os.environ.get('RENDER') is not None,   # en Render siempre hay https
)
app.register_blueprint(auth.bp)
auth.proteger(app)

ALLOWED_EXTENSIONS = {'pdf', 'zip'}
MAX_ZIP_ENTRIES = 500
MAX_ZIP_EXTRACTED_SIZE = 500 * 1024 * 1024


MAX_HISTORIAL = 200


def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def extraer_zip_seguro(zip_path, destino):
    total_size = 0
    total_entries = 0
    with zipfile.ZipFile(zip_path, 'r') as zf:
        for info in zf.infolist():
            total_entries += 1
            if total_entries > MAX_ZIP_ENTRIES:
                raise ValueError(f"ZIP con demasiados archivos (máx: {MAX_ZIP_ENTRIES})")
            total_size += info.file_size
            if total_size > MAX_ZIP_EXTRACTED_SIZE:
                raise ValueError("ZIP demasiado grande (máx: 500MB)")
            member_path = os.path.normpath(info.filename)
            if member_path.startswith('..') or os.path.isabs(member_path):
                raise ValueError(f"Ruta sospechosa en ZIP: {info.filename}")
            if info.is_dir() or info.filename.lower().endswith('.pdf'):
                zf.extract(info, destino)
    return total_entries


# ============================================================
# Conformante y cruce con SUAF
# ============================================================

def _texto_firmante(doc, vacio=''):
    """'Nombre — Cargo' si el extractor identificó al conformante; si no, el criterio anterior."""
    info = doc.get('info_firma') or {}
    det = info.get('firmantes_detalle') or []
    if det:
        partes = []
        for d in det:
            nombre = d.get('nombre') or ''
            partes.append(f"{nombre} — {d['cargo']}" if d.get('cargo') else nombre)
        return '; '.join(p for p in partes if p)
    fms = info.get('firmantes', [])
    if fms:
        return fms[0].split(',')[0]
    return vacio


def _cruce_suaf(datos_carpeta, estado_lote=None):
    """Por cada factura: conformante (nombre y cargo) + datos de la fila de SUAF.
    Es informativo: no modifica el estado de la auditoría."""
    cruce = []
    try:
        for f in datos_carpeta.get('FACTURAS', []) or []:
            info = f.get('info_firma') or {}
            cruce.append({
                'archivo': f.get('archivo', ''),
                'estado_lote': estado_lote,
                'nro_comprobante': f.get('nro_comprobante'),
                'cuit': f.get('cuit'),
                'razon_social': f.get('razon_social'),
                'monto': f.get('monto'),
                'tiene_firma': bool(f.get('tiene_firma_digital')),
                'conformantes': info.get('firmantes_detalle') or [],
                'suaf': almacen_suaf.buscar_comprobante(f.get('nro_comprobante'), f.get('cuit')),
            })
    except Exception as e:
        logger.error(f"Error en cruce SUAF: {e}", exc_info=True)
    return cruce


def _registrar_firmantes(cruce, carpeta=None, usuario=None, auditoria_id=None):
    """Guarda en el registro permanente quién firmó cada factura (clave: comprobante + CUIT).
    Se registra aunque la factura todavía no figure en SUAF: el devengado se busca al emitir
    cada reporte, en el SUAF vigente."""
    try:
        return reg.registro_firmantes.registrar_cruce(cruce, carpeta, usuario, auditoria_id)
    except Exception as e:
        logger.error(f"Error registrando firmantes: {e}", exc_info=True)
        return 0


def _refrescar_cruce(cruce):
    """Vuelve a buscar cada factura en el SUAF vigente (para reportes emitidos después de
    auditar: si la factura apareció en un SUAF posterior, ahora figura)."""
    for item in cruce or []:
        try:
            item['suaf'] = almacen_suaf.buscar_comprobante(item.get('nro_comprobante'), item.get('cuit'))
        except Exception as e:
            logger.error(f"Error refrescando cruce SUAF: {e}", exc_info=True)
    return cruce


def _hoja_cruce_suaf(wb, grupos):
    """Hoja 'Cruce SUAF'. grupos = [(carpeta|None, [cruce, ...]), ...]"""
    hf, hfill, af, rf, brd = _estilos()
    ws = wb.create_sheet("Cruce SUAF")
    con_carpeta = any(c is not None for c, _ in grupos)
    headers = (["Carpeta"] if con_carpeta else []) + [
        "Factura (archivo)", "N° Comprobante", "CUIT factura", "Proveedor factura", "Importe factura",
        "Conformante", "Cargo", "CUIL", "Fecha firma",
        "Resultado en SUAF", "N° Devengado", "Estado SUAF", "Importe SUAF",
        "Objeto(s) del gasto", "CUIT SUAF", "Beneficiario SUAF", "Fecha conformación SUAF",
    ]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=1, column=col, value=h)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal='center', wrap_text=True); c.border = brd

    row = 2
    for carpeta, cruce in grupos:
        for item in cruce:
            conf = item.get('conformantes') or []
            nombre = '; '.join(d.get('nombre') or '' for d in conf)
            cargo = '; '.join(d.get('cargo') or '' for d in conf)
            cuil = '; '.join(d.get('cuil') or '' for d in conf)
            fecha = '; '.join(d.get('fecha_firma') or '' for d in conf)
            if not conf:
                nombre = 'Sin firma' if not item.get('tiene_firma') else 'Firmado (sin datos del firmante)'
            suaf = item.get('suaf') or {}
            devs = suaf.get('devengados') or []
            if not suaf.get('suaf_cargado', True):
                resultado = 'Reporte SUAF no cargado'
            else:
                resultado = suaf.get('mensaje', '')
            lineas = devs if devs else [None]
            for d in lineas:
                vals = ([carpeta] if con_carpeta else []) + [
                    item.get('archivo', ''), item.get('nro_comprobante', ''), _fmt_cuit(item.get('cuit', '')),
                    item.get('razon_social', ''), item.get('monto'),
                    nombre, cargo, _fmt_cuit(cuil) if len(conf) == 1 else cuil, fecha,
                    resultado,
                    d['nro_devengado'] if d else '', d['estado'] if d else '',
                    d['importe_total'] if d else None,
                    ', '.join(d['objetos_gasto']) if d else '',
                    _fmt_cuit(d['cuit']) if d else '', d['beneficiario'] if d else '',
                    ', '.join(d['fechas_conformacion']) if d else '',
                ]
                for col, v in enumerate(vals, 1):
                    c = ws.cell(row=row, column=col, value=v)
                    c.border = brd
                    h = headers[col - 1]
                    if h in ('Importe factura', 'Importe SUAF') and v is not None:
                        c.number_format = '"$"#,##0.00'
                row += 1

    anchos = ([22] if con_carpeta else []) + [30, 18, 18, 30, 16, 28, 22, 16, 18, 34, 14, 16, 16, 18, 18, 30, 20]
    for i, w in enumerate(anchos, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'


def _mes_de_fecha(fecha_txt):
    """'17/03/2026 14:32:05' -> '2026-03'. None si no se puede leer."""
    m = re.match(r'\s*(\d{2})/(\d{2})/(\d{4})', str(fecha_txt or ''))
    return f"{m.group(3)}-{m.group(2)}" if m else None


def _resolver_computa(impedimento, motivo_auto, dec):
    """Decide si una factura suma al consumo del firmante.
    impedimento: motivo por el que NO se puede sumar (no figura en SUAF, importe ilegible...).
    motivo_auto: motivo del criterio automático para no sumarla (lote no aprobado) o None.
    dec: decisión manual guardada en la plataforma (o None). Devuelve (computa, motivo)."""
    quien = ''
    if dec:
        fecha = dec.get('fecha')
        quien = f"{dec.get('usuario') or '?'}" + (f" el {fecha:%d/%m/%Y}" if hasattr(fecha, 'strftime') else '')
    if impedimento:
        if dec and dec['computa']:
            return False, f"{impedimento} (marcada para computar por {quien}, pero no se puede sumar)"
        return False, impedimento
    if dec:
        if dec['computa']:
            return True, f"Incluida a mano por {quien}" + (f" ({motivo_auto})" if motivo_auto else '')
        return False, f"Excluida a mano por {quien}"
    return motivo_auto is None, motivo_auto or ''


def _fila_detalle(firmante, mes, carpeta, archivo, comprobante, dev, importe_factura,
                  computa, motivo, fecha_conf=None, clave='', proveedor='', manual=False,
                  importe_ilegible=False):
    """Una fila del detalle de facturas (común a las hojas de consumo)."""
    return {
        'clave': clave or '', 'proveedor': proveedor or '', 'manual': bool(manual),
        'nombre': firmante.get('nombre') or '', 'cuil': firmante.get('cuil') or '',
        'cargo': firmante.get('cargo') or '', 'grupo': mes or '',
        'carpeta': carpeta or '', 'archivo': archivo or '', 'comprobante': comprobante or '',
        'devengado': dev['nro_devengado'] if dev else '',
        'importe_suaf': dev['importe_total'] if dev else None,
        'importe_ilegible': bool(importe_ilegible),
        'importe_factura': importe_factura,
        'computa': 'Sí' if computa else 'No', 'motivo': motivo or '',
        'objetos': (dev.get('importe_por_objeto') or []) if dev else [],
        'fecha_conf': fecha_conf,
    }


def _consumo_por_firmante(grupos):
    """
    Filas de detalle de la hoja 'Consumo por firmante' (una por factura auditada).
    ¿Computa? = Sí si: hay un único firmante legible con fecha de firma, la factura figura en
    SUAF en un único devengado con importe legible, el devengado no se computó antes y, salvo
    decisión manual guardada en la plataforma, el lote fue APROBADO.
    El importe es el de SUAF; el mes lo define la fecha de firma.
    """
    detalle, ya_computados = [], set()
    decisiones = reg.decisiones()
    for carpeta, cruce in grupos:
        for item in cruce:
            conf = item.get('conformantes') or []
            suaf = item.get('suaf') or {}
            devs = suaf.get('devengados') or []
            firmante = conf[0] if len(conf) == 1 else {}
            mes = _mes_de_fecha(firmante.get('fecha_firma'))
            dev = devs[0] if len(devs) == 1 else None

            impedimento = None
            if len(conf) == 0:
                impedimento = 'Sin firmante legible'
            elif len(conf) > 1:
                impedimento = 'Más de un firmante: no se asigna el consumo'
            elif not firmante.get('nombre'):
                impedimento = 'Firmante sin nombre'
            elif mes is None:
                impedimento = 'Sin fecha de firma legible'
            elif not suaf.get('suaf_cargado', True):
                impedimento = 'Reporte SUAF no cargado'
            elif not devs:
                impedimento = 'No figura en SUAF'
            elif len(devs) > 1:
                impedimento = 'Figura en varios devengados: revisar'
            elif dev.get('importes_ilegibles') or dev.get('importe_total') is None:
                impedimento = 'Importe SUAF ilegible'
            motivo_auto = (None if item.get('estado_lote') == 'APROBADO'
                           else f"Lote {item.get('estado_lote') or 'sin estado'}: no pasó los controles")
            clave = reg.clave_factura(item.get('nro_comprobante'), item.get('cuit'))
            dec = decisiones.get(clave)
            computa, motivo = _resolver_computa(impedimento, motivo_auto, dec)
            if computa and dev['nro_devengado'] in ya_computados:
                computa, motivo = False, 'Devengado ya computado (factura repetida)'
            if computa:
                ya_computados.add(dev['nro_devengado'])
            fechas = [parsear_fecha(f) for f in (dev.get('fechas_conformacion') or [])] if dev else []
            fechas = [f for f in fechas if f]
            detalle.append(_fila_detalle(firmante, mes, carpeta, item.get('archivo'),
                                         item.get('nro_comprobante'), dev, item.get('monto'),
                                         computa, motivo, max(fechas) if fechas else None,
                                         clave, item.get('razon_social'), bool(dec),
                                         bool(dev and dev.get('importes_ilegibles'))))
    return detalle


def _escribir_consumo(ws, fila_ini, detalle, con_mes, etiqueta_grupo, topes=None):
    """
    Escribe, desde fila_ini: (1) acumulado por firmante, (2) acumulado por firmante y objeto del
    gasto y (3) el detalle de facturas con ¿Computa? editable (+ detalle por objeto).
    Los acumulados son fórmulas sobre el detalle: al cambiar un Sí/No se recalculan solos.
    con_mes=True: se agrupa por firmante y mes; False: un solo período (la ventana).
    topes: {cargo: {...}} de la plataforma; el tope de cada firmante sale de su cargo.
    """
    hf, hfill, af, rf, brd = _estilos()
    pesos = '"$"#,##0.00'
    nota = Font(italic=True, size=9, color="555555")
    negrita = Font(bold=True)
    amarillo = PatternFill(start_color="fff9c4", end_color="fff9c4", fill_type="solid")

    def encabezado(fila, titulos):
        for col, h in enumerate(titulos, 1):
            c = ws.cell(row=fila, column=col, value=h)
            c.font = hf; c.fill = hfill; c.border = brd
            c.alignment = Alignment(horizontal='center', wrap_text=True)

    # ---- claves ----
    filas_ok = [d for d in detalle if d['nombre'] and (d['grupo'] or not con_mes)]
    claves1 = sorted({(d['nombre'], d['grupo'] if con_mes else '') for d in filas_ok})
    filas_obj = [(d, o) for d in detalle if d['nombre'] and (d['grupo'] or not con_mes) for o in d['objetos']]
    claves2 = sorted({(d['nombre'], d['grupo'] if con_mes else '', o['objeto']) for d, o in filas_obj})

    # ---- posiciones (se calculan antes para poder armar las fórmulas) ----
    r_t1_enc = fila_ini
    r_t1_ini = r_t1_enc + 1
    r_t1_fin = r_t1_ini + max(len(claves1), 1) - 1
    r_t1_tot = r_t1_fin + 1
    r_t2_tit = r_t1_tot + 2
    r_t2_enc = r_t2_tit + 1
    r_t2_ini = r_t2_enc + 1
    r_t2_fin = r_t2_ini + max(len(claves2), 1) - 1
    r_t2_tot = r_t2_fin + 1
    r_det_tit = r_t2_tot + 3
    r_det_enc = r_det_tit + 1
    r_d1 = r_det_enc + 1
    r_d2 = r_d1 + max(len(detalle), 1) - 1
    r_h_tit = r_d2 + 3
    r_h_enc = r_h_tit + 1
    r_h1 = r_h_enc + 1
    r_h2 = r_h1 + max(len(filas_obj), 1) - 1

    A = f"$A${r_d1}:$A${r_d2}"; C = f"$C${r_d1}:$C${r_d2}"
    H = f"$H${r_d1}:$H${r_d2}"; J = f"$J${r_d1}:$J${r_d2}"
    hA = f"$A${r_h1}:$A${r_h2}"; hB = f"$B${r_h1}:$B${r_h2}"; hC = f"$C${r_h1}:$C${r_h2}"
    hE = f"$E${r_h1}:$E${r_h2}"; hF = f"$F${r_h1}:$F${r_h2}"

    # ---- (1) acumulado por firmante ----
    enc1 = ["Firmante", "CUIL", "Cargo", "Mes" if con_mes else "Período", "Facturas computadas",
            "Total consumido (SUAF)", "Tope (por cargo)", "Saldo"]
    encabezado(r_t1_enc, enc1)
    r = r_t1_ini
    for nombre, grupo in claves1:
        del_firmante = [d for d in filas_ok if d['nombre'] == nombre and (d['grupo'] if con_mes else '') == grupo]
        cargos = []
        for d in del_firmante:
            if d['cargo'] and d['cargo'] not in cargos:
                cargos.append(d['cargo'])
        cuil = next((d['cuil'] for d in del_firmante if d['cuil']), '')
        crit = f"({A}=$A{r})" + (f"*({C}=$D{r})" if con_mes else "")
        ws.cell(row=r, column=1, value=nombre)
        ws.cell(row=r, column=2, value=_fmt_cuit(cuil))
        ws.cell(row=r, column=3, value='; '.join(cargos))
        ws.cell(row=r, column=4, value=grupo if con_mes else etiqueta_grupo)
        ws.cell(row=r, column=5, value=f'=SUMPRODUCT({crit}*({J}="Sí"))')
        c = ws.cell(row=r, column=6, value=f'=SUMPRODUCT({crit}*({J}="Sí")*{H})')
        c.number_format = pesos
        tope = reg.tope_de(cargos, topes or {})
        ws.cell(row=r, column=7, value=tope).fill = amarillo
        ws.cell(row=r, column=7).number_format = pesos
        ws.cell(row=r, column=8, value=f'=IF(G{r}="","",G{r}-F{r})').number_format = pesos
        for col in range(1, len(enc1) + 1):
            ws.cell(row=r, column=col).border = brd
        r += 1
    if not claves1:
        ws.cell(row=r, column=1, value="Sin firmantes para mostrar en esta corrida.").font = nota
    else:
        ws.cell(row=r_t1_tot, column=1, value="TOTAL").font = negrita
        ws.cell(row=r_t1_tot, column=5, value=f'=SUM(E{r_t1_ini}:E{r_t1_fin})').font = negrita
        c = ws.cell(row=r_t1_tot, column=6, value=f'=SUM(F{r_t1_ini}:F{r_t1_fin})')
        c.font = negrita; c.number_format = pesos

    # ---- (2) por objeto del gasto ----
    ws.cell(row=r_t2_tit, column=1,
            value="Consumo por firmante" + (", mes" if con_mes else "") + " y objeto del gasto").font = Font(bold=True, size=12)
    encabezado(r_t2_enc, ["Firmante", "CUIL", "Cargo", "Mes" if con_mes else "Período", "Objeto del gasto",
                          "Nombre del objeto", "Facturas computadas", "Total consumido (SUAF)"])
    nombres_obj = {}
    for d, o in filas_obj:
        if o.get('nombre') and o['objeto'] not in nombres_obj:
            nombres_obj[o['objeto']] = o['nombre']
    r = r_t2_ini
    for nombre, grupo, objeto in claves2:
        del_firmante = [d for d in filas_ok if d['nombre'] == nombre]
        cargos = []
        for d in del_firmante:
            if d['cargo'] and d['cargo'] not in cargos:
                cargos.append(d['cargo'])
        cuil = next((d['cuil'] for d in del_firmante if d['cuil']), '')
        crit = f"({hA}=$A{r})" + (f"*({hB}=$D{r})" if con_mes else "") + f"*({hC}=$E{r})"
        ws.cell(row=r, column=1, value=nombre)
        ws.cell(row=r, column=2, value=_fmt_cuit(cuil))
        ws.cell(row=r, column=3, value='; '.join(cargos))
        ws.cell(row=r, column=4, value=grupo if con_mes else etiqueta_grupo)
        ws.cell(row=r, column=5, value=objeto)
        ws.cell(row=r, column=6, value=nombres_obj.get(objeto, ''))
        ws.cell(row=r, column=7, value=f'=SUMPRODUCT({crit}*({hF}="Sí"))')
        c = ws.cell(row=r, column=8, value=f'=SUMPRODUCT({crit}*({hF}="Sí")*{hE})')
        c.number_format = pesos
        for col in range(1, 9):
            ws.cell(row=r, column=col).border = brd
        r += 1
    if not claves2:
        ws.cell(row=r, column=1, value="Sin consumo para desglosar.").font = nota
    else:
        ws.cell(row=r_t2_tot, column=1, value="TOTAL").font = negrita
        c = ws.cell(row=r_t2_tot, column=8, value=f'=SUM(H{r_t2_ini}:H{r_t2_fin})')
        c.font = negrita; c.number_format = pesos
        ws.cell(row=r_t2_tot + 1, column=1,
                value="Una factura con varios objetos se cuenta en cada uno: por eso las facturas por objeto pueden sumar más que las totales.").font = nota

    # ---- (3) detalle de facturas ----
    ws.cell(row=r_det_tit, column=1, value="Detalle de facturas").font = Font(bold=True, size=12)
    ws.cell(row=r_det_tit, column=3,
            value="Cambiá la columna ¿Computa? (Sí/No) para incluir o excluir una factura: los totales de arriba se recalculan solos.").font = nota
    encabezado(r_det_enc, ["Firmante", "Cargo", "Mes" if con_mes else "Período", "Carpeta", "Factura (archivo)",
                           "N° Comprobante", "N° Devengado", "Importe SUAF", "Importe factura",
                           "¿Computa?", "Motivo / aviso", "Importe SUAF por objeto", "Fecha conformación SUAF"])
    orden = sorted(range(len(detalle)), key=lambda i: (detalle[i]['computa'] != 'Sí', detalle[i]['nombre'],
                                                       detalle[i]['grupo'], detalle[i]['archivo']))
    fila_de = {}
    for k, i in enumerate(orden):
        d = detalle[i]
        r = r_d1 + k
        fila_de[i] = r
        vals = [d['nombre'], d['cargo'], d['grupo'] if con_mes else etiqueta_grupo, d['carpeta'], d['archivo'],
                d['comprobante'], d['devengado'], d['importe_suaf'], d['importe_factura'],
                d['computa'], d['motivo'],
                '; '.join(f"{o['objeto']}: ${o['importe']:,.2f}" for o in d['objetos']),
                d['fecha_conf']]
        for col, v in enumerate(vals, 1):
            c = ws.cell(row=r, column=col, value=v)
            c.border = brd
            if col in (8, 9) and v is not None:
                c.number_format = pesos
            if col == 13 and v is not None:
                c.number_format = 'DD/MM/YYYY'
        ws.cell(row=r, column=10).alignment = Alignment(horizontal='center')
    if not detalle:
        ws.cell(row=r_d1, column=1, value="No hay facturas para mostrar.").font = nota
    else:
        dv = DataValidation(type="list", formula1='"Sí,No"', allow_blank=False,
                            showErrorMessage=True, errorTitle="Valor no válido",
                            error="Elegí Sí o No.")
        ws.add_data_validation(dv)
        dv.add(f"J{r_d1}:J{r_d2}")
        rango = f"J{r_d1}:J{r_d2}"
        ws.conditional_formatting.add(rango, CellIsRule(operator='equal', formula=['"Sí"'], fill=af))
        ws.conditional_formatting.add(rango, CellIsRule(operator='equal', formula=['"No"'], fill=rf))

    # ---- detalle por objeto (auxiliar de las fórmulas del punto 2) ----
    ws.cell(row=r_h_tit, column=1, value="Detalle por objeto del gasto (alimenta el desglose; ¿Computa? sigue a la factura)").font = Font(bold=True, size=12)
    encabezado(r_h_enc, ["Firmante", "Mes" if con_mes else "Período", "Objeto del gasto", "Nombre del objeto",
                         "Importe SUAF", "¿Computa?", "Factura (archivo)", "N° Devengado"])
    k = 0
    for i in orden:
        d = detalle[i]
        if not d['nombre'] or (con_mes and not d['grupo']):
            continue
        for o in d['objetos']:
            r = r_h1 + k
            vals = [d['nombre'], d['grupo'] if con_mes else '', o['objeto'], o.get('nombre') or '',
                    o['importe'], f"=J{fila_de[i]}", d['archivo'], d['devengado']]
            # nota: columna B del auxiliar debe coincidir con la del acumulado ('' si no se agrupa por mes)
            for col, v in enumerate(vals, 1):
                c = ws.cell(row=r, column=col, value=v)
                c.border = brd
                if col == 5:
                    c.number_format = pesos
            k += 1
    if k == 0:
        ws.cell(row=r_h1, column=1, value="Sin filas por objeto.").font = nota

    for i, w in enumerate([30, 34, 34, 22, 30, 18, 16, 20, 18, 12, 46, 50, 18], 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    return r_h2


def _hoja_consumo_firmante(wb, grupos):
    """Hoja 'Consumo por firmante': acumulado por firmante/mes/objeto + detalle editable."""
    ws = wb.create_sheet("Consumo por firmante")
    ws['A1'] = "Consumo por firmante (conformante)"
    ws['A1'].font = Font(bold=True, size=13)
    nota = Font(italic=True, size=9, color="555555")
    notas = [
        "Se suma el importe de SUAF de las facturas que figuran en SUAF y cuyo lote fue APROBADO. El mes es el de la fecha de firma.",
        "Incluye solo lo auditado en esta corrida. Cada devengado se cuenta una sola vez. ¿Computa? trae las decisiones guardadas en la plataforma.",
        "Tope: sale de los topes por cargo de la plataforma. Los cambios hechos en ESTE archivo (¿Computa?, tope) no se guardan: para que valgan para todos, hacelos en la plataforma.",
    ]
    for i, t in enumerate(notas, 2):
        ws.cell(row=i, column=1, value=t).font = nota
    _escribir_consumo(ws, 6, _consumo_por_firmante(grupos), True, '', reg.topes())


# ---------- Últimos 30 días ----------
VENTANA_DIAS = 30


def _detalle_30_dias(hoy):
    """
    Filas de detalle para la ventana de 30 días (hoy-29 .. hoy, ambos inclusive) según
    FECHA_CONFORMACION del reporte SUAF vigente. El firmante sale del registro permanente
    (por factura); el devengado se busca ahora, en el SUAF vigente.
    Las facturas que todavía no figuran en SUAF se listan (sin computar) si se firmaron dentro
    de la ventana, para que se vea qué está pendiente.
    Devuelve (detalle, info) con info = datos de la ventana y del reporte.
    """
    desde = hoy - timedelta(days=VENTANA_DIAS - 1)
    meta = almacen_suaf.meta_reporte()
    entradas = reg.registro_firmantes.entradas()        # la auditoría más nueva primero
    decisiones = reg.decisiones()
    detalle, fuera, vistos = [], 0, set()
    sin_dev = {'nro_devengado': '', 'importe_total': None, 'importe_por_objeto': []}
    for e in entradas:
        firmante = {'nombre': e['firmante'], 'cuil': e.get('cuil'), 'cargo': e.get('cargo')}
        args = (firmante, '', e.get('carpeta'), e.get('archivo'), e.get('nro_comprobante'))
        dec = decisiones.get(e['clave'])
        extra = {'clave': e['clave'], 'proveedor': e.get('proveedor'), 'manual': bool(dec)}
        cruce = almacen_suaf.buscar_comprobante(e.get('nro_comprobante'), e.get('cuit')) if meta else {}
        devs = cruce.get('devengados') or []
        if len(devs) != 1:
            f_firma = parsear_fecha(e.get('fecha_firma')) or parsear_fecha(
                datetime.fromisoformat(e['fecha_auditoria']).strftime('%d/%m/%Y') if e.get('fecha_auditoria') else None)
            if f_firma and not (desde <= f_firma <= hoy):
                fuera += 1
                continue
            if not meta:
                motivo = 'Reporte SUAF no cargado'
            elif devs:
                motivo = 'Figura en varios devengados: revisar'
            else:
                motivo = 'Todavía no figura en el reporte SUAF cargado'
            _, motivo = _resolver_computa(motivo, None, dec)
            detalle.append(_fila_detalle(*args, sin_dev, e.get('monto_factura'), False, motivo, **extra))
            continue
        dev = devs[0]
        if dev['nro_devengado'] in vistos:      # misma factura registrada dos veces
            continue
        vistos.add(dev['nro_devengado'])
        fechas = sorted(f for f in (parsear_fecha(x) for x in dev.get('fechas_conformacion') or []) if f)
        if not fechas:
            detalle.append(_fila_detalle(*args, dev, e.get('monto_factura'), False,
                                         'Sin fecha de conformación en SUAF', **extra))
            continue
        fecha = fechas[-1]
        if not (desde <= fecha <= hoy):
            fuera += 1
            continue
        motivo_auto = None if e.get('computa') else f"Lote {e.get('estado_lote') or 'sin estado'} al auditar"
        impedimento = 'Importe SUAF ilegible' if dev.get('importes_ilegibles') else None
        computa, motivo = _resolver_computa(impedimento, motivo_auto, dec)
        if len(fechas) > 1:
            motivo = (motivo + '; ' if motivo else '') + 'Varias fechas de conformación: se usó la última'
        detalle.append(_fila_detalle(*args, dev, e.get('monto_factura'), computa, motivo, fecha,
                                     importe_ilegible=bool(dev.get('importes_ilegibles')), **extra))
    info = {
        'hoy': hoy, 'desde': desde, 'fuera_de_ventana': fuera, 'registrados': len(entradas),
        'reporte_cargado': bool(meta),
        'reporte_nombre': (meta or {}).get('nombre_original'),
        'reporte_fecha_carga': (meta or {}).get('fecha_carga'),
        'reporte_es_de_hoy': bool(meta) and str((meta or {}).get('fecha_carga', ''))[:10] == hoy.isoformat(),
    }
    return detalle, info


def _resumen_30_dias(hoy=None):
    """Totales por firmante (con tope y saldo) y por objeto, más el detalle de facturas de la
    ventana para poder marcar ¿Computa? desde la pantalla."""
    hoy = hoy or db.hoy_ar()
    detalle, info = _detalle_30_dias(hoy)
    tabla_topes = reg.topes()
    por_firmante, por_objeto = {}, {}
    for d in detalle:
        if not d['nombre']:
            continue
        f = por_firmante.setdefault(d['nombre'], {'nombre': d['nombre'], 'cuil': d['cuil'],
                                                    'cargos': [], 'facturas': 0, 'total': 0.0})
        if d['cargo'] and d['cargo'] not in f['cargos']:
            f['cargos'].append(d['cargo'])
        if d['computa'] != 'Sí':
            continue
        f['facturas'] += 1
        f['total'] += float(d['importe_suaf'] or 0)
        for o in d['objetos']:
            k = (d['nombre'], o['objeto'])
            po = por_objeto.setdefault(k, {'nombre': d['nombre'], 'objeto': o['objeto'],
                                           'nombre_objeto': o.get('nombre') or '', 'facturas': 0, 'total': 0.0})
            po['facturas'] += 1
            po['total'] += float(o['importe'])
    firmantes = []
    for v in sorted(por_firmante.values(), key=lambda x: x['nombre']):
        tope = reg.tope_de(v['cargos'], tabla_topes)
        total = round(v['total'], 2)
        firmantes.append({**v, 'total': total, 'tope': tope,
                          'saldo': round(tope - total, 2) if tope is not None else None})
    facturas = [{
        'clave': d['clave'], 'firmante': d['nombre'], 'cargo': d['cargo'], 'proveedor': d['proveedor'],
        'comprobante': d['comprobante'], 'devengado': d['devengado'], 'importe_suaf': d['importe_suaf'],
        'importe_factura': d['importe_factura'],
        'fecha_conf': d['fecha_conf'].strftime('%d/%m/%Y') if d['fecha_conf'] else '',
        'computa': d['computa'] == 'Sí', 'motivo': d['motivo'], 'manual': d['manual'],
        'se_puede_sumar': bool(d['devengado']) and d['importe_suaf'] is not None and not d.get('importe_ilegible'),
    } for d in sorted(detalle, key=lambda d: (d['nombre'], d['fecha_conf'] or date.min))]
    return {
        'desde': info['desde'].strftime('%d/%m/%Y'), 'hasta': hoy.strftime('%d/%m/%Y'),
        'dias': VENTANA_DIAS, 'registrados': info['registrados'],
        'reporte_cargado': info['reporte_cargado'], 'reporte_nombre': info['reporte_nombre'],
        'reporte_fecha_carga': info['reporte_fecha_carga'], 'reporte_es_de_hoy': info['reporte_es_de_hoy'],
        'facturas_en_ventana': len(detalle),
        'firmantes': firmantes,
        'facturas': facturas,
        'objetos': sorted(({**v, 'total': round(v['total'], 2)} for v in por_objeto.values()),
                          key=lambda x: (x['nombre'], x['objeto'])),
    }


def _hoja_30_dias(wb, hoy=None):
    """Hoja 'Últimos 30 días': consumo de cada firmante según FECHA_CONFORMACION de SUAF."""
    hoy = hoy or db.hoy_ar()
    detalle, info = _detalle_30_dias(hoy)
    ws = wb.create_sheet("Últimos 30 días")
    ws['A1'] = "Consumo por firmante - últimos 30 días"
    ws['A1'].font = Font(bold=True, size=13)
    nota = Font(italic=True, size=9, color="555555")
    aviso = Font(bold=True, size=10, color="B45309")
    periodo = f"{info['desde'].strftime('%d/%m/%Y')} a {hoy.strftime('%d/%m/%Y')}"
    ws['A2'] = f"Ventana: {periodo} (30 días, contando el día de hoy). Se cuenta por FECHA_CONFORMACION del reporte SUAF."
    ws['A2'].font = Font(bold=True, size=10)
    if not info['reporte_cargado']:
        ws['A3'] = "No hay reporte SUAF cargado: no se puede calcular el consumo."
        ws['A3'].font = aviso
    else:
        carga = str(info['reporte_fecha_carga'] or '')[:10]
        ws['A3'] = f"Reporte SUAF: {info['reporte_nombre']} (cargado el {carga})."
        ws['A3'].font = nota
        if not info['reporte_es_de_hoy']:
            ws['A4'] = "ATENCIÓN: el reporte SUAF cargado no es de hoy; puede faltar lo conformado en los últimos días."
            ws['A4'].font = aviso
    ws['A5'] = (f"Solo incluye facturas auditadas alguna vez en Gatekeeper ({info['registrados']} facturas con firmante registrado; "
                f"{info['fuera_de_ventana']} fuera de la ventana). ¿Computa? y topes traen lo guardado en la plataforma; "
                f"los cambios hechos en este archivo no se guardan.")
    ws['A5'].font = nota
    _escribir_consumo(ws, 7, detalle, False, periodo, reg.topes())


# ============================================================
# Excel
# ============================================================

def _estilos():
    hf = Font(bold=True, color="FFFFFF", size=11)
    hfill = PatternFill(start_color="1a5f7a", end_color="1a5f7a", fill_type="solid")
    af = PatternFill(start_color="c8e6c9", end_color="c8e6c9", fill_type="solid")
    rf = PatternFill(start_color="ffcdd2", end_color="ffcdd2", fill_type="solid")
    brd = Border(left=Side(style='thin'), right=Side(style='thin'),
                 top=Side(style='thin'), bottom=Side(style='thin'))
    return hf, hfill, af, rf, brd


def _fmt_cuit(cuit):
    if cuit and len(str(cuit)) == 11:
        c = str(cuit)
        return f"{c[:2]}-{c[2:10]}-{c[10:]}"
    return cuit or ''


def generar_excel_consolidado(resultados_lotes, session_id):
    wb = Workbook()
    hf, hfill, af, rf, brd = _estilos()

    ws = wb.active
    ws.title = "Resumen"
    ws.merge_cells('A1:H1')
    ws['A1'] = f"AUDITORÍA GATEKEEPER v3.0 - CONSOLIDADO - {db.ahora_ar().strftime('%d/%m/%Y %H:%M')}"
    ws['A1'].font = Font(bold=True, size=14)
    ws['A1'].alignment = Alignment(horizontal='center')

    total = len(resultados_lotes)
    aprobados = sum(1 for r in resultados_lotes if r['estado'] == 'APROBADO')
    rechazados = total - aprobados

    ws['A3'] = f"Total: {total}"
    ws['A3'].font = Font(bold=True)
    ws['C3'] = f"✅ Aprobados: {aprobados}"
    ws['C3'].font = Font(bold=True, color="2e7d32")
    ws['E3'] = f"❌ Rechazados: {rechazados}"
    ws['E3'].font = Font(bold=True, color="c62828")

    headers = ["#", "Carpeta", "Estado", "Proveedor", "CUIT", "Importe", "N° DUEE", "Motivo Rechazo"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=5, column=col, value=h)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal='center'); c.border = brd

    row = 6
    for i, r in enumerate(resultados_lotes, 1):
        ws.cell(row=row, column=1, value=i).border = brd
        ws.cell(row=row, column=2, value=r['carpeta']).border = brd
        ec = ws.cell(row=row, column=3, value=r['estado'])
        ec.border = brd; ec.alignment = Alignment(horizontal='center')
        if r['estado'] == 'APROBADO':
            ec.fill = af; ec.font = Font(bold=True, color="2e7d32")
        else:
            ec.fill = rf; ec.font = Font(bold=True, color="c62828")
        ws.cell(row=row, column=4, value=r.get('proveedor', '')).border = brd
        ws.cell(row=row, column=5, value=_fmt_cuit(r.get('cuit', ''))).border = brd
        m = r.get('monto')
        if m:
            mc = ws.cell(row=row, column=6, value=m); mc.number_format = '"$"#,##0.00'
        ws.cell(row=row, column=6).border = brd
        ws.cell(row=row, column=7, value=r.get('nro_duee', '')).border = brd
        ws.cell(row=row, column=8, value=r.get('motivo_rechazo', '')).border = brd
        row += 1

    for i, w in enumerate([5, 30, 12, 30, 18, 18, 12, 50], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    # Hoja Detalle
    ws2 = wb.create_sheet("Detalle")
    h2 = ["Carpeta", "Estado", "Doc", "Fecha", "Proveedor", "CUIT", "Importe", "Comprobante", "Expediente", "Firmante"]
    for col, h in enumerate(h2, 1):
        c = ws2.cell(row=1, column=col, value=h)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal='center'); c.border = brd

    row = 2
    for res in resultados_lotes:
        datos = res.get('datos_extraidos', {})
        prov_duee = (datos.get('DUEE', {}) or {}).get('razon_social', '')

        # Construir lista de docs a iterar
        docs_iter = []
        if datos.get('DUEE'):
            docs_iter.append(('DUEE', datos['DUEE']))
        for f in datos.get('FACTURAS', []):
            docs_iter.append(('FACTURA', f))
        for j in datos.get('JUSTIFICACIONES', []):
            docs_iter.append(('JUSTIFICACION', j))
        if datos.get('ANEXO2'):
            docs_iter.append(('ANEXO2', datos['ANEXO2']))

        for tipo, doc in docs_iter:
            if not doc:
                continue
            ws2.cell(row=row, column=1, value=res['carpeta']).border = brd
            ec = ws2.cell(row=row, column=2, value=res['estado'])
            ec.border = brd; ec.fill = af if res['estado'] == 'APROBADO' else rf
            nombre_tipo = "Anexo II" if tipo == "ANEXO2" else tipo
            ws2.cell(row=row, column=3, value=nombre_tipo).border = brd
            fecha = doc.get('fecha') or doc.get('fecha_duee', '')
            if not fecha and tipo == 'ANEXO2':
                comps = doc.get('comprobantes', [])
                if comps:
                    fecha = comps[0].get('fecha_emision', '')
            ws2.cell(row=row, column=4, value=fecha).border = brd
            prov = doc.get('razon_social') or doc.get('proveedor', '')
            if not prov and tipo == 'ANEXO2':
                comps = doc.get('comprobantes', [])
                if comps:
                    prov = comps[0].get('razon_social', '')
            if not prov:
                prov = prov_duee
            ws2.cell(row=row, column=5, value=prov).border = brd
            ws2.cell(row=row, column=6, value=_fmt_cuit(doc.get('cuit', ''))).border = brd
            m = doc.get('monto') or doc.get('total_general')
            if m:
                mc = ws2.cell(row=row, column=7, value=m); mc.number_format = '"$"#,##0.00'
            ws2.cell(row=row, column=7).border = brd
            ncomp = doc.get('nro_comprobante', '')
            if not ncomp and tipo == 'ANEXO2':
                comps = doc.get('comprobantes', [])
                if comps:
                    ncomp = comps[0].get('nro_comprobante', '')
            ws2.cell(row=row, column=8, value=ncomp).border = brd
            ws2.cell(row=row, column=9, value=doc.get('expediente', '')).border = brd
            if tipo not in ('DUEE', 'ANEXO2'):
                ws2.cell(row=row, column=10, value=_texto_firmante(doc)).border = brd
            else:
                ws2.cell(row=row, column=10, value='N/A').border = brd
            row += 1

    for i, w in enumerate([25, 12, 12, 12, 30, 18, 18, 18, 22, 45], 1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    # Hoja Rechazados
    ws3 = wb.create_sheet("Rechazados")
    h3 = ["Carpeta", "Proveedor", "CUIT", "Importe", "Motivo"]
    for col, h in enumerate(h3, 1):
        c = ws3.cell(row=1, column=col, value=h)
        c.font = hf; c.fill = PatternFill(start_color="c62828", end_color="c62828", fill_type="solid")
        c.alignment = Alignment(horizontal='center'); c.border = brd
    row = 2
    for r in resultados_lotes:
        if r['estado'] != 'APROBADO':
            ws3.cell(row=row, column=1, value=r['carpeta']).border = brd
            ws3.cell(row=row, column=2, value=r.get('proveedor', '')).border = brd
            ws3.cell(row=row, column=3, value=_fmt_cuit(r.get('cuit', ''))).border = brd
            m = r.get('monto')
            if m:
                mc = ws3.cell(row=row, column=4, value=m); mc.number_format = '"$"#,##0.00'
            ws3.cell(row=row, column=4).border = brd
            ws3.cell(row=row, column=5, value=r.get('motivo_rechazo', '')).border = brd
            row += 1
    for i, w in enumerate([25, 30, 18, 18, 60], 1):
        ws3.column_dimensions[get_column_letter(i)].width = w

    _grupos_cruce = [(r['carpeta'], r.get('cruce_suaf', [])) for r in resultados_lotes]
    _hoja_cruce_suaf(wb, _grupos_cruce)
    _hoja_consumo_firmante(wb, _grupos_cruce)
    _hoja_30_dias(wb)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def generar_excel_individual(datos_extraidos, estado_final, session_id, cruce_suaf=None):
    wb = Workbook()
    ws = wb.active
    ws.title = "Auditoría DUEE"
    hf, hfill, af, rf, brd = _estilos()

    ws.merge_cells('A1:I1')
    ws['A1'] = f"AUDITORÍA GATEKEEPER v3.0 - {db.ahora_ar().strftime('%d/%m/%Y %H:%M')}"
    ws['A1'].font = Font(bold=True, size=14); ws['A1'].alignment = Alignment(horizontal='center')

    ws.merge_cells('A2:I2')
    ws['A2'] = f"Estado: {estado_final}"
    ws['A2'].font = Font(bold=True, size=12, color="57c5b6" if estado_final == "APROBADO" else "e74c3c")
    ws['A2'].alignment = Alignment(horizontal='center')

    headers = ["Documento", "Fecha", "Proveedor", "CUIT", "Importe", "N° Comprobante", "Expediente", "Firmante", "Fecha Firma"]
    for col, h in enumerate(headers, 1):
        c = ws.cell(row=4, column=col, value=h)
        c.font = hf; c.fill = hfill; c.alignment = Alignment(horizontal='center'); c.border = brd

    prov_duee = (datos_extraidos.get("DUEE", {}) or {}).get("razon_social", "")

    # Construir lista de docs a renderizar
    docs_iter = []
    if datos_extraidos.get('DUEE'):
        docs_iter.append(('DUEE', datos_extraidos['DUEE']))
    for f in datos_extraidos.get('FACTURAS', []):
        docs_iter.append(('FACTURA', f))
    for j in datos_extraidos.get('JUSTIFICACIONES', []):
        docs_iter.append(('JUSTIFICACION', j))
    if datos_extraidos.get('ANEXO2'):
        docs_iter.append(('ANEXO2', datos_extraidos['ANEXO2']))

    row = 5
    for tipo, datos in docs_iter:
        if not datos:
            continue
        nombre_tipo = "Anexo II" if tipo == "ANEXO2" else tipo
        ws.cell(row=row, column=1, value=nombre_tipo).border = brd
        # Fecha
        fecha = datos.get('fecha') or datos.get('fecha_duee', '')
        if not fecha and tipo == 'ANEXO2':
            comps = datos.get('comprobantes', [])
            if comps:
                fecha = comps[0].get('fecha_emision', '')
        ws.cell(row=row, column=2, value=fecha).border = brd
        # Proveedor
        prov = datos.get('razon_social') or datos.get('proveedor', '')
        if not prov and tipo == 'ANEXO2':
            comps = datos.get('comprobantes', [])
            if comps:
                prov = comps[0].get('razon_social', '')
        if not prov:
            prov = prov_duee
        ws.cell(row=row, column=3, value=prov).border = brd
        ws.cell(row=row, column=4, value=_fmt_cuit(datos.get('cuit', ''))).border = brd
        m = datos.get('monto') or datos.get('total_general')
        if m:
            mc = ws.cell(row=row, column=5, value=m); mc.number_format = '"$"#,##0.00'
        ws.cell(row=row, column=5).border = brd
        # N° Comprobante
        ncomp = datos.get('nro_comprobante', '')
        if not ncomp and tipo == 'ANEXO2':
            comps = datos.get('comprobantes', [])
            if comps:
                ncomp = comps[0].get('nro_comprobante', '')
        ws.cell(row=row, column=6, value=ncomp).border = brd
        ws.cell(row=row, column=7, value=datos.get('expediente', '')).border = brd
        if tipo in ("DUEE", "ANEXO2"):
            ws.cell(row=row, column=8, value='N/A').border = brd
            ws.cell(row=row, column=9, value='N/A').border = brd
        else:
            fi = datos.get('info_firma', {})
            fms = fi.get('firmantes', [])
            ws.cell(row=row, column=8, value=_texto_firmante(datos, 'Sin firma' if not datos.get('tiene_firma_digital') else 'Firmado')).border = brd
            fds = fi.get('fechas_firma', [])
            ws.cell(row=row, column=9, value=fds[0] if fds else '').border = brd
        row += 1

    for i, w in enumerate([14, 14, 35, 18, 18, 20, 22, 45, 18], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    _hoja_cruce_suaf(wb, [(None, cruce_suaf or [])])
    _hoja_consumo_firmante(wb, [(None, cruce_suaf or [])])
    _hoja_30_dias(wb)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


# ============================================================
# Rutas
# ============================================================

@app.route('/')
def index():
    return render_template('index.html')


def _limpiar_datos(datos_carpeta):
    """Remueve texto_raw de los datos para JSON"""
    result = {}
    for k, v in datos_carpeta.items():
        if k == 'OTROS':
            continue
        if k in ('FACTURAS', 'JUSTIFICACIONES'):
            if v:
                result[k] = [{key: val for key, val in doc.items() if key != 'texto_raw'} for doc in v]
        elif v:
            result[k] = {key: val for key, val in v.items() if key != 'texto_raw'}
    return result


@app.route('/api/auditar', methods=['POST'])
def auditar():
    if 'files' not in request.files:
        return jsonify({'error': 'No se enviaron archivos'}), 400
    files = request.files.getlist('files')
    if not files or all(f.filename == '' for f in files):
        return jsonify({'error': 'No se seleccionaron archivos'}), 400

    temp_dir = tempfile.mkdtemp()
    session_id = str(uuid.uuid4())[:8]

    try:
        for file in files:
            if file and allowed_file(file.filename):
                file.save(os.path.join(temp_dir, secure_filename(file.filename)))

        datos_carpeta = procesar_carpeta(temp_dir)
        reporte = ejecutar_auditoria(datos_carpeta)
        datos_limpios = _limpiar_datos(datos_carpeta)
        cruce = _cruce_suaf(datos_carpeta, reporte.estado_final.value)
        usuario = auth.usuario_actual()
        _registrar_firmantes(cruce, usuario=usuario, auditoria_id=session_id)

        duee = datos_limpios.get('DUEE', {}) or {}
        facturas = datos_limpios.get('FACTURAS', [])
        primera_factura = facturas[0] if facturas else {}
        anexo2 = datos_limpios.get('ANEXO2', {}) or {}

        _guardar_auditoria(session_id, usuario, 'individual', reporte.estado_final.value,
                           reporte.resumen,
                           duee.get('razon_social', '') or primera_factura.get('razon_social', ''),
                           duee.get('monto') or primera_factura.get('monto'),
                           anexo2.get('nro_duee') or duee.get('nro_duee', ''), None,
                           {'tipo': 'individual', 'datos_extraidos': datos_limpios,
                            'estado_final': reporte.estado_final.value, 'cruce_suaf': cruce})

        return jsonify({
            'session_id': session_id,
            'estado_final': reporte.estado_final.value,
            'resumen': reporte.resumen,
            'validaciones': [
                {'nivel': v.nivel, 'estado': v.estado.value, 'mensaje': v.mensaje}
                for v in reporte.validaciones
            ],
            'datos_extraidos': datos_limpios,
            'cruce_suaf': cruce
        })
    except Exception as e:
        logger.error(f"Error: {e}", exc_info=True)
        return jsonify({'error': f'Error al procesar: {str(e)}'}), 500
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


@app.route('/api/auditar_lotes', methods=['POST'])
def auditar_lotes():
    if 'zip_file' not in request.files:
        return jsonify({'error': 'No se envió archivo ZIP'}), 400
    zip_file = request.files['zip_file']
    if not zip_file or not (zip_file.filename or '').lower().endswith('.zip'):
        return jsonify({'error': 'Archivo debe ser ZIP'}), 400

    temp_dir = tempfile.mkdtemp()
    session_id = str(uuid.uuid4())[:8]
    usuario = auth.usuario_actual()

    try:
        zip_path = os.path.join(temp_dir, 'upload.zip')
        zip_file.save(zip_path)
        extract_dir = os.path.join(temp_dir, 'extracted')
        os.makedirs(extract_dir, exist_ok=True)

        try:
            extraer_zip_seguro(zip_path, extract_dir)
        except ValueError as e:
            return jsonify({'error': str(e)}), 400

        resultados_lotes = []
        for item in sorted(os.listdir(extract_dir)):
            item_path = os.path.join(extract_dir, item)
            if os.path.isdir(item_path):
                pdfs = [f for f in os.listdir(item_path) if f.lower().endswith('.pdf')]
                if pdfs:
                    resultados_lotes.append(_procesar_exp(item_path, item, usuario, session_id))
            elif item.lower().endswith('.pdf'):
                if not any(r['carpeta'] == 'Raíz' for r in resultados_lotes):
                    resultados_lotes.append(_procesar_exp(extract_dir, 'Raíz', usuario, session_id))

        if not resultados_lotes:
            for subdir in os.listdir(extract_dir):
                sp = os.path.join(extract_dir, subdir)
                if os.path.isdir(sp):
                    for item in sorted(os.listdir(sp)):
                        ip = os.path.join(sp, item)
                        if os.path.isdir(ip):
                            pdfs = [f for f in os.listdir(ip) if f.lower().endswith('.pdf')]
                            if pdfs:
                                resultados_lotes.append(_procesar_exp(ip, item, usuario, session_id))

        total = len(resultados_lotes)
        aprobados = sum(1 for r in resultados_lotes if r['estado'] == 'APROBADO')
        _guardar_auditoria(session_id, usuario, 'lotes', f'{aprobados}/{total} aprobados',
                           f'Lote de {total} expedientes', f'{total} expedientes',
                           sum(r.get('monto') or 0 for r in resultados_lotes), '',
                           {'total': total, 'aprobados': aprobados, 'rechazados': total - aprobados},
                           {'tipo': 'lotes', 'resultados': resultados_lotes})

        return jsonify({'session_id': session_id, 'resultados': resultados_lotes})
    except Exception as e:
        logger.error(f"Error lote: {e}", exc_info=True)
        return jsonify({'error': f'Error: {str(e)}'}), 500
    finally:
        shutil.rmtree(temp_dir, ignore_errors=True)


def _procesar_exp(carpeta_path, nombre, usuario=None, auditoria_id=None):
    try:
        datos_carpeta = procesar_carpeta(carpeta_path)
        reporte = ejecutar_auditoria(datos_carpeta)
        duee = datos_carpeta.get('DUEE', {}) or {}
        facturas = datos_carpeta.get('FACTURAS', [])
        primera_factura = facturas[0] if facturas else {}
        anexo2 = datos_carpeta.get('ANEXO2', {}) or {}

        motivo = ''
        if reporte.estado_final != EstadoValidacion.APROBADO:
            for v in reporte.validaciones:
                if v.estado == EstadoValidacion.RECHAZADO:
                    motivo = v.mensaje
                    break

        _cruce_lote = _cruce_suaf(datos_carpeta, reporte.estado_final.value)
        _registrar_firmantes(_cruce_lote, nombre, usuario, auditoria_id)

        monto = duee.get('monto')
        if monto is None and facturas:
            montos = [f.get('monto') for f in facturas if f.get('monto')]
            monto = sum(montos) if montos else None

        return {
            'carpeta': nombre,
            'estado': reporte.estado_final.value,
            'proveedor': duee.get('razon_social') or primera_factura.get('razon_social') or '',
            'cuit': duee.get('cuit') or primera_factura.get('cuit') or '',
            'monto': monto,
            'nro_duee': anexo2.get('nro_duee') or duee.get('nro_duee', ''),
            'motivo_rechazo': motivo,
            'datos_extraidos': _limpiar_datos(datos_carpeta),
            'cruce_suaf': _cruce_lote
        }
    except Exception as e:
        logger.error(f"Error {nombre}: {e}", exc_info=True)
        return {
            'carpeta': nombre, 'estado': 'ERROR', 'proveedor': '', 'cuit': '',
            'monto': None, 'nro_duee': '', 'motivo_rechazo': f'Error: {str(e)}',
            'datos_extraidos': {}, 'cruce_suaf': []
        }


def _guardar_auditoria(aid, usuario, modo, estado, resumen, proveedor, monto, nro_duee,
                       detalle_lote, resultado):
    """Guarda la auditoría en la base: queda en el historial de todos y su Excel se puede
    volver a bajar cuando sea."""
    try:
        with db.engine.begin() as cx:
            cx.execute(db.auditorias.insert().values(
                id=aid, usuario=usuario or '', modo=modo, estado=estado, resumen=resumen,
                proveedor=proveedor, monto=float(monto) if monto is not None else None,
                nro_duee=str(nro_duee or ''), fecha=db.ahora_ar(),
                detalle_lote=db.a_json(detalle_lote) if detalle_lote else None,
                resultado=db.a_json(resultado)))
    except Exception as e:
        logger.error(f"No se pudo guardar la auditoría {aid}: {e}", exc_info=True)


def _leer_auditoria(aid, modo):
    with db.engine.connect() as cx:
        fila = cx.execute(select(db.auditorias.c.resultado).where(
            db.auditorias.c.id == aid, db.auditorias.c.modo == modo)).first()
    return db.de_json(fila.resultado) if fila else None


@app.route('/api/exportar/<session_id>')
def exportar_excel(session_id):
    datos = _leer_auditoria(session_id, 'individual')
    if not datos:
        return jsonify({'error': 'No se encontró esa auditoría'}), 404
    # El cruce con SUAF se rehace con el reporte vigente (no con el del día de la auditoría).
    fp = generar_excel_individual(datos['datos_extraidos'], datos['estado_final'], session_id,
                                  _refrescar_cruce(datos.get('cruce_suaf')))
    return send_file(fp, as_attachment=True,
                     download_name=f'auditoria_gatekeeper_{session_id}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/api/exportar_lotes/<session_id>')
def exportar_excel_lotes(session_id):
    datos = _leer_auditoria(session_id, 'lotes')
    if not datos:
        return jsonify({'error': 'No se encontró esa auditoría'}), 404
    for r in datos['resultados']:
        _refrescar_cruce(r.get('cruce_suaf'))   # cruce con el SUAF vigente
    fp = generar_excel_consolidado(datos['resultados'], session_id)
    return send_file(fp, as_attachment=True,
                     download_name=f'auditoria_consolidada_{session_id}.xlsx',
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/api/historial')
def obtener_historial():
    """Últimas auditorías de TODOS los usuarios (la más nueva primero)."""
    a = db.auditorias.c
    with db.engine.connect() as cx:
        filas = cx.execute(select(a.id, a.usuario, a.modo, a.estado, a.resumen, a.proveedor, a.monto,
                                  a.nro_duee, a.fecha, a.detalle_lote)
                           .order_by(a.fecha.desc()).limit(MAX_HISTORIAL)).mappings().all()
    return jsonify([{
        'session_id': f['id'], 'usuario': f['usuario'], 'modo': f['modo'], 'estado': f['estado'],
        'resumen': f['resumen'], 'proveedor': f['proveedor'], 'monto': f['monto'],
        'nro_duee': f['nro_duee'], 'fecha': f['fecha'].strftime('%d/%m/%Y %H:%M') if f['fecha'] else '',
        'detalle_lote': db.de_json(f['detalle_lote']),
        'excel': (f"/api/exportar/{f['id']}" if f['modo'] == 'individual'
                  else f"/api/exportar_lotes/{f['id']}"),
    } for f in filas])


@app.route('/api/yo')
def quien_soy():
    u = g.usuario
    return jsonify({'usuario': u['usuario'], 'nombre': u['nombre'], 'es_admin': bool(u['es_admin'])})


@app.route('/salud')
def salud():
    """Para que Render sepa que la aplicación está viva (no requiere login)."""
    return 'ok'


# ============================================================
# SUAF - Reporte de Devengado (CSV diario)
# ============================================================

@app.route('/api/suaf/cargar', methods=['POST'])
def cargar_suaf():
    """Recibe el CSV de SUAF, lo valida y reemplaza el anterior.
    Si el archivo es inválido, se conserva el que ya estaba cargado."""
    archivo = request.files.get('suaf_csv')
    if not archivo or not archivo.filename:
        return jsonify({'error': 'No se envió ningún archivo.'}), 400
    if not archivo.filename.lower().endswith('.csv'):
        return jsonify({'error': 'El archivo debe ser un .csv (Reporte de Devengado de SUAF).'}), 400

    try:
        meta = almacen_suaf.cargar(archivo.stream, secure_filename(archivo.filename) or archivo.filename,
                                   auth.usuario_actual())
        return jsonify({'ok': True, 'suaf': {'cargado': True, **meta}})
    except ErrorSuaf as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        logger.error(f"Error cargando SUAF: {e}", exc_info=True)
        return jsonify({'error': f'Error al procesar el archivo: {str(e)}'}), 500


@app.route('/api/consumo30')
def consumo_30_dias():
    """Resumen de los últimos 30 días por firmante (para la pantalla)."""
    return jsonify(_resumen_30_dias())


@app.route('/api/computa', methods=['POST'])
def marcar_computa():
    """Guarda para todos si una factura computa o no (valor: 'si', 'no' o 'auto')."""
    datos = request.get_json(silent=True) or {}
    valor = {'si': True, 'no': False, 'auto': None}.get(datos.get('valor'), 'invalido')
    if valor == 'invalido':
        return jsonify({'error': 'Valor no válido.'}), 400
    try:
        reg.decidir(datos.get('clave'), valor, auth.usuario_actual())
    except ValueError as e:
        return jsonify({'error': str(e)}), 400
    return jsonify({'ok': True})


@app.route('/api/topes')
def ver_topes():
    """Topes por cargo cargados y cargos conocidos (para completar los que faltan)."""
    t = reg.topes()
    cargos = sorted(set(reg.cargos_conocidos()) | set(t))
    return jsonify({
        'puede_editar': bool(g.usuario['es_admin']),
        'cargos': [{'cargo': c, 'tope': (t.get(c) or {}).get('tope'),
                    'usuario': (t.get(c) or {}).get('usuario'),
                    'fecha': t[c]['fecha'].strftime('%d/%m/%Y') if c in t and t[c].get('fecha') else ''}
                   for c in cargos],
    })


@app.route('/api/topes', methods=['POST'])
@auth.solo_admin
def guardar_tope():
    datos = request.get_json(silent=True) or {}
    tope = datos.get('tope')
    try:
        if tope in ('', None):
            tope = None
        else:
            tope = float(str(tope).replace('.', '').replace(',', '.')) if isinstance(tope, str) else float(tope)
        cargo = reg.guardar_tope(datos.get('cargo'), tope, auth.usuario_actual())
    except (TypeError, ValueError) as e:
        return jsonify({'error': str(e) if isinstance(e, ValueError) and str(e) else 'Tope no válido.'}), 400
    return jsonify({'ok': True, 'cargo': cargo})


@app.route('/api/consumo30/exportar')
def consumo_30_dias_excel():
    wb = Workbook()
    wb.remove(wb.active)
    _hoja_30_dias(wb)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return send_file(buf, as_attachment=True,
                     download_name=f"ultimos_30_dias_{db.hoy_ar().strftime('%Y%m%d')}.xlsx",
                     mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')


@app.route('/api/suaf/estado')
def estado_suaf():
    return jsonify(almacen_suaf.estado())


# ============================================================
# Notas de Pedido (SUAF + bot local + alertas por mail)
# ============================================================

@app.route('/api/notas-pedido')
def api_notas_pedido():
    datos = np_mod.listar_notas(
        estado=request.args.get('estado') or None,
        alerta=request.args.get('alerta') or None,
        sin_obs=request.args.get('sin_obs') in ('1', 'true', 'si'),
        busqueda=request.args.get('q') or None,
    )
    datos['puede_editar_config'] = bool(g.usuario and g.usuario.get('es_admin'))
    return jsonify(datos)


@app.route('/api/notas-pedido/historial')
def api_nota_pedido_historial_query():
    nro = (request.args.get('nro_nota') or '').strip()
    return jsonify({'nro_nota': nro, 'historial': np_mod.obtener_historial_nota(nro)})


@app.route('/api/notas-pedido/<path:nro_nota>/historial')
def api_nota_pedido_historial(nro_nota):
    return jsonify({'nro_nota': nro_nota, 'historial': np_mod.obtener_historial_nota(nro_nota)})


@app.route('/api/notas-pedido/sync', methods=['POST'])
def api_notas_pedido_sync():
    """Recibe el reporte de Notas de Pedido (archivo .csv/.xlsx/.xls o JSON del bot)."""
    origen = auth.usuario_actual() or 'bot'
    enviar_alertas = False
    try:
        if 'archivo' in request.files:
            archivo = request.files['archivo']
            if not archivo or not archivo.filename:
                return jsonify({'error': 'No se envió ningún archivo.'}), 400
            nombre = secure_filename(archivo.filename) or archivo.filename
            if not nombre.lower().endswith(('.csv', '.xlsx', '.xls')):
                return jsonify({'error': 'El archivo debe ser .xls, .xlsx o .csv.'}), 400
            notas = np_mod.parsear_archivo_notas(archivo.stream, nombre)
            res = np_mod.sincronizar_notas(notas, origen=origen, nombre_archivo=nombre)
            enviar_alertas = request.form.get('enviar_alertas') in ('1', 'true', 'si')
        else:
            payload = request.get_json(silent=True)
            if not isinstance(payload, dict) or 'notas' not in payload:
                return jsonify({'error': 'Enviá un archivo (.xls/.xlsx/.csv) o JSON con la clave "notas".'}), 400
            notas = np_mod.normalizar_notas_json(payload.get('notas'))
            res = np_mod.sincronizar_notas(notas, origen=origen, nombre_archivo=payload.get('archivo'))
            enviar_alertas = bool(payload.get('enviar_alertas'))

        resp = {'ok': True, 'sync': res}
        if enviar_alertas:
            try:
                resp['alertas'] = np_mod.enviar_alertas(origen=origen, forzar=False)
            except np_mod.ErrorNotasPedido as e:
                resp['alertas'] = {'ok': False, 'error': str(e)}
        return jsonify(resp)
    except np_mod.ErrorNotasPedido as e:
        return jsonify({'error': str(e)}), 400
    except Exception as e:
        logger.error(f"Error sincronizando Notas de Pedido: {e}", exc_info=True)
        return jsonify({'error': f'Error al procesar Notas de Pedido: {str(e)}'}), 500


@app.route('/api/notas-pedido/sin-observaciones')
def api_notas_sin_observaciones():
    """Devuelve las notas pendientes de cargar observaciones (para el bot local)."""
    incluir_vacias = request.args.get('incluir_vacias') in ('1', 'true', 'si')
    solo_activas = request.args.get('solo_activas') in ('1', 'true', 'si')
    pendientes = np_mod.notas_sin_observaciones(incluir_vacias=incluir_vacias, solo_activas=solo_activas)
    return jsonify({'total': len(pendientes), 'notas': pendientes})


@app.route('/api/notas-pedido/observaciones', methods=['POST'])
def api_notas_subir_observaciones():
    """Recibe observaciones de una nota ({nro_nota, observaciones}) o en lote ({observaciones: [...]})."""
    payload = request.get_json(silent=True) or {}
    items = payload.get('observaciones') if isinstance(payload.get('observaciones'), list) else payload
    try:
        res = np_mod.actualizar_observaciones(items, origen=auth.usuario_actual() or 'bot')
        return jsonify({'ok': True, **res})
    except np_mod.ErrorNotasPedido as e:
        return jsonify({'error': str(e)}), 400


@app.route('/api/notas-pedido/config', methods=['POST'])
@auth.solo_admin
def api_notas_config():
    """Guarda el listado único de destinatarios de alertas por mail (solo admin)."""
    payload = request.get_json(silent=True) or {}
    try:
        dest = np_mod.guardar_destinatarios(payload.get('destinatarios', ''), auth.usuario_actual())
        return jsonify({'ok': True, 'destinatarios': dest})
    except np_mod.ErrorNotasPedido as e:
        return jsonify({'error': str(e)}), 400


@app.route('/api/notas-pedido/solicitantes', methods=['GET', 'POST'])
@auth.solo_admin
def api_notas_solicitantes():
    """Consulta o actualiza el padrón de personas creadoras de notas (solo admin)."""
    if request.method == 'GET':
        return jsonify({'solicitantes': np_mod.listar_solicitantes()})
    payload = request.get_json(silent=True) or {}
    items = payload.get('solicitantes', payload)
    try:
        filas = np_mod.guardar_solicitantes(items, auth.usuario_actual())
        return jsonify({'ok': True, 'guardados': len(filas), 'solicitantes': filas})
    except np_mod.ErrorNotasPedido as e:
        return jsonify({'error': str(e)}), 400


@app.route('/api/notas-pedido/solicitantes/<cuit>', methods=['DELETE'])
@auth.solo_admin
def api_notas_solicitante_eliminar(cuit):
    """Elimina un contacto del padrón por CUIT (solo admin)."""
    try:
        eliminado = np_mod.eliminar_solicitante(cuit, auth.usuario_actual())
        return jsonify({'ok': True, 'cuit': eliminado})
    except np_mod.ErrorNotasPedido as e:
        return jsonify({'error': str(e)}), 400


@app.route('/api/notas-pedido/solicitantes/importar', methods=['POST'])
@auth.solo_admin
def api_notas_solicitantes_importar():
    """Importa contactos al padrón desde un Excel/CSV (solo admin)."""
    archivo = request.files.get('archivo')
    if not archivo or not archivo.filename:
        return jsonify({'error': 'No se envió ningún archivo.'}), 400
    nombre = secure_filename(archivo.filename) or archivo.filename
    if not nombre.lower().endswith(('.csv', '.xlsx', '.xls')):
        return jsonify({'error': 'El archivo debe ser .xls, .xlsx o .csv.'}), 400
    try:
        cant = np_mod.importar_solicitantes_archivo(archivo.stream, nombre, auth.usuario_actual())
        return jsonify({'ok': True, 'guardados': cant})
    except np_mod.ErrorNotasPedido as e:
        return jsonify({'error': str(e)}), 400


@app.route('/api/notas-pedido/alertas/enviar', methods=['POST'])
def api_notas_enviar_alertas():
    """Evalúa y envía alertas por mail (>5 días 'Generado', >5 días 'P/Autorizar' y >10 días 'Autorizado')."""
    payload = request.get_json(silent=True) or {}
    forzar = bool(payload.get('forzar', False))
    try:
        res = np_mod.enviar_alertas(origen=auth.usuario_actual() or 'bot', forzar=forzar)
        return jsonify(res)
    except np_mod.ErrorNotasPedido as e:
        return jsonify({'error': str(e)}), 400


@app.route('/api/notas-pedido/alertas/historial')
def api_notas_alertas_historial():
    return jsonify({'historial': np_mod.historial_alertas()})


@app.route('/api/notas-pedido/exportar')
def api_notas_exportar():
    datos = np_mod.listar_notas()
    buf = np_mod.generar_excel_notas(datos['notas'])
    return send_file(
        buf,
        as_attachment=True,
        download_name=f"notas_de_pedido_{db.hoy_ar().strftime('%Y%m%d')}.xlsx",
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


# Al iniciar: crea las tablas que falten y trae el último SUAF cargado (si hay).
db.crear_tablas()
logger.info("Base de datos: %s", db.descripcion())
almacen_suaf.sincronizar(forzar=True)
try:
    reg.registro_firmantes.migrar()     # una sola vez: registro por factura + recuperar historial
except Exception as _e:
    logger.error(f"No se pudo migrar el registro de firmantes: {_e}", exc_info=True)
try:
    np_mod.sanear_observaciones_banner()
except Exception as _e:
    logger.error(f"No se pudieron sanear observaciones de banner SUAF: {_e}", exc_info=True)
try:
    np_mod.sembrar_solicitante_inicial()
except Exception as _e:
    logger.error(f"No se pudo sembrar contacto inicial del padrón: {_e}", exc_info=True)


if __name__ == '__main__':
    # Para probar en la compu. Sin modo debug: el debug de Flask permite ejecutar código a
    # cualquiera que llegue a una página de error. Solo escucha en esta compu (127.0.0.1).
    puerto = int(os.environ.get('PORT', 5000))
    logger.info("=== Sistema Gatekeeper v3.0 en http://127.0.0.1:%s ===", puerto)
    from waitress import serve
    serve(app, host='127.0.0.1', port=puerto, threads=8)
