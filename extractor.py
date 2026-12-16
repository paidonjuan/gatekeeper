"""
Módulo de extracción de datos de documentos PDF
Sistema Gatekeeper - Auditoría Pre-Visado
Versión 2.1 - Incorpora ANEXO II (Detalle de Comprobantes)
"""

import re
import logging
import pdfplumber
from pathlib import Path

logger = logging.getLogger("gatekeeper.extractor")

try:
    from pyhanko.pdf_utils.reader import PdfFileReader
    PYHANKO_DISPONIBLE = True
except ImportError:
    PYHANKO_DISPONIBLE = False
    logger.info("pyhanko no disponible - funcionalidad de firma limitada")

try:
    from PyPDF2 import PdfReader
    PYPDF2_DISPONIBLE = True
except ImportError:
    PYPDF2_DISPONIBLE = False
    logger.info("PyPDF2 no disponible - fallback de firma deshabilitado")


# ============================================================
# Utilidades de normalización
# ============================================================

def normalizar_cuit(cuit_raw):
    """Elimina guiones y espacios del CUIT para comparación"""
    if not cuit_raw:
        return None
    limpio = re.sub(r'[-\s]', '', str(cuit_raw))
    if len(limpio) == 11 and limpio.isdigit():
        return limpio
    return None


def normalizar_monto(monto_raw):
    """Convierte string de monto a float.
    Acepta formato argentino (1.234.567,89) e inglés (1,234,567.89): si hay ambos
    separadores, el que aparece último es el decimal. Un solo separador conserva el
    criterio anterior (coma = decimal, punto = decimal), salvo que se repita
    (1.234.567 / 1,234,567 = miles)."""
    if monto_raw is None or str(monto_raw).strip() == '':
        return None
    monto_str = re.sub(r'[$\s]', '', str(monto_raw))
    if ',' in monto_str and '.' in monto_str:
        if monto_str.rfind(',') > monto_str.rfind('.'):
            monto_str = monto_str.replace('.', '').replace(',', '.')   # 1.234,56
        else:
            monto_str = monto_str.replace(',', '')                      # 1,234.56
    elif monto_str.count(',') > 1:
        monto_str = monto_str.replace(',', '')                          # 1,234,567
    elif monto_str.count('.') > 1:
        monto_str = monto_str.replace('.', '')                          # 1.234.567
    elif ',' in monto_str:
        monto_str = monto_str.replace(',', '.')
    try:
        return round(float(monto_str), 2)
    except ValueError:
        logger.warning(f"No se pudo convertir monto: {monto_raw}")
        return None


def normalizar_nro_comprobante(nro_raw):
    """Normaliza número de comprobante: 114-105552 -> 00114-00105552, 4-920 -> 00004-00000920"""
    if not nro_raw:
        return None
    nro = re.sub(r'^[ABC]\s*', '', str(nro_raw).strip(), flags=re.IGNORECASE)
    nro = re.sub(r'\s+', '', nro)
    match = re.search(r'(\d{1,5})[-\s]*(\d{1,8})', nro)
    if match:
        parte1 = match.group(1).zfill(5)
        parte2 = match.group(2).zfill(8)
        return f"{parte1}-{parte2}"
    return nro


def extraer_texto_pdf(filepath):
    """Extrae todo el texto de un PDF"""
    texto = ""
    try:
        with pdfplumber.open(filepath) as pdf:
            for i, page in enumerate(pdf.pages):
                try:
                    page_text = page.extract_text() or ""
                    texto += page_text + "\n"
                except Exception as e:
                    logger.warning(f"Error en página {i+1} de {filepath}: {e}")
    except Exception as e:
        logger.error(f"Error abriendo PDF {filepath}: {e}")
    return texto


def extraer_texto_primera_pagina(filepath):
    """Extrae texto solo de la primera página.
    Usado en facturas con ORIGINAL/DUPLICADO/TRIPLICADO en páginas sucesivas."""
    texto = ""
    try:
        with pdfplumber.open(filepath) as pdf:
            if pdf.pages:
                texto = pdf.pages[0].extract_text() or ""
    except Exception as e:
        logger.warning(f"Error extrayendo pág. 1 de {filepath}: {e}")
    return texto


def extraer_nro_comprobante_de_filename(filename):
    """Extrae N° de comprobante del nombre del archivo como fallback.
    Ej: 'Fac_VTV_114-105552.pdf' → '00114-00105552'
        'Fac_BUSTOS_D_4-920.pdf' → '00004-00000920'
    """
    stem = Path(filename).stem
    match = re.search(r'(\d{1,5}-\d{1,8})', stem)
    if match:
        return normalizar_nro_comprobante(match.group(1))
    return None


# ============================================================
# Verificación de firma digital
# ============================================================

def _verificar_firma_base(filepath):
    """Verifica si el PDF tiene firma digital embebida real (detección)."""
    resultado = {
        "tiene_firma": False,
        "cantidad_firmas": 0,
        "firmantes": [],
        "fechas_firma": [],
        "metodo_deteccion": None
    }
    filepath = str(filepath)

    # Método 1: pyhanko
    if PYHANKO_DISPONIBLE:
        try:
            with open(filepath, 'rb') as f:
                reader = PdfFileReader(f)
                sig_fields = list(reader.embedded_signatures)
                if sig_fields:
                    resultado["tiene_firma"] = True
                    resultado["cantidad_firmas"] = len(sig_fields)
                    resultado["metodo_deteccion"] = "pyhanko"
                    for sig in sig_fields:
                        try:
                            signer_cert = sig.signer_cert
                            if signer_cert and signer_cert.subject:
                                cn = signer_cert.subject.human_friendly
                                if cn:
                                    resultado["firmantes"].append(cn)
                            sig_obj = sig.sig_object
                            if sig_obj and '/M' in sig_obj:
                                fecha_raw = str(sig_obj['/M'])
                                match = re.search(
                                    r"D:(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})", fecha_raw
                                )
                                if match:
                                    resultado["fechas_firma"].append(
                                        f"{match.group(3)}/{match.group(2)}/{match.group(1)} "
                                        f"{match.group(4)}:{match.group(5)}:{match.group(6)}"
                                    )
                        except Exception as e:
                            logger.debug(f"Error leyendo firma pyhanko: {e}")
                    return resultado
        except Exception as e:
            logger.debug(f"pyhanko no pudo leer {filepath}: {e}")

    # Método 2: PyPDF2
    if PYPDF2_DISPONIBLE:
        try:
            reader = PdfReader(filepath)
            if reader.trailer and '/Root' in reader.trailer:
                root = reader.trailer['/Root']
                if hasattr(root, 'get_object'):
                    root_obj = root.get_object()
                    if '/AcroForm' in root_obj:
                        acro = root_obj['/AcroForm']
                        if hasattr(acro, 'get_object'):
                            acro_obj = acro.get_object()
                            if '/Fields' in acro_obj:
                                for field in acro_obj['/Fields']:
                                    if hasattr(field, 'get_object'):
                                        field_obj = field.get_object()
                                        if '/FT' in field_obj and field_obj['/FT'] == '/Sig':
                                            resultado["tiene_firma"] = True
                                            resultado["cantidad_firmas"] += 1
                                            resultado["metodo_deteccion"] = "pypdf2"
                                            if '/V' in field_obj:
                                                sig_val = field_obj['/V']
                                                if hasattr(sig_val, 'get_object'):
                                                    sig_obj = sig_val.get_object()
                                                    if '/Name' in sig_obj:
                                                        resultado["firmantes"].append(str(sig_obj['/Name']))
            if resultado["tiene_firma"]:
                return resultado
        except Exception as e:
            logger.debug(f"PyPDF2 no pudo leer firma de {filepath}: {e}")

    # Método 3: Raw bytes
    try:
        with open(filepath, 'rb') as f:
            contenido = f.read()
            patrones = [
                b'/Type /Sig', b'/SubFilter /adbe.pkcs7.detached',
                b'/SubFilter /ETSI.CAdES.detached', b'/SubFilter /adbe.pkcs7.sha1',
                b'/Filter /Adobe.PPKLite', b'/ByteRange',
            ]
            firmas_encontradas = sum(1 for p in patrones if p in contenido)
            if firmas_encontradas >= 2:
                resultado["tiene_firma"] = True
                resultado["metodo_deteccion"] = "raw_bytes"
                match = re.search(rb'/Name\s*\(([^)]+)\)', contenido)
                if match:
                    try:
                        resultado["firmantes"].append(match.group(1).decode('utf-8', errors='ignore'))
                    except Exception:
                        pass
                match = re.search(rb'/M\s*\(D:(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})', contenido)
                if match:
                    try:
                        resultado["fechas_firma"].append(
                            f"{match.group(3).decode()}/{match.group(2).decode()}/"
                            f"{match.group(1).decode()} {match.group(4).decode()}:"
                            f"{match.group(5).decode()}:{match.group(6).decode()}"
                        )
                    except Exception:
                        pass
                return resultado
    except Exception as e:
        logger.debug(f"Error en lectura raw de {filepath}: {e}")

    # Método 4: Firma visual e-Expediente CBA (sellos estampados en imagen)
    try:
        texto = extraer_texto_pdf(filepath)
        match = re.search(
            r'([\w\s]+?)\s*(?:SUBSECRETAR|SECRETAR|DIRECTOR|MINISTRO|COORDINADOR).*?'
            r'e-Expediente\s*CBA\s*-?\s*(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}:\d{2})',
            texto, re.IGNORECASE | re.DOTALL
        )
        if match:
            resultado["tiene_firma"] = True
            resultado["metodo_deteccion"] = "visual_eexpediente"
            resultado["firmantes"].append(match.group(1).strip())
            resultado["fechas_firma"].append(match.group(2).strip())
            return resultado

        # Patrón simplificado
        if 'e-Expediente CBA' in texto or 'e-expediente' in texto.lower():
            match_nombre = re.search(r'([A-ZÁÉÍÓÚÑ]{3,}\s+[A-Za-záéíóúñ]+)', texto)
            match_fecha = re.search(r'(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}:\d{2})', texto)
            if match_nombre or match_fecha:
                resultado["tiene_firma"] = True
                resultado["metodo_deteccion"] = "visual_eexpediente"
                if match_nombre:
                    resultado["firmantes"].append(match_nombre.group(1).strip())
                if match_fecha:
                    resultado["fechas_firma"].append(match_fecha.group(1).strip())
                return resultado
    except Exception as e:
        logger.debug(f"Error buscando firma visual: {e}")

    return resultado


# ------------------------------------------------------------
# Conformante: nombre y cargo del firmante
#
# El nombre y el CUIL salen del certificado de la firma digital.
# El CARGO no está en el certificado ni en el texto de la página:
# figura en el sello visual del campo de firma (e-Expediente CBA), que es
# una "apariencia" del campo y por eso extract_text() no lo ve.
# Si el sello tiene otro formato, el cargo queda en None (nunca se inventa).
# ------------------------------------------------------------

try:
    from pypdf import PdfReader as _PdfReaderSellos
except ImportError:
    try:
        from PyPDF2 import PdfReader as _PdfReaderSellos
    except ImportError:
        _PdfReaderSellos = None

_RE_EEXPEDIENTE = re.compile(
    r'e-?\s*Expediente\s*CBA\s*-?\s*(\d{2}/\d{2}/\d{4}\s+\d{2}:\d{2}:\d{2})', re.IGNORECASE
)
_RE_CADENA_TJ = re.compile(r'\(((?:\\.|[^\\()])*)\)\s*Tj|\[((?:\\.|[^\]])*)\]\s*TJ', re.DOTALL)
_RE_CADENA = re.compile(r'\(((?:\\.|[^\\()])*)\)', re.DOTALL)
_ESCAPES_PDF = {'n': '\n', 'r': '\r', 't': '\t', 'b': '\b', 'f': '\f',
                '(': '(', ')': ')', '\\': '\\'}


def _res(obj):
    return obj.get_object() if hasattr(obj, 'get_object') else obj


def _desescapar_cadena_pdf(s):
    """Convierte una cadena de un content stream PDF (latin-1 1:1) en texto."""
    salida = bytearray()
    i = 0
    while i < len(s):
        c = s[i]
        if c == '\\' and i + 1 < len(s):
            n = s[i + 1]
            if n in '01234567':
                j, octal = i + 1, ''
                while j < len(s) and len(octal) < 3 and s[j] in '01234567':
                    octal += s[j]
                    j += 1
                salida.append(int(octal, 8) & 0xFF)
                i = j
                continue
            if n in _ESCAPES_PDF:
                salida += _ESCAPES_PDF[n].encode('latin-1')
                i += 2
                continue
            i += 2 if n in '\r\n' else 1
            continue
        salida += c.encode('latin-1', errors='replace')
        i += 1
    return bytes(salida).decode('cp1252', errors='replace')


def _textos_de_stream(data):
    """Devuelve los textos (Tj/TJ) de un content stream, en orden."""
    texto = data.decode('latin-1', errors='replace')
    lineas = []
    for m in _RE_CADENA_TJ.finditer(texto):
        if m.group(1) is not None:
            lineas.append(_desescapar_cadena_pdf(m.group(1)))
        else:
            lineas.append(''.join(_desescapar_cadena_pdf(x) for x in _RE_CADENA.findall(m.group(2))))
    return lineas


def _textos_formulario(xobj, vistos, profundidad=0):
    xobj = _res(xobj)
    if profundidad > 6 or id(xobj) in vistos:
        return []
    vistos.add(id(xobj))
    try:
        lineas = _textos_de_stream(xobj.get_data())
    except Exception:
        lineas = []
    try:
        recursos = xobj.get('/Resources')
        recursos = _res(recursos) if recursos is not None else None
        xo = recursos.get('/XObject') if recursos is not None else None
        if xo is not None:
            xo = _res(xo)
            for k in xo:
                sub = _res(xo[k])
                if sub.get('/Subtype') == '/Form':
                    lineas += _textos_formulario(sub, vistos, profundidad + 1)
    except Exception as e:
        logger.debug(f"Error recorriendo recursos del sello: {e}")
    return lineas


def _leer_sellos_firma(filepath):
    """Lee el texto de la apariencia de cada campo de firma del PDF."""
    if _PdfReaderSellos is None:
        return []
    sellos = []
    try:
        reader = _PdfReaderSellos(str(filepath))
        for pagina in reader.pages:
            anotaciones = pagina.get('/Annots')
            if not anotaciones:
                continue
            for ref in _res(anotaciones):
                try:
                    a = _res(ref)
                    padre = _res(a['/Parent']) if '/Parent' in a else None
                    ft = a.get('/FT') or (padre.get('/FT') if padre is not None else None)
                    if ft != '/Sig':
                        continue
                    campo = a.get('/T') or (padre.get('/T') if padre is not None else None)
                    ap = a.get('/AP')
                    n = _res(ap).get('/N') if ap is not None else None
                    lineas = _textos_formulario(n, set()) if n is not None else []
                    sellos.append({'campo': str(campo) if campo else None, 'lineas': lineas})
                except Exception as e:
                    logger.debug(f"Error leyendo sello de firma: {e}")
    except Exception as e:
        logger.debug(f"No se pudieron leer sellos de {filepath}: {e}")
    return sellos


def _interpretar_sello(lineas):
    """Sello e-Expediente CBA: nombre / cargo (0..n líneas) / 'e-Expediente CBA - fecha'.
    Solo se interpreta si aparece la línea e-Expediente; si no, no se adivina."""
    lineas = [l.strip() for l in lineas if l and l.strip()]
    idx = None
    fecha = None
    for i, l in enumerate(lineas):
        m = _RE_EEXPEDIENTE.search(l)
        if m:
            idx, fecha = i, m.group(1)
    if idx is None:
        return {'nombre': None, 'cargo': None, 'fecha_sello': None, 'reconocido': False}
    cuerpo = lineas[:idx]
    return {
        'nombre': cuerpo[0] if cuerpo else None,
        'cargo': ' '.join(cuerpo[1:]) if len(cuerpo) > 1 else None,
        'fecha_sello': fecha,
        'reconocido': True,
    }


def _fecha_pdf(valor):
    m = re.search(r"D:(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})", str(valor or ''))
    if not m:
        return None
    return f"{m.group(3)}/{m.group(2)}/{m.group(1)} {m.group(4)}:{m.group(5)}:{m.group(6)}"


def _datos_certificados(filepath):
    """Nombre, CUIL y fecha de cada firma digital (vía pyhanko)."""
    if not PYHANKO_DISPONIBLE:
        return []
    salida = []
    try:
        with open(str(filepath), 'rb') as f:
            reader = PdfFileReader(f)
            for sig in reader.embedded_signatures:
                d = {'campo': getattr(sig, 'field_name', None), 'nombre': None,
                     'cuil': None, 'cargo': None, 'fecha': None}
                try:
                    nat = sig.signer_cert.subject.native
                    d['nombre'] = nat.get('common_name')
                    m = re.search(r'(\d{11})', str(nat.get('serial_number') or ''))
                    d['cuil'] = m.group(1) if m else None
                    titulo = nat.get('title')
                    d['cargo'] = titulo if isinstance(titulo, str) and titulo.strip() else None
                except Exception as e:
                    logger.debug(f"Error leyendo certificado: {e}")
                try:
                    d['fecha'] = _fecha_pdf(sig.sig_object.get('/M'))
                except Exception:
                    pass
                salida.append(d)
    except Exception as e:
        logger.debug(f"pyhanko no pudo leer certificados de {filepath}: {e}")
    return salida


def _normalizar_nombre(nombre):
    import unicodedata
    s = unicodedata.normalize('NFKD', str(nombre or ''))
    s = ''.join(c for c in s if not unicodedata.combining(c))
    return sorted(re.findall(r'[a-z0-9]+', s.lower()))


def _detalle_firmantes(filepath):
    """Lista de conformantes: nombre, cargo, CUIL y fecha de firma."""
    certs = _datos_certificados(filepath)
    sellos = []
    for s in _leer_sellos_firma(filepath):
        i = _interpretar_sello(s['lineas'])
        i['campo'] = s['campo']
        i['lineas'] = s['lineas']
        sellos.append(i)

    # Emparejar cada certificado con su sello: por nombre de campo y, si no, por orden.
    pares = []
    usados = set()
    for idx, c in enumerate(certs):
        j = next((k for k, s in enumerate(sellos)
                  if k not in usados and s['campo'] and s['campo'] == c['campo']), None)
        if j is None and len(certs) == len(sellos) and idx not in usados:
            j = idx
        if j is not None:
            usados.add(j)
        pares.append((c, sellos[j] if j is not None else None))
    for k, s in enumerate(sellos):
        if k not in usados and not certs:
            pares.append((None, s))

    detalle = []
    for c, s in pares:
        nombre_cert = c['nombre'] if c else None
        nombre_sello = s['nombre'] if s else None
        cargo_sello = s['cargo'] if s else None
        cargo_cert = c['cargo'] if c else None
        coincide = None
        if nombre_cert and nombre_sello:
            coincide = _normalizar_nombre(nombre_cert) == _normalizar_nombre(nombre_sello)
        detalle.append({
            'nombre': nombre_sello or nombre_cert,
            'cargo': cargo_sello or cargo_cert,
            'fuente_cargo': 'sello de la firma' if cargo_sello else ('certificado' if cargo_cert else None),
            'cuil': c['cuil'] if c else None,
            'fecha_firma': (c['fecha'] if c and c['fecha'] else (s['fecha_sello'] if s else None)),
            'nombre_certificado': nombre_cert,
            'coincide_nombre': coincide,
            'sello_reconocido': bool(s and s['reconocido']),
            'sello_lineas': (s['lineas'] if s and not s['reconocido'] else None),
        })
    return detalle


def verificar_firma_digital_real(filepath):
    """Detecta la presencia de firma digital (embebida o sello e-Expediente CBA) y agrega
    'firmantes_detalle' (nombre, cargo, CUIL, fecha). No realiza validación criptográfica de
    cadena de certificados ni integridad de hash; los campos existentes no cambian."""
    resultado = _verificar_firma_base(filepath)
    try:
        resultado["firmantes_detalle"] = _detalle_firmantes(filepath) if resultado["tiene_firma"] else []
    except Exception as e:
        logger.debug(f"Error armando detalle de firmantes de {filepath}: {e}")
        resultado["firmantes_detalle"] = []
    return resultado


# ============================================================
# Validación de contenido por tipo de documento
# ============================================================

def validar_contenido_factura(texto):
    texto_upper = texto.upper() if texto else ""
    elementos = {
        "tipo_comprobante": bool(re.search(r'FACTURA|RECIBO|NOTA DE CR[EÉ]DITO|NOTA DE D[EÉ]BITO', texto_upper)),
        "cuit_emisor": bool(re.search(r'CUIT[:\s]*\d{2}[-]?\d{8}[-]?\d{1}', texto)),
        "numero_comprobante": bool(re.search(r'N[ºÂ°]?\s*[ABC]?\s*\d{4,5}[-\s]*\d{6,8}', texto)),
        "importe": bool(re.search(r'TOTAL|IMPORTE|SUBTOTAL', texto_upper)),
        "cae_o_cai": bool(re.search(r'CAE|CAI|C\.A\.E|C\.A\.I', texto_upper)),
        "iva": bool(re.search(r'IVA|I\.V\.A', texto_upper)),
        "fecha": bool(re.search(r'Fecha[:\s]*\d{2}[/\-]\d{2}[/\-]\d{4}', texto)),
    }
    puntaje = sum(elementos.values())
    return puntaje >= 4, puntaje, elementos


def validar_contenido_duee(texto):
    texto_upper = texto.upper() if texto else ""
    elementos = {
        "titulo_duee": bool(re.search(r'DOCUMENTO\s*[UÚ]NICO\s*DE\s*EJECUCI[OÓ]N|DUEE|EROGACIONES', texto_upper)),
        "numero_duee": bool(re.search(r'EROGACIONES\s*N[ºÂ°]?\s*:?\s*\d+', texto_upper)),
        "intervencion": bool(re.search(r'INTERVENCI[OÓ]N', texto_upper)),
        "expediente": bool(re.search(r'EXPEDIENTE[:\s]*[\d\-]+/\d{4}', texto_upper)),
        "partida": bool(re.search(r'\d{3}\.\d{3}|\d{2}\.\d{2}\.\d{2}\.\d{2}|PARTIDA', texto_upper)),
        "devengado": bool(re.search(r'DEVENGADO|COMPROMISO', texto_upper)),
        "ministerio": bool(re.search(r'MINISTERIO|GOBIERNO|PROVINCIA', texto_upper)),
        "cuit_beneficiario": bool(re.search(r'CUIT[:\s]*\d{2}[-]?\d{8}[-]?\d{1}', texto)),
    }
    puntaje = sum(elementos.values())
    return puntaje >= 5, puntaje, elementos


def validar_contenido_justificacion(texto):
    texto_upper = texto.upper() if texto else ""
    elementos = {
        "titulo_informe": bool(re.search(r'INFORME\s*DE\s*GASTO|JUSTIFICACI[OÓ]N|INFORME', texto_upper)),
        "proveedor": bool(re.search(r'PROVEEDOR[:\s]', texto_upper)),
        "cuit": bool(re.search(r'CUIT[^\d\n]{0,25}?\d{2}[-]?\d{8}[-]?\d{1}', texto)),
        "monto": bool(re.search(r'MONTO\s*TOTAL|IMPORTE|VALOR', texto_upper)),
        "justificacion_legal": bool(re.search(r'LEY\s*\d+|ART[ÍI]CULO|CONTRATACI[OÓ]N\s*DIRECTA|R[ÉE]GIMEN', texto_upper)),
        "gobierno": bool(re.search(r'GOBIERNO|PROVINCIA|MINISTERIO|SUBSECRETAR[ÍI]A|VIALIDAD|DIRECCI[OÓ]N\s+PROVINCIAL', texto_upper)),
    }
    puntaje = sum(elementos.values())
    return puntaje >= 4, puntaje, elementos


def validar_contenido_anexo2(texto):
    """Valida que el contenido sea un ANEXO II (Detalle de Comprobantes)"""
    texto_upper = texto.upper() if texto else ""
    elementos = {
        # CLAVE: solo "ANEXO 2" o "ANEXO II" explícito como título diferenciador
        "titulo_anexo": bool(re.search(r'ANEXO\s*2\s*:|ANEXO\s*II\s*:', texto_upper)),
        "detalle_comprobantes": bool(re.search(r'DETALLE\s*DE\s*COMPROBANTES', texto_upper)),
        "duee_nro": bool(re.search(r'DUEE\s*N[ºÂ°]?\s*:?\s*\d+', texto_upper)),
        "expediente": bool(re.search(r'EXPEDIENTE[:\s]*[\d\-]+/\d{4}', texto_upper)),
        "razon_social": bool(re.search(r'RAZ[OÓ]N\s*SOCIAL', texto_upper)),
        "comprobante": bool(re.search(r'N[°ºÂ°]?\s*COMPROBANTE|COMPROBANTE', texto_upper)),
        "imputacion": bool(re.search(r'IMPUTACI[OÓ]N\s*PRESUPUESTARIA|IMPUTACION', texto_upper)),
        "total": bool(re.search(r'TOTAL[:\s]*\$', texto_upper)),
        "suaf_anexo": bool(re.search(r'RPT_DUEE.*ANEXO|ANEXO.*RPT_DUEE', texto_upper)),
    }
    puntaje = sum(elementos.values())
    return puntaje >= 4, puntaje, elementos


# ============================================================
# Identificación de tipo de documento
# ============================================================

def identificar_tipo_documento(filename, texto):
    """Identifica tipo por contenido primero, luego por nombre."""
    texto_upper = texto.upper() if texto else ""
    filename_upper = filename.upper()

    # PRIORIDAD 0: Ignorar documentos conocidos que no forman parte del expediente
    # (FRM_NOTA_PEDIDO, FRM_ORDEN_COMPRA, etc.) - antes de cualquier validación de contenido
    IGNORAR = ['FRM_NOTA', 'FRM_ORDEN', 'NOTA_PEDIDO', 'ORDEN_COMPRA', 'ORDEN DE COMPRA']
    if any(x in filename_upper for x in IGNORAR):
        return "DESCONOCIDO", {"valido": False, "puntaje": 0, "elementos": {}}

    es_duee, p_duee, e_duee = validar_contenido_duee(texto)
    es_factura, p_factura, e_factura = validar_contenido_factura(texto)
    es_just, p_just, e_just = validar_contenido_justificacion(texto)
    es_anexo2, p_anexo2, e_anexo2 = validar_contenido_anexo2(texto)

    # REGLA CLAVE DE DESAMBIGUACIÓN:
    # El DUEE real contiene "Anexo 2: Detalle de comprobantes" como referencia interna,
    # lo que puede confundir al clasificador. La solución:
    # - Si tiene título de DUEE ("Documento Unico de Ejecución de Erogaciones") -> ES DUEE
    # - ANEXO2 solo gana si tiene "ANEXO 2:" Y NO tiene título de DUEE
    tiene_titulo_duee = bool(re.search(
        r'DOCUMENTO\s*[UÚ]NICO\s*DE\s*EJECUCI[OÓ]N\s*DE\s*EROGACIONES', texto_upper
    ))
    tiene_titulo_anexo = bool(re.search(r'ANEXO\s*2\s*:|ANEXO\s*II\s*:', texto_upper))

    # DUEE siempre gana si tiene su título explícito
    if es_duee and tiene_titulo_duee:
        return "DUEE", {"valido": True, "puntaje": p_duee, "elementos": e_duee}

    # ANEXO2 solo si tiene título de anexo y NO es un DUEE
    if es_anexo2 and tiene_titulo_anexo and not tiene_titulo_duee:
        return "ANEXO2", {"valido": True, "puntaje": p_anexo2, "elementos": e_anexo2}

    if es_duee and p_duee >= p_factura and p_duee >= p_just:
        return "DUEE", {"valido": True, "puntaje": p_duee, "elementos": e_duee}
    elif es_factura and p_factura >= p_just:
        return "FACTURA", {"valido": True, "puntaje": p_factura, "elementos": e_factura}
    elif es_just:
        return "JUSTIFICACION", {"valido": True, "puntaje": p_just, "elementos": e_just}

    # Fallback por nombre
    if "ANEXO" in filename_upper and ("II" in filename_upper or "2" in filename_upper):
        return "ANEXO2", {"valido": False, "puntaje": p_anexo2, "elementos": e_anexo2,
                          "advertencia": "Identificado por nombre, contenido no validado"}
    if "RPT_DUEE" in filename_upper or "DUEE" in filename_upper:
        return "DUEE", {"valido": False, "puntaje": p_duee, "elementos": e_duee,
                        "advertencia": "Identificado por nombre"}
    if "FACTURA" in filename_upper:
        return "FACTURA", {"valido": False, "puntaje": p_factura, "elementos": e_factura,
                           "advertencia": "Identificado por nombre"}
    if "JUSTIFICACION" in filename_upper or "INFORME" in filename_upper:
        return "JUSTIFICACION", {"valido": False, "puntaje": p_just, "elementos": e_just,
                                 "advertencia": "Identificado por nombre"}

    return "DESCONOCIDO", {"valido": False, "puntaje": 0, "elementos": {}}


# ============================================================
# Extracción de datos por tipo
# ============================================================

def extraer_datos_duee(texto):
    datos = {
        "tipo": "DUEE", "cuit": None, "monto": None, "nro_comprobante": None,
        "expediente": None, "nro_duee": None, "nro_intervencion": None,
        "razon_social": None, "partida_presupuestaria": None, "estado": None,
        "fecha": None, "fecha_duee": None, "fecha_intervencion": None
    }

    match = re.search(r'CUIT[:\s]*(\d{2}[-]?\d{8}[-]?\d{1})', texto)
    if match:
        datos["cuit"] = normalizar_cuit(match.group(1))

    match = re.search(r'(?:Ordenado\s*a\s*Pagar|TOTAL)[:\s]*\$?\s*([\d.,]+)', texto, re.IGNORECASE)
    if match:
        datos["monto"] = normalizar_monto(match.group(1))

    match = re.search(r'Comprobante[:\s]*(\d{4,5}[-\s]*\d{6,8})', texto)
    if match:
        datos["nro_comprobante"] = normalizar_nro_comprobante(match.group(1))

    match = re.search(r'Expediente[:\s]*([\d-]+/\d{4})', texto)
    if match:
        datos["expediente"] = match.group(1)

    match = re.search(r'Erogaciones\s*N[ºÂ°]?[:\s]*(\d+)', texto)
    if match:
        datos["nro_duee"] = match.group(1)

    match = re.search(r'Intervención\s*N[ºÂ°]?[:\s]*(\d+)', texto)
    if match:
        datos["nro_intervencion"] = match.group(1)

    match = re.search(r'Razon\s*Social[:\s]*([^,\n]+)', texto, re.IGNORECASE)
    if match:
        razon = match.group(1).strip()
        # Limpiar caracteres residuales
        razon = re.sub(r'\s{2,}.*$', '', razon)
        datos["razon_social"] = razon

    match = re.search(r'(\d{3}\.\d{3}\s*-\s*\d{2}\.\d{2}\.\d{2}\.\d{2})', texto)
    if match:
        datos["partida_presupuestaria"] = match.group(1)

    # Fechas del DUEE
    match = re.search(r'Fecha\s*Duee[:\s]*(\d{2}/\d{2}/\d{4})', texto, re.IGNORECASE)
    if match:
        datos["fecha_duee"] = match.group(1)
        datos["fecha"] = match.group(1)

    match = re.search(r'Fecha\s*Intervenci[oó]n[:\s]*(\d{2}/\d{2}/\d{4})', texto, re.IGNORECASE)
    if match:
        datos["fecha_intervencion"] = match.group(1)
        if not datos["fecha"]:
            datos["fecha"] = match.group(1)

    if "VISADA" in texto.upper():
        datos["estado"] = "VISADA"
    elif "INTERVENIDO" in texto.upper() or "Intervenid" in texto:
        datos["estado"] = "INTERVENIDO"
    elif "EMITIDO" in texto.upper():
        datos["estado"] = "EMITIDO"

    return datos


def extraer_datos_factura(texto):
    datos = {
        "tipo": "FACTURA", "cuit": None, "monto": None, "nro_comprobante": None,
        "fecha": None, "razon_social": None,
        "tiene_firma_digital": False, "info_firma": None
    }

    match = re.search(r'CUIT\s*(?:[ÂÃ]?[Nn][º°ºo]\.?)?[:\s]*(\d{2}[-]?\d{8}[-]?\d{1})', texto)
    if match:
        datos["cuit"] = normalizar_cuit(match.group(1))

    # Monto: buscar TOTAL explícito, tomar el último positivo
    matches = re.findall(r'TOTAL[:\s]*\$?\s*([\d.,]+)', texto, re.IGNORECASE)
    if matches:
        montos = [normalizar_monto(m) for m in matches]
        montos = [m for m in montos if m is not None and m > 0]
        if montos:
            datos["monto"] = montos[-1]

    if not datos["monto"]:
        matches = re.findall(r'\$?\s*(\d{1,3}(?:\.\d{3})*(?:,\d{2}))', texto)
        if matches:
            montos = [normalizar_monto(m) for m in matches]
            montos = [m for m in montos if m is not None and m > 100]
            if montos:
                datos["monto"] = montos[-1]

    # Número de comprobante - múltiples formatos
    # Formato 1: N° A 00054-00001659 (todo junto)
    match = re.search(r'N[ºÂ°]?\s*[ABC]?\s*(\d{4,5}[-\s]*\d{6,8})', texto)
    if match:
        datos["nro_comprobante"] = normalizar_nro_comprobante(match.group(1))

    # Formato 2: Punto de Venta: 00003  Comp. Nro: 00002792 (separados)
    if not datos["nro_comprobante"]:
        match_pv = re.search(r'Punto\s*de\s*Venta[:\s]*(\d{4,5})', texto, re.IGNORECASE)
        match_cn = re.search(r'Comp\.?\s*Nro?\.?[:\s]*(\d{6,8})', texto, re.IGNORECASE)
        if match_pv and match_cn:
            nro = f"{match_pv.group(1)}-{match_cn.group(1)}"
            datos["nro_comprobante"] = normalizar_nro_comprobante(nro)

    # Formato 3: Comprobante: 00003-00002792
    if not datos["nro_comprobante"]:
        match = re.search(r'Comprobante[:\s]*(\d{4,5}[-\s]*\d{6,8})', texto, re.IGNORECASE)
        if match:
            datos["nro_comprobante"] = normalizar_nro_comprobante(match.group(1))

    # Fecha - múltiples formatos
    match = re.search(r'Fecha\s*(?:de\s*)?Emisi[oó]n[:\s]*(\d{2}/\d{2}/\d{4})', texto, re.IGNORECASE)
    if not match:
        match = re.search(r'Fecha\s*Comp\.?[:\s]*(\d{2}/\d{2}/\d{4})', texto, re.IGNORECASE)
    if not match:
        match = re.search(r'Fecha[:\s]*(\d{2}/\d{2}/\d{4})', texto)
    if match:
        datos["fecha"] = match.group(1)

    # Razón Social del emisor (proveedor)
    # Estrategia 1: Campo explícito "Razón Social:" (primer match, que es el emisor)
    match = re.search(r'Raz[oó]n\s*Social[:\s]*([A-ZÁÉÍÓÚÑ][\w\s\.]+?)(?:\s*Fecha|\s*Domicilio|\s*CUIT|\s*$)',
                      texto, re.IGNORECASE)
    if match:
        razon = match.group(1).strip()
        # Limpiar sufijos residuales
        razon = re.sub(r'\s+(Fecha|Domicilio|CUIT|Condici).*$', '', razon, flags=re.IGNORECASE).strip()
        if len(razon) > 2:
            datos["razon_social"] = razon

    # Estrategia 2: Buscar empresa con tipo societario en las primeras líneas
    if not datos["razon_social"]:
        lines = texto.split('\n')
        for line in lines[:10]:
            line_clean = line.strip()
            if len(line_clean) > 3:
                if re.search(r'\b(S\.?A\.?|S\.?R\.?L\.?|S\.?A\.?S\.?|S\.?C\.?A\.?|S\.?A\.?C\.?I\.?F\.?)\b',
                             line_clean, re.IGNORECASE):
                    if not re.search(r'Cliente|CLIENTE|Apellido|SUBSECRETAR', line_clean):
                        datos["razon_social"] = line_clean
                        break

    # Estrategia 3: "Denominación:" como alternativa
    if not datos["razon_social"]:
        match = re.search(r'Denominaci[oó]n[:\s]*([^\n]+)', texto, re.IGNORECASE)
        if match:
            datos["razon_social"] = match.group(1).strip()

    return datos


def extraer_datos_justificacion(texto, filename=None):
    datos = {
        "tipo": "JUSTIFICACION", "cuit": None, "monto": None,
        "nro_comprobante": None, "proveedor": None,
        "tiene_firma_digital": False, "info_firma": None
    }

    # Acepta "CUIT: 30-...", "CUIT PROVEEDOR: 30-..." y similares (hasta 25 caracteres no numéricos)
    match = re.search(r'CUIT[^\d\n]{0,25}?(\d{2}[-]?\d{8}[-]?\d{1})', texto)
    if match:
        datos["cuit"] = normalizar_cuit(match.group(1))

    match = re.search(r'Monto\s*total[:\s]*\$?\s*([\d.,]+)', texto, re.IGNORECASE)
    if match:
        datos["monto"] = normalizar_monto(match.group(1))

    # N° de comprobante referenciado
    # Maneja: "Factura N° 114-105552", "Factura N.° 00005-00000065", "Factura: 00005-00000065"
    match = re.search(
        r'Factura(?:\s+(?-i:[A-C]))?\s*(?:N\.?[°ºª]?)?\s*[:\s]\s*([\d]{1,5}[-][\d]{1,8})',
        texto, re.IGNORECASE
    )
    if match:
        datos["nro_comprobante"] = normalizar_nro_comprobante(match.group(1))

    # Fallback: extraer del nombre del archivo
    if not datos["nro_comprobante"] and filename:
        datos["nro_comprobante"] = extraer_nro_comprobante_de_filename(filename)

    match = re.search(r'Proveedor[:\s]*([^\n]+)', texto, re.IGNORECASE)
    if match:
        datos["proveedor"] = match.group(1).strip()

    return datos


def extraer_datos_anexo2(texto):
    """
    Extrae datos del ANEXO II (Detalle de Comprobantes).
    Soporta múltiples comprobantes en un mismo anexo.
    """
    datos = {
        "tipo": "ANEXO2",
        "nro_duee": None,
        "fecha_duee": None,
        "expediente": None,
        "cargo_duee": None,
        "total_general": None,
        "comprobantes": [],  # Lista de {razon_social, nro_comprobante, fecha_emision, importe}
        "imputacion_presupuestaria": None,
        "fuente_financiamiento": None,
    }

    # Número de DUEE
    match = re.search(r'Duee\s*N[ºÂ°]?\s*:?\s*(\d+)', texto, re.IGNORECASE)
    if match:
        datos["nro_duee"] = match.group(1)

    # Fecha DUEE
    match = re.search(r'Fecha\s*Duee[:\s]*(\d{2}/\d{2}/\d{4})', texto, re.IGNORECASE)
    if match:
        datos["fecha_duee"] = match.group(1)

    # Expediente
    match = re.search(r'Expediente[:\s]*([\d\-]+/\d{4})', texto)
    if match:
        datos["expediente"] = match.group(1)

    # Cargo DUEE
    match = re.search(r'Cargo\s*Duee[:\s]*([^\n]+)', texto, re.IGNORECASE)
    if match:
        datos["cargo_duee"] = match.group(1).strip()

    # Fuente de financiamiento
    match = re.search(r'Fuente\s*de\s*Financiamiento[:\s]*([^\n]+)', texto, re.IGNORECASE)
    if match:
        datos["fuente_financiamiento"] = match.group(1).strip()

    # Imputación presupuestaria
    match = re.search(r'(\d{3}\.\d{3}\s*-\s*\d{2}\.\d{2}\.\d{2}\.\d{2})', texto)
    if match:
        datos["imputacion_presupuestaria"] = match.group(1)

    # Total general del anexo
    match = re.search(r'Total[:\s]*\$?\s*([\d.,]+)', texto, re.IGNORECASE)
    if match:
        datos["total_general"] = normalizar_monto(match.group(1))

    # Extraer comprobantes individuales
    # Patrón: buscar líneas con formato NNNNN-NNNNNNNN seguidas de fecha y monto
    # También capturar la razón social que aparece antes del comprobante
    lineas = texto.split('\n')
    razon_social_actual = None

    for i, linea in enumerate(lineas):
        linea_limpia = linea.strip()

        # Detectar razón social (línea con nombre de empresa antes del comprobante)
        if re.search(r'\b(S\.?A\.?|S\.?R\.?L\.?|S\.?A\.?S\.?|S\.?A\.?C\.?I\.?F\.?|S\.?C\.?A\.?)\b',
                      linea_limpia, re.IGNORECASE):
            razon_social_actual = linea_limpia.strip()
            # Limpiar: quitar datos numéricos al final
            razon_social_actual = re.sub(r'\s+\d{5}-\d{8}.*$', '', razon_social_actual).strip()

        # Detectar línea de comprobante
        match_comp = re.search(r'(\d{4,5}[-\s]*\d{6,8})\s+(\d{2}/\d{2}/\d{4})\s+\$?\s*([\d.,]+)',
                                linea_limpia)
        if match_comp:
            nro = normalizar_nro_comprobante(match_comp.group(1))
            fecha = match_comp.group(2)
            importe = normalizar_monto(match_comp.group(3))

            comprobante = {
                "razon_social": razon_social_actual,
                "nro_comprobante": nro,
                "fecha_emision": fecha,
                "importe": importe
            }
            datos["comprobantes"].append(comprobante)
            logger.info(f"  ANEXO II comprobante encontrado: {nro} - ${importe} - {razon_social_actual}")

    # Si no encontramos con el patrón anterior, intentar otro enfoque
    if not datos["comprobantes"]:
        matches = re.findall(r'(\d{4,5}-\d{6,8})', texto)
        for m in matches:
            nro = normalizar_nro_comprobante(m)
            # Buscar monto cercano al comprobante
            idx = texto.find(m)
            contexto = texto[max(0, idx-100):idx+200]
            match_monto = re.search(r'\$\s*([\d.,]+)', contexto)
            importe = normalizar_monto(match_monto.group(1)) if match_monto else None

            datos["comprobantes"].append({
                "razon_social": None,
                "nro_comprobante": nro,
                "fecha_emision": None,
                "importe": importe
            })

    logger.info(f"  ANEXO II: {len(datos['comprobantes'])} comprobante(s) extraídos, total: ${datos['total_general']}")
    return datos


# ============================================================
# Procesamiento principal
# ============================================================

def procesar_documento(filepath):
    """Procesa un documento PDF y extrae sus datos"""
    filepath = Path(filepath)
    logger.info(f"Procesando documento: {filepath.name}")

    texto = extraer_texto_pdf(filepath)
    tipo, validacion_contenido = identificar_tipo_documento(filepath.name, texto)
    logger.info(f"  Tipo identificado: {tipo} (puntaje: {validacion_contenido.get('puntaje', 0)})")

    if tipo == "DUEE":
        datos = extraer_datos_duee(texto)
        datos["tiene_firma_digital"] = None
        datos["info_firma"] = {"no_aplica": True, "mensaje": "DUEE no requiere firma digital"}
    elif tipo == "FACTURA":
        # Usar solo página 1 para evitar duplicación ORIGINAL/DUPLICADO/TRIPLICADO
        texto_p1 = extraer_texto_primera_pagina(filepath)
        datos = extraer_datos_factura(texto_p1)
        # Fallback N° comprobante desde nombre de archivo
        if not datos.get("nro_comprobante"):
            datos["nro_comprobante"] = extraer_nro_comprobante_de_filename(filepath.name)
        info_firma = verificar_firma_digital_real(filepath)
        datos["tiene_firma_digital"] = info_firma["tiene_firma"]
        datos["info_firma"] = info_firma
    elif tipo == "JUSTIFICACION":
        # Usar solo página 1 (Informe de Gasto)
        texto_p1 = extraer_texto_primera_pagina(filepath)
        datos = extraer_datos_justificacion(texto_p1, filename=filepath.name)
        info_firma = verificar_firma_digital_real(filepath)
        datos["tiene_firma_digital"] = info_firma["tiene_firma"]
        datos["info_firma"] = info_firma
    elif tipo == "ANEXO2":
        datos = extraer_datos_anexo2(texto)
        datos["tiene_firma_digital"] = None
        datos["info_firma"] = {"no_aplica": True, "mensaje": "ANEXO II no requiere firma digital"}
    else:
        datos = {"tipo": tipo}
        datos["tiene_firma_digital"] = None
        datos["info_firma"] = {}

    datos["validacion_contenido"] = validacion_contenido
    datos["contenido_valido"] = validacion_contenido.get("valido", False) if validacion_contenido else False
    datos["archivo"] = filepath.name
    datos["texto_raw"] = texto[:2000]

    return datos


def procesar_carpeta(carpeta_path):
    """
    Procesa todos los PDFs de una carpeta.
    Soporta múltiples facturas y justificaciones por DUEE.
    Documentos desconocidos (FRM_NOTA_PEDIDO, FRM_ORDEN_COMPRA, etc.) se ignoran.
    """
    carpeta = Path(carpeta_path)
    resultados = {
        "DUEE": None,
        "FACTURAS": [],        # Lista — soporta N facturas por expediente
        "JUSTIFICACIONES": [], # Lista — soporta N justificaciones por expediente
        "ANEXO2": None,
        "OTROS": []
    }

    archivos_pdf = sorted(
        p for p in carpeta.iterdir() if p.is_file() and p.suffix.lower() == ".pdf"
    )
    logger.info(f"Procesando carpeta: {carpeta} ({len(archivos_pdf)} PDFs)")

    for archivo in archivos_pdf:
        datos = procesar_documento(archivo)
        tipo = datos.get("tipo", "DESCONOCIDO")

        if tipo == "DUEE":
            if resultados["DUEE"] is not None:
                logger.warning(f"DUEE duplicado: {archivo.name}")
            resultados["DUEE"] = datos
        elif tipo == "FACTURA":
            resultados["FACTURAS"].append(datos)
        elif tipo == "JUSTIFICACION":
            resultados["JUSTIFICACIONES"].append(datos)
        elif tipo == "ANEXO2":
            if resultados["ANEXO2"] is not None:
                logger.warning(f"ANEXO2 duplicado: {archivo.name}")
            resultados["ANEXO2"] = datos
        else:
            # DESCONOCIDO: ignorar silenciosamente (FRM_NOTA_PEDIDO, FRM_ORDEN_COMPRA, etc.)
            resultados["OTROS"].append(datos)

    logger.info(
        f"  Resultado: DUEE={'sí' if resultados['DUEE'] else 'no'}, "
        f"Facturas={len(resultados['FACTURAS'])}, "
        f"Justificaciones={len(resultados['JUSTIFICACIONES'])}, "
        f"ANEXO2={'sí' if resultados['ANEXO2'] else 'no'}, "
        f"Ignorados={len(resultados['OTROS'])}"
    )
    return resultados
