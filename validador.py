"""
Módulo de validación y reglas de negocio
Sistema Gatekeeper - Auditoría Pre-Visado
Versión 2.2 - Soporte multi-factura por DUEE
"""

import logging
from dataclasses import dataclass
from typing import List, Optional, Dict, Any
from enum import Enum

logger = logging.getLogger("gatekeeper.validador")


class EstadoValidacion(Enum):
    APROBADO = "APROBADO"
    RECHAZADO = "RECHAZADO"
    ADVERTENCIA = "ADVERTENCIA"
    PENDIENTE = "PENDIENTE"


@dataclass
class ResultadoValidacion:
    nivel: str
    estado: EstadoValidacion
    mensaje: str
    detalles: Optional[Dict[str, Any]] = None


@dataclass
class ReporteAuditoria:
    estado_final: EstadoValidacion
    validaciones: List[ResultadoValidacion]
    datos_extraidos: Dict[str, Any]
    resumen: str


def validar_nivel1_documentos(datos_carpeta: Dict) -> ResultadoValidacion:
    """
    Nivel 1: Control de Integridad Documental
    Verifica DUEE, al menos 1 FACTURA, al menos 1 JUSTIFICACION, ANEXO2
    """
    documentos_faltantes = []
    documentos_invalidos = []

    duee = datos_carpeta.get("DUEE")
    if not duee:
        documentos_faltantes.append("DUEE")
    elif not duee.get("contenido_valido", False):
        adv = duee.get("validacion_contenido", {}).get("advertencia", "Contenido no válido")
        documentos_invalidos.append({"tipo": "DUEE", "archivo": duee.get("archivo", ""), "advertencia": adv})

    facturas = datos_carpeta.get("FACTURAS", [])
    if not facturas:
        documentos_faltantes.append("FACTURA")
    else:
        for f in facturas:
            if not f.get("contenido_valido", False):
                adv = f.get("validacion_contenido", {}).get("advertencia", "Contenido no válido")
                documentos_invalidos.append({"tipo": "FACTURA", "archivo": f.get("archivo", ""), "advertencia": adv})

    justificaciones = datos_carpeta.get("JUSTIFICACIONES", [])
    if not justificaciones:
        documentos_faltantes.append("JUSTIFICACION")
    else:
        for j in justificaciones:
            if not j.get("contenido_valido", False):
                adv = j.get("validacion_contenido", {}).get("advertencia", "Contenido no válido")
                documentos_invalidos.append({"tipo": "JUSTIFICACION", "archivo": j.get("archivo", ""), "advertencia": adv})

    anexo2 = datos_carpeta.get("ANEXO2")
    if not anexo2:
        documentos_faltantes.append("Anexo II")
    elif not anexo2.get("contenido_valido", False):
        adv = anexo2.get("validacion_contenido", {}).get("advertencia", "Contenido no válido")
        documentos_invalidos.append({"tipo": "Anexo II", "archivo": anexo2.get("archivo", ""), "advertencia": adv})

    presentes = []
    if duee: presentes.append("DUEE")
    if facturas: presentes.append(f"{len(facturas)} FACTURA(S)")
    if justificaciones: presentes.append(f"{len(justificaciones)} JUSTIFICACION(ES)")
    if anexo2: presentes.append("Anexo II")

    if documentos_faltantes:
        return ResultadoValidacion(
            nivel="Nivel 1: Integridad Documental",
            estado=EstadoValidacion.RECHAZADO,
            mensaje=f"Documentación incompleta. Faltan: {', '.join(documentos_faltantes)}",
            detalles={"presentes": presentes, "faltantes": documentos_faltantes, "invalidos": documentos_invalidos}
        )

    if documentos_invalidos:
        docs_str = "; ".join([f"{d['tipo']} ({d['archivo']}): {d['advertencia']}" for d in documentos_invalidos])
        return ResultadoValidacion(
            nivel="Nivel 1: Integridad Documental",
            estado=EstadoValidacion.RECHAZADO,
            mensaje=f"Documentos con contenido inválido: {docs_str}",
            detalles={"presentes": presentes, "faltantes": [], "invalidos": documentos_invalidos}
        )

    return ResultadoValidacion(
        nivel="Nivel 1: Integridad Documental",
        estado=EstadoValidacion.APROBADO,
        mensaje=f"Documentación completa y válida: {', '.join(presentes)}",
        detalles={"presentes": presentes, "faltantes": [], "invalidos": []}
    )


def validar_vinculacion(datos_carpeta: Dict) -> ResultadoValidacion:
    """
    Nivel 1b: Cada factura debe tener su justificación correspondiente
    (vinculadas por N° de comprobante)
    """
    facturas = datos_carpeta.get("FACTURAS", [])
    justificaciones = datos_carpeta.get("JUSTIFICACIONES", [])

    just_por_nro = {}
    for j in justificaciones:
        nro = j.get("nro_comprobante")
        if nro:
            just_por_nro[nro] = j

    sin_justificacion = []
    con_justificacion = []

    for f in facturas:
        nro = f.get("nro_comprobante")
        archivo = f.get("archivo", "")
        if nro and nro in just_por_nro:
            con_justificacion.append(nro)
        else:
            sin_justificacion.append(archivo or nro or "?")

    detalles = {
        "total_facturas": len(facturas),
        "con_justificacion": len(con_justificacion),
        "sin_justificacion": sin_justificacion
    }

    if sin_justificacion:
        return ResultadoValidacion(
            nivel="Vinculación Facturas-Justificaciones",
            estado=EstadoValidacion.RECHAZADO,
            mensaje=f"Facturas sin justificación: {', '.join(sin_justificacion)}",
            detalles=detalles
        )

    return ResultadoValidacion(
        nivel="Vinculación Facturas-Justificaciones",
        estado=EstadoValidacion.APROBADO,
        mensaje=f"Todas las facturas ({len(facturas)}) tienen justificación",
        detalles=detalles
    )


def validar_nivel2_identidad(datos_carpeta: Dict) -> ResultadoValidacion:
    """Nivel 2: CUIT consistente entre DUEE y todas las facturas"""
    duee = datos_carpeta.get("DUEE", {}) or {}
    facturas = datos_carpeta.get("FACTURAS", [])

    cuit_duee = duee.get("cuit")
    errores = []
    cuits_facturas = set()
    facturas_sin_cuit = []

    for f in facturas:
        cuit_f = f.get("cuit")
        if cuit_f:
            cuits_facturas.add(cuit_f)
            if cuit_duee and cuit_duee != cuit_f:
                errores.append(f"CUIT {f.get('archivo', '')} ({cuit_f}) ≠ DUEE ({cuit_duee})")
        else:
            facturas_sin_cuit.append(f.get("archivo", "") or "?")

    if len(cuits_facturas) > 1:
        errores.append(f"Facturas con distintos CUIT: {', '.join(sorted(cuits_facturas))}")

    detalles = {
        "cuit_duee": cuit_duee,
        "cuits_facturas": sorted(cuits_facturas),
        "facturas_sin_cuit": facturas_sin_cuit,
    }

    if errores:
        return ResultadoValidacion(
            nivel="Nivel 2: Identidad y Referencia",
            estado=EstadoValidacion.RECHAZADO,
            mensaje="Inconsistencias de CUIT: " + "; ".join(errores),
            detalles=detalles
        )

    if not cuit_duee or not cuits_facturas or facturas_sin_cuit:
        faltan = []
        if not cuit_duee:
            faltan.append("DUEE")
        if facturas_sin_cuit:
            faltan.append(f"factura(s): {', '.join(facturas_sin_cuit)}")
        return ResultadoValidacion(
            nivel="Nivel 2: Identidad y Referencia",
            estado=EstadoValidacion.ADVERTENCIA,
            mensaje=f"No se pudo extraer el CUIT en {', '.join(faltan)} para validación completa",
            detalles=detalles
        )

    return ResultadoValidacion(
        nivel="Nivel 2: Identidad y Referencia",
        estado=EstadoValidacion.APROBADO,
        mensaje=f"CUIT consistente en todos los documentos: {cuit_duee}",
        detalles=detalles
    )


def validar_nivel3_montos(datos_carpeta: Dict) -> ResultadoValidacion:
    """Nivel 3: Suma de facturas = Total DUEE = Total ANEXO II"""
    duee = datos_carpeta.get("DUEE", {}) or {}
    facturas = datos_carpeta.get("FACTURAS", [])
    anexo2 = datos_carpeta.get("ANEXO2", {}) or {}

    monto_duee = duee.get("monto")
    montos_facturas = [f.get("monto") for f in facturas if f.get("monto") is not None]
    suma_facturas = round(sum(montos_facturas), 2) if montos_facturas else None
    monto_anexo = anexo2.get("total_general")

    tolerancia = 1.00
    errores = []

    detalles = {
        "monto_duee": monto_duee,
        "suma_facturas": suma_facturas,
        "monto_anexo_ii": monto_anexo,
        "cantidad_facturas": len(facturas),
        "montos_individuales": montos_facturas
    }

    if monto_duee is not None and suma_facturas is not None:
        if abs(monto_duee - suma_facturas) > tolerancia:
            errores.append(f"Suma facturas (${suma_facturas:,.2f}) ≠ Total DUEE (${monto_duee:,.2f})")

    if monto_duee is not None and monto_anexo is not None:
        if abs(monto_duee - monto_anexo) > tolerancia:
            errores.append(f"Total DUEE (${monto_duee:,.2f}) ≠ Total Anexo II (${monto_anexo:,.2f})")

    if errores:
        return ResultadoValidacion(
            nivel="Nivel 3: Validación Financiera",
            estado=EstadoValidacion.RECHAZADO,
            mensaje="Error en importes: " + "; ".join(errores),
            detalles=detalles
        )

    if monto_duee is None or suma_facturas is None or monto_anexo is None:
        return ResultadoValidacion(
            nivel="Nivel 3: Validación Financiera",
            estado=EstadoValidacion.ADVERTENCIA,
            mensaje="No se pudieron extraer todos los montos para validación completa",
            detalles=detalles
        )

    return ResultadoValidacion(
        nivel="Nivel 3: Validación Financiera",
        estado=EstadoValidacion.APROBADO,
        mensaje=f"{len(facturas)} factura(s): ${suma_facturas:,.2f} = DUEE ${monto_duee:,.2f}",
        detalles=detalles
    )


def validar_nivel4_firmas(datos_carpeta: Dict) -> ResultadoValidacion:
    """Nivel 4: Firmas digitales en todas las facturas y justificaciones"""
    facturas = datos_carpeta.get("FACTURAS", [])
    justificaciones = datos_carpeta.get("JUSTIFICACIONES", [])

    errores = []
    info_firmas = {"facturas": [], "justificaciones": []}

    for f in facturas:
        info = f.get("info_firma", {}) or {}
        firmantes = info.get("firmantes", [])
        nombre = firmantes[0].split(',')[0] if firmantes else None
        info_firmas["facturas"].append({
            "archivo": f.get("archivo", ""),
            "tiene_firma": f.get("tiene_firma_digital", False),
            "firmante": nombre,
            "metodo": info.get("metodo_deteccion")
        })
        if not f.get("tiene_firma_digital"):
            errores.append(f"Factura sin firma: {f.get('archivo', '')}")

    for j in justificaciones:
        info = j.get("info_firma", {}) or {}
        firmantes = info.get("firmantes", [])
        nombre = firmantes[0].split(',')[0] if firmantes else None
        info_firmas["justificaciones"].append({
            "archivo": j.get("archivo", ""),
            "tiene_firma": j.get("tiene_firma_digital", False),
            "firmante": nombre,
            "metodo": info.get("metodo_deteccion")
        })
        if not j.get("tiene_firma_digital"):
            errores.append(f"Justificación sin firma: {j.get('archivo', '')}")

    if errores:
        return ResultadoValidacion(
            nivel="Nivel 4: Firmas Digitales",
            estado=EstadoValidacion.RECHAZADO,
            mensaje="; ".join(errores) + " (DUEE y Anexo II no requieren firma)",
            detalles=info_firmas
        )

    return ResultadoValidacion(
        nivel="Nivel 4: Firmas Digitales",
        estado=EstadoValidacion.APROBADO,
        mensaje=f"Firma digital válida en {len(facturas)} factura(s) y {len(justificaciones)} justificación(es)",
        detalles=info_firmas
    )


def validar_nivel5_anexo2(datos_carpeta: Dict) -> ResultadoValidacion:
    """
    Nivel 5: Cada factura debe aparecer en el ANEXO II con importe coincidente
    """
    facturas = datos_carpeta.get("FACTURAS", [])
    anexo2 = datos_carpeta.get("ANEXO2", {}) or {}
    comprobantes_anexo = anexo2.get("comprobantes", [])
    total_anexo = anexo2.get("total_general")
    tolerancia = 1.00

    detalles = {
        "comprobantes_en_anexo": len(comprobantes_anexo),
        "total_anexo": total_anexo,
        "resultados_por_factura": []
    }

    if not comprobantes_anexo:
        return ResultadoValidacion(
            nivel="Nivel 5: Cruce con Anexo II",
            estado=EstadoValidacion.ADVERTENCIA,
            mensaje="No se pudieron extraer comprobantes del Anexo II",
            detalles=detalles
        )

    errores = []
    for f in facturas:
        nro = f.get("nro_comprobante")
        monto = f.get("monto")
        archivo = f.get("archivo", "")

        if not nro:
            detalles["resultados_por_factura"].append({"archivo": archivo, "estado": "sin_nro"})
            errores.append(f"No se pudo extraer N° comprobante de {archivo}")
            continue

        comp = next((c for c in comprobantes_anexo if c.get("nro_comprobante") == nro), None)
        if not comp:
            detalles["resultados_por_factura"].append({"archivo": archivo, "nro": nro, "estado": "no_encontrado"})
            errores.append(f"Comprobante {nro} no aparece en Anexo II")
            continue

        importe_anexo = comp.get("importe")
        if monto is not None and importe_anexo is not None:
            if abs(monto - importe_anexo) > tolerancia:
                detalles["resultados_por_factura"].append({
                    "archivo": archivo, "nro": nro,
                    "estado": "importe_diferente",
                    "monto_factura": monto, "importe_anexo": importe_anexo
                })
                errores.append(f"{nro}: Factura ${monto:,.2f} ≠ Anexo II ${importe_anexo:,.2f}")
                continue

        detalles["resultados_por_factura"].append({
            "archivo": archivo, "nro": nro, "estado": "ok",
            "importe": importe_anexo
        })

    if errores:
        return ResultadoValidacion(
            nivel="Nivel 5: Cruce con Anexo II",
            estado=EstadoValidacion.RECHAZADO,
            mensaje="; ".join(errores),
            detalles=detalles
        )

    n = len(facturas)
    msg = (f"{n} comprobante(s) verificados en Anexo II"
           + (f", total Anexo: ${total_anexo:,.2f}" if total_anexo else ""))
    return ResultadoValidacion(
        nivel="Nivel 5: Cruce con Anexo II",
        estado=EstadoValidacion.APROBADO,
        mensaje=msg,
        detalles=detalles
    )


def ejecutar_auditoria(datos_carpeta: Dict) -> ReporteAuditoria:
    """Ejecuta la auditoría completa de 5+ niveles."""
    validaciones = []
    estado_final = EstadoValidacion.APROBADO

    def _rechazar(r):
        return ReporteAuditoria(
            estado_final=EstadoValidacion.RECHAZADO,
            validaciones=validaciones,
            datos_extraidos=datos_carpeta,
            resumen=f"RECHAZADO: {r.mensaje}"
        )

    # Nivel 1: Integridad documental
    r1 = validar_nivel1_documentos(datos_carpeta)
    validaciones.append(r1)
    if r1.estado == EstadoValidacion.RECHAZADO:
        return _rechazar(r1)

    # Vinculación facturas-justificaciones
    rv = validar_vinculacion(datos_carpeta)
    validaciones.append(rv)
    if rv.estado == EstadoValidacion.RECHAZADO:
        return _rechazar(rv)

    # Nivel 2: Identidad CUIT
    r2 = validar_nivel2_identidad(datos_carpeta)
    validaciones.append(r2)
    if r2.estado == EstadoValidacion.RECHAZADO:
        return _rechazar(r2)
    if r2.estado == EstadoValidacion.ADVERTENCIA:
        estado_final = EstadoValidacion.ADVERTENCIA

    # Nivel 3: Montos
    r3 = validar_nivel3_montos(datos_carpeta)
    validaciones.append(r3)
    if r3.estado == EstadoValidacion.RECHAZADO:
        return _rechazar(r3)
    if r3.estado == EstadoValidacion.ADVERTENCIA:
        estado_final = EstadoValidacion.ADVERTENCIA

    # Nivel 4: Firmas
    r4 = validar_nivel4_firmas(datos_carpeta)
    validaciones.append(r4)
    if r4.estado == EstadoValidacion.RECHAZADO:
        return _rechazar(r4)

    # Nivel 5: Cruce con Anexo II
    r5 = validar_nivel5_anexo2(datos_carpeta)
    validaciones.append(r5)
    if r5.estado == EstadoValidacion.RECHAZADO:
        return _rechazar(r5)
    if r5.estado == EstadoValidacion.ADVERTENCIA:
        estado_final = EstadoValidacion.ADVERTENCIA

    if estado_final == EstadoValidacion.APROBADO:
        resumen = "✅ APROBADO - Expediente listo para visado"
    elif estado_final == EstadoValidacion.ADVERTENCIA:
        resumen = "⚠️ APROBADO CON ADVERTENCIAS - Revisar observaciones"
    else:
        resumen = "❌ RECHAZADO - Ver detalles de errores"

    return ReporteAuditoria(
        estado_final=estado_final, validaciones=validaciones,
        datos_extraidos=datos_carpeta, resumen=resumen
    )
