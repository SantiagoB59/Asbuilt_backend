# ============================================================
# services/lecturas_service.py
# ============================================================
# Registro y control de lecturas de kilometraje / horómetro.
#
# Regla principal:
#   - Una lectura normal se aplica automáticamente al activo.
#   - Una lectura "muy rara" se registra como ANOMALO y NO se aplica
#     hasta que administración la apruebe, corrija o anule.
#
# Con esto evitamos que un error de digitación del operador o del
# administrador descontrole el ciclo de mantenimiento.
# ============================================================

from datetime import datetime, date, time, timedelta
from zoneinfo import ZoneInfo

from extensions import db
from models import VerificacionKm, MaquinariaHoras


ZONA = ZoneInfo("America/Bogota")

# Umbrales de plausibilidad. Se pueden ajustar sin tocar la lógica.
MAX_KM_POR_DIA = 1500
MAX_HORAS_POR_DIA = 24

# Saltos absolutos en una sola lectura.
MAX_SALTO_KM = 50000
MAX_SALTO_HORAS = 2000

# Tolerancias para no marcar como anómalos incrementos normales.
TOLERANCIA_KM = 100
TOLERANCIA_HORAS = 2


def ahora():
    return datetime.now(ZONA)


def _as_float(value):
    if value is None:
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def _as_datetime(value):
    if value is None:
        return None
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time.min)
    try:
        return datetime.fromisoformat(str(value))
    except (TypeError, ValueError):
        return None


def _dias_transcurridos(desde, hasta):
    desde = _as_datetime(desde)
    hasta = _as_datetime(hasta)

    if desde is None or hasta is None:
        return 1

    dias = (hasta.date() - desde.date()).days
    return max(dias, 1)


def _ultima_lectura_vehiculo(vehiculo):
    registro = (
        VerificacionKm.query
        .filter(
            VerificacionKm.vehiculo_id == vehiculo.id,
            VerificacionKm.anulado.is_(False),
            VerificacionKm.aplicada.is_(True),
        )
        .order_by(
            VerificacionKm.created_at.desc(),
            VerificacionKm.id.desc()
        )
        .first()
    )

    if registro:
        return registro.fecha_lectura or registro.created_at

    if vehiculo.ultima_verificacion_km:
        return _as_datetime(vehiculo.ultima_verificacion_km)

    return None


def _ultima_lectura_maquinaria(maquinaria):
    registro = (
        MaquinariaHoras.query
        .filter(
            MaquinariaHoras.maquinaria_id == maquinaria.id,
            MaquinariaHoras.anulado.is_(False),
            MaquinariaHoras.aplicada.is_(True),
        )
        .order_by(
            MaquinariaHoras.fecha.desc(),
            MaquinariaHoras.id.desc()
        )
        .first()
    )

    if registro:
        return registro.fecha

    return None


def evaluar_lectura_vehiculo(vehiculo, lectura, fecha_lectura=None):
    """Devuelve (es_anomalia, motivo)."""
    lectura = _as_float(lectura)

    if lectura is None:
        return True, "La lectura no es un número válido."

    if lectura < 0:
        return True, "La lectura no puede ser negativa."

    anterior = _as_float(vehiculo.km_actual)

    # Primera lectura del activo: se acepta como línea base.
    if anterior is None or anterior <= 0:
        return False, None

    if lectura < anterior:
        return (
            True,
            f"La lectura es menor que la anterior ({int(anterior):,} km)."
        )

    delta = lectura - anterior
    fecha_lectura = _as_datetime(fecha_lectura) or ahora()
    fecha_anterior = _ultima_lectura_vehiculo(vehiculo)
    dias = _dias_transcurridos(fecha_anterior, fecha_lectura)

    if delta > MAX_SALTO_KM:
        return (
            True,
            f"El incremento de {int(delta):,} km en una sola lectura "
            f"supera el máximo absoluto permitido ({MAX_SALTO_KM:,} km)."
        )

    max_permitido = (MAX_KM_POR_DIA * dias) + TOLERANCIA_KM

    if delta > max_permitido:
        return (
            True,
            f"El incremento de {int(delta):,} km en {dias} día(s) "
            f"supera el máximo permitido ({int(max_permitido):,} km)."
        )

    return False, None


def evaluar_lectura_maquinaria(maquinaria, lectura, fecha_lectura=None):
    """Devuelve (es_anomalia, motivo)."""
    lectura = _as_float(lectura)

    if lectura is None:
        return True, "La lectura no es un número válido."

    if lectura < 0:
        return True, "La lectura no puede ser negativa."

    anterior = _as_float(maquinaria.horometro_actual)

    if anterior is None or anterior <= 0:
        return False, None

    if lectura < anterior:
        return (
            True,
            f"La lectura es menor que la anterior ({anterior:,.2f} h)."
        )

    delta = lectura - anterior
    fecha_lectura = _as_datetime(fecha_lectura) or ahora()
    fecha_anterior = _ultima_lectura_maquinaria(maquinaria)
    dias = _dias_transcurridos(fecha_anterior, fecha_lectura)

    if delta > MAX_SALTO_HORAS:
        return (
            True,
            f"El incremento de {delta:,.2f} h en una sola lectura "
            f"supera el máximo absoluto permitido ({MAX_SALTO_HORAS:,} h)."
        )

    max_permitido = (MAX_HORAS_POR_DIA * dias) + TOLERANCIA_HORAS

    if delta > max_permitido:
        return (
            True,
            f"El incremento de {delta:,.2f} h en {dias} día(s) "
            f"supera el máximo permitido ({max_permitido:,.2f} h)."
        )

    return False, None


def registrar_lectura_vehiculo(
    vehiculo,
    lectura,
    origen="PREOPERACIONAL",
    usuario_id=None,
    inspeccion_id=None,
    fecha_lectura=None,
    marcar_verificacion=False,
    forzar_aplicacion=False,
):
    fecha_lectura = _as_datetime(fecha_lectura) or ahora()
    lectura = _as_float(lectura)
    es_anomalia, motivo = evaluar_lectura_vehiculo(
        vehiculo, lectura, fecha_lectura
    )
    se_aplica = (not es_anomalia) or bool(forzar_aplicacion)

    registro = VerificacionKm(
        vehiculo_id=vehiculo.id,
        vehiculo=vehiculo,
        usuario_id=usuario_id,
        inspeccion_id=inspeccion_id,
        origen=origen,
        km_anterior=vehiculo.km_actual,
        km_nuevo=int(round(lectura)) if lectura is not None else 0,
        km_gps_anterior=vehiculo.km_gps,
        km_gps_inicial_anterior=vehiculo.km_gps_inicial,
        km_base_control_anterior=vehiculo.km_base_control,
        requiere_verificacion_anterior=bool(
            vehiculo.requiere_verificacion_km
        ),
        fecha_ultima_verificacion_anterior=(
            vehiculo.ultima_verificacion_km
        ),
        fecha_proxima_verificacion_anterior=(
            vehiculo.fecha_proxima_verificacion
        ),
        estado="ANOMALO" if es_anomalia else "VALIDO",
        motivo_anomalia=motivo,
        aplicada=se_aplica,
        fecha_lectura=fecha_lectura,
        created_at=fecha_lectura,
        anulado=False,
    )

    db.session.add(registro)

    if se_aplica and lectura is not None:
        vehiculo.km_actual = int(round(lectura))

        if marcar_verificacion:
            vehiculo.km_base_control = int(round(lectura))
            vehiculo.km_gps_inicial = vehiculo.km_gps
            vehiculo.requiere_verificacion_km = False
            vehiculo.ultima_verificacion_km = fecha_lectura.date()
            vehiculo.fecha_proxima_verificacion = (
                fecha_lectura.date() + timedelta(days=15)
            )

    return registro


def registrar_lectura_maquinaria(
    maquinaria,
    lectura,
    origen="PREOPERACIONAL",
    usuario_id=None,
    inspeccion_id=None,
    fecha_lectura=None,
    forzar_aplicacion=False,
):
    fecha_lectura = _as_datetime(fecha_lectura) or ahora()
    lectura = _as_float(lectura)
    es_anomalia, motivo = evaluar_lectura_maquinaria(
        maquinaria, lectura, fecha_lectura
    )
    se_aplica = (not es_anomalia) or bool(forzar_aplicacion)

    registro = MaquinariaHoras(
        maquinaria_id=maquinaria.id,
        maquinaria=maquinaria,
        usuario_id=usuario_id,
        inspeccion_id=inspeccion_id,
        horas=lectura if lectura is not None else 0,
        lectura_anterior=maquinaria.horometro_actual,
        fecha=fecha_lectura,
        origen=origen,
        estado="ANOMALO" if es_anomalia else "VALIDO",
        motivo_anomalia=motivo,
        aplicada=se_aplica,
        anulado=False,
    )

    db.session.add(registro)

    if se_aplica and lectura is not None:
        maquinaria.horometro_actual = lectura

    return registro


def aplicar_lectura_vehiculo(registro, km=None):
    """Aprueba / corrige una lectura de vehículo y la aplica."""
    v = registro.vehiculo

    if v is None:
        raise ValueError("El vehículo de la lectura no existe.")

    if km is not None:
        registro.km_nuevo = int(round(float(km)))

    valor = int(registro.km_nuevo)

    registro.estado = "VALIDO"
    registro.motivo_anomalia = None
    registro.aplicada = True
    registro.anulado = False

    v.km_actual = valor
    v.km_base_control = valor
    v.km_gps_inicial = v.km_gps
    v.requiere_verificacion_km = False
    v.ultima_verificacion_km = ahora().date()
    v.fecha_proxima_verificacion = ahora().date() + timedelta(days=15)

    return registro


def aplicar_lectura_maquinaria(registro, horas=None):
    """Aprueba / corrige una lectura de maquinaria y la aplica."""
    m = registro.maquinaria

    if m is None:
        raise ValueError("La maquinaria de la lectura no existe.")

    if horas is not None:
        registro.horas = float(horas)

    valor = float(registro.horas)

    registro.estado = "VALIDO"
    registro.motivo_anomalia = None
    registro.aplicada = True
    registro.anulado = False

    m.horometro_actual = valor

    return registro


def anular_lectura_vehiculo(registro, motivo, usuario_id=None):
    if registro.anulado:
        raise ValueError("La lectura ya está anulada.")

    v = registro.vehiculo
    aplicada = bool(registro.aplicada)
    era_actual = (
        aplicada
        and v is not None
        and v.km_actual is not None
        and int(v.km_actual) == int(registro.km_nuevo)
    )

    registro.anulado = True
    registro.estado = "ANULADO"
    registro.anulado_at = ahora()
    registro.anulado_por = usuario_id
    registro.motivo_anulacion = motivo

    if era_actual:
        v.km_actual = registro.km_anterior or 0
        v.km_base_control = registro.km_base_control_anterior
        v.km_gps_inicial = v.km_gps
        v.requiere_verificacion_km = bool(
            registro.requiere_verificacion_anterior
        )
        v.ultima_verificacion_km = (
            registro.fecha_ultima_verificacion_anterior
        )
        v.fecha_proxima_verificacion = (
            registro.fecha_proxima_verificacion_anterior
        )

    return era_actual


def anular_lectura_maquinaria(registro, motivo, usuario_id=None):
    if registro.anulado:
        raise ValueError("La lectura ya está anulada.")

    m = registro.maquinaria
    aplicada = bool(registro.aplicada)
    era_actual = (
        aplicada
        and m is not None
        and m.horometro_actual is not None
        and abs(float(m.horometro_actual) - float(registro.horas)) < 0.01
    )

    registro.anulado = True
    registro.estado = "ANULADO"
    registro.anulado_at = ahora()
    registro.anulado_por = usuario_id
    registro.motivo_anulacion = motivo

    if era_actual:
        m.horometro_actual = (
            float(registro.lectura_anterior)
            if registro.lectura_anterior is not None
            else 0
        )

    return era_actual


def restaurar_lectura_vehiculo(registro):
    if not registro.anulado:
        raise ValueError("La lectura no está anulada.")

    v = registro.vehiculo
    estaba_aplicada = bool(registro.aplicada)
    era_anomalia = bool(
        registro.motivo_anomalia and not registro.corregido
    )

    registro.anulado = False
    registro.anulado_at = None
    registro.anulado_por = None
    registro.motivo_anulacion = None
    registro.estado = "ANOMALO" if era_anomalia else "VALIDO"

    if not estaba_aplicada:
        registro.aplicada = False
        return False

    registro.aplicada = True

    if v is not None:
        v.km_actual = int(registro.km_nuevo)
        v.km_base_control = int(registro.km_nuevo)
        v.km_gps_inicial = v.km_gps
        v.requiere_verificacion_km = False
        v.ultima_verificacion_km = ahora().date()
        v.fecha_proxima_verificacion = ahora().date() + timedelta(days=15)

    return True


def restaurar_lectura_maquinaria(registro):
    if not registro.anulado:
        raise ValueError("La lectura no está anulada.")

    m = registro.maquinaria
    estaba_aplicada = bool(registro.aplicada)
    era_anomalia = bool(
        registro.motivo_anomalia and not registro.corregido
    )

    registro.anulado = False
    registro.anulado_at = None
    registro.anulado_por = None
    registro.motivo_anulacion = None
    registro.estado = "ANOMALO" if era_anomalia else "VALIDO"

    if not estaba_aplicada:
        registro.aplicada = False
        return False

    registro.aplicada = True

    if m is not None:
        m.horometro_actual = float(registro.horas)

    return True

