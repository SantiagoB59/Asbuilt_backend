import json
from datetime import datetime
from flask import request, has_request_context
from flask_jwt_extended import verify_jwt_in_request, get_jwt_identity, get_jwt
from extensions import db
from models import AuditoriaMovimiento, Usuario


SENSITIVE_KEYS = {'password', 'password_hash', 'token', 'refresh_token', 'authorization', 'secret'}


def _safe_json(value):
    if value is None:
        return None
    try:
        def default(o):
            if hasattr(o, 'isoformat'):
                return o.isoformat()
            return str(o)
        text = json.dumps(value, ensure_ascii=False, default=default)
        if len(text) > 10000:
            return text[:10000] + '... [truncado]'
        return text
    except Exception:
        try:
            text = str(value)
            return text[:10000]
        except Exception:
            return None


def _sanitize(data):
    if isinstance(data, dict):
        out = {}
        for k, v in data.items():
            if str(k).lower() in SENSITIVE_KEYS:
                out[k] = '***'
            else:
                out[k] = _sanitize(v)
        return out
    if isinstance(data, list):
        return [_sanitize(x) for x in data]
    return data


def _obtener_usuario_actual_safe():
    try:
        verify_jwt_in_request(optional=True)
        identity = get_jwt_identity()
        if identity is None:
            return None
        claims = get_jwt() or {}
        usuario_id = None
        try:
            usuario_id = int(identity)
        except Exception:
            if isinstance(identity, dict):
                usuario_id = identity.get('id')
        usuario = Usuario.query.get(usuario_id) if usuario_id else None
        return {
            'id': usuario_id,
            'nombre': (usuario.nombre if usuario else None) or claims.get('nombre'),
            'username': (usuario.username if usuario else None) or claims.get('username') or claims.get('sub'),
            'rol': (usuario.rol.nombre if usuario and usuario.rol else None) or claims.get('rol'),
        }
    except Exception:
        return None


def inferir_accion(metodo):
    m = (metodo or '').upper()
    if m == 'POST':
        return 'CREAR'
    if m in ('PUT', 'PATCH'):
        return 'ACTUALIZAR'
    if m == 'DELETE':
        return 'ELIMINAR'
    return m or 'MOVIMIENTO'


def inferir_modulo(path):
    path = (path or '').strip('/')
    parts = path.split('/')
    # /api/<modulo>/...
    if len(parts) >= 2 and parts[0] == 'api':
        return parts[1]
    return parts[0] if parts else None


def registrar_movimiento(
    accion,
    modulo=None,
    entidad=None,
    entidad_id=None,
    descripcion=None,
    datos_antes=None,
    datos_despues=None,
    usuario=None,
    status_code=None,
):
    """
    Registra un movimiento en auditoría. Nunca debe romper el flujo principal.
    """
    try:
        if has_request_context():
            req_user = _obtener_usuario_actual_safe() or {}
            ip = request.headers.get('X-Forwarded-For', request.remote_addr)
            endpoint = request.endpoint
            metodo = request.method
            ruta = request.path
        else:
            req_user = {}
            ip = None
            endpoint = None
            metodo = None
            ruta = None

        u = usuario or req_user
        mov = AuditoriaMovimiento(
            fecha=datetime.utcnow(),
            usuario_id=u.get('id') if isinstance(u, dict) else None,
            usuario_nombre=u.get('nombre') if isinstance(u, dict) else None,
            usuario_username=u.get('username') if isinstance(u, dict) else None,
            rol=u.get('rol') if isinstance(u, dict) else None,
            accion=(accion or 'MOVIMIENTO')[:30],
            modulo=(modulo or (inferir_modulo(ruta) if ruta else None)),
            entidad=entidad[:80] if entidad else None,
            entidad_id=str(entidad_id)[:80] if entidad_id is not None else None,
            descripcion=descripcion,
            datos_antes=_safe_json(_sanitize(datos_antes)),
            datos_despues=_safe_json(_sanitize(datos_despues)),
            ip=ip[:64] if ip else None,
            endpoint=endpoint[:255] if endpoint else None,
            metodo=metodo[:10] if metodo else None,
            ruta=ruta[:255] if ruta else None,
            status_code=status_code,
        )
        db.session.add(mov)
        db.session.commit()
        return mov
    except Exception:
        try:
            db.session.rollback()
        except Exception:
            pass
        return None
