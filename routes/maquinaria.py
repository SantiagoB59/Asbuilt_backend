from flask import Blueprint, request, jsonify
from models import Maquinaria
from extensions import db
import os
import uuid
from sqlalchemy import or_
from models import TipoMaquinaria, MaquinariaHoras
from flask_jwt_extended import (
    jwt_required,
    get_jwt_identity,
    verify_jwt_in_request,
)
from datetime import datetime
from zoneinfo import ZoneInfo
from services.auditoria_service import registrar_movimiento
from services.lecturas_service import (
    aplicar_lectura_maquinaria,
    anular_lectura_maquinaria,
    restaurar_lectura_maquinaria,
)

maquinaria_bp = Blueprint('maquinaria', __name__)


# ============================================================
# CARPETAS
# ============================================================

UPLOAD_FOLDER = 'uploads/maquinaria'
DOCUMENTOS_FOLDER = 'uploads/maquinaria/documentos'

ALLOWED_IMAGE_EXTENSIONS = {'png', 'jpg', 'jpeg'}
ALLOWED_DOCUMENT_EXTENSIONS = {'pdf'}


# ============================================================
# HELPERS
# ============================================================

def allowed_image(filename):
    if not filename or '.' not in filename:
        return False

    return (
        filename.rsplit('.', 1)[1].lower()
        in ALLOWED_IMAGE_EXTENSIONS
    )


def allowed_pdf(filename):
    if not filename or '.' not in filename:
        return False

    return (
        filename.rsplit('.', 1)[1].lower()
        in ALLOWED_DOCUMENT_EXTENSIONS
    )


# ============================================================
# GUARDAR IMAGEN
# ============================================================

def guardar_imagen(file):

    if not file or not file.filename:
        return None

    if not allowed_image(file.filename):
        return None

    os.makedirs(UPLOAD_FOLDER, exist_ok=True)

    ext = file.filename.rsplit('.', 1)[1].lower()

    filename = f"{uuid.uuid4()}.{ext}"

    path = os.path.join(
        UPLOAD_FOLDER,
        filename
    )

    file.save(path)

    return f"/uploads/maquinaria/{filename}"


# ============================================================
# GUARDAR DOCUMENTO PDF
# ============================================================

def guardar_documento(file, tipo_documento):

    if not file or not file.filename:
        return None

    if not allowed_pdf(file.filename):
        return None

    os.makedirs(DOCUMENTOS_FOLDER, exist_ok=True)

    filename = (
        f"{tipo_documento}_"
        f"{uuid.uuid4()}.pdf"
    )

    path = os.path.join(
        DOCUMENTOS_FOLDER,
        filename
    )

    file.save(path)

    return (
        f"/uploads/maquinaria/documentos/"
        f"{filename}"
    )


# ============================================================
# LISTAR
# ============================================================

@maquinaria_bp.route('/', methods=['GET'])
def listar():

    estado = request.args.get('estado')
    tipo = request.args.get('tipo')
    search = request.args.get('search')

    query = Maquinaria.query.filter(
        Maquinaria.activo.is_(True)
    )

    if estado:
        query = query.filter(
            Maquinaria.estado == estado
        )

    if tipo:
        query = query.filter(
            Maquinaria.tipo_maquinaria_id == tipo
        )

    if search:

        search = search.strip()

        query = query.filter(
            or_(
                Maquinaria.codigo.ilike(
                    f"%{search}%"
                ),
                Maquinaria.marca.ilike(
                    f"%{search}%"
                ),
                Maquinaria.modelo.ilike(
                    f"%{search}%"
                ),
                Maquinaria.linea.ilike(
                    f"%{search}%"
                ),
                Maquinaria.operador.ilike(
                    f"%{search}%"
                )
            )
        )

    return jsonify([
        m.to_dict()
        for m in query.all()
    ])


# ============================================================
# OBTENER POR ID
# ============================================================

@maquinaria_bp.route('/<int:id>', methods=['GET'])
def obtener(id):

    m = Maquinaria.query.get_or_404(id)

    return jsonify(
        m.to_dict()
    )


# ============================================================
# CREAR
# ============================================================

@maquinaria_bp.route('/', methods=['POST'])
def crear():

    data = dict(request.form)

    # ========================================================
    # ARCHIVOS
    # ========================================================

    foto = request.files.get('foto')

    tarjeta_registro = request.files.get(
        'tarjeta_registro'
    )

    ficha_tecnica = request.files.get(
        'ficha_tecnica'
    )

    # ========================================================
    # VALIDACIONES
    # ========================================================

    if not data.get('tipo_maquinaria_id'):

        return jsonify({
            "error": "tipo_maquinaria_id requerido"
        }), 400

    # ========================================================
    # HORÓMETRO
    # ========================================================

    if 'horometro_actual' in data:

        try:

            data['horometro_actual'] = float(
                data['horometro_actual']
            )

        except:

            return jsonify({
                "error":
                    "horometro_actual debe ser numérico"
            }), 400

    # ========================================================
    # COLUMNAS
    # ========================================================

    columnas_validas = (
        Maquinaria.__table__.columns.keys()
    )

    m = Maquinaria(**{
        k: v
        for k, v in data.items()
        if k in columnas_validas
    })

    # ========================================================
    # FOTO
    # ========================================================

    foto_url = guardar_imagen(foto)

    if foto_url:
        m.foto_url = foto_url

    # ========================================================
    # TARJETA DE REGISTRO
    # ========================================================

    if tarjeta_registro:

        tarjeta_url = guardar_documento(
            tarjeta_registro,
            'tarjeta_registro'
        )

        if tarjeta_url:

            m.tarjeta_registro = tarjeta_url

    # ========================================================
    # FICHA TÉCNICA
    # ========================================================

    if ficha_tecnica:

        ficha_url = guardar_documento(
            ficha_tecnica,
            'ficha_tecnica'
        )

        if ficha_url:

            m.ficha_tecnica = ficha_url

    # ========================================================
    # GUARDAR
    # ========================================================

    db.session.add(m)

    db.session.commit()

    return jsonify(
        m.to_dict()
    ), 201


# ============================================================
# ACTUALIZAR
# ============================================================

@maquinaria_bp.route('/<int:id>', methods=['PUT'])
def actualizar(id):

    m = Maquinaria.query.get_or_404(id)

    data = dict(request.form)

    # ========================================================
    # ARCHIVOS
    # ========================================================

    foto = request.files.get('foto')

    tarjeta_registro = request.files.get(
        'tarjeta_registro'
    )

    ficha_tecnica = request.files.get(
        'ficha_tecnica'
    )

    # ========================================================
    # CAMPOS NORMALES
    # ========================================================

    columnas_validas = (
        Maquinaria.__table__.columns.keys()
    )

    for k, v in data.items():

        if k in columnas_validas:

            setattr(
                m,
                k,
                v
            )

    # ========================================================
    # FOTO
    # ========================================================

    if foto:

        foto_url = guardar_imagen(
            foto
        )

        if foto_url:

            m.foto_url = foto_url

    # ========================================================
    # TARJETA DE REGISTRO
    # ========================================================

    if tarjeta_registro:

        tarjeta_url = guardar_documento(
            tarjeta_registro,
            'tarjeta_registro'
        )

        if tarjeta_url:

            m.tarjeta_registro = tarjeta_url

    # ========================================================
    # FICHA TÉCNICA
    # ========================================================

    if ficha_tecnica:

        ficha_url = guardar_documento(
            ficha_tecnica,
            'ficha_tecnica'
        )

        if ficha_url:

            m.ficha_tecnica = ficha_url

    # ========================================================
    # GUARDAR
    # ========================================================

    db.session.commit()

    return jsonify(
        m.to_dict()
    )


# ============================================================
# ELIMINAR
# ============================================================

@maquinaria_bp.route('/<int:id>', methods=['DELETE'])
def eliminar(id):

    m = Maquinaria.query.get_or_404(id)

    m.activo = False

    db.session.commit()

    return jsonify({
        "message":
            "Maquinaria desactivada"
    })


# ============================================================
# STATS
# ============================================================

@maquinaria_bp.route('/stats', methods=['GET'])
def stats():

    total = Maquinaria.query.filter_by(
        activo=True
    ).count()

    operativos = Maquinaria.query.filter_by(
        estado='OPERATIVA',
        activo=True
    ).count()

    taller = Maquinaria.query.filter_by(
        estado='TALLER',
        activo=True
    ).count()

    inactivos = Maquinaria.query.filter_by(
        estado='INACTIVA',
        activo=True
    ).count()

    return jsonify({
        "total": total,
        "operativos": operativos,
        "en_taller": taller,
        "inactivos": inactivos
    })


# ============================================================
# TIPOS
# ============================================================

@maquinaria_bp.route('/tipos', methods=['GET'])
def tipos():

    tipos = TipoMaquinaria.query.all()

    return jsonify([
        {
            "id": t.id,
            "nombre": t.nombre
        }
        for t in tipos
    ])


# ============================================================
# ANOMALÍAS DE HORÓMETRO
# ============================================================

def _usuario_actual_id():
    try:
        verify_jwt_in_request(optional=True)
        identity = get_jwt_identity()
        if identity is None:
            return None
        if isinstance(identity, dict):
            return identity.get('id')
        return int(identity)
    except Exception:
        return None


@maquinaria_bp.route('/horas-anomalias', methods=['GET'])
@jwt_required()
def listar_horas_anomalias():
    query = MaquinariaHoras.query.join(MaquinariaHoras.maquinaria)

    maquinaria_id = request.args.get('maquinaria_id', type=int)
    codigo = (request.args.get('codigo') or '').strip()
    estado = (request.args.get('estado') or 'ANOMALO').upper()
    desde = request.args.get('desde')
    hasta = request.args.get('hasta')

    if maquinaria_id:
        query = query.filter(
            MaquinariaHoras.maquinaria_id == maquinaria_id
        )

    if codigo:
        query = query.filter(Maquinaria.codigo.ilike(f'%{codigo}%'))

    if estado == 'ANULADO':
        query = query.filter(MaquinariaHoras.anulado == True)
    elif estado in ('ANOMALO', 'PENDIENTE'):
        query = query.filter(
            MaquinariaHoras.anulado == False,
            MaquinariaHoras.estado == 'ANOMALO',
        )
        if estado == 'PENDIENTE':
            query = query.filter(MaquinariaHoras.aplicada == False)
    elif estado == 'VALIDO':
        query = query.filter(
            MaquinariaHoras.anulado == False,
            MaquinariaHoras.estado == 'VALIDO',
        )

    if desde:
        query = query.filter(
            MaquinariaHoras.fecha >= f'{desde} 00:00:00'
        )

    if hasta:
        query = query.filter(
            MaquinariaHoras.fecha <= f'{hasta} 23:59:59'
        )

    registros = (
        query
        .order_by(
            MaquinariaHoras.fecha.desc(),
            MaquinariaHoras.id.desc()
        )
        .limit(500)
        .all()
    )

    return jsonify([r.to_dict() for r in registros])


@maquinaria_bp.route(
    '/horas-anomalias/<int:id>/aprobar',
    methods=['POST']
)
@jwt_required()
def aprobar_horas_anomalia(id):
    registro = MaquinariaHoras.query.get_or_404(id)

    if registro.anulado:
        return jsonify({
            'error': 'La lectura está anulada. Restáurela primero.'
        }), 400

    m = registro.maquinaria
    antes = m.to_dict() if m else None

    aplicar_lectura_maquinaria(registro)

    db.session.commit()

    registrar_movimiento(
        'APROBAR',
        modulo='maquinaria',
        entidad='MaquinariaHoras',
        entidad_id=registro.id,
        descripcion=(
            f'Aprobó lectura atípica de horómetro de '
            f'{m.codigo if m else registro.maquinaria_id}: '
            f'{registro.lectura_anterior} -> {registro.horas}'
        ),
        datos_antes=antes,
        datos_despues=m.to_dict() if m else None,
    )

    return jsonify({
        'message': 'Lectura aprobada y aplicada a la maquinaria',
        'aplicada_a_maquinaria': True,
        'lectura': registro.to_dict(),
        'maquinaria': m.to_dict() if m else None,
    })


@maquinaria_bp.route(
    '/horas-anomalias/<int:id>/corregir',
    methods=['POST']
)
@jwt_required()
def corregir_horas_anomalia(id):
    registro = MaquinariaHoras.query.get_or_404(id)

    data = request.get_json(silent=True) or {}

    try:
        horas = float(data.get('horas', data.get('horometro')))
    except (TypeError, ValueError):
        return jsonify({
            'error': 'Debe indicar un valor de horómetro válido'
        }), 400

    if horas < 0:
        return jsonify({
            'error': 'El horómetro no puede ser negativo'
        }), 400

    motivo = (data.get('motivo') or '').strip()

    if not motivo:
        return jsonify({
            'error': 'Debe indicar el motivo de la corrección'
        }), 400

    m = registro.maquinaria
    antes = m.to_dict() if m else None
    horas_anteriores = registro.horas

    if registro.anulado:
        registro.horas = horas
        aplicada = False
    else:
        aplicar_lectura_maquinaria(registro, horas)
        aplicada = True

    registro.corregido = True
    registro.corregido_at = datetime.now(ZoneInfo('America/Bogota'))
    registro.corregido_por = _usuario_actual_id()
    registro.motivo_correccion = motivo

    db.session.commit()

    registrar_movimiento(
        'CORREGIR',
        modulo='maquinaria',
        entidad='MaquinariaHoras',
        entidad_id=registro.id,
        descripcion=(
            f'Corrigió lectura de horómetro de '
            f'{m.codigo if m else registro.maquinaria_id}: '
            f'{horas_anteriores} -> {registro.horas}'
        ),
        datos_antes=antes,
        datos_despues=m.to_dict() if m else None,
    )

    return jsonify({
        'message': 'Lectura corregida correctamente',
        'aplicada_a_maquinaria': aplicada,
        'lectura': registro.to_dict(),
        'maquinaria': m.to_dict() if m else None,
    })


@maquinaria_bp.route(
    '/horas-anomalias/<int:id>/anular',
    methods=['POST']
)
@jwt_required()
def anular_horas_anomalia(id):
    registro = MaquinariaHoras.query.get_or_404(id)

    data = request.get_json(silent=True) or {}
    motivo = (
        data.get('motivo') or
        data.get('motivo_anulacion') or
        ''
    ).strip()

    if not motivo:
        return jsonify({
            'error': 'Debe indicar el motivo de anulación'
        }), 400

    if registro.anulado:
        return jsonify({
            'error': 'La lectura ya está anulada'
        }), 400

    m = registro.maquinaria
    antes = m.to_dict() if m else None

    aplicada = anular_lectura_maquinaria(
        registro,
        motivo,
        _usuario_actual_id(),
    )

    db.session.commit()

    registrar_movimiento(
        'ANULAR',
        modulo='maquinaria',
        entidad='MaquinariaHoras',
        entidad_id=registro.id,
        descripcion=(
            f'Anuló lectura de horómetro de '
            f'{m.codigo if m else registro.maquinaria_id}: '
            f'{registro.lectura_anterior} -> {registro.horas}'
        ),
        datos_antes=antes,
        datos_despues=m.to_dict() if m else None,
    )

    return jsonify({
        'message': 'Lectura anulada correctamente',
        'aplicada_a_maquinaria': aplicada,
        'lectura': registro.to_dict(),
        'maquinaria': m.to_dict() if m else None,
    })


@maquinaria_bp.route(
    '/horas-anomalias/<int:id>/restaurar',
    methods=['POST']
)
@jwt_required()
def restaurar_horas_anomalia(id):
    registro = MaquinariaHoras.query.get_or_404(id)

    if not registro.anulado:
        return jsonify({
            'error': 'La lectura no está anulada'
        }), 400

    m = registro.maquinaria
    antes = m.to_dict() if m else None

    aplicada = restaurar_lectura_maquinaria(registro)

    db.session.commit()

    registrar_movimiento(
        'RESTAURAR',
        modulo='maquinaria',
        entidad='MaquinariaHoras',
        entidad_id=registro.id,
        descripcion=(
            f'Restauró lectura de horómetro de '
            f'{m.codigo if m else registro.maquinaria_id}: '
            f'{registro.horas}'
        ),
        datos_antes=antes,
        datos_despues=m.to_dict() if m else None,
    )

    return jsonify({
        'message': 'Lectura restaurada correctamente',
        'aplicada_a_maquinaria': aplicada,
        'lectura': registro.to_dict(),
        'maquinaria': m.to_dict() if m else None,
    })