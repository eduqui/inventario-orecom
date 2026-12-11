from fastapi import APIRouter, Depends, HTTPException, UploadFile, File
from pydantic import BaseModel, Field
from sqlalchemy.orm import Session
from sqlalchemy import or_
from typing import Optional, List, Any
from io import BytesIO
import uuid
import base64
from docx import Document

from app.core import (
    get_db, Usuario, Material, MovimientoMaterial, DocumentoGenerado,
    obtener_usuario_actual, puede_ver_todo, registrar_auditoria,
    SUPABASE_URL, SUPABASE_KEY, SUPABASE_BUCKET
)

router = APIRouter(prefix="/api", tags=["Materiales y Documentos"])

class MaterialCreate(BaseModel):
    id: Optional[str] = None
    descripcion: str = Field(..., min_length=1)
    marca: Optional[str] = None
    modelo: Optional[str] = None
    unidad: str = "UNIDAD"
    stock: Optional[int] = Field(default=0, ge=0)
    stock_inicial: Optional[int] = Field(default=None, ge=0)
    estado: Optional[str] = "ACTIVO"
    documento: Optional[str] = None
    foto_url: Optional[str] = None
    adjuntos: Optional[List[str]] = None

class MovimientoMaterialCreate(BaseModel):
    id_material: str
    tipo: str
    cantidad: int = Field(..., gt=0)
    documento: Optional[str] = None
    observaciones: Optional[str] = None

class ImportarMaterialesRequest(BaseModel):
    materiales: List[dict[str, Any]]

class Base64UploadRequest(BaseModel):
    base64: str
    nombre: str = "archivo.bin"
    mimeType: str = "application/octet-stream"

class DocumentoGenerarRequest(BaseModel):
    tipo_documento: str = "ORDEN_SALIDA"
    numero_documento: str = ""
    fecha: Optional[str] = ""
    codigos_patrimoniales: str = ""
    descripcion: str = ""
    destinatario: str = ""
    dni: str = ""
    dependencia: str = "ORECOM"
    motivo: str = ""
    referencia: str = ""
    observaciones: str = ""
    bienes: Optional[List[dict[str, Any]]] = None

def _supabase_client():
    if not SUPABASE_URL or not SUPABASE_KEY:
        return None
    from supabase import create_client
    return create_client(SUPABASE_URL, SUPABASE_KEY)

def _subir_bytes_supabase(contenido: bytes, nombre: str, mime: str, carpeta: str = "adjuntos") -> Optional[str]:
    sb = _supabase_client()
    if not sb:
        return None
    ext = nombre.split(".")[-1].lower() if "." in nombre else "bin"
    ruta = f"{carpeta}/{uuid.uuid4().hex}.{ext}"
    try:
        sb.storage.from_(SUPABASE_BUCKET).upload(
            path=ruta,
            file=contenido,
            file_options={"content-type": mime or "application/octet-stream"}
        )
        return sb.storage.from_(SUPABASE_BUCKET).get_public_url(ruta)
    except Exception:
        return None

def siguiente_id_material(db: Session) -> str:
    ultimo = db.query(Material).order_by(Material.id.desc()).first()
    if not ultimo or not str(ultimo.id).startswith("MAT-"):
        return "MAT-0001"
    try:
        num = int(str(ultimo.id).split("-")[1]) + 1
    except ValueError:
        num = db.query(Material).count() + 1
    return f"MAT-{num:04d}"

def siguiente_id_mov_material(db: Session) -> str:
    ultimo = db.query(MovimientoMaterial).order_by(MovimientoMaterial.id.desc()).first()
    if not ultimo or not str(ultimo.id).startswith("MOV-"):
        return "MOV-0001"
    try:
        num = int(str(ultimo.id).split("-")[1]) + 1
    except ValueError:
        num = db.query(MovimientoMaterial).count() + 1
    return f"MOV-{num:04d}"

@router.get("/materiales")
def listar_materiales(q: str = "", db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    query = db.query(Material)
    if not puede_ver_todo(user):
        query = query.filter(Material.usuario.ilike(user.email))
    if q.strip():
        like = f"%{q.strip()}%"
        query = query.filter(or_(
            Material.id.ilike(like),
            Material.descripcion.ilike(like),
            Material.marca.ilike(like),
            Material.modelo.ilike(like)
        ))
    items = query.order_by(Material.id.asc()).limit(1000).all()
    return [
        [
            m.id, m.descripcion, m.marca or "", m.modelo or "", m.unidad or "UNIDAD",
            m.stock, m.estado or "ACTIVO",
            m.fecha.strftime("%Y-%m-%d") if m.fecha else "",
            m.documento or "",
            " | ".join(m.adjuntos) if isinstance(m.adjuntos, list) else (m.adjuntos or ""),
            m.usuario or "",
            m.foto_url or ""
        ]
        for m in items
    ]

@router.post("/materiales")
def crear_o_actualizar_material(data: MaterialCreate, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")

    stock_val = data.stock_inicial if data.stock_inicial is not None else (data.stock or 0)

    if data.id:
        mat = db.query(Material).filter(Material.id == data.id.strip().upper()).first()
        if mat:
            if not puede_ver_todo(user) and (mat.usuario or "").strip().lower() != (user.email or "").strip().lower():
                raise HTTPException(status_code=403, detail="No tienes permiso sobre este material")
            mat.descripcion = data.descripcion.strip().upper()
            mat.marca = (data.marca or "").strip().upper() or None
            mat.modelo = (data.modelo or "").strip().upper() or None
            mat.unidad = (data.unidad or "UNIDAD").strip().upper()
            mat.stock = stock_val
            mat.estado = "ACTIVO" if stock_val > 0 else "SIN_STOCK"
            if data.documento is not None:
                mat.documento = data.documento.strip() or None
            if data.foto_url:
                mat.foto_url = data.foto_url
            if data.adjuntos is not None:
                mat.adjuntos = data.adjuntos
            db.commit()
            db.refresh(mat)
            registrar_auditoria(db, user.email, "MATERIALES", "EDITAR", mat.id, mat.descripcion)
            return {"ok": True, "id": mat.id, "material": mat}

    mat_id = siguiente_id_material(db)
    nuevo = Material(
        id=mat_id,
        descripcion=data.descripcion.strip().upper(),
        marca=(data.marca or "").strip().upper() or None,
        modelo=(data.modelo or "").strip().upper() or None,
        unidad=(data.unidad or "UNIDAD").strip().upper(),
        stock=stock_val,
        estado="ACTIVO" if stock_val > 0 else "SIN_STOCK",
        documento=(data.documento or "").strip() or None,
        adjuntos=data.adjuntos or [],
        usuario=user.email,
        foto_url=data.foto_url
    )
    db.add(nuevo)

    if stock_val > 0:
        db.add(MovimientoMaterial(
            id=siguiente_id_mov_material(db),
            id_material=mat_id,
            descripcion=nuevo.descripcion,
            tipo="INGRESO",
            cantidad=stock_val,
            stock_antes=0,
            stock_despues=stock_val,
            documento=data.documento or "REGISTRO INICIAL",
            observaciones="Stock inicial al crear material",
            usuario=user.email
        ))

    db.commit()
    db.refresh(nuevo)
    registrar_auditoria(db, user.email, "MATERIALES", "CREAR", mat_id, f"{nuevo.descripcion} (stock={nuevo.stock})")
    return {"ok": True, "id": nuevo.id, "material": nuevo}

@router.delete("/materiales/{id_mat}")
def eliminar_material(id_mat: str, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    mat = db.query(Material).filter(Material.id == id_mat.strip().upper()).first()
    if not mat:
        raise HTTPException(status_code=404, detail="Material no encontrado")
    if not puede_ver_todo(user) and (mat.usuario or "").strip().lower() != (user.email or "").strip().lower():
        raise HTTPException(status_code=403, detail="No tienes permiso para eliminar este material")
    db.query(MovimientoMaterial).filter(MovimientoMaterial.id_material == mat.id).delete()
    db.delete(mat)
    db.commit()
    registrar_auditoria(db, user.email, "MATERIALES", "ELIMINAR", mat.id, mat.descripcion)
    return {"ok": True}

@router.post("/materiales/importar-masivo")
def importar_materiales_masivo(data: ImportarMaterialesRequest, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    insertados = 0
    for item in data.materiales:
        desc = str(item.get("descripcion") or "").strip().upper()
        if not desc:
            continue
        stock_val = int(float(item.get("stock") or 0))
        mat_id = siguiente_id_material(db)
        nuevo = Material(
            id=mat_id,
            descripcion=desc,
            marca=str(item.get("marca") or "").strip().upper() or None,
            modelo=str(item.get("modelo") or "").strip().upper() or None,
            unidad=str(item.get("unidad") or "UNIDAD").strip().upper(),
            stock=stock_val,
            estado="ACTIVO" if stock_val > 0 else "SIN_STOCK",
            adjuntos=[],
            usuario=user.email
        )
        db.add(nuevo)
        if stock_val > 0:
            db.add(MovimientoMaterial(
                id=siguiente_id_mov_material(db),
                id_material=mat_id,
                descripcion=desc,
                tipo="INGRESO",
                cantidad=stock_val,
                stock_antes=0,
                stock_despues=stock_val,
                documento="IMPORTACION EXCEL",
                observaciones="Carga masiva",
                usuario=user.email
            ))
        db.flush()
        insertados += 1
    db.commit()
    registrar_auditoria(db, user.email, "MATERIALES", "IMPORTAR", "EXCEL", f"Insertados={insertados}")
    return {"ok": True, "insertados": insertados, "duplicados": 0}

@router.get("/movimientos-materiales")
def listar_movimientos_materiales(id_material: str = "", db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    query = db.query(MovimientoMaterial)
    if not puede_ver_todo(user):
        query = query.filter(MovimientoMaterial.usuario.ilike(user.email))
    if id_material.strip():
        query = query.filter(MovimientoMaterial.id_material == id_material.strip().upper())
    rows = query.order_by(MovimientoMaterial.id.desc()).limit(500).all()
    return [
        [
            m.id, m.id_material, m.descripcion or "", m.tipo, m.cantidad,
            m.stock_antes, m.stock_despues,
            m.fecha.strftime("%Y-%m-%d %H:%M") if m.fecha else "",
            m.documento or "", m.observaciones or "", m.usuario or ""
        ]
        for m in rows
    ]

@router.post("/movimientos-materiales")
def registrar_movimiento_material(data: MovimientoMaterialCreate, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")

    tipo = data.tipo.strip().upper()
    if tipo not in ("INGRESO", "SALIDA"):
        raise HTTPException(status_code=400, detail="Tipo debe ser INGRESO o SALIDA")

    mat = db.query(Material).filter(Material.id == data.id_material.strip().upper()).first()
    if not mat:
        raise HTTPException(status_code=404, detail="Material no encontrado")
    if not puede_ver_todo(user) and (mat.usuario or "").strip().lower() != (user.email or "").strip().lower():
        raise HTTPException(status_code=403, detail="No tienes permiso para registrar movimientos en este material")

    stock_antes = mat.stock
    if tipo == "INGRESO":
        stock_despues = stock_antes + data.cantidad
    else:
        if data.cantidad > stock_antes:
            raise HTTPException(status_code=400, detail=f"Stock insuficiente. Disponible: {stock_antes}")
        stock_despues = stock_antes - data.cantidad

    mat.stock = stock_despues
    mat.estado = "ACTIVO" if stock_despues > 0 else "SIN_STOCK"

    mov = MovimientoMaterial(
        id=siguiente_id_mov_material(db),
        id_material=mat.id,
        descripcion=mat.descripcion,
        tipo=tipo,
        cantidad=data.cantidad,
        stock_antes=stock_antes,
        stock_despues=stock_despues,
        documento=(data.documento or "").strip() or None,
        observaciones=(data.observaciones or "").strip(),
        usuario=user.email
    )
    db.add(mov)
    db.commit()
    db.refresh(mov)
    registrar_auditoria(db, user.email, "KARDEX", tipo, mat.id, f"{data.cantidad} {mat.unidad} ({stock_antes}->{stock_despues})")
    return {"ok": True, "movimiento": mov, "stock_actual": mat.stock}

@router.post("/upload")
async def subir_archivo(file: UploadFile = File(...), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    contenido = await file.read()
    url = _subir_bytes_supabase(contenido, file.filename or "archivo", file.content_type or "application/octet-stream", user.rol.lower())
    if not url:
        raise HTTPException(status_code=400, detail="No se pudo subir a Supabase Storage. Verifica bucket y claves en .env.")
    return {"ok": True, "url": url}

@router.post("/upload-base64")
def subir_archivo_base64(data: Base64UploadRequest, user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    raw = base64.b64decode(data.base64)
    url = _subir_bytes_supabase(raw, data.nombre, data.mimeType, user.rol.lower())
    return {"ok": bool(url), "url": url or ""}

@router.get("/documentos")
def listar_documentos(db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    return db.query(DocumentoGenerado).order_by(DocumentoGenerado.id.desc()).limit(200).all()

@router.post("/documentos/generar")
def generar_documento(data: DocumentoGenerarRequest, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")

    codigos_txt = data.codigos_patrimoniales
    if data.bienes and not codigos_txt:
        codigos_txt = ", ".join([str(b.get("codigo") or b.get("descripcion") or "") for b in data.bienes])

    numero_doc = data.numero_documento.strip() or f"DOC-{uuid.uuid4().hex[:6].upper()}"

    doc = Document()
    doc.add_heading("SISTEMA DE INVENTARIO - ORECOM", level=1)
    doc.add_paragraph(f"Tipo de documento: {data.tipo_documento.upper()}")
    doc.add_paragraph(f"Número de documento: {numero_doc}")
    if data.fecha:
        doc.add_paragraph(f"Fecha: {data.fecha}")
    doc.add_paragraph(f"Dependencia: {data.dependencia}")
    if data.destinatario:
        doc.add_paragraph(f"Destinatario / Responsable: {data.destinatario}")
    if data.dni:
        doc.add_paragraph(f"DNI: {data.dni}")
    if data.motivo:
        doc.add_paragraph(f"Motivo / Correlativo: {data.motivo}")
    if data.referencia:
        doc.add_paragraph(f"Referencia: {data.referencia}")
    doc.add_paragraph(f"Códigos patrimoniales: {codigos_txt or 'N/A'}")
    if data.bienes:
        for i, b in enumerate(data.bienes, 1):
            doc.add_paragraph(
                f"  {i}. Cód: {b.get('codigo') or '-'} | {b.get('descripcion') or ''} | "
                f"Marca: {b.get('unidad') or '-'} | Modelo: {b.get('modelo') or '-'} | "
                f"Serie: {b.get('serie') or '-'} | Estado: {b.get('estado') or '-'}"
            )
    doc.add_paragraph(f"Descripción / Observaciones: {data.descripcion or data.observaciones or 'Sin observaciones'}")
    doc.add_paragraph(f"Generado por: {user.nombre} ({user.email})")

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    word_url = _subir_bytes_supabase(
        buffer.getvalue(),
        f"{numero_doc.replace('/', '-')}.docx",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "documentos"
    )

    registro = DocumentoGenerado(
        tipo_documento=data.tipo_documento.upper(),
        numero_documento=numero_doc.upper(),
        codigos_patrimoniales=codigos_txt,
        descripcion=data.descripcion or data.observaciones or data.motivo,
        word_url=word_url,
        usuario=user.email
    )
    db.add(registro)
    db.commit()
    db.refresh(registro)
    registrar_auditoria(db, user.email, "DOCUMENTOS", "GENERAR", registro.numero_documento, registro.tipo_documento)
    return {
        "ok": True,
        "numero": registro.numero_documento,
        "wordUrl": word_url or "",
        "pdfUrl": "",
        "mensaje": f"✅ Documento {registro.numero_documento} generado",
        "documento": registro
    }
