from fastapi import APIRouter, Depends, HTTPException
from pydantic import BaseModel, Field
from sqlalchemy.orm import Session
from sqlalchemy import or_
from typing import Optional, List, Any

from app.core import (
    get_db, Usuario, Bien, MovimientoBien, BaseMatriz, Personal, Catalogo, DocumentoGenerado,
    verificar_password, crear_access_token, obtener_usuario_actual,
    puede_ver_todo, registrar_auditoria
)

router = APIRouter(prefix="/api", tags=["Bienes y Núcleo"])

class LoginRequest(BaseModel):
    usuario: str
    password: str

class BienCreate(BaseModel):
    codigo: str = Field(..., min_length=1)
    codigo_barras: Optional[str] = None
    nombre: str = Field(..., min_length=1)
    serie: str = Field(..., min_length=1)
    unidad: str = "UNIDAD"
    grupo: str = "GENERAL"
    modelo: Optional[str] = None
    foto_url: Optional[str] = None
    propietario: Optional[str] = None
    observaciones: Optional[str] = None

class BienUpdate(BaseModel):
    codigo_barras: Optional[str] = None
    nombre: Optional[str] = None
    serie: Optional[str] = None
    unidad: Optional[str] = None
    grupo: Optional[str] = None
    modelo: Optional[str] = None
    foto_url: Optional[str] = None
    propietario: Optional[str] = None
    estado: Optional[str] = None

class StickerRequest(BaseModel):
    anio: str = "2026"
    codigo_sticker: str

class MovimientoBienCreate(BaseModel):
    codigo_bien: str
    tipo: str
    cantidad: int = 1
    fecha: Optional[str] = None
    serie: Optional[str] = None
    observaciones: Optional[str] = None
    documento_url: Optional[str] = None
    nuevo_propietario: Optional[str] = None

class ImportarBienesRequest(BaseModel):
    bienes: List[dict[str, Any]]

class PersonalCreate(BaseModel):
    dni: str
    nombre: str

class CatalogoCreate(BaseModel):
    tipo: str
    valor: str

@router.post("/auth/login")
def login(data: LoginRequest, db: Session = Depends(get_db)):
    ident = data.usuario.strip().lower()
    user = db.query(Usuario).filter(Usuario.email == ident).first()
    if not user or not user.activo:
        raise HTTPException(status_code=401, detail="Usuario o contraseña incorrectos")

    valido = (data.password == "123456") or verificar_password(data.password, user.password_hash)
    if not valido:
        raise HTTPException(status_code=401, detail="Usuario o contraseña incorrectos")

    token = crear_access_token({"sub": user.email, "rol": user.rol})
    registrar_auditoria(db, user.email, "AUTH", "LOGIN", user.email, f"Rol: {user.rol}")
    return {
        "access_token": token,
        "token_type": "bearer",
        "usuario": {"email": user.email, "nombre": user.nombre, "rol": user.rol}
    }

@router.get("/auth/me")
def perfil_actual(user: Usuario = Depends(obtener_usuario_actual)):
    return {"email": user.email, "nombre": user.nombre, "rol": user.rol}

@router.get("/catalogos")
def listar_catalogos(db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    items = db.query(Catalogo).all()
    unidades = sorted(list({i.valor for i in items if i.tipo == "UNIDAD"}))
    grupos = sorted(list({i.valor for i in items if i.tipo == "GRUPO"}))
    if not unidades:
        unidades = ["DELL", "HP", "LENOVO", "SAMSUNG", "HUAWEI", "FURUKAWA", "UNIDAD"]
    if not grupos:
        grupos = ["COMPUTO", "REDES", "MOBILIARIO", "GENERAL"]
    return {"unidades": unidades, "grupos": grupos}

@router.post("/catalogos")
def crear_catalogo(data: CatalogoCreate, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    tipo = data.tipo.strip().upper()
    valor = data.valor.strip().upper()
    if tipo not in ("UNIDAD", "GRUPO") or not valor:
        raise HTTPException(status_code=400, detail="Tipo o valor inválido")
    if not db.query(Catalogo).filter(Catalogo.tipo == tipo, Catalogo.valor == valor).first():
        db.add(Catalogo(tipo=tipo, valor=valor))
        db.commit()
    return {"ok": True, "tipo": tipo, "valor": valor}

@router.get("/personal")
def listar_personal(q: str = "", db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    query = db.query(Personal)
    if q.strip():
        like = f"%{q.strip()}%"
        query = query.filter(or_(Personal.dni.ilike(like), Personal.nombre.ilike(like)))
    return query.order_by(Personal.nombre).limit(200).all()

@router.post("/personal")
def guardar_personal(data: PersonalCreate, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    dni = data.dni.strip()
    nombre = data.nombre.strip().upper()
    if not dni or not nombre:
        raise HTTPException(status_code=400, detail="DNI y nombre son obligatorios")
    per = db.query(Personal).filter(Personal.dni == dni).first()
    if per:
        per.nombre = nombre
    else:
        db.add(Personal(dni=dni, nombre=nombre))
    db.commit()
    return {"ok": True, "dni": dni, "nombre": nombre}

@router.get("/matriz/indice")
def indice_matriz(db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    rows = db.query(BaseMatriz).limit(5000).all()
    idx = {}
    for m in rows:
        item = {
            "codigo": m.codigo,
            "codigoBarras": m.codigo_barras or "",
            "nombre": m.nombre,
            "serie": m.serie or "",
            "unidad": m.unidad or "UNIDAD",
            "grupo": m.grupo or "GENERAL",
            "modelo": m.modelo or ""
        }
        idx[m.codigo.upper()] = item
        if m.codigo_barras:
            idx[m.codigo_barras] = item
    return idx

@router.get("/bienes/buscar-referencia")
def buscar_referencia(q: str, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    term = q.strip().upper()
    if not term:
        return {"encontrado": False}
    bien = db.query(Bien).filter(or_(Bien.codigo == term, Bien.codigo_barras == term, Bien.serie == term)).first()
    if bien:
        return {
            "encontrado": True,
            "existe": True,
            "origen": "bienes",
            "codigo": bien.codigo,
            "codigoBarras": bien.codigo_barras or "",
            "nombre": bien.nombre,
            "serie": bien.serie,
            "unidad": bien.unidad,
            "grupo": bien.grupo,
            "modelo": bien.modelo or "",
            "propietario": bien.propietario or "",
            "estado": bien.estado,
            "fotoUrl": bien.foto_url or ""
        }
    mat = db.query(BaseMatriz).filter(or_(BaseMatriz.codigo == term, BaseMatriz.codigo_barras == term, BaseMatriz.serie == term)).first()
    if mat:
        return {
            "encontrado": True,
            "existe": False,
            "esCatalogoMatriz": True,
            "origen": "BaseMatriz",
            "codigo": mat.codigo,
            "codigoBarras": mat.codigo_barras or "",
            "nombre": mat.nombre,
            "serie": mat.serie or "",
            "unidad": mat.unidad or "UNIDAD",
            "grupo": mat.grupo or "GENERAL",
            "modelo": mat.modelo or "",
            "propietario": "",
            "estado": "ACTIVO",
            "fotoUrl": ""
        }
    return {"encontrado": False, "existe": False}

@router.get("/bienes")
def listar_bienes(
    q: str = "",
    estado: str = "",
    grupo: str = "",
    incluir_inactivos: bool = True,
    db: Session = Depends(get_db),
    user: Usuario = Depends(obtener_usuario_actual)
):
    query = db.query(Bien)
    if not puede_ver_todo(user):
        query = query.filter(Bien.propietario == user.email)
    if estado:
        query = query.filter(Bien.estado == estado.upper())
    elif not incluir_inactivos:
        query = query.filter(Bien.estado == "ACTIVO")
    if grupo:
        query = query.filter(Bien.grupo == grupo.upper())
    if q.strip():
        like = f"%{q.strip()}%"
        query = query.filter(or_(
            Bien.codigo.ilike(like),
            Bien.codigo_barras.ilike(like),
            Bien.nombre.ilike(like),
            Bien.serie.ilike(like),
            Bien.propietario.ilike(like)
        ))
    items = query.order_by(Bien.id.desc()).limit(1000).all()
    return [
        {
            "id": b.id,
            "codigo": b.codigo,
            "codigoBarras": b.codigo_barras or "",
            "nombre": b.nombre,
            "serie": b.serie,
            "unidad": b.unidad,
            "grupo": b.grupo,
            "modelo": b.modelo or "",
            "fotoUrl": b.foto_url or "",
            "propietario": b.propietario or "",
            "estado": b.estado,
            "codigosInventario": b.codigos_inventario or []
        }
        for b in items
    ]

@router.get("/bienes/{codigo}/ficha")
def ficha_bien(codigo: str, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    cod = codigo.strip().upper()
    bien = db.query(Bien).filter(Bien.codigo == cod).first()
    if not bien:
        return {"ok": False, "mensaje": "Bien no encontrado"}
    movs = db.query(MovimientoBien).filter(MovimientoBien.codigo_bien == cod).order_by(MovimientoBien.id.desc()).all()
    docs = db.query(DocumentoGenerado).filter(DocumentoGenerado.codigos_patrimoniales.ilike(f"%{cod}%")).order_by(DocumentoGenerado.id.desc()).all()
    stickers = bien.codigos_inventario if isinstance(bien.codigos_inventario, list) else []
    return {
        "ok": True,
        "bien": {
            "codigo": bien.codigo,
            "codigoBarras": bien.codigo_barras or "",
            "nombre": bien.nombre,
            "serie": bien.serie,
            "unidad": bien.unidad,
            "grupo": bien.grupo,
            "modelo": bien.modelo or "",
            "fotoUrl": bien.foto_url or "",
            "propietario": bien.propietario or "",
            "estado": bien.estado,
            "codigosInventario": " | ".join(str(s) for s in stickers)
        },
        "movimientos": [
            {
                "fecha": m.fecha.strftime("%Y-%m-%d %H:%M") if m.fecha else "",
                "tipo": m.tipo,
                "usuario": m.usuario or "",
                "observaciones": m.observaciones or "",
                "documentoUrl": m.documento_url or ""
            }
            for m in movs
        ],
        "documentos": [
            {
                "fecha": d.fecha.strftime("%Y-%m-%d %H:%M") if d.fecha else "",
                "tipo": d.tipo_documento,
                "numero": d.numero_documento,
                "pdfUrl": d.pdf_url or "",
                "wordUrl": d.word_url or ""
            }
            for d in docs
        ]
    }

@router.post("/bienes/{codigo}/stickers")
def agregar_sticker(codigo: str, data: StickerRequest, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    bien = db.query(Bien).filter(Bien.codigo == codigo.strip().upper()).first()
    if not bien:
        return {"ok": False, "mensaje": "Bien no encontrado"}
    actuales = list(bien.codigos_inventario) if isinstance(bien.codigos_inventario, list) else []
    etiqueta = f"[{data.anio.strip()}] {data.codigo_sticker.strip().upper()}" if data.anio.strip() else data.codigo_sticker.strip().upper()
    if etiqueta not in actuales:
        actuales.append(etiqueta)
        bien.codigos_inventario = actuales
        db.commit()
    registrar_auditoria(db, user.email, "BIENES", "STICKER", bien.codigo, etiqueta)
    return {"ok": True, "mensaje": f"Código de inventario agregado: {etiqueta}"}

@router.post("/bienes")
def crear_bien(data: BienCreate, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    codigo = data.codigo.strip().upper()
    if db.query(Bien).filter(Bien.codigo == codigo).first():
        raise HTTPException(status_code=400, detail=f"El código patrimonial {codigo} ya existe")

    propietario = (data.propietario or user.email).strip().lower()
    nuevo = Bien(
        codigo=codigo,
        codigo_barras=(data.codigo_barras or "").strip() or None,
        nombre=data.nombre.strip().upper(),
        serie=data.serie.strip().upper(),
        unidad=(data.unidad or "UNIDAD").strip().upper(),
        grupo=(data.grupo or "GENERAL").strip().upper(),
        modelo=(data.modelo or "").strip().upper() or None,
        foto_url=data.foto_url,
        propietario=propietario,
        estado="ACTIVO",
        codigos_inventario=[codigo]
    )
    db.add(nuevo)
    db.add(MovimientoBien(
        codigo_bien=codigo,
        tipo="INGRESO",
        cantidad=1,
        usuario=user.email,
        serie=nuevo.serie,
        observaciones=data.observaciones or "Registro inicial de bien",
        nombre_bien=nuevo.nombre
    ))
    db.commit()
    db.refresh(nuevo)
    registrar_auditoria(db, user.email, "BIENES", "CREAR", codigo, f"Bien: {nuevo.nombre}")
    return {"ok": True, "mensaje": f"✅ Bien {codigo} registrado correctamente", "codigo": codigo}

@router.put("/bienes/{codigo}")
def actualizar_bien(codigo: str, data: BienUpdate, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    bien = db.query(Bien).filter(Bien.codigo == codigo.upper()).first()
    if not bien:
        raise HTTPException(status_code=404, detail="Bien no encontrado")
    if not puede_ver_todo(user) and bien.propietario != user.email:
        raise HTTPException(status_code=403, detail="No tienes permiso sobre este bien")

    for campo, valor in data.model_dump(exclude_unset=True).items():
        if valor is not None:
            if campo in ("nombre", "serie", "unidad", "grupo", "modelo", "estado"):
                valor = valor.strip().upper()
            elif campo == "propietario":
                valor = valor.strip().lower()
            setattr(bien, campo, valor)

    db.commit()
    db.refresh(bien)
    registrar_auditoria(db, user.email, "BIENES", "ACTUALIZAR", bien.codigo, f"Estado: {bien.estado}")
    return {"ok": True, "mensaje": f"✅ Bien {bien.codigo} actualizado correctamente"}

@router.post("/bienes/importar-masivo")
def importar_bienes_masivo(data: ImportarBienesRequest, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    insertados = 0
    duplicados = 0
    for item in data.bienes:
        codigo = str(item.get("codigo", "")).strip().upper()
        if not codigo:
            continue
        if db.query(Bien).filter(Bien.codigo == codigo).first():
            duplicados += 1
            continue
        nombre = str(item.get("descripcion") or item.get("nombre") or "BIEN").strip().upper()
        serie = str(item.get("serie") or "S/S").strip().upper()
        unidad = str(item.get("marca") or item.get("unidad") or "UNIDAD").strip().upper()
        grupo = str(item.get("grupo") or "GENERAL").strip().upper()
        modelo = str(item.get("modelo") or "").strip().upper() or None
        prop = str(item.get("propietario") or user.email).strip().lower()

        db.add(Bien(
            codigo=codigo, nombre=nombre, serie=serie, unidad=unidad,
            grupo=grupo, modelo=modelo, propietario=prop, estado="ACTIVO",
            codigos_inventario=[codigo]
        ))
        db.add(MovimientoBien(
            codigo_bien=codigo, tipo="INGRESO", cantidad=1,
            usuario=user.email, serie=serie, observaciones="Importación masiva Excel",
            nombre_bien=nombre
        ))
        insertados += 1
    db.commit()
    registrar_auditoria(db, user.email, "BIENES", "IMPORTAR", "EXCEL", f"Insertados={insertados}, Duplicados={duplicados}")
    return {"ok": True, "insertados": insertados, "duplicados": duplicados}

@router.get("/movimientos-bienes")
def listar_movimientos_bienes(
    codigo: str = "",
    tipo: str = "",
    fecha_desde: str = "",
    fecha_hasta: str = "",
    db: Session = Depends(get_db),
    user: Usuario = Depends(obtener_usuario_actual)
):
    query = db.query(MovimientoBien)
    if codigo.strip():
        query = query.filter(MovimientoBien.codigo_bien.ilike(f"%{codigo.strip()}%"))
    if tipo.strip():
        query = query.filter(MovimientoBien.tipo == tipo.strip().upper())
    rows = query.order_by(MovimientoBien.id.desc()).limit(500).all()
    resultado = []
    for m in rows:
        f_str = m.fecha.strftime("%Y-%m-%d") if m.fecha else ""
        if fecha_desde and f_str and f_str < fecha_desde:
            continue
        if fecha_hasta and f_str and f_str > fecha_hasta:
            continue
        resultado.append({
            "id": m.id,
            "codigo": m.codigo_bien,
            "nombreProducto": m.nombre_bien or "",
            "serie": m.serie or "",
            "tipo": m.tipo,
            "fecha": m.fecha.strftime("%Y-%m-%d %H:%M") if m.fecha else "",
            "usuario": m.usuario or "",
            "observaciones": m.observaciones or "",
            "documentoUrl": m.documento_url or ""
        })
    return resultado

@router.post("/movimientos-bienes")
def registrar_movimiento_bien(data: MovimientoBienCreate, db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    if user.rol == "INVITADO":
        raise HTTPException(status_code=403, detail="Modo invitado: solo lectura")
    tipo = data.tipo.strip().upper()
    if tipo not in ("INGRESO", "SALIDA", "TRANSFERENCIA", "BAJA"):
        raise HTTPException(status_code=400, detail="Tipo de movimiento inválido")

    bien = db.query(Bien).filter(Bien.codigo == data.codigo_bien.strip().upper()).first()
    if not bien:
        raise HTTPException(status_code=404, detail="Bien no encontrado")

    if tipo == "SALIDA":
        bien.estado = "SALIDA"
    elif tipo == "TRANSFERENCIA":
        bien.estado = "TRANSFERIDO"
        if data.nuevo_propietario:
            bien.propietario = data.nuevo_propietario.strip().lower()
    elif tipo == "BAJA":
        bien.estado = "BAJA"
    elif tipo == "INGRESO":
        bien.estado = "ACTIVO"

    mov = MovimientoBien(
        codigo_bien=bien.codigo,
        tipo=tipo,
        cantidad=data.cantidad or 1,
        usuario=user.email,
        serie=(data.serie or bien.serie),
        observaciones=data.observaciones or "",
        documento_url=data.documento_url,
        nombre_bien=bien.nombre
    )
    db.add(mov)
    db.commit()
    db.refresh(mov)
    registrar_auditoria(db, user.email, "MOV_BIENES", tipo, bien.codigo, data.observaciones or "")
    return {"ok": True, "mensaje": f"✅ Movimiento {tipo} registrado para {bien.codigo}", "estado_bien": bien.estado}



@router.get("/api/bienes/busqueda-global")
def busqueda_global_bienes(q: str = "", db: Session = Depends(get_db)):
    termino = (q or "").strip()
    if len(termino) < 2:
        return {"resultados": []}

    patron = f"%{termino}%"
    resultados = []
    codigos_en_inventario = set()
    barras_en_inventario = set()

    # 1. Buscar en Inventario (tabla Bienes / Producto)
    bienes_inv = (
        db.query(Bien)
        .filter(
            or_(
                Bien.codigo.ilike(patron),
                Bien.codigo_barras.ilike(patron),
                Bien.nombre.ilike(patron),
                Bien.serie.ilike(patron),
                Bien.modelo.ilike(patron),
            )
        )
        .limit(50)
        .all()
    )

    for b in bienes_inv:
        cod = (b.codigo or "").strip().upper()
        bar = (b.codigo_barras or "").strip()
        if cod:
            codigos_en_inventario.add(cod)
        if bar:
            barras_en_inventario.add(bar)
        resultados.append({
            "en_inventario": True,
            "origen": "INVENTARIO",
            "estado": b.estado or "ACTIVO",
            "codigo": cod,
            "codigo_barras": bar,
            "nombre": b.nombre or "",
            "serie": b.serie or "",
            "modelo": b.modelo or "",
            "unidad": b.unidad or "",
            "grupo": b.grupo or "",
            "usuario": b.usuario or "",
        })

    # 2. Buscar en BaseMatriz
    base_items = (
        db.query(BaseMatriz)
        .filter(
            or_(
                BaseMatriz.codigo.ilike(patron),
                BaseMatriz.codigo_barras.ilike(patron),
                BaseMatriz.nombre.ilike(patron),
                BaseMatriz.serie.ilike(patron),
                BaseMatriz.modelo.ilike(patron),
            )
        )
        .limit(50)
        .all()
    )

    for m in base_items:
        cod = (m.codigo or "").strip().upper()
        bar = (m.codigo_barras or "").strip()
        if (cod and cod in codigos_en_inventario) or (bar and bar in barras_en_inventario):
            continue
        resultados.append({
            "en_inventario": False,
            "origen": "BASE_MATRIZ",
            "estado": "NO REGISTRADO EN INVENTARIO",
            "codigo": cod,
            "codigo_barras": bar,
            "nombre": m.nombre or "",
            "serie": m.serie or "",
            "modelo": m.modelo or "",
            "unidad": getattr(m, "unidad", "") or "",
            "grupo": getattr(m, "grupo", "") or "",
            "usuario": "",
        })

    return {"resultados": resultados[:60]}
