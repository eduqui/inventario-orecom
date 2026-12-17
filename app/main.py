import os
from fastapi import FastAPI, Depends, HTTPException
from pydantic import BaseModel
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from sqlalchemy.orm import Session

from app.core import get_db, Bien, Material, MovimientoBien, MovimientoMaterial, Usuario, obtener_usuario_actual
from app.bienes import router as bienes_router
from app.materiales_docs import router as materiales_docs_router

app = FastAPI(title="INVENTARIO ORECOM", version="2.0.0")

_USUARIOS_IMPORTACION_HABILITADOS = set()


class PermisoImportacionRequest(BaseModel):
    email: str
    habilitado: bool = True


@app.get("/api/admin/permiso-importacion")
def estado_permiso_importacion(
    email: str = "",
    user: Usuario = Depends(obtener_usuario_actual),
):
    correo_obj = (email or getattr(user, "email", "") or "").strip().lower()
    es_adm = str(getattr(user, "rol", "")).upper() == "ADMIN"
    permitido = es_adm or (correo_obj in _USUARIOS_IMPORTACION_HABILITADOS)
    return {
        "ok": True,
        "email": correo_obj,
        "es_admin": es_adm,
        "importacion_habilitada": permitido,
        "usuarios_habilitados": sorted(_USUARIOS_IMPORTACION_HABILITADOS) if es_adm else [],
    }


@app.post("/api/admin/permiso-importacion")
def configurar_permiso_importacion(
    datos: PermisoImportacionRequest,
    user: Usuario = Depends(obtener_usuario_actual),
):
    if str(getattr(user, "rol", "")).upper() != "ADMIN":
        raise HTTPException(status_code=403, detail="Solo el administrador puede otorgar o revocar importacion masiva.")
    correo = (datos.email or "").strip().lower()
    if not correo:
        raise HTTPException(status_code=400, detail="Indique un correo valido.")
    if datos.habilitado:
        _USUARIOS_IMPORTACION_HABILITADOS.add(correo)
    else:
        _USUARIOS_IMPORTACION_HABILITADOS.discard(correo)
    return {
        "ok": True,
        "email": correo,
        "habilitado": datos.habilitado,
        "usuarios_habilitados": sorted(_USUARIOS_IMPORTACION_HABILITADOS),
    }


_MODULO_ADMIN_ACTIVO = "NINGUNO"


class ModuloAdminRequest(BaseModel):
    modulo: str


@app.post("/api/admin/modulo-activo")
def configurar_modulo_admin(
    datos: ModuloAdminRequest,
    user: Usuario = Depends(obtener_usuario_actual),
):
    global _MODULO_ADMIN_ACTIVO
    if str(getattr(user, "rol", "")).upper() != "ADMIN":
        raise HTTPException(status_code=403, detail="Solo el administrador puede cambiar modulos criticos.")
    elegido = (datos.modulo or "NINGUNO").strip().upper()
    if elegido not in {"NINGUNO", "IMPORTACION", "CONFIGURACION"}:
        raise HTTPException(status_code=400, detail="Modulo no valido.")
    _MODULO_ADMIN_ACTIVO = elegido
    return {"ok": True, "modulo_activo": _MODULO_ADMIN_ACTIVO}



@app.api_route("/api/bienes/busqueda-global", methods=["GET", "POST"])
def busqueda_global_bienes(q: str = "", db: Session = Depends(get_db)):
    from sqlalchemy import or_
    from app.core import Bien, BaseMatriz
    termino = (q or "").strip()
    if len(termino) < 2:
        return {"resultados": []}
    patron = f"%{termino}%"
    resultados = []
    codigos_inv = set()
    barras_inv = set()

    for b in db.query(Bien).filter(or_(
        Bien.codigo.ilike(patron),
        Bien.codigo_barras.ilike(patron),
        Bien.nombre.ilike(patron),
        Bien.serie.ilike(patron),
        Bien.modelo.ilike(patron),
        Bien.unidad.ilike(patron),
        Bien.grupo.ilike(patron),
    )).limit(50).all():
        cod = (b.codigo or "").strip().upper()
        bar = (b.codigo_barras or "").strip()
        if cod:
            codigos_inv.add(cod)
        if bar:
            barras_inv.add(bar)
        resultados.append({
            "en_inventario": True,
            "codigo": cod,
            "codigo_barras": bar,
            "nombre": b.nombre or "",
            "serie": b.serie or "",
            "marca": b.unidad or b.modelo or "",
            "ubicacion": b.grupo or "",
            "estado": b.estado or "ACTIVO",
            "ficha": getattr(b, "foto_url", None) or getattr(b, "documento_url", None) or ""
        })

    for m in db.query(BaseMatriz).filter(or_(
        BaseMatriz.codigo.ilike(patron),
        BaseMatriz.codigo_barras.ilike(patron),
        BaseMatriz.nombre.ilike(patron),
        BaseMatriz.serie.ilike(patron),
        BaseMatriz.modelo.ilike(patron),
    )).limit(50).all():
        cod = (m.codigo or "").strip().upper()
        bar = (m.codigo_barras or "").strip()
        if (cod and cod in codigos_inv) or (bar and bar in barras_inv):
            continue
        resultados.append({
            "en_inventario": False,
            "codigo": cod,
            "codigo_barras": bar,
            "usuario": getattr(m, "usuario", "") or "",
            "ubicacion": getattr(m, "ubicacion", "") or "",
            "nombre": m.nombre or "",
            "serie": m.serie or "",
            "marca": getattr(m, "unidad", "") or m.modelo or "",
            "ubicacion": (getattr(m, "ubicacion", "") or getattr(m, "grupo", "") or "").strip(),
            "estado": "NO EN INVENTARIO (BASE MATRIZ)",
            "ficha": ""
        })

    return {"resultados": resultados[:60]}


# === ORECOM PERSONAL & DOC HELPER ===
@app.get("/api/personal")
def listar_personal_orecom(q: str = "", db: Session = Depends(get_db)):
    from app.core import Personal, Usuario
    lista = []
    vistos = set()
    q_low = (q or "").strip().lower()

    # 1. Leer primero desde la tabla Personal en BD
    try:
        for p in db.query(Personal).order_by(Personal.nombre).all():
            nom = str(getattr(p, "nombre", "") or "").strip()
            dni = str(getattr(p, "dni", "") or "").strip()
            if not nom:
                continue
            if q_low and q_low not in nom.lower() and q_low not in dni.lower():
                continue
            key = nom.lower()
            if key not in vistos:
                vistos.add(key)
                lista.append({"nombre": nom, "dni": dni, "area": ""})
    except Exception:
        pass

    # 2. Complementar con usuarios registrados que tengan nombre/dni
    try:
        for u in db.query(Usuario).all():
            nom = str(getattr(u, "nombre", "") or getattr(u, "email", "") or "").strip()
            dni = re.sub(r"\D", "", str(getattr(u, "dni", "") or ""))
            if not nom:
                continue
            if q_low and q_low not in nom.lower() and q_low not in dni.lower():
                continue
            key = nom.lower()
            if key not in vistos:
                vistos.add(key)
                lista.append({"nombre": nom, "dni": dni, "area": ""})
    except Exception:
        pass

    return {"personal": lista, "items": lista}
# === FIN ORECOM PERSONAL & DOC HELPER ===


app.include_router(bienes_router)
app.include_router(materiales_docs_router)

os.makedirs("static", exist_ok=True)
app.mount("/static", StaticFiles(directory="static"), name="static")

@app.get("/", response_class=HTMLResponse)
def inicio():
    ruta_html = os.path.join("static", "index.html")
    if os.path.exists(ruta_html):
        return FileResponse(ruta_html, media_type="text/html")
    return """
    <html>
      <body style="font-family: Arial, sans-serif; padding: 40px; background: #0f172a; color: #f8fafc;">
        <h1>INVENTARIO ORECOM</h1>
        <p>API activa. Crea <code>static/index.html</code> para cargar la interfaz completa.</p>
      </body>
    </html>
    """

@app.get("/api/dashboard")
def resumen_dashboard(db: Session = Depends(get_db), user: Usuario = Depends(obtener_usuario_actual)):
    total_bienes = db.query(Bien).count()
    bienes_activos = db.query(Bien).filter(Bien.estado == "ACTIVO").count()
    bienes_salida = db.query(Bien).filter(Bien.estado == "SALIDA").count()
    total_materiales = db.query(Material).count()
    stock_bajo = db.query(Material).filter(Material.stock <= 5).count()
    mov_bienes = db.query(MovimientoBien).count()
    mov_mat = db.query(MovimientoMaterial).count()
    return {
        "total_bienes": total_bienes,
        "bienes_activos": bienes_activos,
        "bienes_salida": bienes_salida,
        "total_materiales": total_materiales,
        "stock_bajo": stock_bajo,
        "total_movimientos": mov_bienes + mov_mat,
        "usuario": user.email,
        "rol": user.rol
    }

from app.documentos_excel import router as documentos_excel_router
app.include_router(documentos_excel_router)
