import os
from fastapi import FastAPI, Depends
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from sqlalchemy.orm import Session

from app.core import get_db, Bien, Material, MovimientoBien, MovimientoMaterial, Usuario, obtener_usuario_actual
from app.bienes import router as bienes_router
from app.materiales_docs import router as materiales_docs_router

app = FastAPI(title="INVENTARIO ORECOM", version="2.0.0")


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
            "nombre": m.nombre or "",
            "serie": m.serie or "",
            "marca": getattr(m, "unidad", "") or m.modelo or "",
            "ubicacion": getattr(m, "grupo", "") or "BASE MATRIZ",
            "estado": "NO EN INVENTARIO (BASE MATRIZ)",
            "ficha": ""
        })

    return {"resultados": resultados[:60]}


# === ORECOM PERSONAL & DOC HELPER ===
@app.get("/api/personal")
def listar_personal_orecom(db: Session = Depends(get_db)):
    from pathlib import Path
    import openpyxl
    from app.core import Usuario
    lista = []
    vistos = set()

    xlsx = Path("datos_orecom.xlsx")
    if xlsx.exists():
        try:
            wb = openpyxl.load_workbook(xlsx, data_only=True, read_only=True)
            for sheet in wb.sheetnames:
                if any(k in sheet.lower() for k in ["pers", "empl", "trab", "usu", "dni"]):
                    ws = wb[sheet]
                    rows = list(ws.iter_rows(values_only=True))
                    if not rows:
                        continue
                    headers = [str(c or "").strip().lower() for c in rows[0]]
                    idx_nom = next((i for i, h in enumerate(headers) if any(k in h for k in ["nombre", "personal", "empleado", "trabajador", "apellidos"])), -1)
                    idx_dni = next((i for i, h in enumerate(headers) if "dni" in h or "doc" in h), -1)
                    idx_area = next((i for i, h in enumerate(headers) if any(k in h for k in ["area", "?rea", "dependencia", "oficina", "unidad", "cargo"])), -1)
                    if idx_nom != -1:
                        for r in rows[1:]:
                            nom = str(r[idx_nom] or "").strip() if idx_nom < len(r) else ""
                            dni_raw = str(r[idx_dni] or "").strip() if (idx_dni != -1 and idx_dni < len(r)) else ""
                            dni = re.sub(r"\.0$", "", dni_raw)
                            dni = re.sub(r"\D", "", dni)
                            area = str(r[idx_area] or "").strip() if (idx_area != -1 and idx_area < len(r)) else ""
                            if nom and "@" not in nom and nom.lower() not in vistos:
                                vistos.add(nom.lower())
                                lista.append({"nombre": nom, "dni": dni, "area": area})
        except Exception:
            pass

    try:
        for u in db.query(Usuario).filter(Usuario.activo == True).all():
            nom = (u.nombre or "").strip()
            dni = re.sub(r"\D", "", str(getattr(u, "dni", "") or ""))
            if nom and nom.lower() not in vistos:
                vistos.add(nom.lower())
                lista.append({"nombre": nom, "dni": dni, "area": ""})
    except Exception:
        pass

    lista.sort(key=lambda x: x["nombre"])
    return {"personal": lista}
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
