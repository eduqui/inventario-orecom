import os
from fastapi import FastAPI, Depends
from fastapi.responses import HTMLResponse, FileResponse
from fastapi.staticfiles import StaticFiles
from sqlalchemy.orm import Session

from app.core import get_db, Bien, Material, MovimientoBien, MovimientoMaterial, Usuario, obtener_usuario_actual
from app.bienes import router as bienes_router
from app.materiales_docs import router as materiales_docs_router

app = FastAPI(title="INVENTARIO ORECOM", version="2.0.0")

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
