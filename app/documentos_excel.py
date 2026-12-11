from pathlib import Path
from datetime import datetime
import re
import subprocess
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from fastapi import APIRouter, Depends, HTTPException
from fastapi.responses import FileResponse
from pydantic import BaseModel
from typing import List, Optional
from sqlalchemy.orm import Session

from app.core import SessionLocal, Bien, BaseMatriz

router = APIRouter()

SALIDAS_DIR = Path("static/documentos_generados")
SALIDAS_DIR.mkdir(parents=True, exist_ok=True)


class BienDocItem(BaseModel):
    codigo: Optional[str] = ""
    codigoBarras: Optional[str] = ""
    codigo_barras: Optional[str] = ""
    descripcion: Optional[str] = ""
    unidad: Optional[str] = ""
    modelo: Optional[str] = ""
    serie: Optional[str] = ""
    color: Optional[str] = ""
    estado: Optional[str] = ""


class OrdenSalidaRequest(BaseModel):
    fecha: Optional[str] = ""
    bienes: List[BienDocItem] = []
    entrega: str
    recibe: Optional[str] = ""
    dni: Optional[str] = ""
    area: str
    motivo: str
    observaciones: Optional[str] = ""
    usuario: Optional[str] = ""


class TransferenciaRequest(BaseModel):
    correlativo: str
    dia: Optional[str] = ""
    mes: Optional[str] = ""
    destinatario: str
    oficina: str
    referencia: Optional[str] = ""
    observaciones: Optional[str] = ""
    bienes: List[BienDocItem] = []
    usuario: Optional[str] = ""


def _buscar_escudo_path() -> Optional[Path]:
    candidatos = [
        Path("static/escudo_mp.png"),
        Path("static/escudo_mp.jpg"),
        Path("static/escudo.png"),
        Path("plantillas/escudo_mp.png"),
        Path("plantillas/escudo_mp.jpg"),
        Path("plantillas/escudo.png"),
    ]
    for c in candidatos:
        if c.exists():
            return c
    return None


def _formatear_codigo_combinado(item: BienDocItem, db: Optional[Session] = None) -> str:
    cod = (item.codigo or "").strip().upper()
    bar = (item.codigoBarras or item.codigo_barras or "").strip()

    if not bar and cod and db is not None:
        try:
            b = db.query(Bien).filter(Bien.codigo == cod).first()
            if b and (b.codigo_barras or "").strip():
                bar = (b.codigo_barras or "").strip()
            else:
                m = db.query(BaseMatriz).filter(BaseMatriz.codigo == cod).first()
                if m and (m.codigo_barras or "").strip():
                    bar = (m.codigo_barras or "").strip()
        except Exception:
            pass

    bar = re.sub(r"\.0$", "", bar).strip()
    if cod and bar and bar.upper() != cod:
        return f"{cod} - {bar}"
    return cod or bar


def _reemplazar_marcadores_xlsx(plantilla_path: Path, destino_xlsx: Path, mapa: dict):
    wb = openpyxl.load_workbook(plantilla_path)
    ws = wb.worksheets[0]

    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str):
                texto = cell.value
                if "{{" in texto:
                    for k, v in mapa.items():
                        if k in texto:
                            texto = texto.replace(k, str(v or ""))
                    texto = re.sub(r"\{\{[^}]+\}\}", "", texto)
                    cell.value = texto

                # Evitar que titulos o etiquetas largas queden recortadas en Excel
                if len(texto.strip()) >= 18 or "RESPONSABLE" in texto.upper() or "DESPLAZAMIENTO" in texto.upper():
                    al = cell.alignment
                    cell.alignment = openpyxl.styles.Alignment(
                        horizontal=al.horizontal if al else "left",
                        vertical=al.vertical if al else "center",
                        wrap_text=True,
                        shrink_to_fit=False,
                    )
                    r_idx = cell.row
                    alto_actual = ws.row_dimensions[r_idx].height or 20
                    if alto_actual < 28:
                        ws.row_dimensions[r_idx].height = 28

    escudo = _buscar_escudo_path()
    if escudo and len(getattr(ws, "_images", [])) == 0:
        try:
            img = XLImage(str(escudo))
            img.width = 68
            img.height = 68
            ws.add_image(img, "A1")
        except Exception:
            pass

    wb.save(destino_xlsx)


def _convertir_xlsx_a_pdf(xlsx_path: Path) -> Optional[Path]:
    pdf_path = xlsx_path.with_suffix(".pdf")
    try:
        subprocess.run(
            ["libreoffice", "--headless", "--convert-to", "pdf", "--outdir", str(xlsx_path.parent), str(xlsx_path)],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            timeout=25,
        )
        if pdf_path.exists():
            return pdf_path
    except Exception:
        pass
    return None


def _construir_mapa_bienes(bienes: List[BienDocItem], db: Optional[Session] = None) -> dict:
    b0 = bienes[0] if bienes else BienDocItem()
    cod0 = _formatear_codigo_combinado(b0, db)
    mapa = {
        "{{codigo}}": cod0,
        "{{descripcion}}": b0.descripcion or "",
        "{{unidad}}": b0.unidad or "",
        "{{modelo}}": b0.modelo or "",
        "{{serie}}": b0.serie or "",
        "{{color}}": b0.color or "",
        "{{estado}}": b0.estado or "",
        "{{unidad_condicional}}": "Und." if cod0 else "",
    }
    for idx in range(2, 16):
        b = bienes[idx - 1] if len(bienes) >= idx else BienDocItem()
        cod_i = _formatear_codigo_combinado(b, db)
        mapa[f"{{{{codigo{idx}}}}}"] = cod_i
        mapa[f"{{{{descripcion{idx}}}}}"] = b.descripcion or ""
        mapa[f"{{{{unidad{idx}}}}}"] = b.unidad or ""
        mapa[f"{{{{modelo{idx}}}}}"] = b.modelo or ""
        mapa[f"{{{{serie{idx}}}}}"] = b.serie or ""
        mapa[f"{{{{color{idx}}}}}"] = b.color or ""
        mapa[f"{{{{estado{idx}}}}}"] = b.estado or ""
        mapa[f"{{{{unidad_condicional{idx}}}}}"] = "Und." if cod_i else ""
    return mapa


@router.get("/api/documentos/descargar/{nombre_archivo}")
def descargar_documento_generado(nombre_archivo: str):
    seguro = Path(nombre_archivo).name
    ruta = SALIDAS_DIR / seguro
    if not ruta.exists():
        raise HTTPException(status_code=404, detail="Archivo no encontrado")
    return FileResponse(ruta, filename=seguro)


@router.post("/api/documentos/orden-salida")
def api_generar_orden_salida(datos: OrdenSalidaRequest):
    plantilla = Path("plantillas/orden_salida.xlsx")
    if not plantilla.exists():
        return {"ok": False, "mensaje": "Falta el archivo plantillas/orden_salida.xlsx en el servidor."}

    ahora = datetime.now()
    numero = "OS-" + ahora.strftime("%Y%m%d-%H%M%S")
    area_limpia = re.sub(r'[\\/:*?"<>|]', "", datos.area or "SIN_AREA").strip() or "SIN_AREA"
    nombre_base = f"OS-{ahora.strftime('%Y%m%d')}-{area_limpia}_{ahora.strftime('%H%M%S')}"
    destino_xlsx = SALIDAS_DIR / f"{nombre_base}.xlsx"

    dni_val = datos.recibe or datos.dni or ""
    mapa = {
        "{{numero}}": numero,
        "{{fecha}}": datos.fecha or ahora.strftime("%d/%m/%Y"),
        "{{entrega}}": datos.entrega or "",
        "{{dni}}": dni_val,
        "{{recibe}}": dni_val,
        "{{motivo}}": datos.motivo or "",
        "{{observaciones}}": datos.observaciones or "",
        "{{area}}": datos.area or "",
    }
    db = SessionLocal()
    try:
        mapa.update(_construir_mapa_bienes(datos.bienes, db))
    finally:
        db.close()

    _reemplazar_marcadores_xlsx(plantilla, destino_xlsx, mapa)
    pdf_path = _convertir_xlsx_a_pdf(destino_xlsx)

    excel_url = f"/api/documentos/descargar/{destino_xlsx.name}"
    pdf_url = f"/api/documentos/descargar/{pdf_path.name}" if pdf_path else excel_url

    return {
        "ok": True,
        "numero": numero,
        "wordUrl": excel_url,
        "pdfUrl": pdf_url,
        "tienePdf": bool(pdf_path),
        "mensaje": "Orden de salida generada con la plantilla oficial",
    }


@router.post("/api/documentos/transferencia")
def api_generar_transferencia(datos: TransferenciaRequest):
    plantilla = Path("plantillas/transferencia.xlsx")
    if not plantilla.exists():
        return {"ok": False, "mensaje": "Falta el archivo plantillas/transferencia.xlsx en el servidor."}

    ahora = datetime.now()
    dest_limpio = re.sub(r'[\\/:*?"<>|]', "", datos.destinatario or "SIN_DESTINATARIO").strip() or "SIN_DEST"
    nombre_base = f"TR-{datos.correlativo}-{ahora.strftime('%Y')}-{dest_limpio}_{ahora.strftime('%H%M%S')}"
    destino_xlsx = SALIDAS_DIR / f"{nombre_base}.xlsx"

    mapa = {
        "{{numero}}": datos.correlativo,
        "{{correlativo}}": datos.correlativo,
        "{{dia}}": datos.dia or ahora.strftime("%d"),
        "{{mes}}": datos.mes or ahora.strftime("%m"),
        "{{destinatario}}": datos.destinatario or "",
        "{{oficina}}": datos.oficina or "",
        "{{referencia}}": datos.referencia or "",
        "{{observaciones}}": datos.observaciones or "",
    }
    db = SessionLocal()
    try:
        mapa.update(_construir_mapa_bienes(datos.bienes, db))
    finally:
        db.close()

    _reemplazar_marcadores_xlsx(plantilla, destino_xlsx, mapa)
    pdf_path = _convertir_xlsx_a_pdf(destino_xlsx)

    excel_url = f"/api/documentos/descargar/{destino_xlsx.name}"
    pdf_url = f"/api/documentos/descargar/{pdf_path.name}" if pdf_path else excel_url

    return {
        "ok": True,
        "numero": datos.correlativo,
        "wordUrl": excel_url,
        "pdfUrl": pdf_url,
        "tienePdf": bool(pdf_path),
        "mensaje": "Transferencia generada con la plantilla oficial",
    }
