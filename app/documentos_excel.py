from pathlib import Path
from datetime import datetime
import re
import subprocess
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from fastapi import APIRouter, HTTPException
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
        Path("static/logo_mp.png"),
        Path("plantillas/escudo_mp.png"),
        Path("plantillas/escudo_mp.jpg"),
        Path("plantillas/escudo.png"),
        Path("plantillas/logo_mp.png"),
    ]
    for c in candidatos:
        if c.exists():
            return c
    return None


def _resolver_codigo_y_barras(item: BienDocItem, db: Optional[Session] = None) -> str:
    raw_cod = (item.codigo or "").strip().upper()
    raw_bar = (item.codigoBarras or item.codigo_barras or "").strip()

    cod = raw_cod
    bar = raw_bar

    if " - " in cod and not bar:
        partes = [p.strip() for p in cod.split(" - ", 1)]
        cod = partes[0]
        bar = partes[1] if len(partes) > 1 else ""

    if cod and not bar and db is not None:
        try:
            b = db.query(Bien).filter((Bien.codigo == cod) | (Bien.codigo_barras == cod)).first()
            if b:
                if (b.codigo or "").strip().upper() == cod and (b.codigo_barras or "").strip():
                    bar = (b.codigo_barras or "").strip()
                elif (b.codigo_barras or "").strip().upper() == cod and (b.codigo or "").strip():
                    bar = cod
                    cod = (b.codigo or "").strip().upper()
            if not bar:
                m = db.query(BaseMatriz).filter((BaseMatriz.codigo == cod) | (BaseMatriz.codigo_barras == cod)).first()
                if m:
                    if (m.codigo or "").strip().upper() == cod and (m.codigo_barras or "").strip():
                        bar = (m.codigo_barras or "").strip()
                    elif (m.codigo_barras or "").strip().upper() == cod and (m.codigo or "").strip():
                        bar = cod
                        cod = (m.codigo or "").strip().upper()
        except Exception:
            pass

    bar = re.sub(r"\.0$", "", bar).strip()
    if cod and bar and bar.upper() != cod:
        return f"{cod} - {bar}"
    return cod or bar


def _aplicar_plantilla_limpia(plantilla_path: Path, destino_xlsx: Path, mapa: dict, cantidad_bienes: int):
    wb = openpyxl.load_workbook(plantilla_path)
    ws = wb.worksheets[0]

    for row in ws.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and "{{" in cell.value:
                texto = cell.value
                for k, v in mapa.items():
                    if k in texto:
                        texto = texto.replace(k, str(v or ""))
                texto = re.sub(r"\{\{[^}]+\}\}", "", texto)
                cell.value = texto

    # Ajustar ancho de columna B para que quepa "952281170631 - 288248" sin partirse
    if (ws.column_dimensions["B"].width or 0) < 28:
        ws.column_dimensions["B"].width = 28

    # Limpiar formulas VLOOKUP sobrantes en filas sin bien y ocultar filas vacias de la tabla
    max_bienes_visibles = max(1, cantidad_bienes)
    for idx_fila in range(max_bienes_visibles + 1, 16):
        r = 24 + idx_fila  # fila 25 es item 1, fila 26 es item 2, etc.
        if r <= ws.max_row:
            for c in range(1, 9):
                val = ws.cell(r, c).value
                if isinstance(val, str) and val.startswith("="):
                    ws.cell(r, c).value = ""
            ws.row_dimensions[r].hidden = True

    escudo = _buscar_escudo_path()
    if escudo and len(getattr(ws, "_images", [])) == 0:
        try:
            img = XLImage(str(escudo))
            img.width = 70
            img.height = 70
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
    cod0 = _resolver_codigo_y_barras(b0, db)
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
        cod_i = _resolver_codigo_y_barras(b, db)
        tiene = bool(cod_i or (b.descripcion or "").strip() or (b.serie or "").strip())
        mapa[f"{{{{codigo{idx}}}}}"] = cod_i if tiene else ""
        mapa[f"{{{{descripcion{idx}}}}}"] = (b.descripcion or "") if tiene else ""
        mapa[f"{{{{unidad{idx}}}}}"] = (b.unidad or "") if tiene else ""
        mapa[f"{{{{modelo{idx}}}}}"] = (b.modelo or "") if tiene else ""
        mapa[f"{{{{serie{idx}}}}}"] = (b.serie or "") if tiene else ""
        mapa[f"{{{{color{idx}}}}}"] = (b.color or "") if tiene else ""
        mapa[f"{{{{estado{idx}}}}}"] = (b.estado or "") if tiene else ""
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

    _aplicar_plantilla_limpia(plantilla, destino_xlsx, mapa, len(datos.bienes))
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

    _aplicar_plantilla_limpia(plantilla, destino_xlsx, mapa, len(datos.bienes))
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
