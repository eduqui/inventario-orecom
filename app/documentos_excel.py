from pathlib import Path
from datetime import datetime
import re
import subprocess
import openpyxl
from fastapi import APIRouter, Depends, HTTPException
from fastapi.responses import FileResponse
from pydantic import BaseModel
from typing import List, Optional, Any
from sqlalchemy.orm import Session

router = APIRouter()

SALIDAS_DIR = Path("static/documentos_generados")
SALIDAS_DIR.mkdir(parents=True, exist_ok=True)


class BienDocItem(BaseModel):
    codigo: Optional[str] = ""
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


def _reemplazar_marcadores_xlsx(plantilla_path: Path, destino_xlsx: Path, mapa: dict):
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


def _construir_mapa_bienes(bienes: List[BienDocItem]) -> dict:
    b0 = bienes[0] if bienes else BienDocItem()
    mapa = {
        "{{codigo}}": b0.codigo or "",
        "{{descripcion}}": b0.descripcion or "",
        "{{unidad}}": b0.unidad or "",
        "{{modelo}}": b0.modelo or "",
        "{{serie}}": b0.serie or "",
        "{{color}}": b0.color or "",
        "{{estado}}": b0.estado or "",
        "{{unidad_condicional}}": "Und." if (b0.codigo or "").strip() else "",
    }
    for idx in range(2, 16):
        b = bienes[idx - 1] if len(bienes) >= idx else BienDocItem()
        mapa[f"{{{{codigo{idx}}}}}"] = b.codigo or ""
        mapa[f"{{{{descripcion{idx}}}}}"] = b.descripcion or ""
        mapa[f"{{{{unidad{idx}}}}}"] = b.unidad or ""
        mapa[f"{{{{modelo{idx}}}}}"] = b.modelo or ""
        mapa[f"{{{{serie{idx}}}}}"] = b.serie or ""
        mapa[f"{{{{color{idx}}}}}"] = b.color or ""
        mapa[f"{{{{estado{idx}}}}}"] = b.estado or ""
        mapa[f"{{{{unidad_condicional{idx}}}}}"] = "Und." if (b.codigo or "").strip() else ""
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
    mapa.update(_construir_mapa_bienes(datos.bienes))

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
    mapa.update(_construir_mapa_bienes(datos.bienes))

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
