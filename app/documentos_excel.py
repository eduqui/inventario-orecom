from pathlib import Path
from datetime import datetime
import base64
import io
import re
import subprocess
import urllib.request
import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.utils.units import pixels_to_EMU
from fastapi import APIRouter, HTTPException
from fastapi.responses import FileResponse
from pydantic import BaseModel
from typing import List, Optional
from sqlalchemy.orm import Session

from app.core import SessionLocal, Bien, BaseMatriz

router = APIRouter()

SALIDAS_DIR = Path("static/documentos_generados")
SALIDAS_DIR.mkdir(parents=True, exist_ok=True)

ESCUDO_URLS = [
    "https://upload.wikimedia.org/wikipedia/commons/thumb/3/3c/Escudo_del_Ministerio_P%C3%BAblico_del_Per%C3%BA.svg/240px-Escudo_del_Ministerio_P%C3%BAblico_del_Per%C3%BA.svg.png",
    "https://upload.wikimedia.org/wikipedia/commons/thumb/8/88/Escudo_de_armas_del_Per%C3%BA.svg/240px-Escudo_de_armas_del_Per%C3%BA.svg.png",
]

_PNG_BASE64_RESPALDO = (
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=="
)


def _asegurar_escudo_cuadrado() -> Optional[Path]:
    candidatos = [
        Path("static/escudo_mp.png"),
        Path("static/escudo.png"),
        Path("plantillas/escudo_mp.png"),
    ]
    for c in candidatos:
        if c.exists() and c.stat().st_size > 100:
            return c

    destino = Path("static/escudo_mp.png")
    destino.parent.mkdir(parents=True, exist_ok=True)

    for url in ESCUDO_URLS:
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=6) as resp:
                data = resp.read()
                if data and len(data) > 500:
                    try:
                        from PIL import Image
                        im = Image.open(io.BytesIO(data)).convert("RGBA")
                        lado = max(im.width, im.height)
                        cuadrado = Image.new("RGBA", (lado, lado), (255, 255, 255, 0))
                        cuadrado.paste(im, ((lado - im.width) // 2, (lado - im.height) // 2), im)
                        cuadrado.resize((128, 128), Image.Resampling.LANCZOS).save(destino, format="PNG")
                    except Exception:
                        destino.write_bytes(data)
                    if destino.exists() and destino.stat().st_size > 100:
                        return destino
        except Exception:
            continue

    try:
        from PIL import Image, ImageDraw
        lado = 128
        img = Image.new("RGBA", (lado, lado), (255, 255, 255, 255))
        draw = ImageDraw.Draw(img)
        draw.rounded_rectangle([12, 10, 116, 118], radius=18, fill=(13, 59, 102, 255), outline=(184, 134, 11, 255), width=4)
        draw.line([(64, 22), (64, 106)], fill=(255, 255, 255, 255), width=3)
        draw.line([(24, 62), (104, 62)], fill=(255, 255, 255, 255), width=3)
        img.save(destino, format="PNG")
        return destino
    except Exception:
        destino.write_bytes(base64.b64decode(_PNG_BASE64_RESPALDO))
        return destino


def _insertar_escudo_en_hoja(ws):
    ruta_escudo = _asegurar_escudo_cuadrado()
    if not ruta_escudo or not ruta_escudo.exists():
        return
    try:
        ws._images = []
        img = XLImage(str(ruta_escudo))
        lado_px = 72
        img.width = lado_px
        img.height = lado_px

        col_a_px = (ws.column_dimensions["A"].width or 4) * 7.5
        col_b_px = (ws.column_dimensions["B"].width or 23) * 7.5
        ancho_bloque_px = col_a_px + col_b_px

        alto_bloque_pt = sum((ws.row_dimensions[r].height or 16) for r in range(1, 7))
        alto_bloque_px = alto_bloque_pt * (96.0 / 72.0)

        off_x = max(2, int((ancho_bloque_px - lado_px) / 2))
        off_y = max(2, int((alto_bloque_px - lado_px) / 2))

        marker = AnchorMarker(
            col=0,
            colOff=pixels_to_EMU(off_x),
            row=0,
            rowOff=pixels_to_EMU(off_y),
        )
        size = XDRPositiveSize2D(pixels_to_EMU(lado_px), pixels_to_EMU(lado_px))
        ws.add_image(img, OneCellAnchor(_from=marker, ext=size))
    except Exception:
        try:
            img = XLImage(str(ruta_escudo))
            img.width = 72
            img.height = 72
            ws.add_image(img, "B1")
        except Exception:
            pass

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


def _aplicar_plantilla_limpia(plantilla_path: Path, destino_xlsx: Path, mapa: dict):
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

    for r in range(25, 40):
        ws.row_dimensions[r].hidden = False
        cod_val = str(ws.cell(r, 2).value or "").strip()
        if not cod_val:
            for c in range(2, 9):
                val = ws.cell(r, c).value
                if isinstance(val, str) and val.startswith("="):
                    ws.cell(r, c).value = ""
        else:
            c_cod = ws.cell(r, 2)
            if c_cod.font:
                c_cod.font = openpyxl.styles.Font(
                    name=c_cod.font.name or "Arial",
                    size=8.5 if len(cod_val) > 15 else (c_cod.font.size or 10),
                    bold=c_cod.font.bold,
                    color=c_cod.font.color,
                )
            c_mod = ws.cell(r, 5)
            mod_val = str(c_mod.value or "").strip()
            if mod_val and c_mod.font and len(mod_val) > 10:
                c_mod.font = openpyxl.styles.Font(
                    name=c_mod.font.name or "Arial",
                    size=8.5,
                    bold=c_mod.font.bold,
                    color=c_mod.font.color,
                )

    if "C3" in ws:
        c3 = ws["C3"]
        c3.value = "AUTORIZACI?N PARA EL DESPLAZAMIENTO DE BIENES MUEBLES DE PROPIEDAD DEL\nMINISTERIO P?BLICO"
        c3.alignment = openpyxl.styles.Alignment(horizontal="center", vertical="center", wrap_text=True)
        if c3.font:
            c3.font = openpyxl.styles.Font(
                name=c3.font.name or "Arial",
                size=9,
                bold=True,
                color=c3.font.color,
            )
        for r_h in (3, 4, 5, 6):
            if (ws.row_dimensions[r_h].height or 0) < 16:
                ws.row_dimensions[r_h].height = 16

    if "A14" in ws:
        a14 = ws["A14"]
        a14.alignment = openpyxl.styles.Alignment(horizontal="left", vertical="center", wrap_text=True)
        if a14.font:
            a14.font = openpyxl.styles.Font(
                name=a14.font.name or "Arial",
                size=8.5,
                bold=a14.font.bold,
                color=a14.font.color,
            )
        if (ws.row_dimensions[14].height or 0) < 24:
            ws.row_dimensions[14].height = 24

    if ws.max_row >= 58 and "Orden de Salida" in ws.title:
        ws.print_area = "A1:H58"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True

    _insertar_escudo_en_hoja(ws)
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

    _aplicar_plantilla_limpia(plantilla, destino_xlsx, mapa)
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

    _aplicar_plantilla_limpia(plantilla, destino_xlsx, mapa)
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
