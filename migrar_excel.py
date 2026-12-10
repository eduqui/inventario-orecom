import os
import sys
from datetime import datetime
import openpyxl
from app.core import (
    SessionLocal, Usuario, Catalogo, Personal, BaseMatriz,
    Bien, MovimientoBien, Material, MovimientoMaterial,
    DocumentoGenerado, pwd_context
)

ARCHIVO_EXCEL = sys.argv[1] if len(sys.argv) > 1 else "datos_orecom.xlsx"


def norm(texto):
    return (
        str(texto or "")
        .strip()
        .lower()
        .replace("á", "a")
        .replace("é", "e")
        .replace("í", "i")
        .replace("ó", "o")
        .replace("ú", "u")
    )


def celda_a_texto(val):
    if val is None:
        return ""
    if isinstance(val, bool):
        return "TRUE" if val else "FALSE"
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return format(val, "f").rstrip("0").rstrip(".")
    s = str(val).strip()
    if s.endswith(".0") and s[:-2].replace("-", "").isdigit():
        return s[:-2]
    return s


def limpiar_codigo(val):
    txt = celda_a_texto(val).upper().strip()
    if txt.endswith(".0") and txt[:-2].isdigit():
        txt = txt[:-2]
    return txt


def limpiar_barras(val):
    txt = celda_a_texto(val).strip()
    digitos = "".join(ch for ch in txt if ch.isdigit())
    if len(digitos) == 7 and digitos.endswith("0"):
        digitos = digitos[:-1]
    return digitos[:7] or None


def parsear_fecha(val):
    if not val:
        return None
    if isinstance(val, datetime):
        return val
    s = str(val).strip()
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y"):
        try:
            return datetime.strptime(s[:19], fmt)
        except ValueError:
            continue
    return None


def buscar_hoja(wb, posibles):
    mapa = {norm(name): name for name in wb.sheetnames}
    for p in posibles:
        if norm(p) in mapa:
            return wb[mapa[norm(p)]]
    for k, real in mapa.items():
        for p in posibles:
            if norm(p) in k:
                return wb[real]
    return None


def leer_filas_dict(ws):
    if not ws:
        return []
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 2:
        return []
    headers = [norm(h) for h in rows[0]]
    resultado = []
    for r in rows[1:]:
        if not r or all(v is None or str(v).strip() == "" for v in r):
            continue
        item = {}
        for idx, h in enumerate(headers):
            if h and idx < len(r):
                item[h] = celda_a_texto(r[idx])
        resultado.append(item)
    return resultado


def col(item, *claves, default=""):
    for c in claves:
        nc = norm(c)
        if nc in item and item[nc] != "":
            return item[nc]
        for k, v in item.items():
            if nc in k and v != "":
                return v
    return default


def main():
    if not os.path.exists(ARCHIVO_EXCEL):
        print(f"❌ No se encontró el archivo '{ARCHIVO_EXCEL}' en {os.getcwd()}")
        return

    print(f"📂 Abriendo '{ARCHIVO_EXCEL}'...")
    wb = openpyxl.load_workbook(ARCHIVO_EXCEL, data_only=True)
    print("📑 Hojas detectadas:", wb.sheetnames)
    db = SessionLocal()

    try:
        # 1. USUARIOS
        ws_usr = buscar_hoja(wb, ["Usuarios", "Users", "Accesos"])
        filas_usr = leer_filas_dict(ws_usr)
        ins_usr = 0
        emails_vistos = {x[0].lower() for x in db.query(Usuario.email).all() if x[0]}
        for f in filas_usr:
            email = col(f, "email", "correo", "usuario", "mail").lower()
            if not email or "@" not in email or email in emails_vistos:
                continue
            emails_vistos.add(email)
            nombre = col(f, "nombre", "nombres", "usuario", default=email.split("@")[0]).upper()
            rol = col(f, "rol", "perfil", "tipo", default="USUARIO").upper()
            if rol not in ("ADMIN", "USUARIO", "INVITADO"):
                rol = "USUARIO"
            clave_plana = col(f, "password", "clave", "contrasena", default="123456")
            db.add(Usuario(
                email=email,
                password_hash=pwd_context.hash(clave_plana),
                rol=rol,
                nombre=nombre,
                activo=True
            ))
            ins_usr += 1
        db.commit()
        print(f"✅ Usuarios migrados: {ins_usr}")

        # 2. PERSONAL
        ws_per = buscar_hoja(wb, ["PERSONAL", "Personal", "Trabajadores", "Responsables"])
        filas_per = leer_filas_dict(ws_per)
        ins_per = 0
        dnis_vistos = {x[0] for x in db.query(Personal.dni).all() if x[0]}
        for f in filas_per:
            dni = "".join(ch for ch in col(f, "dni", "documento", "cedula", "num_doc") if ch.isdigit())
            nombre = col(f, "nombre", "nombres", "apellidos", "personal", "trabajador").upper()
            if not dni or not nombre:
                continue
            if dni in dnis_vistos:
                existe = db.query(Personal).filter(Personal.dni == dni).first()
                if existe:
                    existe.nombre = nombre
            else:
                dnis_vistos.add(dni)
                db.add(Personal(dni=dni, nombre=nombre))
                ins_per += 1
        db.commit()
        print(f"✅ Personal migrado: {ins_per}")

        # 3. UNIDADES Y GRUPOS (deduplicados en BD y en memoria)
        ins_cat = 0
        cat_vistos = {(t.upper(), v.upper()) for t, v in db.query(Catalogo.tipo, Catalogo.valor).all() if t and v}

        ws_uni = buscar_hoja(wb, ["Unidades", "Unidad", "Marcas"])
        for f in leer_filas_dict(ws_uni):
            val = col(f, "unidad", "marca", "nombre", "valor", "descripcion").upper()
            if not val and f:
                val = next(iter(f.values()), "").upper()
            if val and ("UNIDAD", val) not in cat_vistos:
                cat_vistos.add(("UNIDAD", val))
                db.add(Catalogo(tipo="UNIDAD", valor=val))
                ins_cat += 1

        ws_grp = buscar_hoja(wb, ["Grupos", "Grupo", "Ubicaciones", "Areas"])
        for f in leer_filas_dict(ws_grp):
            val = col(f, "grupo", "ubicacion", "area", "nombre", "valor", "descripcion").upper()
            if not val and f:
                val = next(iter(f.values()), "").upper()
            if val and ("GRUPO", val) not in cat_vistos:
                cat_vistos.add(("GRUPO", val))
                db.add(Catalogo(tipo="GRUPO", valor=val))
                ins_cat += 1
        db.commit()
        print(f"✅ Catálogos (Unidades/Grupos) agregados: {ins_cat}")

        # 4. BASE MATRIZ
        ws_bm = buscar_hoja(wb, ["BaseMatriz", "Base Matriz", "Matriz"])
        filas_bm = leer_filas_dict(ws_bm)
        ins_bm = 0
        codigos_bm_vistos = {x[0] for x in db.query(BaseMatriz.codigo).all() if x[0]}
        for f in filas_bm:
            codigo = limpiar_codigo(col(f, "codigo patrimonial", "codigo", "cod_pat", "cod"))
            nombre = col(f, "descripcion", "nombre", "denominacion", "bien").upper()
            if not codigo or not nombre or codigo in codigos_bm_vistos:
                continue
            codigos_bm_vistos.add(codigo)
            db.add(BaseMatriz(
                codigo=codigo,
                codigo_barras=limpiar_barras(col(f, "barras", "cp", "codigo de barras", "cod_barras")),
                nombre=nombre,
                serie=limpiar_codigo(col(f, "serie", "nro_serie")) or None,
                unidad=col(f, "marca", "unidad", default="UNIDAD").upper(),
                grupo=col(f, "ubicacion", "grupo", "area", default="GENERAL").upper(),
                modelo=col(f, "modelo").upper() or None
            ))
            ins_bm += 1
            if ins_bm % 500 == 0:
                db.commit()
        db.commit()
        print(f"✅ BaseMatriz migrada: {ins_bm}")

        # 5. BIENES / PRODUCTOS
        ws_bienes = buscar_hoja(wb, ["Productos", "Bienes", "Inventario", "Stock"])
        filas_bienes = leer_filas_dict(ws_bienes)
        ins_b = 0
        codigos_b_vistos = {x[0] for x in db.query(Bien.codigo).all() if x[0]}
        for f in filas_bienes:
            codigo = limpiar_codigo(col(f, "codigo patrimonial", "codigo", "cod"))
            nombre = col(f, "descripcion", "nombre", "bien").upper()
            if not codigo or not nombre or codigo in codigos_b_vistos:
                continue
            codigos_b_vistos.add(codigo)
            serie = limpiar_codigo(col(f, "serie", "nro_serie", default="S/S")) or "S/S"
            unidad = col(f, "marca", "unidad", default="UNIDAD").upper()
            grupo = col(f, "ubicacion", "grupo", default="GENERAL").upper()
            modelo = col(f, "modelo").upper() or None
            propietario = col(f, "propietario", "usuario", "responsable", default="equintana@mpfn.gob.pe").lower()
            estado = col(f, "estado", default="ACTIVO").upper()
            if estado not in ("ACTIVO", "SALIDA", "TRANSFERIDO", "BAJA"):
                estado = "ACTIVO"
            foto_url = col(f, "foto", "fotourl", "foto_url") or None

            db.add(Bien(
                codigo=codigo,
                codigo_barras=limpiar_barras(col(f, "barras", "cp", "codigo de barras", "cod_barras")),
                nombre=nombre,
                serie=serie,
                unidad=unidad,
                grupo=grupo,
                modelo=modelo,
                foto_url=foto_url,
                propietario=propietario,
                estado=estado,
                codigos_inventario=[codigo]
            ))
            db.add(MovimientoBien(
                codigo_bien=codigo,
                tipo="INGRESO",
                cantidad=1,
                usuario=propietario,
                serie=serie,
                observaciones="Migración desde Google Sheets",
                nombre_bien=nombre
            ))
            ins_b += 1
            if ins_b % 300 == 0:
                db.commit()
        db.commit()
        print(f"✅ Bienes patrimoniales migrados: {ins_b}")

        # 6. MOVIMIENTOS DE BIENES
        ws_movb = buscar_hoja(wb, ["Movimientos", "MovimientosBienes", "Historial"])
        filas_movb = leer_filas_dict(ws_movb)
        ins_movb = 0
        for f in filas_movb:
            cod_bien = limpiar_codigo(col(f, "codigo", "codigo_bien", "cod_bien", "codigo patrimonial"))
            tipo = col(f, "tipo", "movimiento", default="INGRESO").upper()
            if tipo not in ("INGRESO", "SALIDA", "TRANSFERENCIA", "BAJA"):
                tipo = "INGRESO"
            if not cod_bien:
                continue
            fecha_dt = parsear_fecha(col(f, "fecha", "fecha_hora"))
            kwargs = dict(
                codigo_bien=cod_bien,
                tipo=tipo,
                cantidad=1,
                usuario=col(f, "usuario", default="equintana@mpfn.gob.pe").lower(),
                serie=limpiar_codigo(col(f, "serie")) or None,
                observaciones=col(f, "observaciones", "obs", "motivo") or "",
                documento_url=col(f, "documentourl", "documento_url", "documento") or None,
                nombre_bien=col(f, "nombreproducto", "nombre_bien", "bien", "descripcion").upper() or None
            )
            if fecha_dt:
                kwargs["fecha"] = fecha_dt
            db.add(MovimientoBien(**kwargs))
            ins_movb += 1
            if ins_movb % 300 == 0:
                db.commit()
        db.commit()
        print(f"✅ Movimientos de bienes migrados: {ins_movb}")

        # 7. DOCUMENTOS GENERADOS
        ws_docs = buscar_hoja(wb, ["Documentos", "Docs"])
        filas_docs = leer_filas_dict(ws_docs)
        ins_docs = 0
        docs_vistos = {x[0].upper() for x in db.query(DocumentoGenerado.numero_documento).all() if x[0]}
        for f in filas_docs:
            num_doc = col(f, "numero", "numero_documento", "correlativo", "nro").upper()
            if not num_doc or num_doc in docs_vistos:
                continue
            docs_vistos.add(num_doc)
            fecha_dt = parsear_fecha(col(f, "fecha"))
            kwargs = dict(
                tipo_documento=col(f, "tipo", "tipo_documento", default="ORDEN_SALIDA").upper(),
                numero_documento=num_doc,
                codigos_patrimoniales=limpiar_codigo(col(f, "codigos", "codigos_patrimoniales", "codigo")),
                descripcion=col(f, "descripcion", "motivo", "observaciones") or "",
                pdf_url=col(f, "pdfurl", "pdf_url") or None,
                word_url=col(f, "wordurl", "word_url") or None,
                usuario=col(f, "usuario", default="equintana@mpfn.gob.pe").lower()
            )
            if fecha_dt:
                kwargs["fecha"] = fecha_dt
            db.add(DocumentoGenerado(**kwargs))
            ins_docs += 1
        db.commit()
        print(f"✅ Documentos migrados: {ins_docs}")

        # 8. MATERIALES
        ws_mats = buscar_hoja(wb, ["Materiales", "Suministros", "Almacen"])
        filas_mats = leer_filas_dict(ws_mats)
        ins_m = 0
        mats_vistos = {x[0].upper() for x in db.query(Material.id).all() if x[0]}
        seq_m = len(mats_vistos)
        seq_mov = db.query(MovimientoMaterial).count()
        for f in filas_mats:
            desc = col(f, "descripcion", "nombre", "material").upper()
            if not desc:
                continue
            mat_id = limpiar_codigo(col(f, "id"))
            if not mat_id.startswith("MAT-") or mat_id in mats_vistos:
                while True:
                    seq_m += 1
                    candidato = f"MAT-{seq_m:04d}"
                    if candidato not in mats_vistos:
                        mat_id = candidato
                        break
            mats_vistos.add(mat_id)
            try:
                stock = int(float(col(f, "stock", "cantidad", "stock_inicial", default="0")))
            except ValueError:
                stock = 0
            unidad = col(f, "unidad", default="UNIDAD").upper()
            marca = col(f, "marca").upper() or None
            modelo = col(f, "modelo").upper() or None
            doc = col(f, "documento", "doc", "nombredoc") or None
            foto = col(f, "foto", "fotourl", "foto_url") or None
            usr = col(f, "usuario", default="equintana@mpfn.gob.pe").lower()

            db.add(Material(
                id=mat_id,
                descripcion=desc,
                marca=marca,
                modelo=modelo,
                unidad=unidad,
                stock=stock,
                estado="ACTIVO" if stock > 0 else "SIN_STOCK",
                documento=doc,
                adjuntos=[],
                usuario=usr,
                foto_url=foto
            ))
            if stock > 0:
                seq_mov += 1
                db.add(MovimientoMaterial(
                    id=f"MOV-{seq_mov:04d}",
                    id_material=mat_id,
                    descripcion=desc,
                    tipo="INGRESO",
                    cantidad=stock,
                    stock_antes=0,
                    stock_despues=stock,
                    documento=doc or "MIGRACION",
                    observaciones="Stock migrado desde Google Sheets",
                    usuario=usr
                ))
            ins_m += 1
        db.commit()
        print(f"✅ Materiales migrados: {ins_m}")
        print("\n🎉 ¡Migración finalizada con éxito!")

    except Exception as e:
        db.rollback()
        print(f"❌ Error durante la migración: {e}")
    finally:
        db.close()


if __name__ == "__main__":
    main()
