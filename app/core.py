import os
from datetime import datetime, timedelta, timezone
from dotenv import load_dotenv
from fastapi import Depends, HTTPException, status
from fastapi.security import OAuth2PasswordBearer
from jose import JWTError, jwt
from passlib.context import CryptContext
from sqlalchemy import Column, Integer, String, Text, Boolean, DateTime, ForeignKey, JSON, create_engine
from sqlalchemy.orm import Session, sessionmaker, declarative_base
from sqlalchemy.sql import func

load_dotenv()

DATABASE_URL = os.getenv("DATABASE_URL", "")
SECRET_KEY = os.getenv("SECRET_KEY", "orecom-secret-key-2026")
ALGORITHM = "HS256"
ACCESS_TOKEN_EXPIRE_MINUTES = 480

SUPABASE_URL = os.getenv("SUPABASE_URL", "")
SUPABASE_KEY = os.getenv("SUPABASE_KEY", "")
SUPABASE_BUCKET = os.getenv("SUPABASE_BUCKET", "orecom-archivos")

engine = create_engine(DATABASE_URL, pool_pre_ping=True, pool_size=5, max_overflow=10)
SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)
Base = declarative_base()

def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

class Usuario(Base):
    __tablename__ = "usuarios"
    id = Column(Integer, primary_key=True, index=True)
    email = Column(String(150), unique=True, index=True, nullable=False)
    password_hash = Column(Text, nullable=False)
    rol = Column(String(20), default="USUARIO", nullable=False)
    nombre = Column(String(150), nullable=False)
    activo = Column(Boolean, default=True, nullable=False)
    creado_en = Column(DateTime, server_default=func.now())

class Catalogo(Base):
    __tablename__ = "catalogos"
    id = Column(Integer, primary_key=True)
    tipo = Column(String(30), nullable=False)
    valor = Column(String(150), nullable=False)

class Personal(Base):
    __tablename__ = "personal"
    dni = Column(String(15), primary_key=True)
    nombre = Column(String(200), nullable=False)

class BaseMatriz(Base):
    __tablename__ = "base_matriz"
    codigo = Column(String(50), primary_key=True)
    codigo_barras = Column(String(20), index=True)
    usuario = Column(String(200))
    ubicacion = Column(String(250))
    nombre = Column(Text, nullable=False)
    serie = Column(String(100))
    unidad = Column(String(100), default="UNIDAD")
    grupo = Column(String(100), default="GENERAL")
    modelo = Column(String(100))

class Bien(Base):
    __tablename__ = "bienes"
    id = Column(Integer, primary_key=True, index=True)
    codigo = Column(String(50), unique=True, index=True, nullable=False)
    codigo_barras = Column(String(20), unique=True, index=True)
    nombre = Column(Text, nullable=False)
    serie = Column(String(100), nullable=False)
    unidad = Column(String(100), default="UNIDAD")
    grupo = Column(String(100), default="GENERAL")
    modelo = Column(String(100))
    foto_url = Column(Text)
    propietario = Column(String(150))
    estado = Column(String(20), default="ACTIVO", nullable=False)
    codigos_inventario = Column(JSON, default=list)
    fecha_creacion = Column(DateTime, server_default=func.now())

class MovimientoBien(Base):
    __tablename__ = "movimientos_bienes"
    id = Column(Integer, primary_key=True, index=True)
    codigo_bien = Column(String(50), ForeignKey("bienes.codigo", onupdate="CASCADE"), nullable=False, index=True)
    fecha = Column(DateTime, server_default=func.now())
    tipo = Column(String(20), nullable=False)
    cantidad = Column(Integer, default=1)
    usuario = Column(String(150))
    serie = Column(String(100))
    observaciones = Column(Text)
    documento_url = Column(Text)
    nombre_bien = Column(Text)

class DocumentoGenerado(Base):
    __tablename__ = "documentos_generados"
    id = Column(Integer, primary_key=True, index=True)
    fecha = Column(DateTime, server_default=func.now())
    tipo_documento = Column(String(30), nullable=False)
    numero_documento = Column(String(50), nullable=False)
    codigos_patrimoniales = Column(Text)
    descripcion = Column(Text)
    word_url = Column(Text)
    pdf_url = Column(Text)
    usuario = Column(String(150))

class Material(Base):
    __tablename__ = "materiales"
    id = Column(String(20), primary_key=True)
    descripcion = Column(Text, nullable=False)
    marca = Column(String(100))
    modelo = Column(String(100))
    unidad = Column(String(50), default="UNIDAD")
    stock = Column(Integer, default=0, nullable=False)
    estado = Column(String(20), default="ACTIVO")
    fecha = Column(DateTime, server_default=func.now())
    documento = Column(String(150))
    adjuntos = Column(JSON, default=list)
    usuario = Column(String(150))
    foto_url = Column(Text)

class MovimientoMaterial(Base):
    __tablename__ = "movimientos_materiales"
    id = Column(String(20), primary_key=True)
    id_material = Column(String(20), ForeignKey("materiales.id", ondelete="CASCADE"), nullable=False)
    descripcion = Column(Text)
    tipo = Column(String(20), nullable=False)
    cantidad = Column(Integer, nullable=False)
    stock_antes = Column(Integer, nullable=False)
    stock_despues = Column(Integer, nullable=False)
    fecha = Column(DateTime, server_default=func.now())
    documento = Column(String(150))
    observaciones = Column(Text)
    usuario = Column(String(150))

class Auditoria(Base):
    __tablename__ = "auditoria"
    id = Column(Integer, primary_key=True, index=True)
    fecha = Column(DateTime, server_default=func.now())
    usuario = Column(String(150))
    modulo = Column(String(50))
    accion = Column(String(50))
    codigo = Column(String(100))
    detalle = Column(Text)

pwd_context = CryptContext(schemes=["bcrypt"], deprecated="auto")
oauth2_scheme = OAuth2PasswordBearer(tokenUrl="/api/auth/login")

def verificar_password(plain_password: str, hashed_password: str) -> bool:
    return pwd_context.verify(plain_password, hashed_password)

def crear_access_token(data: dict) -> str:
    to_encode = data.copy()
    expire = datetime.now(timezone.utc) + timedelta(minutes=ACCESS_TOKEN_EXPIRE_MINUTES)
    to_encode.update({"exp": expire})
    return jwt.encode(to_encode, SECRET_KEY, algorithm=ALGORITHM)

def obtener_usuario_actual(token: str = Depends(oauth2_scheme), db: Session = Depends(get_db)) -> Usuario:
    exc = HTTPException(
        status_code=status.HTTP_401_UNAUTHORIZED,
        detail="Sesión expirada o inválida",
        headers={"WWW-Authenticate": "Bearer"},
    )
    try:
        payload = jwt.decode(token, SECRET_KEY, algorithms=[ALGORITHM])
        email = payload.get("sub")
        if not email:
            raise exc
    except JWTError:
        raise exc

    user = db.query(Usuario).filter(Usuario.email == email.lower()).first()
    if not user or not user.activo:
        raise exc
    return user

def puede_ver_todo(user: Usuario) -> bool:
    return user.rol in ("ADMIN", "INVITADO")

def registrar_auditoria(db: Session, usuario: str, modulo: str, accion: str, codigo: str = "", detalle: str = ""):
    db.add(Auditoria(
        usuario=usuario or "sistema",
        modulo=modulo,
        accion=accion,
        codigo=codigo,
        detalle=detalle
    ))
    db.commit()

def asegurar_columnas_base_matriz():
    try:
        from sqlalchemy import text
        with engine.begin() as conn:
            conn.execute(text("ALTER TABLE base_matriz ADD COLUMN IF NOT EXISTS usuario VARCHAR(200)"))
            conn.execute(text("ALTER TABLE base_matriz ADD COLUMN IF NOT EXISTS ubicacion VARCHAR(250)"))
    except Exception as e:
        print("Aviso migracion base_matriz:", e)

asegurar_columnas_base_matriz()
