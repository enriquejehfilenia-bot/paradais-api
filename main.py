"""
PARADAIS DDB · API Backend
FastAPI + JWT Auth (dos roles) + Supabase (persistencia)
Sin Google OAuth. Sin credenciales en código.
"""
import io
import os
import json
import time
import base64
import hashlib
import logging
import secrets
from datetime import datetime, timedelta
from typing import Optional

from fastapi import FastAPI, Request, HTTPException, Depends, UploadFile, File
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse
from fastapi.security import HTTPBearer, HTTPAuthorizationCredentials
from jose import JWTError, jwt
from pydantic import BaseModel
from supabase import create_client, Client
import uvicorn
from dotenv import load_dotenv

from parser import parsear_excel, parsear_proyeccion, generar_excel_descarga

load_dotenv()

# ── Configuración ─────────────────────────────────────────────────────────────
SECRET_KEY         = os.getenv("SECRET_KEY") or secrets.token_hex(32)
USER_PWD_HASH      = os.getenv("USER_PASSWORD_HASH", "")
ADMIN_PWD_HASH     = os.getenv("ADMIN_PASSWORD_HASH", "")
SUPABASE_URL       = os.getenv("SUPABASE_URL", "")
SUPABASE_KEY       = os.getenv("SUPABASE_SERVICE_KEY", "")
PORT               = int(os.getenv("PORT", 8000))
ALGORITHM          = "HS256"
TOKEN_EXPIRE_HOURS = 8
MAX_FILE_MB        = 50
MAGIC_PK           = b"PK\x03\x04"

_CORS_ORIGINS = [
    o.strip() for o in os.getenv("CORS_ALLOWED_ORIGINS", "").split(",") if o.strip()
]
if not _CORS_ORIGINS:
    _CORS_ORIGINS = ["http://localhost:3000"]

# Rate limiting en memoria
_rate: dict[str, list[float]] = {}
_RATE_WINDOW = 300   # 5 minutos
_RATE_MAX    = 10    # intentos máximos

logging.basicConfig(level=logging.INFO,
                    format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)

# ── Supabase ──────────────────────────────────────────────────────────────────
sb: Optional[Client] = None
if SUPABASE_URL and SUPABASE_KEY:
    try:
        sb = create_client(SUPABASE_URL, SUPABASE_KEY)
        logger.info("Supabase conectado")
    except Exception as e:
        logger.warning(f"Supabase no disponible: {e}")

# ── FastAPI ───────────────────────────────────────────────────────────────────
app = FastAPI(
    docs_url=None,
    redoc_url=None,
    openapi_url=None,   # Deshabilitar docs en producción
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=_CORS_ORIGINS,
    allow_credentials=True,
    allow_methods=["GET", "POST"],
    allow_headers=["Content-Type", "Authorization"],
)


@app.middleware("http")
async def security_headers_middleware(request: Request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"]  = "nosniff"
    response.headers["X-Frame-Options"]         = "DENY"
    response.headers["X-XSS-Protection"]        = "1; mode=block"
    response.headers["Referrer-Policy"]         = "strict-origin-when-cross-origin"
    response.headers["Permissions-Policy"]      = "geolocation=(), camera=(), microphone=()"
    response.headers["Cache-Control"]           = "no-store"
    return response


# ── Auth helpers ──────────────────────────────────────────────────────────────
_bearer = HTTPBearer()


def _sha256(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def _rate_ok(ip: str) -> bool:
    now  = time.time()
    hits = [t for t in _rate.get(ip, []) if now - t < _RATE_WINDOW]
    _rate[ip] = hits
    return len(hits) < _RATE_MAX


def _rate_add(ip: str):
    _rate.setdefault(ip, []).append(time.time())


def _make_token(role: str) -> str:
    exp = datetime.utcnow() + timedelta(hours=TOKEN_EXPIRE_HOURS)
    return jwt.encode({"sub": role, "exp": exp}, SECRET_KEY, algorithm=ALGORITHM)


def _get_role(creds: HTTPAuthorizationCredentials = Depends(_bearer)) -> str:
    try:
        payload = jwt.decode(creds.credentials, SECRET_KEY, algorithms=[ALGORITHM])
        return payload["sub"]
    except JWTError:
        raise HTTPException(401, "Token inválido o expirado")


def _require_admin(role: str = Depends(_get_role)):
    if role != "admin":
        raise HTTPException(403, "Acceso denegado — se requiere rol admin")
    return role


# ── Modelos ───────────────────────────────────────────────────────────────────
class LoginRequest(BaseModel):
    password: str


# ── Endpoints ─────────────────────────────────────────────────────────────────
@app.get("/health")
def health():
    return {"status": "ok", "supabase": sb is not None}


@app.post("/auth/login")
async def login(body: LoginRequest, request: Request):
    ip = request.client.host if request.client else "unknown"
    if not _rate_ok(ip):
        raise HTTPException(429, "Demasiados intentos. Espera 5 minutos.")
    _rate_add(ip)

    if not USER_PWD_HASH and not ADMIN_PWD_HASH:
        raise HTTPException(503, "Autenticación no configurada en el servidor")

    h = _sha256(body.password)

    if ADMIN_PWD_HASH and h == ADMIN_PWD_HASH:
        logger.info(f"Login admin desde {ip}")
        return {"token": _make_token("admin"), "role": "admin"}

    if USER_PWD_HASH and h == USER_PWD_HASH:
        logger.info(f"Login usuario desde {ip}")
        return {"token": _make_token("user"), "role": "user"}

    logger.warning(f"Intento de login fallido desde {ip}")
    raise HTTPException(401, "Contraseña incorrecta")


@app.post("/admin/upload")
async def upload_excel(
    file: UploadFile = File(...),
    role: str = Depends(_require_admin),
):
    # Validar extensión
    fname = file.filename or ""
    if not fname.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(400, "Formato inválido. Solo .xlsx o .xlsm")

    content = await file.read()

    # Validar tamaño
    if len(content) / (1024 * 1024) > MAX_FILE_MB:
        raise HTTPException(400, f"Archivo supera el límite de {MAX_FILE_MB} MB")

    # Validar magic bytes OOXML/ZIP
    if content[:4] != MAGIC_PK:
        raise HTTPException(400, "Firma del archivo inválida")

    # Parsear
    try:
        df = parsear_excel(content)
    except Exception:
        raise HTTPException(422, "Error al procesar el archivo Excel")

    if df is None or df.empty:
        raise HTTPException(422, "No se encontraron datos válidos en el archivo")

    try:
        proyecciones  = parsear_proyeccion(content)
        excel_out     = generar_excel_descarga(df, content)
        excel_b64     = base64.b64encode(excel_out).decode()
        records_json  = df.to_json(orient="records", date_format="iso", force_ascii=False)
        proj_json     = json.dumps(proyecciones, ensure_ascii=False)
        filename      = fname.rsplit(".", 1)[0]
    except Exception as e:
        logger.error(f"Error generando salida: {e}")
        raise HTTPException(500, "Error interno al procesar los datos")

    if not sb:
        raise HTTPException(503, "Almacenamiento no configurado (Supabase)")

    payload = {
        "id":           1,
        "records":      records_json,
        "projections":  proj_json,
        "excel_b64":    excel_b64,
        "filename":     filename,
        "row_count":    len(df),
        "updated_at":   datetime.utcnow().isoformat(),
    }

    try:
        sb.table("dashboard_data").upsert(payload).execute()
    except Exception as e:
        logger.error(f"Error guardando en Supabase: {e}")
        raise HTTPException(500, "Error al guardar los datos")

    logger.info(f"Admin subió archivo: {filename} ({len(df):,} registros)")
    return {"message": f"{len(df):,} registros procesados y disponibles para todos los usuarios",
            "row_count": len(df), "filename": filename}


@app.get("/api/data")
async def get_data(role: str = Depends(_get_role)):
    if not sb:
        raise HTTPException(503, "Almacenamiento no configurado")

    try:
        result = sb.table("dashboard_data") \
                   .select("records,projections,filename,row_count,updated_at") \
                   .eq("id", 1).execute()
    except Exception as e:
        logger.error(f"Error leyendo Supabase: {e}")
        raise HTTPException(500, "Error al obtener los datos")

    if not result.data:
        return {"data": None, "message": "El administrador aún no ha cargado datos"}

    row = result.data[0]
    return {
        "data":        json.loads(row["records"]),
        "projections": json.loads(row.get("projections", "{}")),
        "filename":    row.get("filename", ""),
        "row_count":   row.get("row_count", 0),
        "updated_at":  row.get("updated_at", ""),
    }


@app.get("/api/download")
async def download_excel(role: str = Depends(_get_role)):
    if not sb:
        raise HTTPException(503, "Almacenamiento no configurado")

    try:
        result = sb.table("dashboard_data") \
                   .select("excel_b64,filename") \
                   .eq("id", 1).execute()
    except Exception as e:
        logger.error(f"Error leyendo Supabase para descarga: {e}")
        raise HTTPException(500, "Error al obtener el archivo")

    if not result.data or not result.data[0].get("excel_b64"):
        raise HTTPException(404, "No hay archivo disponible aún")

    row      = result.data[0]
    content  = base64.b64decode(row["excel_b64"])
    filename = f"DATA_LIMPIA_{row.get('filename', 'export')}.xlsx"

    return StreamingResponse(
        io.BytesIO(content),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=\"{filename}\""},
    )


if __name__ == "__main__":
    uvicorn.run("main:app", host="0.0.0.0", port=PORT, reload=False)
