import base64
import datetime as dt
import io
import json
import math
import os
import re
import struct
from contextlib import asynccontextmanager
from datetime import date, datetime, timedelta, timezone
from typing import Annotated, Any, Dict, List, Literal, Optional
from uuid import UUID, uuid4

import jwt
import openpyxl
from dotenv import load_dotenv
from fastapi import Depends, FastAPI, File, HTTPException, Query, Response, UploadFile, status
from fastapi.middleware.cors import CORSMiddleware
from fastapi.middleware.gzip import GZipMiddleware
from fastapi.security import OAuth2PasswordBearer, OAuth2PasswordRequestForm
from jwt.exceptions import InvalidTokenError
from pwdlib import PasswordHash
from pydantic import BaseModel, Field
from sqlalchemy import (
    Boolean,
    Date,
    DateTime,
    Float,
    ForeignKey,
    Integer,
    String,
    Text,
    UniqueConstraint,
    desc,
    func,
    or_,
    select,
    text,
)
from sqlalchemy.exc import IntegrityError
from sqlalchemy.orm import (
    DeclarativeBase,
    Mapped,
    Session,
    mapped_column,
    relationship,
    sessionmaker,
)

import reports_excel
from database_config import build_database_config, create_app_engine

# ==================================================
# 1. ENVIRONMENT CONFIGURATION
# ==================================================

load_dotenv()

JWT_SECRET = os.getenv("JWT_SECRET", "").strip()
JWT_ALGORITHM = os.getenv("JWT_ALGORITHM", "HS256").strip()
TOKEN_MINUTES = int(os.getenv("ACCESS_TOKEN_MINUTES", "480"))  # 8 hours for operational shifts

if len(JWT_SECRET) < 32:
    raise RuntimeError("JWT_SECRET must be set in the environment and contain at least 32 characters.")
if JWT_ALGORITHM != "HS256":
    raise RuntimeError("JWT_ALGORITHM must be HS256.")
if TOKEN_MINUTES <= 0:
    raise RuntimeError("ACCESS_TOKEN_MINUTES must be greater than zero.")

ADMIN_USERNAME = os.getenv("ADMIN_USERNAME", "admin").strip()
ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD", "").strip()
WARDEN_USERNAME = os.getenv("WARDEN_USERNAME", "warden1").strip()
WARDEN_PASSWORD = os.getenv("WARDEN_PASSWORD", "").strip()
ROOM_WARDEN_USERNAME = os.getenv("ROOM_WARDEN_USERNAME", "room_warden1").strip()
ROOM_WARDEN_PASSWORD = os.getenv("ROOM_WARDEN_PASSWORD", "").strip()

_missing_auth_config = [
    name
    for name, value in (
        ("ADMIN_USERNAME", ADMIN_USERNAME),
        ("ADMIN_PASSWORD", ADMIN_PASSWORD),
        ("WARDEN_USERNAME", WARDEN_USERNAME),
        ("WARDEN_PASSWORD", WARDEN_PASSWORD),
        ("ROOM_WARDEN_USERNAME", ROOM_WARDEN_USERNAME),
        ("ROOM_WARDEN_PASSWORD", ROOM_WARDEN_PASSWORD),
    )
    if not value
]
if _missing_auth_config:
    raise RuntimeError(
        "Missing required seeded account environment variable(s): "
        + ", ".join(_missing_auth_config)
    )

DATABASE_URL, DB_SSLMODE = build_database_config()
engine = create_app_engine(DATABASE_URL, DB_SSLMODE)

SessionLocal = sessionmaker(
    bind=engine,
    autoflush=False,
    expire_on_commit=False,
)

# ==================================================
# 2. DATABASE MODELS
# ==================================================

class Base(DeclarativeBase):
    pass

class Campus(Base):
    __tablename__ = "campuses"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    campus_code: Mapped[str] = mapped_column(String(20), unique=True, nullable=False) # HIT, HICET
    campus_name: Mapped[str] = mapped_column(String(150), nullable=False)

class Hostel(Base):
    __tablename__ = "hostels"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    hostel_code: Mapped[str] = mapped_column(String(20), unique=True, nullable=False) # A, B, C, D, E
    hostel_name: Mapped[str] = mapped_column(String(100), nullable=False)
    is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)

class User(Base):
    __tablename__ = "users"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    username: Mapped[str] = mapped_column(String(50), unique=True, index=True, nullable=False)
    password_hash: Mapped[str] = mapped_column(String(255), nullable=False)
    role: Mapped[str] = mapped_column(String(20), nullable=False) # admin, warden
    hostel_id: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("hostels.id"), nullable=True)
    is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)

class StudentRecord(Base):
    __tablename__ = "students"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    student_uuid: Mapped[str] = mapped_column(String(36), unique=True, index=True, nullable=False)
    student_id: Mapped[Optional[str]] = mapped_column(String(32), unique=True, index=True, nullable=True)
    name: Mapped[str] = mapped_column(String(150), nullable=False)
    roll_number: Mapped[str] = mapped_column(String(50), unique=True, index=True, nullable=False)
    college: Mapped[Optional[str]] = mapped_column(String(150), nullable=True)
    department: Mapped[Optional[str]] = mapped_column(String(100), nullable=True)
    year: Mapped[Optional[int]] = mapped_column(Integer, nullable=True)
    campus_id: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("campuses.id"), nullable=True)
    hostel_id: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("hostels.id"), index=True, nullable=True)
    room_number: Mapped[Optional[str]] = mapped_column(String(50), nullable=True)
    academic_year: Mapped[Optional[str]] = mapped_column(String(20), nullable=True)
    registration_date: Mapped[dt.date] = mapped_column(Date, default=date.today, nullable=False)
    is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)
    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        nullable=False,
    )
    updated_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        onupdate=lambda: datetime.now(timezone.utc),
        nullable=False,
    )

class FaceTemplate(Base):
    __tablename__ = "face_templates"

    __table_args__ = (
        UniqueConstraint(
            "student_uuid",
            "model_version",
            "template_index",
            name="uq_student_model_template_idx",
        ),
    )

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    student_uuid: Mapped[str] = mapped_column(
        String(36),
        ForeignKey("students.student_uuid", ondelete="CASCADE"),
        index=True,
        nullable=False,
    )
    model_name: Mapped[str] = mapped_column(String(50), default="MobileFaceNet", nullable=False)
    model_version: Mapped[str] = mapped_column(String(64), default="1.0", nullable=False)
    template_index: Mapped[int] = mapped_column(Integer, default=0, nullable=False)
    is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)
    embedding: Mapped[str] = mapped_column(Text, nullable=False)  # JSON array of 128 or 192 floats
    embedding_dimension: Mapped[int] = mapped_column(Integer, default=192, nullable=False)
    created_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        nullable=False,
    )
    updated_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        onupdate=lambda: datetime.now(timezone.utc),
        nullable=False,
    )

class MealLogRecord(Base):
    __tablename__ = "meal_logs"

    __table_args__ = (
        UniqueConstraint(
            "student_uuid",
            "date",
            "meal",
            name="uq_meal_student_date_meal",
        ),
    )

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    attendance_uuid: Mapped[Optional[str]] = mapped_column(String(36), unique=True, index=True, nullable=True)
    student_uuid: Mapped[str] = mapped_column(String(36), index=True, nullable=False)
    name: Mapped[str] = mapped_column(String(150), nullable=False)
    roll_number: Mapped[str] = mapped_column(String(50), nullable=False)
    college: Mapped[Optional[str]] = mapped_column(String(150), nullable=True)
    department: Mapped[Optional[str]] = mapped_column(String(100), nullable=True)
    year: Mapped[Optional[int]] = mapped_column(Integer, nullable=True)
    meal: Mapped[str] = mapped_column(String(30), nullable=False) # Breakfast, Lunch, Snacks, Dinner
    date: Mapped[dt.date] = mapped_column(Date, nullable=False)
    timestamp: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        nullable=False,
    )
    verification_method: Mapped[str] = mapped_column(String(50), default="Face Recognition", nullable=False)
    match_score: Mapped[Optional[float]] = mapped_column(Float, nullable=True)
    campus_id: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("campuses.id"), nullable=True)
    hostel_id: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("hostels.id"), nullable=True)
    recorded_by: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
    device_id: Mapped[Optional[str]] = mapped_column(String(50), nullable=True)
    sync_received_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        nullable=False,
    )

class Device(Base):
    __tablename__ = "devices"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    device_uuid: Mapped[str] = mapped_column(String(64), unique=True, index=True, nullable=False)
    device_name: Mapped[str] = mapped_column(String(100), nullable=False)
    assigned_warden: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
    last_sync_at: Mapped[Optional[datetime]] = mapped_column(DateTime(timezone=True), nullable=True)
    is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)

class AuditLog(Base):
    __tablename__ = "audit_logs"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    user_id: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
    action: Mapped[str] = mapped_column(String(100), nullable=False)
    entity_type: Mapped[str] = mapped_column(String(50), nullable=False)
    entity_id: Mapped[Optional[str]] = mapped_column(String(50), nullable=True)
    details: Mapped[Optional[str]] = mapped_column(Text, nullable=True)
    timestamp: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        nullable=False,
    )

class BiometricConfigRecord(Base):
    __tablename__ = "biometric_configs"

    id: Mapped[int] = mapped_column(Integer, primary_key=True)
    verified_threshold: Mapped[float] = mapped_column(Float, default=0.83, nullable=False)
    single_candidate_threshold: Mapped[float] = mapped_column(Float, default=0.87, nullable=False)
    ambiguous_floor: Mapped[float] = mapped_column(Float, default=0.48, nullable=False)
    min_margin: Mapped[float] = mapped_column(Float, default=0.10, nullable=False)
    required_consecutive_frames: Mapped[int] = mapped_column(Integer, default=3, nullable=False)
    min_sharpness_laplacian_var: Mapped[float] = mapped_column(Float, default=18.0, nullable=False)
    min_temporal_mad: Mapped[float] = mapped_column(Float, default=0.70, nullable=False)
    max_glare_fraction: Mapped[float] = mapped_column(Float, default=0.18, nullable=False)
    max_moire_ratio: Mapped[float] = mapped_column(Float, default=1.85, nullable=False)
    calibrated_on_dataset: Mapped[bool] = mapped_column(Boolean, default=False, nullable=False)
    calibration_notes: Mapped[Optional[str]] = mapped_column(Text, nullable=True)
    updated_at: Mapped[datetime] = mapped_column(
        DateTime(timezone=True),
        default=lambda: datetime.now(timezone.utc),
        onupdate=lambda: datetime.now(timezone.utc),
        nullable=False,
    )

# ==================================================
# 3. AUTHENTICATION & SCHEMAS
# ==================================================

password_hasher = PasswordHash.recommended()
oauth2_scheme = OAuth2PasswordBearer(tokenUrl="/auth/login")

Role = Literal["admin", "warden", "room_warden"]
MEALS = ("Breakfast", "Lunch", "Snacks", "Dinner")

class CampusInfo(BaseModel):
    id: int
    campus_code: str
    campus_name: str

class HostelInfo(BaseModel):
    id: int
    hostel_code: str
    hostel_name: str
    is_active: bool

class UserInfo(BaseModel):
    id: int
    username: str
    role: Role
    hostel_id: Optional[int]
    is_active: bool

class TokenResponse(BaseModel):
    access_token: str
    token_type: str = "bearer"
    expires_in: int
    role: str
    username: str
    hostel_id: Optional[int] = None

class StudentCreate(BaseModel):
    student_uuid: str = Field(min_length=1, max_length=36)
    name: str = Field(min_length=1, max_length=150)
    roll_number: str = Field(min_length=1, max_length=50)
    campus_id: int = Field(ge=1)
    hostel_id: int = Field(ge=1)
    room_number: Optional[str] = Field(default=None, max_length=50)
    department: Optional[str] = Field(default=None, max_length=100)
    academic_year: Optional[str] = Field(default="Year 1", max_length=20)
    year: Optional[int] = Field(default=1, ge=1, le=10)

class StudentUpdate(BaseModel):
    name: Optional[str] = Field(default=None, min_length=1, max_length=150)
    roll_number: Optional[str] = Field(default=None, min_length=1, max_length=50)
    campus_id: Optional[int] = Field(default=None, ge=1)
    hostel_id: Optional[int] = Field(default=None, ge=1)
    room_number: Optional[str] = Field(default=None, max_length=50)
    department: Optional[str] = Field(default=None, max_length=100)
    academic_year: Optional[str] = Field(default=None, max_length=20)
    year: Optional[int] = Field(default=None, ge=1, le=10)
    is_active: Optional[bool] = None

class StudentInfo(BaseModel):
    id: int
    student_uuid: str
    student_id: Optional[str] = None
    name: str
    roll_number: str
    campus_id: Optional[int]
    campus_code: Optional[str]
    hostel_id: Optional[int]
    hostel_code: Optional[str]
    room_number: Optional[str] = None
    college: Optional[str]
    department: Optional[str]
    academic_year: Optional[str]
    year: Optional[int]
    registration_date: dt.date
    is_active: bool
    has_face_template: bool = False
    has_arcface_template: bool = False
    has_legacy_template: bool = False
    needs_arcface_reenrollment: bool = False
    created_at: datetime
    updated_at: datetime

class FaceTemplateCreate(BaseModel):
    embedding: List[float] = Field(min_length=128, max_length=192)
    model_name: str = "MobileFaceNet"
    model_version: str = "1.0"
    template_index: int = Field(default=0, ge=0, le=20)

class FaceTemplateBatchCreate(BaseModel):
    templates: List[List[float]] = Field(min_length=1, max_length=10)
    model_name: str = "ArcFace-MobileFaceNet"
    model_version: str = "ArcFace-MobileFaceNet-v1"

class FaceDuplicateCheckRequest(BaseModel):
    templates: List[List[float]] = Field(min_length=1, max_length=10)
    exclude_student_uuid: Optional[str] = Field(default=None, max_length=36)
    threshold: float = Field(default=0.55, ge=0.0, le=1.0)

class FaceTemplateInfo(BaseModel):
    student_uuid: str
    model_name: str
    model_version: str
    template_index: int = 0
    embedding: List[float]
    embedding_dimension: int
    updated_at: datetime

class MealAttendanceCreate(BaseModel):
    attendance_uuid: Optional[str] = Field(default=None, max_length=36)
    student_uuid: str = Field(min_length=1, max_length=36)
    meal: Literal["Breakfast", "Lunch", "Snacks", "Dinner"]
    date: dt.date
    verification_method: Literal["Face Recognition", "Manual"] = "Face Recognition"
    match_score: Optional[float] = Field(default=None, ge=0, le=1)
    device_id: Optional[str] = Field(default=None, max_length=50)

class AttendanceBatchItem(BaseModel):
    attendance_uuid: str
    student_uuid: str
    meal: Literal["Breakfast", "Lunch", "Snacks", "Dinner"]
    date: dt.date
    timestamp: datetime
    verification_method: Literal["Face Recognition", "Manual"] = "Face Recognition"
    match_score: Optional[float] = Field(default=None, ge=0, le=1)
    device_id: Optional[str] = None

class AttendanceBatchSyncRequest(BaseModel):
    records: List[AttendanceBatchItem]

class MealLogInfo(BaseModel):
    id: int
    attendance_uuid: Optional[str]
    student_uuid: str
    name: str
    roll_number: str
    campus_code: Optional[str]
    hostel_code: Optional[str]
    department: Optional[str]
    year: Optional[int]
    meal: str
    date: dt.date
    timestamp: datetime
    verification_method: str
    match_score: Optional[float]

class BiometricConfigUpdate(BaseModel):
    verified_threshold: float = Field(default=0.83, ge=0.40, le=0.95)
    single_candidate_threshold: float = Field(default=0.87, ge=0.40, le=0.95)
    ambiguous_floor: float = Field(default=0.48, ge=0.20, le=0.85)
    min_margin: float = Field(default=0.10, ge=0.0, le=0.50)
    required_consecutive_frames: int = Field(default=3, ge=2, le=8)
    min_sharpness_laplacian_var: float = Field(default=18.0, ge=5.0, le=200.0)
    min_temporal_mad: float = Field(default=0.70, ge=0.1, le=20.0)
    max_glare_fraction: float = Field(default=0.18, ge=0.02, le=0.80)
    max_moire_ratio: float = Field(default=1.85, ge=1.10, le=5.00)
    calibrated_on_dataset: bool = True
    calibration_notes: Optional[str] = Field(default=None, max_length=500)

class BiometricConfigInfo(BiometricConfigUpdate):
    updated_at: datetime

# ==================================================
# 4. DATABASE DEPENDENCY & RBAC
# ==================================================

def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()

DBSession = Annotated[Session, Depends(get_db)]

def create_access_token(user: User) -> str:
    now = datetime.now(timezone.utc)
    payload = {
        "sub": str(user.id),
        "username": user.username,
        "role": user.role,
        "hostel_id": user.hostel_id,
        "iat": now,
        "exp": now + timedelta(minutes=TOKEN_MINUTES),
    }
    return jwt.encode(payload, JWT_SECRET, algorithm=JWT_ALGORITHM)

def get_current_user(token: Annotated[str, Depends(oauth2_scheme)], db: DBSession) -> User:
    credentials_error = HTTPException(
        status_code=status.HTTP_401_UNAUTHORIZED,
        detail="Invalid or expired access token",
        headers={"WWW-Authenticate": "Bearer"},
    )
    try:
        payload = jwt.decode(token, JWT_SECRET, algorithms=[JWT_ALGORITHM], options={"require": ["sub", "exp", "iat"]})
        user_id = int(payload["sub"])
    except (InvalidTokenError, ValueError, KeyError, TypeError):
        raise credentials_error

    user = db.get(User, user_id)
    if user is None or not user.is_active:
        raise credentials_error
    return user

CurrentUser = Annotated[User, Depends(get_current_user)]

def require_roles(*roles: str):
    def role_checker(user: CurrentUser) -> User:
        if user.role not in roles:
            raise HTTPException(
                status_code=status.HTTP_403_FORBIDDEN,
                detail="You do not have permission to access this resource",
            )
        return user
    return role_checker

from room_attendance import init_room_models, router as room_router
room_module = init_room_models(Base, Campus, Hostel, StudentRecord, User, get_db, require_roles)

def log_audit(db: Session, user_id: Optional[int], action: str, entity_type: str, entity_id: Optional[str], details: Optional[str] = None):
    try:
        log = AuditLog(
            user_id=user_id,
            action=action,
            entity_type=entity_type,
            entity_id=entity_id,
            details=details,
        )
        db.add(log)
        db.commit()
    except Exception:
        db.rollback()

# ==================================================
# 5. LIFESPAN & APPLICATION INITIALIZATION
# ==================================================

def ensure_schema_columns():
    global _PGVECTOR_AVAILABLE
    _PGVECTOR_AVAILABLE = False
    Base.metadata.create_all(engine)
    if engine.dialect.name == "postgresql":
        with engine.begin() as conn:
            conn.execute(text("ALTER TABLE students ADD COLUMN IF NOT EXISTS room_number VARCHAR(50);"))
            conn.execute(text("ALTER TABLE students ADD COLUMN IF NOT EXISTS student_id VARCHAR(32);"))
            conn.execute(text("CREATE UNIQUE INDEX IF NOT EXISTS ix_students_student_id ON students(student_id);"))
            conn.execute(text("ALTER TABLE face_templates ADD COLUMN IF NOT EXISTS template_index INTEGER NOT NULL DEFAULT 0;"))
            conn.execute(text("ALTER TABLE face_templates ADD COLUMN IF NOT EXISTS is_active BOOLEAN NOT NULL DEFAULT TRUE;"))
            conn.execute(text("ALTER TABLE face_templates ALTER COLUMN model_version TYPE VARCHAR(64);"))
            conn.execute(text("ALTER TABLE face_templates DROP CONSTRAINT IF EXISTS face_templates_student_uuid_key;"))
            conn.execute(text("DROP INDEX IF EXISTS ix_face_templates_student_uuid;"))
            conn.execute(text("CREATE INDEX IF NOT EXISTS ix_face_templates_student_uuid ON face_templates(student_uuid);"))
            conn.execute(text("CREATE UNIQUE INDEX IF NOT EXISTS uq_student_model_template_idx ON face_templates(student_uuid, model_version, template_index);"))

        # Optional pgvector upgrade for O(log N) duplicate detection across 5,000+ students
        try:
            with engine.begin() as conn:
                conn.execute(text("CREATE EXTENSION IF NOT EXISTS vector;"))
                conn.execute(text("ALTER TABLE face_templates ADD COLUMN IF NOT EXISTS embedding_vec vector(128);"))
                conn.execute(
                    text(
                        "CREATE INDEX IF NOT EXISTS ix_face_templates_vec_hnsw "
                        "ON face_templates USING hnsw (embedding_vec vector_cosine_ops) "
                        "WHERE is_active = TRUE AND embedding_dimension = 128;"
                    )
                )
            with SessionLocal() as db:
                missing_vec_rows = db.scalars(
                    select(FaceTemplate).where(
                        FaceTemplate.embedding_dimension == 128,
                        FaceTemplate.is_active == True,
                    )
                ).all()
                # Populate any row whose vector column is still NULL
                null_ids = set(
                    db.execute(
                        text(
                            "SELECT id FROM face_templates "
                            "WHERE embedding_dimension = 128 AND is_active = TRUE AND embedding_vec IS NULL"
                        )
                    ).scalars().all()
                )
                for tpl in missing_vec_rows:
                    if tpl.id not in null_ids:
                        continue
                    try:
                        parsed = json.loads(tpl.embedding)
                    except Exception:
                        continue
                    if isinstance(parsed, list) and len(parsed) == 128:
                        norm = _normalize_vec([float(v) for v in parsed])
                        if norm is not None:
                            db.execute(
                                text("UPDATE face_templates SET embedding_vec = CAST(:vec AS vector) WHERE id = :id"),
                                {"vec": _pgvector_literal(norm), "id": tpl.id},
                            )
                if null_ids:
                    db.commit()
            _PGVECTOR_AVAILABLE = True
        except Exception:
            _PGVECTOR_AVAILABLE = False

@asynccontextmanager
async def lifespan(app: FastAPI):
    # Ensure tables and additive columns exist without destroying existing data
    ensure_schema_columns()
    with SessionLocal() as db:
        # Campuses
        for code, name in [
            ("HIT", "Hindusthan Institute of Technology"),
            ("HICET", "Hindusthan College of Engineering and Technology")
        ]:
            if not db.scalar(select(Campus).where(Campus.campus_code == code)):
                db.add(Campus(campus_code=code, campus_name=name))

        # Rename legacy A-E hostels in place so existing FKs stay intact, then ensure all 10 common hostels exist
        common_hostels = [
            ("C1", "C1"),
            ("C2", "C2"),
            ("C3", "C3"),
            ("NORMAL", "Normal"),
            ("DELUXE", "Deluxe"),
            ("ULTRA_DELUXE", "Ultra Deluxe"),
            ("DEERAN", "Deeran"),
            ("NAKSATHRA", "Naksathra"),
            ("JANSI", "Jansi"),
            ("OUTSIDE_HOSTEL", "Outside Hostel"),
        ]
        for old_code, (new_code, new_name) in zip(["A", "B", "C", "D", "E"], common_hostels[:5]):
            legacy_h = db.scalar(select(Hostel).where(Hostel.hostel_code == old_code))
            if legacy_h and not db.scalar(select(Hostel).where(Hostel.hostel_code == new_code)):
                legacy_h.hostel_code = new_code
                legacy_h.hostel_name = new_name
                db.flush()

        # Rename combined DEERAN_NAKSATHRA in place to DEERAN so existing FKs stay intact,
        # and NAKSATHRA will be inserted separately below.
        legacy_dn = db.scalar(select(Hostel).where(Hostel.hostel_code == "DEERAN_NAKSATHRA"))
        if legacy_dn and not db.scalar(select(Hostel).where(Hostel.hostel_code == "DEERAN")):
            legacy_dn.hostel_code = "DEERAN"
            legacy_dn.hostel_name = "Deeran"
            db.flush()

        for code, h_name in common_hostels:
            existing_h = db.scalar(select(Hostel).where(Hostel.hostel_code == code))
            if not existing_h:
                db.add(Hostel(hostel_code=code, hostel_name=h_name, is_active=True))
            elif existing_h.hostel_name != h_name:
                existing_h.hostel_name = h_name

        # Initial Admin
        if not db.scalar(select(User).where(User.username == ADMIN_USERNAME)):
            db.add(User(
                username=ADMIN_USERNAME,
                password_hash=password_hasher.hash(ADMIN_PASSWORD),
                role="admin",
                is_active=True
            ))

        # Initial Warden
        hostel_1 = db.scalar(select(Hostel).where(Hostel.hostel_code == "C1")) or db.scalar(select(Hostel).order_by(Hostel.id.asc()))
        h_id = hostel_1.id if hostel_1 else 1
        if not db.scalar(select(User).where(User.username == WARDEN_USERNAME)):
            db.add(User(
                username=WARDEN_USERNAME,
                password_hash=password_hasher.hash(WARDEN_PASSWORD),
                role="warden",
                hostel_id=h_id,
                is_active=True
            ))
        # Initial Room Attendance Warden (independent from Mess warden)
        hostel_c2 = db.scalar(select(Hostel).where(Hostel.hostel_code == "C2"))
        if not db.scalar(select(User).where(User.username == ROOM_WARDEN_USERNAME)):
            db.add(User(
                username=ROOM_WARDEN_USERNAME,
                password_hash=password_hasher.hash(ROOM_WARDEN_PASSWORD),
                role="room_warden",
                hostel_id=hostel_c2.id if hostel_c2 else None,
                is_active=True
            ))
        db.commit()

        # Idempotently configure C2 floors & room allocations without touching Mess data
        room_module["ensure_c2_structure_and_allocations"](db)

        # Backfill permanent student_id (HMS-YYYY-NNNNNN) for any existing students missing one
        missing_id_students = db.scalars(
            select(StudentRecord).where(StudentRecord.student_id.is_(None)).order_by(StudentRecord.id.asc())
        ).all()
        if missing_id_students:
            for st in missing_id_students:
                st.student_id = _generate_next_student_id(db)
                db.flush()
            db.commit()

    yield
    engine.dispose()

app = FastAPI(
    title="SmartAttend - Student Attendance Management API",
    description="Smart Campus Management System - Student Attendance Management Solution",
    version="3.0.0",
    lifespan=lifespan,
)

app.add_middleware(GZipMiddleware, minimum_size=1000)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)
app.include_router(room_router)

_PGVECTOR_AVAILABLE = False


def _pgvector_literal(vec: List[float]) -> str:
    return "[" + ",".join(f"{v:.7f}" for v in vec) + "]"


def _encode_embedding_b64(vec: List[float]) -> str:
    packed = struct.pack(f"<{len(vec)}f", *(float(v) for v in vec))
    return base64.b64encode(packed).decode("ascii")


def _sync_pgvector_for_template(db: Session, template_id: int, vec: List[float]) -> None:
    if not _PGVECTOR_AVAILABLE or len(vec) != 128 or engine.dialect.name != "postgresql":
        return
    try:
        db.execute(
            text("UPDATE face_templates SET embedding_vec = CAST(:vec AS vector) WHERE id = :id"),
            {"vec": _pgvector_literal(vec), "id": template_id},
        )
    except Exception:
        pass

def _generate_next_student_id(db: Session) -> str:
    year = datetime.now().year
    prefix = f"HMS-{year}-"
    existing_ids = db.scalars(
        select(StudentRecord.student_id).where(StudentRecord.student_id.like(f"{prefix}%"))
    ).all()
    max_seq = 0
    for sid in existing_ids:
        if not sid:
            continue
        m = re.search(r"(\d+)$", sid)
        if m:
            val = int(m.group(1))
            if val > max_seq:
                max_seq = val
    return f"{prefix}{max_seq + 1:06d}"

def _normalize_vec(vec: List[float]) -> Optional[List[float]]:
    if not vec:
        return None
    if any((not math.isfinite(v)) for v in vec):
        return None
    norm = math.sqrt(sum(v * v for v in vec))
    if norm <= 1e-8:
        return None
    return [v / norm for v in vec]


def _cosine_similarity(a: List[float], b: List[float]) -> float:
    if len(a) != len(b) or not a:
        return -1.0
    dot = sum(x * y for x, y in zip(a, b))
    na = math.sqrt(sum(x * x for x in a))
    nb = math.sqrt(sum(y * y for y in b))
    if na <= 1e-8 or nb <= 1e-8:
        return -1.0
    return dot / (na * nb)


def _student_template_flags(db: Session) -> tuple[set[str], set[str]]:
    """Returns (arcface_128d_uuids, legacy_192d_uuids) across active face templates."""
    rows = db.execute(
        select(FaceTemplate.student_uuid, FaceTemplate.embedding_dimension).where(
            FaceTemplate.is_active == True
        )
    ).all()
    arcface_uuids: set[str] = set()
    legacy_uuids: set[str] = set()
    for suuid, dim in rows:
        if dim == 128:
            arcface_uuids.add(suuid)
        else:
            legacy_uuids.add(suuid)
    return arcface_uuids, legacy_uuids


# Helper to enrich student info with campus and hostel code
def serialize_student(
    student: StudentRecord,
    db: Session,
    has_template: Optional[bool] = None,
    has_arcface: Optional[bool] = None,
    has_legacy: Optional[bool] = None,
    campus_map: Optional[Dict[int, str]] = None,
    hostel_map: Optional[Dict[int, str]] = None,
) -> StudentInfo:
    campus_code = None
    if student.campus_id:
        if campus_map is not None:
            campus_code = campus_map.get(student.campus_id)
        else:
            c = db.get(Campus, student.campus_id)
            if c:
                campus_code = c.campus_code

    hostel_code = None
    if student.hostel_id:
        if hostel_map is not None:
            hostel_code = hostel_map.get(student.hostel_id)
        else:
            h = db.get(Hostel, student.hostel_id)
            if h:
                hostel_code = h.hostel_code

    if has_arcface is None or has_legacy is None:
        dims = db.scalars(
            select(FaceTemplate.embedding_dimension).where(
                FaceTemplate.student_uuid == student.student_uuid,
                FaceTemplate.is_active == True,
            )
        ).all()
        if has_arcface is None:
            has_arcface = any(d == 128 for d in dims)
        if has_legacy is None:
            has_legacy = any(d != 128 for d in dims)

    if has_template is None:
        has_template = bool(has_arcface)

    return StudentInfo(
        id=student.id,
        student_uuid=student.student_uuid,
        student_id=student.student_id,
        name=student.name,
        roll_number=student.roll_number,
        campus_id=student.campus_id,
        campus_code=campus_code,
        hostel_id=student.hostel_id,
        hostel_code=hostel_code,
        room_number=student.room_number,
        college=student.college or campus_code,
        department=student.department,
        academic_year=student.academic_year,
        year=student.year,
        registration_date=student.registration_date,
        is_active=student.is_active,
        has_face_template=bool(has_template),
        has_arcface_template=bool(has_arcface),
        has_legacy_template=bool(has_legacy),
        needs_arcface_reenrollment=bool(student.is_active and not has_arcface),
        created_at=student.created_at,
        updated_at=student.updated_at,
    )

def serialize_attendance(log: MealLogRecord, db: Session) -> MealLogInfo:
    campus_code = None
    if log.campus_id:
        c = db.get(Campus, log.campus_id)
        if c:
            campus_code = c.campus_code
    hostel_code = None
    if log.hostel_id:
        h = db.get(Hostel, log.hostel_id)
        if h:
            hostel_code = h.hostel_code

    return MealLogInfo(
        id=log.id,
        attendance_uuid=log.attendance_uuid,
        student_uuid=log.student_uuid,
        name=log.name,
        roll_number=log.roll_number,
        campus_code=campus_code,
        hostel_code=hostel_code,
        department=log.department,
        year=log.year,
        meal=log.meal,
        date=log.date,
        timestamp=log.timestamp,
        verification_method=log.verification_method,
        match_score=log.match_score,
    )

# ==================================================
# 6. ROOT & AUTHENTICATION
# ==================================================

def _get_or_create_biometric_config(db: Session) -> BiometricConfigRecord:
    cfg = db.scalar(select(BiometricConfigRecord).order_by(BiometricConfigRecord.id.asc()))
    if cfg is None:
        cfg = BiometricConfigRecord()
        db.add(cfg)
        db.commit()
        db.refresh(cfg)
    elif not cfg.calibrated_on_dataset and cfg.verified_threshold < 0.83:
        cfg.verified_threshold = 0.83
        cfg.single_candidate_threshold = max(cfg.single_candidate_threshold, 0.87)
        db.commit()
        db.refresh(cfg)
    return cfg


def _serialize_biometric_config(cfg: BiometricConfigRecord) -> BiometricConfigInfo:
    return BiometricConfigInfo(
        verified_threshold=cfg.verified_threshold,
        single_candidate_threshold=cfg.single_candidate_threshold,
        ambiguous_floor=cfg.ambiguous_floor,
        min_margin=cfg.min_margin,
        required_consecutive_frames=cfg.required_consecutive_frames,
        min_sharpness_laplacian_var=cfg.min_sharpness_laplacian_var,
        min_temporal_mad=cfg.min_temporal_mad,
        max_glare_fraction=cfg.max_glare_fraction,
        max_moire_ratio=cfg.max_moire_ratio,
        calibrated_on_dataset=cfg.calibrated_on_dataset,
        calibration_notes=cfg.calibration_notes,
        updated_at=cfg.updated_at,
    )


@app.get("/health")
def health_check():
    return {"status": "healthy", "service": "hostel_food_face_backend"}

@app.get("/")
def root():
    return {
        "status": "online",
        "app_name": "SmartAttend",
        "domain": "Smart Campus Management System",
        "solution": "Student Attendance Management System",
        "institutions": ["HIT", "HICET"],
        "shared_hostels": ["C1", "C2", "C3", "Normal", "Deluxe", "Ultra Deluxe", "Deeran", "Naksathra", "Jansi", "Outside Hostel"],
        "docs": "/docs",
    }

@app.post("/auth/login", response_model=TokenResponse)
def login(form: Annotated[OAuth2PasswordRequestForm, Depends()], db: DBSession):
    user = db.scalar(select(User).where(User.username == form.username.strip()))
    if user is None or not password_hasher.verify(form.password, user.password_hash):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Incorrect username or password",
            headers={"WWW-Authenticate": "Bearer"},
        )

    if not user.is_active:
        raise HTTPException(status_code=status.HTTP_403_FORBIDDEN, detail="Account is disabled")

    return TokenResponse(
        access_token=create_access_token(user),
        expires_in=TOKEN_MINUTES * 60,
        role=user.role,
        username=user.username,
        hostel_id=user.hostel_id,
    )

@app.get("/auth/me", response_model=UserInfo)
def who_am_i(user: CurrentUser):
    return UserInfo(
        id=user.id,
        username=user.username,
        role=user.role,
        hostel_id=user.hostel_id,
        is_active=user.is_active,
    )

# ==================================================
# 7. CAMPUS & HOSTEL METADATA
# ==================================================

@app.get("/campuses", response_model=List[CampusInfo])
def list_campuses(db: DBSession):
    return db.scalars(select(Campus).order_by(Campus.id)).all()

@app.get("/hostels", response_model=List[HostelInfo])
def list_hostels(db: DBSession):
    return db.scalars(select(Hostel).where(Hostel.is_active == True).order_by(Hostel.id.asc())).all()

@app.get("/config/biometrics", response_model=BiometricConfigInfo)
def get_biometric_config(
    user: Annotated[User, Depends(require_roles("admin", "warden", "room_warden"))],
    db: DBSession,
):
    return _serialize_biometric_config(_get_or_create_biometric_config(db))

@app.put("/admin/config/biometrics", response_model=BiometricConfigInfo)
def update_biometric_config(
    request: BiometricConfigUpdate,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    if request.ambiguous_floor >= request.verified_threshold:
        raise HTTPException(400, "ambiguous_floor must be strictly lower than verified_threshold")
    cfg = _get_or_create_biometric_config(db)
    cfg.verified_threshold = request.verified_threshold
    cfg.single_candidate_threshold = max(request.single_candidate_threshold, request.verified_threshold)
    cfg.ambiguous_floor = request.ambiguous_floor
    cfg.min_margin = request.min_margin
    cfg.required_consecutive_frames = request.required_consecutive_frames
    cfg.min_sharpness_laplacian_var = request.min_sharpness_laplacian_var
    cfg.min_temporal_mad = request.min_temporal_mad
    cfg.max_glare_fraction = request.max_glare_fraction
    cfg.max_moire_ratio = request.max_moire_ratio
    cfg.calibrated_on_dataset = request.calibrated_on_dataset
    cfg.calibration_notes = request.calibration_notes
    cfg.updated_at = datetime.now(timezone.utc)
    db.commit()
    db.refresh(cfg)
    log_audit(
        db,
        admin.id,
        "UPDATE_BIOMETRIC_CONFIG",
        "BiometricConfig",
        str(cfg.id),
        f"verified={cfg.verified_threshold}, margin={cfg.min_margin}, calibrated={cfg.calibrated_on_dataset}",
    )
    return _serialize_biometric_config(cfg)

# ==================================================
# 8. STUDENT ADMINISTRATION (DESKTOP ADMIN ONLY)
# ==================================================

@app.post("/admin/students", response_model=StudentInfo, status_code=status.HTTP_201_CREATED)
def create_student(
    request: StudentCreate,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    try:
        student_uuid = str(UUID(request.student_uuid))
    except ValueError:
        raise HTTPException(400, "student_uuid must be a valid UUID")

    name = request.name.strip()
    roll_number = request.roll_number.strip()
    if not name or not roll_number:
        raise HTTPException(400, "Name and roll number cannot be blank")

    # Uniqueness check
    if db.scalar(select(StudentRecord).where(
        or_(StudentRecord.student_uuid == student_uuid, StudentRecord.roll_number == roll_number)
    )):
        raise HTTPException(status_code=409, detail="Student UUID or Roll Number already exists")

    campus = db.get(Campus, request.campus_id)
    if not campus:
        raise HTTPException(400, f"Campus ID {request.campus_id} does not exist")

    hostel = db.get(Hostel, request.hostel_id)
    if not hostel:
        raise HTTPException(400, f"Hostel ID {request.hostel_id} does not exist")

    room_number = request.room_number.strip() if request.room_number and request.room_number.strip() else None
    permanent_id = _generate_next_student_id(db)

    student = StudentRecord(
        student_uuid=student_uuid,
        student_id=permanent_id,
        name=name,
        roll_number=roll_number,
        campus_id=request.campus_id,
        hostel_id=request.hostel_id,
        room_number=room_number,
        college=campus.campus_code,
        department=request.department,
        academic_year=request.academic_year or f"Year {request.year or 1}",
        year=request.year or 1,
        registration_date=date.today(),
        is_active=True,
    )
    db.add(student)
    try:
        db.commit()
        db.refresh(student)
    except IntegrityError:
        db.rollback()
        raise HTTPException(409, "Duplicate student record or constraint failure")

    log_audit(db, admin.id, "ENROLL_STUDENT", "Student", student_uuid, f"Enrolled {name} ({roll_number}) in {campus.campus_code}, Hostel {hostel.hostel_code}")
    return serialize_student(student, db, has_template=False, has_arcface=False, has_legacy=False)

@app.get("/admin/students", response_model=List[StudentInfo])
def list_students(
    user: Annotated[User, Depends(require_roles("admin", "warden"))],
    db: DBSession,
    search: Optional[str] = None,
    campus_id: Optional[int] = None,
    hostel_id: Optional[int] = None,
    is_active: Optional[bool] = None,
    skip: int = 0,
    limit: int = 1000,
):
    query = select(StudentRecord)

    # Wardens are scoped to their assigned hostel
    if user.role == "warden":
        if user.hostel_id is None:
            raise HTTPException(403, "Warden has no hostel assignment")
        query = query.where(StudentRecord.hostel_id == user.hostel_id)
    elif hostel_id:
        query = query.where(StudentRecord.hostel_id == hostel_id)

    if campus_id:
        query = query.where(StudentRecord.campus_id == campus_id)

    if is_active is not None:
        query = query.where(StudentRecord.is_active == is_active)

    if search:
        search_filter = f"%{search.strip()}%"
        query = query.where(
            or_(
                StudentRecord.name.ilike(search_filter),
                StudentRecord.roll_number.ilike(search_filter),
                StudentRecord.student_id.ilike(search_filter),
                StudentRecord.department.ilike(search_filter),
                StudentRecord.room_number.ilike(search_filter),
            )
        )

    query = query.order_by(StudentRecord.name).offset(skip).limit(limit)
    students = db.scalars(query).all()
    
    # Preload ArcFace 128-d vs legacy 192-d template maps
    arcface_uuids, legacy_uuids = _student_template_flags(db)
    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    hostel_map = {h.id: h.hostel_code for h in db.scalars(select(Hostel)).all()}
    return [
        serialize_student(
            s,
            db,
            has_template=(s.student_uuid in arcface_uuids),
            has_arcface=(s.student_uuid in arcface_uuids),
            has_legacy=(s.student_uuid in legacy_uuids),
            campus_map=campus_map,
            hostel_map=hostel_map,
        )
        for s in students
    ]

@app.get("/admin/students/reenrollment-needed")
def list_students_needing_arcface_reenrollment(
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    """
    Lists active students who do not yet have an active 128-d ArcFace template
    (either no templates at all, or only legacy 192-d templates preserved intact).
    """
    students = db.scalars(
        select(StudentRecord).where(StudentRecord.is_active == True).order_by(StudentRecord.name.asc())
    ).all()
    arcface_uuids, legacy_uuids = _student_template_flags(db)
    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    hostel_map = {h.id: h.hostel_code for h in db.scalars(select(Hostel)).all()}

    needing = []
    legacy_only_count = 0
    no_template_count = 0

    for s in students:
        has_arc = s.student_uuid in arcface_uuids
        has_leg = s.student_uuid in legacy_uuids
        if has_arc:
            continue
        if has_leg:
            legacy_only_count += 1
            reason = "Legacy 192-d template only — re-enroll with ArcFace 128-d"
        else:
            no_template_count += 1
            reason = "No face template enrolled"
        needing.append({
            "student_uuid": s.student_uuid,
            "student_id": s.student_id,
            "name": s.name,
            "roll_number": s.roll_number,
            "campus_code": campus_map.get(s.campus_id, s.college),
            "hostel_code": hostel_map.get(s.hostel_id),
            "room_number": s.room_number,
            "department": s.department,
            "academic_year": s.academic_year,
            "has_legacy_192d_template": has_leg,
            "has_arcface_template": False,
            "reason": reason,
        })

    return {
        "total_active_students": len(students),
        "arcface_enrolled_count": len(students) - len(needing),
        "legacy_only_count": legacy_only_count,
        "no_template_count": no_template_count,
        "needs_reenrollment_count": len(needing),
        "students_needing_reenrollment": needing,
    }


@app.post("/admin/students/check-face-duplicate")
def check_duplicate_enrolled_face(
    request: FaceDuplicateCheckRequest,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    """
    Compares candidate 128-d ArcFace embeddings against existing active students'
    128-d ArcFace templates and warns if a face closely resembles someone else.
    """
    probe_vecs: List[List[float]] = []
    for raw in request.templates:
        if len(raw) != 128:
            raise HTTPException(400, "Duplicate check requires 128-d ArcFace templates")
        norm = _normalize_vec([float(v) for v in raw])
        if norm is None:
            raise HTTPException(400, "Face embedding contains invalid or zero values")
        probe_vecs.append(norm)

    hostel_map = {h.id: h.hostel_code for h in db.scalars(select(Hostel)).all()}
    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    best_by_student: Dict[str, Dict[str, Any]] = {}

    if _PGVECTOR_AVAILABLE and engine.dialect.name == "postgresql":
        excl = request.exclude_student_uuid or ""
        for probe in probe_vecs:
            vec_lit = _pgvector_literal(probe)
            pg_rows = db.execute(
                text(
                    "SELECT ft.student_uuid, s.student_id, s.name, s.roll_number, "
                    "s.campus_id, s.college, s.hostel_id, s.room_number, "
                    "(1.0 - (ft.embedding_vec <=> CAST(:probe AS vector))) AS similarity "
                    "FROM face_templates ft "
                    "JOIN students s ON s.student_uuid = ft.student_uuid "
                    "WHERE s.is_active = TRUE AND ft.is_active = TRUE "
                    "AND ft.embedding_dimension = 128 AND ft.embedding_vec IS NOT NULL "
                    "AND (:excl = '' OR s.student_uuid <> :excl) "
                    "AND (1.0 - (ft.embedding_vec <=> CAST(:probe AS vector))) >= :thresh "
                    "ORDER BY ft.embedding_vec <=> CAST(:probe AS vector) ASC "
                    "LIMIT 25"
                ),
                {"probe": vec_lit, "excl": excl, "thresh": float(request.threshold)},
            ).mappings().all()
            for r in pg_rows:
                suuid = r["student_uuid"]
                sim = float(r["similarity"])
                prev = best_by_student.get(suuid)
                if prev is None or sim > prev["similarity"]:
                    best_by_student[suuid] = {
                        "student_uuid": suuid,
                        "student_id": r["student_id"],
                        "name": r["name"],
                        "roll_number": r["roll_number"],
                        "campus_code": campus_map.get(r["campus_id"], r["college"]),
                        "hostel_code": hostel_map.get(r["hostel_id"]),
                        "room_number": r["room_number"],
                        "similarity": round(sim, 4),
                    }
        matches = sorted(best_by_student.values(), key=lambda m: m["similarity"], reverse=True)
        return {
            "has_match": len(matches) > 0,
            "threshold": request.threshold,
            "matches": matches[:5],
            "engine": "pgvector",
        }

    rows = db.execute(
        select(FaceTemplate, StudentRecord)
        .join(StudentRecord, StudentRecord.student_uuid == FaceTemplate.student_uuid)
        .where(
            StudentRecord.is_active == True,
            FaceTemplate.is_active == True,
            FaceTemplate.embedding_dimension == 128,
        )
    ).all()

    for tpl, stu in rows:
        if request.exclude_student_uuid and stu.student_uuid == request.exclude_student_uuid:
            continue
        try:
            stored = json.loads(tpl.embedding)
        except Exception:
            continue
        if not isinstance(stored, list) or len(stored) != 128:
            continue
        stored_norm = _normalize_vec([float(v) for v in stored])
        if stored_norm is None:
            continue
        max_sim = max(_cosine_similarity(p, stored_norm) for p in probe_vecs)
        prev = best_by_student.get(stu.student_uuid)
        if prev is None or max_sim > prev["similarity"]:
            best_by_student[stu.student_uuid] = {
                "student_uuid": stu.student_uuid,
                "student_id": stu.student_id,
                "name": stu.name,
                "roll_number": stu.roll_number,
                "campus_code": campus_map.get(stu.campus_id, stu.college),
                "hostel_code": hostel_map.get(stu.hostel_id),
                "room_number": stu.room_number,
                "similarity": round(float(max_sim), 4),
            }

    matches = [m for m in best_by_student.values() if m["similarity"] >= request.threshold]
    matches.sort(key=lambda m: m["similarity"], reverse=True)
    return {
        "has_match": len(matches) > 0,
        "threshold": request.threshold,
        "matches": matches[:5],
    }

@app.get("/admin/students/import-template")
def download_student_import_template(
    admin: Annotated[User, Depends(require_roles("admin"))],
):
    data = reports_excel.generate_student_import_template()
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="student_import_template.xlsx"'},
    )

@app.get("/admin/students/{student_uuid}", response_model=StudentInfo)
def get_student(
    student_uuid: str,
    user: Annotated[User, Depends(require_roles("admin", "warden"))],
    db: DBSession,
):
    student = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == student_uuid))
    if not student:
        raise HTTPException(404, "Student not found")

    if user.role == "warden" and student.hostel_id != user.hostel_id:
        raise HTTPException(403, "Access denied: student not in your assigned hostel")

    return serialize_student(student, db)

@app.put("/admin/students/{student_uuid}", response_model=StudentInfo)
def update_student(
    student_uuid: str,
    request: StudentUpdate,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    student = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == student_uuid))
    if not student:
        raise HTTPException(404, "Student not found")

    if request.name is not None:
        student.name = request.name.strip()
    if request.roll_number is not None:
        student.roll_number = request.roll_number.strip()
    if request.campus_id is not None:
        c = db.get(Campus, request.campus_id)
        if not c:
            raise HTTPException(400, "Invalid campus ID")
        student.campus_id = request.campus_id
        student.college = c.campus_code
    if request.hostel_id is not None:
        h = db.get(Hostel, request.hostel_id)
        if not h:
            raise HTTPException(400, "Invalid hostel ID")
        student.hostel_id = request.hostel_id
    if request.room_number is not None:
        cleaned_room = request.room_number.strip()
        student.room_number = cleaned_room if cleaned_room else None
    if request.department is not None:
        student.department = request.department.strip()
    if request.academic_year is not None:
        student.academic_year = request.academic_year.strip()
    if request.year is not None:
        student.year = request.year
    if request.is_active is not None:
        student.is_active = request.is_active

    student.updated_at = datetime.now(timezone.utc)
    try:
        db.commit()
        db.refresh(student)
    except IntegrityError:
        db.rollback()
        raise HTTPException(409, "Duplicate roll number or constraint violation")

    log_audit(db, admin.id, "UPDATE_STUDENT", "Student", student_uuid, f"Updated profile for {student.name}")
    return serialize_student(student, db)

@app.patch("/admin/students/{student_uuid}/status", response_model=StudentInfo)
def toggle_student_status(
    student_uuid: str,
    is_active: bool,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    student = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == student_uuid))
    if not student:
        raise HTTPException(404, "Student not found")

    student.is_active = is_active
    student.updated_at = datetime.now(timezone.utc)
    db.commit()
    db.refresh(student)

    action = "ACTIVATE_STUDENT" if is_active else "DEACTIVATE_STUDENT"
    log_audit(db, admin.id, action, "Student", student_uuid, f"Status set to {is_active}")
    return serialize_student(student, db)

@app.delete("/admin/students/{student_uuid}")
def delete_student(
    student_uuid: str,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    student = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == student_uuid))
    if not student:
        raise HTTPException(404, "Student not found")

    deleted_name = student.name
    deleted_roll = student.roll_number
    deleted_sid = student.student_id

    # Delete face template if present (cascade also handles this, explicit for clarity)
    tpl = db.scalar(select(FaceTemplate).where(FaceTemplate.student_uuid == student_uuid))
    if tpl:
        db.delete(tpl)

    db.delete(student)
    db.commit()

    log_audit(
        db,
        admin.id,
        "DELETE_STUDENT",
        "Student",
        student_uuid,
        f"Deleted student {deleted_name} ({deleted_roll}, ID: {deleted_sid})",
    )
    return {
        "status": "deleted",
        "student_uuid": student_uuid,
        "student_id": deleted_sid,
        "name": deleted_name,
    }

@app.post("/admin/students/import-excel")
async def import_students_excel(
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
    file: UploadFile = File(...),
):
    filename = (file.filename or "").lower()
    if not (filename.endswith(".xlsx") or filename.endswith(".xlsm")):
        raise HTTPException(400, "Please upload a valid .xlsx Excel file.")

    raw = await file.read()
    if not raw:
        raise HTTPException(400, "Uploaded Excel file is empty.")

    try:
        wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)
    except Exception as e:
        raise HTTPException(400, f"Could not read Excel workbook: {e}")

    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if len(rows) < 2:
        raise HTTPException(400, "Excel sheet must contain a header row and at least one student row.")

    headers = [str(h or "").strip().lower() for h in rows[0]]

    def _find_col(*candidates: str) -> Optional[int]:
        for idx, h in enumerate(headers):
            norm = re.sub(r"[^a-z0-9]", "", h)
            for cand in candidates:
                if norm == cand or cand in norm:
                    return idx
        return None

    col_name = _find_col("name", "studentname", "fullname")
    col_roll = _find_col("rollnumber", "rollno", "roll")
    col_campus = _find_col("campus", "college", "campuscode")
    col_hostel = _find_col("hostel", "hostelcode", "hostelname")
    col_room = _find_col("roomnumber", "roomno", "room")
    col_dept = _find_col("department", "dept", "branch")
    col_year = _find_col("academicyear", "year")

    if col_name is None or col_roll is None:
        raise HTTPException(
            400,
            "Excel must contain 'Name' and 'Roll Number' columns in the first row.",
        )

    campuses = {c.campus_code.upper(): c for c in db.scalars(select(Campus)).all()}
    all_hostels = db.scalars(select(Hostel)).all()
    hostels = {}
    for h in all_hostels:
        hostels[h.hostel_code.upper()] = h
        hostels[h.hostel_name.upper()] = h
        hostels[re.sub(r"[^A-Z0-9]", "", h.hostel_name.upper())] = h
    existing_rolls = set(db.scalars(select(StudentRecord.roll_number)).all())

    # Track sequence for batch student_id generation
    year_now = datetime.now().year
    prefix = f"HMS-{year_now}-"
    existing_sids = db.scalars(
        select(StudentRecord.student_id).where(StudentRecord.student_id.like(f"{prefix}%"))
    ).all()
    seq = 0
    for sid in existing_sids:
        if sid:
            m = re.search(r"(\d+)$", sid)
            if m and int(m.group(1)) > seq:
                seq = int(m.group(1))

    imported_students: List[StudentInfo] = []
    errors: List[Dict[str, Any]] = []

    for row_num, row in enumerate(rows[1:], start=2):
        if not row or all(v is None or str(v).strip() == "" for v in row):
            continue

        def _cell(idx: Optional[int]) -> str:
            if idx is None or idx >= len(row) or row[idx] is None:
                return ""
            return str(row[idx]).strip()

        name = _cell(col_name)
        roll = _cell(col_roll)
        campus_raw = _cell(col_campus).upper() or "HIT"
        hostel_raw = _cell(col_hostel).upper() or "A"
        room = _cell(col_room) or None
        dept = _cell(col_dept) or "CSE"
        year_raw = _cell(col_year) or "Year 1"

        if not name or not roll:
            errors.append({"row": row_num, "error": "Missing Name or Roll Number"})
            continue

        if roll in existing_rolls:
            errors.append({"row": row_num, "roll_number": roll, "error": f"Duplicate roll number '{roll}'"})
            continue

        # Normalize campus ('HIT' / 'HICET')
        campus_obj = campuses.get(campus_raw)
        if not campus_obj:
            if "HICET" in campus_raw:
                campus_obj = campuses.get("HICET")
            elif "HIT" in campus_raw:
                campus_obj = campuses.get("HIT")
        if not campus_obj:
            errors.append({"row": row_num, "roll_number": roll, "error": f"Unknown campus '{campus_raw}' (use HIT or HICET)"})
            continue

        # Normalize hostel (supports C1, C2, C3, Normal, Deluxe, Ultra Deluxe, Deeran, Naksathra, Jansi, Outside Hostel)
        hostel_key = re.sub(r"[^A-Z0-9]", "", hostel_raw)
        hostel_obj = hostels.get(hostel_raw) or hostels.get(hostel_key)
        if not hostel_obj:
            errors.append({"row": row_num, "roll_number": roll, "error": f"Unknown hostel '{hostel_raw}'"})
            continue

        m_year = re.search(r"(\d+)", year_raw)
        year_num = int(m_year.group(1)) if m_year else 1
        year_num = max(1, min(year_num, 10))
        acad_year = f"Year {year_num}" if year_raw.isdigit() else year_raw[:20]

        seq += 1
        perm_id = f"{prefix}{seq:06d}"
        s_uuid = str(uuid4())

        student = StudentRecord(
            student_uuid=s_uuid,
            student_id=perm_id,
            name=name,
            roll_number=roll,
            campus_id=campus_obj.id,
            hostel_id=hostel_obj.id,
            room_number=room,
            college=campus_obj.campus_code,
            department=dept,
            academic_year=acad_year,
            year=year_num,
            registration_date=date.today(),
            is_active=True,
        )
        db.add(student)
        existing_rolls.add(roll)
        imported_students.append((student, campus_obj.campus_code, hostel_obj.hostel_code))

    if imported_students:
        try:
            db.commit()
        except IntegrityError:
            db.rollback()
            raise HTTPException(409, "Excel import failed due to duplicate constraint.")

    serialized = []
    for st, c_code, h_code in imported_students:
        db.refresh(st)
        serialized.append(
            serialize_student(
                st,
                db,
                has_template=False,
                campus_map={st.campus_id: c_code},
                hostel_map={st.hostel_id: h_code},
            ).model_dump(mode="json")
        )

    log_audit(
        db,
        admin.id,
        "IMPORT_STUDENTS_EXCEL",
        "Student",
        None,
        f"Imported {len(serialized)} students from Excel ({len(errors)} skipped)",
    )
    return {
        "imported_count": len(serialized),
        "skipped_count": len(errors),
        "imported_students": serialized,
        "errors": errors,
    }

# ==================================================
# 9. FACE BIOMETRIC TEMPLATES (ADMIN UPLOAD / MOBILE DOWNLOAD)
# ==================================================

@app.post("/admin/students/{student_uuid}/face-template", response_model=FaceTemplateInfo)
def save_face_template(
    student_uuid: str,
    request: FaceTemplateCreate,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    student = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == student_uuid))
    if not student:
        raise HTTPException(404, "Student not found")

    if len(request.embedding) not in (128, 192):
        raise HTTPException(400, "Face embedding must contain 128 (ArcFace) or 192 (legacy) floats")

    normalized_emb = _normalize_vec([float(v) for v in request.embedding])
    if normalized_emb is None:
        raise HTTPException(400, "Face embedding contains invalid or zero-norm values")

    embedding_json = json.dumps(normalized_emb)

    template = db.scalar(
        select(FaceTemplate).where(
            FaceTemplate.student_uuid == student_uuid,
            FaceTemplate.model_version == request.model_version,
            FaceTemplate.template_index == request.template_index,
        )
    )
    now = datetime.now(timezone.utc)
    if template:
        template.embedding = embedding_json
        template.model_name = request.model_name
        template.model_version = request.model_version
        template.template_index = request.template_index
        template.is_active = True
        template.embedding_dimension = len(request.embedding)
        template.updated_at = now
    else:
        template = FaceTemplate(
            student_uuid=student_uuid,
            model_name=request.model_name,
            model_version=request.model_version,
            template_index=request.template_index,
            is_active=True,
            embedding=embedding_json,
            embedding_dimension=len(request.embedding),
            created_at=now,
            updated_at=now,
        )
        db.add(template)

    student.updated_at = now
    db.flush()
    _sync_pgvector_for_template(db, template.id, normalized_emb)
    db.commit()
    db.refresh(template)

    log_audit(
        db,
        admin.id,
        "REGISTER_FACE_TEMPLATE",
        "FaceTemplate",
        student_uuid,
        f"Registered {request.model_version} ({len(request.embedding)}-d, idx={request.template_index}) template",
    )
    return FaceTemplateInfo(
        student_uuid=template.student_uuid,
        model_name=template.model_name,
        model_version=template.model_version,
        template_index=template.template_index,
        embedding=json.loads(template.embedding),
        embedding_dimension=template.embedding_dimension,
        updated_at=template.updated_at,
    )

@app.post("/admin/students/{student_uuid}/face-templates", response_model=List[FaceTemplateInfo])
def save_face_templates_batch(
    student_uuid: str,
    request: FaceTemplateBatchCreate,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    student = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == student_uuid))
    if not student:
        raise HTTPException(404, "Student not found")

    dims = {len(t) for t in request.templates}
    if len(dims) != 1 or next(iter(dims)) not in (128, 192):
        raise HTTPException(400, "All templates in batch must share dimension 128 or 192")

    normalized_templates: List[List[float]] = []
    for raw in request.templates:
        norm = _normalize_vec([float(v) for v in raw])
        if norm is None:
            raise HTTPException(400, "One or more face templates contain invalid or zero-norm values")
        normalized_templates.append(norm)

    dim = next(iter(dims))
    now = datetime.now(timezone.utc)

    # Replace only templates for this model_version so legacy templates are retained separately
    existing = db.scalars(
        select(FaceTemplate).where(
            FaceTemplate.student_uuid == student_uuid,
            FaceTemplate.model_version == request.model_version,
        )
    ).all()
    for row in existing:
        db.delete(row)
    db.flush()

    saved: List[FaceTemplate] = []
    for idx, vec in enumerate(normalized_templates):
        tpl = FaceTemplate(
            student_uuid=student_uuid,
            model_name=request.model_name,
            model_version=request.model_version,
            template_index=idx,
            is_active=True,
            embedding=json.dumps(vec),
            embedding_dimension=dim,
            created_at=now,
            updated_at=now,
        )
        db.add(tpl)
        saved.append(tpl)

    student.updated_at = now
    db.flush()
    for tpl, vec in zip(saved, normalized_templates):
        _sync_pgvector_for_template(db, tpl.id, vec)
    db.commit()
    for tpl in saved:
        db.refresh(tpl)

    log_audit(
        db,
        admin.id,
        "REGISTER_FACE_TEMPLATES_BATCH",
        "FaceTemplate",
        student_uuid,
        f"Registered {len(saved)} {request.model_version} ({dim}-d) templates",
    )
    return [
        FaceTemplateInfo(
            student_uuid=t.student_uuid,
            model_name=t.model_name,
            model_version=t.model_version,
            template_index=t.template_index,
            embedding=json.loads(t.embedding),
            embedding_dimension=t.embedding_dimension,
            updated_at=t.updated_at,
        )
        for t in saved
    ]

@app.get("/admin/students/{student_uuid}/face-template", response_model=FaceTemplateInfo)
def get_student_face_template(
    student_uuid: str,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    templates = db.scalars(
        select(FaceTemplate)
        .where(FaceTemplate.student_uuid == student_uuid, FaceTemplate.is_active == True)
        .order_by(FaceTemplate.updated_at.desc())
    ).all()
    if not templates:
        raise HTTPException(404, "Face template not registered for this student")

    # Prefer ArcFace 128-d template if available
    template = next((t for t in templates if t.embedding_dimension == 128), templates[0])

    return FaceTemplateInfo(
        student_uuid=template.student_uuid,
        model_name=template.model_name,
        model_version=template.model_version,
        template_index=template.template_index,
        embedding=json.loads(template.embedding),
        embedding_dimension=template.embedding_dimension,
        updated_at=template.updated_at,
    )

# ==================================================
# 10. SYNCHRONIZATION ENGINE (FOR ANDROID WARDEN)
# ==================================================

@app.get("/sync/students", response_model=List[StudentInfo])
def sync_students(
    user: Annotated[User, Depends(require_roles("admin", "warden", "room_warden"))],
    db: DBSession,
    since: Optional[datetime] = None,
):
    query = select(StudentRecord)
    if since is not None:
        query = query.where(StudentRecord.updated_at > since)
    else:
        query = query.where(StudentRecord.is_active == True)

    query = query.order_by(StudentRecord.updated_at.asc())
    students = db.scalars(query).all()
    arcface_uuids, legacy_uuids = _student_template_flags(db)
    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    hostel_map = {h.id: h.hostel_code for h in db.scalars(select(Hostel)).all()}
    return [
        serialize_student(
            s,
            db,
            has_template=(s.student_uuid in arcface_uuids),
            has_arcface=(s.student_uuid in arcface_uuids),
            has_legacy=(s.student_uuid in legacy_uuids),
            campus_map=campus_map,
            hostel_map=hostel_map,
        )
        for s in students
    ]

@app.get("/sync/face-templates", response_model=List[FaceTemplateInfo])
def sync_face_templates(
    user: Annotated[User, Depends(require_roles("admin", "warden", "room_warden"))],
    db: DBSession,
    since: Optional[datetime] = None,
    model_version: Optional[str] = None,
):
    query = (
        select(FaceTemplate)
        .join(StudentRecord, StudentRecord.student_uuid == FaceTemplate.student_uuid)
        .where(StudentRecord.is_active == True, FaceTemplate.is_active == True)
    )

    if since is not None:
        query = query.where(FaceTemplate.updated_at > since)
    if model_version is not None:
        query = query.where(FaceTemplate.model_version == model_version)

    templates = db.scalars(query.order_by(FaceTemplate.updated_at.asc())).all()
    return [
        FaceTemplateInfo(
            student_uuid=t.student_uuid,
            model_name=t.model_name,
            model_version=t.model_version,
            template_index=t.template_index,
            embedding=json.loads(t.embedding),
            embedding_dimension=t.embedding_dimension,
            updated_at=t.updated_at,
        )
        for t in templates
    ]

@app.get("/sync/bundle")
def sync_bundle(
    user: Annotated[User, Depends(require_roles("admin", "warden", "room_warden"))],
    db: DBSession,
    since: Optional[datetime] = None,
    offset: int = Query(default=0, ge=0),
    limit: Optional[int] = Query(default=None, ge=1, le=2000),
    compact: bool = Query(default=False),
):
    """
    Single-trip fast sync endpoint returning active (or delta-updated) students,
    face embeddings (ArcFace 128-d multi-templates and legacy 192-d), and
    today's attendance records for SQLite caching & duplicate prevention.
    Supports pagination (`offset` + `limit`) and compact float32 base64
    encoding (`compact=true`) for 5,000+ student rosters.
    """
    student_query = select(StudentRecord)
    if since is not None:
        student_query = student_query.where(StudentRecord.updated_at > since)
    else:
        student_query = student_query.where(StudentRecord.is_active == True)

    total_students = int(
        db.scalar(select(func.count()).select_from(student_query.subquery())) or 0
    )

    paged_student_query = student_query.order_by(StudentRecord.id.asc())
    if offset > 0:
        paged_student_query = paged_student_query.offset(offset)
    if limit is not None:
        paged_student_query = paged_student_query.limit(limit)

    students = db.scalars(paged_student_query).all()
    page_uuids = [s.student_uuid for s in students]

    template_query = (
        select(FaceTemplate)
        .join(StudentRecord, StudentRecord.student_uuid == FaceTemplate.student_uuid)
        .where(StudentRecord.is_active == True, FaceTemplate.is_active == True)
    )
    if limit is not None:
        if since is not None:
            # Delta mode: return templates for paged changed students OR template-only updates on first page
            if offset == 0:
                template_query = template_query.where(
                    or_(
                        FaceTemplate.student_uuid.in_(page_uuids) if page_uuids else False,
                        FaceTemplate.updated_at > since,
                    )
                )
            elif page_uuids:
                template_query = template_query.where(FaceTemplate.student_uuid.in_(page_uuids))
            else:
                template_query = template_query.where(False)
        else:
            if page_uuids:
                template_query = template_query.where(FaceTemplate.student_uuid.in_(page_uuids))
            else:
                template_query = template_query.where(False)
    elif since is not None:
        changed_tpl_uuids = select(FaceTemplate.student_uuid).where(
            FaceTemplate.updated_at > since
        )
        template_query = template_query.where(
            FaceTemplate.student_uuid.in_(changed_tpl_uuids)
        )

    templates = db.scalars(template_query.order_by(FaceTemplate.updated_at.asc())).all()

    if offset == 0:
        today_utc = date.today()
        attendance_query = select(MealLogRecord).where(
            MealLogRecord.date >= today_utc - timedelta(days=1),
            MealLogRecord.date <= today_utc + timedelta(days=1),
        )
        today_logs = db.scalars(attendance_query).all()
    else:
        today_logs = []

    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    hostel_map = {h.id: h.hostel_code for h in db.scalars(select(Hostel)).all()}
    arcface_uuids, legacy_uuids = _student_template_flags(db)
    active_uuids = set(db.scalars(select(StudentRecord.student_uuid).where(StudentRecord.is_active == True)).all())
    bio_cfg = _serialize_biometric_config(_get_or_create_biometric_config(db)).model_dump(mode="json")

    serialized_templates = []
    for t in templates:
        vec = json.loads(t.embedding)
        tpl_item: Dict[str, Any] = {
            "student_uuid": t.student_uuid,
            "model_name": t.model_name,
            "model_version": t.model_version,
            "template_index": t.template_index,
            "embedding_dimension": t.embedding_dimension,
        }
        if compact and isinstance(vec, list) and vec:
            tpl_item["embedding_b64"] = _encode_embedding_b64(vec)
        else:
            tpl_item["embedding"] = vec
        serialized_templates.append(tpl_item)

    next_offset = offset + len(students)
    has_more = (limit is not None) and (next_offset < total_students) and (len(students) > 0)

    return {
        "server_time": datetime.now(timezone.utc).isoformat(),
        "arcface_only_matching": True,
        "reenrollment_needed_count": len(active_uuids - arcface_uuids),
        "total_students": total_students,
        "offset": offset,
        "next_offset": next_offset,
        "has_more": has_more,
        "biometric_config": bio_cfg,
        "students": [
            serialize_student(
                s,
                db,
                has_template=(s.student_uuid in arcface_uuids),
                has_arcface=(s.student_uuid in arcface_uuids),
                has_legacy=(s.student_uuid in legacy_uuids),
                campus_map=campus_map,
                hostel_map=hostel_map,
            ).model_dump(mode="json")
            for s in students
        ],
        "templates": serialized_templates,
        "today_attendance": [
            {
                "attendance_uuid": l.attendance_uuid,
                "student_uuid": l.student_uuid,
                "name": l.name,
                "roll_number": l.roll_number,
                "campus_code": campus_map.get(l.campus_id, l.college),
                "hostel_code": hostel_map.get(l.hostel_id),
                "department": l.department,
                "year": l.year,
                "meal": l.meal,
                "date": l.date.isoformat(),
                "timestamp": l.timestamp.isoformat(),
                "verification_method": l.verification_method,
                "match_score": l.match_score,
            }
            for l in today_logs
        ],
    }

@app.post("/sync/attendance")
def batch_sync_attendance(
    request: AttendanceBatchSyncRequest,
    user: Annotated[User, Depends(require_roles("admin", "warden"))],
    db: DBSession,
):
    """
    Accepts offline-buffered attendance records from mobile device.
    Idempotent: Duplicate records are acknowledged safely without error.
    """
    synced_uuids = []
    ignored_duplicates = []
    errors = []

    for item in request.records:
        # Check if already present by attendance_uuid or student+date+meal
        existing = db.scalar(
            select(MealLogRecord).where(
                or_(
                    MealLogRecord.attendance_uuid == item.attendance_uuid,
                    (MealLogRecord.student_uuid == item.student_uuid) & 
                    (MealLogRecord.date == item.date) & 
                    (MealLogRecord.meal == item.meal)
                )
            )
        )
        if existing:
            ignored_duplicates.append(item.attendance_uuid)
            continue

        student = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == item.student_uuid))
        if not student:
            errors.append({"attendance_uuid": item.attendance_uuid, "error": "Student not found"})
            continue
        if not student.is_active:
            errors.append({"attendance_uuid": item.attendance_uuid, "error": "Student is inactive"})
            continue

        score = None if item.verification_method == "Manual" else item.match_score

        log = MealLogRecord(
            attendance_uuid=item.attendance_uuid,
            student_uuid=student.student_uuid,
            name=student.name,
            roll_number=student.roll_number,
            college=student.college,
            department=student.department,
            year=student.year,
            meal=item.meal,
            date=item.date,
            timestamp=item.timestamp,
            verification_method=item.verification_method,
            match_score=score,
            campus_id=student.campus_id,
            hostel_id=student.hostel_id,
            recorded_by=user.id,
            device_id=item.device_id,
            sync_received_at=datetime.now(timezone.utc),
        )
        db.add(log)
        try:
            db.commit()
            synced_uuids.append(item.attendance_uuid)
        except IntegrityError:
            db.rollback()
            ignored_duplicates.append(item.attendance_uuid)

    return {
        "status": "success",
        "synced_count": len(synced_uuids),
        "synced_uuids": synced_uuids,
        "duplicate_count": len(ignored_duplicates),
        "duplicates": ignored_duplicates,
        "errors": errors,
    }

# ==================================================
# 11. SINGLE MEAL ATTENDANCE (ONLINE)
# ==================================================

@app.post("/attendance", response_model=MealLogInfo, status_code=status.HTTP_201_CREATED)
def record_attendance(
    request: MealAttendanceCreate,
    user: Annotated[User, Depends(require_roles("admin", "warden"))],
    db: DBSession,
):
    student = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == request.student_uuid))
    if not student:
        raise HTTPException(404, "Student not found")
    if not student.is_active:
        raise HTTPException(400, "Student is inactive and cannot record attendance")

    # Check for existing attendance
    existing = db.scalar(
        select(MealLogRecord).where(
            MealLogRecord.student_uuid == student.student_uuid,
            MealLogRecord.date == request.date,
            MealLogRecord.meal == request.meal,
        )
    )
    if existing:
        raise HTTPException(
            status_code=409,
            detail=f"Attendance already marked for this meal ({request.meal}) on {request.date}",
        )

    att_uuid = request.attendance_uuid or str(uuid4())
    score = None if request.verification_method == "Manual" else request.match_score

    log = MealLogRecord(
        attendance_uuid=att_uuid,
        student_uuid=student.student_uuid,
        name=student.name,
        roll_number=student.roll_number,
        college=student.college,
        department=student.department,
        year=student.year,
        meal=request.meal,
        date=request.date,
        timestamp=datetime.now(timezone.utc),
        verification_method=request.verification_method,
        match_score=score,
        campus_id=student.campus_id,
        hostel_id=student.hostel_id,
        recorded_by=user.id,
        device_id=request.device_id,
        sync_received_at=datetime.now(timezone.utc),
    )
    db.add(log)
    try:
        db.commit()
        db.refresh(log)
    except IntegrityError:
        db.rollback()
        raise HTTPException(
            status_code=409,
            detail=f"Attendance already marked for this meal ({request.meal}) on {request.date}",
        )

    return serialize_attendance(log, db)

@app.get("/attendance", response_model=List[MealLogInfo])
def list_attendance(
    user: Annotated[User, Depends(require_roles("admin", "warden"))],
    db: DBSession,
    attendance_date: Optional[date] = None,
    meal: Optional[Literal["Breakfast", "Lunch", "Snacks", "Dinner"]] = None,
    campus_id: Optional[int] = None,
    hostel_id: Optional[int] = None,
    limit: int = 1000,
):
    query = select(MealLogRecord)
    if attendance_date:
        query = query.where(MealLogRecord.date == attendance_date)
    if meal:
        query = query.where(MealLogRecord.meal == meal)
    if user.role == "warden":
        if user.hostel_id is None:
            raise HTTPException(403, "Warden has no hostel assignment")
        query = query.where(MealLogRecord.hostel_id == user.hostel_id)
    elif hostel_id:
        query = query.where(MealLogRecord.hostel_id == hostel_id)

    if campus_id:
        query = query.where(MealLogRecord.campus_id == campus_id)

    query = query.order_by(desc(MealLogRecord.timestamp)).limit(limit)
    return [serialize_attendance(log, db) for log in db.scalars(query).all()]

@app.get("/attendance/student/{student_uuid}", response_model=List[MealLogInfo])
def student_attendance_history(
    student_uuid: str,
    user: Annotated[User, Depends(require_roles("admin", "warden"))],
    db: DBSession,
):
    student = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == student_uuid))
    if not student:
        raise HTTPException(404, "Student not found")

    if user.role == "warden" and student.hostel_id != user.hostel_id:
        raise HTTPException(403, "Access denied")

    logs = db.scalars(
        select(MealLogRecord)
        .where(MealLogRecord.student_uuid == student_uuid)
        .order_by(desc(MealLogRecord.date), desc(MealLogRecord.timestamp))
    ).all()
    return [serialize_attendance(l, db) for l in logs]

# ==================================================
# 12. REPORTS & DASHBOARD ANALYTICS
# ==================================================

@app.get("/admin/summary")
def admin_summary(admin: Annotated[User, Depends(require_roles("admin"))], db: DBSession):
    total_students = db.scalar(select(func.count(StudentRecord.id))) or 0
    hit_students = db.scalar(
        select(func.count(StudentRecord.id))
        .join(Campus, Campus.id == StudentRecord.campus_id)
        .where(Campus.campus_code == "HIT")
    ) or 0
    hicet_students = db.scalar(
        select(func.count(StudentRecord.id))
        .join(Campus, Campus.id == StudentRecord.campus_id)
        .where(Campus.campus_code == "HICET")
    ) or 0

    # Hostel student counts
    hostel_counts = {}
    hostel_breakdown = []
    for h in db.scalars(select(Hostel).order_by(Hostel.id.asc())).all():
        cnt = db.scalar(select(func.count(StudentRecord.id)).where(StudentRecord.hostel_id == h.id)) or 0
        hostel_counts[f"hostel_{h.hostel_code.lower()}_students"] = cnt
        hostel_breakdown.append({
            "hostel_id": h.id,
            "hostel_code": h.hostel_code,
            "hostel_name": h.hostel_name,
            "students": cnt,
        })

    today = date.today()
    today_total = db.scalar(select(func.count(MealLogRecord.id)).where(MealLogRecord.date == today)) or 0

    meal_counts = {}
    for m in MEALS:
        meal_counts[f"today_{m.lower()}_attendance"] = db.scalar(
            select(func.count(MealLogRecord.id)).where(MealLogRecord.date == today, MealLogRecord.meal == m)
        ) or 0

    arcface_uuids, legacy_uuids = _student_template_flags(db)
    active_uuids = set(db.scalars(select(StudentRecord.student_uuid).where(StudentRecord.is_active == True)).all())
    arcface_enrolled = len(active_uuids & arcface_uuids)
    legacy_only = len((active_uuids & legacy_uuids) - arcface_uuids)
    needs_reenrollment = len(active_uuids - arcface_uuids)

    return {
        "status": "success",
        "username": admin.username,
        "role": admin.role,
        "total_students": total_students,
        "arcface_enrolled_students": arcface_enrolled,
        "legacy_only_students": legacy_only,
        "needs_reenrollment_students": needs_reenrollment,
        "hit_students": hit_students,
        "hicet_students": hicet_students,
        "hostel_breakdown": hostel_breakdown,
        **hostel_counts,
        "today_attendance": today_total,
        **meal_counts,
        "pending_sync_count": 0, # Admin central DB is always fully synchronized
    }

@app.get("/warden/summary")
def warden_summary(warden: Annotated[User, Depends(require_roles("warden"))], db: DBSession):
    if warden.hostel_id is None:
        raise HTTPException(403, "Warden has no hostel assignment")

    hostel = db.get(Hostel, warden.hostel_id)
    hostel_code = hostel.hostel_code if hostel else str(warden.hostel_id)

    total_students = db.scalar(
        select(func.count(StudentRecord.id)).where(StudentRecord.hostel_id == warden.hostel_id, StudentRecord.is_active == True)
    ) or 0

    today = date.today()
    today_total = db.scalar(
        select(func.count(MealLogRecord.id)).where(MealLogRecord.hostel_id == warden.hostel_id, MealLogRecord.date == today)
    ) or 0

    meal_breakdown = {}
    for m in MEALS:
        meal_breakdown[m] = db.scalar(
            select(func.count(MealLogRecord.id)).where(
                MealLogRecord.hostel_id == warden.hostel_id,
                MealLogRecord.date == today,
                MealLogRecord.meal == m,
            )
        ) or 0

    return {
        "status": "success",
        "username": warden.username,
        "role": warden.role,
        "hostel_id": warden.hostel_id,
        "hostel_code": hostel_code,
        "assigned_hostel_students": total_students,
        "today_attendance": today_total,
        "today_meal_counts": meal_breakdown,
    }

@app.get("/admin/reports/daily")
def daily_report(
    user: Annotated[User, Depends(require_roles("admin", "warden"))],
    db: DBSession,
    report_date: Optional[date] = None,
):
    target_date = report_date or date.today()
    query = select(MealLogRecord).where(MealLogRecord.date == target_date)
    if user.role == "warden":
        query = query.where(MealLogRecord.hostel_id == user.hostel_id)

    logs = db.scalars(query.order_by(MealLogRecord.timestamp.asc())).all()

    meal_counts = {m: 0 for m in MEALS}
    campus_breakdown = {"HIT": 0, "HICET": 0}
    hostel_breakdown = {c: 0 for c in ["A", "B", "C", "D", "E"]}

    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    hostel_map = {h.id: h.hostel_code for h in db.scalars(select(Hostel)).all()}

    records = []
    for l in logs:
        meal_counts[l.meal] = meal_counts.get(l.meal, 0) + 1
        c_code = campus_map.get(l.campus_id, "HIT")
        campus_breakdown[c_code] = campus_breakdown.get(c_code, 0) + 1
        h_code = hostel_map.get(l.hostel_id, "A")
        hostel_breakdown[h_code] = hostel_breakdown.get(h_code, 0) + 1

        records.append({
            "id": l.id,
            "attendance_uuid": l.attendance_uuid,
            "student_uuid": l.student_uuid,
            "name": l.name,
            "roll_number": l.roll_number,
            "campus_code": c_code,
            "hostel_code": h_code,
            "department": l.department,
            "meal": l.meal,
            "date": l.date.isoformat(),
            "timestamp": l.timestamp.isoformat(),
            "verification_method": l.verification_method,
            "match_score": l.match_score,
        })

    total_registered = db.scalar(select(func.count(StudentRecord.id)).where(StudentRecord.is_active == True)) or 0

    return {
        "date": target_date.isoformat(),
        "total_registered_students": total_registered,
        "total_meals_consumed": len(logs),
        "unique_students_present": len({l.student_uuid for l in logs}),
        "meal_counts": meal_counts,
        "campus_breakdown": campus_breakdown,
        "hostel_breakdown": hostel_breakdown,
        "records": records,
    }

@app.get("/admin/reports/weekly")
def weekly_report(
    user: Annotated[User, Depends(require_roles("admin", "warden"))],
    db: DBSession,
    end_date: Optional[date] = None,
):
    target_end = end_date or date.today()
    target_start = target_end - timedelta(days=6)

    query = select(MealLogRecord).where(MealLogRecord.date >= target_start, MealLogRecord.date <= target_end)
    if user.role == "warden":
        query = query.where(MealLogRecord.hostel_id == user.hostel_id)

    logs = db.scalars(query.order_by(MealLogRecord.date.asc(), MealLogRecord.timestamp.asc())).all()

    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    hostel_map = {h.id: h.hostel_code for h in db.scalars(select(Hostel)).all()}

    meal_counts = {m: 0 for m in MEALS}
    campus_counts = {"HIT": 0, "HICET": 0}
    hostel_counts = {c: 0 for c in ["A", "B", "C", "D", "E"]}

    daily_trend = {}
    current = target_start
    while current <= target_end:
        day_str = current.isoformat()
        daily_trend[day_str] = {
            "date": day_str,
            "day_name": current.strftime("%A"),
            "Breakfast": 0, "Lunch": 0, "Snacks": 0, "Dinner": 0,
            "total": 0,
        }
        current += timedelta(days=1)

    for l in logs:
        meal_counts[l.meal] = meal_counts.get(l.meal, 0) + 1
        c_code = campus_map.get(l.campus_id, "HIT")
        campus_counts[c_code] = campus_counts.get(c_code, 0) + 1
        h_code = hostel_map.get(l.hostel_id, "A")
        hostel_counts[h_code] = hostel_counts.get(h_code, 0) + 1

        d_str = l.date.isoformat()
        if d_str in daily_trend:
            daily_trend[d_str][l.meal] += 1
            daily_trend[d_str]["total"] += 1

    return {
        "start_date": target_start.isoformat(),
        "end_date": target_end.isoformat(),
        "total_weekly_meals": len(logs),
        "unique_students": len({l.student_uuid for l in logs}),
        "meal_counts": meal_counts,
        "campus_comparison": campus_counts,
        "hostel_comparison": hostel_counts,
        "daily_trends": list(daily_trend.values()),
    }

@app.get("/admin/reports/monthly")
def monthly_report(
    user: Annotated[User, Depends(require_roles("admin", "warden"))],
    db: DBSession,
    year: Annotated[int, Query(ge=2000, le=2100)] = 2026,
    month: Annotated[int, Query(ge=1, le=12)] = 11,
):
    start_date = date(year, month, 1)
    if month == 12:
        end_date = date(year + 1, 1, 1) - timedelta(days=1)
    else:
        end_date = date(year, month + 1, 1) - timedelta(days=1)

    query = select(MealLogRecord).where(MealLogRecord.date >= start_date, MealLogRecord.date <= end_date)
    if user.role == "warden":
        query = query.where(MealLogRecord.hostel_id == user.hostel_id)

    logs = db.scalars(query.order_by(MealLogRecord.date.asc())).all()

    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    hostel_map = {h.id: h.hostel_name for h in db.scalars(select(Hostel).order_by(Hostel.id.asc())).all()}

    meal_counts = {m: 0 for m in MEALS}
    campus_counts = {"HIT": 0, "HICET": 0}
    hostel_counts = {name: 0 for name in hostel_map.values()}
    daily_counts = {}

    for l in logs:
        meal_counts[l.meal] = meal_counts.get(l.meal, 0) + 1
        c_code = campus_map.get(l.campus_id, "HIT")
        campus_counts[c_code] = campus_counts.get(c_code, 0) + 1
        h_name = hostel_map.get(l.hostel_id, "C1")
        hostel_counts[h_name] = hostel_counts.get(h_name, 0) + 1
        d_str = l.date.isoformat()
        daily_counts[d_str] = daily_counts.get(d_str, 0) + 1

    return {
        "year": year,
        "month": month,
        "start_date": start_date.isoformat(),
        "end_date": end_date.isoformat(),
        "total_monthly_meals": len(logs),
        "unique_students": len({l.student_uuid for l in logs}),
        "meal_counts": meal_counts,
        "campus_comparison": campus_counts,
        "hostel_comparison": hostel_counts,
        "daily_counts": daily_counts,
    }

@app.get("/admin/reports/campus")
def campus_analytics(admin: Annotated[User, Depends(require_roles("admin"))], db: DBSession):
    """Deep comparison between HIT and HICET consumption."""
    today = date.today()
    first_of_month = date(today.year, today.month, 1)

    hit_id = db.scalar(select(Campus.id).where(Campus.campus_code == "HIT"))
    hicet_id = db.scalar(select(Campus.id).where(Campus.campus_code == "HICET"))

    def get_stats(campus_id: Optional[int]):
        total_students = db.scalar(select(func.count(StudentRecord.id)).where(StudentRecord.campus_id == campus_id)) or 0
        today_meals = db.scalar(select(func.count(MealLogRecord.id)).where(MealLogRecord.campus_id == campus_id, MealLogRecord.date == today)) or 0
        month_meals = db.scalar(select(func.count(MealLogRecord.id)).where(MealLogRecord.campus_id == campus_id, MealLogRecord.date >= first_of_month)) or 0
        all_time = db.scalar(select(func.count(MealLogRecord.id)).where(MealLogRecord.campus_id == campus_id)) or 0
        return {
            "enrolled_students": total_students,
            "today_meals": today_meals,
            "month_meals": month_meals,
            "total_meals": all_time,
        }

    return {
        "status": "success",
        "HIT": get_stats(hit_id),
        "HICET": get_stats(hicet_id),
    }

@app.get("/admin/reports/hostel")
def hostel_analytics(admin: Annotated[User, Depends(require_roles("admin"))], db: DBSession):
    """Comparison across shared hostels."""
    today = date.today()
    first_of_month = date(today.year, today.month, 1)

    hostel_stats = {}
    for h in db.scalars(select(Hostel).order_by(Hostel.id.asc())).all():
        total_students = db.scalar(select(func.count(StudentRecord.id)).where(StudentRecord.hostel_id == h.id)) or 0
        today_meals = db.scalar(select(func.count(MealLogRecord.id)).where(MealLogRecord.hostel_id == h.id, MealLogRecord.date == today)) or 0
        month_meals = db.scalar(select(func.count(MealLogRecord.id)).where(MealLogRecord.hostel_id == h.id, MealLogRecord.date >= first_of_month)) or 0
        all_time = db.scalar(select(func.count(MealLogRecord.id)).where(MealLogRecord.hostel_id == h.id)) or 0

        # Campus distribution inside this hostel
        hit_in_hostel = db.scalar(
            select(func.count(StudentRecord.id))
            .join(Campus, Campus.id == StudentRecord.campus_id)
            .where(StudentRecord.hostel_id == h.id, Campus.campus_code == "HIT")
        ) or 0
        hicet_in_hostel = db.scalar(
            select(func.count(StudentRecord.id))
            .join(Campus, Campus.id == StudentRecord.campus_id)
            .where(StudentRecord.hostel_id == h.id, Campus.campus_code == "HICET")
        ) or 0

        hostel_stats[h.hostel_name] = {
            "hostel_id": h.id,
            "hostel_code": h.hostel_code,
            "hostel_name": h.hostel_name,
            "enrolled_students": total_students,
            "hit_students": hit_in_hostel,
            "hicet_students": hicet_in_hostel,
            "today_meals": today_meals,
            "month_meals": month_meals,
            "total_meals": all_time,
        }

    return hostel_stats

# ==================================================
# 13. EXCEL EXPORTS (ADMIN ONLY)
# ==================================================

def _fetch_students_dict_list(db: Session, campus_code: Optional[str] = None, hostel_code: Optional[str] = None) -> List[Dict[str, Any]]:
    query = select(StudentRecord)
    if campus_code:
        query = query.join(Campus, Campus.id == StudentRecord.campus_id).where(Campus.campus_code == campus_code)
    if hostel_code:
        query = query.join(Hostel, Hostel.id == StudentRecord.hostel_id).where(Hostel.hostel_code == hostel_code)

    students = db.scalars(query.order_by(StudentRecord.name)).all()
    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    hostel_map = {h.id: h.hostel_code for h in db.scalars(select(Hostel)).all()}

    return [
        {
            "student_uuid": s.student_uuid,
            "student_id": s.student_id or "",
            "roll_number": s.roll_number,
            "name": s.name,
            "campus_code": campus_map.get(s.campus_id, s.college or "HIT"),
            "hostel_code": hostel_map.get(s.hostel_id, str(s.hostel_id or "A")),
            "room_number": s.room_number or "",
            "department": s.department or "",
            "academic_year": s.academic_year or f"Year {s.year or 1}",
            "is_active": s.is_active,
            "registration_date": s.registration_date,
        }
        for s in students
    ]

def _fetch_attendance_dict_list(
    db: Session,
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    meal: Optional[str] = None,
    campus_code: Optional[str] = None,
    hostel_code: Optional[str] = None,
) -> List[Dict[str, Any]]:
    query = select(MealLogRecord)
    if start_date:
        query = query.where(MealLogRecord.date >= start_date)
    if end_date:
        query = query.where(MealLogRecord.date <= end_date)
    if meal:
        query = query.where(MealLogRecord.meal == meal)
    if campus_code:
        query = query.join(Campus, Campus.id == MealLogRecord.campus_id).where(Campus.campus_code == campus_code)
    if hostel_code:
        query = query.join(Hostel, Hostel.id == MealLogRecord.hostel_id).where(Hostel.hostel_code == hostel_code)

    logs = db.scalars(query.order_by(MealLogRecord.date.desc(), MealLogRecord.timestamp.desc())).all()
    campus_map = {c.id: c.campus_code for c in db.scalars(select(Campus)).all()}
    hostel_map = {h.id: h.hostel_code for h in db.scalars(select(Hostel)).all()}

    return [
        {
            "id": l.id,
            "date": l.date.isoformat(),
            "meal": l.meal,
            "roll_number": l.roll_number,
            "name": l.name,
            "campus_code": campus_map.get(l.campus_id, "HIT"),
            "hostel_code": hostel_map.get(l.hostel_id, "A"),
            "department": l.department or "",
            "verification_method": l.verification_method,
            "match_score": l.match_score,
            "timestamp": l.timestamp.isoformat(),
        }
        for l in logs
    ]

@app.get("/admin/exports/students")
def export_students_excel(
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
    campus: Optional[str] = None, # HIT or HICET
    hostel: Optional[str] = None, # A, B, C, D, E
):
    records = _fetch_students_dict_list(db, campus_code=campus, hostel_code=hostel)
    title = "Student Database"
    if campus:
        title = f"{campus} Student Database"
    elif hostel:
        title = f"Hostel {hostel} Student Database"

    content = reports_excel.generate_students_workbook(records, title=title)
    filename = f"{title.replace(' ', '_')}_{date.today().isoformat()}.xlsx"

    log_audit(db, admin.id, "EXPORT_EXCEL", "StudentMaster", filename, f"Exported {len(records)} students")
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

@app.get("/admin/exports/attendance")
def export_attendance_excel(
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
    start_date: Optional[date] = None,
    end_date: Optional[date] = None,
    meal: Optional[str] = None,
    campus: Optional[str] = None,
    hostel: Optional[str] = None,
):
    records = _fetch_attendance_dict_list(db, start_date=start_date, end_date=end_date, meal=meal, campus_code=campus, hostel_code=hostel)
    title = f"{meal or 'Meal'} Attendance Report"
    content = reports_excel.generate_attendance_workbook(records, title=title, subtitle=f"Date Range: {start_date or 'All'} to {end_date or 'Present'}")
    filename = f"Attendance_{meal or 'All'}_{date.today().isoformat()}.xlsx"

    log_audit(db, admin.id, "EXPORT_EXCEL", "Attendance", filename, f"Exported {len(records)} attendance logs")
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

@app.get("/admin/exports/daily")
def export_daily_excel(
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
    report_date: Optional[date] = None,
):
    target_date = report_date or date.today()
    records = _fetch_attendance_dict_list(db, start_date=target_date, end_date=target_date)
    content = reports_excel.generate_attendance_workbook(records, title=f"Daily Food Attendance Report - {target_date.isoformat()}")
    filename = f"Daily_Attendance_{target_date.isoformat()}.xlsx"

    log_audit(db, admin.id, "EXPORT_EXCEL", "DailyAttendance", filename)
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

@app.get("/admin/exports/weekly")
def export_weekly_excel(
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
    end_date: Optional[date] = None,
):
    target_end = end_date or date.today()
    target_start = target_end - timedelta(days=6)
    rep = weekly_report(user=admin, db=db, end_date=target_end)

    content = reports_excel.generate_analytics_summary_workbook(
        title="Weekly Food Consumption Report",
        period_label=f"Period: {target_start.isoformat()} to {target_end.isoformat()}",
        meal_counts=rep["meal_counts"],
        campus_counts=rep["campus_comparison"],
        hostel_counts=rep["hostel_comparison"],
        daily_trends=rep["daily_trends"],
    )
    filename = f"Weekly_Food_Report_{target_start.isoformat()}_to_{target_end.isoformat()}.xlsx"

    log_audit(db, admin.id, "EXPORT_EXCEL", "WeeklyReport", filename)
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

@app.get("/admin/exports/monthly")
def export_monthly_excel(
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
    year: Annotated[int, Query(ge=2000, le=2100)] = 2026,
    month: Annotated[int, Query(ge=1, le=12)] = 11,
):
    rep = monthly_report(user=admin, db=db, year=year, month=month)
    content = reports_excel.generate_analytics_summary_workbook(
        title=f"Monthly Food Consumption Report - {year}-{month:02d}",
        period_label=f"Period: {rep['start_date']} to {rep['end_date']}",
        meal_counts=rep["meal_counts"],
        campus_counts=rep["campus_comparison"],
        hostel_counts=rep["hostel_comparison"],
        daily_trends=[],
    )
    filename = f"Monthly_Food_Report_{year}_{month:02d}.xlsx"

    log_audit(db, admin.id, "EXPORT_EXCEL", "MonthlyReport", filename)
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

@app.get("/admin/exports/consolidated")
def export_consolidated_excel(
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    """
    Generates the master multi-worksheet Excel workbook:
    - Student Master
    - HIT Students
    - HICET Students
    - Hostel A - E
    - Attendance Logs
    - Executive Summary
    """
    all_students = _fetch_students_dict_list(db)
    attendance_records = _fetch_attendance_dict_list(db)
    d_summary = daily_report(user=admin, db=db)
    w_summary = weekly_report(user=admin, db=db)
    m_summary = monthly_report(user=admin, db=db, year=date.today().year, month=date.today().month)

    content = reports_excel.generate_consolidated_workbook(
        all_students=all_students,
        attendance_records=attendance_records,
        daily_summary=d_summary,
        weekly_summary=w_summary,
        monthly_summary=m_summary,
    )
    filename = f"Hostel_Food_System_Consolidated_Report_{date.today().isoformat()}.xlsx"

    log_audit(db, admin.id, "EXPORT_EXCEL", "ConsolidatedWorkbook", filename, f"Full workbook with {len(all_students)} students and {len(attendance_records)} logs")
    return Response(
        content=content,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )

# ==================================================
# 14. WARDEN & DEVICE MANAGEMENT (ADMIN ONLY)
# ==================================================

class WardenCreate(BaseModel):
    username: str = Field(min_length=3, max_length=50)
    password: str = Field(min_length=6, max_length=128)
    hostel_id: int = Field(ge=1)

class WardenUpdate(BaseModel):
    password: Optional[str] = Field(default=None, min_length=6, max_length=128)
    hostel_id: Optional[int] = Field(default=None, ge=1)
    is_active: Optional[bool] = None

@app.get("/admin/wardens", response_model=List[UserInfo])
def list_wardens(admin: Annotated[User, Depends(require_roles("admin"))], db: DBSession):
    wardens = db.scalars(select(User).where(User.role == "warden").order_by(User.username)).all()
    return [UserInfo(id=w.id, username=w.username, role=w.role, hostel_id=w.hostel_id, is_active=w.is_active) for w in wardens]

@app.post("/admin/wardens", response_model=UserInfo, status_code=status.HTTP_201_CREATED)
def create_warden(
    request: WardenCreate,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    username = request.username.strip()
    if db.scalar(select(User).where(User.username == username)):
        raise HTTPException(409, f"Username '{username}' already exists")

    hostel = db.get(Hostel, request.hostel_id)
    if not hostel:
        raise HTTPException(400, "Invalid hostel ID")

    new_warden = User(
        username=username,
        password_hash=password_hasher.hash(request.password),
        role="warden",
        hostel_id=request.hostel_id,
        is_active=True,
    )
    db.add(new_warden)
    db.commit()
    db.refresh(new_warden)

    log_audit(db, admin.id, "CREATE_WARDEN", "User", str(new_warden.id), f"Created warden account {username} for Hostel {hostel.hostel_code}")
    return UserInfo(id=new_warden.id, username=new_warden.username, role=new_warden.role, hostel_id=new_warden.hostel_id, is_active=new_warden.is_active)

@app.patch("/admin/wardens/{warden_id}", response_model=UserInfo)
def update_warden(
    warden_id: int,
    request: WardenUpdate,
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
):
    warden = db.get(User, warden_id)
    if not warden or warden.role != "warden":
        raise HTTPException(404, "Warden account not found")

    if request.password is not None:
        warden.password_hash = password_hasher.hash(request.password)
    if request.hostel_id is not None:
        h = db.get(Hostel, request.hostel_id)
        if not h:
            raise HTTPException(400, "Invalid hostel ID")
        warden.hostel_id = request.hostel_id
    if request.is_active is not None:
        warden.is_active = request.is_active

    db.commit()
    db.refresh(warden)

    log_audit(db, admin.id, "UPDATE_WARDEN", "User", str(warden.id), f"Updated warden {warden.username}")
    return UserInfo(id=warden.id, username=warden.username, role=warden.role, hostel_id=warden.hostel_id, is_active=warden.is_active)

@app.get("/admin/devices")
def list_devices(admin: Annotated[User, Depends(require_roles("admin"))], db: DBSession):
    devices = db.scalars(select(Device).order_by(desc(Device.last_sync_at))).all()
    return [
        {
            "id": d.id,
            "device_uuid": d.device_uuid,
            "device_name": d.device_name,
            "assigned_warden": d.assigned_warden,
            "last_sync_at": d.last_sync_at.isoformat() if d.last_sync_at else None,
            "is_active": d.is_active,
        }
        for d in devices
    ]

@app.post("/devices/register")
def register_device(
    device_uuid: str,
    device_name: str,
    user: CurrentUser,
    db: DBSession,
):
    device = db.scalar(select(Device).where(Device.device_uuid == device_uuid))
    now = datetime.now(timezone.utc)
    if device:
        device.last_sync_at = now
        device.device_name = device_name
        if user.role == "warden":
            device.assigned_warden = user.id
    else:
        device = Device(
            device_uuid=device_uuid,
            device_name=device_name,
            assigned_warden=user.id if user.role == "warden" else None,
            last_sync_at=now,
            is_active=True,
        )
        db.add(device)
    db.commit()
    return {"status": "registered", "device_uuid": device_uuid, "timestamp": now.isoformat()}

@app.get("/admin/audit-logs")
def list_audit_logs(
    admin: Annotated[User, Depends(require_roles("admin"))],
    db: DBSession,
    limit: int = 100,
):
    logs = db.scalars(select(AuditLog).order_by(desc(AuditLog.timestamp)).limit(limit)).all()
    return [
        {
            "id": l.id,
            "user_id": l.user_id,
            "action": l.action,
            "entity_type": l.entity_type,
            "entity_id": l.entity_id,
            "details": l.details,
            "timestamp": l.timestamp.isoformat(),
        }
        for l in logs
    ]
