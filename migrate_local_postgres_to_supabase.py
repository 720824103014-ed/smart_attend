"""
Copy all existing student, face template, meal attendance, and room attendance data
from local PostgreSQL (.env DB_HOST/DB_NAME/...) into a remote Supabase PostgreSQL
Session Pooler database cleanly and idempotently (zero deletion on source DB).

Usage:
  1. Set SUPABASE_DATABASE_URL (your Supabase Session Pooler connection string)
     in the environment, OR paste it when prompted.
  2. Run:
     python migrate_local_postgres_to_supabase.py
"""

import getpass
import os
import sys
from typing import Dict
from unittest.mock import patch

from dotenv import load_dotenv
from sqlalchemy import create_engine, select, text
from sqlalchemy.engine import URL, make_url
from sqlalchemy.orm import sessionmaker


def build_local_source_engine():
    load_dotenv()
    host = os.getenv("DB_HOST", "localhost").strip() or "localhost"
    port = int(os.getenv("DB_PORT", "5432"))
    name = os.getenv("DB_NAME", "hostel_attendance").strip()
    user = os.getenv("DB_USER", "postgres").strip()
    password = os.getenv("DB_PASSWORD", "")
    url = URL.create(
        drivername="postgresql+psycopg",
        username=user,
        password=password,
        host=host,
        port=port,
        database=name,
        query={"sslmode": "disable" if host in ("localhost", "127.0.0.1", "::1") else "require"},
    )
    return create_engine(url, pool_pre_ping=True)


def normalize_target_url(raw_url: str) -> URL:
    raw = raw_url.strip()
    if raw.startswith("postgres://"):
        raw = "postgresql+psycopg://" + raw[len("postgres://") :]
    elif raw.startswith("postgresql://"):
        raw = "postgresql+psycopg://" + raw[len("postgresql://") :]
    elif not raw.startswith("postgresql+psycopg://"):
        raise ValueError("Target URL must start with postgresql:// or postgres://")
    parsed = make_url(raw)
    if not parsed.query.get("sslmode"):
        parsed = parsed.update_query_dict({"sslmode": "require"})
    return parsed


def _load_schema_module(target_engine):
    existing = sys.modules.get("main")
    if existing is not None:
        return existing
    import dotenv

    placeholders = {
        **os.environ,
        "JWT_SECRET": os.environ.get("JWT_SECRET") or "schema_only_placeholder_secret_32_chars",
        "ADMIN_USERNAME": os.environ.get("ADMIN_USERNAME") or "admin",
        "ADMIN_PASSWORD": os.environ.get("ADMIN_PASSWORD") or "schema_only_placeholder",
        "WARDEN_USERNAME": os.environ.get("WARDEN_USERNAME") or "warden1",
        "WARDEN_PASSWORD": os.environ.get("WARDEN_PASSWORD") or "schema_only_placeholder",
        "ROOM_WARDEN_USERNAME": os.environ.get("ROOM_WARDEN_USERNAME") or "room_warden1",
        "ROOM_WARDEN_PASSWORD": os.environ.get("ROOM_WARDEN_PASSWORD") or "schema_only_placeholder",
    }
    with (
        patch.dict(os.environ, placeholders, clear=True),
        patch.object(dotenv, "load_dotenv", return_value=False),
        patch("database_config.build_database_config", return_value=(target_engine.url, "require")),
        patch("database_config.create_app_engine", return_value=target_engine),
    ):
        import main as app_main

        return app_main


def copy_data(source_engine, target_engine) -> Dict[str, int]:
    app_main = _load_schema_module(target_engine)

    app_main.Base.metadata.create_all(target_engine)
    SrcSession = sessionmaker(bind=source_engine, autoflush=False, expire_on_commit=False)
    DstSession = sessionmaker(bind=target_engine, autoflush=False, expire_on_commit=False)

    # Locate room attendance ORM classes registered on app_main.Base
    RoomCfg = app_main.Base.metadata.tables["hostel_campus_configs"]
    RoomFloor = app_main.Base.metadata.tables["hostel_floors"]
    RoomTable = app_main.Base.metadata.tables["hostel_rooms"]
    RoomAssign = app_main.Base.metadata.tables["student_room_assignments"]
    RoomSess = app_main.Base.metadata.tables["room_attendance_sessions"]
    RoomRec = app_main.Base.metadata.tables["room_attendance_records"]
    RoomAlert = app_main.Base.metadata.tables["room_mismatch_alerts"]
    RoomAudit = app_main.Base.metadata.tables["room_attendance_audit_logs"]

    copied: Dict[str, int] = {}

    with SrcSession() as src, DstSession() as dst:
        # 1. Campuses (map by campus_code)
        campus_id_map: Dict[int, int] = {}
        dst_campuses = {c.campus_code: c for c in dst.scalars(select(app_main.Campus)).all()}
        for c in src.scalars(select(app_main.Campus).order_by(app_main.Campus.id)).all():
            target_c = dst_campuses.get(c.campus_code)
            if target_c is None:
                target_c = app_main.Campus(campus_code=c.campus_code, campus_name=c.campus_name)
                dst.add(target_c)
                dst.flush()
                dst_campuses[c.campus_code] = target_c
            campus_id_map[c.id] = target_c.id
        copied["campuses"] = len(campus_id_map)

        # 2. Hostels (map by hostel_code)
        hostel_id_map: Dict[int, int] = {}
        dst_hostels = {h.hostel_code: h for h in dst.scalars(select(app_main.Hostel)).all()}
        for h in src.scalars(select(app_main.Hostel).order_by(app_main.Hostel.id)).all():
            target_h = dst_hostels.get(h.hostel_code)
            if target_h is None:
                target_h = app_main.Hostel(
                    hostel_code=h.hostel_code,
                    hostel_name=h.hostel_name,
                    is_active=h.is_active,
                )
                dst.add(target_h)
                dst.flush()
                dst_hostels[h.hostel_code] = target_h
            hostel_id_map[h.id] = target_h.id
        copied["hostels"] = len(hostel_id_map)

        # 3. Users (preserve target seeded password hashes, add extra warden accounts)
        user_id_map: Dict[int, int] = {}
        dst_users = {u.username: u for u in dst.scalars(select(app_main.User)).all()}
        for u in src.scalars(select(app_main.User).order_by(app_main.User.id)).all():
            target_u = dst_users.get(u.username)
            if target_u is None:
                target_u = app_main.User(
                    username=u.username,
                    password_hash=u.password_hash,
                    role=u.role,
                    hostel_id=hostel_id_map.get(u.hostel_id) if u.hostel_id else None,
                    is_active=u.is_active,
                )
                dst.add(target_u)
                dst.flush()
                dst_users[u.username] = target_u
            user_id_map[u.id] = target_u.id
        copied["users"] = len(user_id_map)

        # 4. Students (360 records, keyed by student_uuid / roll_number)
        existing_stu_uuids = set(dst.scalars(select(app_main.StudentRecord.student_uuid)).all())
        existing_rolls = set(dst.scalars(select(app_main.StudentRecord.roll_number)).all())
        stu_added = 0
        for s in src.scalars(select(app_main.StudentRecord).order_by(app_main.StudentRecord.id)).all():
            if s.student_uuid in existing_stu_uuids or s.roll_number in existing_rolls:
                continue
            dst.add(
                app_main.StudentRecord(
                    student_uuid=s.student_uuid,
                    student_id=s.student_id,
                    name=s.name,
                    roll_number=s.roll_number,
                    college=s.college,
                    department=s.department,
                    year=s.year,
                    campus_id=campus_id_map.get(s.campus_id) if s.campus_id else None,
                    hostel_id=hostel_id_map.get(s.hostel_id) if s.hostel_id else None,
                    room_number=s.room_number,
                    academic_year=s.academic_year,
                    registration_date=s.registration_date,
                    is_active=s.is_active,
                    created_at=s.created_at,
                    updated_at=s.updated_at,
                )
            )
            existing_stu_uuids.add(s.student_uuid)
            existing_rolls.add(s.roll_number)
            stu_added += 1
        dst.flush()
        copied["students_added"] = stu_added

        # 5. Face templates (both 128-d ArcFace & 192-d legacy)
        existing_tpl_keys = set(
            dst.execute(
                select(
                    app_main.FaceTemplate.student_uuid,
                    app_main.FaceTemplate.model_version,
                    app_main.FaceTemplate.template_index,
                )
            ).all()
        )
        tpl_added = 0
        for t in src.scalars(select(app_main.FaceTemplate).order_by(app_main.FaceTemplate.id)).all():
            key = (t.student_uuid, t.model_version, t.template_index)
            if key in existing_tpl_keys:
                continue
            dst.add(
                app_main.FaceTemplate(
                    student_uuid=t.student_uuid,
                    model_name=t.model_name,
                    model_version=t.model_version,
                    template_index=t.template_index,
                    is_active=t.is_active,
                    embedding=t.embedding,
                    embedding_dimension=t.embedding_dimension,
                    created_at=t.created_at,
                    updated_at=t.updated_at,
                )
            )
            existing_tpl_keys.add(key)
            tpl_added += 1
        dst.flush()
        copied["face_templates_added"] = tpl_added

        # 6. Meal logs
        existing_meals = set(
            dst.execute(
                select(
                    app_main.MealLogRecord.student_uuid,
                    app_main.MealLogRecord.date,
                    app_main.MealLogRecord.meal,
                )
            ).all()
        )
        meals_added = 0
        for m in src.scalars(select(app_main.MealLogRecord).order_by(app_main.MealLogRecord.id)).all():
            mkey = (m.student_uuid, m.date, m.meal)
            if mkey in existing_meals:
                continue
            dst.add(
                app_main.MealLogRecord(
                    attendance_uuid=m.attendance_uuid,
                    student_uuid=m.student_uuid,
                    name=m.name,
                    roll_number=m.roll_number,
                    college=m.college,
                    department=m.department,
                    year=m.year,
                    meal=m.meal,
                    date=m.date,
                    timestamp=m.timestamp,
                    verification_method=m.verification_method,
                    match_score=m.match_score,
                    campus_id=campus_id_map.get(m.campus_id) if m.campus_id else None,
                    hostel_id=hostel_id_map.get(m.hostel_id) if m.hostel_id else None,
                    recorded_by=user_id_map.get(m.recorded_by) if m.recorded_by else None,
                    device_id=m.device_id,
                    sync_received_at=m.sync_received_at,
                )
            )
            existing_meals.add(mkey)
            meals_added += 1
        dst.flush()
        copied["meal_logs_added"] = meals_added

        # 7. Room attendance tables (configs, floors, rooms, assignments, sessions, records)
        existing_cfgs = set(dst.execute(select(RoomCfg.c.hostel_id, RoomCfg.c.campus_id)).all())
        for r in src.execute(select(RoomCfg)).mappings().all():
            hid = hostel_id_map.get(r["hostel_id"])
            cid = campus_id_map.get(r["campus_id"])
            if hid and cid and (hid, cid) not in existing_cfgs:
                dst.execute(
                    RoomCfg.insert().values(
                        hostel_id=hid,
                        campus_id=cid,
                        room_attendance_enabled=r["room_attendance_enabled"],
                        is_active=r["is_active"],
                        created_at=r["created_at"],
                    )
                )
                existing_cfgs.add((hid, cid))

        floor_id_map: Dict[int, int] = {}
        dst_floors = {
            (r["hostel_id"], r["floor_number"]): r["id"]
            for r in dst.execute(select(RoomFloor)).mappings().all()
        }
        for r in src.execute(select(RoomFloor).order_by(RoomFloor.c.id)).mappings().all():
            hid = hostel_id_map.get(r["hostel_id"])
            if not hid:
                continue
            fkey = (hid, r["floor_number"])
            if fkey not in dst_floors:
                res = dst.execute(
                    RoomFloor.insert().values(
                        hostel_id=hid,
                        floor_name=r["floor_name"],
                        floor_number=r["floor_number"],
                        room_series_prefix=r["room_series_prefix"],
                        is_active=r["is_active"],
                    )
                )
                dst_floors[fkey] = res.inserted_primary_key[0]
            floor_id_map[r["id"]] = dst_floors[fkey]

        room_id_map: Dict[int, int] = {}
        dst_rooms = {
            (r["hostel_id"], r["room_number"]): r["id"]
            for r in dst.execute(select(RoomTable)).mappings().all()
        }
        for r in src.execute(select(RoomTable).order_by(RoomTable.c.id)).mappings().all():
            hid = hostel_id_map.get(r["hostel_id"])
            fid = floor_id_map.get(r["floor_id"])
            if not hid or not fid:
                continue
            rkey = (hid, r["room_number"])
            if rkey not in dst_rooms:
                res = dst.execute(
                    RoomTable.insert().values(
                        hostel_id=hid,
                        floor_id=fid,
                        room_number=r["room_number"],
                        room_capacity=r["room_capacity"],
                        is_active=r["is_active"],
                    )
                )
                dst_rooms[rkey] = res.inserted_primary_key[0]
            room_id_map[r["id"]] = dst_rooms[rkey]
        copied["rooms"] = len(room_id_map)

        existing_assigns = set(
            dst.execute(
                select(
                    RoomAssign.c.student_uuid,
                    RoomAssign.c.room_id,
                    RoomAssign.c.allocation_status,
                )
            ).all()
        )
        assigns_added = 0
        for r in src.execute(select(RoomAssign).order_by(RoomAssign.c.id)).mappings().all():
            hid = hostel_id_map.get(r["hostel_id"])
            fid = floor_id_map.get(r["floor_id"])
            rid = room_id_map.get(r["room_id"])
            if not (hid and fid and rid):
                continue
            akey = (r["student_uuid"], rid, r["allocation_status"])
            if akey in existing_assigns:
                continue
            dst.execute(
                RoomAssign.insert().values(
                    student_uuid=r["student_uuid"],
                    hostel_id=hid,
                    floor_id=fid,
                    room_id=rid,
                    allocation_start_date=r["allocation_start_date"],
                    allocation_end_date=r["allocation_end_date"],
                    allocation_status=r["allocation_status"],
                    created_by=user_id_map.get(r["created_by"]) if r["created_by"] else None,
                    created_at=r["created_at"],
                )
            )
            existing_assigns.add(akey)
            assigns_added += 1
        copied["room_assignments_added"] = assigns_added

        sess_id_map: Dict[int, int] = {}
        dst_sessions = {
            r["session_uuid"]: r["id"]
            for r in dst.execute(select(RoomSess)).mappings().all()
        }
        for r in src.execute(select(RoomSess).order_by(RoomSess.c.id)).mappings().all():
            su = r["session_uuid"]
            if su not in dst_sessions:
                hid = hostel_id_map.get(r["hostel_id"])
                fid = floor_id_map.get(r["floor_id"])
                rid = room_id_map.get(r["room_id"])
                if not (hid and fid and rid):
                    continue
                res = dst.execute(
                    RoomSess.insert().values(
                        session_uuid=su,
                        hostel_id=hid,
                        floor_id=fid,
                        room_id=rid,
                        session_date=r["session_date"],
                        session_type=r["session_type"],
                        started_by=user_id_map.get(r["started_by"]) if r["started_by"] else None,
                        started_at=r["started_at"],
                        finalized_by=user_id_map.get(r["finalized_by"]) if r["finalized_by"] else None,
                        finalized_at=r["finalized_at"],
                        session_status=r["session_status"],
                    )
                )
                dst_sessions[su] = res.inserted_primary_key[0]
            sess_id_map[r["id"]] = dst_sessions[su]

        existing_events = set(dst.scalars(select(RoomRec.c.event_uuid)).all())
        for r in src.execute(select(RoomRec).order_by(RoomRec.c.id)).mappings().all():
            if r["event_uuid"] in existing_events:
                continue
            sid = sess_id_map.get(r["session_id"])
            obs_rid = room_id_map.get(r["observed_room_id"])
            if not (sid and obs_rid):
                continue
            dst.execute(
                RoomRec.insert().values(
                    event_uuid=r["event_uuid"],
                    session_id=sid,
                    student_uuid=r["student_uuid"],
                    assigned_room_id=room_id_map.get(r["assigned_room_id"]) if r["assigned_room_id"] else None,
                    observed_room_id=obs_rid,
                    attendance_status=r["attendance_status"],
                    verification_method=r["verification_method"],
                    match_score=r["match_score"],
                    verified_by=user_id_map.get(r["verified_by"]) if r["verified_by"] else None,
                    verified_at=r["verified_at"],
                    device_id=r["device_id"],
                    sync_status=r["sync_status"],
                )
            )
            existing_events.add(r["event_uuid"])

        dst.commit()

    # Align PostgreSQL sequences on target if target is PostgreSQL
    if target_engine.dialect.name == "postgresql":
        with target_engine.begin() as conn:
            for tname in (
                "campuses",
                "hostels",
                "users",
                "students",
                "face_templates",
                "meal_logs",
                "hostel_campus_configs",
                "hostel_floors",
                "hostel_rooms",
                "student_room_assignments",
                "room_attendance_sessions",
                "room_attendance_records",
            ):
                conn.execute(
                    text(
                        f"SELECT setval(pg_get_serial_sequence('{tname}', 'id'), "
                        f"COALESCE((SELECT MAX(id) FROM {tname}), 1), "
                        f"EXISTS (SELECT 1 FROM {tname}))"
                    )
                )

    return copied


if __name__ == "__main__":
    raw_target = os.getenv("SUPABASE_DATABASE_URL", "").strip()
    if not raw_target:
        raw_target = getpass.getpass("Paste Supabase Session Pooler DATABASE_URL (hidden): ").strip()
    target_url = normalize_target_url(raw_target)
    src_eng = build_local_source_engine()
    dst_eng = create_engine(
        target_url,
        pool_pre_ping=True,
        connect_args={"sslmode": target_url.query.get("sslmode", "require")},
    )
    try:
        summary = copy_data(src_eng, dst_eng)
        print("Migration finished:", summary)
    finally:
        src_eng.dispose()
        dst_eng.dispose()
