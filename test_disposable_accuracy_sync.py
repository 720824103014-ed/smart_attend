"""
Disposable local SQLite integration tests for face re-enrolment, duplicate
enrolment warning, Manual verification invariants, and sync/duplicate fixes.
Never connects to any real PostgreSQL / Supabase database.
"""

import os
import tempfile
import uuid
from datetime import date, datetime, timezone
from unittest.mock import patch

import dotenv
from fastapi.testclient import TestClient
from sqlalchemy import create_engine, select
from sqlalchemy.orm import sessionmaker


def _make_test_env():
    return {
        "JWT_SECRET": "disposable_test_jwt_secret_key_32_plus_chars",
        "ADMIN_USERNAME": "test_admin",
        "ADMIN_PASSWORD": "test_admin_password_123",
        "WARDEN_USERNAME": "test_warden",
        "WARDEN_PASSWORD": "test_warden_password_123",
        "ROOM_WARDEN_USERNAME": "test_room_warden",
        "ROOM_WARDEN_PASSWORD": "test_room_warden_password_123",
    }


def _unit_vec(hot_idx: int, dim: int = 128, secondary: float = 0.0) -> list[float]:
    v = [0.0] * dim
    v[hot_idx] = 1.0
    if secondary != 0.0:
        v[(hot_idx + 1) % dim] = secondary
    norm = sum(x * x for x in v) ** 0.5
    return [x / norm for x in v]


def test_accuracy_sync_and_duplicates_on_disposable_sqlite():
    with tempfile.TemporaryDirectory() as tmpdir:
        db_path = os.path.join(tmpdir, "disposable_test.db")
        sqlite_engine = create_engine(
            f"sqlite+pysqlite:///{db_path}",
            connect_args={"check_same_thread": False},
        )
        try:
            with (
                patch.dict(os.environ, _make_test_env(), clear=True),
                patch.object(dotenv, "load_dotenv", return_value=False),
                patch("database_config.build_database_config", return_value=(sqlite_engine.url, "require")),
                patch("database_config.create_app_engine", return_value=sqlite_engine),
            ):
                import importlib
                import main

                main = importlib.reload(main)
                main.engine = sqlite_engine
                main.SessionLocal = sessionmaker(
                    bind=sqlite_engine,
                    autoflush=False,
                    expire_on_commit=False,
                )

                with TestClient(main.app) as client:
                    admin_tok = client.post(
                        "/auth/login",
                        data={"username": "test_admin", "password": "test_admin_password_123"},
                    ).json()["access_token"]
                    warden_tok = client.post(
                        "/auth/login",
                        data={"username": "test_warden", "password": "test_warden_password_123"},
                    ).json()["access_token"]
                    room_tok = client.post(
                        "/auth/login",
                        data={"username": "test_room_warden", "password": "test_room_warden_password_123"},
                    ).json()["access_token"]

                    admin_h = {"Authorization": f"Bearer {admin_tok}"}
                    warden_h = {"Authorization": f"Bearer {warden_tok}"}
                    room_h = {"Authorization": f"Bearer {room_tok}"}

                    campuses = {c["campus_code"]: c["id"] for c in client.get("/campuses").json()}
                    hostels = {h["hostel_code"]: h["id"] for h in client.get("/hostels").json()}

                    # Create 3 active students + 1 inactive student
                    s_arc = str(uuid.uuid4())
                    s_legacy = str(uuid.uuid4())
                    s_none = str(uuid.uuid4())
                    s_inactive = str(uuid.uuid4())

                    for suuid, sname, rno, hcode in [
                        (s_arc, "ArcFace Student", f"ARC-{uuid.uuid4().hex[:5]}", "C1"),
                        (s_legacy, "Legacy 192 Student", f"LEG-{uuid.uuid4().hex[:5]}", "C1"),
                        (s_none, "Unenrolled Student", f"NON-{uuid.uuid4().hex[:5]}", "C1"),
                        (s_inactive, "Inactive Student", f"INA-{uuid.uuid4().hex[:5]}", "C1"),
                    ]:
                        res = client.post(
                            "/admin/students",
                            headers=admin_h,
                            json={
                                "student_uuid": suuid,
                                "name": sname,
                                "roll_number": rno,
                                "campus_id": campuses["HIT"],
                                "hostel_id": hostels[hcode],
                            },
                        )
                        assert res.status_code == 201, res.text

                    client.patch(f"/admin/students/{s_inactive}/status?is_active=false", headers=admin_h)

                    # Zero-norm ArcFace vector must be rejected
                    bad_tpl = client.post(
                        f"/admin/students/{s_arc}/face-templates",
                        headers=admin_h,
                        json={"templates": [[0.0] * 128]},
                    )
                    assert bad_tpl.status_code == 400

                    # Upload ArcFace 128-d for s_arc, legacy 192-d for s_legacy AND s_arc
                    assert (
                        client.post(
                            f"/admin/students/{s_arc}/face-template",
                            headers=admin_h,
                            json={"embedding": _unit_vec(1, 192), "model_name": "MobileFaceNet", "model_version": "1.0"},
                        ).status_code
                        == 200
                    )
                    assert (
                        client.post(
                            f"/admin/students/{s_arc}/face-templates",
                            headers=admin_h,
                            json={"templates": [_unit_vec(5, 128), _unit_vec(5, 128, 0.02)]},
                        ).status_code
                        == 200
                    )
                    assert (
                        client.post(
                            f"/admin/students/{s_legacy}/face-template",
                            headers=admin_h,
                            json={"embedding": _unit_vec(2, 192), "model_name": "MobileFaceNet", "model_version": "1.0"},
                        ).status_code
                        == 200
                    )

                    # Verify legacy 192-d row on s_arc was NOT deleted
                    with main.SessionLocal() as db:
                        dims = {
                            t.embedding_dimension
                            for t in db.scalars(
                                select(main.FaceTemplate).where(main.FaceTemplate.student_uuid == s_arc)
                            ).all()
                        }
                        assert dims == {128, 192}

                    # 1. Re-enrolment needed list flags s_legacy & s_none, not s_arc or inactive
                    reenroll = client.get("/admin/students/reenrollment-needed", headers=admin_h).json()
                    assert reenroll["arcface_enrolled_count"] == 1
                    assert reenroll["legacy_only_count"] == 1
                    assert reenroll["no_template_count"] == 1
                    flagged = {s["student_uuid"]: s for s in reenroll["students_needing_reenrollment"]}
                    assert s_legacy in flagged and flagged[s_legacy]["has_legacy_192d_template"] is True
                    assert s_none in flagged and flagged[s_none]["has_legacy_192d_template"] is False
                    assert s_arc not in flagged and s_inactive not in flagged

                    # 2. Duplicate face warning check
                    dup = client.post(
                        "/admin/students/check-face-duplicate",
                        headers=admin_h,
                        json={"templates": [_unit_vec(5, 128, 0.01)], "threshold": 0.55},
                    ).json()
                    assert dup["has_match"] is True
                    assert dup["matches"][0]["student_uuid"] == s_arc

                    dup_self = client.post(
                        "/admin/students/check-face-duplicate",
                        headers=admin_h,
                        json={"templates": [_unit_vec(5, 128, 0.01)], "exclude_student_uuid": s_arc, "threshold": 0.55},
                    ).json()
                    assert dup_self["has_match"] is False

                    # 3. Manual verification strips match_score & inactive students rejected
                    today_str = date.today().isoformat()
                    manual_att = client.post(
                        "/attendance",
                        headers=warden_h,
                        json={
                            "student_uuid": s_none,
                            "meal": "Lunch",
                            "date": today_str,
                            "verification_method": "Manual",
                            "match_score": 0.99,
                        },
                    )
                    assert manual_att.status_code == 201, manual_att.text
                    assert manual_att.json()["verification_method"] == "Manual"
                    assert manual_att.json()["match_score"] is None

                    # Duplicate rejected 409
                    assert (
                        client.post(
                            "/attendance",
                            headers=warden_h,
                            json={"student_uuid": s_none, "meal": "Lunch", "date": today_str, "verification_method": "Manual"},
                        ).status_code
                        == 409
                    )

                    # Inactive student rejected
                    assert (
                        client.post(
                            "/attendance",
                            headers=warden_h,
                            json={"student_uuid": s_inactive, "meal": "Lunch", "date": today_str, "verification_method": "Manual"},
                        ).status_code
                        == 400
                    )

                    # Batch sync rejects inactive and strips Manual match_score
                    batch = client.post(
                        "/sync/attendance",
                        headers=warden_h,
                        json={
                            "records": [
                                {
                                    "attendance_uuid": str(uuid.uuid4()),
                                    "student_uuid": s_inactive,
                                    "meal": "Dinner",
                                    "date": today_str,
                                    "timestamp": datetime.now(timezone.utc).isoformat(),
                                    "verification_method": "Face Recognition",
                                },
                                {
                                    "attendance_uuid": str(uuid.uuid4()),
                                    "student_uuid": s_arc,
                                    "meal": "Dinner",
                                    "date": today_str,
                                    "timestamp": datetime.now(timezone.utc).isoformat(),
                                    "verification_method": "Manual",
                                    "match_score": 0.88,
                                },
                            ]
                        },
                    ).json()
                    assert batch["synced_count"] == 1
                    assert len(batch["errors"]) == 1

                    # 4. Room session resume + Manual verification with match_score stripped
                    c2_id = hostels["C2"]
                    s_room = str(uuid.uuid4())
                    client.post(
                        "/admin/students",
                        headers=admin_h,
                        json={
                            "student_uuid": s_room,
                            "name": "C2 Occupant",
                            "roll_number": f"C2R-{uuid.uuid4().hex[:5]}",
                            "campus_id": campuses["HIT"],
                            "hostel_id": c2_id,
                            "room_number": "501",
                        },
                    )
                    client.post("/api/room-attendance/admin/seed-c2", headers=admin_h)
                    floors = client.get(f"/api/room-attendance/hostels/{c2_id}/floors", headers=room_h).json()
                    rooms = client.get(f"/api/room-attendance/floors/{floors[0]['id']}/rooms", headers=room_h).json()
                    assert len(rooms) >= 1
                    room = rooms[0]

                    sess1 = client.post(
                        "/api/room-attendance/sessions",
                        headers=room_h,
                        json={"room_id": room["id"], "session_type": "Night"},
                    ).json()
                    sess2 = client.post(
                        "/api/room-attendance/sessions",
                        headers=room_h,
                        json={"room_id": room["id"], "session_type": "Night"},
                    ).json()
                    assert sess1["session_id"] == sess2["session_id"]

                    room_manual = client.post(
                        f"/api/room-attendance/sessions/{sess1['session_id']}/verify",
                        headers=room_h,
                        json={"student_uuid": s_room, "verification_method": "Manual", "match_score": 0.91},
                    ).json()
                    assert room_manual["attendance_status"] == "MANUAL_VERIFIED"

                    # Duplicate inside same room session blocked
                    room_dup = client.post(
                        f"/api/room-attendance/sessions/{sess1['session_id']}/verify",
                        headers=room_h,
                        json={"student_uuid": s_room, "verification_method": "Manual"},
                    ).json()
                    assert room_dup["duplicate"] is True

                    # Bundle check: ArcFace count, re-enrolment count, Manual match_score=None, & biometric config
                    bundle = client.get("/sync/bundle", headers=warden_h).json()
                    assert bundle["arcface_only_matching"] is True
                    assert bundle["reenrollment_needed_count"] == 3  # s_legacy, s_none, s_room
                    assert bundle["biometric_config"]["calibrated_on_dataset"] is False
                    manual_logs = [a for a in bundle["today_attendance"] if a["student_uuid"] == s_none]
                    assert len(manual_logs) == 1
                    assert manual_logs[0]["verification_method"] == "Manual"
                    assert manual_logs[0]["match_score"] is None

                    # 5. Runtime biometric calibration config (admin updates -> warden syncs)
                    bad_cfg = client.put(
                        "/admin/config/biometrics",
                        headers=admin_h,
                        json={"verified_threshold": 0.60, "ambiguous_floor": 0.65},
                    )
                    assert bad_cfg.status_code == 400
                    assert (
                        client.put(
                            "/admin/config/biometrics",
                            headers=warden_h,
                            json={"verified_threshold": 0.66, "ambiguous_floor": 0.50},
                        ).status_code
                        == 403
                    )

                    upd_cfg = client.put(
                        "/admin/config/biometrics",
                        headers=admin_h,
                        json={
                            "verified_threshold": 0.68,
                            "single_candidate_threshold": 0.72,
                            "ambiguous_floor": 0.52,
                            "min_margin": 0.12,
                            "required_consecutive_frames": 4,
                            "min_sharpness_laplacian_var": 22.0,
                            "calibrated_on_dataset": True,
                            "calibration_notes": "Calibrated on test set",
                        },
                    )
                    assert upd_cfg.status_code == 200
                    assert upd_cfg.json()["calibrated_on_dataset"] is True

                    synced_cfg = client.get("/sync/bundle", headers=warden_h).json()["biometric_config"]
                    assert synced_cfg["verified_threshold"] == 0.68
                    assert synced_cfg["min_margin"] == 0.12
                    assert synced_cfg["required_consecutive_frames"] == 4
                    assert synced_cfg["calibrated_on_dataset"] is True

                    # 5b. Paginated + compact float32 base64 sync/bundle & admin pagination
                    import base64
                    import struct

                    page1 = client.get("/sync/bundle?offset=0&limit=2&compact=true", headers=warden_h)
                    assert page1.status_code == 200
                    p1_json = page1.json()
                    assert p1_json["total_students"] >= 4
                    assert len(p1_json["students"]) == 2
                    assert p1_json["has_more"] is True
                    assert p1_json["next_offset"] == 2

                    page2 = client.get(
                        f"/sync/bundle?offset={p1_json['next_offset']}&limit=2&compact=true",
                        headers=warden_h,
                    )
                    assert page2.status_code == 200
                    p2_json = page2.json()
                    assert len(p2_json["students"]) >= 1

                    compact_all = client.get("/sync/bundle?offset=0&limit=500&compact=true", headers=warden_h).json()
                    assert compact_all["has_more"] is False
                    arc_tpls = [t for t in compact_all["templates"] if t["embedding_dimension"] == 128]
                    assert len(arc_tpls) >= 2
                    assert "embedding_b64" in arc_tpls[0]
                    assert "embedding" not in arc_tpls[0]
                    decoded_floats = struct.unpack(
                        "<128f",
                        base64.b64decode(arc_tpls[0]["embedding_b64"]),
                    )
                    assert len(decoded_floats) == 128

                    admin_page = client.get("/admin/students?skip=1&limit=2", headers=admin_h)
                    assert admin_page.status_code == 200
                    assert len(admin_page.json()) == 2

                    # 6. Idempotent copy_data migration from source DB -> disposable target SQLite DB
                    dst_path = os.path.join(tmpdir, "disposable_target.db")
                    dst_engine = create_engine(
                        f"sqlite+pysqlite:///{dst_path}",
                        connect_args={"check_same_thread": False},
                    )
                    try:
                        import migrate_local_postgres_to_supabase as mig

                        summary1 = mig.copy_data(sqlite_engine, dst_engine)
                        assert summary1["students_added"] == 5  # s_arc, s_legacy, s_none, s_inactive, s_room
                        assert summary1["face_templates_added"] == 4
                        assert summary1["meal_logs_added"] == 2

                        # Re-running migration must add 0 duplicates
                        summary2 = mig.copy_data(sqlite_engine, dst_engine)
                        assert summary2["students_added"] == 0
                        assert summary2["face_templates_added"] == 0
                        assert summary2["meal_logs_added"] == 0
                    finally:
                        dst_engine.dispose()
        finally:
            sqlite_engine.dispose()
