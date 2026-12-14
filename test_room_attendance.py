import os
import uuid
from datetime import date, datetime, timezone

from dotenv import load_dotenv
from fastapi.testclient import TestClient

import main

load_dotenv()


def _require_env(name: str) -> str:
    value = os.getenv(name, "").strip()
    if not value:
        raise RuntimeError(f"Set {name} in the environment or .env before running tests.")
    return value


def test_room_attendance_suite():
    admin_username = os.getenv("ADMIN_USERNAME", "admin").strip()
    admin_password = _require_env("ADMIN_PASSWORD")
    warden_username = os.getenv("WARDEN_USERNAME", "warden1").strip()
    warden_password = _require_env("WARDEN_PASSWORD")
    room_warden_username = os.getenv("ROOM_WARDEN_USERNAME", "room_warden1").strip()
    room_warden_password = _require_env("ROOM_WARDEN_PASSWORD")

    with TestClient(main.app) as client:
        # Logins
        admin_tok = client.post("/auth/login", data={"username": admin_username, "password": admin_password}).json()["access_token"]
        mess_tok = client.post("/auth/login", data={"username": warden_username, "password": warden_password}).json()["access_token"]
        room_tok = client.post("/auth/login", data={"username": room_warden_username, "password": room_warden_password}).json()["access_token"]

        admin_h = {"Authorization": f"Bearer {admin_tok}"}
        mess_h = {"Authorization": f"Bearer {mess_tok}"}
        room_h = {"Authorization": f"Bearer {room_tok}"}

        # RBAC isolation (TEST 8)
        assert client.get("/api/room-attendance/hostels", headers=mess_h).status_code == 403
        assert client.get("/attendance", headers=room_h).status_code == 403

        # Seed C2 and inspect floors/rooms
        seed_res = client.post("/api/room-attendance/admin/seed-c2", headers=admin_h)
        assert seed_res.status_code == 200
        hostels = client.get("/api/room-attendance/hostels", headers=room_h).json()
        c2 = next(h for h in hostels if h["hostel_code"] == "C2")
        assert c2["room_attendance_enabled"] is True

        floors = client.get(f"/api/room-attendance/hostels/{c2['id']}/floors", headers=room_h).json()
        assert len(floors) == 3
        assert [f["room_series_prefix"] for f in floors] == ["5", "6", "7"]

        f1_rooms = client.get(f"/api/room-attendance/floors/{floors[0]['id']}/rooms", headers=room_h).json()
        assert len(f1_rooms) >= 2
        room_a = f1_rooms[0]
        room_b = f1_rooms[1]
        room_c = f1_rooms[2] if len(f1_rooms) > 2 else f1_rooms[1]

        # Create 2 test students assigned to room_a & room_b, plus 1 Outside Hostel student
        campuses = {c["campus_code"]: c["id"] for c in client.get("/campuses").json()}
        all_hostels = {h["hostel_code"]: h["id"] for h in client.get("/hostels").json()}

        s1_uuid = str(uuid.uuid4())
        s2_uuid = str(uuid.uuid4())
        s_out_uuid = str(uuid.uuid4())

        for suuid, sname, rno, hcode, rm in [
            (s1_uuid, "Room Test S1", f"RT1-{uuid.uuid4().hex[:5]}", "C2", room_a["room_number"]),
            (s2_uuid, "Room Test S2", f"RT2-{uuid.uuid4().hex[:5]}", "C2", room_b["room_number"]),
            (s_out_uuid, "Outside Test", f"RTO-{uuid.uuid4().hex[:5]}", "OUTSIDE_HOSTEL", None),
        ]:
            r = client.post(
                "/admin/students",
                headers=admin_h,
                json={
                    "student_uuid": suuid,
                    "name": sname,
                    "roll_number": rno,
                    "campus_id": campuses["HIT"],
                    "hostel_id": all_hostels[hcode],
                    "room_number": rm,
                },
            )
            assert r.status_code == 201, r.text

        assert client.post("/api/room-attendance/admin/allocations", headers=admin_h, json={"student_uuid": s1_uuid, "room_id": room_a["id"]}).status_code == 200
        assert client.post("/api/room-attendance/admin/allocations", headers=admin_h, json={"student_uuid": s2_uuid, "room_id": room_b["id"]}).status_code == 200

        # Room-wise retrieval check
        rm_a_students = client.get(f"/api/room-attendance/rooms/{room_a['id']}/students", headers=room_h).json()
        assert any(s["student_uuid"] == s1_uuid for s in rm_a_students)
        assert all(s["student_uuid"] != s2_uuid for s in rm_a_students)

        # Start session in room_a
        sess = client.post("/api/room-attendance/sessions", headers=room_h, json={"room_id": room_a["id"], "session_type": "Night"}).json()
        sid = sess["session_id"]

        # TEST 1: Correct room
        v1 = client.post(f"/api/room-attendance/sessions/{sid}/verify", headers=room_h, json={"student_uuid": s1_uuid, "match_score": 0.78}).json()
        assert v1["attendance_status"] == "PRESENT_CORRECT_ROOM"
        assert v1["display_banner"] == "PRESENT – CORRECT ROOM"

        # TEST 4: Duplicate in same session prevented
        v1_dup = client.post(f"/api/room-attendance/sessions/{sid}/verify", headers=room_h, json={"student_uuid": s1_uuid, "match_score": 0.79}).json()
        assert v1_dup["duplicate"] is True

        # TEST 2: Student from room_b scanned in room_a -> Mismatch
        v2 = client.post(f"/api/room-attendance/sessions/{sid}/verify", headers=room_h, json={"student_uuid": s2_uuid, "match_score": 0.76}).json()
        assert v2["attendance_status"] == "PRESENT_MISMATCH"
        assert v2["display_banner"] == "PRESENT – ROOM MISMATCH"
        assert v2["mismatch_alert_id"] is not None

        # TEST 3: Unknown rejected
        v3 = client.post(f"/api/room-attendance/sessions/{sid}/verify", headers=room_h, json={"verification_method": "Unknown Rejected", "match_score": 0.22}).json()
        assert v3["attendance_status"] == "UNKNOWN_REJECTED"

        # TEST 6: Outside hostel student scanned inside room_a -> flagged
        v_out = client.post(f"/api/room-attendance/sessions/{sid}/verify", headers=room_h, json={"student_uuid": s_out_uuid, "match_score": 0.75}).json()
        assert v_out["attendance_status"] == "OUTSIDE_HOSTEL_FLAG"

        # TEST 11: Cross-room duplicate detection in room_c
        sess_c = client.post("/api/room-attendance/sessions", headers=room_h, json={"room_id": room_c["id"], "session_type": "Night"}).json()
        v_cross = client.post(f"/api/room-attendance/sessions/{sess_c['session_id']}/verify", headers=room_h, json={"student_uuid": s1_uuid, "match_score": 0.77}).json()
        assert v_cross["cross_room_duplicate"] is True

        # Finalize session -> Needs Review because mismatches & unknowns exist
        fin = client.post(f"/api/room-attendance/sessions/{sid}/finalize", headers=room_h).json()
        assert fin["session_status"] == "Needs Review"

        # TEST 5: Admin approves room transfer for mismatch alert
        res_m = client.post(
            f"/api/room-attendance/mismatches/{v2['mismatch_alert_id']}/resolve",
            headers=admin_h,
            json={"alert_status": "Approved Room Transfer", "resolution_notes": "Approved shift"},
        )
        assert res_m.status_code == 200
        rm_a_after = client.get(f"/api/room-attendance/rooms/{room_a['id']}/students", headers=room_h).json()
        assert any(s["student_uuid"] == s2_uuid for s in rm_a_after)

        # TEST 7: Offline sync idempotency
        ev_uuid = str(uuid.uuid4())
        sync_payload = {
            "events": [
                {
                    "event_uuid": ev_uuid,
                    "session_id": sid,
                    "room_id": room_a["id"],
                    "session_date": date.today().isoformat(),
                    "session_type": "Night",
                    "student_uuid": None,
                    "verification_method": "Unknown Rejected",
                    "match_score": 0.19,
                    "verified_at": datetime.now(timezone.utc).isoformat(),
                }
            ]
        }
        s_res1 = client.post("/api/room-attendance/sync", headers=room_h, json=sync_payload).json()
        assert s_res1["synced"] == 1
        s_res2 = client.post("/api/room-attendance/sync", headers=room_h, json=sync_payload).json()
        assert s_res2["duplicates"] == 1

        # Dashboard, Reports & Excel export
        assert client.get("/api/room-attendance/dashboard", headers=room_h).status_code == 200
        assert client.get("/api/room-attendance/reports", headers=room_h).status_code == 200
        xls = client.get("/api/room-attendance/exports/excel", headers=admin_h)
        assert xls.status_code == 200 and len(xls.content) > 1000

        # Cleanup synthetic test students
        for suuid in [s1_uuid, s2_uuid, s_out_uuid]:
            client.delete(f"/admin/students/{suuid}", headers=admin_h)
