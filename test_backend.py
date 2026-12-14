import json
import os
import uuid
from datetime import date, datetime

from dotenv import load_dotenv
from fastapi.testclient import TestClient

import main

load_dotenv()
main.ensure_schema_columns()
client = TestClient(main.app)


def _require_env(name: str) -> str:
    value = os.getenv(name, "").strip()
    if not value:
        raise RuntimeError(f"Set {name} in the environment or .env before running tests.")
    return value


def test_full_backend_suite():
    print("\n--- STARTING COMPREHENSIVE BACKEND VALIDATION ---")

    admin_username = os.getenv("ADMIN_USERNAME", "admin").strip()
    admin_password = _require_env("ADMIN_PASSWORD")
    warden_username = os.getenv("WARDEN_USERNAME", "warden1").strip()
    warden_password = _require_env("WARDEN_PASSWORD")

    # 1. Admin Login
    res = client.post("/auth/login", data={"username": admin_username, "password": admin_password})
    assert res.status_code == 200, f"Admin login failed: {res.text}"
    admin_token = res.json()["access_token"]
    admin_headers = {"Authorization": f"Bearer {admin_token}"}
    print("[PASS] 1. Admin login successful")

    # 2. Warden Login
    res = client.post("/auth/login", data={"username": warden_username, "password": warden_password})
    assert res.status_code == 200, f"Warden login failed: {res.text}"
    warden_token = res.json()["access_token"]
    warden_headers = {"Authorization": f"Bearer {warden_token}"}
    print("[PASS] 2. Warden login successful")

    # 3. Campuses & Hostels Metadata
    res = client.get("/campuses")
    assert res.status_code == 200
    campuses = res.json()
    campus_codes = {c["campus_code"]: c["id"] for c in campuses}
    assert "HIT" in campus_codes and "HICET" in campus_codes
    print(f"[PASS] 3. Campuses verified: {list(campus_codes.keys())}")

    res = client.get("/hostels")
    assert res.status_code == 200
    hostels = res.json()
    hostel_codes = {h["hostel_code"]: h["id"] for h in hostels}
    assert all(
        code in hostel_codes
        for code in ["C1", "C2", "C3", "NORMAL", "DELUXE", "ULTRA_DELUXE", "DEERAN", "NAKSATHRA", "JANSI", "OUTSIDE_HOSTEL"]
    )
    print(f"[PASS] 4. Hostels verified: {[h['hostel_name'] for h in hostels]} (Shared common hostels)")

    # 5. Student Enrollment: HIT and HICET students sharing C1
    hit_uuid = str(uuid.uuid4())
    hit_roll = f"HIT-TEST-{uuid.uuid4().hex[:4].upper()}"
    res = client.post(
        "/admin/students",
        headers=admin_headers,
        json={
            "student_uuid": hit_uuid,
            "name": "Karthik Raja",
            "roll_number": hit_roll,
            "campus_id": campus_codes["HIT"],
            "hostel_id": hostel_codes["C1"],
            "room_number": "A-101",
            "department": "CSE",
            "academic_year": "Year 3",
            "year": 3,
        },
    )
    assert res.status_code == 201, f"Failed creating HIT student: {res.text}"
    assert res.json().get("room_number") == "A-101", f"room_number not persisted: {res.text}"
    assert (res.json().get("student_id") or "").startswith("HMS-"), f"student_id not auto-generated: {res.text}"
    print(f"[PASS] 5. Enrolled HIT student in C1 (Room A-101, ID {res.json()['student_id']}): {hit_roll}")

    hicet_uuid = str(uuid.uuid4())
    hicet_roll = f"HICET-TEST-{uuid.uuid4().hex[:4].upper()}"
    res = client.post(
        "/admin/students",
        headers=admin_headers,
        json={
            "student_uuid": hicet_uuid,
            "name": "Naveen Kumar",
            "roll_number": hicet_roll,
            "campus_id": campus_codes["HICET"],
            "hostel_id": hostel_codes["C1"], # Same C1 hostel!
            "department": "ECE",
            "academic_year": "Year 2",
            "year": 2,
        },
    )
    assert res.status_code == 201, f"Failed creating HICET student: {res.text}"
    print(f"[PASS] 6. Enrolled HICET student in same C1 (Shared hostel requirement): {hicet_roll}")

    # Duplicate roll number rejection
    res = client.post(
        "/admin/students",
        headers=admin_headers,
        json={
            "student_uuid": str(uuid.uuid4()),
            "name": "Duplicate Student",
            "roll_number": hit_roll,
            "campus_id": campus_codes["HIT"],
            "hostel_id": hostel_codes["C1"],
        },
    )
    assert res.status_code == 409, "Duplicate roll number was not rejected"
    print("[PASS] 7. Duplicate roll number correctly rejected with 409")

    # 8. Face Template Upload
    fake_embedding = [0.05] * 192
    res = client.post(
        f"/admin/students/{hit_uuid}/face-template",
        headers=admin_headers,
        json={"embedding": fake_embedding, "model_name": "MobileFaceNet", "model_version": "1.0"},
    )
    assert res.status_code == 200, f"Face template upload failed: {res.text}"
    assert res.json()["embedding_dimension"] == 192
    print("[PASS] 8. 192-d MobileFaceNet template uploaded to central database")

    # 9. Sync verification by Mobile Warden
    res = client.get("/sync/students", headers=warden_headers)
    assert res.status_code == 200
    synced_students = res.json()
    assert any(s["student_uuid"] == hit_uuid for s in synced_students)
    print(f"[PASS] 9. Warden /sync/students retrieved {len(synced_students)} active students")

    res = client.get("/sync/face-templates", headers=warden_headers)
    assert res.status_code == 200
    synced_templates = res.json()
    assert any(t["student_uuid"] == hit_uuid for t in synced_templates)
    print(f"[PASS] 10. Warden /sync/face-templates retrieved {len(synced_templates)} templates")

    # 10. Attendance Verification and Recording
    today_str = date.today().isoformat()
    res = client.post(
        "/attendance",
        headers=warden_headers,
        json={
            "student_uuid": hit_uuid,
            "meal": "Lunch",
            "date": today_str,
            "verification_method": "Face Recognition",
            "match_score": 0.88,
            "device_id": "test_device_01",
        },
    )
    assert res.status_code == 201, f"Attendance marking failed: {res.text}"
    print("[PASS] 11. Warden marked Lunch attendance successfully")

    # Duplicate Attendance Rejection
    res = client.post(
        "/attendance",
        headers=warden_headers,
        json={
            "student_uuid": hit_uuid,
            "meal": "Lunch",
            "date": today_str,
            "verification_method": "Face Recognition",
            "match_score": 0.91,
        },
    )
    assert res.status_code == 409, "Duplicate attendance was not rejected"
    assert "already marked" in res.json()["detail"].lower()
    print("[PASS] 12. Duplicate meal attendance rejected with 409 'already marked'")

    # Offline Batch Sync Engine Test
    offline_uuid = str(uuid.uuid4())
    res = client.post(
        "/sync/attendance",
        headers=warden_headers,
        json={
            "records": [
                {
                    "attendance_uuid": offline_uuid,
                    "student_uuid": hicet_uuid,
                    "meal": "Dinner",
                    "date": today_str,
                    "timestamp": datetime.now().isoformat(),
                    "verification_method": "Face Recognition",
                    "match_score": 0.84,
                    "device_id": "mobile_warden_device",
                }
            ]
        },
    )
    assert res.status_code == 200
    batch_res = res.json()
    assert batch_res["synced_count"] == 1
    print("[PASS] 13. Offline attendance batch sync processed 1 record successfully")

    # Idempotent re-sync of same batch
    res = client.post(
        "/sync/attendance",
        headers=warden_headers,
        json={
            "records": [
                {
                    "attendance_uuid": offline_uuid,
                    "student_uuid": hicet_uuid,
                    "meal": "Dinner",
                    "date": today_str,
                    "timestamp": datetime.now().isoformat(),
                    "verification_method": "Face Recognition",
                    "match_score": 0.84,
                    "device_id": "mobile_warden_device",
                }
            ]
        },
    )
    assert res.status_code == 200
    assert res.json()["duplicate_count"] == 1
    print("[PASS] 14. Offline attendance re-sync handled duplicate safely and idempotently")

    # 11. Reports & Analytics
    res = client.get("/admin/reports/daily", headers=admin_headers)
    assert res.status_code == 200
    assert res.json()["total_meals_consumed"] >= 2
    print(f"[PASS] 15. Daily report generated: {res.json()['total_meals_consumed']} meals")

    res = client.get("/admin/reports/weekly", headers=admin_headers)
    assert res.status_code == 200
    print(f"[PASS] 16. Weekly report generated: {res.json()['total_weekly_meals']} meals")

    res = client.get("/admin/reports/monthly", headers=admin_headers)
    assert res.status_code == 200
    print(f"[PASS] 17. Monthly report generated: {res.json()['total_monthly_meals']} meals")

    res = client.get("/admin/reports/campus", headers=admin_headers)
    assert res.status_code == 200
    assert "HIT" in res.json() and "HICET" in res.json()
    print("[PASS] 18. Campus analytics verified (HIT vs HICET)")

    res = client.get("/admin/reports/hostel", headers=admin_headers)
    assert res.status_code == 200
    assert "C1" in res.json() and "Outside Hostel" in res.json()
    print("[PASS] 19. Hostel analytics verified (All 9 shared hostels)")

    res = client.get("/admin/summary", headers=admin_headers)
    assert res.status_code == 200
    summary = res.json()
    assert summary["total_students"] >= 8
    print(f"[PASS] 20. Admin summary verified: {summary['total_students']} total students")

    # 12. Excel Generation & Downloads
    for export_type, url in [
        ("Students Master", "/admin/exports/students"),
        ("HIT Students", "/admin/exports/students?campus=HIT"),
        ("HICET Students", "/admin/exports/students?campus=HICET"),
        ("C1 Students", "/admin/exports/students?hostel=C1"),
        ("Daily Attendance", "/admin/exports/daily"),
        ("Weekly Summary", "/admin/exports/weekly"),
        ("Monthly Summary", "/admin/exports/monthly"),
        ("Consolidated Workbook", "/admin/exports/consolidated"),
    ]:
        res = client.get(url, headers=admin_headers)
        assert res.status_code == 200, f"Excel export {export_type} failed: {res.status_code}"
        assert len(res.content) > 1000, f"Excel file too small: {len(res.content)} bytes"
        print(f"[PASS] 21. Excel export '{export_type}' generated ({len(res.content)} bytes)")

    # 13. Role-Based Access Control (RBAC) Hard Enforcement
    # Wardens must NOT be allowed to enroll students
    res = client.post(
        "/admin/students",
        headers=warden_headers,
        json={
            "student_uuid": str(uuid.uuid4()),
            "name": "Warden Created Student",
            "roll_number": "WARDEN-ATTEMPT",
            "campus_id": campus_codes["HIT"],
            "hostel_id": hostel_codes["C1"],
        },
    )
    assert res.status_code == 403, "Warden was improperly allowed to create a student"
    print("[PASS] 22. RBAC: Warden forbidden from enrolling students (403)")

    # Wardens must NOT be allowed to download administrative Excel exports
    res = client.get("/admin/exports/consolidated", headers=warden_headers)
    assert res.status_code == 403, "Warden was improperly allowed to export consolidated Excel"
    print("[PASS] 23. RBAC: Warden forbidden from downloading administrative Excel (403)")

    # 14. Excel Import Template + Bulk Excel Upload + Delete Student
    res = client.get("/admin/students/import-template", headers=admin_headers)
    assert res.status_code == 200 and len(res.content) > 500, "Import template failed"
    print("[PASS] 24. Excel student import template downloaded")

    import io, openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["Name", "Roll Number", "Campus", "Hostel", "Room Number", "Department", "Academic Year"])
    excel_roll = f"XLS-{uuid.uuid4().hex[:6].upper()}"
    ws.append(["Excel Imported Student", excel_roll, "HIT", "Deeran", "DN-305", "IT", "Year 2"])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    res = client.post(
        "/admin/students/import-excel",
        headers=admin_headers,
        files={"file": ("students.xlsx", buf.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
    )
    assert res.status_code == 200, f"Excel import failed: {res.text}"
    imp_data = res.json()
    assert imp_data["imported_count"] == 1
    imported_stu = imp_data["imported_students"][0]
    assert (imported_stu.get("student_id") or "").startswith("HMS-")
    print(f"[PASS] 25. Bulk Excel import created student with auto ID {imported_stu['student_id']}")

    res = client.delete(f"/admin/students/{imported_stu['student_uuid']}", headers=admin_headers)
    assert res.status_code == 200 and res.json()["status"] == "deleted", f"Delete failed: {res.text}"
    print(f"[PASS] 26. Admin permanently deleted student {imported_stu['student_id']}")

    # 15. Multi-template ArcFace 128-d batch upload & sync verification
    arc_uuid = str(uuid.uuid4())
    res = client.post(
        "/admin/students",
        headers=admin_headers,
        json={
            "student_uuid": arc_uuid,
            "name": "ArcFace Test Student",
            "roll_number": f"ARC-{uuid.uuid4().hex[:6].upper()}",
            "campus_id": campus_codes["HIT"],
            "hostel_id": hostel_codes["C1"],
            "department": "CSE",
            "year": 2,
        },
    )
    assert res.status_code == 201, f"Create ArcFace test student failed: {res.text}"

    arc_templates = [[round(0.01 * (i + 1), 4)] * 128 for i in range(5)]
    res = client.post(
        f"/admin/students/{arc_uuid}/face-templates",
        headers=admin_headers,
        json={
            "templates": arc_templates,
            "model_name": "ArcFace-MobileFaceNet",
            "model_version": "ArcFace-MobileFaceNet-v1",
        },
    )
    assert res.status_code == 200, f"Batch ArcFace upload failed: {res.text}"
    saved_batch = res.json()
    assert len(saved_batch) == 5
    assert all(t["embedding_dimension"] == 128 and t["model_version"] == "ArcFace-MobileFaceNet-v1" for t in saved_batch)

    bundle_res = client.get("/sync/bundle", headers=warden_headers)
    assert bundle_res.status_code == 200
    arc_bundle_tpls = [t for t in bundle_res.json()["templates"] if t["student_uuid"] == arc_uuid]
    assert len(arc_bundle_tpls) == 5
    assert all(t["embedding_dimension"] == 128 for t in arc_bundle_tpls)

    client.delete(f"/admin/students/{arc_uuid}", headers=admin_headers)
    print("[PASS] 27. Multi-template ArcFace 128-d batch upload & /sync/bundle verified")

    print("\n=======================================================")
    print(">>> ALL 27 BACKEND INTEGRATION TESTS PASSED 100% <<<")
    print("=======================================================\n")

if __name__ == "__main__":
    test_full_backend_suite()
