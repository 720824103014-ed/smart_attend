# SmartAttend — Hostel Food & Room Attendance System

## 1. What the project is

SmartAttend is a biometric attendance and dining-hall management system built for **Hindusthan Educational Institutions** across two campuses (**HIT** and **HICET**) and their shared hostels.

It consists of two active applications that work together over a local network or the internet:
- **Central Backend API (`projects/hostel_food_face_backend`)**: A Python FastAPI server backed by PostgreSQL that stores student profiles, facial-recognition embeddings, mess meal logs, room-inspection records, mismatch alerts, audit logs, and Excel exports.
- **Cross-Platform Client App (`projects/hostel_food_face_app_recovered`)**: A single Flutter app supporting:
  - **Windows Desktop (Admin Portal)** — used by college/hostel administrators to enroll students, capture 5-shot facial templates, import/export Excel sheets, manage mess wardens, view analytics, and resolve room-mismatch alerts.
  - **Android Mobile (Mess Warden & Room Warden Modes)** — used offline-first by mess wardens at dining halls (auto-scanning faces for Breakfast, Lunch, Snacks, and Dinner) and by room wardens during room inspections (rear-camera face checks for Hostel C2).

---

## 2. Features

### Admin Desktop Features
- **Student Management**: Create, search, filter (by campus/hostel), edit, activate/deactivate, and permanently delete student records, with auto-generated permanent IDs (`HMS-YYYY-NNNNNN`).
- **Bulk Excel Import**: Download a formatted `.xlsx` template and bulk-import students from `.xlsx`/`.xlsm` spreadsheets.
- **Face Enrollment & Re-Registration**: Desktop webcam capture with face-count and quality checks, extracting 5 aligned 128-dimensional ArcFace embeddings per student.
- **Mess Analytics & Live Logs**: View today's totals, meal-session breakdowns (Breakfast, Lunch, Snacks, Dinner), daily/weekly/monthly summaries, HIT vs. HICET comparisons, and per-hostel comparisons.
- **Excel Report Exports**: Download formatted `.xlsx` workbooks for all students, campus/hostel subsets, daily/weekly/monthly reports, meal-filtered logs, a multi-sheet Master Consolidated Workbook, and room attendance reports.
- **Warden Management & Audit Logs**: Create and list mess warden accounts scoped to specific hostels, monitor device sync records, and inspect administrative audit trails.
- **Room Attendance Administration (Hostel C2)**: Sync C2 floor/room allocations (`5xx`, `6xx`, `7xx` series), inspect room completion status, review room-mismatch / outside-hostel alerts, and approve room transfers.

### Mess Warden Mobile Features
- **Offline-First Face Verification**: Downloads active students, face templates, and today's meal logs into local SQLite (`GET /sync/bundle`), then verifies faces offline using on-device TFLite inference.
- **Duplicate Meal Prevention**: Blocks marking the same student twice for the same meal on the same date locally and on the server (`409` / unique constraint on `(student_uuid, date, meal)`).
- **Delta Sync & Offline Queue**: Syncs only changed students and face templates (`since=<last server_time>`) on screen open and manual refresh (full sync runs automatically on first launch or empty local DB). Offline meal logs are queued in SQLite and flushed to `POST /sync/attendance` every 15 seconds (and on manual sync) using idempotent `attendance_uuid`s, skipping uploads when signed out.
- **Manual Fallback**: Search cached students by name or roll number and mark attendance manually if face verification cannot proceed.

### Room Warden Mobile Features
- **Campus -> Hostel -> Floor -> Room Drill-Down**: View assigned students and verification progress per floor and room (currently configured for Hostel C2).
- **Mandatory Rear-Camera Inspection**: Enforces `CameraLensDirection.back` and verifies faces against locally cached templates during Night/Morning/Inspection sessions.
- **Mismatch & Anomaly Detection**: Flags students scanned in the wrong room (`PRESENT_MISMATCH`), `OUTSIDE_HOSTEL` students found inside a hostel room (`OUTSIDE_HOSTEL_FLAG`), cross-room duplicate scans in the same session window, room capacity overflows, and rejected unknown faces (`UNKNOWN_REJECTED`).
- **Offline Queue**: Stores room verification events in a separate Hive box (`room_attendance_queue`) when offline for manual sync via `POST /api/room-attendance/sync`.

---

## 3. Tech stack

| Layer | Technologies |
| :--- | :--- |
| **Backend API** | Python (`3.14.6` in `.venv`), FastAPI (`0.143.0`), Uvicorn (`0.54.0`), Pydantic (`2.14.0`) |
| **Backend Database & Migrations** | PostgreSQL (configs target port `5432`; PostgreSQL `18` referenced in logs/guides), SQLAlchemy (`2.1.4`), Psycopg (`3.3.6`), Alembic (`1.20.1`) |
| **Authentication & Security** | PyJWT (`2.15.1`, `HS256` bearer tokens), `pwdlib[argon2]` (`0.3.1` / `argon2-cffi`), `python-dotenv` (`1.2.4`) |
| **Reporting & Testing** | OpenPyXL (`3.1.5`), HTTPX (`0.28.1`), Pytest (`9.2.0` installed in `.venv`; not listed in `requirements.txt`) |
| **Frontend UI** | Flutter (`3.47.5`), Dart (`3.13.4`) |
| **On-Device Face ML** | `face_detection_tflite` (`6.10.1`, pulls `dartcv4` `2.3.1` OpenCV native assets), `flutter_litert` (`3.9.4`), `image` (`4.2.0`), bundled `arcface_mobilefacenet.tflite` (128-d) & `mobilefacenet.tflite` (192-d) |
| **Camera & Files (Client)** | `camera` (`0.12.1`), `camera_desktop` (`2.0.0`), `permission_handler` (`11.3.1`), `file_picker` (`13.4.1`) |
| **Client Persistence & Sync** | `drift` (`2.35.2`) / `drift_flutter` (`0.3.1`) / `sqlite3_flutter_libs`, `hive` (`2.2.3`) / `hive_flutter` (`1.1.0`), `flutter_secure_storage` (`11.2.0`), `http` (`1.6.0`), `uuid` (`4.5.1`) |

---

## 4. Folder structure

Note: `projects/hostel_food_face_backend` is initialized as a Git repository (ignoring `.env`, `.venv*`, `*.db`, and backup files). The parent workspace (`c:\develop`) still holds older inactive copies alongside the two active projects:

```text
c:\develop\
├── backups\
│   ├── hostel_attendance_before_postgres\   # Legacy SQLite-era backend & older Flutter copy
│   └── 2026-12-14_before_render_supabase\   # Backup before Render/Supabase setup
├── flutter\                                 # Local Flutter SDK installation (3.47.5)
├── pg.log                                   # Local PostgreSQL 18 startup log
└── projects\
    ├── hostel_food_face_backend\            # ACTIVE FastAPI + PostgreSQL backend (Git repo root)
    │   ├── .env.example                     # Safe template of environment variable names (no secrets)
    │   ├── .gitignore                       # Ignores .env, .venv*, *.db, caches, and *.before_* / *.backup
    │   ├── alembic\                         # Alembic migration environment & 0001_add_room_attendance_tables.py
    │   ├── alembic.ini                      # Alembic configuration
    │   ├── database_config.py               # Shared PostgreSQL URL builder (SSL required, pool 5/5)
    │   ├── main.py                          # FastAPI app, ORM models, auth, student/meal/report/export routes
    │   ├── migrate_db.py                    # Standalone idempotent PostgreSQL migration script
    │   ├── migrate_users_to_postgres.py     # One-time SQLite auth_users.db -> PostgreSQL migration helper
    │   ├── render.yaml                      # Render Blueprint config (Python 3.14.6, /health, sync: false secrets)
    │   ├── reports_excel.py                 # OpenPyXL Excel workbook generators & import template
    │   ├── requirements.txt                 # Python dependencies
    │   ├── room_attendance.py               # Independent Room Attendance ORM models & /api/room-attendance router
    │   ├── test_backend.py                  # Mess backend integration tests (reads passwords from env vars)
    │   └── test_room_attendance.py          # Room attendance integration tests (reads passwords from env vars)
    │
    ├── hostel_food_face_app_recovered\      # ACTIVE Flutter Windows & Android client
    │   ├── android\                         # Android Gradle project & manifests
    │   ├── assets\models\                   # Bundled TFLite models (arcface_mobilefacenet.tflite, mobilefacenet.tflite)
    │   ├── lib\
    │   │   ├── main.dart                    # App entry point, Hive init, SyncService startup, role routing
    │   │   ├── face_embedding_service.dart  # Face alignment, quality gate, TFLite embeddings, 3-outcome matcher
    │   │   ├── database\
    │   │   │   ├── app_database.dart        # Drift SQLite schema (Students, MealLogs) & queries
    │   │   │   └── app_database.g.dart      # Drift generated code
    │   │   ├── screens\
    │   │   │   ├── login_screen.dart                # Admin / Mess Warden login + server URL settings dialog
    │   │   │   ├── admin_dashboard_screen.dart      # 16-module Windows desktop admin portal
    │   │   │   ├── admin_room_attendance_view.dart  # C2 room inspection monitor & mismatch resolution UI
    │   │   │   ├── warden_verification_screen.dart  # Mess warden auto-scan face verification + manual fallback
    │   │   │   ├── room_login_screen.dart           # Room warden login screen
    │   │   │   ├── room_warden_dashboard_screen.dart# Campus/Hostel/Floor/Room browser for room wardens
    │   │   │   └── room_attendance_scan_screen.dart # Rear-camera room attendance verification screen
    │   │   ├── services\
    │   │   │   ├── api_service.dart                 # REST client for auth, students, meals, analytics, exports
    │   │   │   ├── sync_service.dart                # Mess SQLite cache, 15s offline flush timer, syncDown
    │   │   │   ├── room_attendance_api_service.dart # REST client for /api/room-attendance/* endpoints
    │   │   │   ├── room_sync_service.dart           # Hive offline queue (room_attendance_queue)
    │   │   │   ├── face_recognition_service.dart    # Unused/minimal MobileFaceNet loader
    │   │   │   └── local_database_service.dart      # Legacy Drift helper used by unused screens
    │   │   └── *.dart / *.backup            # Legacy unused screens (dashboard_screen.dart, verification_screen.dart, etc.)
    │   ├── test\                            # ArcFace inference unit test & widget smoke test
    │   └── windows\                         # Windows C++ Flutter runner
    │
    └── [older copies & archives]            # 111\, hostel_food_face_app*, *_update_patch\, *.zip (inactive backups)
```

---

## 5. How to run it locally, step by step

### Prerequisites
- **PostgreSQL** running locally (configured for host `localhost`, port `5432`) with a database and user created matching your `.env` credentials.
- **Python 3.14+** (verified working with `.venv` on Python `3.14.6`; exact minimum Python version is **Unconfirmed**, though `3.10+` syntax is used).
- **Flutter `3.47.5+` / Dart `3.13.4+`**.
- **For Windows Desktop build**: Visual Studio with the **Desktop development with C++** workload and Windows Camera permissions enabled.
- **For Android build**: Android SDK (Gradle wrapper `9.3.1`, AGP `9.1.0`, Kotlin `2.2.20`, Java `17`) and an Android device or emulator with camera access.

### Step 1: Configure PostgreSQL and Backend environment
1. Use either a **Supabase Postgres Session pooler** URI (recommended for Render, port `5432`, SSL required) or a local PostgreSQL server with SSL enabled.
2. Copy `.env.example` to `projects\hostel_food_face_backend\.env` and fill in real values (see Section 6). The backend **refuses to start** if `JWT_SECRET`, database settings, or any seeded account password (`ADMIN_PASSWORD`, `WARDEN_PASSWORD`, `ROOM_WARDEN_PASSWORD`) is missing.

### Step 2: Set up and run the FastAPI Backend
```powershell
cd C:\develop\projects\hostel_food_face_backend

# Create/activate virtual environment (if not already present)
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# Install dependencies
pip install -r requirements.txt

# Optional: run schema migrations explicitly
python migrate_db.py
alembic upgrade head

# Start the API server (0.0.0.0 exposes it on LAN for Android phones)
uvicorn main:app --host 0.0.0.0 --port 8000 --reload
```
- On startup, FastAPI automatically creates missing tables/columns and seeds campuses (`HIT`, `HICET`), 10 hostels (`C1`–`C3`, `NORMAL`, `DELUXE`, `ULTRA_DELUXE`, `DEERAN`, `NAKSATHRA`, `JANSI`, `OUTSIDE_HOSTEL`), Hostel `C2` floor/room allocations, and initial `admin`, `warden`, and `room_warden` accounts.
- Verify the API is live at `http://127.0.0.1:8000/health` and interactive Swagger docs at `http://127.0.0.1:8000/docs`.

### Step 3: Run the Flutter Client (Windows Admin or Android Warden)
```powershell
cd C:\develop\projects\hostel_food_face_app_recovered
flutter pub get
```

- **Run Windows Desktop Admin App** (connects to `http://127.0.0.1:8000` by default):
  ```powershell
  flutter run -d windows
  ```
- **Run Android Warden App (physical phone on same Wi-Fi)**:
  1. Ensure Windows Firewall allows inbound TCP on port `8000`.
  2. Find your PC's LAN IPv4 address (`ipconfig`) and launch with `--dart-define`:
     ```powershell
     flutter run -d <android-device-id> --dart-define=HOSTEL_API_URL=http://<YOUR_PC_IP>:8000
     ```
     (Or change the URL inside the app via the server settings icon on the login screen; USB debugging can also use `adb reverse tcp:8000 tcp:8000` with `http://127.0.0.1:8000`.)
- **Run Android Emulator**:
  ```powershell
  flutter run -d <emulator-id> --dart-define=HOSTEL_API_URL=http://10.0.2.2:8000
  ```

### Step 4: Run Tests (Optional)
- **Flutter tests** (from `hostel_food_face_app_recovered`):
  ```powershell
  flutter test
  ```
- **Backend integration tests** (WARNING: `test_backend.py` and `test_room_attendance.py` write directly to the PostgreSQL database configured in `.env`, and `test_backend.py` leaves synthetic test students/meal logs in the database; only run against a non-production/disposable DB):
  ```powershell
  cd C:\develop\projects\hostel_food_face_backend
  .\.venv\Scripts\python.exe test_backend.py
  .\.venv\Scripts\pytest.exe test_room_attendance.py
  ```

---

## 6. Environment variables: names and purpose only, never real values

### Backend (`projects\hostel_food_face_backend\.env` or Render Environment)

Provide **either** `DATABASE_URL` (recommended for Render + Supabase Session Pooler) **or** the discrete `DB_USER`, `DB_PASSWORD`, and `DB_NAME` variables.

| Variable | Required? | Default in Code | Purpose |
| :--- | :--- | :--- | :--- |
| `DATABASE_URL` | Yes (Option A) | None | Full PostgreSQL URI (auto-normalized to `postgresql+psycopg://` with SSL enforced) |
| `DB_USER` | Yes (Option B) | None | PostgreSQL username (used when `DATABASE_URL` is not set) |
| `DB_PASSWORD` | Yes (Option B) | None | PostgreSQL password (used when `DATABASE_URL` is not set) |
| `DB_NAME` | Yes (Option B) | None | PostgreSQL database name (used when `DATABASE_URL` is not set) |
| `DB_HOST` | No (Option B) | `localhost` | PostgreSQL server hostname |
| `DB_PORT` | No (Option B) | `5432` | PostgreSQL server port |
| `DB_SSLMODE` | No | `require` | SSL mode enforced on DB connections (`require`, `verify-ca`, or `verify-full`; insecure modes rejected) |
| `JWT_SECRET` | **Yes** | None (startup fails if missing) | Secret key (>= 32 chars) used to sign and verify JWT access tokens |
| `JWT_ALGORITHM` | No | `HS256` | JWT signing algorithm (must be `HS256`) |
| `ACCESS_TOKEN_MINUTES` | No | `480` | JWT bearer token lifetime in minutes (must be > 0) |
| `ADMIN_USERNAME` | No | `admin` | Initial admin username seeded at startup if absent (cannot be blank) |
| `ADMIN_PASSWORD` | **Yes** | None (startup fails if missing) | Initial admin password seeded at startup |
| `WARDEN_USERNAME` | No | `warden1` | Initial mess warden username seeded at startup if absent (cannot be blank) |
| `WARDEN_PASSWORD` | **Yes** | None (startup fails if missing) | Initial mess warden password seeded at startup |
| `ROOM_WARDEN_USERNAME` | No | `room_warden1` | Initial room warden username seeded at startup if absent (cannot be blank) |
| `ROOM_WARDEN_PASSWORD` | **Yes** | None (startup fails if missing) | Initial room warden password seeded at startup |
| `WARDEN_HOSTEL_ID` | Legacy / Unused | N/A | Ignored by current `main.py` (which seeds `warden1` to hostel `C1`) |

### Flutter Client (`--dart-define`)

| Variable | Required? | Default in Code | Purpose |
| :--- | :--- | :--- | :--- |
| `HOSTEL_API_URL` | No | `http://127.0.0.1:8000` (desktop/web) or hardcoded LAN IP `http://10.63.134.21:8000` (Android) | Compile-time default base URL for FastAPI (set to your `https://<service>.onrender.com` URL for cloud deployment); can also be overridden at runtime via the Login screen's Server Connection dialog |

---

## 7. Deployment info

- **Build & Start Commands**:
  - **Backend on Render (Blueprint: `render.yaml`)**:
    - Plan / Runtime: `free`, Python `3.14.6`, health check path `/health`
    - Build: `pip install -r requirements.txt`
    - Start: `uvicorn main:app --host 0.0.0.0 --port $PORT`
    - All secrets (`DATABASE_URL`, `JWT_SECRET`, seeded account usernames/passwords) use `sync: false` and must be entered in the Render Dashboard.
    - Note: Render's free web service sleeps after inactivity; the Flutter client waits **`100s`** on API requests (`120s` for Excel imports/exports) to allow cold starts.
  - **Backend Local**:
    - Migrate: `alembic upgrade head` (and/or `python migrate_db.py` when upgrading legacy schemas)
    - Start: `uvicorn main:app --host 0.0.0.0 --port 8000`
  - **Windows Desktop Client**:
    - Build: `flutter build windows --release --dart-define=HOSTEL_API_URL=https://<your-render-service>.onrender.com` (produces `build\windows\x64\runner\Release\hostel_food_face_app.exe` + runtime DLLs/data folder)
  - **Android Client**:
    - Build: `flutter build apk --release --dart-define=HOSTEL_API_URL=https://<your-render-service>.onrender.com` (produces `build\app\outputs\flutter-apk\app-release.apk`)
    - Note: `release` build in `android\app\build.gradle.kts` currently uses debug signing; configure a proper release keystore before distributing outside testing.
  - **iOS / macOS / Linux / Web**: Boilerplate Flutter folders exist in `hostel_food_face_app_recovered`, **Unconfirmed** whether builds or camera/TFLite plugins work on those platforms.
- **Ports**:
  - Render Web Service: dynamic **`$PORT`** (Render terminates TLS/HTTPS publicly).
  - Local FastAPI / Uvicorn HTTP API: **`8000`**.
  - PostgreSQL / Supabase Session Pooler: **`5432`** (SSL required).
- **Runtime Versions** (observed in workspace):
  - Python **`3.14.6`** (pinned in `render.yaml` and backend `.venv`), FastAPI `0.143.0`, Uvicorn `0.54.0`, SQLAlchemy `2.1.4`, Psycopg `3.3.6`, Alembic `1.20.1`.
  - Flutter **`3.47.5`**, Dart **`3.13.4`**, Gradle **`9.3.1`**, Android Gradle Plugin **`9.1.0`**, Kotlin **`2.2.20`**, Java **`17`**.
  - PostgreSQL **`18`** referenced in `pg.log` and `DEPLOYMENT_GUIDE.md` (active local server binary/patch version and Supabase Postgres version **Unconfirmed**).
- **Database**:
  - **Server**: PostgreSQL (Supabase Session Pooler recommended for Render; `sslmode=require` enforced) with 16 tables across mess (`campuses`, `hostels`, `users`, `students`, `face_templates`, `meal_logs`, `devices`, `audit_logs`) and room attendance (`hostel_campus_configs`, `hostel_floors`, `hostel_rooms`, `student_room_assignments`, `room_attendance_sessions`, `room_attendance_records`, `room_mismatch_alerts`, `room_attendance_audit_logs`). Connection pool size: **`5`**, `max_overflow=5`, `pool_recycle=300`, `pool_pre_ping=True`.
  - **Client**: Drift SQLite (`hostel_food_database`), Hive boxes (`students`, `meal_logs`, `offline_attendance_queue`, `sync_meta`, `room_attendance_queue`), and OS-backed `flutter_secure_storage`.
- **File Storage**:
  - **Backend**: No persistent user-uploaded files or student photos are stored on disk. Face templates are stored as JSON float arrays in PostgreSQL (`face_templates.embedding`), and Excel files are processed/generated in memory (`io.BytesIO`).
  - **Client**: Bundled TFLite model assets (`assets/models/`, `8.80 MB`), local SQLite/Hive files in app data, temporary camera captures during face scans, and exported `.xlsx` reports saved to Downloads/Documents.
- **Background Jobs & WebSockets**:
  - **WebSockets**: None. All client-server communication uses HTTP REST.
  - **Server-side background jobs**: None (only FastAPI `lifespan` initialization on startup).
  - **Client-side background timers**: `SyncService` runs a 15-second `Timer.periodic` solely to flush unsynced offline mess meal logs when signed in and queued rows exist. Student/template downloads run only on app/screen open and manual refresh (using delta `since` sync). `RoomSyncService` has no automatic timer (manual sync only).
- **Rough Memory & Disk Needs**:
  - **Disk (measured in workspace)**:
    - Backend source + migrations: `~0.24 MB` (`~158 MB` including `.venv` and `.venv-1`).
    - Flutter app source + TFLite models: `~20 MB` (`assets/models` = `8.80 MB`), expanding to **`~8.9 GB`** (`9,091 MB`) on the build machine after `dartcv4`/OpenCV native build artifacts (`.dart_tool/` = `~5.1 GB`) and Windows/Android `build/` outputs (`~3.4 GB`).
    - Compiled Windows Release bundle: `~121 MB`. Compiled Android debug APK: `~256 MB` (release APK size **Unconfirmed**).
  - **Memory**:
    - Android Gradle builds are configured with `-Xmx8G` and `-XX:MaxMetaspaceSize=4G` (`android/gradle.properties`), so build machines should have at least 12–16 GB RAM.
    - Runtime RAM for Uvicorn, PostgreSQL, and the Flutter apps is **Unconfirmed** (Render free tier memory limits apply).
- **Paid Services**:
  - **None required**. Render and Supabase both offer free tiers, all dependencies are open-source, and face detection/recognition, database storage, and Excel exports run without paid third-party SaaS APIs.

---

## 8. Known problems

1. **Security & Transport Hardening Still Needed**:
   - Plaintext passwords/secrets remain outside backend Git tracking in local `.env` files, backup folders, and `hostel_food_face_app_recovered/DEPLOYMENT_GUIDE.md` (which should be rotated before production use).
   - `main.py` still enables `CORSMiddleware` with `allow_origins=["*"]` and `allow_credentials=True`.
   - Android keeps `android:usesCleartextTraffic="true"` and defaults to plain `http://` with a hardcoded LAN IP (`10.63.134.21`) when `HOSTEL_API_URL` is not set; release APKs still use the debug signing config.
2. **Legacy 192-d vs. ArcFace 128-d Lockout Bug**:
   - Both `WardenVerificationScreen` and `RoomAttendanceScanScreen` decide whether to run 128-d ArcFace or 192-d MobileFaceNet via `cached.any((s) => s.hasArcFace)`. As soon as any one student has a 128-d ArcFace template, the app runs only 128-d inference and can no longer match any student who only has a legacy 192-d template.
3. **Incomplete Hostel Rename Migration (Legacy `A`–`E` References)**:
   - `main.py` renamed hostels `A`–`E` to `C1`, `C2`, `C3`, `NORMAL`, `DELUXE`, `ULTRA_DELUXE`, `DEERAN`, `NAKSATHRA`, `JANSI`, `OUTSIDE_HOSTEL`, but `daily_report` and `weekly_report` still pre-seed `hostel_breakdown`/`hostel_counts` with `A`–`E` and default missing hostels to `"A"`.
   - `POST /admin/students/import-excel` defaults blank Hostel cells to `"A"`, which fails with `Unknown hostel 'A'`.
   - Admin UI labels and `test_backend.py` still refer to "9 common hostels" or "Hostels A–E" despite 10 hostel records existing.
4. **Broken / Unwired Endpoints & UI Gaps**:
   - `ApiService.getYearlyReport(int year)` actually calls `/admin/reports/monthly?year=$year&month=12` (returning only December rather than a yearly report).
   - `monthly_report` and `export_monthly_excel` default to `year=2026, month=11` instead of the current year and month.
   - `room_attendance.py` defines `RoomWardenCreate` with no API endpoint to create or manage `room_warden` accounts; Admin Warden Management only manages `warden` (mess) accounts and exposes no UI for the backend's `PATCH /admin/wardens/{warden_id}` endpoint.
   - `POST /devices/register` exists on the backend, but the Flutter client never calls it, leaving Admin Dashboard's Device Synchronization Monitor empty.
   - `WARDEN_HOSTEL_ID` in `.env` is ignored by `main.py`.
   - Room attendance is only seeded/configured for Hostel `C2` (`5xx`/`6xx`/`7xx` rooms); no admin API/UI exists to configure floors/rooms for other hostels.
   - `GET /sync/students`, `/sync/face-templates`, and `/sync/bundle` do not filter by `hostel_id` for wardens, downloading all active students/templates across all hostels to every warden device.
5. **Room Attendance Offline & UX Gaps**:
   - `RoomSyncService` has no background auto-flush timer (offline room events only upload on manual sync).
   - When offline (`_sessionId == null`), `RoomAttendanceScanScreen` does not queue `Unknown Rejected` scans and displays `0` counts in the end-of-session dialog.
   - Room attendance only supports rear-camera face scanning (no manual fallback, and fails on devices without a rear camera such as laptops).
   - `RoomLoginScreen` has no button to open the Server Connection settings dialog (must be configured on the Mess Login screen first).
6. **Fragmented Client Storage, Unused Legacy Code & Unmerged Patches**:
   - The Flutter app mixes Drift SQLite, 5 Hive boxes (including `offline_attendance_queue`, which is opened in `main.dart` but unused), and `flutter_secure_storage`.
   - Hard-deleted students on the backend are not automatically removed locally during delta sync (soft-deactivating via `is_active = false` is propagated); pass `fullSync: true` if hard deletions need clearing on a device.
   - Unused legacy screens (`dashboard_screen.dart`, `verification_screen.dart`, `attendance_reports_screen.dart`, `manual_attendance_screen.dart`, `database_test_screen.dart`) and `.backup` files remain in `lib/`.
   - `hostel_food_face_app_recovered/android/app/build.gradle.kts` still uses `minSdk = flutter.minSdkVersion` instead of `minSdk = 26` found in `projects/hostel_food_face_app_update_patch/`.
7. **Backend Test & Migration Hygiene**:
   - `test_backend.py` and `test_room_attendance.py` execute against the live `.env` PostgreSQL database rather than an isolated test DB, and `test_backend.py` leaves synthetic students and meal logs behind.
   - `main.py`'s `ensure_schema_columns()` runs PostgreSQL-specific `ALTER TABLE ... ADD COLUMN IF NOT EXISTS` DDL on startup outside Alembic, and `alembic/` only tracks `0001_add_room_attendance_tables.py`.
   - `pytest` is not listed in `requirements.txt`.
   - The Flutter app folder is still not tracked in Git and retains a `2.5 MB` `flutter_error_log.txt` showing past Android build failures.
