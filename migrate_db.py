from sqlalchemy import text

from database_config import build_database_config, create_app_engine

DATABASE_URL, DB_SSLMODE = build_database_config()
engine = create_app_engine(DATABASE_URL, DB_SSLMODE)

def run_migrations():
    with engine.begin() as conn:
        print("Starting PostgreSQL safe migration...")

        # 1. campuses
        conn.execute(text("""
            CREATE TABLE IF NOT EXISTS campuses (
                id SERIAL PRIMARY KEY,
                campus_code VARCHAR(20) UNIQUE NOT NULL,
                campus_name VARCHAR(150) NOT NULL
            );
        """))
        
        # Seed campuses
        conn.execute(text("""
            INSERT INTO campuses (campus_code, campus_name)
            VALUES 
                ('HIT', 'Hindusthan Institute of Technology'),
                ('HICET', 'Hindusthan College of Engineering and Technology')
            ON CONFLICT (campus_code) DO NOTHING;
        """))

        # 2. hostels (9 common shared hostels across both campuses)
        conn.execute(text("""
            CREATE TABLE IF NOT EXISTS hostels (
                id SERIAL PRIMARY KEY,
                hostel_code VARCHAR(20) UNIQUE NOT NULL,
                hostel_name VARCHAR(100) NOT NULL,
                is_active BOOLEAN DEFAULT TRUE NOT NULL
            );
        """))

        # Rename legacy A-E rows in place to preserve student/warden/meal_log foreign keys
        for old_code, new_code, new_name in [
            ("A", "C1", "C1"),
            ("B", "C2", "C2"),
            ("C", "C3", "C3"),
            ("D", "NORMAL", "Normal"),
            ("E", "DELUXE", "Deluxe"),
        ]:
            conn.execute(
                text("""
                    UPDATE hostels
                    SET hostel_code = :new_code, hostel_name = :new_name
                    WHERE hostel_code = :old_code
                      AND NOT EXISTS (SELECT 1 FROM hostels WHERE hostel_code = :new_code);
                """),
                {"old_code": old_code, "new_code": new_code, "new_name": new_name},
            )

        # Seed all 9 common hostels
        conn.execute(text("""
            INSERT INTO hostels (hostel_code, hostel_name, is_active)
            VALUES 
                ('C1', 'C1', TRUE),
                ('C2', 'C2', TRUE),
                ('C3', 'C3', TRUE),
                ('NORMAL', 'Normal', TRUE),
                ('DELUXE', 'Deluxe', TRUE),
                ('ULTRA_DELUXE', 'Ultra Deluxe', TRUE),
                ('DEERAN', 'Deeran', TRUE),
                ('NAKSATHRA', 'Naksathra', TRUE),
                ('JANSI', 'Jansi', TRUE),
                ('OUTSIDE_HOSTEL', 'Outside Hostel', TRUE)
            ON CONFLICT (hostel_code) DO UPDATE SET hostel_name = EXCLUDED.hostel_name;
        """))

        # 3. Update students table non-destructively
        conn.execute(text("""
            ALTER TABLE students 
            ADD COLUMN IF NOT EXISTS student_id VARCHAR(32),
            ADD COLUMN IF NOT EXISTS campus_id INTEGER REFERENCES campuses(id),
            ADD COLUMN IF NOT EXISTS room_number VARCHAR(50),
            ADD COLUMN IF NOT EXISTS academic_year VARCHAR(20),
            ADD COLUMN IF NOT EXISTS registration_date DATE DEFAULT CURRENT_DATE,
            ADD COLUMN IF NOT EXISTS is_active BOOLEAN DEFAULT TRUE NOT NULL,
            ADD COLUMN IF NOT EXISTS updated_at TIMESTAMPTZ DEFAULT NOW();
            CREATE UNIQUE INDEX IF NOT EXISTS ix_students_student_id ON students(student_id);
        """))

        # Populate legacy student college -> campus_id
        conn.execute(text("""
            UPDATE students 
            SET campus_id = (SELECT id FROM campuses WHERE campus_code = 'HIT')
            WHERE campus_id IS NULL AND (college ILIKE '%HIT%' OR college ILIKE '%College A%');
        """))
        conn.execute(text("""
            UPDATE students 
            SET campus_id = (SELECT id FROM campuses WHERE campus_code = 'HICET')
            WHERE campus_id IS NULL AND (college ILIKE '%HICET%' OR college ILIKE '%College B%');
        """))
        # Default any remaining to HIT
        conn.execute(text("""
            UPDATE students 
            SET campus_id = (SELECT id FROM campuses WHERE campus_code = 'HIT')
            WHERE campus_id IS NULL;
        """))

        # Update academic_year if null
        conn.execute(text("""
            UPDATE students
            SET academic_year = 'Year ' || year
            WHERE academic_year IS NULL AND year IS NOT NULL;
        """))
        conn.execute(text("""
            UPDATE students
            SET academic_year = 'Year 1'
            WHERE academic_year IS NULL;
        """))

        # 4. face_templates table
        conn.execute(text("""
            CREATE TABLE IF NOT EXISTS face_templates (
                id SERIAL PRIMARY KEY,
                student_uuid VARCHAR(36) UNIQUE NOT NULL REFERENCES students(student_uuid) ON DELETE CASCADE,
                model_name VARCHAR(50) DEFAULT 'MobileFaceNet' NOT NULL,
                model_version VARCHAR(20) DEFAULT '1.0' NOT NULL,
                embedding TEXT NOT NULL,
                embedding_dimension INTEGER DEFAULT 192 NOT NULL,
                created_at TIMESTAMPTZ DEFAULT NOW() NOT NULL,
                updated_at TIMESTAMPTZ DEFAULT NOW() NOT NULL
            );
            CREATE INDEX IF NOT EXISTS ix_face_templates_student_uuid ON face_templates(student_uuid);
        """))

        # 5. Update meal_logs (attendance) table non-destructively
        conn.execute(text("""
            ALTER TABLE meal_logs
            ADD COLUMN IF NOT EXISTS attendance_uuid VARCHAR(36) UNIQUE,
            ADD COLUMN IF NOT EXISTS campus_id INTEGER REFERENCES campuses(id),
            ADD COLUMN IF NOT EXISTS hostel_id INTEGER REFERENCES hostels(id),
            ADD COLUMN IF NOT EXISTS recorded_by INTEGER REFERENCES users(id),
            ADD COLUMN IF NOT EXISTS device_id VARCHAR(50),
            ADD COLUMN IF NOT EXISTS sync_received_at TIMESTAMPTZ DEFAULT NOW();
        """))

        # Populate attendance_uuid for existing records
        conn.execute(text("""
            UPDATE meal_logs
            SET attendance_uuid = gen_random_uuid()::text
            WHERE attendance_uuid IS NULL;
        """))

        # Backfill campus_id & hostel_id on existing meal_logs from students table
        conn.execute(text("""
            UPDATE meal_logs m
            SET campus_id = s.campus_id,
                hostel_id = s.hostel_id
            FROM students s
            WHERE m.student_uuid = s.student_uuid
              AND (m.campus_id IS NULL OR m.hostel_id IS NULL);
        """))

        # 6. devices table
        conn.execute(text("""
            CREATE TABLE IF NOT EXISTS devices (
                id SERIAL PRIMARY KEY,
                device_uuid VARCHAR(64) UNIQUE NOT NULL,
                device_name VARCHAR(100) NOT NULL,
                assigned_warden INTEGER REFERENCES users(id),
                last_sync_at TIMESTAMPTZ,
                is_active BOOLEAN DEFAULT TRUE NOT NULL
            );
        """))

        # 7. audit_logs table
        conn.execute(text("""
            CREATE TABLE IF NOT EXISTS audit_logs (
                id SERIAL PRIMARY KEY,
                user_id INTEGER REFERENCES users(id),
                action VARCHAR(100) NOT NULL,
                entity_type VARCHAR(50) NOT NULL,
                entity_id VARCHAR(50),
                details TEXT,
                timestamp TIMESTAMPTZ DEFAULT NOW() NOT NULL
            );
            CREATE INDEX IF NOT EXISTS ix_audit_logs_timestamp ON audit_logs(timestamp DESC);
        """))

        print("PostgreSQL migrations completed successfully!")

if __name__ == "__main__":
    run_migrations()
