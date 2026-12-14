"""Add independent room attendance tables (additive only)

Revision ID: 0001_room_attendance
Revises:
Create Date: 2026-12-13
"""
from typing import Sequence, Union

from alembic import op
import sqlalchemy as sa


revision: str = "0001_room_attendance"
down_revision: Union[str, Sequence[str], None] = None
branch_labels: Union[str, Sequence[str], None] = None
depends_on: Union[str, Sequence[str], None] = None

ROOM_TABLES = [
    "hostel_campus_configs",
    "hostel_floors",
    "hostel_rooms",
    "student_room_assignments",
    "room_attendance_sessions",
    "room_attendance_records",
    "room_mismatch_alerts",
    "room_attendance_audit_logs",
]


def upgrade() -> None:
    bind = op.get_bind()
    inspector = sa.inspect(bind)
    existing = set(inspector.get_table_names())

    import main as app_main

    for tname in ROOM_TABLES:
        if tname not in existing and tname in app_main.Base.metadata.tables:
            app_main.Base.metadata.tables[tname].create(bind=bind, checkfirst=True)


def downgrade() -> None:
    bind = op.get_bind()
    import main as app_main

    for tname in reversed(ROOM_TABLES):
        if tname in app_main.Base.metadata.tables:
            app_main.Base.metadata.tables[tname].drop(bind=bind, checkfirst=True)
