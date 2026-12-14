import io
from datetime import date, datetime, timezone
from typing import Annotated, Any, Dict, List, Literal, Optional
from uuid import uuid4

import openpyxl
from openpyxl.styles import Font, PatternFill
from fastapi import APIRouter, Depends, HTTPException, Query, Response
from pydantic import BaseModel, Field
from sqlalchemy import (
    Boolean,
    Date,
    DateTime,
    Float,
    ForeignKey,
    Index,
    Integer,
    String,
    Text,
    UniqueConstraint,
    func,
    select,
    text,
)
from sqlalchemy.orm import Mapped, Session, mapped_column

# ==================================================
# ROOM ATTENDANCE MODULE (INDEPENDENT FROM MESS)
# ==================================================

router = APIRouter(prefix="/api/room-attendance", tags=["Room Attendance"])


def init_room_models(Base, Campus, Hostel, StudentRecord, User, get_db, require_roles):
    """
    Registers all Room Attendance SQLAlchemy models onto the shared Base,
    and binds the router endpoints using the shared auth & DB dependencies.
    """

    class HostelCampusConfig(Base):
        __tablename__ = "hostel_campus_configs"
        __table_args__ = (
            UniqueConstraint("hostel_id", "campus_id", name="uq_hostel_campus_cfg"),
        )

        id: Mapped[int] = mapped_column(Integer, primary_key=True)
        hostel_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostels.id", ondelete="CASCADE"), index=True, nullable=False
        )
        campus_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("campuses.id", ondelete="CASCADE"), index=True, nullable=False
        )
        room_attendance_enabled: Mapped[bool] = mapped_column(Boolean, default=False, nullable=False)
        is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)
        created_at: Mapped[datetime] = mapped_column(
            DateTime(timezone=True), default=lambda: datetime.now(timezone.utc), nullable=False
        )

    class HostelFloor(Base):
        __tablename__ = "hostel_floors"
        __table_args__ = (
            UniqueConstraint("hostel_id", "floor_number", name="uq_hostel_floor_number"),
        )

        id: Mapped[int] = mapped_column(Integer, primary_key=True)
        hostel_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostels.id", ondelete="CASCADE"), index=True, nullable=False
        )
        floor_name: Mapped[str] = mapped_column(String(80), nullable=False)
        floor_number: Mapped[int] = mapped_column(Integer, nullable=False)
        room_series_prefix: Mapped[str] = mapped_column(String(16), nullable=False)
        is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)

    class HostelRoom(Base):
        __tablename__ = "hostel_rooms"
        __table_args__ = (
            UniqueConstraint("hostel_id", "room_number", name="uq_hostel_room_number"),
            Index("ix_hostel_rooms_hostel_floor", "hostel_id", "floor_id"),
        )

        id: Mapped[int] = mapped_column(Integer, primary_key=True)
        hostel_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostels.id", ondelete="CASCADE"), index=True, nullable=False
        )
        floor_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostel_floors.id", ondelete="CASCADE"), index=True, nullable=False
        )
        room_number: Mapped[str] = mapped_column(String(32), index=True, nullable=False)
        room_capacity: Mapped[int] = mapped_column(Integer, default=4, nullable=False)
        is_active: Mapped[bool] = mapped_column(Boolean, default=True, nullable=False)

    class StudentRoomAssignment(Base):
        __tablename__ = "student_room_assignments"
        __table_args__ = (
            Index("ix_sra_hostel_floor_room_status", "hostel_id", "floor_id", "room_id", "allocation_status"),
        )

        id: Mapped[int] = mapped_column(Integer, primary_key=True)
        student_uuid: Mapped[str] = mapped_column(
            String(36), ForeignKey("students.student_uuid", ondelete="CASCADE"), index=True, nullable=False
        )
        hostel_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostels.id", ondelete="CASCADE"), index=True, nullable=False
        )
        floor_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostel_floors.id", ondelete="CASCADE"), index=True, nullable=False
        )
        room_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostel_rooms.id", ondelete="CASCADE"), index=True, nullable=False
        )
        allocation_start_date: Mapped[date] = mapped_column(Date, default=date.today, nullable=False)
        allocation_end_date: Mapped[Optional[date]] = mapped_column(Date, nullable=True)
        allocation_status: Mapped[str] = mapped_column(String(30), default="Active", index=True, nullable=False)
        created_by: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
        created_at: Mapped[datetime] = mapped_column(
            DateTime(timezone=True), default=lambda: datetime.now(timezone.utc), nullable=False
        )

    class RoomAttendanceSession(Base):
        __tablename__ = "room_attendance_sessions"
        __table_args__ = (
            Index("ix_ras_hostel_floor_room_date", "hostel_id", "floor_id", "room_id", "session_date"),
        )

        id: Mapped[int] = mapped_column(Integer, primary_key=True)
        session_uuid: Mapped[str] = mapped_column(
            String(36), unique=True, index=True, default=lambda: str(uuid4()), nullable=False
        )
        hostel_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostels.id", ondelete="CASCADE"), index=True, nullable=False
        )
        floor_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostel_floors.id", ondelete="CASCADE"), index=True, nullable=False
        )
        room_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostel_rooms.id", ondelete="CASCADE"), index=True, nullable=False
        )
        session_date: Mapped[date] = mapped_column(Date, default=date.today, index=True, nullable=False)
        session_type: Mapped[str] = mapped_column(String(30), default="Night", nullable=False)
        started_by: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
        started_at: Mapped[datetime] = mapped_column(
            DateTime(timezone=True), default=lambda: datetime.now(timezone.utc), nullable=False
        )
        finalized_by: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
        finalized_at: Mapped[Optional[datetime]] = mapped_column(DateTime(timezone=True), nullable=True)
        session_status: Mapped[str] = mapped_column(String(30), default="In Progress", nullable=False)

    class RoomAttendanceRecord(Base):
        __tablename__ = "room_attendance_records"
        __table_args__ = (
            UniqueConstraint("session_id", "student_uuid", name="uq_room_session_student"),
            Index("ix_rar_student_observed", "student_uuid", "observed_room_id"),
        )

        id: Mapped[int] = mapped_column(Integer, primary_key=True)
        event_uuid: Mapped[str] = mapped_column(
            String(36), unique=True, index=True, default=lambda: str(uuid4()), nullable=False
        )
        session_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("room_attendance_sessions.id", ondelete="CASCADE"), index=True, nullable=False
        )
        student_uuid: Mapped[Optional[str]] = mapped_column(
            String(36), ForeignKey("students.student_uuid", ondelete="SET NULL"), index=True, nullable=True
        )
        assigned_room_id: Mapped[Optional[int]] = mapped_column(
            Integer, ForeignKey("hostel_rooms.id"), nullable=True
        )
        observed_room_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostel_rooms.id"), index=True, nullable=False
        )
        attendance_status: Mapped[str] = mapped_column(String(40), nullable=False)
        verification_method: Mapped[str] = mapped_column(String(40), default="Face Recognition", nullable=False)
        match_score: Mapped[Optional[float]] = mapped_column(Float, nullable=True)
        verified_by: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
        verified_at: Mapped[datetime] = mapped_column(
            DateTime(timezone=True), default=lambda: datetime.now(timezone.utc), nullable=False
        )
        device_id: Mapped[Optional[str]] = mapped_column(String(64), nullable=True)
        sync_status: Mapped[str] = mapped_column(String(30), default="SYNCED", nullable=False)

    class RoomMismatchAlert(Base):
        __tablename__ = "room_mismatch_alerts"
        __table_args__ = (
            Index("ix_rma_status_created", "alert_status", "created_at"),
        )

        id: Mapped[int] = mapped_column(Integer, primary_key=True)
        student_uuid: Mapped[str] = mapped_column(
            String(36), ForeignKey("students.student_uuid", ondelete="CASCADE"), index=True, nullable=False
        )
        official_room_id: Mapped[Optional[int]] = mapped_column(
            Integer, ForeignKey("hostel_rooms.id"), nullable=True
        )
        observed_room_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("hostel_rooms.id"), index=True, nullable=False
        )
        session_id: Mapped[int] = mapped_column(
            Integer, ForeignKey("room_attendance_sessions.id", ondelete="CASCADE"), index=True, nullable=False
        )
        record_id: Mapped[Optional[int]] = mapped_column(
            Integer, ForeignKey("room_attendance_records.id", ondelete="SET NULL"), nullable=True
        )
        alert_status: Mapped[str] = mapped_column(String(40), default="New", nullable=False)
        reviewed_by: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
        reviewed_at: Mapped[Optional[datetime]] = mapped_column(DateTime(timezone=True), nullable=True)
        resolution_notes: Mapped[Optional[str]] = mapped_column(Text, nullable=True)
        created_at: Mapped[datetime] = mapped_column(
            DateTime(timezone=True), default=lambda: datetime.now(timezone.utc), nullable=False
        )

    class RoomAttendanceAuditLog(Base):
        __tablename__ = "room_attendance_audit_logs"

        id: Mapped[int] = mapped_column(Integer, primary_key=True)
        action: Mapped[str] = mapped_column(String(80), nullable=False)
        entity_type: Mapped[str] = mapped_column(String(50), nullable=False)
        entity_id: Mapped[Optional[str]] = mapped_column(String(64), nullable=True)
        performed_by: Mapped[Optional[int]] = mapped_column(Integer, ForeignKey("users.id"), nullable=True)
        previous_value: Mapped[Optional[str]] = mapped_column(Text, nullable=True)
        new_value: Mapped[Optional[str]] = mapped_column(Text, nullable=True)
        reason: Mapped[Optional[str]] = mapped_column(Text, nullable=True)
        created_at: Mapped[datetime] = mapped_column(
            DateTime(timezone=True), default=lambda: datetime.now(timezone.utc), nullable=False
        )

    # --------------------------------------------------
    # PYDANTIC SCHEMAS
    # --------------------------------------------------

    class RoomSessionCreate(BaseModel):
        room_id: int
        session_date: Optional[date] = None
        session_type: Literal["Night", "Morning", "Inspection"] = "Night"

    class RoomVerifyRequest(BaseModel):
        event_uuid: Optional[str] = Field(default=None, max_length=36)
        student_uuid: Optional[str] = Field(default=None, max_length=36)
        verification_method: Literal["Face Recognition", "Manual", "Unknown Rejected"] = "Face Recognition"
        match_score: Optional[float] = Field(default=None, ge=0.0, le=1.0)
        device_id: Optional[str] = Field(default=None, max_length=64)
        verified_at: Optional[datetime] = None

    class RoomSyncItem(BaseModel):
        event_uuid: str = Field(min_length=1, max_length=36)
        session_id: Optional[int] = None
        room_id: int
        session_date: date
        session_type: Literal["Night", "Morning", "Inspection"] = "Night"
        student_uuid: Optional[str] = Field(default=None, max_length=36)
        verification_method: Literal["Face Recognition", "Manual", "Unknown Rejected"] = "Face Recognition"
        match_score: Optional[float] = Field(default=None, ge=0.0, le=1.0)
        device_id: Optional[str] = Field(default=None, max_length=64)
        verified_at: datetime

    class RoomSyncBatchRequest(BaseModel):
        events: List[RoomSyncItem] = Field(min_length=1, max_length=500)

    class MismatchResolveRequest(BaseModel):
        alert_status: Literal[
            "New",
            "Under Review",
            "Approved Room Transfer",
            "Resolved",
            "False Alarm",
        ]
        resolution_notes: Optional[str] = Field(default=None, max_length=500)

    class RoomAllocationCreate(BaseModel):
        student_uuid: str = Field(min_length=1, max_length=36)
        room_id: int
        allocation_start_date: Optional[date] = None
        reason: Optional[str] = Field(default="Admin room allocation", max_length=300)

    class RoomWardenCreate(BaseModel):
        username: str = Field(min_length=3, max_length=50)
        password: str = Field(min_length=6, max_length=100)
        hostel_id: Optional[int] = None

    # --------------------------------------------------
    # HELPERS & SEEDING
    # --------------------------------------------------

    DBSession = Annotated[Session, Depends(get_db)]

    def log_room_audit(
        db: Session,
        action: str,
        entity_type: str,
        entity_id: Optional[str],
        performed_by: Optional[int],
        previous_value: Optional[str] = None,
        new_value: Optional[str] = None,
        reason: Optional[str] = None,
    ):
        db.add(
            RoomAttendanceAuditLog(
                action=action,
                entity_type=entity_type,
                entity_id=entity_id,
                performed_by=performed_by,
                previous_value=previous_value,
                new_value=new_value,
                reason=reason,
            )
        )

    def ensure_c2_structure_and_allocations(db: Session, performed_by: Optional[int] = None) -> Dict[str, Any]:
        """
        Idempotently configures C2 Hostel (3 floors: 500/600/700 series),
        enables C2 for HIT & HICET in hostel_campus_configs, and imports
        existing active C2 student room assignments without modifying Mess data.
        """
        campuses = db.scalars(select(Campus)).all()
        hostels = db.scalars(select(Hostel)).all()
        c2 = next((h for h in hostels if h.hostel_code.upper() == "C2"), None)
        if not c2:
            return {"status": "skipped", "reason": "C2 hostel not found"}

        # Campus-hostel associations: enable C2 first, keep others disabled until configured
        for h in hostels:
            if h.hostel_code.upper() == "OUTSIDE_HOSTEL":
                continue
            for c in campuses:
                existing_cfg = db.scalar(
                    select(HostelCampusConfig).where(
                        HostelCampusConfig.hostel_id == h.id,
                        HostelCampusConfig.campus_id == c.id,
                    )
                )
                if not existing_cfg:
                    db.add(
                        HostelCampusConfig(
                            hostel_id=h.id,
                            campus_id=c.id,
                            room_attendance_enabled=(h.id == c2.id),
                            is_active=True,
                        )
                    )
        db.flush()

        # Configurable C2 floors: 1 -> 5xx, 2 -> 6xx, 3 -> 7xx
        floor_defs = [
            (1, "First Floor", "5"),
            (2, "Second Floor", "6"),
            (3, "Third Floor", "7"),
        ]
        floors_by_prefix: Dict[str, HostelFloor] = {}
        for fnum, fname, prefix in floor_defs:
            fl = db.scalar(
                select(HostelFloor).where(
                    HostelFloor.hostel_id == c2.id,
                    HostelFloor.floor_number == fnum,
                )
            )
            if not fl:
                fl = HostelFloor(
                    hostel_id=c2.id,
                    floor_name=fname,
                    floor_number=fnum,
                    room_series_prefix=prefix,
                    is_active=True,
                )
                db.add(fl)
                db.flush()
            floors_by_prefix[prefix] = fl

        c2_students = db.scalars(
            select(StudentRecord).where(
                StudentRecord.hostel_id == c2.id,
                StudentRecord.is_active == True,
            )
        ).all()

        created_rooms = 0
        created_assignments = 0
        exceptions: List[Dict[str, Any]] = []

        for stu in c2_students:
            rnum = (stu.room_number or "").strip()
            prefix = rnum[:1] if rnum else ""
            floor = floors_by_prefix.get(prefix)
            if not rnum or floor is None:
                exceptions.append(
                    {
                        "student_uuid": stu.student_uuid,
                        "student_id": stu.student_id,
                        "name": stu.name,
                        "room_number": stu.room_number,
                        "reason": "Missing or non-5xx/6xx/7xx room number",
                    }
                )
                continue

            room = db.scalar(
                select(HostelRoom).where(
                    HostelRoom.hostel_id == c2.id,
                    HostelRoom.room_number == rnum,
                )
            )
            if not room:
                room = HostelRoom(
                    hostel_id=c2.id,
                    floor_id=floor.id,
                    room_number=rnum,
                    room_capacity=4,
                    is_active=True,
                )
                db.add(room)
                db.flush()
                created_rooms += 1

            active_assign = db.scalar(
                select(StudentRoomAssignment).where(
                    StudentRoomAssignment.student_uuid == stu.student_uuid,
                    StudentRoomAssignment.allocation_status == "Active",
                )
            )
            if not active_assign:
                db.add(
                    StudentRoomAssignment(
                        student_uuid=stu.student_uuid,
                        hostel_id=c2.id,
                        floor_id=floor.id,
                        room_id=room.id,
                        allocation_start_date=stu.registration_date or date.today(),
                        allocation_status="Active",
                        created_by=performed_by,
                    )
                )
                created_assignments += 1

        db.commit()
        return {
            "hostel_code": "C2",
            "floors": len(floors_by_prefix),
            "created_rooms": created_rooms,
            "created_assignments": created_assignments,
            "exception_count": len(exceptions),
            "exceptions": exceptions,
        }

    def _check_warden_hostel_access(user: Any, hostel_id: int):
        if user.role == "room_warden" and user.hostel_id is not None and user.hostel_id != hostel_id:
            raise HTTPException(403, "Warden is not authorized for this hostel")

    def _get_latest_room_session(db: Session, room_id: int, target_date: Optional[date] = None) -> Optional[RoomAttendanceSession]:
        q = select(RoomAttendanceSession).where(RoomAttendanceSession.room_id == room_id)
        if target_date is not None:
            q = q.where(RoomAttendanceSession.session_date == target_date)
        return db.scalar(q.order_by(RoomAttendanceSession.started_at.desc()))

    def _session_summary(db: Session, sess: RoomAttendanceSession) -> Dict[str, Any]:
        room = db.get(HostelRoom, sess.room_id)
        floor = db.get(HostelFloor, sess.floor_id)
        hostel = db.get(Hostel, sess.hostel_id)

        assigned = db.scalars(
            select(StudentRoomAssignment).where(
                StudentRoomAssignment.room_id == sess.room_id,
                StudentRoomAssignment.allocation_status == "Active",
            )
        ).all()
        assigned_uuids = {a.student_uuid for a in assigned}

        records = db.scalars(
            select(RoomAttendanceRecord).where(RoomAttendanceRecord.session_id == sess.id)
        ).all()

        verified_assigned = {
            r.student_uuid
            for r in records
            if r.student_uuid in assigned_uuids
            and r.attendance_status in ("PRESENT_CORRECT_ROOM", "MANUAL_VERIFIED")
        }
        visitors = [
            r for r in records if r.attendance_status == "PRESENT_MISMATCH"
        ]
        unknowns = [
            r for r in records if r.attendance_status == "UNKNOWN_REJECTED"
        ]
        pending_reviews = db.scalar(
            select(func.count(RoomMismatchAlert.id)).where(
                RoomMismatchAlert.session_id == sess.id,
                RoomMismatchAlert.alert_status.in_(["New", "Under Review"]),
            )
        ) or 0

        total_present_in_room = len(verified_assigned) + len(visitors)
        capacity_exceeded = bool(room and total_present_in_room > room.room_capacity)

        return {
            "session_id": sess.id,
            "session_uuid": sess.session_uuid,
            "hostel_id": sess.hostel_id,
            "hostel_code": hostel.hostel_code if hostel else None,
            "floor_id": sess.floor_id,
            "floor_name": floor.floor_name if floor else None,
            "room_id": sess.room_id,
            "room_number": room.room_number if room else None,
            "room_capacity": room.room_capacity if room else 4,
            "session_date": sess.session_date.isoformat(),
            "session_type": sess.session_type,
            "session_status": sess.session_status,
            "started_at": sess.started_at.isoformat(),
            "finalized_at": sess.finalized_at.isoformat() if sess.finalized_at else None,
            "total_assigned": len(assigned_uuids),
            "verified_present": len(verified_assigned),
            "not_yet_verified": max(0, len(assigned_uuids) - len(verified_assigned)),
            "visitors_from_other_rooms": len(visitors),
            "unknown_rejected_scans": len(unknowns),
            "pending_manual_reviews": pending_reviews,
            "capacity_exceeded": capacity_exceeded,
        }

    def _record_verification(
        db: Session,
        sess: RoomAttendanceSession,
        user: Any,
        req: RoomVerifyRequest,
        sync_status: str = "SYNCED",
    ) -> Dict[str, Any]:
        ev_uuid = req.event_uuid or str(uuid4())
        existing_ev = db.scalar(
            select(RoomAttendanceRecord).where(RoomAttendanceRecord.event_uuid == ev_uuid)
        )
        if existing_ev:
            return {
                "duplicate_event": True,
                "record_id": existing_ev.id,
                "event_uuid": existing_ev.event_uuid,
                "attendance_status": existing_ev.attendance_status,
                "message": "Already synchronized",
            }

        observed_room = db.get(HostelRoom, sess.room_id)
        observed_floor = db.get(HostelFloor, sess.floor_id)
        observed_hostel = db.get(Hostel, sess.hostel_id)

        # Unknown / rejected identity scan
        if req.verification_method == "Unknown Rejected" or not req.student_uuid:
            rec = RoomAttendanceRecord(
                event_uuid=ev_uuid,
                session_id=sess.id,
                student_uuid=None,
                assigned_room_id=None,
                observed_room_id=sess.room_id,
                attendance_status="UNKNOWN_REJECTED",
                verification_method="Unknown Rejected",
                match_score=req.match_score,
                verified_by=user.id,
                verified_at=req.verified_at or datetime.now(timezone.utc),
                device_id=req.device_id,
                sync_status=sync_status,
            )
            db.add(rec)
            db.commit()
            return {
                "duplicate": False,
                "attendance_status": "UNKNOWN_REJECTED",
                "display_banner": "IDENTITY NOT VERIFIED",
                "record_id": rec.id,
                "event_uuid": rec.event_uuid,
            }

        stu = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == req.student_uuid))
        if not stu or not stu.is_active:
            raise HTTPException(400, "Student not found or inactive")

        # Duplicate check inside same room session
        dup_in_session = db.scalar(
            select(RoomAttendanceRecord).where(
                RoomAttendanceRecord.session_id == sess.id,
                RoomAttendanceRecord.student_uuid == stu.student_uuid,
            )
        )
        if dup_in_session:
            return {
                "duplicate": True,
                "record_id": dup_in_session.id,
                "event_uuid": dup_in_session.event_uuid,
                "student_uuid": stu.student_uuid,
                "student_id": stu.student_id,
                "name": stu.name,
                "attendance_status": dup_in_session.attendance_status,
                "display_banner": "ALREADY SCANNED IN THIS ROOM SESSION",
            }

        stu_hostel = db.get(Hostel, stu.hostel_id) if stu.hostel_id else None
        is_outside = bool(stu_hostel and stu_hostel.hostel_code.upper() == "OUTSIDE_HOSTEL")

        active_assign = db.scalar(
            select(StudentRoomAssignment).where(
                StudentRoomAssignment.student_uuid == stu.student_uuid,
                StudentRoomAssignment.allocation_status == "Active",
            )
        )
        official_room = db.get(HostelRoom, active_assign.room_id) if active_assign else None
        official_floor = db.get(HostelFloor, active_assign.floor_id) if active_assign else None
        official_hostel = db.get(Hostel, active_assign.hostel_id) if active_assign else stu_hostel

        # Cross-room duplicate detection in same session_date & session_type
        cross_room_prev = db.scalar(
            select(RoomAttendanceRecord)
            .join(RoomAttendanceSession, RoomAttendanceSession.id == RoomAttendanceRecord.session_id)
            .where(
                RoomAttendanceRecord.student_uuid == stu.student_uuid,
                RoomAttendanceSession.session_date == sess.session_date,
                RoomAttendanceSession.session_type == sess.session_type,
                RoomAttendanceSession.room_id != sess.room_id,
                RoomAttendanceRecord.attendance_status != "UNKNOWN_REJECTED",
            )
        )

        if is_outside:
            att_status = "OUTSIDE_HOSTEL_FLAG"
            banner = "OUTSIDE HOSTEL STUDENT – FLAGGED FOR REVIEW"
        elif active_assign and active_assign.room_id == sess.room_id:
            att_status = "MANUAL_VERIFIED" if req.verification_method == "Manual" else "PRESENT_CORRECT_ROOM"
            banner = "PRESENT – CORRECT ROOM"
        else:
            att_status = "PRESENT_MISMATCH"
            banner = "PRESENT – ROOM MISMATCH"

        effective_score = None if req.verification_method == "Manual" else req.match_score

        rec = RoomAttendanceRecord(
            event_uuid=ev_uuid,
            session_id=sess.id,
            student_uuid=stu.student_uuid,
            assigned_room_id=active_assign.room_id if active_assign else None,
            observed_room_id=sess.room_id,
            attendance_status=att_status,
            verification_method=req.verification_method,
            match_score=effective_score,
            verified_by=user.id,
            verified_at=req.verified_at or datetime.now(timezone.utc),
            device_id=req.device_id,
            sync_status=sync_status,
        )
        db.add(rec)
        db.flush()

        mismatch_alert_id = None
        if att_status in ("PRESENT_MISMATCH", "OUTSIDE_HOSTEL_FLAG") or cross_room_prev is not None:
            note_parts = []
            if is_outside:
                note_parts.append("Outside Hostel student detected inside internal hostel room")
            if cross_room_prev is not None:
                note_parts.append(f"Cross-room duplicate scan (also recorded in room_id={cross_room_prev.observed_room_id})")
            alert = RoomMismatchAlert(
                student_uuid=stu.student_uuid,
                official_room_id=active_assign.room_id if active_assign else None,
                observed_room_id=sess.room_id,
                session_id=sess.id,
                record_id=rec.id,
                alert_status="New",
                resolution_notes="; ".join(note_parts) if note_parts else None,
            )
            db.add(alert)
            db.flush()
            mismatch_alert_id = alert.id

        # Capacity overflow check
        present_count = db.scalar(
            select(func.count(RoomAttendanceRecord.id)).where(
                RoomAttendanceRecord.session_id == sess.id,
                RoomAttendanceRecord.attendance_status.in_(
                    ["PRESENT_CORRECT_ROOM", "PRESENT_MISMATCH", "MANUAL_VERIFIED", "OUTSIDE_HOSTEL_FLAG"]
                ),
            )
        ) or 0
        capacity_exceeded = bool(observed_room and present_count > observed_room.room_capacity)
        if capacity_exceeded:
            log_room_audit(
                db,
                "ROOM_CAPACITY_EXCEEDED",
                "RoomAttendanceSession",
                str(sess.id),
                user.id,
                new_value=f"present={present_count}, capacity={observed_room.room_capacity}",
                reason="Detected more students than room capacity",
            )

        db.commit()

        return {
            "duplicate": False,
            "cross_room_duplicate": cross_room_prev is not None,
            "capacity_exceeded": capacity_exceeded,
            "record_id": rec.id,
            "event_uuid": rec.event_uuid,
            "mismatch_alert_id": mismatch_alert_id,
            "attendance_status": att_status,
            "display_banner": banner,
            "student": {
                "student_uuid": stu.student_uuid,
                "student_id": stu.student_id,
                "name": stu.name,
                "roll_number": stu.roll_number,
                "department": stu.department,
                "official_hostel": official_hostel.hostel_name if official_hostel else None,
                "official_floor": official_floor.floor_name if official_floor else None,
                "official_room": official_room.room_number if official_room else (stu.room_number or "Unassigned"),
                "observed_hostel": observed_hostel.hostel_name if observed_hostel else None,
                "observed_floor": observed_floor.floor_name if observed_floor else None,
                "observed_room": observed_room.room_number if observed_room else None,
            },
        }

    # --------------------------------------------------
    # API ENDPOINTS
    # --------------------------------------------------

    @router.get("/campuses")
    def list_room_campuses(
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
    ):
        campuses = db.scalars(select(Campus).order_by(Campus.id.asc())).all()
        return [{"id": c.id, "campus_code": c.campus_code, "campus_name": c.campus_name} for c in campuses]

    @router.get("/hostels")
    def list_room_hostels(
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
        campus_id: Optional[int] = None,
    ):
        hostels = db.scalars(select(Hostel).where(Hostel.is_active == True).order_by(Hostel.id.asc())).all()
        cfgs = db.scalars(select(HostelCampusConfig)).all()
        enabled_by_hostel: Dict[int, bool] = {}
        for cfg in cfgs:
            if campus_id is not None and cfg.campus_id != campus_id:
                continue
            enabled_by_hostel[cfg.hostel_id] = enabled_by_hostel.get(cfg.hostel_id, False) or cfg.room_attendance_enabled

        result = []
        for h in hostels:
            if h.hostel_code.upper() == "OUTSIDE_HOSTEL":
                continue
            if user.role == "room_warden" and user.hostel_id is not None and h.id != user.hostel_id:
                continue
            result.append(
                {
                    "id": h.id,
                    "hostel_code": h.hostel_code,
                    "hostel_name": h.hostel_name,
                    "room_attendance_enabled": enabled_by_hostel.get(h.id, False),
                }
            )
        return result

    @router.get("/hostels/{hostel_id}/floors")
    def list_hostel_floors(
        hostel_id: int,
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
        session_date: Optional[date] = None,
    ):
        _check_warden_hostel_access(user, hostel_id)
        hostel = db.get(Hostel, hostel_id)
        if not hostel or hostel.hostel_code.upper() == "OUTSIDE_HOSTEL":
            raise HTTPException(404, "Hostel not available for room attendance")

        target_date = session_date or date.today()
        floors = db.scalars(
            select(HostelFloor)
            .where(HostelFloor.hostel_id == hostel_id, HostelFloor.is_active == True)
            .order_by(HostelFloor.floor_number.asc())
        ).all()

        out = []
        for fl in floors:
            total_rooms = db.scalar(
                select(func.count(HostelRoom.id)).where(
                    HostelRoom.floor_id == fl.id, HostelRoom.is_active == True
                )
            ) or 0
            total_allocated = db.scalar(
                select(func.count(StudentRoomAssignment.id)).where(
                    StudentRoomAssignment.floor_id == fl.id,
                    StudentRoomAssignment.allocation_status == "Active",
                )
            ) or 0
            verified_present = db.scalar(
                select(func.count(func.distinct(RoomAttendanceRecord.student_uuid)))
                .join(RoomAttendanceSession, RoomAttendanceSession.id == RoomAttendanceRecord.session_id)
                .where(
                    RoomAttendanceSession.floor_id == fl.id,
                    RoomAttendanceSession.session_date == target_date,
                    RoomAttendanceRecord.attendance_status.in_(["PRESENT_CORRECT_ROOM", "MANUAL_VERIFIED"]),
                )
            ) or 0
            mismatches = db.scalar(
                select(func.count(RoomMismatchAlert.id))
                .join(RoomAttendanceSession, RoomAttendanceSession.id == RoomMismatchAlert.session_id)
                .where(
                    RoomAttendanceSession.floor_id == fl.id,
                    RoomAttendanceSession.session_date == target_date,
                )
            ) or 0
            pct = round((verified_present / total_allocated) * 100.0, 1) if total_allocated > 0 else 0.0
            out.append(
                {
                    "id": fl.id,
                    "hostel_id": fl.hostel_id,
                    "floor_name": fl.floor_name,
                    "floor_number": fl.floor_number,
                    "room_series_prefix": fl.room_series_prefix,
                    "total_rooms": total_rooms,
                    "total_allocated_students": total_allocated,
                    "verified_present": verified_present,
                    "not_yet_verified": max(0, total_allocated - verified_present),
                    "mismatch_alerts": mismatches,
                    "completion_percentage": pct,
                }
            )
        return out

    @router.get("/floors/{floor_id}/rooms")
    def list_floor_rooms(
        floor_id: int,
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
        session_date: Optional[date] = None,
    ):
        floor = db.get(HostelFloor, floor_id)
        if not floor:
            raise HTTPException(404, "Floor not found")
        _check_warden_hostel_access(user, floor.hostel_id)

        target_date = session_date or date.today()
        rooms = db.scalars(
            select(HostelRoom)
            .where(HostelRoom.floor_id == floor_id, HostelRoom.is_active == True)
            .order_by(HostelRoom.room_number.asc())
        ).all()

        out = []
        for rm in rooms:
            assigned_count = db.scalar(
                select(func.count(StudentRoomAssignment.id)).where(
                    StudentRoomAssignment.room_id == rm.id,
                    StudentRoomAssignment.allocation_status == "Active",
                )
            ) or 0
            latest_sess = _get_latest_room_session(db, rm.id, target_date)
            verified_count = 0
            mismatch_count = 0
            status_label = "Not Started"
            if latest_sess:
                verified_count = db.scalar(
                    select(func.count(RoomAttendanceRecord.id)).where(
                        RoomAttendanceRecord.session_id == latest_sess.id,
                        RoomAttendanceRecord.attendance_status.in_(["PRESENT_CORRECT_ROOM", "MANUAL_VERIFIED"]),
                    )
                ) or 0
                mismatch_count = db.scalar(
                    select(func.count(RoomMismatchAlert.id)).where(
                        RoomMismatchAlert.session_id == latest_sess.id
                    )
                ) or 0
                status_label = latest_sess.session_status

            out.append(
                {
                    "id": rm.id,
                    "hostel_id": rm.hostel_id,
                    "floor_id": rm.floor_id,
                    "room_number": rm.room_number,
                    "room_capacity": rm.room_capacity,
                    "assigned_count": assigned_count,
                    "verified_present": verified_count,
                    "not_yet_verified": max(0, assigned_count - verified_count),
                    "mismatch_count": mismatch_count,
                    "session_status": status_label,
                    "latest_session_id": latest_sess.id if latest_sess else None,
                }
            )
        return out

    @router.get("/rooms/{room_id}")
    def get_room_detail(
        room_id: int,
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
        session_date: Optional[date] = None,
    ):
        room = db.get(HostelRoom, room_id)
        if not room:
            raise HTTPException(404, "Room not found")
        _check_warden_hostel_access(user, room.hostel_id)
        floor = db.get(HostelFloor, room.floor_id)
        hostel = db.get(Hostel, room.hostel_id)
        target_date = session_date or date.today()
        latest_sess = _get_latest_room_session(db, room.id, target_date)
        return {
            "id": room.id,
            "hostel_id": room.hostel_id,
            "hostel_code": hostel.hostel_code if hostel else None,
            "floor_id": room.floor_id,
            "floor_name": floor.floor_name if floor else None,
            "room_number": room.room_number,
            "room_capacity": room.room_capacity,
            "latest_session": _session_summary(db, latest_sess) if latest_sess else None,
        }

    @router.get("/rooms/{room_id}/students")
    def get_room_students(
        room_id: int,
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
        session_date: Optional[date] = None,
    ):
        """Room-wise retrieval: returns ONLY students assigned to this room_id."""
        room = db.get(HostelRoom, room_id)
        if not room:
            raise HTTPException(404, "Room not found")
        _check_warden_hostel_access(user, room.hostel_id)

        target_date = session_date or date.today()
        latest_sess = _get_latest_room_session(db, room_id, target_date)
        records_by_student: Dict[str, RoomAttendanceRecord] = {}
        if latest_sess:
            for r in db.scalars(
                select(RoomAttendanceRecord).where(RoomAttendanceRecord.session_id == latest_sess.id)
            ).all():
                if r.student_uuid:
                    records_by_student[r.student_uuid] = r

        rows = db.execute(
            select(StudentRecord, StudentRoomAssignment)
            .join(StudentRoomAssignment, StudentRoomAssignment.student_uuid == StudentRecord.student_uuid)
            .where(
                StudentRoomAssignment.room_id == room_id,
                StudentRoomAssignment.allocation_status == "Active",
                StudentRecord.is_active == True,
            )
            .order_by(StudentRecord.name.asc())
        ).all()

        return [
            {
                "student_uuid": stu.student_uuid,
                "student_id": stu.student_id,
                "name": stu.name,
                "roll_number": stu.roll_number,
                "department": stu.department,
                "academic_year": stu.academic_year,
                "room_number": room.room_number,
                "attendance_status": (
                    records_by_student[stu.student_uuid].attendance_status
                    if stu.student_uuid in records_by_student
                    else "NOT_YET_VERIFIED"
                ),
                "last_verified_at": (
                    records_by_student[stu.student_uuid].verified_at.isoformat()
                    if stu.student_uuid in records_by_student
                    else None
                ),
            }
            for stu, _ in rows
        ]

    @router.post("/sessions")
    def start_room_session(
        req: RoomSessionCreate,
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
    ):
        room = db.get(HostelRoom, req.room_id)
        if not room:
            raise HTTPException(404, "Room not found")
        _check_warden_hostel_access(user, room.hostel_id)

        s_date = req.session_date or date.today()
        existing_in_progress = db.scalar(
            select(RoomAttendanceSession).where(
                RoomAttendanceSession.room_id == room.id,
                RoomAttendanceSession.session_date == s_date,
                RoomAttendanceSession.session_type == req.session_type,
                RoomAttendanceSession.session_status == "In Progress",
            ).order_by(RoomAttendanceSession.started_at.desc())
        )
        if existing_in_progress:
            return _session_summary(db, existing_in_progress)

        sess = RoomAttendanceSession(
            hostel_id=room.hostel_id,
            floor_id=room.floor_id,
            room_id=room.id,
            session_date=s_date,
            session_type=req.session_type,
            started_by=user.id,
            session_status="In Progress",
        )
        db.add(sess)
        db.commit()
        db.refresh(sess)
        return _session_summary(db, sess)

    @router.get("/sessions/{session_id}")
    def get_room_session(
        session_id: int,
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
    ):
        sess = db.get(RoomAttendanceSession, session_id)
        if not sess:
            raise HTTPException(404, "Session not found")
        _check_warden_hostel_access(user, sess.hostel_id)
        return _session_summary(db, sess)

    @router.post("/sessions/{session_id}/verify")
    def verify_room_student(
        session_id: int,
        req: RoomVerifyRequest,
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
    ):
        sess = db.get(RoomAttendanceSession, session_id)
        if not sess:
            raise HTTPException(404, "Session not found")
        _check_warden_hostel_access(user, sess.hostel_id)
        return _record_verification(db, sess, user, req, sync_status="SYNCED")

    @router.post("/sessions/{session_id}/finalize")
    def finalize_room_session(
        session_id: int,
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
    ):
        sess = db.get(RoomAttendanceSession, session_id)
        if not sess:
            raise HTTPException(404, "Session not found")
        _check_warden_hostel_access(user, sess.hostel_id)

        summary = _session_summary(db, sess)
        needs_review = (
            summary["visitors_from_other_rooms"] > 0
            or summary["unknown_rejected_scans"] > 0
            or summary["pending_manual_reviews"] > 0
            or summary["capacity_exceeded"]
        )
        sess.session_status = "Needs Review" if needs_review else "Completed"
        sess.finalized_by = user.id
        sess.finalized_at = datetime.now(timezone.utc)
        db.commit()
        return _session_summary(db, sess)

    @router.post("/sync")
    def sync_offline_room_events(
        req: RoomSyncBatchRequest,
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
    ):
        results = []
        synced = 0
        duplicates = 0
        errors = 0

        for ev in req.events:
            try:
                room = db.get(HostelRoom, ev.room_id)
                if not room:
                    errors += 1
                    results.append({"event_uuid": ev.event_uuid, "status": "error", "detail": "Room not found"})
                    continue
                _check_warden_hostel_access(user, room.hostel_id)

                sess = db.get(RoomAttendanceSession, ev.session_id) if ev.session_id else None
                if not sess:
                    sess = db.scalar(
                        select(RoomAttendanceSession).where(
                            RoomAttendanceSession.room_id == ev.room_id,
                            RoomAttendanceSession.session_date == ev.session_date,
                            RoomAttendanceSession.session_type == ev.session_type,
                        )
                    )
                if not sess:
                    sess = RoomAttendanceSession(
                        hostel_id=room.hostel_id,
                        floor_id=room.floor_id,
                        room_id=room.id,
                        session_date=ev.session_date,
                        session_type=ev.session_type,
                        started_by=user.id,
                        session_status="In Progress",
                    )
                    db.add(sess)
                    db.flush()

                res = _record_verification(
                    db,
                    sess,
                    user,
                    RoomVerifyRequest(
                        event_uuid=ev.event_uuid,
                        student_uuid=ev.student_uuid,
                        verification_method=ev.verification_method,
                        match_score=ev.match_score,
                        device_id=ev.device_id,
                        verified_at=ev.verified_at,
                    ),
                    sync_status="SYNCED",
                )
                if res.get("duplicate") or res.get("duplicate_event"):
                    duplicates += 1
                else:
                    synced += 1
                results.append({"event_uuid": ev.event_uuid, "status": "ok", **res})
            except Exception as e:
                db.rollback()
                errors += 1
                results.append({"event_uuid": ev.event_uuid, "status": "error", "detail": str(e)})

        return {"synced": synced, "duplicates": duplicates, "errors": errors, "results": results}

    @router.get("/dashboard")
    def get_room_dashboard(
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
        hostel_id: Optional[int] = None,
        session_date: Optional[date] = None,
    ):
        target_date = session_date or date.today()
        c2 = db.scalar(select(Hostel).where(Hostel.hostel_code == "C2"))
        target_hostel_id = hostel_id or (c2.id if c2 else None)
        if not target_hostel_id:
            raise HTTPException(404, "No room attendance hostel configured")
        _check_warden_hostel_access(user, target_hostel_id)

        floors = list_hostel_floors(target_hostel_id, user, db, target_date)
        total_rooms = sum(f["total_rooms"] for f in floors)
        total_assigned = sum(f["total_allocated_students"] for f in floors)
        verified_present = sum(f["verified_present"] for f in floors)
        mismatch_count = sum(f["mismatch_alerts"] for f in floors)
        pct = round((verified_present / total_assigned) * 100.0, 1) if total_assigned > 0 else 0.0

        return {
            "hostel_id": target_hostel_id,
            "session_date": target_date.isoformat(),
            "total_floors": len(floors),
            "total_rooms": total_rooms,
            "total_assigned_students": total_assigned,
            "verified_present_students": verified_present,
            "not_yet_verified": max(0, total_assigned - verified_present),
            "room_mismatch_count": mismatch_count,
            "completion_percentage": pct,
            "floors": floors,
        }

    @router.get("/mismatches")
    def list_mismatches(
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
        alert_status: Optional[str] = None,
        hostel_id: Optional[int] = None,
    ):
        q = select(RoomMismatchAlert).order_by(RoomMismatchAlert.created_at.desc())
        if alert_status:
            q = q.where(RoomMismatchAlert.alert_status == alert_status)
        alerts = db.scalars(q.limit(300)).all()

        rooms = {r.id: r for r in db.scalars(select(HostelRoom)).all()}
        floors = {f.id: f for f in db.scalars(select(HostelFloor)).all()}
        hostels = {h.id: h for h in db.scalars(select(Hostel)).all()}

        out = []
        for a in alerts:
            obs_room = rooms.get(a.observed_room_id)
            if hostel_id is not None and (not obs_room or obs_room.hostel_id != hostel_id):
                continue
            if user.role == "room_warden" and user.hostel_id is not None and obs_room and obs_room.hostel_id != user.hostel_id:
                continue
            stu = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == a.student_uuid))
            off_room = rooms.get(a.official_room_id) if a.official_room_id else None
            off_floor = floors.get(off_room.floor_id) if off_room else None
            obs_floor = floors.get(obs_room.floor_id) if obs_room else None
            obs_hostel = hostels.get(obs_room.hostel_id) if obs_room else None
            off_hostel = hostels.get(off_room.hostel_id) if off_room else None
            out.append(
                {
                    "id": a.id,
                    "student_uuid": a.student_uuid,
                    "student_id": stu.student_id if stu else None,
                    "student_name": stu.name if stu else None,
                    "roll_number": stu.roll_number if stu else None,
                    "official_hostel": off_hostel.hostel_name if off_hostel else None,
                    "official_floor": off_floor.floor_name if off_floor else None,
                    "official_room": off_room.room_number if off_room else "Unassigned",
                    "observed_hostel": obs_hostel.hostel_name if obs_hostel else None,
                    "observed_floor": obs_floor.floor_name if obs_floor else None,
                    "observed_room": obs_room.room_number if obs_room else None,
                    "session_id": a.session_id,
                    "alert_status": a.alert_status,
                    "resolution_notes": a.resolution_notes,
                    "created_at": a.created_at.isoformat(),
                    "reviewed_at": a.reviewed_at.isoformat() if a.reviewed_at else None,
                }
            )
        return out

    @router.post("/mismatches/{alert_id}/resolve")
    def resolve_mismatch(
        alert_id: int,
        req: MismatchResolveRequest,
        admin: Annotated[Any, Depends(require_roles("admin"))],
        db: DBSession,
    ):
        alert = db.get(RoomMismatchAlert, alert_id)
        if not alert:
            raise HTTPException(404, "Mismatch alert not found")

        prev_status = alert.alert_status
        alert.alert_status = req.alert_status
        alert.reviewed_by = admin.id
        alert.reviewed_at = datetime.now(timezone.utc)
        alert.resolution_notes = req.resolution_notes

        if req.alert_status == "Approved Room Transfer":
            obs_room = db.get(HostelRoom, alert.observed_room_id)
            if not obs_room:
                raise HTTPException(400, "Observed room not found")
            prev_assigns = db.scalars(
                select(StudentRoomAssignment).where(
                    StudentRoomAssignment.student_uuid == alert.student_uuid,
                    StudentRoomAssignment.allocation_status == "Active",
                )
            ).all()
            for pa in prev_assigns:
                pa.allocation_status = "Transferred"
                pa.allocation_end_date = date.today()
            db.add(
                StudentRoomAssignment(
                    student_uuid=alert.student_uuid,
                    hostel_id=obs_room.hostel_id,
                    floor_id=obs_room.floor_id,
                    room_id=obs_room.id,
                    allocation_start_date=date.today(),
                    allocation_status="Active",
                    created_by=admin.id,
                )
            )
            stu = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == alert.student_uuid))
            if stu:
                stu.hostel_id = obs_room.hostel_id
                stu.room_number = obs_room.room_number

        log_room_audit(
            db,
            "RESOLVE_MISMATCH",
            "RoomMismatchAlert",
            str(alert.id),
            admin.id,
            previous_value=prev_status,
            new_value=req.alert_status,
            reason=req.resolution_notes,
        )
        db.commit()
        return {"id": alert.id, "alert_status": alert.alert_status}

    @router.post("/admin/allocations")
    def assign_student_room(
        req: RoomAllocationCreate,
        admin: Annotated[Any, Depends(require_roles("admin"))],
        db: DBSession,
    ):
        stu = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == req.student_uuid))
        if not stu:
            raise HTTPException(404, "Student not found")
        room = db.get(HostelRoom, req.room_id)
        if not room:
            raise HTTPException(404, "Room not found")

        prev_assigns = db.scalars(
            select(StudentRoomAssignment).where(
                StudentRoomAssignment.student_uuid == stu.student_uuid,
                StudentRoomAssignment.allocation_status == "Active",
            )
        ).all()
        prev_room_ids = [str(a.room_id) for a in prev_assigns]
        for pa in prev_assigns:
            pa.allocation_status = "Transferred"
            pa.allocation_end_date = date.today()

        new_assign = StudentRoomAssignment(
            student_uuid=stu.student_uuid,
            hostel_id=room.hostel_id,
            floor_id=room.floor_id,
            room_id=room.id,
            allocation_start_date=req.allocation_start_date or date.today(),
            allocation_status="Active",
            created_by=admin.id,
        )
        db.add(new_assign)
        stu.hostel_id = room.hostel_id
        stu.room_number = room.room_number
        log_room_audit(
            db,
            "ADMIN_ROOM_ALLOCATION",
            "StudentRoomAssignment",
            stu.student_uuid,
            admin.id,
            previous_value=",".join(prev_room_ids) if prev_room_ids else "None",
            new_value=f"room_id={room.id} ({room.room_number})",
            reason=req.reason,
        )
        db.commit()
        return {"student_uuid": stu.student_uuid, "room_id": room.id, "room_number": room.room_number}

    @router.post("/admin/seed-c2")
    def admin_seed_c2(
        admin: Annotated[Any, Depends(require_roles("admin"))],
        db: DBSession,
    ):
        return ensure_c2_structure_and_allocations(db, performed_by=admin.id)

    @router.get("/admin/audit-logs")
    def get_room_audit_logs(
        admin: Annotated[Any, Depends(require_roles("admin"))],
        db: DBSession,
    ):
        logs = db.scalars(
            select(RoomAttendanceAuditLog).order_by(RoomAttendanceAuditLog.created_at.desc()).limit(200)
        ).all()
        return [
            {
                "id": l.id,
                "action": l.action,
                "entity_type": l.entity_type,
                "entity_id": l.entity_id,
                "performed_by": l.performed_by,
                "previous_value": l.previous_value,
                "new_value": l.new_value,
                "reason": l.reason,
                "created_at": l.created_at.isoformat(),
            }
            for l in logs
        ]

    @router.get("/reports")
    def get_room_reports(
        user: Annotated[Any, Depends(require_roles("room_warden", "admin"))],
        db: DBSession,
        session_date: Optional[date] = None,
        hostel_id: Optional[int] = None,
        floor_id: Optional[int] = None,
        room_id: Optional[int] = None,
    ):
        target_date = session_date or date.today()
        q = (
            select(RoomAttendanceRecord, RoomAttendanceSession)
            .join(RoomAttendanceSession, RoomAttendanceSession.id == RoomAttendanceRecord.session_id)
            .where(RoomAttendanceSession.session_date == target_date)
            .order_by(RoomAttendanceRecord.verified_at.desc())
        )
        if hostel_id is not None:
            q = q.where(RoomAttendanceSession.hostel_id == hostel_id)
        if floor_id is not None:
            q = q.where(RoomAttendanceSession.floor_id == floor_id)
        if room_id is not None:
            q = q.where(RoomAttendanceSession.room_id == room_id)

        rows = db.execute(q.limit(500)).all()
        rooms = {r.id: r for r in db.scalars(select(HostelRoom)).all()}
        floors = {f.id: f for f in db.scalars(select(HostelFloor)).all()}
        hostels = {h.id: h for h in db.scalars(select(Hostel)).all()}

        out = []
        for rec, sess in rows:
            if user.role == "room_warden" and user.hostel_id is not None and sess.hostel_id != user.hostel_id:
                continue
            stu = db.scalar(select(StudentRecord).where(StudentRecord.student_uuid == rec.student_uuid)) if rec.student_uuid else None
            obs_room = rooms.get(rec.observed_room_id)
            off_room = rooms.get(rec.assigned_room_id) if rec.assigned_room_id else None
            fl = floors.get(sess.floor_id)
            hs = hostels.get(sess.hostel_id)
            out.append(
                {
                    "record_id": rec.id,
                    "event_uuid": rec.event_uuid,
                    "session_id": sess.id,
                    "session_date": sess.session_date.isoformat(),
                    "session_type": sess.session_type,
                    "hostel": hs.hostel_name if hs else None,
                    "floor": fl.floor_name if fl else None,
                    "observed_room": obs_room.room_number if obs_room else None,
                    "official_room": off_room.room_number if off_room else (stu.room_number if stu else "Unknown"),
                    "student_id": stu.student_id if stu else None,
                    "student_name": stu.name if stu else "Unknown Person",
                    "roll_number": stu.roll_number if stu else "-",
                    "attendance_status": rec.attendance_status,
                    "verification_method": rec.verification_method,
                    "match_score": rec.match_score,
                    "verified_at": rec.verified_at.isoformat(),
                }
            )
        return out

    @router.get("/exports/excel")
    def export_room_excel(
        admin: Annotated[Any, Depends(require_roles("admin"))],
        db: DBSession,
        session_date: Optional[date] = None,
        hostel_id: Optional[int] = None,
    ):
        rows = get_room_reports(admin, db, session_date=session_date, hostel_id=hostel_id)
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Room Attendance"
        headers = [
            "Date", "Session", "Hostel", "Floor", "Observed Room", "Official Room",
            "Student ID", "Student Name", "Roll Number", "Status", "Method", "Match Score", "Verified At"
        ]
        ws.append(headers)
        fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        font = Font(color="FFFFFF", bold=True)
        for cell in ws[1]:
            cell.fill = fill
            cell.font = font
        for r in rows:
            ws.append([
                r["session_date"], r["session_type"], r["hostel"], r["floor"],
                r["observed_room"], r["official_room"], r["student_id"], r["student_name"],
                r["roll_number"], r["attendance_status"], r["verification_method"],
                r["match_score"], r["verified_at"],
            ])
        ws.freeze_panes = "A2"
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        fname = f"Room_Attendance_{(session_date or date.today()).isoformat()}.xlsx"
        return Response(
            content=buf.getvalue(),
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{fname}"'},
        )

    return {
        "HostelCampusConfig": HostelCampusConfig,
        "HostelFloor": HostelFloor,
        "HostelRoom": HostelRoom,
        "StudentRoomAssignment": StudentRoomAssignment,
        "RoomAttendanceSession": RoomAttendanceSession,
        "RoomAttendanceRecord": RoomAttendanceRecord,
        "RoomMismatchAlert": RoomMismatchAlert,
        "RoomAttendanceAuditLog": RoomAttendanceAuditLog,
        "ensure_c2_structure_and_allocations": ensure_c2_structure_and_allocations,
    }
