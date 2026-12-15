import os
from datetime import datetime, timedelta, timezone

from sqlalchemy import DateTime, LargeBinary, String, Text, create_engine, delete, text
from sqlalchemy.dialects.postgresql import JSONB
from sqlalchemy.orm import DeclarativeBase, Mapped, mapped_column, sessionmaker


class Base(DeclarativeBase):
    pass


class ReportSession(Base):
    __tablename__ = "report_sessions"

    id: Mapped[str] = mapped_column(String(64), primary_key=True)
    created: Mapped[datetime] = mapped_column(DateTime(timezone=True), nullable=False, index=True)
    filename: Mapped[str] = mapped_column(String(255), nullable=False)
    source_data: Mapped[bytes] = mapped_column(LargeBinary, nullable=False)
    findings: Mapped[list] = mapped_column(JSONB, nullable=False)
    summary: Mapped[list] = mapped_column(JSONB, nullable=False)
    ai_summary: Mapped[str | None] = mapped_column(Text, nullable=True)


def _database_url():
    url = os.getenv("DATABASE_URL", "").strip()
    if url.startswith("postgres://"):
        url = "postgresql+psycopg://" + url[len("postgres://"):]
    elif url.startswith("postgresql://"):
        url = "postgresql+psycopg://" + url[len("postgresql://"):]
    return url


_engine = None
_SessionLocal = None


def init_database():
    global _engine, _SessionLocal
    url = _database_url()
    if not url:
        return False
    if _engine is None:
        engine = create_engine(url, pool_pre_ping=True)
        try:
            Base.metadata.create_all(engine)
            with engine.begin() as connection:
                connection.execute(
                    text(
                        "ALTER TABLE report_sessions "
                        "ADD COLUMN IF NOT EXISTS ai_summary TEXT"
                    )
                )
        except Exception:
            engine.dispose()
            raise
        _engine = engine
        _SessionLocal = sessionmaker(bind=engine, expire_on_commit=False)
    return True


def database_enabled():
    return bool(_database_url())


def save_report_session(
    session_id,
    filename,
    source_data,
    findings,
    summary,
    ai_summary=None,
):
    if not init_database():
        return False
    with _SessionLocal() as db:
        db.add(ReportSession(
            id=session_id,
            created=datetime.now(timezone.utc),
            filename=filename,
            source_data=source_data,
            findings=findings,
            summary=summary,
            ai_summary=ai_summary,
        ))
        db.commit()
    return True


def load_report_session(session_id):
    if not init_database():
        return None
    with _SessionLocal() as db:
        record = db.get(ReportSession, session_id)
        if record is None:
            return None
        return {
            "id": record.id,
            "created": record.created.timestamp(),
            "filename": record.filename,
            "source_data": record.source_data,
            "findings": record.findings,
            "summary": record.summary,
            "ai_summary": record.ai_summary,
        }


def update_report_summary(session_id, ai_summary):
    if not init_database():
        return False
    with _SessionLocal() as db:
        record = db.get(ReportSession, session_id)
        if record is None:
            return False
        record.ai_summary = ai_summary
        db.commit()
    return True


def delete_report_session(session_id):
    if not init_database():
        return
    with _SessionLocal() as db:
        db.execute(delete(ReportSession).where(ReportSession.id == session_id))
        db.commit()


def cleanup_report_sessions(max_age_seconds=6 * 60 * 60):
    if not init_database():
        return
    cutoff = datetime.now(timezone.utc) - timedelta(seconds=max_age_seconds)
    with _SessionLocal() as db:
        db.execute(delete(ReportSession).where(ReportSession.created < cutoff))
        db.commit()
