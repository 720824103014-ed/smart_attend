import os
from typing import Tuple

from dotenv import load_dotenv
from sqlalchemy import Engine, create_engine
from sqlalchemy.engine import URL, make_url

ALLOWED_SSL_MODES = {"require", "verify-ca", "verify-full"}


def _resolve_ssl_mode(explicit_mode: str | None = None) -> str:
    mode = (explicit_mode or os.getenv("DB_SSLMODE", "require")).strip().lower()
    if mode not in ALLOWED_SSL_MODES:
        raise RuntimeError(
            f"Insecure or unsupported SSL mode '{mode}'. "
            f"Allowed values: {', '.join(sorted(ALLOWED_SSL_MODES))}."
        )
    return mode


def build_database_config() -> Tuple[URL, str]:
    """
    Build a psycopg v3 PostgreSQL SQLAlchemy URL with SSL required.

    Supports either DATABASE_URL (recommended for Render + Supabase Session Pooler)
    or discrete DB_USER, DB_PASSWORD, DB_HOST, DB_PORT, and DB_NAME variables.
    """
    load_dotenv()
    raw_url = os.getenv("DATABASE_URL", "").strip()

    if raw_url:
        if raw_url.startswith("postgres://"):
            raw_url = "postgresql+psycopg://" + raw_url[len("postgres://") :]
        elif raw_url.startswith("postgresql://"):
            raw_url = "postgresql+psycopg://" + raw_url[len("postgresql://") :]
        elif not raw_url.startswith("postgresql+psycopg://"):
            raise RuntimeError(
                "DATABASE_URL must be a PostgreSQL connection string "
                "(postgresql:// or postgresql+psycopg://)."
            )

        parsed = make_url(raw_url)
        query_ssl = parsed.query.get("sslmode")
        if isinstance(query_ssl, (list, tuple)):
            query_ssl = query_ssl[0] if query_ssl else None
        ssl_mode = _resolve_ssl_mode(str(query_ssl) if query_ssl else None)
        database_url = parsed.update_query_dict({"sslmode": ssl_mode})
        return database_url, ssl_mode

    required_db_vars = ("DB_USER", "DB_PASSWORD", "DB_NAME")
    missing = [name for name in required_db_vars if not os.getenv(name, "").strip()]
    if missing:
        raise RuntimeError(
            "Missing database configuration. Set DATABASE_URL or all of: "
            + ", ".join(missing)
        )

    ssl_mode = _resolve_ssl_mode()
    database_url = URL.create(
        drivername="postgresql+psycopg",
        username=os.environ["DB_USER"].strip(),
        password=os.environ["DB_PASSWORD"],
        host=os.getenv("DB_HOST", "localhost").strip() or "localhost",
        port=int(os.getenv("DB_PORT", "5432")),
        database=os.environ["DB_NAME"].strip(),
        query={"sslmode": ssl_mode},
    )
    return database_url, ssl_mode


def create_app_engine(database_url: URL, ssl_mode: str) -> Engine:
    """Create a pooled SQLAlchemy engine suitable for Supabase Session Pooler."""
    return create_engine(
        database_url,
        pool_pre_ping=True,
        pool_size=5,
        max_overflow=5,
        pool_recycle=300,
        connect_args={"sslmode": ssl_mode},
    )
