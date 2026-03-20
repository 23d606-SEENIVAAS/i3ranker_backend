# config.py
import os
from sqlalchemy import create_engine
from sqlalchemy.orm import sessionmaker, declarative_base
from dotenv import load_dotenv

load_dotenv()

MSSQL_HOST = os.getenv("MSSQL_HOST", "localhost\\SQLEXPRESS")
MSSQL_DB   = os.getenv("MSSQL_DB", "ResumeRanker")
MSSQL_USER = os.getenv("MSSQL_USER", "")        # empty = Windows Auth (local dev)
MSSQL_PASS = os.getenv("MSSQL_PASSWORD", "")     # set for Azure SQL / production

# Pick the right ODBC driver (17 for local Windows, 18 for Linux / Docker)
ODBC_DRIVER = os.getenv("ODBC_DRIVER", "ODBC+Driver+17+for+SQL+Server")

if MSSQL_USER and MSSQL_PASS:
    # ── Production: SQL Server Authentication (Azure SQL / Linux) ──
    DATABASE_URL = (
        f"mssql+pyodbc://{MSSQL_USER}:{MSSQL_PASS}@{MSSQL_HOST}/{MSSQL_DB}"
        f"?driver={ODBC_DRIVER}"
        "&Encrypt=yes"
        "&TrustServerCertificate=yes"
    )
else:
    # ── Local Dev: Windows Authentication ──
    DATABASE_URL = (
        f"mssql+pyodbc://@{MSSQL_HOST}/{MSSQL_DB}"
        f"?driver={ODBC_DRIVER}"
        "&trusted_connection=yes"
        "&TrustServerCertificate=yes"
    )

engine = create_engine(
    DATABASE_URL,
    pool_pre_ping=True,       # avoids stale connections
    pool_size=10,             # max persistent connections
    max_overflow=20,          # extra connections under load
    pool_recycle=3600,        # recycle connections every hour
    echo=False                # set True for SQL debug logs
)

SessionLocal = sessionmaker(autocommit=False, autoflush=False, bind=engine)

Base = declarative_base()

def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()
