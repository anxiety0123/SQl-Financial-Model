"""
db/init_db.py
-------------
Creates the SQLite database and runs schema.sql.
Run once: python db/init_db.py
"""

import sqlite3
from pathlib import Path


DB_PATH = Path("db/financial_model.db")
SCHEMA_PATH = Path("db/schema.sql")


def init_db(db_path: Path = DB_PATH) -> sqlite3.Connection:
    db_path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row  # return rows as dicts

    schema = SCHEMA_PATH.read_text()

    # SQLite doesn't support multi-statement execute — split on semicolons
    statements = [s.strip() for s in schema.split(";") if s.strip()]
    for stmt in statements:
        try:
            conn.execute(stmt)
        except sqlite3.OperationalError as e:
            # Ignore "already exists" errors on re-init
            if "already exists" not in str(e):
                print(f"[WARN] SQL error: {e}\n  Statement: {stmt[:80]}...")

    conn.commit()
    print(f"[OK] Database initialized at {db_path.resolve()}")
    return conn


def get_conn(db_path: Path = DB_PATH) -> sqlite3.Connection:
    """Get a connection to an existing database."""
    if not db_path.exists():
        raise FileNotFoundError(
            f"Database not found at {db_path}. Run: python db/init_db.py"
        )
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


if __name__ == "__main__":
    init_db()
