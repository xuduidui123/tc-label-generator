"""CDU settings in PostgreSQL (cloud) or SQLite (local).

Top-level Streamlit secrets are exported as environment variables. A configured
cloud connection must never silently fall back to temporary local storage.
"""
import os
import sqlite3
from pathlib import Path
from rules import cdu_df_to_map


class StorageError(RuntimeError):
    """Safe public error: never expose connection strings or passwords."""


def cloud_configured():
    return bool(os.environ.get('CDU_DATABASE_URL', '').strip())


def store_path():
    return Path(os.environ.get('CDU_DB_PATH', str(Path(__file__).resolve().parent / 'data' / 'cdu.sqlite3')))


def _connect(path=None):
    url = os.environ.get('CDU_DATABASE_URL', '').strip() if path is None else ''
    if url:
        import psycopg
        db = psycopg.connect(url, connect_timeout=10, sslmode='require')
        return db, '%s'
    path = Path(path) if path is not None else store_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    return sqlite3.connect(path, timeout=10), '?'


def _initialize(db):
    db.execute('CREATE TABLE IF NOT EXISTS cdu (itf TEXT PRIMARY KEY, outer_flag TEXT NOT NULL, inner_flag TEXT NOT NULL)')


def load_settings(path=None):
    db = None
    try:
        db, _ = _connect(path)
        _initialize(db)
        rows = db.execute('SELECT itf, outer_flag, inner_flag FROM cdu').fetchall()
        db.commit()
        return {itf: (outer, inner) for itf, outer, inner in rows}
    except Exception:
        raise StorageError('无法读取 CDU 设置，请检查数据库连接配置、网络或服务状态。') from None
    finally:
        if db is not None:
            db.close()


def save_settings(frame, path=None, inner_only=False):
    settings = cdu_df_to_map(frame)  # Validate ALL rows before writing.
    db = None
    try:
        db, placeholder = _connect(path)
        _initialize(db)
        values = ', '.join([placeholder] * 3)
        update = 'inner_flag=excluded.inner_flag' if inner_only else 'outer_flag=excluded.outer_flag, inner_flag=excluded.inner_flag'
        for itf, (outer, inner) in settings.items():
            db.execute(f'INSERT INTO cdu VALUES ({values}) ON CONFLICT(itf) DO UPDATE SET {update}', (itf, outer, inner))
        db.commit()
    except Exception:
        if db is not None:
            db.rollback()
        raise StorageError('CDU 设置未保存，请检查数据库连接配置、网络或服务状态后重试。') from None
    finally:
        if db is not None:
            db.close()
