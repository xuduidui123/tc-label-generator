"""CDU settings in PostgreSQL (cloud) or SQLite (local).

Top-level Streamlit secrets are exported as environment variables. A configured
cloud connection must never silently fall back to temporary local storage.
"""
import os
import sqlite3
import shlex
from urllib.parse import urlsplit
from pathlib import Path
from rules import cdu_df_to_map


class StorageError(RuntimeError):
    """Safe public error: never expose connection strings or passwords."""


def _connection_url(value):
    """Accept Neon Copy's URL or exact psql 'URL' wrapper; never execute shell text."""
    value = value.strip()
    if value.startswith('psql ') or value[:1] in ('\"', "'"):
        try:
            parts = shlex.split(value)
        except ValueError:
            raise StorageError('[CDU-CONFIG] 连接地址引号不完整，请重新复制 Neon Connect 中的连接地址。') from None
        if len(parts) == 2 and parts[0] == 'psql':
            value = parts[1]
        elif len(parts) == 1:
            value = parts[0]
        else:
            raise StorageError('[CDU-CONFIG] 请只填写 postgresql:// 开头的连接地址，不要填写额外命令参数。')
    try:
        parsed = urlsplit(value)
        if parsed.scheme not in ('postgresql', 'postgres') or not parsed.hostname or any(c.isspace() for c in value):
            raise ValueError()
        parsed.port
    except ValueError:
        raise StorageError('[CDU-CONFIG] CDU_DATABASE_URL 格式不正确，请在 Streamlit Secrets 填入 Neon 的完整 PostgreSQL 连接地址。') from None
    return value


def _safe_error(exc):
    # Only fixed messages leave this function. Never echo driver text/DSNs.
    if isinstance(exc, StorageError):
        return str(exc)
    state = getattr(exc, 'sqlstate', None)
    message = str(exc).lower()
    if isinstance(exc, ImportError):
        return '[CDU-DRIVER] 数据库驱动未安装或无法加载，请确认 requirements.txt 包含 psycopg[binary]，再重启网站。'
    if state in ('28P01', '28000') or 'password authentication failed' in message:
        return '[CDU-AUTH] 数据库身份验证失败，请从 Neon Connect 重新复制当前连接地址到 Streamlit Secrets。'
    if state == '42501' or 'permission denied' in message:
        return '[CDU-PERMISSION] 数据库账号缺少 CDU 表的建表或读写权限，请选择有权限的 Neon 角色。'
    if state == '3D000' or ('database' in message and 'does not exist' in message):
        return '[CDU-DATABASE] 连接地址指定的数据库不存在，请核对 Neon Connect 选择的数据库。'
    if any(t in message for t in ('could not translate host', 'name or service not known', 'getaddrinfo', 'resolve host')):
        return '[CDU-DNS] 无法解析数据库地址，请核对 Neon 连接地址的主机名是否完整。'
    if any(t in message for t in ('timeout', 'timed out', 'connection refused', 'network is unreachable', 'could not connect')):
        return '[CDU-NETWORK] 数据库连接超时或不可达，请检查 Neon 项目状态及网络，然后刷新重试。'
    if state in ('42P01', '42703'):
        return '[CDU-SCHEMA] CDU 数据表结构与程序不一致，需要检查数据库表结构。'
    if 'invalid connection option' in message or 'missing "="' in message:
        return '[CDU-CONFIG] 连接参数无法识别，请重新复制 PostgreSQL 连接地址，不要包含 psql 命令的额外参数。'
    return '[CDU-UNKNOWN] 数据库操作失败，原因尚未确定，请检查 Neon 服务状态或联系维护人员。'


def cloud_configured():
    return bool(os.environ.get('CDU_DATABASE_URL', '').strip())


def store_path():
    return Path(os.environ.get('CDU_DB_PATH', str(Path(__file__).resolve().parent / 'data' / 'cdu.sqlite3')))


def _connect(path=None):
    url = os.environ.get('CDU_DATABASE_URL', '').strip() if path is None else ''
    if url:
        import psycopg
        db = psycopg.connect(_connection_url(url), connect_timeout=10, sslmode='require')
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
    except Exception as exc:
        raise StorageError(_safe_error(exc)) from None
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
    except Exception as exc:
        if db is not None:
            try:
                db.rollback()
            except Exception:
                pass
        raise StorageError('CDU 设置未保存：' + _safe_error(exc)) from None
    finally:
        if db is not None:
            db.close()
