import os


def _env_bool(name, default=False):
    """把环境变量解析成布尔值，大小写不敏感，缺省用 default。"""
    val = os.getenv(name)
    if val is None:
        return default
    return val.strip().lower() in ("1", "true", "yes", "on")


def _env_int(name, default):
    val = os.getenv(name)
    if val is None or val.strip() == "":
        return default
    try:
        return int(val)
    except ValueError:
        raise RuntimeError(f"环境变量 {name} 必须是整数，当前值: {val!r}")


class Config:
    DEBUG = _env_bool("DEBUG", False)
    DATABASE_URI='sqlite:///database.db'
    SECRET_KEY = 'e48e2ea59f5c3046fb6c023944d9522be83a01a07fb9799d1c1a6bac326881c2'
    SESSION_COOKIE_SECURE=True
    SESSION_COOKIE_HTTPONLY=True
    SESSION_COOKIE_SAMESITE='Lax'

    # 生产服务器参数
    APP_HOST = os.getenv("APP_HOST", "0.0.0.0")
    APP_PORT = _env_int("APP_PORT", 8000)
    APP_THREADS = _env_int("APP_THREADS", 4)

    # 结构性差异集中在这里，而不是散落在 app.py
    if DEBUG:
        LOG_LEVEL = "DEBUG"
    else:
        LOG_LEVEL = "INFO"