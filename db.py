import psycopg2
import os
from db_config import DB_CONFIG


def _enforce_least_privilege_db_user():
    """
    Production-safe guard:
    Prevent running app with PostgreSQL superuser unless explicitly allowed.
    """
    db_user = str(DB_CONFIG.get("user", "")).strip().lower()
    allow_superuser = os.getenv("ALLOW_POSTGRES_DB_USER", "").strip().lower() in {"1", "true", "yes"}
    if db_user == "postgres" and not allow_superuser:
        raise ConnectionError(
            "❌ Güvenlik politikası: Uygulama 'postgres' süper kullanıcı ile çalıştırılamaz.\n\n"
            "Lütfen sınırlı yetkili bir DB kullanıcısı oluşturun ve DB_USER değişkenini ona ayarlayın.\n"
            "Sadece yerel/geçici test için ALLOW_POSTGRES_DB_USER=true ayarlayabilirsiniz."
        )


def get_connection():
    """Get database connection with error handling"""
    try:
        _enforce_least_privilege_db_user()
        conn = psycopg2.connect(**DB_CONFIG)
        return conn
    except psycopg2.OperationalError as e:
        error_msg = str(e)
        if "could not connect" in error_msg.lower() or "connection refused" in error_msg.lower():
            raise ConnectionError(
                "❌ Could not establish database connection!\n\n"
                "Please check:\n"
                "1. Is PostgreSQL service running? (services.msc)\n"
                "2. Are the information in db_config.py correct?\n"
                "3. Is firewall blocking the connection?\n\n"
                f"Error details: {error_msg}"
            )
        elif "password authentication failed" in error_msg.lower():
            raise ConnectionError(
                "❌ Password error!\n\n"
                "The password in db_config.py may be incorrect.\n"
                f"Error details: {error_msg}"
            )
        elif "database" in error_msg.lower() and "does not exist" in error_msg.lower():
            raise ConnectionError(
                "❌ Database not found!\n\n"
                "The wholesale_db database does not exist.\n"
                "Please run init_db.py file.\n\n"
                f"Error details: {error_msg}"
            )
        else:
            raise ConnectionError(f"❌ Database connection error: {error_msg}")
    except Exception as e:
        raise ConnectionError(f"❌ Unexpected error: {str(e)}")

