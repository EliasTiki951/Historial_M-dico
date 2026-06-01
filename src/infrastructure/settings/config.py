from pathlib import Path
import os
from typing import Dict

BASE_DIR = Path(__file__).resolve().parents[3]
ENV_PATH = BASE_DIR / ".env"


def _load_dotenv(path: Path) -> None:
    if not path.exists():
        return

    with path.open(encoding="utf-8") as env_file:
        for line in env_file:
            stripped = line.strip()
            if not stripped or stripped.startswith("#") or "=" not in stripped:
                continue
            key, value = stripped.split("=", 1)
            key = key.strip()
            value = value.strip().strip('"').strip("'")
            if key and key not in os.environ:
                os.environ[key] = value


_load_dotenv(ENV_PATH)


class DBConfig:
    def __init__(self) -> None:
        self.host = os.getenv("MEDICO_DB_HOST")
        self.user = os.getenv("MEDICO_DB_USER")
        self.password = os.getenv("MEDICO_DB_PASSWORD")
        self.database = os.getenv("MEDICO_DB_NAME")

    def as_dict(self) -> Dict[str, str]:
        return {
            "host": self.host,
            "user": self.user,
            "password": self.password,
            "database": self.database,
        }


def get_db_config() -> Dict[str, str]:
    return DBConfig().as_dict()
