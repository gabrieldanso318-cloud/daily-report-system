"""Application configuration loaded from environment variables or .env."""

from functools import lru_cache
from pathlib import Path

from pydantic_settings import BaseSettings, SettingsConfigDict

# Project root folder (daily_report_system/)
PROJECT_ROOT = Path(__file__).resolve().parent.parent


class Settings(BaseSettings):
    """Central runtime settings.

    By default this uses a local SQLite database file so tests and initial setup
    run without installing a database server. For multi-user office use, set
    DATABASE_URL in `.env` to your PostgreSQL server address.
    """

    model_config = SettingsConfigDict(
        env_file=PROJECT_ROOT / ".env",
        env_file_encoding="utf-8",
        extra="ignore",
    )

    app_env: str = "development"
    database_url: str = f"sqlite:///{PROJECT_ROOT / 'data' / 'dev.db'}"
    file_vault_dir: Path = PROJECT_ROOT / "data" / "vault"
    sql_echo: bool = False

    def resolved_vault_dir(self) -> Path:
        """Return an absolute path for the immutable file vault."""
        if self.file_vault_dir.is_absolute():
            return self.file_vault_dir
        return (PROJECT_ROOT / self.file_vault_dir).resolve()


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    """Return cached settings instance."""
    return Settings()
