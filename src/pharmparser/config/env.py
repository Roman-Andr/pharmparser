"""Environment-variable overrides.

Values may also be read from a ``.env`` file. Environment values win over the
config file::

    PHARMPARSER_FILE_NAME=report.xlsx uv run pharmparser

The pre-2026 ``PHARMPARSER_COOKIE`` and ``PHARMPARSER_CSRF`` overrides are gone
with the session the old endpoint needed; if still set they are ignored.
"""

from pydantic_settings import BaseSettings, SettingsConfigDict

from .models import AppConfig


class EnvOverrides(BaseSettings):
    """Settings that may be supplied by the environment instead of the config file."""

    model_config = SettingsConfigDict(
        env_prefix="PHARMPARSER_",
        env_file=".env",
        env_file_encoding="utf-8",
        extra="ignore",
    )

    file_name: str | None = None
    """Output workbook name, overriding ``settings.fileName``."""

    def apply(self, config: AppConfig) -> AppConfig:
        """Return ``config`` with any environment overrides layered on top."""
        if self.file_name is None:
            return config
        settings = config.settings.model_copy(update={"file_name": self.file_name})
        return config.model_copy(update={"settings": settings})
