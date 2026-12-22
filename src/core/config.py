"""Application configuration loaded from environment variables and .env."""

from __future__ import annotations

from functools import lru_cache
from pathlib import Path
from typing import Literal

from pydantic import Field, field_validator
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    """Runtime settings for the Excel MCP Server."""

    model_config = SettingsConfigDict(
        env_prefix="EXCEL_MCP_",
        env_file=".env",
        env_file_encoding="utf-8",
        extra="ignore",
    )

    workspace_dir: Path = Field(
        default=Path("./workspace"),
        description="Root directory permitted for Excel file access.",
    )
    transport: Literal["stdio", "streamable-http"] = Field(
        default="stdio",
        description="MCP server transport mode.",
    )
    host: str = Field(default="127.0.0.1", description="Host for HTTP transport.")
    port: int = Field(default=8000, ge=1, le=65535, description="Port for HTTP transport.")

    # Security & limits
    read_only: bool = Field(
        default=False,
        description="When True, disables all mutating operations.",
    )
    allow_xlsm: bool = Field(
        default=True,
        description="Allow reading .xlsm files (macros are never executed).",
    )
    xlsm_read_only: bool = Field(
        default=True,
        description="Prevent modifying .xlsm files to avoid macro/feature loss.",
    )
    max_file_size_mb: float = Field(
        default=50.0,
        gt=0,
        description="Maximum allowed Excel file size in megabytes.",
    )
    max_rows: int = Field(
        default=1000,
        ge=1,
        description="Default maximum rows returned per read request.",
    )
    max_cells: int = Field(
        default=25000,
        ge=1,
        description="Maximum cells allowed in a single read/write operation.",
    )

    # Backups
    enable_backups: bool = Field(
        default=True,
        description="Create backups before high-impact workbook modifications.",
    )
    backup_dir: str = Field(
        default=".backups",
        description="Subdirectory inside workspace for storing backups.",
    )

    # Optional LibreOffice formula recalculation
    enable_libreoffice: bool = Field(
        default=False,
        description="Enable optional LibreOffice headless formula recalculation.",
    )
    libreoffice_path: str = Field(
        default="soffice",
        description="Path or command name for LibreOffice soffice binary.",
    )

    log_level: str = Field(default="INFO", description="Logging level.")

    @field_validator("workspace_dir", mode="before")
    @classmethod
    def _coerce_workspace(cls, v: str | Path) -> Path:
        return Path(v).expanduser().resolve()

    @property
    def max_file_size_bytes(self) -> int:
        return int(self.max_file_size_mb * 1024 * 1024)

    @property
    def resolved_backup_dir(self) -> Path:
        return (self.workspace_dir / self.backup_dir).resolve()

    def ensure_workspace(self) -> Path:
        """Ensure the workspace directory exists and return its resolved path."""
        self.workspace_dir.mkdir(parents=True, exist_ok=True)
        return self.workspace_dir


@lru_cache(maxsize=1)
def get_settings() -> Settings:
    """Return cached Settings instance."""
    settings = Settings()
    settings.ensure_workspace()
    return settings


def reset_settings() -> None:
    """Clear cached settings (useful for tests or runtime reconfiguration)."""
    get_settings.cache_clear()
