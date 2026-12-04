"""Application configuration and Excel styling constants for Sale Matcher."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from dotenv import load_dotenv

load_dotenv()


@dataclass(frozen=True)
class ExcelColors:
    """Hex fill colors (ARGB without #) for Excel cell annotations."""

    GREEN: str = "C6EFCE"   # All parameters matched
    RED: str = "FFC7CE"     # Specific parameter mismatched or missing
    YELLOW: str = "FFEB9C"  # Invoice file missing or duplicate Invoice Number


@dataclass
class AppConfig:
    """Runtime configuration for the Sale Matcher pipeline."""

    gemini_api_key: str = field(default_factory=lambda: os.getenv("GEMINI_API_KEY", ""))
    gemini_model: str = field(default_factory=lambda: os.getenv("GEMINI_MODEL", "gemini-3.5-flash-lite"))

    chandra_ocr_method: str = field(default_factory=lambda: os.getenv("CHANDRA_OCR_METHOD", "gemini_vision"))
    chandra_model_id: str = field(
        default_factory=lambda: os.getenv("CHANDRA_MODEL_ID", "datalab-to/chandra-ocr-2")
    )

    database_url: str = field(default_factory=lambda: os.getenv("DATABASE_URL", "sqlite:///./sale_matching.db"))
    allowed_roles: tuple[str, ...] = field(
        default_factory=lambda: tuple(
            r.strip().lower()
            for r in os.getenv("ALLOWED_ROLES", "").split(",")
            if r.strip()
        )
    )
    blocked_roles: tuple[str, ...] = ("po",)

    supported_invoice_extensions: tuple[str, ...] = (".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff")
    comment_author: str = "Sale Matcher AI"
