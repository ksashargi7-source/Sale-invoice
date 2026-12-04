"""Local uploaded invoice repository matching files by Invoice Number (filename or OCR text)."""

from __future__ import annotations

from dataclasses import dataclass
import io
from pathlib import Path
import re
import tempfile
import threading
import zipfile

from src.ocr_engine import OcrEngine


@dataclass
class UploadedInvoiceFile:
    """Represents a single uploaded invoice file saved to a temp workspace."""

    name: str
    path: Path


@dataclass
class InvoiceLookupResult:
    """Result of matching an Excel Invoice Number to an uploaded invoice file."""

    invoice_number: str
    invoice_found: bool
    invoice_path: Path | None = None
    invoice_name: str | None = None
    ocr_text: str | None = None
    error_reason: str | None = None


def _alnum_norm(value: str) -> str:
    """Normalize string to lowercase alphanumeric for resilient Invoice Number matching."""
    return re.sub(r"[^a-z0-9]", "", value.lower())


class LocalInvoiceRepository:
    """Indexes uploaded PDF/image/ZIP invoice files and matches them by Invoice Number."""

    def __init__(
        self,
        uploaded_files: list[tuple[str, bytes]],
        supported_extensions: tuple[str, ...] = (".pdf", ".png", ".jpg", ".jpeg", ".tif", ".tiff"),
    ) -> None:
        self.supported_extensions = supported_extensions
        self._temp_dir = Path(tempfile.mkdtemp(prefix="sale_matcher_"))
        self.files: list[UploadedInvoiceFile] = []
        self._ocr_cache: dict[str, str] = {}
        self._ocr_lock = threading.Lock()
        self._load_uploads(uploaded_files)

    def _load_uploads(self, uploaded_files: list[tuple[str, bytes]]) -> None:
        idx = 0
        for raw_name, data in uploaded_files:
            lower_name = raw_name.lower()
            if lower_name.endswith(".zip"):
                with zipfile.ZipFile(io.BytesIO(data)) as zf:
                    for member in zf.infolist():
                        if member.is_dir():
                            continue
                        member_name = Path(member.filename).name
                        if not member_name or not member_name.lower().endswith(self.supported_extensions):
                            continue
                        idx += 1
                        dest = self._temp_dir / f"{idx:04d}_{member_name}"
                        dest.write_bytes(zf.read(member))
                        self.files.append(UploadedInvoiceFile(name=member_name, path=dest))
            elif lower_name.endswith(self.supported_extensions):
                idx += 1
                clean_name = Path(raw_name).name
                dest = self._temp_dir / f"{idx:04d}_{clean_name}"
                dest.write_bytes(data)
                self.files.append(UploadedInvoiceFile(name=clean_name, path=dest))

    def get_ocr_text(self, file_path: Path, ocr_engine: OcrEngine) -> str:
        """Extract and cache OCR text for an invoice file (thread-safe)."""
        key = str(file_path)
        with self._ocr_lock:
            cached = self._ocr_cache.get(key)
        if cached is not None:
            return cached
        extracted = ocr_engine.extract_text(file_path)
        with self._ocr_lock:
            self._ocr_cache[key] = extracted
        return extracted

    def find_invoice(self, invoice_number: str, ocr_engine: OcrEngine) -> InvoiceLookupResult:
        """Find the uploaded invoice file matching the given Invoice Number."""
        inv_clean = str(invoice_number).strip()
        if not inv_clean:
            return InvoiceLookupResult(
                invoice_number=inv_clean,
                invoice_found=False,
                error_reason="Invoice Number is empty in Excel.",
            )

        if not self.files:
            return InvoiceLookupResult(
                invoice_number=inv_clean,
                invoice_found=False,
                error_reason="No invoice files were uploaded.",
            )

        inv_norm = _alnum_norm(inv_clean)
        inv_lower = inv_clean.lower()

        # 1. Fast filename match
        for f in self.files:
            stem_norm = _alnum_norm(Path(f.name).stem)
            if inv_norm and (inv_norm == stem_norm or inv_norm in stem_norm):
                text = self.get_ocr_text(f.path, ocr_engine)
                return InvoiceLookupResult(
                    invoice_number=inv_clean,
                    invoice_found=True,
                    invoice_path=f.path,
                    invoice_name=f.name,
                    ocr_text=text,
                )

        # 2. Fallback: scan OCR text of uploaded files to locate matching Invoice Number
        for f in self.files:
            text = self.get_ocr_text(f.path, ocr_engine)
            if not text:
                continue
            if inv_lower in text.lower() or (inv_norm and inv_norm in _alnum_norm(text)):
                return InvoiceLookupResult(
                    invoice_number=inv_clean,
                    invoice_found=True,
                    invoice_path=f.path,
                    invoice_name=f.name,
                    ocr_text=text,
                )

        return InvoiceLookupResult(
            invoice_number=inv_clean,
            invoice_found=False,
            error_reason=f"Invoice '{inv_clean}' not found in uploaded invoice files.",
        )
