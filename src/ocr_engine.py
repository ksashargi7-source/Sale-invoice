"""OCR engine supporting Gemini Vision, Chandra 2 OCR, and PyMuPDF digital-PDF fallback."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Protocol
from PIL import Image


class OcrEngine(Protocol):
    """Abstract OCR interface returning extracted markdown/text for an invoice."""

    def extract_text(self, file_path: Path) -> str:
        """Extract structured text/markdown from a PDF or image file."""
        ...


def _import_pymupdf():
    try:
        import pymupdf
        return pymupdf
    except ImportError:
        import fitz
        return fitz


def _pdf_to_images(pdf_path: Path, dpi: int = 200) -> list[Image.Image]:
    """Render each page of a PDF into a PIL Image using PyMuPDF."""
    pymupdf = _import_pymupdf()

    images: list[Image.Image] = []
    with pymupdf.open(pdf_path) as doc:
        for page in doc:
            pix = page.get_pixmap(dpi=dpi)
            mode = "RGBA" if pix.alpha else "RGB"
            img = Image.frombytes(mode, [pix.width, pix.height], pix.samples)
            if img.mode != "RGB":
                img = img.convert("RGB")
            images.append(img)
    return images


def _load_images(file_path: Path) -> list[Image.Image]:
    """Load an invoice (PDF or image) as a list of RGB PIL Images."""
    if file_path.suffix.lower() == ".pdf":
        return _pdf_to_images(file_path)
    img = Image.open(file_path)
    if img.mode != "RGB":
        img = img.convert("RGB")
    return [img]


class Chandra2OcrEngine:
    """OCR wrapper supporting gemini_vision, chandra-ocr (hf / vllm), and pymupdf_fallback."""

    _manager_cache: dict[str, object] = {}

    def __init__(
        self,
        method: str = "gemini_vision",
        model_id: str = "datalab-to/chandra-ocr-2",
        gemini_api_key: str = "",
        gemini_model: str = "gemini-3.5-flash-lite",
    ) -> None:
        self.method = method.lower().strip()
        self.model_id = model_id
        self.gemini_api_key = gemini_api_key
        self.gemini_model = gemini_model

    def extract_text(self, file_path: Path) -> str:
        """Extract markdown/text from a Sales Invoice, using exact digital PDF text when available."""
        if self.method == "pymupdf_fallback":
            return self._extract_with_pymupdf(file_path)

        # Fast & 100% exact path for digital PDFs: use embedded text per page when present,
        # and only run Vision/Chandra OCR on scanned/image-only pages.
        if file_path.suffix.lower() == ".pdf" and self.method == "gemini_vision":
            return self._extract_pdf_hybrid_gemini(file_path)

        images = _load_images(file_path)
        if not images:
            return ""

        if self.method == "gemini_vision":
            return self._extract_with_gemini_vision(images)
        if self.method in ("hf", "vllm"):
            return self._extract_with_chandra_manager(images, self.method)

        raise ValueError(
            f"Unsupported CHANDRA_OCR_METHOD '{self.method}'. "
            "Use 'gemini_vision', 'hf', 'vllm', or 'pymupdf_fallback'."
        )

    def _extract_pdf_hybrid_gemini(self, pdf_path: Path) -> str:
        """Use exact PyMuPDF text for digital pages and Gemini Vision only for scanned pages."""
        pymupdf = _import_pymupdf()

        pages_text: list[str] = []
        scanned_images: list[tuple[int, Image.Image, str]] = []

        with pymupdf.open(pdf_path) as doc:
            for idx, page in enumerate(doc):
                raw_text = page.get_text("text").strip()
                has_images = len(page.get_images()) > 0
                has_invoice_kw = any(
                    k in raw_text.lower()
                    for k in ("invoice", "gst", "total", "qty", "quantity", "rate", "tax", "bill")
                )
                is_digital = (
                    len(raw_text) >= 300
                    or (len(raw_text) >= 150 and (not has_images or has_invoice_kw))
                )
                if is_digital:
                    pages_text.append(raw_text)
                else:
                    pix = page.get_pixmap(dpi=180)
                    mode = "RGBA" if pix.alpha else "RGB"
                    img = Image.frombytes(mode, [pix.width, pix.height], pix.samples)
                    if img.mode != "RGB":
                        img = img.convert("RGB")
                    pages_text.append("")
                    scanned_images.append((idx, img, raw_text))

        if scanned_images:
            def _ocr_one(item: tuple[int, Image.Image, str]) -> tuple[int, str]:
                p_idx, img, fallback_raw = item
                ocr_txt = self._extract_with_gemini_vision([img]).strip()
                if fallback_raw and fallback_raw not in ocr_txt:
                    ocr_txt = f"{ocr_txt}\n{fallback_raw}".strip() if ocr_txt else fallback_raw
                return p_idx, ocr_txt

            with ThreadPoolExecutor(max_workers=min(4, len(scanned_images))) as pool:
                for p_idx, ocr_txt in pool.map(_ocr_one, scanned_images):
                    pages_text[p_idx] = ocr_txt

        return "\n\n---\n\n".join(t for t in pages_text if t)

    def _extract_with_gemini_vision(self, images: list[Image.Image]) -> str:
        """Extract structured Markdown from scanned invoice images using Gemini Vision."""
        if not self.gemini_api_key:
            raise ValueError("GEMINI_API_KEY is required for 'gemini_vision' OCR mode.")
        from google import genai
        from src.gemini_utils import generate_with_retry_and_fallback

        client = genai.Client(api_key=self.gemini_api_key)
        prompt = (
            "Extract all text, tables, headers, and key-value fields from this sales tax invoice image "
            "into clean Markdown. Preserve exact Invoice Number, Invoice Date, Client/Buyer Name, "
            "Buyer GSTIN/GST No, Material/Item Description, Quantity, Rate, and Total values."
        )
        pages_text: list[str] = []
        for img in images:
            resp = generate_with_retry_and_fallback(
                client=client,
                primary_model=self.gemini_model,
                contents=[prompt, img],
            )
            if resp.text:
                pages_text.append(resp.text.strip())
        return "\n\n---\n\n".join(pages_text)

    def _extract_with_chandra_manager(self, images: list[Image.Image], method: str) -> str:
        try:
            from chandra.model import InferenceManager
            from chandra.model.schema import BatchInputItem
        except ImportError as exc:
            raise ImportError(
                f"Chandra 2 OCR ('{method}' mode) requires 'chandra-ocr'."
            ) from exc

        if method not in self._manager_cache:
            self._manager_cache[method] = InferenceManager(method=method)

        manager = self._manager_cache[method]
        batch = [BatchInputItem(image=img, prompt_type="ocr_layout") for img in images]
        results = manager.generate(batch)
        return "\n\n---\n\n".join(r.markdown for r in results if getattr(r, "markdown", ""))

    @staticmethod
    def _extract_with_pymupdf(file_path: Path) -> str:
        if file_path.suffix.lower() != ".pdf":
            raise RuntimeError("pymupdf_fallback only supports digital PDFs.")
        import pymupdf

        with pymupdf.open(file_path) as doc:
            return "\n\n---\n\n".join(page.get_text("text") for page in doc).strip()
