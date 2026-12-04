"""LLM parameter extraction and comparison for Sales Invoices using gemini-3.5-flash-lite."""

from __future__ import annotations

from difflib import SequenceMatcher
import re
from typing import Literal, Protocol
from pydantic import BaseModel, Field


def _norm_tokens(text: str) -> list[str]:
    return re.findall(r"[a-z0-9]+", text.lower())


def _material_names_match(ex: str, inv: str) -> bool:
    """Exact character/alphanumeric match for Material Type (ignoring case, spaces, punctuation)."""
    m_ex = "".join(_norm_tokens(ex))
    m_inv = "".join(_norm_tokens(inv))
    return bool(m_ex and m_inv and m_ex == m_inv)


def _norm_company(name: str) -> str:
    s = name.lower().replace("&", " and ")
    s = re.sub(r"\bm\s*/\s*s\.?\b", " ", s)
    s = re.sub(
        r"\b(private\s+limited|pvt\.?\s*ltd\.?|limited|ltd\.?|llp|inc\.?|co\.?|company)\b",
        " ",
        s,
    )
    return "".join(_norm_tokens(s))


def _client_names_match(ex: str, inv: str) -> bool:
    """Exact normalized match for Client Name (ignoring case, M/s prefix, legal suffixes, punctuation)."""
    c_ex = _norm_company(ex)
    c_inv = _norm_company(inv)
    return bool(c_ex and c_inv and c_ex == c_inv)


def _post_verify_result(item: ParameterComparisonResult) -> ParameterComparisonResult:
    """Deterministic verification layer enforcing exact Client/Material matching and numeric/GST rules."""
    if not item.invoice_value or not item.excel_value:
        return item

    pname = item.parameter_name.lower()
    ex = item.excel_value.strip()
    inv = item.invoice_value.strip()

    is_material = any(k in pname for k in ("material", "item", "description", "product", "goods"))
    is_client = any(k in pname for k in ("client", "customer", "party", "buyer", "vendor"))

    # Enforce exact normalized match for Client Name and Material Type even if LLM marked MATCH
    if item.status == "MATCH":
        if is_material and not _material_names_match(ex, inv):
            return item.model_copy(
                update={"status": "MISMATCH", "comment": f"Mismatch: Excel='{ex}' vs Invoice='{inv}'"}
            )
        if is_client and not _client_names_match(ex, inv):
            return item.model_copy(
                update={"status": "MISMATCH", "comment": f"Mismatch: Excel='{ex}' vs Invoice='{inv}'"}
            )
        return item

    if item.status != "MISMATCH":
        return item

    # 1. Material / Product description: exact normalized alphanumeric match
    if is_material:
        if _material_names_match(ex, inv):
            return item.model_copy(update={"status": "MATCH", "comment": ""})

    # 2. Client / Party / Vendor name: exact normalized company match
    if is_client:
        if _client_names_match(ex, inv):
            return item.model_copy(update={"status": "MATCH", "comment": ""})

    # 3. GSTIN / GST No: ignore spaces and case
    if "gst" in pname:
        if re.sub(r"\s+", "", ex).upper() == re.sub(r"\s+", "", inv).upper():
            return item.model_copy(update={"status": "MATCH", "comment": ""})

    # 4. Numeric tolerance (ignore commas, Rs., units)
    ex_num = re.sub(r"^(?:rs\.?|inr|₹)\s*", "", ex, flags=re.IGNORECASE).replace(",", "")
    ex_num = re.sub(r"\s*(?:kgs?|nos|pcs|mt)\.?$", "", ex_num, flags=re.IGNORECASE).strip()
    inv_num = re.sub(r"^(?:rs\.?|inr|₹)\s*", "", inv, flags=re.IGNORECASE).replace(",", "")
    inv_num = re.sub(r"\s*(?:kgs?|nos|pcs|mt)\.?$", "", inv_num, flags=re.IGNORECASE).strip()
    if re.fullmatch(r"\d+(?:\.\d+)?", ex_num) and re.fullmatch(r"\d+(?:\.\d+)?", inv_num):
        if abs(float(ex_num) - float(inv_num)) < 0.01:
            return item.model_copy(update={"status": "MATCH", "comment": ""})

    return item


class ParameterComparisonResult(BaseModel):
    """Comparison outcome for a single Excel parameter against the Sales Invoice."""

    parameter_name: str = Field(description="Exact parameter/column name from Excel.")
    excel_value: str = Field(description="Expected value from the Excel sheet.")
    invoice_value: str | None = Field(
        default=None,
        description="Value found in the Sales Invoice OCR text, or null if not present.",
    )
    status: Literal["MATCH", "MISMATCH", "MISSING"] = Field(
        description=(
            "MATCH if semantically equal (ignoring minor date/currency formatting differences); "
            "MISMATCH if present in invoice with a different value; "
            "MISSING if missing in Excel or not found in the Sales Invoice."
        )
    )
    comment: str = Field(
        default="",
        description="Clear explanation of what is wrong when status is MISMATCH or MISSING; empty if MATCH.",
    )


class InvoiceComparisonResponse(BaseModel):
    """Structured comparison response across all target parameters."""

    results: list[ParameterComparisonResult]


class InvoiceComparator(Protocol):
    """Abstract comparator interface."""

    def compare(
        self,
        invoice_number: str,
        excel_params: dict[str, str],
        invoice_ocr_text: str,
        hsn_code: str | None = None,
    ) -> list[ParameterComparisonResult]:
        """Compare Excel parameter values against extracted Sales Invoice text."""
        ...


class GeminiInvoiceComparator:
    """Uses gemini-3.5-flash-lite via google-genai to compare Sales Excel parameters against OCR text."""

    def __init__(self, api_key: str, model: str = "gemini-3.5-flash-lite") -> None:
        if not api_key:
            raise ValueError("GEMINI_API_KEY is required for GeminiInvoiceComparator.")
        from google import genai

        self._client = genai.Client(api_key=api_key)
        self._model = model

    def compare(
        self,
        invoice_number: str,
        excel_params: dict[str, str],
        invoice_ocr_text: str,
        hsn_code: str | None = None,
    ) -> list[ParameterComparisonResult]:
        from google.genai import types
        from src.gemini_utils import generate_with_retry_and_fallback

        params_block = "\n".join(
            f"- {name}: {val if val != '' else '<EMPTY IN EXCEL>'}"
            for name, val in excel_params.items()
        )
        hsn_instruction = (
            f"Target Line-Item HSN Code: {hsn_code}\n"
            "IMPORTANT: If this invoice contains multiple line items/products, match 'Material Type', "
            "'Quantity', 'Rate', and line-item values ONLY against the line item row that has "
            f"HSN/SAC code '{hsn_code}'.\n\n"
            if hsn_code
            else "\n"
        )

        prompt = (
            "You are a precise financial sales invoice auditor.\n"
            f"Invoice Number: {invoice_number}\n"
            f"{hsn_instruction}"
            "Compare the following parameters from the Sales Excel sheet against the Sales Tax Invoice OCR text.\n"
            "Rules:\n"
            "1. Return one result per parameter using the exact same parameter_name.\n"
            "2. Match Sales Invoice fields semantically by meaning:\n"
            "   - 'Invoice Date' / 'Date' matches the Invoice Date on the invoice.\n"
            "   - 'Client Name' / 'Customer' / 'Party Name' MUST match ONLY the Buyer (Bill to) / Consignee (Ship to) / Customer "
            "(NEVER match against the Seller/Supplier/Issuer company name at the top of the invoice).\n"
            "   - 'GST No' / 'GSTIN' matches ONLY the Buyer / Client GSTIN (not the Seller's GSTIN).\n"
            "   - 'Material Type' / 'Material' / 'Item' matches the Description of Goods / Material line.\n"
            "   - 'Quantity' / 'QTY' matches Quantity (Kg / MT / Nos / Pcs).\n"
            "   - 'Rate' / 'Unit Rate' / 'Price' matches Rate / Unit Price.\n"
            "3. Mark status as MATCH if the invoice value matches the Excel value:\n"
            "   - Dates & Numbers: treat '01/11/2026' vs '2026-11-01', '10-Apr-26' vs '10/04/2026', "
            "'1,755.65' vs '1755.65', 'Rs. 692.18' vs '692.18', and '500 kg' vs '500' as MATCH.\n"
            "   - Units & Categories: treat 'KGS' vs 'Kg'/'KG', 'NOS' vs 'Nos'/'Pcs', and 'Sales / B2B' vs 'B2B' as MATCH.\n"
            "   - Client Name: MUST match the EXACT company name (all words and exact spelling/characters). "
            "Only ignore case, 'M/S' / 'M/s' prefix, dots/commas/hyphens, '&' vs 'and', spaces, and legal suffix variations "
            "('Pvt Ltd' / 'Pvt. Ltd.' / 'Private Limited', 'Ltd' / 'Limited', 'LLP', 'Co.' / 'Company'). "
            "If ANY word or letter is missing, added, or misspelled (e.g., 'ENERGIZING' vs 'RECAP SYSTEM ENERGIZING'), mark MISMATCH.\n"
            "   - GST No / GSTIN: ignore spaces and letter casing, but mark MISMATCH if any character or digit differs.\n"
            "   - Material Type: MUST match the EXACT material/item name (all words and exact spelling/characters). "
            "Only ignore case, spaces, and punctuation (e.g., '15 AH' vs '15AH'). "
            "If ANY word, letter, or spec is missing, added, or misspelled (e.g., 'COBALT OXID' vs 'COBALT OXIDE', or 'Black Mass' vs 'Black Mass Scrap'), mark MISMATCH.\n"
            "4. Mark status as MISMATCH if the parameter exists in the invoice but has a different value, "
            "and write a concise comment (e.g., \"Mismatch: Excel='692.18' vs Invoice='700.00'\").\n"
            "5. For all numeric values (quantities, rates, amounts, taxes), format invoice_value and comment numbers "
            "as a plain full number with a full stop '.' for decimals and NO commas or currency symbols "
            "(e.g., '1433966.66' instead of 'Rs. 1,433,966.66').\n"
            "6. Mark status as MISSING if the value is empty in Excel OR cannot be found in the Sales Invoice, "
            "and write a concise comment explaining what is missing.\n"
            "7. If MATCH, leave comment empty.\n\n"
            f"Excel Parameters:\n{params_block}\n\n"
            f"Sales Invoice OCR Text:\n{invoice_ocr_text}"
        )

        response = generate_with_retry_and_fallback(
            client=self._client,
            primary_model=self._model,
            contents=prompt,
            config=types.GenerateContentConfig(
                temperature=0.0,
                response_mime_type="application/json",
                response_schema=InvoiceComparisonResponse,
            ),
        )

        parsed = response.parsed
        if parsed is None:
            parsed = InvoiceComparisonResponse.model_validate_json(response.text)
        return [_post_verify_result(r) for r in parsed.results]
