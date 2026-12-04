"""Unit and integration tests for Sale Matcher pipeline."""

from __future__ import annotations

import io
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import PatternFill

from src.config import ExcelColors
from src.invoice_matcher import LocalInvoiceRepository
from src.llm_comparator import ParameterComparisonResult
from src.pipeline import run_sale_matching_pipeline


class StubOcrEngine:
    """Stub OCR returning Invoice Number text per uploaded filename."""

    def extract_text(self, file_path: Path) -> str:
        name = file_path.name.lower()
        if "bill_a" in name:
            return (
                "SALES TAX INVOICE\n"
                "Invoice No.: SINV-101\n"
                "Invoice Date: 10-Apr-26\n"
                "Client: Delta Metals Pvt Ltd\n"
                "GSTIN: 29ABCDE1234F1Z5\n"
                "Material Type: Copper Scrap\n"
                "Quantity: 500\n"
                "Rate: 750.00\n"
            )
        return (
            "SALES TAX INVOICE\n"
            "Invoice No.: SINV-102\n"
            "Invoice Date: 12-Apr-26\n"
            "Client: Omega Traders\n"
            "GSTIN: 27ZZZZZ9999Z1Z1\n"
            "Material Type: Aluminium Scrap\n"
            "Quantity: 200\n"
            "Rate: 210.00\n"
        )


class StubSaleComparator:
    """Stub comparator simulating Sales Invoice parameter checks."""

    def compare(
        self,
        invoice_number: str,
        excel_params: dict[str, str],
        invoice_ocr_text: str,
        hsn_code: str | None = None,
    ) -> list[ParameterComparisonResult]:
        if invoice_number == "SINV-101":
            return [
                ParameterComparisonResult(
                    parameter_name=k, excel_value=v, invoice_value=v, status="MATCH", comment=""
                )
                for k, v in excel_params.items()
            ]
        results = []
        for k, v in excel_params.items():
            if k == "Rate":
                results.append(
                    ParameterComparisonResult(
                        parameter_name=k,
                        excel_value=v,
                        invoice_value="210.00",
                        status="MISMATCH",
                        comment=f"Mismatch: Excel='{v}' vs Invoice='210.00'",
                    )
                )
            else:
                results.append(
                    ParameterComparisonResult(
                        parameter_name=k, excel_value=v, invoice_value=v, status="MATCH", comment=""
                    )
                )
        return results


def test_sale_pipeline_matches_by_ocr_invoice_number_and_colors() -> None:
    repo = LocalInvoiceRepository(
        uploaded_files=[
            ("bill_a.pdf", b"%PDF-1.4 dummy a"),
            ("SINV-102.pdf", b"%PDF-1.4 dummy b"),
        ]
    )
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    headers = ["Invoice Number", "Invoice Date", "Client Name", "GST No", "Material Type", "Quantity", "Rate"]
    ws.append(headers)
    ws.append(["SINV-101", "10-Apr-26", "Delta Metals Pvt Ltd", "29ABCDE1234F1Z5", "Copper Scrap", "500", "750.00"])
    ws.append(["SINV-102", "12-Apr-26", "Omega Traders", "27ZZZZZ9999Z1Z1", "Aluminium Scrap", "200", "250.00"])
    ws.append(["SINV-102", "12-Apr-26", "Omega Traders", "27ZZZZZ9999Z1Z1", "Aluminium Scrap", "200", "250.00"])
    ws.append(["SINV-999", "15-Apr-26", "Unknown Client", "29AAAAA0000A1Z1", "Steel", "100", "100.00"])
    buf = io.BytesIO()
    wb.save(buf)

    result = run_sale_matching_pipeline(
        excel_bytes=buf.getvalue(),
        invoice_column="Invoice Number",
        parameter_columns=headers[1:],
        invoice_repo=repo,
        ocr_engine=StubOcrEngine(),
        comparator=StubSaleComparator(),
    )

    assert result.total_rows == 4
    assert result.matched_count == 1
    assert result.red_count == 1
    assert result.duplicate_count == 1
    assert result.yellow_count == 1

    out_wb = openpyxl.load_workbook(io.BytesIO(result.annotated_excel_bytes))
    out_ws = out_wb["Sales"]
    # Row 2 (SINV-101, matched via OCR content of bill_a.pdf): all Green
    for c in range(1, 8):
        assert out_ws.cell(row=2, column=c).fill.start_color.rgb.endswith(ExcelColors.GREEN)
    # Row 3 (SINV-102): Rate (col 7) Red + comment
    assert out_ws.cell(row=3, column=7).fill.start_color.rgb.endswith(ExcelColors.RED)
    assert "Mismatch" in out_ws.cell(row=3, column=7).comment.text
    # Row 4 (Duplicate SINV-102): Yellow + comment
    assert out_ws.cell(row=4, column=1).fill.start_color.rgb.endswith(ExcelColors.YELLOW)
    assert "duplicate" in out_ws.cell(row=4, column=1).comment.text.lower()
    # Row 5 (Missing SINV-999): Yellow + comment
    assert out_ws.cell(row=5, column=1).fill.start_color.rgb.endswith(ExcelColors.YELLOW)
    assert "not found" in out_ws.cell(row=5, column=1).comment.text.lower()


def test_sale_reupload_skips_green_and_highlights_fixed_row() -> None:
    repo = LocalInvoiceRepository(uploaded_files=[("SINV-102.pdf", b"%PDF-1.4 dummy b")])
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    headers = ["Invoice Number", "Invoice Date", "Client Name", "GST No", "Material Type", "Quantity", "Rate"]
    ws.append(headers)
    ws.append(["SINV-101", "10-Apr-26", "Delta Metals Pvt Ltd", "29ABCDE1234F1Z5", "Copper Scrap", "500", "750.00"])
    ws.append(["SINV-102", "12-Apr-26", "Omega Traders", "27ZZZZZ9999Z1Z1", "Aluminium Scrap", "200", "210.00"])

    green_fill = PatternFill(start_color=ExcelColors.GREEN, end_color=ExcelColors.GREEN, fill_type="solid")
    red_fill = PatternFill(start_color=ExcelColors.RED, end_color=ExcelColors.RED, fill_type="solid")
    for c in range(1, 8):
        ws.cell(row=2, column=c).fill = green_fill
    for c in range(2, 7):
        ws.cell(row=3, column=c).fill = green_fill
    ws.cell(row=3, column=7).fill = red_fill
    ws.cell(row=3, column=7).comment = Comment("Old Rate mismatch", "Sale Matcher AI")

    buf = io.BytesIO()
    wb.save(buf)

    class AllMatchComparator:
        def compare(
            self,
            invoice_number: str,
            excel_params: dict[str, str],
            invoice_ocr_text: str,
            hsn_code: str | None = None,
        ):
            return [
                ParameterComparisonResult(
                    parameter_name=k, excel_value=v, invoice_value=v, status="MATCH", comment=""
                )
                for k, v in excel_params.items()
            ]

    result = run_sale_matching_pipeline(
        excel_bytes=buf.getvalue(),
        invoice_column="Invoice Number",
        parameter_columns=headers[1:],
        invoice_repo=repo,
        ocr_engine=StubOcrEngine(),
        comparator=AllMatchComparator(),
    )

    assert result.matched_count == 2
    assert result.summaries[1].overall_status == "FIXED_MATCHED"

    out_wb = openpyxl.load_workbook(io.BytesIO(result.annotated_excel_bytes))
    out_ws = out_wb["Sales"]
    for c in range(1, 8):
        assert out_ws.cell(row=3, column=c).fill.start_color.rgb.endswith(ExcelColors.GREEN)
        assert out_ws.cell(row=3, column=c).border.left.style == "medium"
        assert out_ws.cell(row=3, column=c).border.left.color.rgb.endswith("006100")
    assert "corrected" in out_ws.cell(row=3, column=1).comment.text.lower()
    assert out_ws.cell(row=3, column=7).comment is None


def test_multi_hsn_part_b_and_same_hsn_duplicate() -> None:
    repo = LocalInvoiceRepository(uploaded_files=[("SINV-201.pdf", b"%PDF-1.4 dummy")])
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sales"
    headers = ["Invoice Number", "HSN", "Client Name", "Material Type", "Quantity", "Rate"]
    ws.append(headers)
    ws.append(["SINV-201", "85491900", "Delta Metals", "Black Mass", "500", "750.00"])
    ws.append(["SINV-201", "76020010", "Delta Metals", "Aluminium Scrap", "200", "210.00"])
    ws.append(["SINV-201", "76020010", "Delta Metals", "Aluminium Scrap", "200", "210.00"])
    buf = io.BytesIO()
    wb.save(buf)

    class HsnAwareComparator:
        def __init__(self) -> None:
            self.seen_hsns: list[str | None] = []

        def compare(
            self,
            invoice_number: str,
            excel_params: dict[str, str],
            invoice_ocr_text: str,
            hsn_code: str | None = None,
        ):
            self.seen_hsns.append(hsn_code)
            return [
                ParameterComparisonResult(
                    parameter_name=k, excel_value=v, invoice_value=v, status="MATCH", comment=""
                )
                for k, v in excel_params.items()
            ]

    comp = HsnAwareComparator()
    result = run_sale_matching_pipeline(
        excel_bytes=buf.getvalue(),
        invoice_column="Invoice Number",
        parameter_columns=headers[1:],
        invoice_repo=repo,
        ocr_engine=StubOcrEngine(),
        comparator=comp,
        hsn_column="HSN",
    )

    assert result.total_rows == 3
    assert result.matched_count == 2
    assert result.duplicate_count == 1
    assert comp.seen_hsns == ["85491900", "76020010"]
    assert result.summaries[0].invoice_number == "SINV-201 (Part A)"
    assert result.summaries[1].invoice_number == "SINV-201 (Part B)"
    assert result.summaries[2].overall_status == "DUPLICATE_INVOICE"


def test_deterministic_post_verify_material_client_gst() -> None:
    from src.llm_comparator import _post_verify_result

    # Partial material name must MISMATCH (even if LLM marked MATCH)
    mat_partial = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="Material Type",
            excel_value="LITHIUM ION CBAK 15 AH CELLS",
            invoice_value="LITHIUM ION LFP CBAK 15 AH CELLS",
            status="MATCH",
            comment="",
        )
    )
    assert mat_partial.status == "MISMATCH"

    # Private Limited vs Pvt Ltd must MISMATCH (even if LLM marked MATCH)
    cli_pvt = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="Client Name",
            excel_value="ABC Energy Private Limited",
            invoice_value="ABC ENERGY PVT LTD",
            status="MATCH",
            comment="",
        )
    )
    assert cli_pvt.status == "MISMATCH"

    # Exact same client name (case-insensitive) must MATCH
    cli_exact = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="Client Name",
            excel_value="ABC Energy Private Limited",
            invoice_value="abc energy private limited",
            status="MISMATCH",
            comment="Case",
        )
    )
    assert cli_exact.status == "MATCH"

    # Partial client name (e.g. ENERGIZING vs RECAP SYSTEM ENERGIZING) must MISMATCH even if LLM marked MATCH
    cli_partial = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="Client Name",
            excel_value="ENERGIZING",
            invoice_value="RECAP SYSTEM ENERGIZING",
            status="MATCH",
            comment="",
        )
    )
    assert cli_partial.status == "MISMATCH"

    gst = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="GST No",
            excel_value="29abcde 1234f1z5",
            invoice_value="29ABCDE1234F1Z5",
            status="MISMATCH",
            comment="Space/case",
        )
    )
    assert gst.status == "MATCH"

    # Misspelled material alphabet (COBALT OXID vs COBALT OXIDE) must MISMATCH
    oxid = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="Material Type",
            excel_value="COBALT OXID",
            invoice_value="COBALT OXIDE",
            status="MATCH",
            comment="",
        )
    )
    assert oxid.status == "MISMATCH"

    # Space-only difference in exact same material must MATCH
    ah_space = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="Material Type",
            excel_value="LITHIUM ION CBAK 15 AH CELLS",
            invoice_value="LITHIUM ION CBAK 15AH CELLS",
            status="MISMATCH",
            comment="Space",
        )
    )
    assert ah_space.status == "MATCH"

    diff_spec = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="Material Type",
            excel_value="LITHIUM ION BATTERY 48V",
            invoice_value="LITHIUM ION BATTERY 60V",
            status="MISMATCH",
            comment="Different voltage",
        )
    )
    assert diff_spec.status == "MISMATCH"

    # Extra location suffix in client name must MISMATCH
    cli_loc = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="Client Name",
            excel_value="VOLTRIVA ENERGY",
            invoice_value="VOLTRIVA ENERGY (HARYANA) PVT. LTD.",
            status="MATCH",
            comment="",
        )
    )
    assert cli_loc.status == "MISMATCH"

    cli_diff = _post_verify_result(
        ParameterComparisonResult(
            parameter_name="Client Name",
            excel_value="VOLTRIVA ENERGY",
            invoice_value="DELTA METALS PVT LTD",
            status="MISMATCH",
            comment="Different company",
        )
    )
    assert cli_diff.status == "MISMATCH"
