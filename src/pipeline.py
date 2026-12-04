"""End-to-end Sale Matcher pipeline orchestrator (Excel + Local Invoices)."""

from __future__ import annotations

from dataclasses import dataclass
import re
from typing import Callable

from src.config import ExcelColors
from src.excel_processor import (
    CellAnnotation,
    apply_annotations_to_excel,
    read_excel_rows,
)
from src.invoice_matcher import LocalInvoiceRepository
from src.llm_comparator import InvoiceComparator
from src.ocr_engine import OcrEngine


def _format_plain_number(val: str | None) -> str:
    """Strip commas and currency prefixes from numeric strings, keeping '.' decimal."""
    if not val:
        return ""
    s = val.strip()
    cleaned = re.sub(r"^(?:Rs\.?|INR|₹)\s*", "", s, flags=re.IGNORECASE).strip()
    if re.fullmatch(r"[\d,]+(?:\.\d+)?", cleaned):
        return cleaned.replace(",", "")
    return s


@dataclass
class RowMatchSummary:
    """Per-row summary for UI reporting."""

    row_index: int
    invoice_number: str
    overall_status: str  # "MATCHED", "FIXED_MATCHED", "DISCREPANCY", "INVOICE_MISSING", "DUPLICATE_INVOICE"
    invoice_file: str | None
    details: str
    parameter_statuses: dict[str, str] | None = None
    parameter_display: dict[str, str] | None = None


@dataclass
class PipelineResult:
    """Final output containing the annotated Excel bytes and row-level summaries."""

    annotated_excel_bytes: bytes
    summaries: list[RowMatchSummary]
    total_rows: int
    matched_count: int
    red_count: int
    yellow_count: int
    duplicate_count: int = 0
    unmatched_files: list[str] | None = None


def run_sale_matching_pipeline(
    excel_bytes: bytes,
    invoice_column: str,
    parameter_columns: list[str],
    invoice_repo: LocalInvoiceRepository,
    ocr_engine: OcrEngine,
    comparator: InvoiceComparator,
    hsn_column: str | None = None,
    sheet_name: str | None = None,
    comment_author: str = "Sale Matcher AI",
    progress_callback: Callable[[int, int, str], None] | None = None,
) -> PipelineResult:
    """Execute the Local Invoice Lookup -> OCR -> Gemini Comparison -> Excel Annotation pipeline."""
    read_params = list(parameter_columns)
    if hsn_column and hsn_column not in read_params:
        read_params.append(hsn_column)

    rows, resolved_sheet = read_excel_rows(
        excel_bytes=excel_bytes,
        invoice_column=invoice_column,
        parameter_columns=read_params,
        sheet_name=sheet_name,
    )

    annotations: list[CellAnnotation] = []
    summaries: list[RowMatchSummary] = []
    seen_keys: dict[tuple[str, str], int] = {}
    invoice_part_counts: dict[str, int] = {}
    matched_filenames: set[str] = set()

    # Pre-count distinct HSNs per Invoice Number so multi-item invoices get (Part A), (Part B), etc.
    distinct_hsns_per_inv: dict[str, set[str]] = {}
    for r in rows:
        ik = r.invoice_number.strip().lower()
        hv = r.parameters.get(hsn_column, "").strip() if hsn_column else ""
        hk = re.sub(r"\.0+$", "", re.sub(r"\s+", "", hv)).lower()
        if ik:
            distinct_hsns_per_inv.setdefault(ik, set()).add(hk)

    matched_count = 0
    red_count = 0
    yellow_count = 0
    duplicate_count = 0
    total = len(rows)

    for idx, row in enumerate(rows, start=1):
        inv_key = row.invoice_number.strip().lower()
        hsn_val = row.parameters.get(hsn_column, "").strip() if hsn_column else ""
        hsn_key = re.sub(r"\.0+$", "", re.sub(r"\s+", "", hsn_val)).lower()

        if progress_callback:
            progress_callback(
                idx,
                total,
                f"Processing Invoice '{row.invoice_number or '<empty>'}' (row {row.row_index})...",
            )

        composite_key = (inv_key, hsn_key)
        if inv_key and composite_key in seen_keys:
            duplicate_count += 1
            first_row = seen_keys[composite_key]
            dup_reason = (
                f"Duplicate Invoice '{row.invoice_number}' & HSN '{hsn_val}' (already appeared at row {first_row})."
                if hsn_val
                else f"Duplicate Invoice Number '{row.invoice_number}' (already appeared at row {first_row})."
            )
            annotations.append(
                CellAnnotation(
                    row_index=row.row_index,
                    column_name=invoice_column,
                    color_hex=ExcelColors.YELLOW,
                    comment_text=dup_reason,
                )
            )
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    invoice_number=row.invoice_number,
                    overall_status="DUPLICATE_INVOICE",
                    invoice_file=None,
                    details=dup_reason,
                    parameter_statuses={},
                    parameter_display={p: (_format_plain_number(row.parameters.get(p, "")) or "-") for p in parameter_columns},
                )
            )
            continue

        part_label = ""
        if inv_key:
            seen_keys[composite_key] = row.row_index
            part_num = invoice_part_counts.get(inv_key, 0) + 1
            invoice_part_counts[inv_key] = part_num
            if len(distinct_hsns_per_inv.get(inv_key, set())) > 1:
                part_letter = chr(ord("A") + part_num - 1)
                part_label = f" (Part {part_letter})"

        display_invoice_num = f"{row.invoice_number}{part_label}"

        if row.is_already_green:
            matched_count += 1
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    invoice_number=display_invoice_num,
                    overall_status="MATCHED",
                    invoice_file="(Already Verified)",
                    details="Already matched in uploaded file (skipped re-check).",
                    parameter_statuses={p: "MATCH" for p in parameter_columns},
                    parameter_display={p: (_format_plain_number(row.parameters.get(p, "")) or "-") for p in parameter_columns},
                )
            )
            continue

        lookup = invoice_repo.find_invoice(row.invoice_number, ocr_engine)
        if not lookup.invoice_found or lookup.invoice_path is None:
            yellow_count += 1
            reason = lookup.error_reason or "Matching invoice file not found in uploaded files."
            annotations.append(
                CellAnnotation(
                    row_index=row.row_index,
                    column_name=invoice_column,
                    color_hex=ExcelColors.YELLOW,
                    comment_text=reason,
                )
            )
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    invoice_number=display_invoice_num,
                    overall_status="INVOICE_MISSING",
                    invoice_file=None,
                    details=reason,
                    parameter_statuses={},
                    parameter_display={p: (_format_plain_number(row.parameters.get(p, "")) or "-") for p in parameter_columns},
                )
            )
            continue

        invoice_text = lookup.ocr_text or invoice_repo.get_ocr_text(lookup.invoice_path, ocr_engine)
        if lookup.invoice_name:
            matched_filenames.add(lookup.invoice_name)
        row_compare_params = {p: row.parameters.get(p, "") for p in parameter_columns}
        comparisons = comparator.compare(
            invoice_number=row.invoice_number,
            excel_params=row_compare_params,
            invoice_ocr_text=invoice_text,
            hsn_code=hsn_val or None,
        )
        comp_by_name = {c.parameter_name: c for c in comparisons}

        row_has_issue = False
        issue_notes: list[str] = []
        param_statuses: dict[str, str] = {}
        param_display: dict[str, str] = {}

        for param_name in parameter_columns:
            excel_val = row.parameters.get(param_name, "")
            comp = comp_by_name.get(param_name)
            if comp is None:
                row_has_issue = True
                param_statuses[param_name] = "MISSING"
                param_display[param_name] = f"{_format_plain_number(excel_val) or '-'} (Missing result)"
                msg = f"Missing comparison result for '{param_name}'."
                issue_notes.append(msg)
                annotations.append(
                    CellAnnotation(
                        row_index=row.row_index,
                        column_name=param_name,
                        color_hex=ExcelColors.RED,
                        comment_text=msg,
                    )
                )
            elif comp.status == "MATCH":
                param_statuses[param_name] = "MATCH"
                raw_disp = excel_val if excel_val != "" else (comp.invoice_value or "-")
                param_display[param_name] = _format_plain_number(raw_disp) or "-"
                annotations.append(
                    CellAnnotation(
                        row_index=row.row_index,
                        column_name=param_name,
                        color_hex=ExcelColors.GREEN,
                        clear_comment=True,
                    )
                )
            else:
                row_has_issue = True
                param_statuses[param_name] = comp.status
                clean_excel = _format_plain_number(excel_val) or "-"
                clean_inv = _format_plain_number(comp.invoice_value) or "-"
                if comp.status == "MISMATCH":
                    param_display[param_name] = f"Excel: {clean_excel} | Invoice: {clean_inv}"
                else:
                    param_display[param_name] = (
                        f"{clean_excel} (Missing in Invoice)" if excel_val else "Missing in Excel"
                    )
                reason = comp.comment or f"{comp.status}: Excel='{clean_excel}', Invoice='{clean_inv}'"
                issue_notes.append(f"{param_name}: {reason}")
                annotations.append(
                    CellAnnotation(
                        row_index=row.row_index,
                        column_name=param_name,
                        color_hex=ExcelColors.RED,
                        comment_text=reason,
                    )
                )

        if row_has_issue:
            red_count += 1
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    invoice_number=display_invoice_num,
                    overall_status="DISCREPANCY",
                    invoice_file=lookup.invoice_name,
                    details=" | ".join(issue_notes),
                    parameter_statuses=param_statuses,
                    parameter_display=param_display,
                )
            )
        else:
            matched_count += 1
            is_fixed = row.had_prior_issue
            border_hex = "006100" if is_fixed else None
            if is_fixed:
                for param_name in parameter_columns:
                    annotations.append(
                        CellAnnotation(
                            row_index=row.row_index,
                            column_name=param_name,
                            color_hex=ExcelColors.GREEN,
                            clear_comment=True,
                            border_color_hex=border_hex,
                        )
                    )
            annotations.append(
                CellAnnotation(
                    row_index=row.row_index,
                    column_name=invoice_column,
                    color_hex=ExcelColors.GREEN,
                    comment_text=(
                        "Mismatch corrected: All parameters now match."
                        if is_fixed
                        else None
                    ),
                    clear_comment=not is_fixed,
                    border_color_hex=border_hex,
                )
            )
            summaries.append(
                RowMatchSummary(
                    row_index=row.row_index,
                    invoice_number=display_invoice_num,
                    overall_status="FIXED_MATCHED" if is_fixed else "MATCHED",
                    invoice_file=lookup.invoice_name,
                    details=(
                        "Updated to correct data: all parameters now match."
                        if is_fixed
                        else ("All parameters matched." + (f" ({part_label.strip(' ()')})" if part_label else ""))
                    ),
                    parameter_statuses=param_statuses,
                    parameter_display=param_display,
                )
            )

    annotated_bytes = apply_annotations_to_excel(
        excel_bytes=excel_bytes,
        annotations=annotations,
        sheet_name=resolved_sheet,
        comment_author=comment_author,
    )

    unmatched_files = [f.name for f in invoice_repo.files if f.name not in matched_filenames]

    return PipelineResult(
        annotated_excel_bytes=annotated_bytes,
        summaries=summaries,
        total_rows=total,
        matched_count=matched_count,
        red_count=red_count,
        yellow_count=yellow_count,
        duplicate_count=duplicate_count,
        unmatched_files=unmatched_files,
    )
