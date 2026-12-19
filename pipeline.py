"""End-to-end orchestration pipeline for 1 PDF -> Sheet 2 + Sheet 1 (E-Z) -> Excel export."""

from dataclasses import dataclass
from pathlib import Path
from typing import Optional, Union

from agent.excel_writer import inspect_workbook, write_sheets_1_and_2
from agent.llm_client import analyze_paper_with_gemini, analyze_paper_with_openai_compatible
from agent.pdf_parser import ParsedPDF, parse_pdf_bytes
from agent.schemas import PaperAnalysisBundle, StudentProfile
from config import DEFAULT_GEMINI_MODEL, OUTPUTS_DIR, TEMPLATE_XLSX


@dataclass
class PipelineResult:
    """Complete result returned after analyzing one PDF and generating the workbook."""

    parsed_pdf: ParsedPDF
    paper_id: str
    analysis: PaperAnalysisBundle
    xlsx_bytes: bytes
    output_path: Path
    matrix_row_idx: int
    weekly_row_idx: int
    paper_ids_reviewed: list[str]
    total_matrix_entries: int


def run_paper_pipeline(
    pdf_bytes: bytes,
    filename: str,
    profile: StudentProfile,
    provider: str = "gemini",
    api_key: str = "",
    model: str = DEFAULT_GEMINI_MODEL,
    openai_base_url: str = "https://api.groq.com/openai/v1",
    source_workbook: Optional[Union[Path, bytes]] = None,
    weekly_mode: str = "append_new_row",
    use_native_pdf: bool = False,
    save_to_outputs: bool = True,
    status_callback=None,
) -> PipelineResult:
    """Parse one PDF, extract Sheet 2 & Sheet 1 (E-Z) fields, and write the Excel file."""
    if status_callback:
        status_callback("1/3 Reading PDF pages with PyMuPDF...")
    parsed_pdf = parse_pdf_bytes(pdf_bytes=pdf_bytes, filename=filename)

    wb_source = source_workbook if source_workbook is not None else TEMPLATE_XLSX
    stats = inspect_workbook(wb_source)
    paper_id = stats.next_paper_id
    total_matrix_entries = stats.existing_matrix_rows + 1
    if weekly_mode == "update_latest_row":
        from agent.excel_writer import _collect_existing_paper_ids, _load_workbook
        from config import SHEET_LITERATURE_MATRIX

        existing_ids = _collect_existing_paper_ids(_load_workbook(wb_source)[SHEET_LITERATURE_MATRIX])
        paper_ids_reviewed = existing_ids + [paper_id]
    else:
        paper_ids_reviewed = [paper_id]

    existing_context = (
        f"Current entries already in Literature Matrix: {stats.existing_matrix_rows}. "
        f"Student Roll Number: {profile.roll_number}. Week: {profile.week_no}."
    )

    if status_callback:
        mode_note = "native PDF" if (use_native_pdf or parsed_pdf.is_scanned_likely) else "fast page-indexed text"
        status_callback(f"2/3 Extracting Sheet 1 & Sheet 2 via {model} ({mode_note})...")

    if provider == "gemini":
        bundle = analyze_paper_with_gemini(
            parsed_pdf=parsed_pdf,
            paper_id=paper_id,
            api_key=api_key,
            model=model,
            existing_context=existing_context,
            use_native_pdf=use_native_pdf,
            progress_callback=status_callback,
        )
    elif provider == "openai_compatible":
        bundle = analyze_paper_with_openai_compatible(
            parsed_pdf=parsed_pdf,
            paper_id=paper_id,
            api_key=api_key,
            base_url=openai_base_url,
            model=model,
            existing_context=existing_context,
        )
    else:
        raise ValueError(f"Unsupported provider: {provider}")

    if status_callback:
        status_callback("3/3 Writing Sheet 1 (E–Z) and Sheet 2 (A–AE) to Excel...")

    xlsx_bytes, assigned_id, matrix_row_idx, weekly_row_idx = write_sheets_1_and_2(
        profile=profile,
        matrix_entry=bundle.matrix_entry,
        weekly_report=bundle.weekly_report,
        source_workbook=wb_source,
        paper_id=paper_id,
        weekly_mode=weekly_mode,
    )

    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    safe_stem = "".join(ch if ch.isalnum() or ch in ("-", "_") else "_" for ch in Path(filename).stem)[:40]
    prefix = profile.roll_number.strip() or "Seminar"
    out_filename = f"{prefix}_{assigned_id}_{safe_stem}_Evaluation_Sheet.xlsx"
    output_path = OUTPUTS_DIR / out_filename
    if save_to_outputs:
        output_path.write_bytes(xlsx_bytes)

    return PipelineResult(
        parsed_pdf=parsed_pdf,
        paper_id=assigned_id,
        analysis=bundle,
        xlsx_bytes=xlsx_bytes,
        output_path=output_path,
        matrix_row_idx=matrix_row_idx,
        weekly_row_idx=weekly_row_idx,
        paper_ids_reviewed=paper_ids_reviewed,
        total_matrix_entries=total_matrix_entries,
    )
