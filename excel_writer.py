"""Template-preserving Excel workbook reader & writer for Sheets 1 and 2 only."""

from dataclasses import dataclass
from io import BytesIO
from pathlib import Path
from typing import Optional, Union

import openpyxl
from openpyxl.workbook import Workbook

from agent.schemas import LiteratureMatrixExtraction, StudentProfile, WeeklyReportSynthesis
from config import (
    SHEET_LITERATURE_MATRIX,
    SHEET_WEEKLY_REPORTS,
    TEMPLATE_XLSX,
)


@dataclass
class WorkbookStats:
    """Summary of existing entries in the workbook before/after writing."""

    next_paper_id: str
    existing_matrix_rows: int
    existing_weekly_rows: int


def _load_workbook(source: Optional[Union[Path, str, bytes, BytesIO]] = None) -> Workbook:
    if source is None:
        return openpyxl.load_workbook(TEMPLATE_XLSX)
    if isinstance(source, (str, Path)):
        return openpyxl.load_workbook(source)
    if isinstance(source, bytes):
        return openpyxl.load_workbook(BytesIO(source))
    return openpyxl.load_workbook(source)


def _find_next_empty_row(ws, check_cols: tuple[int, ...]) -> int:
    """Find the first row >= 2 where all key columns are empty."""
    for row_idx in range(2, ws.max_row + 2):
        if all(ws.cell(row=row_idx, column=col).value in (None, "") for col in check_cols):
            return row_idx
    return ws.max_row + 1


def _collect_existing_paper_ids(ws_matrix) -> list[str]:
    ids: list[str] = []
    for row_idx in range(2, ws_matrix.max_row + 1):
        val = ws_matrix.cell(row=row_idx, column=2).value
        if val not in (None, ""):
            ids.append(str(val).strip())
    return ids


def _compute_next_paper_id(existing_ids: list[str]) -> str:
    max_num = 0
    for pid in existing_ids:
        digits = "".join(ch for ch in pid if ch.isdigit())
        if digits:
            max_num = max(max_num, int(digits))
    return f"P{max_num + 1:02d}"


def inspect_workbook(source: Optional[Union[Path, str, bytes, BytesIO]] = None) -> WorkbookStats:
    """Inspect existing Sheet 1 and Sheet 2 rows to determine next Paper ID and counts."""
    wb = _load_workbook(source)
    ws_matrix = wb[SHEET_LITERATURE_MATRIX]
    ws_weekly = wb[SHEET_WEEKLY_REPORTS]

    existing_ids = _collect_existing_paper_ids(ws_matrix)
    next_weekly_row = _find_next_empty_row(ws_weekly, check_cols=(2, 5, 7))
    return WorkbookStats(
        next_paper_id=_compute_next_paper_id(existing_ids),
        existing_matrix_rows=len(existing_ids),
        existing_weekly_rows=max(0, next_weekly_row - 2),
    )


def build_weekly_row_dict(
    profile: StudentProfile,
    weekly: WeeklyReportSynthesis,
    paper_ids_reviewed: list[str],
    total_matrix_entries: int,
) -> dict[str, Union[str, int]]:
    """Build exact column letter -> value mapping for Sheet 1 (Weekly Reports, A-Z)."""
    paper_ids_str = ", ".join(paper_ids_reviewed)
    return {
        "A": profile.student_name,
        "B": profile.roll_number,
        "C": profile.faculty_mentor,
        "D": profile.week_no,
        "E": weekly.research_domain,
        "F": weekly.subdomain,
        "G": weekly.seminar_title,
        "H": weekly.rmipr_concept,
        "I": weekly.assigned_target,
        "J": weekly.work_completed,
        "K": weekly.search_keywords_and_databases,
        "L": paper_ids_str,
        "M": weekly.matrix_additions_revisions,
        "N": weekly.major_findings,
        "O": weekly.limitations,
        "P": weekly.candidate_gaps_and_paper_ids,
        "Q": weekly.mini_project_ideas,
        "R": weekly.feasibility_resources,
        "S": weekly.challenges,
        "T": total_matrix_entries,
        "U": total_matrix_entries,
        "V": total_matrix_entries,
        "W": total_matrix_entries,
        "X": total_matrix_entries,
        "Y": 0,
        "Z": profile.matrix_link_version,
    }


def build_matrix_row_dict(
    roll_number: str,
    paper_id: str,
    entry: LiteratureMatrixExtraction,
) -> dict[str, str]:
    """Build exact column letter -> value mapping for Sheet 2 (Literature Matrix, A-AE)."""
    return {
        "A": roll_number,
        "B": paper_id,
        "C": entry.article_title,
        "D": entry.authors,
        "E": entry.year,
        "F": entry.venue,
        "G": entry.doi_url,
        "H": entry.domain_subdomain,
        "I": entry.research_problem,
        "J": entry.objectives,
        "K": entry.methodology,
        "L": entry.algorithms,
        "M": entry.architecture,
        "N": entry.dataset,
        "O": entry.dataset_characteristics,
        "P": entry.tools,
        "Q": entry.metrics,
        "R": entry.results,
        "S": entry.baselines,
        "T": entry.contributions,
        "U": entry.strengths,
        "V": entry.author_limitations,
        "W": entry.student_limitations,
        "X": entry.future_work,
        "Y": entry.potential_gap,
        "Z": entry.possible_extension,
        "AA": entry.feasibility,
        "AB": entry.evidence_location,
        "AC": entry.relevance,
        "AD": "",  # Faculty comments left blank for mentor
        "AE": entry.review_status,
    }


def write_sheets_1_and_2(
    profile: StudentProfile,
    matrix_entry: LiteratureMatrixExtraction,
    weekly_report: WeeklyReportSynthesis,
    source_workbook: Optional[Union[Path, str, bytes, BytesIO]] = None,
    paper_id: Optional[str] = None,
    weekly_mode: str = "append_new_row",
) -> tuple[bytes, str, int, int]:
    """
    Populate ONLY Sheet 1 (Weekly Reports) and Sheet 2 (Literature Matrix).
    Leaves Faculty Evaluation, Rubric, and Progress Summary completely untouched.

    Returns: (xlsx_bytes, assigned_paper_id, matrix_row_idx, weekly_row_idx)
    """
    wb = _load_workbook(source_workbook)
    ws_weekly = wb[SHEET_WEEKLY_REPORTS]
    ws_matrix = wb[SHEET_LITERATURE_MATRIX]

    existing_ids = _collect_existing_paper_ids(ws_matrix)
    assigned_id = paper_id or _compute_next_paper_id(existing_ids)

    # Write Sheet 2 (Literature Matrix)
    matrix_row_idx = _find_next_empty_row(ws_matrix, check_cols=(2, 3))
    matrix_values = build_matrix_row_dict(
        roll_number=profile.roll_number,
        paper_id=assigned_id,
        entry=matrix_entry,
    )
    for col_letter, val in matrix_values.items():
        col_idx = openpyxl.utils.column_index_from_string(col_letter)
        ws_matrix.cell(row=matrix_row_idx, column=col_idx).value = val

    updated_paper_ids = existing_ids + [assigned_id]
    total_entries = len(updated_paper_ids)

    # Write Sheet 1 (Weekly Reports)
    next_empty_weekly = _find_next_empty_row(ws_weekly, check_cols=(2, 5, 7))
    if weekly_mode == "update_latest_row" and next_empty_weekly > 2:
        weekly_row_idx = next_empty_weekly - 1
    else:
        weekly_row_idx = next_empty_weekly

    weekly_values = build_weekly_row_dict(
        profile=profile,
        weekly=weekly_report,
        paper_ids_reviewed=updated_paper_ids if weekly_mode == "update_latest_row" else [assigned_id],
        total_matrix_entries=total_entries,
    )
    for col_letter, val in weekly_values.items():
        col_idx = openpyxl.utils.column_index_from_string(col_letter)
        ws_weekly.cell(row=weekly_row_idx, column=col_idx).value = val

    out_buffer = BytesIO()
    wb.save(out_buffer)
    return out_buffer.getvalue(), assigned_id, matrix_row_idx, weekly_row_idx
