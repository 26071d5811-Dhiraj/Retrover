"""Central configuration and Excel column mappings for the Research Evaluation Agent."""

from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent


def find_default_template() -> Path:
    """Locate the evaluation Excel template in the project folder dynamically."""
    preferred = sorted(BASE_DIR.glob("*Technical_Seminar_Research_Evaluation_Sheet.xlsx"))
    if preferred:
        return preferred[0]
    any_xlsx = sorted(BASE_DIR.glob("*.xlsx"))
    if any_xlsx:
        return any_xlsx[0]
    return BASE_DIR / "Technical_Seminar_Research_Evaluation_Sheet.xlsx"


TEMPLATE_XLSX = find_default_template()
OUTPUTS_DIR = BASE_DIR / "outputs"

DEFAULT_ROLL_NUMBER = ""
DEFAULT_GEMINI_MODEL = "gemini-4-hydrogen"
FALLBACK_GEMINI_MODEL = "gemini-3.5-flash-lite"
GEMINI_MODELS = [
    "gemini-4-hydrogen",
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
]

# Exact sheet names in the workbook template
SHEET_WEEKLY_REPORTS = "Weekly Reports"
SHEET_LITERATURE_MATRIX = "Literature Matrix"
PROTECTED_SHEETS = ("Faculty Evaluation", "Rubric", "Progress Summary")

# Sheet 1: Weekly Reports (Columns A-Z)
WEEKLY_REPORT_COLUMNS = [
    ("A", "Student name"),
    ("B", "Roll number"),
    ("C", "Faculty mentor"),
    ("D", "Week No. (Duration of Week)"),
    ("E", "Research domain"),
    ("F", "Subdomain"),
    ("G", "Seminar title"),
    ("H", "RMIPR concept"),
    ("I", "Assigned target"),
    ("J", "Work completed"),
    ("K", "Search keywords and databases"),
    ("L", "Paper IDs reviewed"),
    ("M", "Matrix additions / revisions"),
    ("N", "Major findings"),
    ("O", "Limitations"),
    ("P", "Candidate gaps and Paper IDs"),
    ("Q", "Mini Project ideas"),
    ("R", "Feasibility / resources"),
    ("S", "Challenges"),
    ("T", "Papers collected (cumulative)"),
    ("U", "Papers shortlisted"),
    ("V", "Papers critically reviewed"),
    ("W", "Complete matrix entries"),
    ("X", "Candidate gaps"),
    ("Y", "Faculty-reviewed gaps"),
    ("Z", "Matrix link / version"),
]

# Sheet 2: Literature Matrix (Columns A-AE)
LITERATURE_MATRIX_COLUMNS = [
    ("A", "Roll number"),
    ("B", "Paper ID"),
    ("C", "Article title"),
    ("D", "Authors"),
    ("E", "Year"),
    ("F", "Venue"),
    ("G", "DOI / URL"),
    ("H", "Domain / subdomain"),
    ("I", "Research problem"),
    ("J", "Objectives"),
    ("K", "Methodology"),
    ("L", "Algorithms"),
    ("M", "Architecture"),
    ("N", "Dataset"),
    ("O", "Dataset characteristics"),
    ("P", "Tools"),
    ("Q", "Metrics"),
    ("R", "Results"),
    ("S", "Baselines"),
    ("T", "Contributions"),
    ("U", "Strengths"),
    ("V", "Author limitations"),
    ("W", "Student limitations"),
    ("X", "Future work"),
    ("Y", "Potential gap"),
    ("Z", "Possible extension"),
    ("AA", "Feasibility"),
    ("AB", "Evidence location"),
    ("AC", "Relevance"),
    ("AD", "Faculty comments"),
    ("AE", "Review status"),
]
