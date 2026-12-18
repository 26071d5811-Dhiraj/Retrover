"""Google-inspired clean Streamlit UI for the Research Paper Evaluation Agent."""

import html
import os
from pathlib import Path

from dotenv import load_dotenv
import pandas as pd
import streamlit as st

from agent.excel_writer import (
    build_matrix_row_dict,
    build_weekly_row_dict,
    inspect_workbook,
    write_sheets_1_and_2,
)
from agent.pipeline import PipelineResult, run_paper_pipeline
from agent.schemas import LiteratureMatrixExtraction, StudentProfile, WeeklyReportSynthesis
from config import (
    DEFAULT_ROLL_NUMBER,
    GEMINI_MODELS,
    LITERATURE_MATRIX_COLUMNS,
    TEMPLATE_XLSX,
    WEEKLY_REPORT_COLUMNS,
)

load_dotenv()

st.set_page_config(
    page_title="Retrover — Research Paper Assistant",
    page_icon="📄",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# Theme-aware Material-inspired styling (clean in both dark and light mode)
st.markdown(
    """
    <style>
    .block-container {
        max-width: 920px;
        padding-top: 2rem;
        padding-bottom: 3rem;
    }
    /* Google Blue primary pill buttons */
    div.stButton > button[kind="primary"],
    div.stDownloadButton > button[kind="primary"] {
        background-color: #1A73E8;
        border-color: #1A73E8;
        color: #FFFFFF;
        border-radius: 999px;
        font-weight: 500;
        padding: 0.55rem 1.4rem;
        transition: background-color 0.15s ease, box-shadow 0.15s ease;
    }
    div.stButton > button[kind="primary"]:hover,
    div.stDownloadButton > button[kind="primary"]:hover {
        background-color: #1765CC;
        border-color: #1765CC;
        box-shadow: 0 2px 8px rgba(26, 115, 232, 0.35);
    }
    /* Secondary & popover buttons */
    div.stButton > button[kind="secondary"],
    div[data-testid="stPopover"] > button {
        border-radius: 999px;
        font-weight: 500;
    }
    /* Soft card styling */
    div[data-testid="stVerticalBlockBorderWrapper"] {
        border-radius: 16px !important;
    }
    .status-pill {
        display: inline-block;
        padding: 0.3rem 0.75rem;
        border-radius: 999px;
        font-size: 0.82rem;
        font-weight: 500;
        margin-top: 0.35rem;
    }
    .pill-ready {
        background: rgba(52, 168, 83, 0.16);
        color: #34A853;
        border: 1px solid rgba(52, 168, 83, 0.35);
    }
    .pill-warn {
        background: rgba(251, 188, 4, 0.16);
        color: #E37400;
        border: 1px solid rgba(251, 188, 4, 0.4);
    }
    .domain-kicker {
        font-size: 0.75rem;
        font-weight: 600;
        letter-spacing: 0.06em;
        text-transform: uppercase;
        color: #8AB4F8;
        margin-bottom: 0.15rem;
    }
    .domain-title {
        font-size: 1.35rem;
        font-weight: 600;
        line-height: 1.3;
        margin-bottom: 0.35rem;
    }
    .kv-list {
        background: rgba(128, 128, 128, 0.05);
        border: 1px solid rgba(128, 128, 128, 0.18);
        border-radius: 14px;
        overflow: hidden;
        margin-top: 0.5rem;
        margin-bottom: 1rem;
    }
    .kv-row {
        display: grid;
        grid-template-columns: 245px 1fr;
        gap: 1.75rem;
        align-items: start;
        padding: 0.95rem 1.25rem;
        border-bottom: 1px solid rgba(128, 128, 128, 0.14);
    }
    .kv-row:last-child {
        border-bottom: none;
    }
    .kv-left {
        display: flex;
        align-items: center;
        gap: 0.55rem;
        padding-top: 0.05rem;
    }
    .col-badge {
        font-size: 0.72rem;
        font-weight: 600;
        padding: 0.15rem 0.5rem;
        border-radius: 6px;
        background: rgba(26, 115, 232, 0.14);
        color: #8AB4F8;
        border: 1px solid rgba(26, 115, 232, 0.28);
        white-space: nowrap;
        flex-shrink: 0;
    }
    .kv-label {
        font-size: 0.88rem;
        font-weight: 600;
        opacity: 0.88;
        line-height: 1.4;
    }
    .kv-right {
        font-size: 0.96rem;
        line-height: 1.6;
        word-break: break-word;
    }
    .chip-row {
        display: flex;
        flex-wrap: wrap;
        gap: 0.45rem;
    }
    .tag-chip {
        font-size: 0.82rem;
        padding: 0.22rem 0.68rem;
        border-radius: 999px;
        background: rgba(128, 128, 128, 0.12);
        border: 1px solid rgba(128, 128, 128, 0.22);
    }
    .summary-strip {
        display: grid;
        grid-template-columns: repeat(4, minmax(0, 1fr));
        gap: 0.75rem;
        margin: 0.65rem 0 1rem 0;
    }
    .summary-tile {
        background: rgba(128, 128, 128, 0.05);
        border: 1px solid rgba(128, 128, 128, 0.16);
        border-radius: 12px;
        padding: 0.7rem 0.9rem;
    }
    .summary-k {
        font-size: 0.74rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        opacity: 0.65;
        margin-bottom: 0.2rem;
    }
    .summary-v {
        font-size: 1.02rem;
        font-weight: 600;
        line-height: 1.35;
    }
    @media (max-width: 720px) {
        .kv-row {
            grid-template-columns: 1fr;
            gap: 0.45rem;
        }
        .summary-strip {
            grid-template-columns: repeat(2, minmax(0, 1fr));
        }
    }
    /* Style horizontal radio buttons as sleek Google Material filter chips */
    div[data-testid="stRadio"] > div[role="radiogroup"] {
        gap: 0.45rem;
        flex-wrap: wrap;
        margin-bottom: 0.35rem;
    }
    div[data-testid="stRadio"] > div[role="radiogroup"] > label {
        background: rgba(128, 128, 128, 0.08);
        border: 1px solid rgba(128, 128, 128, 0.22);
        border-radius: 999px;
        padding: 0.32rem 0.9rem;
        transition: all 0.15s ease;
    }
    div[data-testid="stRadio"] > div[role="radiogroup"] > label > div:first-child {
        display: none;
    }
    div[data-testid="stRadio"] > div[role="radiogroup"] > label:has(input:checked) {
        background: rgba(26, 115, 232, 0.2);
        border-color: #1A73E8;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def _kv_row_html(col_tag: str, label: str, value: str, as_chips: bool = False) -> str:
    safe_col = html.escape(col_tag)
    safe_label = html.escape(label)
    if as_chips:
        parts = [p.strip() for p in str(value or "").replace(";", ",").split(",") if p.strip()]
        if parts:
            chips_html = "".join(f'<span class="tag-chip">{html.escape(p)}</span>' for p in parts)
            right_html = f'<div class="chip-row">{chips_html}</div>'
        else:
            right_html = "—"
    else:
        right_html = html.escape(str(value or "—")).replace("\n", "<br>")

    return (
        f'<div class="kv-row">'
        f'  <div class="kv-left">'
        f'    <span class="col-badge">{safe_col}</span>'
        f'    <span class="kv-label">{safe_label}</span>'
        f'  </div>'
        f'  <div class="kv-right">{right_html}</div>'
        f'</div>'
    )


def _render_kv_table(rows: list[tuple[str, str, str, bool]]) -> None:
    inner = "".join(_kv_row_html(col, lbl, val, chips) for col, lbl, val, chips in rows)
    st.markdown(f'<div class="kv-list">{inner}</div>', unsafe_allow_html=True)


# Initialize session state defaults for API settings
if "api_key_input" not in st.session_state:
    st.session_state["api_key_input"] = os.getenv("GEMINI_API_KEY", "")
if "provider_choice" not in st.session_state:
    st.session_state["provider_choice"] = "Google Gemini (Free Tier)"
if "gemini_model" not in st.session_state:
    st.session_state["gemini_model"] = GEMINI_MODELS[1]  # gemini-3.5-flash-lite
if "use_native_pdf" not in st.session_state:
    st.session_state["use_native_pdf"] = False
if "matrix_version" not in st.session_state:
    st.session_state["matrix_version"] = "v1.0 (Literature Matrix)"
if "openai_base_url" not in st.session_state:
    st.session_state["openai_base_url"] = os.getenv("OPENAI_BASE_URL", "https://api.groq.com/openai/v1")
if "openai_model" not in st.session_state:
    st.session_state["openai_model"] = os.getenv("OPENAI_MODEL", "llama-3.3-70b-versatile")

# --- Top Header Bar ---
hdr_left, hdr_status = st.columns([6.5, 1.5])
with hdr_left:
    st.markdown("## 📄 Retrover")

active_key = st.session_state["api_key_input"].strip()
provider = "gemini"
model_name = st.session_state["gemini_model"]

with hdr_status:
    if active_key:
        st.markdown('<div class="status-pill pill-ready">✓ Ready</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div class="status-pill pill-warn">🔑 Key needed</div>', unsafe_allow_html=True)

# --- Inline API Key Card (only shown when no API key is configured yet) ---
if not active_key:
    with st.container(border=True):
        st.markdown("**Quick Setup — Paste your free Gemini API key**")
        st.caption("Get a free key from Google AI Studio (`aistudio.google.com`).")
        k_col1, k_col2 = st.columns([4, 1.3])
        with k_col1:
            inline_key = st.text_input(
                "Gemini API Key",
                value="",
                type="password",
                placeholder="Paste your API key here...",
                label_visibility="collapsed",
            )
        with k_col2:
            if st.button("Save Key", type="primary", use_container_width=True):
                if inline_key.strip():
                    st.session_state["api_key_input"] = inline_key.strip()
                    st.rerun()
                else:
                    st.warning("Paste a key first.")

# --- Step 1: Student Details (Compact 1-row card) ---
with st.container(border=True):
    st.markdown("**1. Your Details** *(optional — fills Sheet 1 Columns A–D)*")
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        student_name = st.text_input("Your Name", value="", placeholder="Full name")
    with c2:
        roll_number = st.text_input(
            "Roll Number",
            value=os.getenv("DEFAULT_ROLL_NUMBER", DEFAULT_ROLL_NUMBER),
            placeholder="Enter roll number",
        )
    with c3:
        faculty_mentor = st.text_input("Faculty Mentor", value="", placeholder="Mentor name")
    with c4:
        week_no = st.text_input("Week No.", value="Week 1")

# --- Step 2: Upload PDF Card ---
with st.container(border=True):
    st.markdown("**2. Upload Research Paper**")
    uploaded_pdf = st.file_uploader(
        "Drop 1 research paper PDF here",
        type=["pdf"],
        accept_multiple_files=False,
        label_visibility="collapsed",
    )

    with st.expander("Continuing an existing Excel file? (optional)"):
        existing_xlsx = st.file_uploader(
            "Upload your previous .xlsx (or custom blank template)",
            type=["xlsx"],
            help="Leave empty to use the template in the project folder.",
        )
        weekly_mode_label = st.radio(
            "How should Sheet 1 be updated?",
            options=["Start a new week row", "Add this paper to the latest week's row"],
            index=0,
            horizontal=True,
        )
        weekly_mode = "append_new_row" if weekly_mode_label.startswith("Start") else "update_latest_row"

    source_bytes = existing_xlsx.getvalue() if existing_xlsx is not None else None
    workbook_ok = True
    try:
        wb_source = source_bytes if source_bytes is not None else TEMPLATE_XLSX
        stats = inspect_workbook(wb_source)
        st.caption(
            f"Workbook ready • Next Paper ID: **{stats.next_paper_id}** • "
            f"Existing Matrix papers: **{stats.existing_matrix_rows}**"
        )
    except Exception as exc:
        workbook_ok = False
        st.error(f"Could not read the Excel template: {exc}. Upload a valid `.xlsx` above.")

    btn_col, _ = st.columns([1.8, 3.2])
    with btn_col:
        run_clicked = st.button(
            "✨ Analyze Paper",
            type="primary",
            use_container_width=True,
            disabled=(uploaded_pdf is None or not workbook_ok),
        )

if run_clicked and uploaded_pdf is not None:
    if not st.session_state["api_key_input"].strip():
        st.error("Please add your API key above before analyzing.")
    else:
        profile = StudentProfile(
            student_name=student_name.strip(),
            roll_number=roll_number.strip(),
            faculty_mentor=faculty_mentor.strip(),
            week_no=week_no.strip() or "Week 1",
            matrix_link_version=st.session_state["matrix_version"].strip(),
        )
        with st.status("Analyzing research paper...", expanded=True) as status_box:
            try:
                result: PipelineResult = run_paper_pipeline(
                    pdf_bytes=uploaded_pdf.getvalue(),
                    filename=uploaded_pdf.name,
                    profile=profile,
                    provider=provider,
                    api_key=st.session_state["api_key_input"].strip(),
                    model=model_name,
                    openai_base_url=st.session_state["openai_base_url"],
                    source_workbook=source_bytes,
                    weekly_mode=weekly_mode,
                    use_native_pdf=st.session_state["use_native_pdf"],
                    save_to_outputs=True,
                    status_callback=lambda msg: status_box.write(msg),
                )
                status_box.update(label="Analysis complete!", state="complete", expanded=False)
                st.session_state["last_result"] = result
                st.session_state["last_profile"] = profile
                st.session_state["last_source_bytes"] = source_bytes
                st.session_state["last_weekly_mode"] = weekly_mode
            except Exception as exc:
                status_box.update(label="Analysis failed", state="error", expanded=True)
                st.error(f"{exc}")

# --- Step 3: Action-First Results View ---
if "last_result" in st.session_state:
    res: PipelineResult = st.session_state["last_result"]
    prof: StudentProfile = st.session_state["last_profile"]
    weekly_data = res.analysis.weekly_report
    matrix_data = res.analysis.matrix_entry

    st.markdown("### Results")

    # Top Summary Hero Card with Column E & Download button immediately accessible
    with st.container(border=True):
        hero_left, hero_right = st.columns([3.4, 1.6])
        with hero_left:
            st.markdown('<div class="domain-kicker">Sheet 1 • Column E (Research Domain)</div>', unsafe_allow_html=True)
            st.markdown(f'<div class="domain-title">{html.escape(weekly_data.research_domain)}</div>', unsafe_allow_html=True)
            st.caption(
                f"**Seminar Title:** {weekly_data.seminar_title}  \n"
                f"Subdomain: **{weekly_data.subdomain}** • Paper ID: **{res.paper_id}** • "
                f"Pages: **{res.parsed_pdf.page_count}** • Sheets 3–5 untouched 🔒"
            )
        with hero_right:
            st.download_button(
                label="⬇️ Download Excel",
                data=res.xlsx_bytes,
                file_name=res.output_path.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True,
            )
            st.caption(f"Saved: `outputs/{res.output_path.name}`")

    # Quick at-a-glance summary strip (clean, no truncation or fake delta arrows)
    short_rel = matrix_data.relevance.split("-")[0].split(".")[0].strip()
    if len(short_rel) > 28:
        short_rel = short_rel[:25].rstrip() + "..."
    short_venue = matrix_data.venue if len(matrix_data.venue) <= 28 else matrix_data.venue[:25].rstrip() + "..."
    st.markdown(
        f'<div class="summary-strip">'
        f'  <div class="summary-tile"><div class="summary-k">Paper ID</div><div class="summary-v">{html.escape(res.paper_id)}</div></div>'
        f'  <div class="summary-tile"><div class="summary-k">Year & Venue</div><div class="summary-v">{html.escape(matrix_data.year)} · {html.escape(short_venue)}</div></div>'
        f'  <div class="summary-tile"><div class="summary-k">Relevance</div><div class="summary-v">{html.escape(short_rel)}</div></div>'
        f'  <div class="summary-tile"><div class="summary-k">Matrix Papers</div><div class="summary-v">{res.total_matrix_entries}</div></div>'
        f'</div>',
        unsafe_allow_html=True,
    )

    # Clean Tabs with section-filter chips + left-column / right-value layout
    tab_weekly, tab_matrix, tab_edit = st.tabs(
        ["📋 Weekly Report (Sheet 1, E–Z)", f"📊 Literature Matrix (Sheet 2, {res.paper_id})", "✏️ Edit Before Download"]
    )

    with tab_weekly:
        weekly_section = st.radio(
            "Jump to section",
            options=[
                "🎯 Domain & Seminar",
                "🔍 Findings & Limitations",
                "💡 Gaps & Mini-Project",
                "📝 Activity & Counts",
                "📄 All Columns (E–Z)",
            ],
            index=0,
            horizontal=True,
            label_visibility="collapsed",
            key="weekly_section_nav",
        )

        weekly_rows_to_show: list[tuple[str, str, str, bool]] = []
        if weekly_section in ("🎯 Domain & Seminar", "📄 All Columns (E–Z)"):
            weekly_rows_to_show.extend([
                ("Col E", "Research domain", weekly_data.research_domain, False),
                ("Col F", "Subdomain", weekly_data.subdomain, False),
                ("Col G", "Seminar title", weekly_data.seminar_title, False),
                ("Col H", "RMIPR concept", weekly_data.rmipr_concept, False),
            ])
        if weekly_section in ("🔍 Findings & Limitations", "📄 All Columns (E–Z)"):
            weekly_rows_to_show.extend([
                ("Col N", "Major findings", weekly_data.major_findings, False),
                ("Col O", "Limitations", weekly_data.limitations, False),
                ("Col S", "Challenges", weekly_data.challenges, False),
            ])
        if weekly_section in ("💡 Gaps & Mini-Project", "📄 All Columns (E–Z)"):
            weekly_rows_to_show.extend([
                ("Col P", "Candidate gaps & Paper IDs", weekly_data.candidate_gaps_and_paper_ids, False),
                ("Col Q", "Mini Project ideas", weekly_data.mini_project_ideas, False),
                ("Col R", "Feasibility / resources", weekly_data.feasibility_resources, False),
            ])
        if weekly_section in ("📝 Activity & Counts", "📄 All Columns (E–Z)"):
            weekly_rows_to_show.extend([
                ("Col I", "Assigned target", weekly_data.assigned_target, False),
                ("Col J", "Work completed", weekly_data.work_completed, False),
                ("Col K", "Search keywords & databases", weekly_data.search_keywords_and_databases, True),
                ("Col L", "Paper IDs reviewed", ", ".join(res.paper_ids_reviewed), False),
                ("Col M", "Matrix additions / revisions", weekly_data.matrix_additions_revisions, False),
                (
                    "Cols T–Z",
                    "Cumulative counts & link",
                    f"Collected / Shortlisted / Reviewed / Matrix entries / Candidate gaps: {res.total_matrix_entries}  •  "
                    f"Faculty-reviewed gaps: 0  •  Version: {prof.matrix_link_version}",
                    False,
                ),
            ])
        _render_kv_table(weekly_rows_to_show)

    with tab_matrix:
        matrix_section = st.radio(
            "Matrix section",
            options=[
                "📄 Citation & Overview",
                "⚙️ Method & Dataset",
                "📈 Results & Baselines",
                "🔎 Gaps & Evidence",
                "📚 All Columns (A–AE)",
            ],
            index=0,
            horizontal=True,
            label_visibility="collapsed",
            key="matrix_section_nav",
        )

        matrix_rows_to_show: list[tuple[str, str, str, bool]] = []
        if matrix_section in ("📄 Citation & Overview", "📚 All Columns (A–AE)"):
            matrix_rows_to_show.extend([
                ("Col C", "Article title", matrix_data.article_title, False),
                ("Col D", "Authors", matrix_data.authors, False),
                ("Cols E–F", "Year & Venue", f"{matrix_data.year} — {matrix_data.venue}", False),
                ("Col G", "DOI / URL", matrix_data.doi_url, False),
                ("Col H", "Domain / subdomain", matrix_data.domain_subdomain, False),
                ("Col I", "Research problem", matrix_data.research_problem, False),
                ("Col J", "Objectives", matrix_data.objectives, False),
            ])
        if matrix_section in ("⚙️ Method & Dataset", "📚 All Columns (A–AE)"):
            matrix_rows_to_show.extend([
                ("Col K", "Methodology", matrix_data.methodology, False),
                ("Col L", "Algorithms", matrix_data.algorithms, True),
                ("Col M", "Architecture", matrix_data.architecture, False),
                ("Col N", "Dataset", matrix_data.dataset, False),
                ("Col O", "Dataset characteristics", matrix_data.dataset_characteristics, False),
                ("Col P", "Tools", matrix_data.tools, True),
            ])
        if matrix_section in ("📈 Results & Baselines", "📚 All Columns (A–AE)"):
            matrix_rows_to_show.extend([
                ("Col Q", "Metrics", matrix_data.metrics, True),
                ("Col R", "Results", matrix_data.results, False),
                ("Col S", "Baselines", matrix_data.baselines, True),
                ("Col T", "Contributions", matrix_data.contributions, False),
                ("Col U", "Strengths", matrix_data.strengths, False),
            ])
        if matrix_section in ("🔎 Gaps & Evidence", "📚 All Columns (A–AE)"):
            matrix_rows_to_show.extend([
                ("Col V", "Author limitations", matrix_data.author_limitations, False),
                ("Col W", "Student limitations", matrix_data.student_limitations, False),
                ("Col X", "Future work", matrix_data.future_work, False),
                ("Col Y", "Potential gap", matrix_data.potential_gap, False),
                ("Col Z", "Possible extension", matrix_data.possible_extension, False),
                ("Col AA", "Feasibility", matrix_data.feasibility, False),
                ("Col AB", "Evidence location", matrix_data.evidence_location, False),
                ("Col AC", "Relevance", matrix_data.relevance, False),
                ("Cols AD–AE", "Faculty & Review status", f"Faculty comments: (blank)  •  Status: {matrix_data.review_status}", False),
            ])
        _render_kv_table(matrix_rows_to_show)

    with tab_edit:
        st.caption("Edit any cell below, then click **Save Edits & Update Download**.")
        weekly_dict = build_weekly_row_dict(
            profile=prof,
            weekly=weekly_data,
            paper_ids_reviewed=res.paper_ids_reviewed,
            total_matrix_entries=res.total_matrix_entries,
        )
        weekly_ez_rows = [
            {"Column": col, "Header": header, "Value": str(weekly_dict.get(col, ""))}
            for col, header in WEEKLY_REPORT_COLUMNS
            if col >= "E"
        ]
        edited_weekly_df = st.data_editor(
            pd.DataFrame(weekly_ez_rows),
            use_container_width=True,
            hide_index=True,
            disabled=["Column", "Header"],
            key="weekly_editor",
        )

        matrix_dict = build_matrix_row_dict(
            roll_number=prof.roll_number,
            paper_id=res.paper_id,
            entry=matrix_data,
        )
        matrix_rows = [
            {"Column": col, "Header": header, "Value": str(matrix_dict.get(col, ""))}
            for col, header in LITERATURE_MATRIX_COLUMNS
        ]
        edited_matrix_df = st.data_editor(
            pd.DataFrame(matrix_rows),
            use_container_width=True,
            hide_index=True,
            disabled=["Column", "Header"],
            key="matrix_editor",
        )

        if st.button("Save Edits & Update Download", type="primary"):
            w_map = dict(zip(edited_weekly_df["Column"], edited_weekly_df["Value"]))
            m_map = dict(zip(edited_matrix_df["Column"], edited_matrix_df["Value"]))

            updated_weekly = WeeklyReportSynthesis(
                research_domain=w_map["E"],
                subdomain=w_map["F"],
                seminar_title=w_map["G"],
                rmipr_concept=w_map["H"],
                assigned_target=w_map["I"],
                work_completed=w_map["J"],
                search_keywords_and_databases=w_map["K"],
                matrix_additions_revisions=w_map["M"],
                major_findings=w_map["N"],
                limitations=w_map["O"],
                candidate_gaps_and_paper_ids=w_map["P"],
                mini_project_ideas=w_map["Q"],
                feasibility_resources=w_map["R"],
                challenges=w_map["S"],
            )
            updated_matrix = LiteratureMatrixExtraction(
                article_title=m_map["C"],
                authors=m_map["D"],
                year=m_map["E"],
                venue=m_map["F"],
                doi_url=m_map["G"],
                domain_subdomain=m_map["H"],
                research_problem=m_map["I"],
                objectives=m_map["J"],
                methodology=m_map["K"],
                algorithms=m_map["L"],
                architecture=m_map["M"],
                dataset=m_map["N"],
                dataset_characteristics=m_map["O"],
                tools=m_map["P"],
                metrics=m_map["Q"],
                results=m_map["R"],
                baselines=m_map["S"],
                contributions=m_map["T"],
                strengths=m_map["U"],
                author_limitations=m_map["V"],
                student_limitations=m_map["W"],
                future_work=m_map["X"],
                potential_gap=m_map["Y"],
                possible_extension=m_map["Z"],
                feasibility=m_map["AA"],
                evidence_location=m_map["AB"],
                relevance=m_map["AC"],
                review_status=m_map["AE"],
            )
            final_xlsx_bytes, _, _, _ = write_sheets_1_and_2(
                profile=prof,
                matrix_entry=updated_matrix,
                weekly_report=updated_weekly,
                source_workbook=st.session_state.get("last_source_bytes"),
                paper_id=res.paper_id,
                weekly_mode=st.session_state.get("last_weekly_mode", "append_new_row"),
            )
            Path(res.output_path).write_bytes(final_xlsx_bytes)
            res.xlsx_bytes = final_xlsx_bytes
            res.analysis.weekly_report = updated_weekly
            res.analysis.matrix_entry = updated_matrix
            st.success("Edits saved! Use the Download Excel button above to download the updated file.")
            st.rerun()
