# Retrover — Technical Seminar Research Paper AI Agent

A portable, locally run Python + Streamlit AI agent that reads a research paper PDF (one at a time) using a cloud LLM API (no local LLM downloads required) and fills:
- **Sheet 1 (`Weekly Reports`)**: Columns `E`–`Z` (starting from Column `E`: `Research domain`), plus `A`–`D` from your sidebar profile.
- **Sheet 2 (`Literature Matrix`)**: All 31 columns (`A`–`AE`).
- **Sheets 3, 4, and 5 (`Faculty Evaluation`, `Rubric`, `Progress Summary`)**: Left **completely untouched** for faculty evaluation.

## Setup on Any Laptop

1. **Install Python 3.10+** (verified on Python 3.11).
2. **Install dependencies** from this project folder:
   ```bash
   python -m pip install -r requirements.txt
   ```
3. **Get your own free API key:**
   - Go to [Google AI Studio](https://aistudio.google.com) and create a free **Gemini API key** (no credit card required on the Free Tier).
   - *(Optional)* Copy `.env.example` to `.env` and paste your key:
     ```bash
     GEMINI_API_KEY=your_key_here
     ```
     Or simply paste your key directly in the app sidebar when it opens.
4. **Run the app:**
   ```bash
   python -m streamlit run app.py
   ```
5. **Using the app:**
   - Enter your **Name**, **Roll Number**, **Faculty Mentor**, and **Week No.** in the sidebar.
   - Optionally upload your own blank `.xlsx` template or an already-started `.xlsx` file to append new papers (`P01`, `P02`, ...).
   - Upload **1 PDF at a time**, click **Analyze Paper & Fill Sheets 1 & 2**, review/edit the table if needed, and click **Download Filled Excel Workbook (.xlsx)**.
