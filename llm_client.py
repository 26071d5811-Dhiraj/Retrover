"""LLM client supporting Google Gemini API (native PDF + JSON schema) and OpenAI-compatible fallback."""

import base64
import json
import os
import tempfile
import time
from pathlib import Path
from typing import Optional

import httpx
from google import genai
from google.genai.errors import APIError
from pydantic import ValidationError

from agent.pdf_parser import ParsedPDF
from agent.schemas import PaperAnalysisBundle
from config import DEFAULT_GEMINI_MODEL, GEMINI_MODELS

INLINE_PDF_LIMIT_BYTES = 15 * 1024 * 1024  # 15 MB
MAX_TEXT_CHARS = 45_000
REQUEST_TIMEOUT_SEC = 60.0
REQUEST_TIMEOUT_MS = 60_000  # 60 seconds per API request

SYSTEM_PROMPT = """You are an expert academic research assistant helping a graduate technical seminar student analyze a research paper PDF.
Your output populates two sheets of a Technical Seminar Research Evaluation workbook:
1. Sheet 2 ("Literature Matrix"): comprehensive, accurate extraction of the paper's metadata, problem, methodology, algorithms, architecture, datasets, tools, metrics, results, baselines, contributions, strengths, author limitations, student-identified critical limitations, future work, potential gap, possible extension, feasibility, exact evidence location (page/section/table/figure), and relevance.
2. Sheet 1 ("Weekly Reports", Columns E-S): synthesis starting from Column E ("Research domain") onward.

CRITICAL GROUNDING RULES:
- Rely strictly on the provided PDF content. NEVER invent datasets, DOIs, metrics, baselines, or numbers that are not in the paper.
- If a field such as DOI/URL, venue, dataset, or baseline is missing from the paper, write "Not specified in paper".
- For "evidence_location", cite specific sections, page numbers, tables, or figures (e.g., "Abstract (p. 1); Section 3.2 (p. 4); Table 2 (p. 6)").
- Keep each field concise, clear, and academic so it fits cleanly in an Excel evaluation matrix (2-5 sentences or structured semicolon-separated items).
- Refer to the paper by its assigned Paper ID ({paper_id}) when writing Sheet 1 fields such as "candidate_gaps_and_paper_ids" and "matrix_additions_revisions"."""


def _build_user_prompt(paper_id: str, parsed_pdf: ParsedPDF, existing_context: str = "") -> str:
    context_block = f"\nExisting workbook context:\n{existing_context}\n" if existing_context else ""
    return (
        f"Analyze the attached research paper PDF (filename: {parsed_pdf.filename}, "
        f"pages: {parsed_pdf.page_count}). Assign it Paper ID: {paper_id}.\n"
        f"{context_block}\n"
        "Return a valid JSON object matching the required schema with:\n"
        "- `matrix_entry`: all 28 Literature Matrix extraction fields (Columns C through AC, plus AE review_status).\n"
        "- `weekly_report`: all Weekly Report fields from Column E (`research_domain`) through Column S (`challenges`), "
        "plus `matrix_additions_revisions` referencing this Paper ID.\n"
    )


def _candidate_models(primary_model: str, auto_fallback: bool = True) -> list[str]:
    if not auto_fallback:
        return [primary_model]
    models = [primary_model]
    for m in GEMINI_MODELS:
        if m not in models:
            models.append(m)
    return models


def test_gemini_connection(api_key: str, model: str = DEFAULT_GEMINI_MODEL, auto_fallback: bool = True) -> tuple[str, str]:
    """Quick connectivity check for the Gemini API key; returns (used_model, reply)."""
    key = (api_key or os.getenv("GEMINI_API_KEY") or "").strip()
    if not key:
        raise ValueError("Missing Gemini API key.")
    client = genai.Client(
        api_key=key,
        http_options={"timeout": 15_000, "retry_options": {"attempts": 1}},
    )
    last_err: Optional[Exception] = None
    for candidate in _candidate_models(model, auto_fallback=auto_fallback):
        try:
            interaction = client.interactions.create(
                model=candidate,
                input="Reply with the single word: OK",
                generation_config={"max_output_tokens": 16},
                store=False,
                timeout=15.0,
            )
            return candidate, (interaction.output_text or "OK").strip()
        except APIError as api_err:
            last_err = api_err
            if api_err.code in (429, 503):
                continue
            raise RuntimeError(f"Gemini API error ({api_err.code}): {api_err.message}") from api_err
    raise RuntimeError(f"All Gemini models busy ({getattr(last_err, 'code', 'error')}): {last_err}")


def analyze_paper_with_gemini(
    parsed_pdf: ParsedPDF,
    paper_id: str,
    api_key: Optional[str] = None,
    model: str = DEFAULT_GEMINI_MODEL,
    existing_context: str = "",
    use_native_pdf: bool = False,
    progress_callback=None,
    auto_fallback: bool = True,
    max_retries: int = 1,
) -> PaperAnalysisBundle:
    """Send a PDF (fast page-indexed text or native multimodal PDF) to Gemini and return structured JSON."""
    key = (api_key or os.getenv("GEMINI_API_KEY") or "").strip()
    if not key:
        raise ValueError("Missing Gemini API key. Provide it in the sidebar or set GEMINI_API_KEY in .env.")

    client = genai.Client(
        api_key=key,
        http_options={"timeout": REQUEST_TIMEOUT_MS, "retry_options": {"attempts": 1}},
    )
    base_prompt = SYSTEM_PROMPT.format(paper_id=paper_id) + "\n\n" + _build_user_prompt(
        paper_id=paper_id,
        parsed_pdf=parsed_pdf,
        existing_context=existing_context,
    )

    uploaded_file = None
    tmp_path: Optional[Path] = None
    should_use_pdf_bytes = use_native_pdf or parsed_pdf.is_scanned_likely
    try:
        if should_use_pdf_bytes:
            if len(parsed_pdf.pdf_bytes) <= INLINE_PDF_LIMIT_BYTES:
                b64_data = base64.b64encode(parsed_pdf.pdf_bytes).decode("utf-8")
                doc_part = {
                    "type": "document",
                    "mime_type": "application/pdf",
                    "data": b64_data,
                    "resolution": "medium",
                }
            else:
                with tempfile.NamedTemporaryFile(suffix=".pdf", delete=False) as tmp:
                    tmp.write(parsed_pdf.pdf_bytes)
                    tmp_path = Path(tmp.name)
                uploaded_file = client.files.upload(file=str(tmp_path), config={"mime_type": "application/pdf"})
                doc_part = {
                    "type": "document",
                    "mime_type": "application/pdf",
                    "uri": uploaded_file.uri,
                    "resolution": "medium",
                }
            interaction_input = [{"type": "text", "text": base_prompt}, doc_part]
        else:
            text_excerpt = parsed_pdf.page_indexed_text[:MAX_TEXT_CHARS]
            interaction_input = f"{base_prompt}\n\nRESEARCH PAPER CONTENT (page-indexed):\n{text_excerpt}"

        candidates = _candidate_models(model, auto_fallback=auto_fallback)
        last_api_err: Optional[APIError] = None
        for idx_m, active_model in enumerate(candidates):
            if idx_m > 0 and progress_callback:
                progress_callback(f"Switching to fallback model {active_model} due to high demand...")
            for attempt in range(max_retries + 1):
                try:
                    chunks: list[str] = []
                    last_report = 0.0
                    gen_config = {"thinking_level": "low"} if active_model.startswith("gemini-4") else {}
                    create_kwargs = dict(
                        model=active_model,
                        input=interaction_input,
                        response_format={
                            "type": "text",
                            "mime_type": "application/json",
                            "schema": PaperAnalysisBundle.model_json_schema(),
                        },
                        store=False,
                        stream=True,
                        timeout=REQUEST_TIMEOUT_SEC,
                    )
                    if gen_config:
                        create_kwargs["generation_config"] = gen_config

                    stream = client.interactions.create(**create_kwargs)
                    fallback_text = ""
                    for event in stream:
                        ev_type = getattr(event, "event_type", None)
                        if ev_type == "step.delta":
                            delta = getattr(event, "delta", None)
                            d_type = getattr(delta, "type", None)
                            if d_type == "text" and getattr(delta, "text", None):
                                chunks.append(delta.text)
                                now = time.monotonic()
                                if progress_callback and (now - last_report) >= 1.5:
                                    total_chars = sum(len(c) for c in chunks)
                                    progress_callback(f"Receiving structured JSON from {active_model} ({total_chars} chars)...")
                                    last_report = now
                            elif d_type == "thought_summary":
                                now = time.monotonic()
                                if progress_callback and (now - last_report) >= 2.0:
                                    progress_callback(f"Model {active_model} is analyzing the paper...")
                                    last_report = now
                        elif ev_type == "interaction.completed":
                            inter = getattr(event, "interaction", None)
                            if inter is not None and getattr(inter, "output_text", None):
                                fallback_text = inter.output_text

                    raw_json = "".join(chunks).strip() or fallback_text.strip()
                    if not raw_json:
                        raise ValueError("Gemini API returned an empty response.")
                    return PaperAnalysisBundle.model_validate_json(raw_json)
                except APIError as api_err:
                    last_api_err = api_err
                    if api_err.code in (429, 503):
                        break  # Try next fallback model immediately
                    raise RuntimeError(f"Gemini API error ({api_err.code}): {api_err.message}") from api_err
                except ValidationError as val_err:
                    if attempt < max_retries:
                        time.sleep(1)
                    else:
                        raise RuntimeError(f"Gemini returned invalid JSON structure: {val_err}") from val_err
                except Exception as exc:
                    raise RuntimeError(f"Gemini request failed: {exc}") from exc

        raise RuntimeError(
            f"All Gemini models are currently busy ({getattr(last_api_err, 'code', 503)}): "
            f"{getattr(last_api_err, 'message', last_api_err)}"
        )
    finally:
        if uploaded_file is not None:
            try:
                client.files.delete(name=uploaded_file.name)
            except Exception:
                pass
        if tmp_path is not None and tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass


def analyze_paper_with_openai_compatible(
    parsed_pdf: ParsedPDF,
    paper_id: str,
    api_key: str,
    base_url: str,
    model: str,
    existing_context: str = "",
) -> PaperAnalysisBundle:
    """Fallback text-based JSON extraction for OpenAI-compatible free/paid APIs (Groq, OpenRouter, etc.)."""
    if parsed_pdf.is_scanned_likely:
        raise ValueError(
            "This PDF appears to be scanned/image-based with very little extractable text. "
            "Use the Gemini API provider for native multimodal PDF reading."
        )

    schema_json = json.dumps(PaperAnalysisBundle.model_json_schema(), indent=2)
    text_excerpt = parsed_pdf.page_indexed_text[:80_000]
    prompt = (
        f"{SYSTEM_PROMPT.format(paper_id=paper_id)}\n\n"
        f"{_build_user_prompt(paper_id=paper_id, parsed_pdf=parsed_pdf, existing_context=existing_context)}\n"
        f"PDF CONTENT (page-indexed):\n{text_excerpt}\n\n"
        f"Return ONLY valid JSON conforming strictly to this JSON Schema:\n{schema_json}"
    )

    endpoint = base_url.rstrip("/") + "/chat/completions"
    headers = {"Authorization": f"Bearer {api_key.strip()}", "Content-Type": "application/json"}
    payload = {
        "model": model.strip(),
        "messages": [{"role": "user", "content": prompt}],
        "response_format": {"type": "json_object"},
        "temperature": 0.1,
    }

    with httpx.Client(timeout=120.0) as http:
        resp = http.post(endpoint, headers=headers, json=payload)
        resp.raise_for_status()
        data = resp.json()

    content = data["choices"][0]["message"]["content"]
    return PaperAnalysisBundle.model_validate_json(content)
