import io
import json
import os
import re
import httpx
import pandas as pd
import streamlit as st
from openai import APIConnectionError, APIStatusError, OpenAI, RateLimitError
from pptx import Presentation

DEFAULT_FREE_MODEL = "openai/gpt-oss-20b"
FREE_TIER_MODELS = [
    "openai/gpt-oss-20b",
    "openai/gpt-oss-120b",
    "qwen/qwen3.8-27b",
    "Custom Model ID...",
]

st.set_page_config(
    page_title="Dhofar University Assessment Generator",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)


def get_secret_or_env_key() -> str:
    env_key = os.getenv("GROQ_API_KEY", "").strip()
    if env_key:
        return env_key
    try:
        if "GROQ_API_KEY" in st.secrets:
            return str(st.secrets["GROQ_API_KEY"]).strip()
    except Exception:
        pass
    return ""


def parse_json_response(raw_text: str) -> dict:
    cleaned = raw_text.strip()
    if cleaned.startswith("```"):
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"\s*```$", "", cleaned)

    start_idx = cleaned.find("{")
    if start_idx == -1:
        raise json.JSONDecodeError("No JSON object found in model output.", cleaned, 0)
    cleaned = cleaned[start_idx:]

    try:
        obj, _ = json.JSONDecoder().raw_decode(cleaned)
        if isinstance(obj, dict):
            return obj
    except json.JSONDecodeError:
        pass

    sanitized = (
        cleaned.replace("\r\n", "\\n")
        .replace("\n", "\\n")
        .replace("\t", "\\t")
    )
    try:
        obj, _ = json.JSONDecoder().raw_decode(sanitized)
        if isinstance(obj, dict):
            return obj
    except json.JSONDecodeError as exc:
        window_start = max(0, exc.pos - 140)
        window_end = min(len(sanitized), exc.pos + 140)
        snippet = sanitized[window_start:window_end]
        raise ValueError(f"{exc} | Near: {snippet!r}") from exc

    raise ValueError("Parsed JSON root was not a JSON object.")


def build_groq_client(api_key: str) -> OpenAI:
    if not api_key or not api_key.strip():
        raise ValueError("GROQ_API_KEY is missing. Enter it in the sidebar or add it to Streamlit Secrets.")

    http_client = httpx.Client(
        timeout=httpx.Timeout(90.0, connect=30.0),
        follow_redirects=True,
        trust_env=True,
    )

    return OpenAI(
        api_key=api_key.strip(),
        base_url="[https://api.groq.com/openai/v1](https://api.groq.com/openai/v1)",
        http_client=http_client,
        max_retries=2,
    )


def get_exception_details(exc: Exception) -> str:
    details = [f"{type(exc).__name__}: {exc}"]
    cause = exc.__cause__ or exc.__context__
    depth = 0
    while cause is not None and depth < 4:
        details.append(f"Caused by {type(cause).__name__}: {cause}")
        cause = cause.__cause__ or cause.__context__
        depth += 1
    return " | ".join(details)


def extract_pptx_text(uploaded_files) -> str:
    if not uploaded_files:
        return ""
    extracted_chunks = []
    for file in uploaded_files:
        prs = Presentation(io.BytesIO(file.getvalue()))
        file_text = [f"=== SOURCE FILE: {file.name} ==="]
        for slide_idx, slide in enumerate(prs.slides, start=1):
            slide_lines = []
            for shape in slide.shapes:
                if shape.has_text_frame:
                    text = shape.text_frame.text.strip()
                    if text:
                        slide_lines.append(text)
                if shape.has_table:
                    for row in shape.table.rows:
                        row_text = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
                        if row_text:
                            slide_lines.append(row_text)
            if slide_lines:
                file_text.append(f"[Slide {slide_idx}]\n" + "\n".join(slide_lines))
        extracted_chunks.append("\n\n".join(file_text))

    combined = "\n\n".join(extracted_chunks)
    return combined[:8000]


def generate_du_assessment(
    key: str,
    model_id: str,
    slide_content: str,
    clos_text: str,
    meta: dict,
) -> dict:
    client = build_groq_client(key)

    system_prompt = (
        "You are a senior university assessment specialist at Dhofar University (Salalah, Oman). "
        "Create a rigorous examination paper strictly grounded in the provided lecture slides and "
        "mapped to approved Course Learning Outcomes (CLOs) and Bloom's Taxonomy. "
        "Respond with ONLY one valid JSON object. Inside JSON string values, use single quotes (') "
        "instead of unescaped double quotes (\") and keep text on single lines (use \\n if a break is needed)."
    )

    user_prompt = f"""
Create a complete **{meta['exam_type']}** for Dhofar University based ONLY on the uploaded lecture slides below.

### COURSE METADATA
- College: {meta['college']}
- Department: {meta['department']}
- Course: {meta['course_code']}
- Semester: {meta['semester']}
- Assessment Type: {meta['exam_type']}
- Duration: {meta['duration']}
- Total Marks: {meta['total_marks']}

### APPROVED COURSE LEARNING OUTCOMES (CLOs)
{clos_text}

### LECTURE SLIDE CONTENT
{slide_content}

### REQUIRED PAPER STRUCTURE
1. **Part A - MCQs:** {meta['num_mcq']} questions, {meta['marks_mcq']} marks each (4 options A-D, correct answer, Bloom's level, mapped CLO ID).
2. **Part B - Short Answer Questions:** {meta['num_short']} questions, {meta['marks_short']} marks each (concise model answer, Bloom's level, mapped CLO ID).
3. **Part C - Long / Analytical Questions:** {meta['num_long']} questions, {meta['marks_long']} marks each (structured model solution outline, Bloom's level, mapped CLO ID).
4. **Scoring Rubric:** Criteria across Part A, Part B, and Part C (excellent, good, satisfactory, unsatisfactory).
5. **CLO Assessment & Alignment Matrix:** Every CLO with mapped questions, Bloom's levels, allocated marks, percentage of exam, and attainment benchmark.

### JSON FORMATTING RULES
- Return strictly valid JSON with proper commas between all array elements and object properties.
- Do not include raw double quotes inside string values; use single quotes (') instead.
- Do not include unescaped newlines inside string values.

### JSON SCHEMA
{{
  "exam_instructions": ["Instruction 1", "Instruction 2"],
  "part_a_mcqs": [
    {{
      "q_no": 1,
      "question": "...",
      "options": ["A) ...", "B) ...", "C) ...", "D) ..."],
      "correct_answer": "A) ...",
      "clo": "CLO1",
      "bloom_level": "Remember / Understand",
      "marks": {meta['marks_mcq']}
    }}
  ],
  "part_b_short": [
    {{
      "q_no": 1,
      "question": "...",
      "model_answer": "...",
      "clo": "CLO2",
      "bloom_level": "Apply",
      "marks": {meta['marks_short']}
    }}
  ],
  "part_c_long": [
    {{
      "q_no":
