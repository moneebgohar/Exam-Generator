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
)


def get_groq_api_key() -> str:
    env_key = os.getenv("GROQ_API_KEY", "").strip()
    if env_key:
        return env_key
    try:
        secret_key = str(st.secrets.get("GROQ_API_KEY", "")).strip()
        if secret_key:
            return secret_key
    except Exception:
        pass
    return st.sidebar.text_input(
        "Groq API Key",
        type="password",
        placeholder="gsk_...",
        help="Get a free API key at console.groq.com or add GROQ_API_KEY in Streamlit Secrets",
    ).strip()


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

    # Fallback for unescaped literal newlines/tabs inside JSON strings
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
    """
    Create a Groq client using its OpenAI-compatible API endpoint.

    Important:
    - Keep the base URL as a normal URL (not a Markdown hyperlink).
    - Do not delete proxy environment variables. Streamlit Cloud or a
      managed network may need them to reach external services.
    - Use a bounded timeout and a small retry count.
    """
    if not api_key or not api_key.strip():
        raise ValueError("GROQ_API_KEY is missing. Add it to Streamlit Secrets.")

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
    """Return the exception and its underlying network cause, if available."""
    details = [f"{type(exc).__name__}: {exc}"]
    cause = exc.__cause__ or exc.__context__
    depth = 0
    while cause is not None and depth < 4:
        details.append(f"Caused by {type(cause).__name__}: {cause}")
        cause = cause.__cause__ or cause.__context__
        depth += 1
    return " | ".join(details)


# --- Header ---
st.title("🎓 Dhofar University Assessment Generator")
st.caption("Automated Exam Paper, CLO Mapping & Rubric Builder from Lecture PPTs • Powered by Groq Free Tier")

# --- Sidebar: Configuration & Course Metadata ---
with st.sidebar:
    st.header("⚙️ Configuration")
    api_key = get_groq_api_key()

    selected_option = st.selectbox(
        "Free Groq Model",
        FREE_TIER_MODELS,
        index=0,
        help="Free tier models are subject to Groq rate limits (RPM/RPD/TPM/TPD).",
    )
    if selected_option == "Custom Model ID...":
        model_name = st.text_input("Custom Groq Model ID", value=DEFAULT_FREE_MODEL).strip() or DEFAULT_FREE_MODEL
    else:
        model_name = selected_option

    test_connection = st.button("🔌 Test Groq API Connection", use_container_width=True)
    if test_connection:
        if not api_key:
            st.error("Enter GROQ_API_KEY in Streamlit Secrets or in the API key field.")
        else:
            try:
                test_client = build_groq_client(api_key)
                test_client.models.list()
                st.success("Groq API connection and API key are working.")
            except APIStatusError as exc:
                st.error(f"Groq responded, but returned HTTP {exc.status_code}.")
                st.code(str(exc))
            except Exception as exc:
                st.error("Groq connection test failed.")
                st.code(get_exception_details(exc))

    st.divider()
    st.header("🏫 Course Details")
    college = st.text_input("College", value="College of Arts and Applied Sciences")
    department = st.text_input("Department", value="Department of Computer Science")
    course_code = st.text_input("Course Code & Title", value="CMPS 101 - Introduction to Computing")
    semester = st.text_input("Academic Year / Semester", value="Fall 2026 - 2027")
    instructor = st.text_input("Instructor Name", placeholder="Dr. ...")

    st.divider()
    st.header("📝 Exam Structure")
    exam_type = st.selectbox(
        "Assessment Type",
        ["Test / Quiz", "Midterm Examination", "Final Examination"],
        index=1,
    )
    duration = st.text_input("Exam Duration", value="90 Minutes")

    col_q1, col_q2, col_q3 = st.columns(3)
    with col_q1:
        num_mcq = st.number_input("MCQs", min_value=1, max_value=30, value=5)
        marks_mcq = st.number_input("Marks/MCQ", min_value=0.5, max_value=5.0, value=1.0, step=0.5)
    with col_q2:
        num_short = st.number_input("Short Qs", min_value=1, max_value=15, value=3)
        marks_short = st.number_input("Marks/Short", min_value=1.0, max_value=10.0, value=3.0, step=0.5)
    with col_q3:
        num_long = st.number_input("Long Qs", min_value=1, max_value=10, value=2)
        marks_long = st.number_input("Marks/Long", min_value=2.0, max_value=20.0, value=8.0, step=1.0)

    total_marks = (num_mcq * marks_mcq) + (num_short * marks_short) + (num_long * marks_long)
    st.info(f"**Calculated Total Marks:** {total_marks:g}")


# --- Helper: Extract Text from Uploaded PPTX Files ---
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


# --- Helper: Generate Assessment via Groq Free Model ---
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
      "q_no": 1,
      "question": "...",
      "model_answer": "...",
      "clo": "CLO3",
      "bloom_level": "Analyze / Evaluate",
      "marks": {meta['marks_long']}
    }}
  ],
  "scoring_rubric": [
    {{
      "section": "Part B - Short Answer Questions",
      "criterion": "Conceptual Accuracy & Completeness",
      "excellent": "100% marks: ...",
      "good": "75% marks: ...",
      "satisfactory": "50% marks: ...",
      "unsatisfactory": "0-25% marks: ..."
    }}
  ],
  "clo_assessment": [
    {{
      "clo_id": "CLO1",
      "clo_description": "...",
      "mapped_questions": "Part A (Q1, Q2), Part B (Q1)",
      "bloom_levels": "Understand, Apply",
      "allocated_marks": 5,
      "percentage_of_exam": 25.0,
      "attainment_target_note": "Students scoring >= 70% on these items demonstrate CLO1 attainment."
    }}
  ]
}}
"""

    question_count = meta["num_mcq"] + meta["num_short"] + meta["num_long"]
    completion_budget = min(8192, max(4500, 3000 + question_count * 160))

    last_error = None
    for _ in range(2):
        response = client.chat.completions.create(
            model=model_id,
            temperature=0.2,
            max_completion_tokens=completion_budget,
            response_format={"type": "json_object"},
            messages=[
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
        )
        content = response.choices[0].message.content or ""
        if not content.strip():
            last_error = ValueError("The model returned an empty response.")
            continue
        try:
            return parse_json_response(content)
        except Exception as exc:
            last_error = exc

    raise ValueError(f"Model output could not be parsed as JSON after retry: {last_error}")


# --- Format Exportable Markdown Document ---
def build_markdown_export(data: dict, meta: dict, clos_text: str) -> str:
    lines = [
        "# DHOFAR UNIVERSITY",
        f"## {meta['college']}",
        f"### {meta['department']}",
        "",
        f"**Course:** {meta['course_code']} | **Semester:** {meta['semester']}",
        f"**Assessment:** {meta['exam_type']} | **Duration:** {meta['duration']} | **Total Marks:** {meta['total_marks']:g}",
        f"**Instructor:** {meta['instructor'] or '____________________'}",
        "",
        "---",
        "### Approved Course Learning Outcomes (CLOs)",
        clos_text,
        "",
        "### General Instructions",
    ]
    for inst in data.get("exam_instructions", []):
        lines.append(f"- {inst}")

    lines.extend(["", "---", f"## Part A: Multiple Choice Questions ({meta['num_mcq'] * meta['marks_mcq']:g} Marks)"])
    for q in data.get("part_a_mcqs", []):
        lines.append(
            f"**Q{q.get('q_no')}.** {q.get('question')} "
            f"*[{q.get('clo')} | {q.get('bloom_level')} | {q.get('marks')} Mark(s)]*"
        )
        for opt in q.get("options", []):
            lines.append(f"- {opt}")
        lines.append("")

    lines.extend(["", "---", f"## Part B: Short Answer Questions ({meta['num_short'] * meta['marks_short']:g} Marks)"])
    for q in data.get("part_b_short", []):
        lines.append(
            f"**Q{q.get('q_no')}.** {q.get('question')} "
            f"*[{q.get('clo')} | {q.get('bloom_level')} | {q.get('marks')} Marks]*"
        )
        lines.append("")

    lines.extend(["", "---", f"## Part C: Long / Analytical Questions ({meta['num_long'] * meta['marks_long']:g} Marks)"])
    for q in data.get("part_c_long", []):
        lines.append(
            f"**Q{q.get('q_no')}.** {q.get('question')} "
            f"*[{q.get('clo')} | {q.get('bloom_level')} | {q.get('marks')} Marks]*"
        )
        lines.append("")

    lines.extend(["", "---", "## Answer Key & Model Solutions", "### Part A Key"])
    for q in data.get("part_a_mcqs", []):
        lines.append(f"- **Q{q.get('q_no')}:** {q.get('correct_answer')} ({q.get('clo')})")

    lines.extend(["", "### Part B Model Answers"])
    for q in data.get("part_b_short", []):
        lines.append(f"- **Q{q.get('q_no')} ({q.get('clo')}):** {q.get('model_answer')}")
