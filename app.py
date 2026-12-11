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
        cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned)
        cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        match = re.search(r"\{.*\}", cleaned, flags=re.DOTALL)
        if match:
            return json.loads(match.group(0))
        raise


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
        base_url="https://api.groq.com/openai/v1",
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
        "Respond with ONLY one raw JSON object. Do not wrap in markdown fences or add commentary."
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

### JSON SCHEMA (Return ONLY valid JSON)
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

    last_error = None
    for _ in range(2):
        response = client.chat.completions.create(
            model=model_id,
            temperature=0.3,
            max_completion_tokens=3000,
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

    lines.extend(["", "### Part C Model Answers"])
    for q in data.get("part_c_long", []):
        lines.append(f"- **Q{q.get('q_no')} ({q.get('clo')}):** {q.get('model_answer')}")

    lines.extend(["", "---", "## Scoring Rubric"])
    for r in data.get("scoring_rubric", []):
        lines.append(f"### {r.get('section')} — {r.get('criterion')}")
        lines.append(f"- **Excellent:** {r.get('excellent')}")
        lines.append(f"- **Good:** {r.get('good')}")
        lines.append(f"- **Satisfactory:** {r.get('satisfactory')}")
        lines.append(f"- **Unsatisfactory:** {r.get('unsatisfactory')}")
        lines.append("")

    lines.extend(["", "---", "## CLO Assessment & Mapping Summary"])
    for c in data.get("clo_assessment", []):
        lines.append(
            f"- **{c.get('clo_id')}** ({c.get('allocated_marks')} Marks / {c.get('percentage_of_exam')}%): "
            f"{c.get('clo_description')} — *Mapped to:* {c.get('mapped_questions')} | *Target:* {c.get('attainment_target_note')}"
        )

    return "\n".join(lines)


# --- Main Workspace: Inputs ---
col_left, col_right = st.columns([1, 1])

with col_left:
    st.subheader("1. Upload Lecture Slides (.pptx)")
    uploaded_ppts = st.file_uploader(
        "Upload one or more PowerPoint files covering the exam scope",
        type=["pptx"],
        accept_multiple_files=True,
    )

with col_right:
    st.subheader("2. Approved Course Learning Outcomes (CLOs)")
    clos_input = st.text_area(
        "Enter the approved CLOs from the Dhofar University Course Syllabus",
        height=160,
        value=(
            "CLO1: Explain core computing concepts, hardware components, and data representation.\n"
            "CLO2: Apply algorithmic thinking and problem-solving techniques to structured tasks.\n"
            "CLO3: Analyze system requirements and evaluate appropriate software or network solutions."
        ),
    )

generate_btn = st.button("🚀 Generate Exam Paper, Rubric & CLO Assessment", type="primary", use_container_width=True)

if generate_btn:
    if not api_key:
        st.error("Please enter your GROQ_API_KEY in the sidebar or Streamlit Secrets.")
    elif not uploaded_ppts:
        st.warning("Please upload at least one PowerPoint (`.pptx`) file.")
    elif not clos_input.strip():
        st.warning("Please enter the approved Course Learning Outcomes (CLOs).")
    else:
        try:
            with st.spinner("Extracting slide content from PPTX files..."):
                slides_text = extract_pptx_text(uploaded_ppts)

            if not slides_text.strip():
                st.error("No readable text was found in the uploaded PPTX files.")
            else:
                meta = {
                    "college": college,
                    "department": department,
                    "course_code": course_code,
                    "semester": semester,
                    "instructor": instructor,
                    "exam_type": exam_type,
                    "duration": duration,
                    "num_mcq": num_mcq,
                    "marks_mcq": marks_mcq,
                    "num_short": num_short,
                    "marks_short": marks_short,
                    "num_long": num_long,
                    "marks_long": marks_long,
                    "total_marks": total_marks,
                    "model_name": model_name,
                }
                with st.spinner(f"Generating DU exam paper with `{model_name}`..."):
                    result = generate_du_assessment(api_key.strip(), model_name, slides_text, clos_input.strip(), meta)
                    st.session_state["du_assessment"] = result
                    st.session_state["du_meta"] = meta
                    st.session_state["du_clos"] = clos_input.strip()
        except APIConnectionError as exc:
            st.error("The app could not establish a connection to the Groq API.")
            st.code(get_exception_details(exc))
            st.info(
                "The API endpoint in this updated file is corrected. If this error continues, "
                "the details above should identify whether the failure is DNS, TLS, proxy, "
                "or network related. Check the Streamlit Cloud app logs as well."
            )
        except RateLimitError as exc:
            st.error(f"Groq rate limit reached (`RateLimitError`): {exc}. Wait briefly or switch models in the sidebar.")
        except APIStatusError as exc:
            st.error(f"Groq API returned status {exc.status_code}: {exc.message}")
        except Exception as exc:
            st.error(f"Generation failed ({type(exc).__name__}): {exc}")

# --- Display Results ---
if "du_assessment" in st.session_state:
    data = st.session_state["du_assessment"]
    meta = st.session_state["du_meta"]
    clos_saved = st.session_state["du_clos"]

    st.divider()

    md_export = build_markdown_export(data, meta, clos_saved)
    json_export = json.dumps(data, indent=2)

    dl_col1, dl_col2 = st.columns(2)
    with dl_col1:
        st.download_button(
            "📥 Download Complete Exam Package (Markdown)",
            data=md_export,
            file_name=f"DU_{meta['course_code'].replace(' ', '_')}_{meta['exam_type'].replace(' ', '_')}.md",
            mime="text/markdown",
            use_container_width=True,
        )
    with dl_col2:
        st.download_button(
            "📥 Download Structured Data (JSON)",
            data=json_export,
            file_name=f"DU_{meta['course_code'].replace(' ', '_')}_Assessment.json",
            mime="application/json",
            use_container_width=True,
        )

    tab_paper, tab_key, tab_rubric, tab_clo = st.tabs(
        [
            "📄 Question Paper",
            "✅ Answer Key & Model Solutions",
            "📏 Scoring Rubric",
            "🎯 CLO Assessment & Mapping",
        ]
    )

    with tab_paper:
        st.markdown(f"### DHOFAR UNIVERSITY — {meta['college'].upper()}")
        st.markdown(f"**{meta['department']}** | **{meta['course_code']}** | **{meta['semester']}**")
        st.markdown(
            f"**Assessment:** {meta['exam_type']} | **Duration:** {meta['duration']} | **Total Marks:** {meta['total_marks']:g}"
        )
        st.markdown("**Instructions:**")
        for inst in data.get("exam_instructions", []):
            st.markdown(f"- {inst}")

        st.divider()
        st.subheader(f"Part A: Multiple Choice Questions ({meta['num_mcq'] * meta['marks_mcq']:g} Marks)")
        for q in data.get("part_a_mcqs", []):
            st.markdown(
                f"**Q{q.get('q_no')}.** {q.get('question')}  "
                f"`[{q.get('clo')} | {q.get('bloom_level')} | {q.get('marks')} Mark(s)]`"
            )
            for opt in q.get("options", []):
                st.markdown(f"&nbsp;&nbsp;&nbsp;&nbsp;{opt}")
            st.write("")

        st.divider()
        st.subheader(f"Part B: Short Answer Questions ({meta['num_short'] * meta['marks_short']:g} Marks)")
        for q in data.get("part_b_short", []):
            st.markdown(
                f"**Q{q.get('q_no')}.** {q.get('question')}  "
                f"`[{q.get('clo')} | {q.get('bloom_level')} | {q.get('marks')} Marks]`"
            )
            st.write("")

        st.divider()
        st.subheader(f"Part C: Long / Analytical Questions ({meta['num_long'] * meta['marks_long']:g} Marks)")
        for q in data.get("part_c_long", []):
            st.markdown(
                f"**Q{q.get('q_no')}.** {q.get('question')}  "
                f"`[{q.get('clo')} | {q.get('bloom_level')} | {q.get('marks')} Marks]`"
            )
            st.write("")

    with tab_key:
        st.subheader("Part A — MCQ Answer Key")
        mcq_rows = [
            {
                "Q#": f"Q{q.get('q_no')}",
                "Correct Answer": q.get("correct_answer"),
                "Mapped CLO": q.get("clo"),
                "Bloom's Level": q.get("bloom_level"),
                "Marks": q.get("marks"),
            }
            for q in data.get("part_a_mcqs", [])
        ]
        if mcq_rows:
            st.dataframe(pd.DataFrame(mcq_rows), use_container_width=True, hide_index=True)

        st.subheader("Part B — Short Answer Model Solutions")
        for q in data.get("part_b_short", []):
            with st.expander(f"Q{q.get('q_no')} ({q.get('clo')} • {q.get('marks')} Marks)", expanded=True):
                st.write(q.get("model_answer"))

        st.subheader("Part C — Long Question Model Solutions")
        for q in data.get("part_c_long", []):
            with st.expander(f"Q{q.get('q_no')} ({q.get('clo')} • {q.get('marks')} Marks)", expanded=True):
                st.write(q.get("model_answer"))

    with tab_rubric:
        st.subheader("Analytic Scoring Rubric")
        rubric_items = data.get("scoring_rubric", [])
        if rubric_items:
            rubric_df = pd.DataFrame(rubric_items).rename(
                columns={
                    "section": "Exam Section",
                    "criterion": "Criterion",
                    "excellent": "Excellent (90-100%)",
                    "good": "Good (75-89%)",
                    "satisfactory": "Satisfactory (60-74%)",
                    "unsatisfactory": "Unsatisfactory (<60%)",
                }
            )
            st.table(rubric_df)

    with tab_clo:
        st.subheader("Course Learning Outcomes (CLO) Assessment Matrix")
        clo_items = data.get("clo_assessment", [])
        if clo_items:
            clo_df = pd.DataFrame(clo_items).rename(
                columns={
                    "clo_id": "CLO",
                    "clo_description": "Outcome Description",
                    "mapped_questions": "Mapped Questions",
                    "bloom_levels": "Bloom's Taxonomy",
                    "allocated_marks": "Marks",
                    "percentage_of_exam": "Weight (%)",
                    "attainment_target_note": "Attainment Benchmark",
                }
            )
            st.dataframe(clo_df, use_container_width=True, hide_index=True)

            st.markdown("#### Marks Distribution Across CLOs")
            chart_df = pd.DataFrame(clo_items)[["clo_id", "allocated_marks"]].set_index("clo_id")
            st.bar_chart(chart_df)

