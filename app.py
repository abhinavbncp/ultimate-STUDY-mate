import io
import json
import streamlit as st
from fpdf import FPDF
from google import genai
from google.genai import types
from google.genai.errors import ClientError
from PIL import Image
from pptx import Presentation
from pydantic import BaseModel

# ==========================================
# PAGE CONFIG & CREATOR METADATA
# ==========================================
CREATOR_NAME = "Abhinav Singh"
APP_TITLE = "Ultimate Study Mate"
MAX_FILES = 5

st.set_page_config(
    page_title=f"{APP_TITLE} | by {CREATOR_NAME}",
    layout="centered",
    initial_sidebar_state="collapsed",
)

# Initialize Gemini Client safely
if "GEMINI_API_KEY" not in st.secrets:
    st.error("Setup incomplete: Missing GEMINI_API_KEY in Streamlit Secrets.")
    st.stop()

client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])

# Initialize Navigation & Session State
defaults = {
    "step": 1,
    "source_type": None,
    "merged_quiz": {"mcqs": [], "short_answers": [], "long_answers": []},
    "file_names": [],
    "q_type": None,
    "difficulty": "Standard Exam Level",
}
for key, val in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = val


# ==========================================
# STRUCTURED OUTPUT SCHEMA (PREVENTS JSON ERRORS)
# ==========================================
class MCQItem(BaseModel):
    question: str
    options: list[str]
    answer: str
    explanation: str


class QAItem(BaseModel):
    question: str
    model_answer: str


class QuizSchema(BaseModel):
    mcqs: list[MCQItem]
    short_answers: list[QAItem]
    long_answers: list[QAItem]


def go_to(step_num: int):
    st.session_state.step = step_num
    st.rerun()


def extract_pptx_text(file_bytes: bytes) -> str:
    prs = Presentation(io.BytesIO(file_bytes))
    slides_text = []
    for idx, slide in enumerate(prs.slides, start=1):
        content = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                text = shape.text_frame.text.strip()
                if text:
                    content.append(text)
        if content:
            slides_text.append(f"--- Slide {idx} ---\n" + "\n".join(content))
    return "\n\n".join(slides_text)


def sanitize_pdf_text(text: str) -> str:
    """Convert common Unicode symbols to ASCII-safe equivalents for standard PDF fonts."""
    replacements = {
        "\u2013": "-",
        "\u2014": "--",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2022": "*",
        "\u2026": "...",
        "\u2192": "->",
        "\u2264": "<=",
        "\u2265": ">=",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    return text.encode("latin-1", "replace").decode("latin-1")


def write_block(pdf: FPDF, text: str, font_style: str = "", font_size: int = 10, line_height: int = 6):
    pdf.set_x(pdf.l_margin)
    pdf.set_font("Helvetica", font_style, font_size)
    safe_text = sanitize_pdf_text(text)
    pdf.multi_cell(pdf.epw, line_height, safe_text, wrapmode="CHAR")


def build_unified_pdf(merged_data: dict, file_names: list, q_type_label: str, difficulty_label: str) -> bytes:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    # Main Header Banner
    write_block(pdf, f"{APP_TITLE} - Revision Q&A Sheet", font_style="B", font_size=16, line_height=9)
    write_block(
        pdf,
        f"Created using {APP_TITLE} by {CREATOR_NAME} | Sources: {', '.join(file_names)}",
        font_style="I",
        font_size=9,
        line_height=6,
    )
    write_block(
        pdf,
        f"Format: {q_type_label} | Difficulty: {difficulty_label}",
        font_style="",
        font_size=10,
        line_height=6,
    )
    pdf.ln(5)

    # 1. All MCQs Together
    if merged_data.get("mcqs"):
        write_block(pdf, "Multiple Choice Questions", font_style="B", font_size=13, line_height=9)
        pdf.ln(2)
        for i, q in enumerate(merged_data["mcqs"], start=1):
            write_block(pdf, f"Q{i}. {q['question']}", font_style="B", font_size=11)
            for opt in q["options"]:
                write_block(pdf, f"   {opt}", font_style="", font_size=10)
            write_block(pdf, f"Correct Answer: {q['answer']}", font_style="B", font_size=10)
            write_block(pdf, f"Explanation: {q['explanation']}", font_style="I", font_size=10)
            pdf.ln(3)

    # 2. All Short Answers Together
    if merged_data.get("short_answers"):
        if merged_data.get("mcqs"):
            pdf.ln(3)
        write_block(pdf, "Short Answer / Viva Questions", font_style="B", font_size=13, line_height=9)
        pdf.ln(2)
        for i, q in enumerate(merged_data["short_answers"], start=1):
            write_block(pdf, f"Q{i}. {q['question']}", font_style="B", font_size=11)
            write_block(pdf, f"Model Answer: {q['model_answer']}", font_style="", font_size=10)
            pdf.ln(3)

    # 3. All Long Answers Together
    if merged_data.get("long_answers"):
        if merged_data.get("mcqs") or merged_data.get("short_answers"):
            pdf.ln(3)
        write_block(pdf, "Long Answer Questions", font_style="B", font_size=13, line_height=9)
        pdf.ln(2)
        for i, q in enumerate(merged_data["long_answers"], start=1):
            write_block(pdf, f"Q{i}. {q['question']}", font_style="B", font_size=11)
            clean_ans = q["model_answer"].replace("**", "").replace("###", "").replace("##", "")
            write_block(pdf, clean_ans, font_style="", font_size=10)
            pdf.ln(4)

    return bytes(pdf.output())


# ==========================================
# TOP HEADER & STEP INDICATOR
# ==========================================
st.title(APP_TITLE)
st.caption(
    f"Turn up to {MAX_FILES} slides, PDFs, or textbook pages into one unified revision test • Created by **{CREATOR_NAME}**"
)

step_labels = {
    1: "Step 1 of 3: Choose Material Format",
    2: f"Step 2 of 3: Upload (Up to {MAX_FILES} Files) & Customize",
    3: "Step 3 of 3: Practice & Download Unified PDF",
}
st.progress(st.session_state.step / 3, text=step_labels[st.session_state.step])
st.divider()

# ==========================================
# PAGE 1: SELECT FILE TYPE
# ==========================================
if st.session_state.step == 1:
    st.subheader("What are you studying from today?")
    st.write(f"Pick your study material format below (you can upload up to **{MAX_FILES} files** at once):")

    col1, col2, col3 = st.columns(3)
    with col1:
        with st.container(border=True):
            st.markdown("#### Pictures / Pages")
            st.caption(f"Upload up to {MAX_FILES} textbook pages, diagrams, or notes.")
            if st.button("Select Pictures", use_container_width=True, type="primary"):
                st.session_state.source_type = "Picture"
                go_to(2)

    with col2:
        with st.container(border=True):
            st.markdown("#### Lecture PPTs")
            st.caption(f"Upload up to {MAX_FILES} `.pptx` slide decks together.")
            if st.button("Select PPTs", use_container_width=True, type="primary"):
                st.session_state.source_type = "PPT"
                go_to(2)

    with col3:
        with st.container(border=True):
            st.markdown("#### PDF Notes")
            st.caption(f"Upload up to {MAX_FILES} chapter PDFs or handouts at once.")
            if st.button("Select PDFs", use_container_width=True, type="primary"):
                st.session_state.source_type = "PDF"
                go_to(2)

# ==========================================
# PAGE 2: UPLOAD CONTENT & CONFIGURE QUIZ
# ==========================================
elif st.session_state.step == 2:
    src = st.session_state.source_type
    st.subheader(f"Upload up to {MAX_FILES} {src}s")

    prepared_items = []

    if src == "Picture":
        input_method = st.radio(
            "How would you like to add images?",
            [f"Upload Image Files (Up to {MAX_FILES})", "Take Live Camera Photo (1 Page)"],
            horizontal=True,
        )
        if input_method.startswith("Upload"):
            pics = st.file_uploader(
                f"Choose up to {MAX_FILES} JPG or PNG images",
                type=["jpg", "jpeg", "png"],
                accept_multiple_files=True,
            )
            if pics:
                if len(pics) > MAX_FILES:
                    st.warning(f"Maximum {MAX_FILES} files allowed at once. Only the first {MAX_FILES} will be processed.")
                    pics = pics[:MAX_FILES]
                cols = st.columns(len(pics))
                for idx, p in enumerate(pics):
                    img = Image.open(p)
                    clean_name = p.name.rsplit(".", 1)[0]
                    prepared_items.append({"name": clean_name, "mode": "image", "content": img})
                    with cols[idx]:
                        st.image(img, caption=clean_name, use_container_width=True)
        else:
            pic = st.camera_input("Hold the page steady and snap a clear photo")
            if pic:
                img = Image.open(pic)
                prepared_items.append({"name": "Captured_Page", "mode": "image", "content": img})
                st.image(img, caption="Captured Page Preview", use_container_width=True)

    elif src == "PPT":
        ppt_files = st.file_uploader(
            f"Upload up to {MAX_FILES} PowerPoint files (.pptx)",
            type=["pptx"],
            accept_multiple_files=True,
        )
        if ppt_files:
            if len(ppt_files) > MAX_FILES:
                st.warning(f"Maximum {MAX_FILES} files allowed at once. Only the first {MAX_FILES} will be processed.")
                ppt_files = ppt_files[:MAX_FILES]
            for pf in ppt_files:
                extracted = extract_pptx_text(pf.read())
                clean_name = pf.name.rsplit(".", 1)[0]
                if extracted.strip():
                    prepared_items.append({"name": clean_name, "mode": "text", "content": extracted})
                    st.success(f"Ready: **{pf.name}**")
                else:
                    st.warning(f"Skipped **{pf.name}** (no readable text found; convert scanned slides to PDF first).")

    elif src == "PDF":
        pdf_files = st.file_uploader(
            f"Upload up to {MAX_FILES} PDF files (.pdf)",
            type=["pdf"],
            accept_multiple_files=True,
        )
        if pdf_files:
            if len(pdf_files) > MAX_FILES:
                st.warning(f"Maximum {MAX_FILES} files allowed at once. Only the first {MAX_FILES} will be processed.")
                pdf_files = pdf_files[:MAX_FILES]
            for pdf_f in pdf_files:
                clean_name = pdf_f.name.rsplit(".", 1)[0]
                prepared_items.append({"name": clean_name, "mode": "pdf", "content": pdf_f.read()})
                st.success(f"Ready: **{pdf_f.name}**")

    st.divider()
    st.subheader("Customize Your Test")

    col_a, col_b = st.columns(2)
    with col_a:
        q_type = st.selectbox(
            "Question Format",
            [
                "MCQs (Multiple Choice)",
                "Short Answers (2-3 Marks / Viva)",
                "Long Answers (5-10 Marks Structured)",
                "Mixed Exam Set (MCQs + Short + Long)",
            ],
        )
    with col_b:
        difficulty = st.selectbox(
            "Difficulty Level",
            [
                "Quick Recall (Easy)",
                "Standard Exam Level",
                "Conceptual & Application (Hard)",
            ],
            index=1,
        )

    num_q = st.slider("Number of questions PER FILE", min_value=3, max_value=20, value=8)

    if prepared_items:
        total_est = len(prepared_items) * num_q
        st.info(
            f"**Batch Summary:** {len(prepared_items)} file(s) × {num_q} questions = **~{total_est} total questions** grouped together by question type."
        )

    st.write("")
    col_back, col_next = st.columns([1, 2])
    with col_back:
        if st.button("← Change Format", use_container_width=True):
            go_to(1)

    with col_next:
        generate_clicked = st.button(
            f"Generate Questions ({len(prepared_items)} File{'s' if len(prepared_items) != 1 else ''}) →",
            type="primary",
            use_container_width=True,
            disabled=(len(prepared_items) == 0),
        )

    if generate_clicked and prepared_items:
        merged = {"mcqs": [], "short_answers": [], "long_answers": []}
        collected_names = []
        progress_bar = st.progress(0, text="Starting batch generation...")
        had_error = False

        for idx, item in enumerate(prepared_items):
            progress_bar.progress(
                idx / len(prepared_items),
                text=f"Analyzing file {idx + 1} of {len(prepared_items)}: {item['name']}...",
            )

            prompt = f"""
            You are an expert university tutor. Strictly based on the provided study material ("{item['name']}"),
            generate {num_q} total questions of type: "{q_type}" at "{difficulty}" difficulty.
            - Keep explanations to 1-2 crisp sentences.
            - Keep short_answers to 3-4 concise key points.
            - Keep long_answers to 5-6 structured exam bullet points so all {num_q} questions fit cleanly.
            - Leave unused question category lists empty [].
            """

            if item["mode"] == "image":
                payload = [item["content"], prompt]
            elif item["mode"] == "pdf":
                payload = [
                    types.Part.from_bytes(data=item["content"], mime_type="application/pdf"),
                    prompt,
                ]
            else:
                payload = [f"Study Material ({item['name']}):\n{item['content']}\n\n{prompt}"]

            parsed = None
            last_err = None
            for attempt in range(2):
                try:
                    response = client.models.generate_content(
                        model="gemini-3.5-flash-lite",
                        contents=payload,
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json",
                            response_schema=QuizSchema,
                            max_output_tokens=8192,
                        ),
                    )
                    if getattr(response, "parsed", None) is not None:
                        parsed = response.parsed.model_dump()
                    else:
                        parsed = json.loads(response.text)
                    break
                except (json.JSONDecodeError, ClientError, Exception) as e:
                    last_err = e

            if parsed is not None:
                merged["mcqs"].extend(parsed.get("mcqs", []))
                merged["short_answers"].extend(parsed.get("short_answers", []))
                merged["long_answers"].extend(parsed.get("long_answers", []))
                collected_names.append(item["name"])
            else:
                st.error(f"Error processing '{item['name']}': {last_err}")
                had_error = True
                break

        if not had_error and collected_names:
            progress_bar.progress(1.0, text="All files processed!")
            st.session_state.merged_quiz = merged
            st.session_state.file_names = collected_names
            st.session_state.q_type = q_type
            st.session_state.difficulty = difficulty
            go_to(3)

# ==========================================
# PAGE 3: UNIFIED QUIZ & COMPILED PDF EXPORT
# ==========================================
elif st.session_state.step == 3:
    data = st.session_state.merged_quiz
    file_names = st.session_state.file_names

    total_questions = (
        len(data.get("mcqs", []))
        + len(data.get("short_answers", []))
        + len(data.get("long_answers", []))
    )

    if total_questions == 0:
        st.warning("No questions found. Let's upload your study material first.")
        if st.button("Go to Step 1"):
            go_to(1)
        st.stop()

    st.subheader(f"Unified Practice Set ({total_questions} Questions)")
    st.caption(f"{st.session_state.q_type} • {st.session_state.difficulty} • {len(file_names)} source file(s)")

    reveal_all = st.toggle("Show all model answers & explanations immediately", value=False)

    # Top Quick-Download Button
    pdf_bytes = build_unified_pdf(data, file_names, st.session_state.q_type, st.session_state.difficulty)
    download_filename = (
        f"{file_names[0]}_QA_Notes.pdf"
        if len(file_names) == 1
        else f"StudyMate_{len(file_names)}_Files_Unified_QA.pdf"
    )
    st.download_button(
        label=f"Download Unified Q&A Sheet ({total_questions} Questions in 1 PDF)",
        data=pdf_bytes,
        file_name=download_filename,
        mime="application/pdf",
        type="primary",
        use_container_width=True,
    )

    st.divider()

    # 1. ALL MCQs TOGETHER
    if data.get("mcqs"):
        st.markdown(f"## Multiple Choice Questions ({len(data['mcqs'])})")
        score = 0
        answered = 0
        for i, q in enumerate(data["mcqs"]):
            with st.container(border=True):
                st.markdown(f"**Q{i+1}. {q['question']}**")
                choice = st.radio(
                    "Select your answer:",
                    q["options"],
                    key=f"mcq_unified_{i}",
                    index=None,
                    label_visibility="collapsed",
                )
                if choice:
                    answered += 1
                    if choice == q["answer"]:
                        st.success(f"Correct! {q['explanation']}")
                        score += 1
                    else:
                        st.error(f"Incorrect. Correct answer: **{q['answer']}** — {q['explanation']}")
                elif reveal_all:
                    st.info(f"Answer: **{q['answer']}** — {q['explanation']}")

        if answered > 0:
            st.metric(
                "Total MCQ Score",
                f"{score} / {len(data['mcqs'])}",
                f"{answered} of {len(data['mcqs'])} answered",
            )

    # 2. ALL SHORT ANSWERS TOGETHER
    if data.get("short_answers"):
        if data.get("mcqs"):
            st.divider()
        st.markdown(f"## Short Answer / Viva Questions ({len(data['short_answers'])})")
        for i, q in enumerate(data["short_answers"]):
            with st.container(border=True):
                st.markdown(f"**Q{i+1}. {q['question']}**")
                st.text_area(
                    "Draft your answer here to practice:",
                    key=f"sa_unified_{i}",
                    height=75,
                    placeholder="Type key points before checking the model answer...",
                )
                with st.expander("View Model Answer", expanded=reveal_all):
                    st.write(q["model_answer"])

    # 3. ALL LONG ANSWERS TOGETHER
    if data.get("long_answers"):
        if data.get("mcqs") or data.get("short_answers"):
            st.divider()
        st.markdown(f"## Long Answer Questions ({len(data['long_answers'])})")
        for i, q in enumerate(data["long_answers"]):
            with st.container(border=True):
                st.markdown(f"**Q{i+1}. {q['question']}**")
                with st.expander("View Structured Exam Answer", expanded=reveal_all):
                    st.markdown(q["model_answer"])

    st.divider()

    # Bottom PDF Download Button
    st.download_button(
        label=f"Download Complete Unified PDF ({total_questions} Questions)",
        data=pdf_bytes,
        file_name=download_filename,
        mime="application/pdf",
        type="primary",
        use_container_width=True,
        key="bottom_pdf_download",
    )

    col1, col2 = st.columns(2)
    with col1:
        if st.button("← Regenerate / Change Settings", use_container_width=True):
            go_to(2)
    with col2:
        if st.button("Start Over with New Files", use_container_width=True):
            st.session_state.merged_quiz = {"mcqs": [], "short_answers": [], "long_answers": []}
            st.session_state.file_names = []
            go_to(1)

st.divider()
st.caption(f"Created by **{CREATOR_NAME}** • Educational study tool powered by Streamlit & Gemini AI • 2026")
