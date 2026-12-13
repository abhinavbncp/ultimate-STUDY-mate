import io
import json
import streamlit as st
from fpdf import FPDF
from google import genai
from google.genai import types
from google.genai.errors import ClientError
from PIL import Image
from pptx import Presentation

# ==========================================
# PAGE CONFIG & CREATOR METADATA
# ==========================================
CREATOR_NAME = "Abhinav Singh"
APP_TITLE = "Ultimate Study Mate"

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
    "source_name": "Study_Notes",
    "quiz_data": None,
    "q_type": None,
    "difficulty": "Standard Exam Level",
}
for key, val in defaults.items():
    if key not in st.session_state:
        st.session_state[key] = val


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


def build_qa_pdf(data: dict, q_type_label: str, difficulty_label: str, topic_name: str) -> bytes:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    # Header Banner
    write_block(pdf, f"{APP_TITLE} - Revision Q&A Sheet", font_style="B", font_size=16, line_height=9)
    write_block(
        pdf,
        f"Created using {APP_TITLE} by {CREATOR_NAME} | Source: {topic_name}",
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
    pdf.ln(4)

    # MCQs Section
    if data.get("mcqs"):
        write_block(pdf, "1. Multiple Choice Questions", font_style="B", font_size=13, line_height=8)
        pdf.ln(2)
        for i, q in enumerate(data["mcqs"], start=1):
            write_block(pdf, f"Q{i}. {q['question']}", font_style="B", font_size=11)
            for opt in q["options"]:
                write_block(pdf, f"   {opt}", font_style="", font_size=10)
            write_block(pdf, f"Correct Answer: {q['answer']}", font_style="B", font_size=10)
            write_block(pdf, f"Explanation: {q['explanation']}", font_style="I", font_size=10)
            pdf.ln(3)

    # Short Answers Section
    if data.get("short_answers"):
        write_block(pdf, "Short Answer / Viva Questions", font_style="B", font_size=13, line_height=8)
        pdf.ln(2)
        for i, q in enumerate(data["short_answers"], start=1):
            write_block(pdf, f"Q{i}. {q['question']}", font_style="B", font_size=11)
            write_block(pdf, f"Model Answer: {q['model_answer']}", font_style="", font_size=10)
            pdf.ln(3)

    # Long Answers Section
    if data.get("long_answers"):
        write_block(pdf, "Long Answer Questions", font_style="B", font_size=13, line_height=8)
        pdf.ln(2)
        for i, q in enumerate(data["long_answers"], start=1):
            write_block(pdf, f"Q{i}. {q['question']}", font_style="B", font_size=11)
            clean_ans = q["model_answer"].replace("**", "").replace("###", "").replace("##", "")
            write_block(pdf, clean_ans, font_style="", font_size=10)
            pdf.ln(4)

    return bytes(pdf.output())


# ==========================================
# TOP HEADER & STEP INDICATOR
# ==========================================
st.title(APP_TITLE)
st.caption(f"Turn your slides, PDFs, and textbook pages into instant exam practice • Created by **{CREATOR_NAME}**")

step_labels = {
    1: "Step 1 of 3: Choose Material Format",
    2: "Step 2 of 3: Upload & Customize Questions",
    3: "Step 3 of 3: Practice & Download PDF",
}
st.progress(st.session_state.step / 3, text=step_labels[st.session_state.step])
st.divider()

# ==========================================
# PAGE 1: SELECT FILE TYPE
# ==========================================
if st.session_state.step == 1:
    st.subheader("What are you studying from today?")
    st.write("Pick your study material format below to get started:")

    col1, col2, col3 = st.columns(3)
    with col1:
        with st.container(border=True):
            st.markdown("#### Picture / Page")
            st.caption("Snap a textbook page, diagram, or handwritten notes.")
            if st.button("Select Picture", use_container_width=True, type="primary"):
                st.session_state.source_type = "Picture"
                go_to(2)

    with col2:
        with st.container(border=True):
            st.markdown("#### Lecture PPT")
            st.caption("Upload `.pptx` slides to extract key exam questions.")
            if st.button("Select PPT", use_container_width=True, type="primary"):
                st.session_state.source_type = "PPT"
                go_to(2)

    with col3:
        with st.container(border=True):
            st.markdown("#### PDF Notes")
            st.caption("Upload chapter PDFs, handouts, or reference guides.")
            if st.button("Select PDF", use_container_width=True, type="primary"):
                st.session_state.source_type = "PDF"
                go_to(2)

# ==========================================
# PAGE 2: UPLOAD CONTENT & CONFIGURE QUIZ
# ==========================================
elif st.session_state.step == 2:
    src = st.session_state.source_type
    st.subheader(f"Upload your {src}")

    uploaded_content = None
    content_mode = None
    clean_name = "Study_Notes"

    if src == "Picture":
        input_method = st.radio(
            "How would you like to add the image?",
            ["Upload Image File", "Take Live Photo"],
            horizontal=True,
        )
        if input_method == "Upload Image File":
            pic = st.file_uploader("Choose a JPG or PNG image", type=["jpg", "jpeg", "png"])
        else:
            pic = st.camera_input("Hold the page steady and snap a clear photo")

        if pic:
            uploaded_content = Image.open(pic)
            content_mode = "image"
            clean_name = pic.name.rsplit(".", 1)[0] if hasattr(pic, "name") else "Captured_Page"
            st.image(uploaded_content, caption="Uploaded Page Preview", use_container_width=True)

    elif src == "PPT":
        ppt_file = st.file_uploader("Upload your PowerPoint file (.pptx)", type=["pptx"])
        if ppt_file:
            extracted = extract_pptx_text(ppt_file.read())
            if extracted.strip():
                uploaded_content = extracted
                content_mode = "text"
                clean_name = ppt_file.name.rsplit(".", 1)[0]
                st.success(f"Loaded **{ppt_file.name}** successfully.")
                with st.expander("Preview Extracted Slide Text"):
                    st.text(extracted[:1500] + ("..." if len(extracted) > 1500 else ""))
            else:
                st.warning("No readable text found in this PPTX. If slides are scanned images, save as PDF and upload as PDF.")

    elif src == "PDF":
        pdf_file = st.file_uploader("Upload your PDF file (.pdf)", type=["pdf"])
        if pdf_file:
            uploaded_content = pdf_file.read()
            content_mode = "pdf"
            clean_name = pdf_file.name.rsplit(".", 1)[0]
            st.success(f"Loaded **{pdf_file.name}** successfully.")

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

    num_q = st.slider("Number of questions to generate", min_value=3, max_value=15, value=6)

    st.write("")
    col_back, col_next = st.columns([1, 2])
    with col_back:
        if st.button("← Change Format", use_container_width=True):
            go_to(1)

    with col_next:
        generate_clicked = st.button(
            "Generate Practice Questions →",
            type="primary",
            use_container_width=True,
            disabled=(uploaded_content is None),
        )

    if generate_clicked and uploaded_content is not None:
        with st.spinner("Reading your material and crafting exam-style questions..."):
            prompt = f"""
            You are an expert university tutor. Strictly based on the provided study material,
            generate {num_q} questions of type: "{q_type}" at "{difficulty}" difficulty.

            Return ONLY valid JSON matching this exact schema (leave unused lists empty `[]`):
            {{
              "mcqs": [
                {{
                  "question": "...",
                  "options": ["A) ...", "B) ...", "C) ...", "D) ..."],
                  "answer": "A) ...",
                  "explanation": "..."
                }}
              ],
              "short_answers": [
                {{
                  "question": "...",
                  "model_answer": "Concise 3-4 line key-point answer"
                }}
              ],
              "long_answers": [
                {{
                  "question": "...",
                  "model_answer": "Detailed structured answer with headings and bullet points suitable for a 5-to-10 mark exam"
                }}
              ]
            }}
            """

            if content_mode == "image":
                payload = [uploaded_content, prompt]
            elif content_mode == "pdf":
                payload = [
                    types.Part.from_bytes(data=uploaded_content, mime_type="application/pdf"),
                    prompt,
                ]
            else:
                payload = [f"Study Material:\n{uploaded_content}\n\n{prompt}"]

            try:
                response = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=payload,
                    config=types.GenerateContentConfig(response_mime_type="application/json"),
                )
                st.session_state.quiz_data = json.loads(response.text)
                st.session_state.q_type = q_type
                st.session_state.difficulty = difficulty
                st.session_state.source_name = clean_name
                go_to(3)
            except ClientError as e:
                st.error(f"AI Service Error ({e.code}): {e.message}")
            except Exception as e:
                st.error(f"Something went wrong while generating questions: {e}")

# ==========================================
# PAGE 3: FINAL QUIZ & PDF EXPORT
# ==========================================
elif st.session_state.step == 3:
    data = st.session_state.quiz_data

    if not data:
        st.warning("No questions found. Let's upload your study material first.")
        if st.button("Go to Step 1"):
            go_to(1)
        st.stop()

    st.subheader(f"Practice Test: {st.session_state.source_name}")
    st.caption(f"{st.session_state.q_type} • {st.session_state.difficulty}")

    reveal_all = st.toggle("Show all model answers & explanations immediately", value=False)

    # Render MCQs
    if data.get("mcqs"):
        st.markdown("### Multiple Choice Questions")
        score = 0
        answered = 0
        for i, q in enumerate(data["mcqs"]):
            with st.container(border=True):
                st.markdown(f"**Q{i+1}. {q['question']}**")
                choice = st.radio(
                    "Select your answer:",
                    q["options"],
                    key=f"mcq_res_{i}",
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
            st.metric("Current MCQ Score", f"{score} / {len(data['mcqs'])}", f"{answered} of {len(data['mcqs'])} answered")

    # Render Short Answers
    if data.get("short_answers"):
        st.markdown("### Short Answer / Viva Questions")
        for i, q in enumerate(data["short_answers"]):
            with st.container(border=True):
                st.markdown(f"**Q{i+1}. {q['question']}**")
                st.text_area(
                    "Draft your answer here to practice:",
                    key=f"sa_input_{i}",
                    height=75,
                    placeholder="Type key points before checking the model answer...",
                )
                with st.expander("View Model Answer", expanded=reveal_all):
                    st.write(q["model_answer"])

    # Render Long Answers
    if data.get("long_answers"):
        st.markdown("### Long Answer Questions")
        for i, q in enumerate(data["long_answers"]):
            with st.container(border=True):
                st.markdown(f"**Q{i+1}. {q['question']}**")
                with st.expander("View Structured Exam Answer", expanded=reveal_all):
                    st.markdown(q["model_answer"])

    st.divider()

    # PDF Download Section
    pdf_bytes = build_qa_pdf(
        data,
        st.session_state.q_type,
        st.session_state.difficulty,
        st.session_state.source_name,
    )
    st.download_button(
        label="Download Complete Q&A Sheet (PDF)",
        data=pdf_bytes,
        file_name=f"{st.session_state.source_name}_QA_Notes.pdf",
        mime="application/pdf",
        type="primary",
        use_container_width=True,
    )

    col1, col2 = st.columns(2)
    with col1:
        if st.button("← Regenerate / Change Settings", use_container_width=True):
            go_to(2)
    with col2:
        if st.button("Start Over with New File", use_container_width=True):
            st.session_state.quiz_data = None
            go_to(1)

st.divider()
st.caption(f"Created by **{CREATOR_NAME}** • Educational study tool powered by Streamlit & Gemini AI • 2026")
