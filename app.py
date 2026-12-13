import io
import json
import streamlit as st
from fpdf import FPDF
from google import genai
from google.genai import types
from google.genai.errors import ClientError
from PIL import Image
from pptx import Presentation

st.set_page_config(page_title="Ultimate Study Mate", layout="centered")

# Initialize Gemini Client safely
if "GEMINI_API_KEY" not in st.secrets:
    st.error("Missing GEMINI_API_KEY in Streamlit Secrets.")
    st.stop()

client = genai.Client(api_key=st.secrets["GEMINI_API_KEY"])

# Initialize Navigation & Session State
if "step" not in st.session_state:
    st.session_state.step = 1
if "source_type" not in st.session_state:
    st.session_state.source_type = None
if "quiz_data" not in st.session_state:
    st.session_state.quiz_data = None
if "q_type" not in st.session_state:
    st.session_state.q_type = None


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
    """Replace common Unicode punctuation with ASCII equivalents for standard PDF fonts."""
    replacements = {
        "\u2013": "-",
        "\u2014": "--",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2022": "*",
        "\u2026": "...",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    return text.encode("latin-1", "replace").decode("latin-1")


def build_qa_pdf(data: dict, q_type_label: str) -> bytes:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    # Title
    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 10, "Ultimate Study Mate - Q&A Sheet", ln=True)
    pdf.set_font("Helvetica", "I", 11)
    pdf.cell(0, 8, sanitize_pdf_text(f"Format: {q_type_label}"), ln=True)
    pdf.ln(4)

    # MCQs Section
    if data.get("mcqs"):
        pdf.set_font("Helvetica", "B", 13)
        pdf.cell(0, 9, "Multiple Choice Questions", ln=True)
        pdf.ln(2)
        for i, q in enumerate(data["mcqs"], start=1):
            pdf.set_font("Helvetica", "B", 11)
            pdf.multi_cell(0, 6, sanitize_pdf_text(f"Q{i}. {q['question']}"))
            pdf.set_font("Helvetica", "", 10)
            for opt in q["options"]:
                pdf.multi_cell(0, 6, sanitize_pdf_text(f"   {opt}"))
            pdf.set_font("Helvetica", "B", 10)
            pdf.multi_cell(0, 6, sanitize_pdf_text(f"Answer: {q['answer']}"))
            pdf.set_font("Helvetica", "I", 10)
            pdf.multi_cell(0, 6, sanitize_pdf_text(f"Explanation: {q['explanation']}"))
            pdf.ln(3)

    # Short Answers Section
    if data.get("short_answers"):
        pdf.set_font("Helvetica", "B", 13)
        pdf.cell(0, 9, "Short Answer / Viva Questions", ln=True)
        pdf.ln(2)
        for i, q in enumerate(data["short_answers"], start=1):
            pdf.set_font("Helvetica", "B", 11)
            pdf.multi_cell(0, 6, sanitize_pdf_text(f"Q{i}. {q['question']}"))
            pdf.set_font("Helvetica", "", 10)
            pdf.multi_cell(0, 6, sanitize_pdf_text(f"Model Answer: {q['model_answer']}"))
            pdf.ln(3)

    # Long Answers Section
    if data.get("long_answers"):
        pdf.set_font("Helvetica", "B", 13)
        pdf.cell(0, 9, "Long Answer Questions", ln=True)
        pdf.ln(2)
        for i, q in enumerate(data["long_answers"], start=1):
            pdf.set_font("Helvetica", "B", 11)
            pdf.multi_cell(0, 6, sanitize_pdf_text(f"Q{i}. {q['question']}"))
            pdf.set_font("Helvetica", "", 10)
            clean_ans = q["model_answer"].replace("**", "").replace("###", "").replace("##", "")
            pdf.multi_cell(0, 6, sanitize_pdf_text(clean_ans))
            pdf.ln(4)

    return bytes(pdf.output())


# ==========================================
# HEADER & PROGRESS BAR
# ==========================================
st.title("Ultimate Study Mate")
st.progress(st.session_state.step / 3, text=f"Step {st.session_state.step} of 3")

# ==========================================
# PAGE 1: SELECT FILE TYPE
# ==========================================
if st.session_state.step == 1:
    st.subheader("1. Choose Your Study Material Format")
    st.write("Select the type of file or page you want to generate questions from:")

    col1, col2, col3 = st.columns(3)
    with col1:
        if st.button("Picture / Photo", use_container_width=True, type="primary"):
            st.session_state.source_type = "Picture"
            go_to(2)
    with col2:
        if st.button("PPT Presentation", use_container_width=True, type="primary"):
            st.session_state.source_type = "PPT"
            go_to(2)
    with col3:
        if st.button("PDF Document", use_container_width=True, type="primary"):
            st.session_state.source_type = "PDF"
            go_to(2)

# ==========================================
# PAGE 2: UPLOAD CONTENT & CONFIGURE QUIZ
# ==========================================
elif st.session_state.step == 2:
    src = st.session_state.source_type
    st.subheader(f"2. Upload {src} & Choose Question Style")

    uploaded_content = None
    content_mode = None

    if src == "Picture":
        input_method = st.radio("Input Method:", ["Upload Image File", "Use Camera"], horizontal=True)
        if input_method == "Upload Image File":
            pic = st.file_uploader("Upload textbook page or handwritten notes", type=["jpg", "jpeg", "png"])
        else:
            pic = st.camera_input("Snap a clear photo of the page")

        if pic:
            uploaded_content = Image.open(pic)
            content_mode = "image"
            st.image(uploaded_content, caption="Preview", use_container_width=True)

    elif src == "PPT":
        ppt_file = st.file_uploader("Upload your lecture slides (.pptx)", type=["pptx"])
        if ppt_file:
            extracted = extract_pptx_text(ppt_file.read())
            if extracted.strip():
                uploaded_content = extracted
                content_mode = "text"
                with st.expander("Preview Extracted Slide Text"):
                    st.text(extracted[:1500] + ("..." if len(extracted) > 1500 else ""))
            else:
                st.warning("No readable text found in this PPTX. Try exporting it as a PDF instead.")

    elif src == "PDF":
        pdf_file = st.file_uploader("Upload notes, syllabus, or chapter PDF", type=["pdf"])
        if pdf_file:
            uploaded_content = pdf_file.read()
            content_mode = "pdf"
            st.success(f"Loaded: {pdf_file.name}")

    st.divider()

    q_type = st.selectbox(
        "What type of questions do you want?",
        [
            "MCQs (Multiple Choice)",
            "Short Answers (2-3 Marks / Viva)",
            "Long Answers (5-10 Marks Structured)",
            "Mixed Exam Set (MCQs + Short + Long)",
        ],
    )
    num_q = st.slider("Number of questions", min_value=3, max_value=15, value=5)

    col_back, col_next = st.columns([1, 2])
    with col_back:
        if st.button("← Back", use_container_width=True):
            go_to(1)

    with col_next:
        generate_clicked = st.button(
            "Generate Questions →",
            type="primary",
            use_container_width=True,
            disabled=(uploaded_content is None),
        )

    if generate_clicked and uploaded_content is not None:
        with st.spinner("Analyzing material and building your test..."):
            prompt = f"""
            You are an expert academic tutor. Strictly based on the provided study material,
            generate {num_q} questions of type: "{q_type}".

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
                  "model_answer": "Detailed structured answer with headings/bullet points suitable for a 5-to-10 mark university exam"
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
                go_to(3)
            except ClientError as e:
                st.error(f"Gemini API Error ({e.code}): {e.message}")
            except Exception as e:
                st.error(f"Unexpected Error: {e}")

# ==========================================
# PAGE 3: FINAL QUIZ & PDF EXPORT
# ==========================================
elif st.session_state.step == 3:
    st.subheader(f"3. Practice Test ({st.session_state.q_type})")
    data = st.session_state.quiz_data

    if not data:
        st.warning("No questions generated yet.")
        if st.button("Start Over"):
            go_to(1)
        st.stop()

    if data.get("mcqs"):
        st.markdown("### Multiple Choice Questions")
        score = 0
        answered = 0
        for i, q in enumerate(data["mcqs"]):
            st.markdown(f"**Q{i+1}. {q['question']}**")
            choice = st.radio("Choose an option:", q["options"], key=f"mcq_res_{i}", index=None)
            if choice:
                answered += 1
                if choice == q["answer"]:
                    st.success(f"Correct! {q['explanation']}")
                    score += 1
                else:
                    st.error(f"Incorrect. Correct: {q['answer']} — {q['explanation']}")
        if answered == len(data["mcqs"]) and answered > 0:
            st.info(f"**Final MCQ Score: {score} / {len(data['mcqs'])}**")

    if data.get("short_answers"):
        st.markdown("### Short Answer / Viva Questions")
        for i, q in enumerate(data["short_answers"]):
            st.markdown(f"**Q{i+1}. {q['question']}**")
            st.text_area("Your practice attempt (optional):", key=f"sa_input_{i}", height=70)
            with st.expander("View Model Answer"):
                st.write(q["model_answer"])

    if data.get("long_answers"):
        st.markdown("### Long Answer Questions")
        for i, q in enumerate(data["long_answers"]):
            st.markdown(f"**Q{i+1}. {q['question']}**")
            with st.expander("View Structured Exam Answer"):
                st.markdown(q["model_answer"])

    st.divider()

    # PDF Download Section
    pdf_bytes = build_qa_pdf(data, st.session_state.q_type)
    st.download_button(
        label="Download All Q&A as PDF",
        data=pdf_bytes,
        file_name="StudyMate_QA_Notes.pdf",
        mime="application/pdf",
        type="primary",
        use_container_width=True,
    )

    col1, col2 = st.columns(2)
    with col1:
        if st.button("← Change Question Type", use_container_width=True):
            go_to(2)
    with col2:
        if st.button("Upload New Material", use_container_width=True):
            st.session_state.quiz_data = None
            go_to(1)

st.caption("Educational study tool • Built with Streamlit & Gemini AI • 2026")
