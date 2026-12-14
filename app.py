import json
import os
import re
from typing import Dict, List

import streamlit as st
from fpdf import FPDF
from google import genai
from google.genai import types
from PIL import Image
from pypdf import PdfReader
from pptx import Presentation

# ---------------------------------------------------------
# 1. PAGE CONFIG & APP STATE
# ---------------------------------------------------------
st.set_page_config(
    page_title="Ultimate Study Mate | by Abhinav Singh",
    page_icon="📚",
    layout="centered",
)

# Custom CSS to make buttons tall, bold, and mobile-app friendly
st.markdown(
    """
    <style>
    div.stButton > button {
        min-height: 3.6rem;
        font-size: 1.05rem;
        font-weight: 600;
        border-radius: 12px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# Page flow:
# 1 = Welcome Screen (2 big choices)
# 2 = Upload Material / Try Sample
# 3 = Customize Question Format & Count
# 4 = Interactive Practice & Unified PDF Export
if "page" not in st.session_state:
    st.session_state.page = 1

if "materials" not in st.session_state:
    st.session_state.materials = {}

if "generated_qa" not in st.session_state:
    st.session_state.generated_qa = {}

if "show_answers" not in st.session_state:
    st.session_state.show_answers = {}

SAMPLE_HAP_TEXT = """
Homeostasis is the maintenance of relatively stable conditions in the body's internal environment.
It is regulated primarily by the nervous system (via nerve impulses) and the endocrine system (via hormones).
A feedback system has three basic components:
1. Receptor: A body structure that monitors changes in a controlled condition and sends input to a control center (afferent pathway).
2. Control Center: Sets the narrow range of values within which a controlled condition should be maintained, evaluates the input it receives, and generates output commands when needed (e.g., brain).
3. Effector: A body structure that receives output from the control center and produces a response or effect that changes the controlled condition (efferent pathway).

Negative Feedback System: Reverses a change in a controlled condition. Examples include regulation of blood pressure (baroreceptor reflex) and body temperature.
Positive Feedback System: Strengthens or reinforces a change in one of the body's controlled conditions until an external event interrupts the cycle. Examples include uterine contractions during childbirth (oxytocin release) and blood clotting.
"""


# ---------------------------------------------------------
# 2. HELPER FUNCTIONS
# ---------------------------------------------------------
def get_gemini_client() -> genai.Client:
    api_key = st.secrets.get("GEMINI_API_KEY") or os.environ.get("GEMINI_API_KEY")
    if not api_key:
        st.error(
            "⚠️ `GEMINI_API_KEY` not found. Add it in Streamlit Cloud → App Settings → Secrets."
        )
        st.stop()
    return genai.Client(api_key=api_key)


def extract_pdf_text(uploaded_file) -> str:
    reader = PdfReader(uploaded_file)
    pages_text = []
    for idx, page in enumerate(reader.pages, start=1):
        txt = page.extract_text() or ""
        if txt.strip():
            pages_text.append(f"[Page {idx}]\n{txt.strip()}")
    return "\n\n".join(pages_text)


def extract_pptx_text(uploaded_file) -> str:
    prs = Presentation(uploaded_file)
    slides_text = []
    for idx, slide in enumerate(prs.slides, start=1):
        chunks = []
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text.strip():
                chunks.append(shape.text.strip())
        if chunks:
            slides_text.append(f"[Slide {idx}]\n" + "\n".join(chunks))
    return "\n\n".join(slides_text)


def generate_questions_for_item(
    client: genai.Client,
    source_name: str,
    item_data: dict,
    q_type: str,
    num_questions: int,
) -> List[dict]:
    prompt = f"""
You are an expert Pharmacy & University Exam Tutor for First-Year B.Pharm (NEP 2020 syllabus).
Generate exactly {num_questions} high-yield exam questions strictly from the provided study material ({source_name}).

Question Format Requested: {q_type}

Rules:
- Return ONLY valid JSON (a JSON array of objects). No markdown fences, no commentary.
- Each object MUST have these exact keys:
  - "question": string (include options A, B, C, D inside the question text if MCQ)
  - "answer": string (clear, exam-ready answer; structured bullet points for 5-10 mark answers)
  - "marks": string (e.g., "1 Mark (MCQ)", "2-3 Marks (Viva/Short)", or "5-10 Marks (Long)")
"""

    if item_data["type"] == "text":
        contents = [prompt, f"STUDY MATERIAL:\n{item_data['content'][:28000]}"]
    else:
        contents = [prompt, item_data["content"]]

    # Primary Gemini 3.5 model with automatic fallback for uninterrupted uptime
    for model_id in ["gemini-3.5-flash", "gemini-2.5-flash"]:
        try:
            response = client.models.generate_content(
                model=model_id,
                contents=contents,
                config=types.GenerateContentConfig(
                    temperature=0.3,
                    response_mime_type="application/json",
                ),
            )
            raw = response.text.strip()
            raw = re.sub(r"^```json\s*|\s*```$", "", raw, flags=re.MULTILINE).strip()
            parsed = json.loads(raw)
            if isinstance(parsed, list):
                return parsed
        except Exception as last_err:
            err_saved = last_err
            continue

    raise err_saved


def clean_latin1(text: str) -> str:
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
    for bad, good in replacements.items():
        text = text.replace(bad, good)
    return text.encode("latin-1", "replace").decode("latin-1")


def build_revision_pdf(generated_qa: Dict[str, List[dict]]) -> bytes:
    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 10, "Ultimate Study Mate - Exam Revision Sheet", ln=True, align="C")
    pdf.set_font("Helvetica", "I", 9)
    pdf.cell(
        0,
        6,
        "Generated for educational revision | Verify critical concepts with prescribed textbooks",
        ln=True,
        align="C",
    )
    pdf.ln(6)

    for source_name, questions in generated_qa.items():
        pdf.set_font("Helvetica", "B", 13)
        pdf.set_fill_color(235, 242, 250)
        pdf.cell(0, 9, clean_latin1(f"Source: {source_name}"), ln=True, fill=True)
        pdf.ln(3)

        for idx, qa in enumerate(questions, start=1):
            q_text = clean_latin1(f"Q{idx} [{qa.get('marks', '')}]: {qa.get('question', '')}")
            a_text = clean_latin1(f"Ans: {qa.get('answer', '')}")

            pdf.set_font("Helvetica", "B", 10)
            pdf.multi_cell(0, 6, q_text)
            pdf.set_font("Helvetica", "", 10)
            pdf.multi_cell(0, 6, a_text)
            pdf.ln(3)

    return bytes(pdf.output())


# ---------------------------------------------------------
# PAGE 1: CLEAN APP WELCOME SCREEN (ONLY 2 BIG CHOICES)
# ---------------------------------------------------------
if st.session_state.page == 1:
    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown(
        "<h1 style='text-align: center;'>📚 Welcome to Ultimate Study Mate</h1>",
        unsafe_allow_html=True,
    )
    st.markdown(
        "<p style='text-align: center; color: gray; font-size: 1.05rem;'>"
        "Your NEP 2020 B.Pharm Exam Prep Companion — Turn notes into Q&As in seconds."
        "</p>",
        unsafe_allow_html=True,
    )
    st.markdown("<br>", unsafe_allow_html=True)

    col1, col2 = st.columns(2, gap="medium")

    with col1:
        with st.container(border=True):
            st.markdown("### ✍️ Make Your Own Notes")
            st.caption("Upload your lecture PPTs, PDFs, or textbook photos to generate custom exam Q&As.")
            st.markdown("<br>", unsafe_allow_html=True)
            if st.button(
                "✍️ Make Your Own Notes →",
                type="primary",
                use_container_width=True,
            ):
                st.toast("✍️ Opening your study workspace...", icon="🚀")
                st.session_state.page = 2
                st.rerun()

    with col2:
        with st.container(border=True):
            st.markdown("### 📚 Study from Pre-Tailored Notes")
            st.caption("NEP 2020 B.Pharm subject question banks are currently under process.")
            st.markdown("<br>", unsafe_allow_html=True)
            st.button(
                "🚧 Pre-Tailored Notes (Coming Soon)",
                disabled=True,
                use_container_width=True,
            )


# ---------------------------------------------------------
# PAGE 2: UPLOAD YOUR MATERIAL OR TRY SAMPLE
# ---------------------------------------------------------
elif st.session_state.page == 2:
    if st.button("← Home"):
        st.session_state.page = 1
        st.rerun()

    st.markdown("## 📤 Upload Your Study Material")
    st.caption("Select your file format below (up to **5 files**). Next step opens automatically!")

    with st.container(border=True):
        file_mode = st.radio(
            "Select file type:",
            ["📄 PDF Notes", "📊 Lecture PPTs", "📸 Textbook Photos"],
            horizontal=True,
            label_visibility="collapsed",
        )

        uploaded_files = None
        if file_mode == "📄 PDF Notes":
            uploaded_files = st.file_uploader(
                "Drop chapter PDFs here (max 5)",
                type=["pdf"],
                accept_multiple_files=True,
                key="pdf_uploader",
            )
        elif file_mode == "📊 Lecture PPTs":
            uploaded_files = st.file_uploader(
                "Drop .pptx lecture decks here (max 5)",
                type=["pptx"],
                accept_multiple_files=True,
                key="ppt_uploader",
            )
        else:
            uploaded_files = st.file_uploader(
                "Drop textbook pages or handwritten notes (max 5)",
                type=["png", "jpg", "jpeg"],
                accept_multiple_files=True,
                key="img_uploader",
            )

        if uploaded_files:
            if len(uploaded_files) > 5:
                st.toast("⚠️ Max 5 files allowed. Reading first 5...", icon="⚠️")
                uploaded_files = uploaded_files[:5]

            with st.status("Reading your uploaded files...", expanded=True) as status:
                new_materials = {}
                for f in uploaded_files:
                    st.write(f"📄 Reading **{f.name}**...")
                    if f.name.lower().endswith(".pdf"):
                        text = extract_pdf_text(f)
                        if text.strip():
                            new_materials[f.name] = {"type": "text", "content": text}
                        else:
                            st.warning(
                                f"`{f.name}` has no selectable text — upload photos of the pages instead."
                            )
                    elif f.name.lower().endswith(".pptx"):
                        text = extract_pptx_text(f)
                        if text.strip():
                            new_materials[f.name] = {"type": "text", "content": text}
                    else:
                        img = Image.open(f).convert("RGB")
                        new_materials[f.name] = {"type": "image", "content": img}

                if new_materials:
                    st.session_state.materials = new_materials
                    st.session_state.generated_qa = {}
                    st.session_state.page = 3
                    status.update(label="✅ Ready! Moving to question setup...", state="complete")
                    st.toast(f"✅ Loaded {len(new_materials)} file(s)!", icon="🎉")
                    st.rerun()
                else:
                    status.update(label="⚠️ No readable content found.", state="error")

    st.markdown("<br>", unsafe_allow_html=True)
    with st.container(border=True):
        st.caption("Don't have a file handy right now? Test the app in one tap:")
        if st.button("⚡ Try Sample HAP Topic (Instant Demo)", use_container_width=True):
            st.toast("⚡ Generating 5 sample Homeostasis MCQs...", icon="⚡")
            st.session_state.materials = {
                "Sample_HAP_Homeostasis.txt": {
                    "type": "text",
                    "content": SAMPLE_HAP_TEXT,
                }
            }
            client = get_gemini_client()
            with st.status("Generating 5 sample Homeostasis MCQs...", expanded=True) as status:
                try:
                    qa_list = generate_questions_for_item(
                        client=client,
                        source_name="Sample_HAP_Homeostasis.txt",
                        item_data=st.session_state.materials["Sample_HAP_Homeostasis.txt"],
                        q_type="MCQs (1 Mark with Options A/B/C/D)",
                        num_questions=5,
                    )
                    st.session_state.generated_qa = {"Sample_HAP_Homeostasis.txt": qa_list}
                    st.session_state.show_answers = {}
                    st.session_state.page = 4
                    status.update(label="✅ Sample quiz ready!", state="complete")
                    st.toast("✅ Sample quiz ready!", icon="🎉")
                    st.rerun()
                except Exception as exc:
                    status.update(label="❌ Generation failed", state="error")
                    st.error(f"Could not generate sample questions: {exc}")


# ---------------------------------------------------------
# PAGE 3: CUSTOMIZE EXAM QUESTIONS
# ---------------------------------------------------------
elif st.session_state.page == 3:
    if st.button("← Change Files"):
        st.session_state.page = 2
        st.rerun()

    st.markdown("## ⚙️ Customize Your Q&As")
    st.success(f"📂 **Loaded:** {', '.join(st.session_state.materials.keys())}")

    with st.container(border=True):
        q_type = st.selectbox(
            "Exam Question Format",
            [
                "MCQs (1 Mark with Options A/B/C/D)",
                "Short / Viva Questions (2–3 Marks)",
                "Long Structured Answers (5–10 Marks)",
                "Mixed Exam Set (MCQs + Short + Long)",
            ],
        )
        num_questions = st.slider(
            "Number of questions per file",
            min_value=3,
            max_value=20,
            value=5,
        )

        st.markdown("<br>", unsafe_allow_html=True)
        if st.button("🚀 Generate Exam Q&As", type="primary", use_container_width=True):
            st.toast("🚀 Generating your exam Q&As...", icon="🤖")
            client = get_gemini_client()
            results = {}
            items = list(st.session_state.materials.items())

            with st.status("Generating exam questions — please wait (~10–20s)...", expanded=True) as status:
                for idx, (name, item_data) in enumerate(items, start=1):
                    st.write(f"🧠 Analyzing **{name}** ({idx}/{len(items)})...")
                    try:
                        qa_list = generate_questions_for_item(
                            client=client,
                            source_name=name,
                            item_data=item_data,
                            q_type=q_type,
                            num_questions=num_questions,
                        )
                        results[name] = qa_list
                    except Exception as exc:
                        st.error(f"Error generating questions for `{name}`: {exc}")

                if results:
                    st.session_state.generated_qa = results
                    st.session_state.show_answers = {}
                    st.session_state.page = 4
                    status.update(label="✅ Done! Opening your Q&As...", state="complete")
                    st.toast("✅ Questions ready!", icon="🎉")
                    st.rerun()
                else:
                    status.update(label="⚠️ Could not generate questions.", state="error")


# ---------------------------------------------------------
# PAGE 4: PRACTICE & DOWNLOAD REVISION PDF
# ---------------------------------------------------------
elif st.session_state.page == 4:
    nav1, nav2 = st.columns(2)
    with nav1:
        if st.button("← New Files", use_container_width=True):
            st.session_state.page = 2
            st.rerun()
    with nav2:
        if st.button("⚙️ Change Format", use_container_width=True):
            st.session_state.page = 3
            st.rerun()

    st.markdown("## 📝 Practice & Export PDF")
    pdf_bytes = build_revision_pdf(st.session_state.generated_qa)
    if st.download_button(
        label="📥 Download Unified Revision PDF",
        data=pdf_bytes,
        file_name="Ultimate_Study_Mate_Revision.pdf",
        mime="application/pdf",
        type="primary",
        use_container_width=True,
    ):
        st.toast("📥 Downloading your Revision PDF!", icon="📄")

    b1, b2 = st.columns(2)
    with b1:
        if st.button("👁️ Reveal All", use_container_width=True):
            for src, q_list in st.session_state.generated_qa.items():
                for i in range(len(q_list)):
                    st.session_state.show_answers[f"{src}_{i}"] = True
            st.rerun()
    with b2:
        if st.button("🙈 Hide All", use_container_width=True):
            st.session_state.show_answers = {}
            st.rerun()

    for src, q_list in st.session_state.generated_qa.items():
        st.markdown(f"#### 📂 {src}")
        for i, qa in enumerate(q_list):
            key = f"{src}_{i}"
            with st.container(border=True):
                st.markdown(f"**Q{i + 1}.** *({qa.get('marks', 'Exam Q')})*  \n{qa.get('question', '')}")
                is_shown = st.session_state.show_answers.get(key, False)
                btn_label = "Hide Answer" if is_shown else "Show Answer"
                if st.button(btn_label, key=f"btn_{key}"):
                    st.session_state.show_answers[key] = not is_shown
                    st.rerun()
                if st.session_state.show_answers.get(key, False):
                    st.success(f"**Answer:**  \n{qa.get('answer', '')}")


# ---------------------------------------------------------
# FOOTER & EDUCATIONAL DISCLAIMER
# ---------------------------------------------------------
st.markdown("---")
st.caption(
    "⚠️ **Educational Use Only:** AI-generated Q&As are meant to assist exam revision—always cross-check critical concepts with prescribed textbooks and faculty notes.  \n"
    "Built by **Abhinav Singh** (FY B.Pharm, NEP 2020 Batch) using Python, Streamlit & AI-assisted coding tools."
)
