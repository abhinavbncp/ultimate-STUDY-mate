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
# 1. PAGE CONFIG & SESSION STATE
# ---------------------------------------------------------
st.set_page_config(
    page_title="Ultimate Study Mate | by Abhinav Singh",
    page_icon="📚",
    layout="wide",
)

if "step" not in st.session_state:
    st.session_state.step = 1  # 1 = Load, 2 = Customize, 3 = Practice & Export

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

    response = client.models.generate_content(
        model="gemini-2.5-flash",
        contents=contents,
        config=types.GenerateContentConfig(
            temperature=0.3,
            response_mime_type="application/json",
        ),
    )

    raw = response.text.strip()
    raw = re.sub(r"^```json\s*|\s*```$", "", raw, flags=re.MULTILINE).strip()
    parsed = json.loads(raw)
    return parsed if isinstance(parsed, list) else []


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
# 3. HEADER & LIVE STEP INDICATOR BAR
# ---------------------------------------------------------
st.markdown("## 📚 Ultimate Study Mate")
st.caption(
    "Convert lecture slides, PDFs, or textbook pages into structured exam Q&As in seconds — built for NEP 2020 B.Pharm exam prep."
)

# Visual Step Tracker so users always see where they are
s1, s2, s3 = st.columns(3)
with s1:
    if st.session_state.step == 1:
        st.info("**1️⃣ Step 1: Load Notes** *(Active)*")
    else:
        st.success("✅ **1️⃣ Notes Loaded**")
with s2:
    if st.session_state.step == 2:
        st.info("**2️⃣ Step 2: Customize Q&As** *(Active)*")
    elif st.session_state.step > 2:
        st.success("✅ **2️⃣ Q&As Generated**")
    else:
        st.markdown("⬜ **2️⃣ Step 2: Customize Q&As**")
with s3:
    if st.session_state.step == 3:
        st.info("**3️⃣ Step 3: Practice & PDF** *(Active)*")
    else:
        st.markdown("⬜ **3️⃣ Step 3: Practice & PDF**")

st.divider()


# ---------------------------------------------------------
# 4. STEP 1 VIEW: UPLOAD OR 1-CLICK SAMPLE DEMO
# ---------------------------------------------------------
if st.session_state.step == 1:
    left_col, right_col = st.columns([1.45, 1], gap="medium")

    with left_col:
        with st.container(border=True):
            st.markdown("### 📤 Upload Your Study Material")
            st.caption("Upload up to **5 files** at once — the next step opens automatically once loaded.")

            file_mode = st.radio(
                "Select input type:",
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
                    st.toast("⚠️ Only the first 5 files will be processed.", icon="⚠️")
                    uploaded_files = uploaded_files[:5]

                with st.status("Reading your uploaded files...", expanded=True) as status:
                    new_materials = {}
                    for f in uploaded_files:
                        st.write(f"📄 Processing **{f.name}**...")
                        if f.name.lower().endswith(".pdf"):
                            text = extract_pdf_text(f)
                            if text.strip():
                                new_materials[f.name] = {"type": "text", "content": text}
                            else:
                                st.warning(
                                    f"`{f.name}` appears to be scanned images with no selectable text — upload photos of the pages instead."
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
                        st.session_state.step = 2
                        status.update(label="✅ Files ready! Moving to Step 2...", state="complete")
                        st.toast(f"✅ Loaded {len(new_materials)} file(s)! Moving to Step 2...", icon="🚀")
                        st.rerun()
                    else:
                        status.update(label="⚠️ No readable text found in uploaded files.", state="error")

            st.divider()
            demo_c1, demo_c2 = st.columns([1.2, 1], vertical_alignment="center")
            with demo_c1:
                st.caption("No file handy right now? See how it works in 1 tap:")
            with demo_c2:
                if st.button("⚡ Try Sample HAP Topic", key="sample_hap_btn", use_container_width=True):
                    st.toast("⚡ Sample HAP topic selected! Generating 5 MCQs...", icon="⚡")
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
                            st.session_state.step = 3
                            status.update(label="✅ Sample quiz ready!", state="complete")
                            st.toast("✅ 5 sample MCQs generated!", icon="🎉")
                            st.rerun()
                        except Exception as exc:
                            status.update(label="❌ Generation failed", state="error")
                            st.error(f"Could not generate sample questions: {exc}")

    with right_col:
        with st.container(border=True):
            st.markdown("### 🚧 Ready-Made NEP 2020 Notes")
            st.warning("**Under Process** — Pre-uploaded subject question banks are currently being compiled.")
            st.caption("Upcoming B.Pharm Sem 1 Libraries:")

            if st.button("🫀 Human Anatomy & Physiology (Soon)", use_container_width=True):
                st.toast("🚧 HAP ready-made notes are under process — upload your own slides on the left!", icon="🚧")
            if st.button("💊 Pharmaceutics-I (Soon)", use_container_width=True):
                st.toast("🚧 Pharmaceutics-I notes are under process — upload your own slides on the left!", icon="🚧")
            if st.button("🧪 Pharmaceutical Analysis (Soon)", use_container_width=True):
                st.toast("🚧 Analysis notes are under process — upload your own slides on the left!", icon="🚧")
            st.caption("👈 Tap **Try Sample HAP Topic** on the left for an instant live demo!")


# ---------------------------------------------------------
# 5. STEP 2 VIEW: CUSTOMIZE & GENERATE EXAM QUESTIONS
# ---------------------------------------------------------
elif st.session_state.step == 2:
    if st.button("← Back to Change Files"):
        st.toast("↩️ Returned to Step 1", icon="📂")
        st.session_state.step = 1
        st.rerun()

    with st.container(border=True):
        st.markdown("### ⚙️ Step 2: Customize Your Exam Questions")
        st.success(f"📂 **Loaded Material:** {', '.join(st.session_state.materials.keys())}")

        cfg1, cfg2 = st.columns([1.4, 1])
        with cfg1:
            q_type = st.selectbox(
                "Choose Exam Question Format",
                [
                    "MCQs (1 Mark with Options A/B/C/D)",
                    "Short / Viva Questions (2–3 Marks)",
                    "Long Structured Answers (5–10 Marks)",
                    "Mixed Exam Set (MCQs + Short + Long)",
                ],
            )
        with cfg2:
            num_questions = st.slider(
                "Questions per file",
                min_value=3,
                max_value=20,
                value=5,
            )

        if st.button("🚀 Generate Exam Q&As Now", type="primary", use_container_width=True):
            st.toast("🚀 Generating your exam Q&As with Gemini AI...", icon="🤖")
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
                    st.session_state.step = 3
                    status.update(label="✅ All questions generated! Opening Step 3...", state="complete")
                    st.toast("✅ Questions ready! Opening quiz & PDF export...", icon="🎉")
                    st.rerun()
                else:
                    status.update(label="⚠️ Could not generate questions.", state="error")


# ---------------------------------------------------------
# 6. STEP 3 VIEW: INTERACTIVE PRACTICE & PDF EXPORT
# ---------------------------------------------------------
elif st.session_state.step == 3:
    nav1, nav2, _ = st.columns([1, 1.2, 2])
    with nav1:
        if st.button("← Upload New Files", use_container_width=True):
            st.toast("📂 Ready for new files!", icon="📂")
            st.session_state.step = 1
            st.rerun()
    with nav2:
        if st.button("⚙️ Regenerate / Change Format", use_container_width=True):
            st.toast("⚙️ Adjust question format or count", icon="⚙️")
            st.session_state.step = 2
            st.rerun()

    top_l, top_r = st.columns([1.5, 1], vertical_alignment="center")
    with top_l:
        st.markdown("### 📝 Step 3: Self-Test & Export Revision PDF")
        st.caption("Tap **Show Answer** on each card to test yourself, or download everything as one revision PDF.")
    with top_r:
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

    b1, b2, _ = st.columns([1, 1, 3])
    with b1:
        if st.button("👁️ Reveal All Answers", use_container_width=True):
            for src, q_list in st.session_state.generated_qa.items():
                for i in range(len(q_list)):
                    st.session_state.show_answers[f"{src}_{i}"] = True
            st.toast("👁️ All answers revealed!", icon="👁️")
            st.rerun()
    with b2:
        if st.button("🙈 Hide All Answers", use_container_width=True):
            st.session_state.show_answers = {}
            st.toast("🙈 All answers hidden!", icon="🙈")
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
# 7. FOOTER & DISCLAIMER
# ---------------------------------------------------------
st.markdown("---")
st.caption(
    "⚠️ **Educational Use Only:** AI-generated Q&As are meant to assist exam revision—always cross-check critical concepts with prescribed textbooks and faculty notes.  \n"
    "Built by **Abhinav Singh** (FY B.Pharm, NEP 2020 Batch) using Python, Streamlit & AI-assisted coding tools."
)
