# 📚 Ultimate Study Mate

**Ultimate Study Mate** is an AI-powered exam preparation web app built with **Python** and **Streamlit** to convert lecture slides, PDFs, and textbook pages into structured Q&A revision material.

Designed specifically for First-Year B.Pharm students navigating the new **NEP 2020** curriculum—where past university question papers and seniors' notes are not yet available—it turns raw study material into exam-ready practice in seconds.

---

## ✨ Key Features

* **Multi-Format Batch Upload:** Upload up to **5 files at once** across three study formats:
  * **Pictures / Pages:** Textbook pages, handwritten notes, or diagrams (`.png`, `.jpg`, `.jpeg`)
  * **Lecture PPTs:** Slide decks (`.pptx`)
  * **PDF Notes:** Chapter PDFs and handouts (`.pdf`)
* **Customizable Exam Output:** Generate up to **20 questions per file** tailored to exam patterns (MCQs, 2–3 mark viva/short questions, or 5–10 mark structured answers).
* **Interactive Self-Testing:** Practice generated questions directly inside the app before checking answers.
* **Unified Revision PDF Export:** Compile all generated Q&A sets cleanly into a single downloadable PDF for offline revision.

---

## 🛠️ Tech Stack

* **Frontend & Hosting:** Streamlit / Streamlit Community Cloud
* **AI Engine:** Google Gemini API (`google-genai`)
* **Document & PDF Processing:** `python-pptx`, `pypdf`, `fpdf2`, `Pillow`

---

## 🚀 Run Locally

1. **Clone the repository:**
   ```bash
   git clone [https://github.com/abhinavbncp/](https://github.com/abhinavbncp/)<your-repo-name>.git
   cd <your-repo-name>
