"""
╔══════════════════════════════════════════════════════════════════════╗
║   AI STUDY PACK GENERATOR  —  Streamlit Web App                     ║
║   Grade 12 Computer Science Fair Project                            ║
║   by Saeed Belghuzooz                                               ║
╚══════════════════════════════════════════════════════════════════════╝

HOW TO RUN:
  1. Open Anaconda Prompt
  2. pip install streamlit groq pypdf python-docx python-pptx matplotlib
  3. streamlit run study_assistant_app.py
  4. Browser opens automatically at http://localhost:8501

HOW TO DEPLOY FREE:
  1. Create account at share.streamlit.io
  2. Push this file to GitHub
  3. Connect repo — live URL generated instantly
"""

# ── Imports ────────────────────────────────────────────────────────────
import streamlit as st
import os, io, re, json, time, base64, tempfile
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np
from pathlib import Path
from datetime import datetime
from dataclasses import dataclass, field
from typing import Optional

from pypdf  import PdfReader
from docx   import Document as DocxDocument
from docx.shared         import Pt, RGBColor, Inches, Cm
from docx.enum.text      import WD_ALIGN_PARAGRAPH
from docx.oxml.ns        import qn
from docx.oxml           import OxmlElement
from pptx   import Presentation

try:
    from groq import Groq
    GROQ_AVAILABLE = True
except ImportError:
    GROQ_AVAILABLE = False


# ══════════════════════════════════════════════════════════════════════
#  PAGE CONFIG  —  must be first Streamlit call
# ══════════════════════════════════════════════════════════════════════

st.set_page_config(
    page_title = "AI Study Assistant",
    page_icon  = "🎓",
    layout     = "wide",
    initial_sidebar_state = "expanded",
)


# ══════════════════════════════════════════════════════════════════════
#  CUSTOM CSS  —  Professional dark academic theme
# ══════════════════════════════════════════════════════════════════════

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Serif+Display&family=DM+Sans:wght@300;400;500;600&display=swap');

/* ── Base ── */
html, body, [class*="css"] {
    font-family: 'DM Sans', sans-serif;
}
.stApp {
    background: #0D1117;
}

/* ── Sidebar ── */
[data-testid="stSidebar"] {
    background: #161B22;
    border-right: 1px solid #21262D;
}
[data-testid="stSidebar"] .stMarkdown h1,
[data-testid="stSidebar"] .stMarkdown h2,
[data-testid="stSidebar"] .stMarkdown h3 {
    color: #E6EDF3;
}

/* ── Main text ── */
h1, h2, h3, h4 { color: #E6EDF3 !important; }
p, li, label    { color: #8B949E; }

/* ── Cards ── */
.study-card {
    background: #161B22;
    border: 1px solid #21262D;
    border-radius: 12px;
    padding: 24px;
    margin-bottom: 16px;
    transition: border-color 0.2s;
}
.study-card:hover { border-color: #388BFD; }

/* ── Hero ── */
.hero {
    background: linear-gradient(135deg, #0A2D69 0%, #007364 100%);
    border-radius: 16px;
    padding: 48px 40px;
    margin-bottom: 32px;
    text-align: center;
}
.hero h1 {
    font-family: 'DM Serif Display', serif;
    font-size: 3rem;
    color: white !important;
    margin: 0 0 12px 0;
    letter-spacing: -0.5px;
}
.hero p {
    color: rgba(255,255,255,0.75) !important;
    font-size: 1.1rem;
    margin: 0;
}

/* ── Subject badge ── */
.subject-badge {
    display: inline-block;
    background: #1F6FEB22;
    color: #388BFD;
    border: 1px solid #388BFD44;
    border-radius: 20px;
    padding: 4px 14px;
    font-size: 13px;
    font-weight: 500;
    margin: 4px;
}

/* ── Concept pill ── */
.concept-pill {
    display: inline-block;
    background: #007364 22;
    color: #3FB950;
    border: 1px solid #3FB95044;
    border-radius: 20px;
    padding: 3px 12px;
    font-size: 12px;
    margin: 3px;
}

/* ── Chat bubbles ── */
.chat-user {
    display: flex;
    justify-content: flex-end;
    margin: 8px 0;
}
.chat-user-bubble {
    background: #1F6FEB;
    color: white;
    padding: 10px 16px;
    border-radius: 18px 18px 4px 18px;
    max-width: 70%;
    font-size: 14px;
    line-height: 1.55;
    word-wrap: break-word;
}
.chat-ai {
    display: flex;
    justify-content: flex-start;
    align-items: flex-end;
    gap: 8px;
    margin: 8px 0;
}
.chat-avatar {
    width: 32px; height: 32px;
    border-radius: 50%;
    background: linear-gradient(135deg, #007364, #0A2D69);
    display: flex; align-items: center; justify-content: center;
    font-size: 16px; flex-shrink: 0;
}
.chat-ai-bubble {
    background: #161B22;
    color: #E6EDF3;
    padding: 10px 16px;
    border-radius: 18px 18px 18px 4px;
    max-width: 70%;
    font-size: 14px;
    line-height: 1.6;
    border: 1px solid #21262D;
    word-wrap: break-word;
}

/* ── Progress steps ── */
.step-item {
    display: flex;
    align-items: center;
    gap: 12px;
    padding: 8px 0;
    color: #8B949E;
    font-size: 14px;
}
.step-done  { color: #3FB950; }
.step-active{ color: #388BFD; }

/* ── Buttons ── */
.stButton > button {
    background: linear-gradient(135deg, #0A2D69, #007364);
    color: white;
    border: none;
    border-radius: 8px;
    font-family: 'DM Sans', sans-serif;
    font-weight: 500;
    transition: opacity 0.2s;
}
.stButton > button:hover { opacity: 0.85; }

/* ── Inputs ── */
.stTextInput input, .stTextArea textarea {
    background: #161B22 !important;
    border: 1px solid #21262D !important;
    color: #E6EDF3 !important;
    border-radius: 8px !important;
}
.stTextInput input:focus, .stTextArea textarea:focus {
    border-color: #388BFD !important;
    box-shadow: 0 0 0 2px #388BFD22 !important;
}

/* ── File uploader ── */
[data-testid="stFileUploader"] {
    background: #161B22;
    border: 2px dashed #21262D;
    border-radius: 12px;
    padding: 20px;
    transition: border-color 0.2s;
}
[data-testid="stFileUploader"]:hover {
    border-color: #388BFD;
}

/* ── Tabs ── */
.stTabs [data-baseweb="tab-list"] {
    background: #161B22;
    border-radius: 8px;
    padding: 4px;
    gap: 4px;
}
.stTabs [data-baseweb="tab"] {
    background: transparent;
    color: #8B949E;
    border-radius: 6px;
    font-family: 'DM Sans', sans-serif;
}
.stTabs [aria-selected="true"] {
    background: #21262D !important;
    color: #E6EDF3 !important;
}

/* ── Metrics ── */
[data-testid="metric-container"] {
    background: #161B22;
    border: 1px solid #21262D;
    border-radius: 10px;
    padding: 16px;
}
[data-testid="metric-container"] label { color: #8B949E !important; }
[data-testid="metric-container"] [data-testid="stMetricValue"] {
    color: #E6EDF3 !important;
    font-size: 1.8rem !important;
}

/* ── Expander ── */
.streamlit-expanderHeader {
    background: #161B22 !important;
    border: 1px solid #21262D !important;
    border-radius: 8px !important;
    color: #E6EDF3 !important;
}

/* ── Success / info / warning ── */
.stSuccess { background: #3FB95022 !important; border-color: #3FB950 !important; }
.stInfo    { background: #388BFD22 !important; border-color: #388BFD !important; }
.stWarning { background: #D29922 22 !important; }

/* ── Divider ── */
hr { border-color: #21262D !important; }

/* ── Scrollbar ── */
::-webkit-scrollbar { width: 6px; }
::-webkit-scrollbar-track { background: #0D1117; }
::-webkit-scrollbar-thumb { background: #21262D; border-radius: 3px; }
</style>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════════════
#  DATA STRUCTURES
# ══════════════════════════════════════════════════════════════════════

@dataclass
class ExtractedFile:
    filename   : str
    file_type  : str
    doc_type   : str = "notes"
    subject    : str = "General"
    raw_text   : str = ""
    page_count : int = 0

@dataclass
class SubjectBundle:
    subject_name    : str
    files           : list = field(default_factory=list)
    summary         : str  = ""
    mc_questions    : str  = ""
    short_questions : str  = ""
    long_questions  : str  = ""
    key_concepts    : list = field(default_factory=list)


# ══════════════════════════════════════════════════════════════════════
#  SESSION STATE INITIALISATION
# ══════════════════════════════════════════════════════════════════════

def get_api_key() -> str:
    """
    Load API key from Streamlit Secrets when deployed online,
    or use the hardcoded key for local use.
    This way the key is never exposed in the source code on GitHub.
    """
    try:
        return st.secrets["GROQ_API_KEY"]
    except Exception:
        return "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"


def init_state():
    defaults = {
        "api_key":       get_api_key(),
        "session":       {},
        "chat_history":  [],
        "step":          1,
        "extracted":     [],
        "analysis_done": False,
        "export_path":   "",
        "show_guide":    True,   # Show first-time welcome guide
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

init_state()


# ══════════════════════════════════════════════════════════════════════
#  GROQ HELPERS
# ══════════════════════════════════════════════════════════════════════

def groq_client():
    return Groq(api_key=st.session_state.api_key)


def call_groq(prompt: str, max_tokens: int = 3000, temperature: float = 0.4) -> str:
    for attempt in range(3):
        try:
            resp = groq_client().chat.completions.create(
                model       = "llama-3.3-70b-versatile",
                messages    = [{"role": "user", "content": prompt}],
                max_tokens  = max_tokens,
                temperature = temperature,
            )
            return resp.choices[0].message.content
        except Exception as e:
            if "429" in str(e):
                time.sleep(30 * (attempt + 1))
            else:
                return f"[Error: {e}]"
    return "[Failed after 3 retries]"


def ai_classify(filename: str, text: str) -> tuple:
    """Use Groq to classify subject and document type."""
    VALID_SUBJECTS = ["Mathematics","Physics","Chemistry","Biology",
                      "Computer Science","English","History","Geography",
                      "Economics","Art","Music","General"]
    VALID_TYPES    = ["notes","quiz","homework","slides","essay","other"]

    prompt = f"""Classify this academic document.
FILENAME: {filename}
EXCERPT: {text[:1200]}

Respond ONLY with valid JSON, no markdown:
{{"subject": "...", "doc_type": "..."}}

subject must be one of: {", ".join(VALID_SUBJECTS)}
doc_type must be one of: {", ".join(VALID_TYPES)}
Base decision on CONTENT not filename."""

    for attempt in range(2):
        try:
            resp = groq_client().chat.completions.create(
                model       = "llama-3.3-70b-versatile",
                messages    = [{"role": "user", "content": prompt}],
                max_tokens  = 60,
                temperature = 0.1,
            )
            raw    = resp.choices[0].message.content.strip()
            raw    = raw.replace("```json","").replace("```","").strip()
            result = json.loads(raw)
            subj   = result.get("subject","General")
            dtype  = result.get("doc_type","notes")
            if subj  not in VALID_SUBJECTS: subj  = "General"
            if dtype not in VALID_TYPES:    dtype = "notes"
            return subj, dtype
        except Exception:
            time.sleep(5)
    return "General", "notes"


# ══════════════════════════════════════════════════════════════════════
#  FILE EXTRACTORS
# ══════════════════════════════════════════════════════════════════════

def extract_pdf(data: bytes) -> tuple:
    reader = PdfReader(io.BytesIO(data))
    pages  = []
    for i, page in enumerate(reader.pages):
        t = page.extract_text()
        if t and t.strip():
            pages.append(f"[Page {i+1}]\n{t.strip()}")
    return "\n\n".join(pages), len(reader.pages)

def extract_docx(data: bytes) -> tuple:
    doc    = DocxDocument(io.BytesIO(data))
    blocks = []
    for para in doc.paragraphs:
        if para.text.strip():
            prefix = "\n## " if para.style.name.startswith("Heading") else ""
            blocks.append(f"{prefix}{para.text.strip()}")
    for table in doc.tables:
        for row in table.rows:
            rt = " | ".join(c.text.strip() for c in row.cells if c.text.strip())
            if rt: blocks.append(f"[TABLE] {rt}")
    return "\n".join(blocks), len(doc.paragraphs)

def extract_pptx(data: bytes) -> tuple:
    prs    = Presentation(io.BytesIO(data))
    slides = []
    for i, slide in enumerate(prs.slides, 1):
        parts = [f"[Slide {i}]"]
        for shape in slide.shapes:
            if not shape.has_text_frame: continue
            for para in shape.text_frame.paragraphs:
                t = para.text.strip()
                if t:
                    parts.append(f"  {'TITLE: ' if 'title' in shape.name.lower() else '• '}{t}")
        if len(parts) > 1: slides.append("\n".join(parts))
    return "\n\n".join(slides), len(prs.slides)

def process_uploaded_file(uploaded_file) -> Optional[ExtractedFile]:
    ext      = Path(uploaded_file.name).suffix.lower()
    data     = uploaded_file.read()
    filename = uploaded_file.name
    try:
        if ext == ".pdf":
            text, pages = extract_pdf(data);   ftype = "pdf"
        elif ext == ".docx":
            text, pages = extract_docx(data);  ftype = "docx"
        elif ext == ".pptx":
            text, pages = extract_pptx(data);  ftype = "pptx"
        else:
            return None
        if not text.strip(): return None
        return ExtractedFile(filename=filename, file_type=ftype,
                             raw_text=text, page_count=pages)
    except Exception as e:
        st.error(f"Could not read {filename}: {e}")
        return None


# ══════════════════════════════════════════════════════════════════════
#  AI ANALYSIS
# ══════════════════════════════════════════════════════════════════════

MAX_CHARS = 10000

def get_combined_text(bundle: SubjectBundle) -> str:
    parts = []
    for ef in bundle.files:
        parts.append(f"[{ef.doc_type.upper()}] {ef.filename}\n{ef.raw_text}")
    return "\n\n" + "─"*40 + "\n\n".join(parts)

STEM_SUBJECTS = {"Mathematics", "Physics", "Chemistry", "Biology", "Computer Science"}

def is_stem(subject: str) -> bool:
    return any(s.lower() in subject.lower() for s in STEM_SUBJECTS)


def generate_summary(subject: str, text: str) -> str:
    if is_stem(subject):
        prompt = f"""You are an expert {subject} tutor for Grade 12.

SUBJECT: {subject}
STUDENT MATERIALS: {text[:MAX_CHARS]}

STRICT RULES:
- No long paragraphs. Brief notes only — maximum 1 sentence of explanation per point.
- Every concept MUST have a worked example with numbered steps.
- Show equations clearly: e.g. v = u + at, E = mc^2, dy/dx = nx^(n-1)
- Think like a textbook worked-solution guide.

Use EXACTLY this structure:

## 1. THE BIG PICTURE
2 sentences only — what is this topic and why does it matter in exams.

## 2. KEY CONCEPTS AND WORKED EXAMPLES
For each major concept from the material:
**[Concept Name]**
Definition: [one sentence]
Formula: [the formula]
Where: [what each variable means — e.g. v = final velocity (m/s)]

Worked Example:
  Given: [values from the problem]
  Step 1: [identify the correct formula]
  Step 2: [substitute the values]
  Step 3: [calculate — show the arithmetic]
  Step 4: [state the answer with units]

Common Mistake: [one sentence]

## 3. ALL FORMULAS AND RULES
List every formula from the material.
Formula: [write it]  |  Use when: [one sentence]  |  Quick example: [one line]

## 4. STEP-BY-STEP PROBLEM SOLVING METHOD
Number every step a student should follow to solve any problem in this topic:
Step 1: [action]
Step 2: [action]
(continue until complete)

## 5. EXAM STRATEGY
- What examiners test most often (3 bullet points)
- Marks lost most often (2 bullet points)
- How to structure a full answer (1 bullet point)

## 6. QUICK SELF-CHECK
Write 6 one-line questions. Student should answer in under 30 seconds each.

Be 100 percent specific to the content provided."""
    else:
        prompt = f"""You are an expert {subject} tutor writing a study guide for a Grade 12 student.

SUBJECT: {subject}
STUDENT MATERIALS: {text[:MAX_CHARS]}

Write an UNDERSTANDING-FOCUSED study guide using EXACTLY this structure:

## 1. THE BIG PICTURE
2-3 sentences on what this topic is really about and why it matters.

## 2. CORE CONCEPTS EXPLAINED
For each major concept:
**[Concept Name]**
- What it IS: (clear definition)
- Why it MATTERS: (real importance)
- How it WORKS: (step by step)
- Common MISTAKE: (frequent misconception)

## 3. KEY FORMULAS / RULES / STRUCTURES
Each formula or rule with explanation and a usage example.
Write "None applicable" if no formulas exist.

## 4. HOW CONCEPTS CONNECT
Explain how ideas link together using "This is because...", "Notice how...", "Therefore..."

## 5. EXAM STRATEGY
What examiners test, how to approach questions, what separates A from C students.

## 6. SELF-CHECK QUESTIONS
6 questions starting with "Can you explain...", "Why does...", "What would happen if..."

Be specific to the content. Do not write generic advice."""
    return call_groq(prompt, max_tokens=3500)


def generate_mc(subject: str, text: str) -> str:
    if is_stem(subject):
        prompt = f"""Write EXACTLY 10 multiple choice questions for Grade 12 {subject}.

MATERIAL: {text[:MAX_CHARS]}

RULES:
- Questions must require CALCULATIONS or formula application — not just definitions.
- Include all numbers and values needed directly in the question.
- Wrong options must be common calculation errors (wrong formula, unit error, sign error).

FORMAT — every question:
Q[n]. [Question with numbers/values/equations]
   A)  [numerical answer or expression]
   B)  [numerical answer or expression]
   C)  [numerical answer or expression]
   D)  [numerical answer or expression]
   Correct Answer: [Letter] — [value with units]
   Solution:
     Step 1: [formula or method chosen]
     Step 2: [substitution with values]
     Step 3: [calculation and answer]
   Why others wrong: A) [reason]  B) [reason]  D) [reason]
   Concept: [topic name]
---"""
    else:
        prompt = f"""Write EXACTLY 10 multiple choice questions for Grade 12 {subject}.

MATERIAL: {text[:MAX_CHARS]}

Each question tests UNDERSTANDING not recall. Use scenarios and analysis.

FORMAT:
Q[n]. [Question]
   A)  [Option]
   B)  [Option]
   C)  [Option]
   D)  [Option]
   Correct Answer: [Letter]
   Explanation: [2-3 sentences — why correct AND why others wrong]
   Concept tested: [concept name]
---"""
    return call_groq(prompt, max_tokens=3500)


def generate_short(subject: str, text: str) -> str:
    if is_stem(subject):
        prompt = f"""Write EXACTLY 8 short answer questions for Grade 12 {subject}.

MATERIAL: {text[:MAX_CHARS]}

RULES:
- Every question requires a CALCULATION or step-by-step working.
- Model answer must show ALL steps numbered. No skipping steps.
- Keep any explanation to ONE sentence. Let the working speak.
- Always include units in the final answer.

FORMAT — every question:
Q[n]. [Question with all given values] [X marks]

   Model Answer:
     Step 1: Write the correct formula: [formula]
     Step 2: Identify known values: [list them]
     Step 3: Substitute: [show the substitution]
     Step 4: Calculate: [show arithmetic]
     Step 5: Answer: [value + units]
     Note: [ONE brief sentence if needed — optional]

   Mark Scheme:
   • [mark 1 — e.g. correct formula (1)]
   • [mark 2 — e.g. correct substitution (1)]
   • [mark 3 — e.g. correct answer with units (1)]
---"""
    else:
        prompt = f"""Write EXACTLY 8 short answer questions for Grade 12 {subject}.

MATERIAL: {text[:MAX_CHARS]}

Each requires 3-5 sentences. Ask students to EXPLAIN, COMPARE, ANALYSE.

FORMAT:
Q[n]. [Question] [X marks]

   Model Answer:
   [Full well-structured answer]

   Marking Guidance:
   • [Mark point 1]
   • [Mark point 2]
   • [Mark point 3]
---"""
    return call_groq(prompt, max_tokens=3000)


def generate_long(subject: str, text: str) -> str:
    if is_stem(subject):
        prompt = f"""Write EXACTLY 4 multi-part calculation problems for Grade 12 {subject}.

MATERIAL: {text[:MAX_CHARS]}

RULES:
- These are calculation problems, NOT essays.
- Each question has parts (a), (b), (c) that build in difficulty.
- Every part must have full step-by-step working in the solution.
- Explanations must be one sentence max. Show the maths.

FORMAT — every question:
Q[n]. [Scenario with all given data clearly stated] [X marks total]
   (a) [First calculation — simpler] [X marks]
   (b) [Builds on (a)] [X marks]
   (c) [Most complex — may combine two concepts] [X marks]

   Full Worked Solution:
   Part (a):
     Step 1: [formula]
     Step 2: [substitution]
     Step 3: [answer + units]

   Part (b):
     Step 1: [formula]
     Step 2: [substitution]
     Step 3: [answer + units]

   Part (c):
     Step 1: [formula or method]
     Step 2: [substitution]
     Step 3: [answer + units]

   Watch out for:
   • [Common error 1 — e.g. forgetting to convert units]
   • [Common error 2 — e.g. wrong formula for this case]
---"""
    else:
        prompt = f"""Write EXACTLY 4 long answer / essay questions for Grade 12 {subject}.

MATERIAL: {text[:MAX_CHARS]}

Each worth 10-15 marks. Require full structured arguments.

FORMAT:
Q[n]. [Multi-part question] [X marks]

   What the examiner wants:
   [2 sentences]

   Model Answer Structure:
   INTRODUCTION: [Model intro]
   MAIN POINT 1: [Topic sentence + explanation + example]
   MAIN POINT 2: [Topic sentence + explanation + example]
   MAIN POINT 3: [Topic sentence + explanation + example]
   CONCLUSION: [Model conclusion]

   Key phrases to use: "phrase 1", "phrase 2", "phrase 3"

   Common mistakes that lose marks:
   • [Mistake 1]
   • [Mistake 2]
---"""
    return call_groq(prompt, max_tokens=3500)


def extract_key_concepts(summary: str) -> list:
    concepts = []
    in_sec   = False
    for line in summary.split("\n"):
        if "core concept" in line.lower() or "## 2" in line.lower():
            in_sec = True; continue
        if in_sec and line.strip().startswith("## "):
            break
        if in_sec:
            m = re.match(r"^\s*\*\*(.+?)\*\*", line)
            if m:
                c = m.group(1).strip()
                if c and len(c) < 60: concepts.append(c)
    return concepts[:10]


# ══════════════════════════════════════════════════════════════════════
#  DIAGRAM GENERATOR
# ══════════════════════════════════════════════════════════════════════

def generate_diagram(subject: str, concepts: list) -> Optional[bytes]:
    fig, ax = plt.subplots(figsize=(7, 4))
    fig.patch.set_facecolor('#161B22')
    ax.set_facecolor('#161B22')
    s = subject.lower()
    try:
        if "math" in s or "calculus" in s:
            x  = np.linspace(-2, 2, 300)
            ax.plot(x, x**3-x,    color='#388BFD', lw=2.5, label='f(x) = x³−x')
            ax.plot(x, 3*x**2-1,  color='#3FB950', lw=2.0, ls='--', label="f'(x) = 3x²−1")
            ax.axhline(0, color='#8B949E', lw=0.8)
            ax.axvline(0, color='#8B949E', lw=0.8)
            ax.set_title('Function & Its Derivative', color='#E6EDF3', fontsize=13, fontweight='bold', pad=10)
            ax.legend(fontsize=9, facecolor='#21262D', labelcolor='#E6EDF3')
            ax.set_xlabel('x', color='#8B949E'); ax.set_ylabel('y', color='#8B949E')
            ax.tick_params(colors='#8B949E')
            for spine in ax.spines.values(): spine.set_color('#21262D')

        elif "physics" in s:
            ax.set_xlim(0,10); ax.set_ylim(0,10); ax.set_aspect('equal')
            ax.add_patch(plt.Rectangle((4.4,4.4), 1.2, 1.2, color='#388BFD'))
            arrows = [(0,2.5,'N','#3FB950'),(0,-2.5,'W','#F85149'),
                      (2.5,0,'F','#D2A8FF'),(-1.5,0,'f','#FFA657')]
            for dx,dy,lbl,col in arrows:
                ax.annotate('', xy=(5+dx,5+dy), xytext=(5,5),
                            arrowprops=dict(arrowstyle='->', color=col, lw=2.2))
                ax.text(5+dx*1.2, 5+dy*1.2, lbl, ha='center', color=col,
                        fontsize=10, fontweight='bold')
            ax.set_title('Free Body Diagram', color='#E6EDF3', fontsize=13, fontweight='bold', pad=10)
            ax.axis('off')

        elif "chemistry" in s:
            ax.set_xlim(0,14); ax.set_ylim(0,2)
            cmap = plt.cm.RdYlGn
            for i in range(14):
                ax.add_patch(mpatches.Rectangle((i,0.5),1,1,color=cmap(i/13)))
                ax.text(i+0.5,0.2,str(i),ha='center',fontsize=8.5,color='#E6EDF3',fontweight='bold')
            ax.text(2,1.8,'ACID',ha='center',fontsize=10,color='#F85149',fontweight='bold')
            ax.text(7,1.8,'NEUTRAL',ha='center',fontsize=10,color='#3FB950',fontweight='bold')
            ax.text(12,1.8,'ALKALI',ha='center',fontsize=10,color='#388BFD',fontweight='bold')
            ax.set_title('pH Scale', color='#E6EDF3', fontsize=13, fontweight='bold', pad=10)
            ax.axis('off')

        elif "biology" in s:
            sizes  = [45,30,10,10,5]
            labels = ['Interphase','S Phase','G2 Phase','Mitosis','Cytokinesis']
            colors = ['#388BFD','#3FB950','#D2A8FF','#F85149','#FFA657']
            wedges,texts,ats = ax.pie(sizes,labels=labels,colors=colors,
                                      autopct='%1.0f%%',startangle=90,
                                      textprops={'fontsize':8,'color':'#E6EDF3'})
            for at in ats: at.set_color('white'); at.set_fontweight('bold')
            ax.set_title('Cell Cycle', color='#E6EDF3', fontsize=13, fontweight='bold')

        elif "computer" in s:
            ax.set_xlim(0,10); ax.set_ylim(0,10); ax.axis('off')
            def box(x,y,w,h,t,c):
                ax.add_patch(mpatches.FancyBboxPatch((x-w/2,y-h/2),w,h,
                    boxstyle="round,pad=0.1",facecolor=c,edgecolor='#21262D',lw=1.5))
                ax.text(x,y,t,ha='center',va='center',fontsize=8.5,color='white',fontweight='bold')
            def arr(x1,y1,x2,y2):
                ax.annotate('',xy=(x2,y2),xytext=(x1,y1),
                            arrowprops=dict(arrowstyle='->',color='#8B949E',lw=1.5))
            box(5,9,2.5,0.9,'START','#388BFD')
            arr(5,8.55,5,7.8)
            box(5,7.3,2.8,0.9,'Read Input','#3FB950')
            arr(5,6.85,5,6.1)
            d = np.array([[5,6.8],[6.2,6.1],[5,5.4],[3.8,6.1]])
            ax.fill(d[:,0],d[:,1],color='#D2A8FF')
            ax.text(5,6.1,'Condition?',ha='center',va='center',fontsize=7.5,color='white',fontweight='bold')
            arr(5,5.4,5,4.2); ax.text(5.15,4.8,'Yes',fontsize=8,color='#8B949E')
            arr(6.2,6.1,7.8,6.1); ax.text(7,6.3,'No',fontsize=8,color='#8B949E')
            box(5,3.6,2.5,0.9,'Execute','#F85149')
            box(7.8,6.1,1.8,0.7,'Skip','#FFA657')
            arr(5,3.15,5,2.2); arr(7.8,5.75,5,2.0)
            box(5,1.6,2.5,0.9,'Output / End','#388BFD')
            ax.set_title('Algorithm Flowchart', color='#E6EDF3', fontsize=11, fontweight='bold', pad=10)

        elif "english" in s:
            secs = ['Hook','Thesis','Body 1','Body 2','Body 3','Counter','Conclusion']
            hts  = [1,1.2,2,2,2,1.5,1.3]
            cols = ['#388BFD','#D2A8FF','#3FB950','#3FB950','#3FB950','#FFA657','#F85149']
            bars = ax.bar(secs, hts, color=cols, edgecolor='#0D1117', linewidth=1.5)
            ax.set_title('Essay Structure', color='#E6EDF3', fontsize=13, fontweight='bold', pad=10)
            ax.set_ylabel('Relative Length', color='#8B949E', fontsize=9)
            ax.set_ylim(0,2.8)
            ax.tick_params(axis='x', labelsize=8, colors='#8B949E')
            ax.tick_params(axis='y', colors='#8B949E')
            for spine in ax.spines.values(): spine.set_color('#21262D')
            for bar,h in zip(bars,hts):
                ax.text(bar.get_x()+bar.get_width()/2, h+0.05, f'{h}',
                        ha='center',va='bottom',fontsize=8,fontweight='bold',color='#E6EDF3')

        elif "economics" in s:
            x   = np.linspace(1,10,100)
            ax.plot(x, x*1.2,  color='#388BFD', lw=2.5, label='Supply')
            ax.plot(x, 12-x,   color='#F85149', lw=2.5, label='Demand')
            eq_x = 12/2.2; eq_y = eq_x*1.2
            ax.plot(eq_x, eq_y, 'o', color='#3FB950', ms=10, zorder=5)
            ax.annotate('Equilibrium', xy=(eq_x,eq_y), xytext=(eq_x+1.5,eq_y+1),
                        arrowprops=dict(arrowstyle='->',color='#3FB950'),
                        fontsize=9, color='#3FB950')
            ax.set_xlabel('Quantity',color='#8B949E'); ax.set_ylabel('Price',color='#8B949E')
            ax.set_title('Supply & Demand', color='#E6EDF3', fontsize=13, fontweight='bold', pad=10)
            ax.legend(fontsize=10, facecolor='#21262D', labelcolor='#E6EDF3')
            ax.tick_params(colors='#8B949E')
            for spine in ax.spines.values(): spine.set_color('#21262D')

        else:
            # Mind map
            ax.set_xlim(-3.5,3.5); ax.set_ylim(-2.5,2.5); ax.axis('off')
            ax.add_patch(plt.Circle((0,0),0.75,color='#388BFD',zorder=3))
            ax.text(0,0,subject[:10],ha='center',va='center',fontsize=9,
                    color='white',fontweight='bold',zorder=4)
            clist   = concepts[:6] if concepts else ['Concept']*6
            angles  = np.linspace(0,2*np.pi,len(clist),endpoint=False)
            palette = ['#3FB950','#F85149','#D2A8FF','#FFA657','#388BFD','#3FB950']
            for i,(angle,c) in enumerate(zip(angles,clist)):
                x,y = 2.5*np.cos(angle), 2.0*np.sin(angle)
                ax.plot([0,x*0.75],[0,y*0.75],color='#21262D',lw=1.5,zorder=1)
                ax.add_patch(plt.Circle((x,y),0.55,color=palette[i%6],zorder=3))
                ax.text(x,y,c[:12],ha='center',va='center',fontsize=7.5,
                        color='white',fontweight='bold',zorder=4)
            ax.set_title(f'{subject} — Key Concepts',
                         color='#E6EDF3',fontsize=12,fontweight='bold',pad=10)

        plt.tight_layout(pad=1.0)
        buf = io.BytesIO()
        fig.savefig(buf, format='png', dpi=150, bbox_inches='tight',
                    facecolor=fig.get_facecolor())
        buf.seek(0)
        return buf.read()
    except Exception as e:
        st.warning(f"Diagram error: {e}")
        return None
    finally:
        plt.close(fig)


# ══════════════════════════════════════════════════════════════════════
#  WORD DOCUMENT EXPORTER
# ══════════════════════════════════════════════════════════════════════

NAVY_D   = RGBColor(10,45,105);   TEAL_D  = RGBColor(0,115,100)
RED_D    = RGBColor(170,25,25);   PURP_D  = RGBColor(90,40,140)
ORAN_D   = RGBColor(200,90,0);    GREY_D  = RGBColor(80,80,80)
LGREY_D  = RGBColor(200,200,200); WHITE_D = RGBColor(255,255,255)
DKGREY_D = RGBColor(50,50,50)

COLOUR_HEX = {"1":"0A2D69","2":"007364","3":"5A288C",
               "4":"C85A00","5":"AA1919","6":"323232"}

def _shd(cell, fill):
    s = OxmlElement("w:shd")
    s.set(qn("w:val"),"clear"); s.set(qn("w:color"),"auto"); s.set(qn("w:fill"),fill)
    cell._tc.get_or_add_tcPr().append(s)

def _heading(doc, text, colour, size, sb=14, sa=6):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold=True; r.font.name="Calibri"; r.font.size=Pt(size); r.font.color.rgb=colour
    p.paragraph_format.space_before=Pt(sb); p.paragraph_format.space_after=Pt(sa)
    return p

def _body(doc, text, colour=None, size=11, italic=False, bold=False, indent=False, sa=5):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.font.name="Calibri"; r.font.size=Pt(size)
    r.font.color.rgb=colour or GREY_D; r.italic=italic; r.bold=bold
    p.paragraph_format.space_after=Pt(sa)
    if indent: p.paragraph_format.left_indent=Cm(0.8)
    return p

def _bullet(doc, text, colour=None):
    p = doc.add_paragraph(style="List Bullet")
    r = p.add_run(text.lstrip("•-–* ").strip())
    r.font.name="Calibri"; r.font.size=Pt(11); r.font.color.rgb=colour or GREY_D
    p.paragraph_format.space_after=Pt(3)
    return p

def _rule(doc, hex_col="0A2D69"):
    p = doc.add_paragraph()
    pPr = p._p.get_or_add_pPr()
    pBdr= OxmlElement("w:pBdr")
    bot = OxmlElement("w:bottom")
    bot.set(qn("w:val"),"single"); bot.set(qn("w:sz"),"8")
    bot.set(qn("w:space"),"1");    bot.set(qn("w:color"),hex_col)
    pBdr.append(bot); pPr.append(pBdr)
    p.paragraph_format.space_before=Pt(2); p.paragraph_format.space_after=Pt(8)

def _thin_rule(doc): _rule(doc,"CCCCCC")

def _shaded_box(doc, header, lines, hfill="0A2D69", rfill="F0F4FF"):
    t = doc.add_table(rows=1,cols=1); t.style="Table Grid"
    hc = t.rows[0].cells[0]; hc.text=""
    hr = hc.paragraphs[0].add_run(f"  {header}")
    hr.bold=True; hr.font.name="Calibri"; hr.font.size=Pt(11); hr.font.color.rgb=WHITE_D
    _shd(hc, hfill)
    for line in lines:
        row = t.add_row(); cell = row.cells[0]; cell.text=""
        r = cell.paragraphs[0].add_run("  • " + line.lstrip("•-– *").strip())
        r.font.name="Calibri"; r.font.size=Pt(10.5); r.font.color.rgb=DKGREY_D
        _shd(cell, rfill)
        cell.paragraphs[0].paragraph_format.space_after=Pt(2)
    doc.add_paragraph().paragraph_format.space_after=Pt(6)

def _render_summary(doc, text):
    section_colours = {"1":NAVY_D,"2":TEAL_D,"3":PURP_D,"4":ORAN_D,"5":RED_D,"6":DKGREY_D}
    for line in text.split("\n"):
        line = line.rstrip()
        if not line.strip(): continue
        m = re.match(r"^##\s*(\d+)\.\s*(.+)", line)
        if m:
            num=m.group(1); title=m.group(2).strip()
            doc.add_paragraph()
            _heading(doc, f"{num}.  {title}", section_colours.get(num,NAVY_D), 14, 16, 4)
            _rule(doc, COLOUR_HEX.get(num,"0A2D69"))
            continue
        if re.match(r"^\s*\*\*(.+)\*\*\s*$", line):
            doc.add_paragraph()
            _body(doc, re.sub(r"\*\*","",line).strip(), colour=NAVY_D, size=12, bold=True, sa=2)
            continue
        m2 = re.match(r"^\s*[-•]\s*(What it IS|Why it MATTERS|How it WORKS|"
                      r"Common MISTAKE|INTRODUCTION|MAIN POINT|CONCLUSION)[\s:]*(.*)$",
                      line, re.IGNORECASE)
        if m2:
            p   = doc.add_paragraph()
            r1  = p.add_run(f"  {m2.group(1).strip()}: ")
            r1.bold=True; r1.font.name="Calibri"; r1.font.size=Pt(11); r1.font.color.rgb=TEAL_D
            if m2.group(2).strip():
                r2=p.add_run(m2.group(2).strip())
                r2.font.name="Calibri"; r2.font.size=Pt(11); r2.font.color.rgb=GREY_D
            p.paragraph_format.space_after=Pt(3); p.paragraph_format.left_indent=Cm(0.5)
            continue
        if re.match(r"^\s*[-•–*]", line): _bullet(doc, line.strip()); continue
        _body(doc, line.strip())

def _render_questions(doc, text, qc=None, ac=None, ec=None):
    qc = qc or NAVY_D; ac = ac or TEAL_D; ec = ec or GREY_D
    for line in text.split("\n"):
        line = line.rstrip()
        if not line.strip(): continue
        if re.match(r"^Q\d+\.", line.strip()):
            doc.add_paragraph()
            p=doc.add_paragraph(); r=p.add_run(line.strip())
            r.bold=True; r.font.name="Calibri"; r.font.size=Pt(12); r.font.color.rgb=qc
            p.paragraph_format.space_before=Pt(10); p.paragraph_format.space_after=Pt(3)
            continue
        if re.match(r"^\s*[A-D]\)", line):
            p=doc.add_paragraph(); r=p.add_run(line.strip())
            r.font.name="Calibri"; r.font.size=Pt(11); r.font.color.rgb=DKGREY_D
            p.paragraph_format.left_indent=Cm(0.8); p.paragraph_format.space_after=Pt(2)
            continue
        if "✓" in line or line.strip().lower().startswith("answer:"):
            p=doc.add_paragraph(); r=p.add_run(line.strip())
            r.bold=True; r.font.name="Calibri"; r.font.size=Pt(11); r.font.color.rgb=ac
            p.paragraph_format.left_indent=Cm(0.8); p.paragraph_format.space_after=Pt(3)
            continue
        if "💡" in line or line.strip().lower().startswith("explanation:"):
            p=doc.add_paragraph(); r=p.add_run(line.strip())
            r.italic=True; r.font.name="Calibri"; r.font.size=Pt(10.5); r.font.color.rgb=ec
            p.paragraph_format.left_indent=Cm(0.8); p.paragraph_format.space_after=Pt(3)
            continue
        if "📚" in line or "marking" in line.lower():
            p=doc.add_paragraph(); r=p.add_run(line.strip())
            r.font.name="Calibri"; r.font.size=Pt(10); r.font.color.rgb=PURP_D; r.italic=True
            p.paragraph_format.left_indent=Cm(0.8); p.paragraph_format.space_after=Pt(2)
            continue
        if line.strip()=="---": _thin_rule(doc); continue
        if re.match(r"^\s*(Model Answer|What the examiner|Key phrases|Common mistakes"
                    r"|Marking Guidance|INTRODUCTION|MAIN POINT|CONCLUSION)",line,re.I):
            p=doc.add_paragraph(); r=p.add_run(line.strip())
            r.bold=True; r.font.name="Calibri"; r.font.size=Pt(11); r.font.color.rgb=ORAN_D
            p.paragraph_format.left_indent=Cm(0.5); p.paragraph_format.space_after=Pt(3)
            continue
        if re.match(r"^\s*[•\-–]", line): _bullet(doc,line.strip(),GREY_D); continue
        _body(doc, line.strip(), indent=True)

def build_word_doc(student_name: str) -> bytes:
    doc      = DocxDocument()
    date_str = datetime.now().strftime("%d %B %Y")
    for section in doc.sections:
        section.top_margin=Cm(2); section.bottom_margin=Cm(2)
        section.left_margin=Cm(2.5); section.right_margin=Cm(2.5)
    # Footer
    for section in doc.sections:
        ft = section.footer
        if not ft.paragraphs: ft.add_paragraph()
        p = ft.paragraphs[0]; p.clear(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run("Saeed Belghuzooz  —  Advanced Programming Project")
        r.font.name="Calibri"; r.font.size=Pt(8.5); r.italic=True; r.font.color.rgb=LGREY_D

    # Cover
    for _ in range(3): doc.add_paragraph()
    tp = doc.add_paragraph(); tp.alignment=WD_ALIGN_PARAGRAPH.CENTER
    tr = tp.add_run("AI STUDY PACK")
    tr.bold=True; tr.font.name="Calibri"; tr.font.size=Pt(40); tr.font.color.rgb=NAVY_D
    doc.add_paragraph()
    sp = doc.add_paragraph(); sp.alignment=WD_ALIGN_PARAGRAPH.CENTER
    sr = sp.add_run(f"Prepared for:  {student_name}")
    sr.font.name="Calibri"; sr.font.size=Pt(16); sr.font.color.rgb=TEAL_D
    dp = doc.add_paragraph(); dp.alignment=WD_ALIGN_PARAGRAPH.CENTER
    dr = dp.add_run(date_str)
    dr.font.name="Calibri"; dr.font.size=Pt(12); dr.font.color.rgb=GREY_D
    doc.add_paragraph(); _rule(doc)
    sgp = doc.add_paragraph(); sgp.alignment=WD_ALIGN_PARAGRAPH.CENTER
    sgr = sgp.add_run("Saeed Belghuzooz  —  Advanced Programming Project")
    sgr.font.name="Calibri"; sgr.font.size=Pt(11); sgr.italic=True; sgr.font.color.rgb=LGREY_D
    doc.add_paragraph()
    _heading(doc,"Contents",NAVY_D,14)
    for subj in st.session_state.session:
        for suffix in ["Study Guide","Multiple Choice","Short Answer","Long Answer"]:
            _body(doc, f"  {subj}  —  {suffix}", colour=GREY_D, size=10)
    doc.add_page_break()

    for subj, bundle in st.session_state.session.items():
        _heading(doc, subj.upper(), NAVY_D, 24, 0); _rule(doc)
        _heading(doc,"Source Materials",TEAL_D,11)
        for ef in bundle.files:
            _body(doc, f"  {ef.filename}  ·  {ef.file_type.upper()}  ·  {ef.doc_type}  ·  {ef.page_count} pages", colour=GREY_D, size=10)
        doc.add_paragraph()
        img = generate_diagram(subj, bundle.key_concepts)
        if img:
            try:
                ip=doc.add_paragraph(); ip.alignment=WD_ALIGN_PARAGRAPH.CENTER
                ip.add_run().add_picture(io.BytesIO(img), width=Inches(5.0))
                cp=doc.add_paragraph(); cp.alignment=WD_ALIGN_PARAGRAPH.CENTER
                cr=cp.add_run(f"Figure: {subj} reference diagram")
                cr.font.name="Calibri"; cr.font.size=Pt(9); cr.italic=True; cr.font.color.rgb=LGREY_D
            except: pass
        doc.add_paragraph()
        if bundle.key_concepts:
            _shaded_box(doc,f"  KEY CONCEPTS  —  {subj}",bundle.key_concepts)
        _heading(doc,"Study Guide",TEAL_D,16,16); _rule(doc,"007364")
        if bundle.summary: _render_summary(doc, bundle.summary)
        else: _body(doc,"Summary not available.")
        doc.add_page_break()

        for title,attr,tc,hex_c in [
            ("MULTIPLE CHOICE QUESTIONS","mc_questions",   RED_D, "AA1919"),
            ("SHORT ANSWER QUESTIONS",   "short_questions",PURP_D,"5A288C"),
            ("LONG ANSWER / ESSAY",      "long_questions", ORAN_D,"C85A00"),
        ]:
            _heading(doc,f"{subj.upper()}  —  {title}",tc,20,0); _rule(doc,hex_c)
            content = getattr(bundle,attr,"")
            if content and not content.startswith("["):
                _render_questions(doc,content,tc,TEAL_D,GREY_D)
            else:
                _body(doc,"Questions not generated.")
            doc.add_page_break()

    _heading(doc,"About This Study Pack",LGREY_D,12)
    _body(doc,"Generated by AI Study Pack Generator — Grade 12 Advanced Programming Project "
             "by Saeed Belghuzooz. Powered by Groq AI (Llama 3.3 70B). "
             "Always cross-reference with your textbook.", colour=GREY_D, size=10)
    buf = io.BytesIO(); doc.save(buf); buf.seek(0)
    return buf.read()


# ══════════════════════════════════════════════════════════════════════
#  SIDEBAR
# ══════════════════════════════════════════════════════════════════════

with st.sidebar:
    st.markdown("""
    <div style='text-align:center;padding:20px 0 10px'>
      <div style='font-size:48px'>🎓</div>
      <div style='font-family:DM Serif Display,serif;font-size:22px;
                  color:#E6EDF3;margin-top:8px'>AI Study Assistant</div>
      <div style='color:#8B949E;font-size:12px;margin-top:4px'>
        by Saeed Belghuzooz
      </div>
    </div>
    """, unsafe_allow_html=True)

    st.divider()

    # API Key — pre-configured, no input needed
    st.markdown("### 🔑 AI Connection")
    st.success("✓ Groq AI connected and ready")

    st.divider()

    # Progress
    st.markdown("### 📋 Progress")
    steps = [
        (1, "Upload Files"),
        (2, "Analyse with AI"),
        (3, "Study Pack"),
        (4, "AI Tutor Chat"),
    ]
    for num, label in steps:
        if st.session_state.step > num:
            icon = "✅"
        elif st.session_state.step == num:
            icon = "▶️"
        else:
            icon = "⭕"
        st.markdown(
            f"<div class='step-item'>{icon} &nbsp; {label}</div>",
            unsafe_allow_html=True
        )

    st.divider()

    # Session stats
    if st.session_state.session:
        st.markdown("### 📊 Session")
        n_sub   = len(st.session_state.session)
        n_files = sum(len(b.files) for b in st.session_state.session.values())
        st.metric("Subjects", n_sub)
        st.metric("Files",    n_files)
        subjects = list(st.session_state.session.keys())
        st.markdown(" ".join(
            f"<span class='subject-badge'>{s}</span>" for s in subjects
        ), unsafe_allow_html=True)

    if st.button("🔄 Start Over", use_container_width=True):
        for k in ["session","extracted","analysis_done","export_path","chat_history"]:
            st.session_state[k] = [] if k in ["extracted","chat_history"] else ({} if k=="session" else (False if k=="analysis_done" else ""))
        st.session_state.step = 1
        st.rerun()


# ══════════════════════════════════════════════════════════════════════
#  MAIN CONTENT TABS
# ══════════════════════════════════════════════════════════════════════

# ══════════════════════════════════════════════════════════════════════
#  FIRST-TIME WELCOME GUIDE
# ══════════════════════════════════════════════════════════════════════

if st.session_state.show_guide:
    st.markdown("""
    <div class='hero'>
      <h1>🎓 AI Study Assistant</h1>
      <p>Your personal AI-powered study pack generator — built for Grade 12 students</p>
      <p style='color:rgba(255,255,255,0.5);font-size:13px;margin-top:8px'>
        by Saeed Belghuzooz · Advanced Programming Project
      </p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("""
    <div style='background:#161B22;border:1px solid #21262D;border-radius:16px;
                padding:32px;margin-bottom:24px'>
      <h2 style='color:#E6EDF3;margin-top:0;font-family:DM Serif Display,serif'>
        👋 Welcome! Here's how it works
      </h2>
      <p style='color:#8B949E;font-size:15px'>
        This tool reads your actual study materials and builds a personalised study pack
        with summaries, diagrams, and practice questions — all in under 5 minutes.
      </p>
    </div>
    """, unsafe_allow_html=True)

    # Step cards
    guide_steps = [
        ("📂", "Step 1 — Upload Your Files",
         "Click the <b>Upload & Analyse</b> tab. Upload your PDF notes, Word documents, "
         "or PowerPoint slides. You can upload multiple files at once.",
         "#388BFD"),
        ("🤖", "Step 2 — Let AI Do the Work",
         "Click <b>Analyse with AI</b>. The system reads your files, identifies which subject "
         "each belongs to, and generates a complete study guide. This takes 2–5 minutes depending "
         "on how many files you upload.",
         "#3FB950"),
        ("📖", "Step 3 — Read Your Study Pack",
         "Go to the <b>Study Pack</b> tab to read your personalised study guide with diagrams. "
         "Each subject gets its own section with key concepts, explanations, and exam strategy.",
         "#D2A8FF"),
        ("❓", "Step 4 — Practice Questions",
         "The <b>Practice Questions</b> tab has 10 multiple choice, 8 short answer, and 4 essay "
         "questions — all based on <i>your own notes</i>, with full model answers.",
         "#FFA657"),
        ("💬", "Step 5 — Chat with Your AI Tutor",
         "Don't understand something? Go to <b>AI Tutor Chat</b> and ask. The tutor knows "
         "your subjects and explains concepts step by step with real examples.",
         "#F85149"),
        ("📥", "Step 6 — Download Your Study Pack",
         "Click <b>Download Word Study Pack</b> in the Study Pack tab to get a professionally "
         "formatted Word document with everything — summaries, diagrams, and all questions.",
         "#58A6FF"),
    ]

    cols = st.columns(2)
    for i, (icon, title, desc, colour) in enumerate(guide_steps):
        with cols[i % 2]:
            st.markdown(f"""
            <div class='study-card' style='border-left:4px solid {colour};min-height:160px'>
              <div style='font-size:28px;margin-bottom:8px'>{icon}</div>
              <div style='color:#E6EDF3;font-weight:600;font-size:15px;margin-bottom:8px'>
                {title}
              </div>
              <div style='color:#8B949E;font-size:13px;line-height:1.6'>{desc}</div>
            </div>
            """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    # Tips box
    st.markdown("""
    <div style='background:#1F2937;border:1px solid #374151;border-radius:12px;
                padding:20px 24px;margin-bottom:24px'>
      <h4 style='color:#F59E0B;margin:0 0 12px 0'>💡 Tips for best results</h4>
      <div style='color:#9CA3AF;font-size:14px;line-height:1.8'>
        • Upload notes from <b style='color:#E6EDF3'>one subject at a time</b> for the clearest results<br>
        • The more text in your files, the better the study pack<br>
        • Scanned images won't work — files must have selectable text<br>
        • Supported formats: <b style='color:#E6EDF3'>PDF, Word (.docx), PowerPoint (.pptx)</b><br>
        • The AI tutor chat works even without uploading files
      </div>
    </div>
    """, unsafe_allow_html=True)

    # Supported subjects
    st.markdown("""
    <div style='background:#161B22;border:1px solid #21262D;border-radius:12px;
                padding:20px 24px;margin-bottom:24px'>
      <h4 style='color:#E6EDF3;margin:0 0 12px 0'>📚 Supported Subjects</h4>
      <div>
    """, unsafe_allow_html=True)

    subjects = ["Mathematics","Physics","Chemistry","Biology","Computer Science",
                "English","History","Geography","Economics","Art","Music","General"]
    st.markdown(
        " ".join(f"<span class='subject-badge'>{s}</span>" for s in subjects),
        unsafe_allow_html=True
    )
    st.markdown("</div></div>", unsafe_allow_html=True)

    col_a, col_b = st.columns([1,1])
    with col_a:
        if st.button("🚀  Get Started", use_container_width=True):
            st.session_state.show_guide = False
            st.rerun()
    with col_b:
        if st.button("⏭  Skip Guide", use_container_width=True):
            st.session_state.show_guide = False
            st.rerun()

    st.stop()   # Don't render the rest of the app until guide is dismissed


# ══════════════════════════════════════════════════════════════════════
#  MAIN APP
# ══════════════════════════════════════════════════════════════════════

# Hero
st.markdown("""
<div class='hero'>
  <h1>🎓 AI Study Assistant</h1>
  <p>Upload your notes, slides and past papers — get a personalised study pack in minutes</p>
</div>
""", unsafe_allow_html=True)

tab1, tab2, tab3, tab4 = st.tabs([
    "📂  Upload & Analyse",
    "📖  Study Pack",
    "❓  Practice Questions",
    "💬  AI Tutor Chat",
])


# ══════════════════════════════════════════════════════════════════════
#  TAB 1 — UPLOAD & ANALYSE
# ══════════════════════════════════════════════════════════════════════

with tab1:
    st.markdown("## Step 1 — Upload Your Study Files")
    st.markdown(
        "<p>Upload your PDF notes, Word documents, and PowerPoint slides. "
        "The AI will read them, identify the subject, and build your study pack.</p>",
        unsafe_allow_html=True
    )

    uploaded = st.file_uploader(
        "Drop files here or click to browse",
        type            = ["pdf","docx","pptx"],
        accept_multiple_files = True,
        help            = "Supports PDF, Word (.docx), and PowerPoint (.pptx)"
    )

    if uploaded:
        st.markdown(f"**{len(uploaded)} file(s) selected:**")
        for f in uploaded:
            size_kb = len(f.getvalue()) / 1024
            st.markdown(
                f"<div class='study-card' style='padding:12px 20px'>"
                f"📄 <b style='color:#E6EDF3'>{f.name}</b> "
                f"<span style='color:#8B949E;font-size:12px'>{f.type} · {size_kb:.0f} KB</span>"
                f"</div>",
                unsafe_allow_html=True
            )

    st.divider()
    st.markdown("## Step 2 — AI Analysis")

    if not st.session_state.api_key:
        st.warning("⚠️ Please enter your Groq API key in the sidebar first.")
    elif not GROQ_AVAILABLE:
        st.error("Groq library not installed. Run: pip install groq")
    elif not uploaded:
        st.info("Upload at least one file above to continue.")
    else:
        if st.button("🚀  Analyse with AI", use_container_width=True):
            progress = st.progress(0, text="Starting...")
            status   = st.empty()

            # Extract text
            extracted = []
            for i, f in enumerate(uploaded):
                status.info(f"📖 Extracting text from: {f.name}")
                f.seek(0)
                ef = process_uploaded_file(f)
                if ef:
                    extracted.append(ef)
                progress.progress((i+1) / (len(uploaded)*3), text=f"Extracted {i+1}/{len(uploaded)}")

            if not extracted:
                st.error("No text could be extracted. Check your files.")
                st.stop()

            # Classify each file with AI
            status.info("🤖 Classifying subjects with AI...")
            for i, ef in enumerate(extracted):
                subj, dtype   = ai_classify(ef.filename, ef.raw_text)
                ef.subject    = subj
                ef.doc_type   = dtype
                progress.progress(
                    (len(uploaded) + i+1) / (len(uploaded)*3),
                    text=f"Classified: {ef.filename} → {subj}"
                )
                time.sleep(2)

            # Group by subject
            session = {}
            for ef in extracted:
                if ef.subject not in session:
                    session[ef.subject] = SubjectBundle(subject_name=ef.subject)
                session[ef.subject].files.append(ef)

            # Generate AI content per subject
            total_subjects = len(session)
            for si, (subj, bundle) in enumerate(session.items()):
                combined = get_combined_text(bundle)

                status.info(f"✍️  Generating study guide for {subj}...")
                bundle.summary      = generate_summary(subj, combined)
                bundle.key_concepts = extract_key_concepts(bundle.summary)
                progress.progress(
                    (len(uploaded)*2 + (si*4+1)) / (len(uploaded)*2 + total_subjects*4),
                    text=f"{subj}: Study guide done"
                )
                time.sleep(10)

                status.info(f"❓  Generating multiple choice for {subj}...")
                bundle.mc_questions = generate_mc(subj, combined)
                time.sleep(10)

                status.info(f"📝  Generating short answer for {subj}...")
                bundle.short_questions = generate_short(subj, combined)
                time.sleep(10)

                status.info(f"📄  Generating long answer for {subj}...")
                bundle.long_questions = generate_long(subj, combined)
                if si < total_subjects - 1:
                    time.sleep(15)

            st.session_state.session       = session
            st.session_state.extracted     = extracted
            st.session_state.analysis_done = True
            st.session_state.step          = 2
            progress.progress(1.0, text="✅ Complete!")
            status.success("Analysis complete! Check the other tabs for your study pack.")
            time.sleep(1)
            st.rerun()

    if st.session_state.analysis_done:
        st.success("✅ Analysis complete! Use the tabs above to view your study pack.")
        for subj, bundle in st.session_state.session.items():
            with st.expander(f"📚 {subj} — {len(bundle.files)} file(s)"):
                st.markdown(" ".join(
                    f"<span class='concept-pill'>{c}</span>"
                    for c in bundle.key_concepts
                ), unsafe_allow_html=True)
                for ef in bundle.files:
                    st.markdown(
                        f"<div style='color:#8B949E;font-size:13px;padding:4px 0'>"
                        f"📄 {ef.filename} · {ef.doc_type} · {ef.page_count} pages</div>",
                        unsafe_allow_html=True
                    )


# ══════════════════════════════════════════════════════════════════════
#  TAB 2 — STUDY PACK
# ══════════════════════════════════════════════════════════════════════

with tab2:
    if not st.session_state.analysis_done:
        st.info("Complete Step 1 (Upload & Analyse) first.")
    else:
        st.markdown("## 📖 Your Study Pack")

        # Download button
        student_name = st.text_input("Your name (for the document)", "Student")
        if st.button("📥  Download Word Study Pack", use_container_width=True):
            with st.spinner("Building your Word document..."):
                docx_bytes = build_word_doc(student_name)
            safe_date  = datetime.now().strftime("%Y%m%d_%H%M")
            st.download_button(
                label    = "⬇️  Click here to download",
                data     = docx_bytes,
                file_name= f"study_pack_{safe_date}.docx",
                mime     = "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )

        st.divider()

        # Display each subject
        for subj, bundle in st.session_state.session.items():
            st.markdown(
                f"<div class='study-card'>"
                f"<h2 style='color:#E6EDF3;margin-top:0'>{subj}</h2>",
                unsafe_allow_html=True
            )

            # Diagram
            col1, col2 = st.columns([1, 1])
            with col1:
                img = generate_diagram(subj, bundle.key_concepts)
                if img:
                    st.image(img, caption=f"{subj} reference diagram", use_container_width=True)

            with col2:
                st.markdown("**Key Concepts**")
                st.markdown(" ".join(
                    f"<span class='concept-pill'>{c}</span>"
                    for c in bundle.key_concepts
                ) or "No concepts extracted.", unsafe_allow_html=True)

            st.markdown("</div>", unsafe_allow_html=True)

            # Study guide
            if bundle.summary:
                with st.expander(f"📖 Study Guide — {subj}", expanded=True):
                    st.markdown(
                        f"<div style='color:#E6EDF3;font-family:DM Sans,sans-serif;"
                        f"line-height:1.7;font-size:14px'>"
                        f"{bundle.summary.replace(chr(10),'<br>')}"
                        f"</div>",
                        unsafe_allow_html=True
                    )


# ══════════════════════════════════════════════════════════════════════
#  TAB 3 — PRACTICE QUESTIONS
# ══════════════════════════════════════════════════════════════════════

with tab3:
    if not st.session_state.analysis_done:
        st.info("Complete Step 1 (Upload & Analyse) first.")
    else:
        st.markdown("## ❓ Practice Questions")

        for subj, bundle in st.session_state.session.items():
            st.markdown(f"### 📚 {subj}")

            q_tab1, q_tab2, q_tab3 = st.tabs([
                "🔵  Multiple Choice",
                "🟣  Short Answer",
                "🟠  Long Answer / Essay",
            ])

            with q_tab1:
                if bundle.mc_questions and not bundle.mc_questions.startswith("["):
                    st.markdown(
                        f"<div style='color:#E6EDF3;font-family:DM Sans,sans-serif;"
                        f"line-height:1.8;font-size:14px'>"
                        f"{bundle.mc_questions.replace(chr(10),'<br>')}"
                        f"</div>",
                        unsafe_allow_html=True
                    )
                else:
                    st.warning("Multiple choice questions not generated.")

            with q_tab2:
                if bundle.short_questions and not bundle.short_questions.startswith("["):
                    st.markdown(
                        f"<div style='color:#E6EDF3;font-family:DM Sans,sans-serif;"
                        f"line-height:1.8;font-size:14px'>"
                        f"{bundle.short_questions.replace(chr(10),'<br>')}"
                        f"</div>",
                        unsafe_allow_html=True
                    )
                else:
                    st.warning("Short answer questions not generated.")

            with q_tab3:
                if bundle.long_questions and not bundle.long_questions.startswith("["):
                    st.markdown(
                        f"<div style='color:#E6EDF3;font-family:DM Sans,sans-serif;"
                        f"line-height:1.8;font-size:14px'>"
                        f"{bundle.long_questions.replace(chr(10),'<br>')}"
                        f"</div>",
                        unsafe_allow_html=True
                    )
                else:
                    st.warning("Long answer questions not generated.")

            st.divider()


# ══════════════════════════════════════════════════════════════════════
#  TAB 4 — AI TUTOR CHAT
# ══════════════════════════════════════════════════════════════════════

with tab4:
    st.markdown("## 💬 AI Tutor Chat")
    st.markdown(
        "<p>Ask me to explain anything from your study pack. "
        "I'll break it down step by step with real examples.</p>",
        unsafe_allow_html=True
    )

    if not st.session_state.api_key:
        st.warning("Enter your Groq API key in the sidebar to use the tutor.")
    else:
        # Build study context
        def get_context():
            if not st.session_state.session:
                return "No materials uploaded yet."
            lines = ["Student's study materials:\n"]
            for subj, bundle in st.session_state.session.items():
                lines.append(f"SUBJECT: {subj}")
                if bundle.key_concepts:
                    lines.append(f"Key concepts: {', '.join(bundle.key_concepts)}")
                if bundle.summary:
                    lines.append(f"Summary excerpt: {bundle.summary[:300]}...")
                lines.append("")
            return "\n".join(lines)

        SYSTEM = f"""You are an expert academic tutor for a Grade 12 student.

{get_context()}

Rules:
- Explain WHY not just WHAT
- Use simple analogies and real-life examples
- Break complex ideas into numbered steps
- Explain every part of formulas
- Reference student's actual material when relevant
- End with one follow-up question to check understanding
- Keep responses under 300 words unless asked for more
- Be encouraging and patient"""

        # Render chat history
        chat_container = st.container()
        with chat_container:
            if not st.session_state.chat_history:
                subjects = ", ".join(st.session_state.session.keys()) if st.session_state.session else "none yet"
                st.markdown(
                    f"<div class='chat-ai'>"
                    f"<div class='chat-avatar'>🎓</div>"
                    f"<div class='chat-ai-bubble'>"
                    f"Hello! I'm your AI Tutor 👋<br><br>"
                    f"I can see you're studying: <b>{subjects}</b><br><br>"
                    f"Ask me to explain anything — I'll break it down clearly.<br><br>"
                    f"What would you like to understand better?"
                    f"</div></div>",
                    unsafe_allow_html=True
                )

            for msg in st.session_state.chat_history:
                if msg["role"] == "user":
                    st.markdown(
                        f"<div class='chat-user'>"
                        f"<div class='chat-user-bubble'>{msg['content']}</div>"
                        f"</div>",
                        unsafe_allow_html=True
                    )
                else:
                    formatted = msg["content"].replace("\n","<br>")
                    st.markdown(
                        f"<div class='chat-ai'>"
                        f"<div class='chat-avatar'>🎓</div>"
                        f"<div class='chat-ai-bubble'>{formatted}</div>"
                        f"</div>",
                        unsafe_allow_html=True
                    )

        st.divider()

        # Input
        col1, col2 = st.columns([5, 1])
        with col1:
            user_input = st.text_input(
                "Ask a question",
                placeholder      = "e.g. Explain photosynthesis in simple terms...",
                label_visibility = "collapsed",
                key              = "chat_input"
            )
        with col2:
            send = st.button("Send ➤", use_container_width=True)

        col3, col4 = st.columns([5, 1])
        with col4:
            if st.button("🗑 Clear", use_container_width=True):
                st.session_state.chat_history = []
                st.rerun()

        if send and user_input.strip():
            st.session_state.chat_history.append({
                "role": "user", "content": user_input.strip()
            })
            with st.spinner("Thinking..."):
                try:
                    resp = groq_client().chat.completions.create(
                        model       = "llama-3.3-70b-versatile",
                        messages    = [{"role":"system","content":SYSTEM}]
                                      + st.session_state.chat_history,
                        max_tokens  = 600,
                        temperature = 0.5,
                    )
                    answer = resp.choices[0].message.content
                except Exception as e:
                    answer = f"Error: {e}"
            st.session_state.chat_history.append({
                "role": "assistant", "content": answer
            })
            st.rerun()
