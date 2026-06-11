import json
import streamlit as st
import pdfplumber
from docx import Document
import requests
import re

st.set_page_config(
    page_title="HireReady – AI Interview System",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ----------------------------
# DESIGN SYSTEM
# Palette: near-black base, warm off-white text, amber signal accent
# Not the usual blue gradient. Feels like a terminal that got a suit on.
# ----------------------------
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;500;600&display=swap');

/* ── BASE ── */
*, *::before, *::after { box-sizing: border-box; }

[data-testid="stAppViewContainer"] {
    background: #0f0f0f;
    font-family: 'IBM Plex Sans', sans-serif;
}
[data-testid="stHeader"],
[data-testid="stToolbar"]   { background: transparent !important; }
[data-testid="stSidebar"]   { display: none; }

html, body, [class*="css"] {
    color: #e8e3d9;
    font-family: 'IBM Plex Sans', sans-serif;
}

/* Hide default Streamlit decoration */
.block-container {
    padding: 2rem 4rem 4rem;
    max-width: 1100px;
}

/* ── HEADER BANNER ── */
.hr-header {
    border-bottom: 1px solid #2a2a2a;
    padding-bottom: 1.5rem;
    margin-bottom: 2.5rem;
}
.hr-wordmark {
    font-family: 'IBM Plex Mono', monospace;
    font-size: 1.1rem;
    font-weight: 600;
    color: #f0a500;
    letter-spacing: 0.08em;
    text-transform: uppercase;
}
.hr-tagline {
    font-size: 0.78rem;
    color: #555;
    margin-top: 2px;
    letter-spacing: 0.04em;
}

/* ── STEP LABELS ── */
.step-label {
    display: inline-block;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.68rem;
    font-weight: 600;
    color: #f0a500;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    border: 1px solid #f0a500;
    padding: 2px 8px;
    border-radius: 2px;
    margin-bottom: 0.5rem;
}
.step-title {
    font-size: 1.25rem;
    font-weight: 500;
    color: #e8e3d9;
    margin-bottom: 1.25rem;
    margin-top: 0.25rem;
}

/* ── SECTION DIVIDER ── */
.hr-rule {
    border: none;
    border-top: 1px solid #1e1e1e;
    margin: 2.5rem 0;
}

/* ── CARD ── */
.hr-card {
    background: #161616;
    border: 1px solid #242424;
    border-radius: 6px;
    padding: 1.5rem;
    margin-bottom: 1rem;
}

/* ── SKILL TAGS ── */
.tag-row { display: flex; flex-wrap: wrap; gap: 8px; margin-top: 0.5rem; }
.tag {
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.72rem;
    padding: 3px 10px;
    border-radius: 3px;
    border: 1px solid;
}
.tag-match  { border-color: #2a6e3f; color: #4caf78; background: #0d1f14; }
.tag-miss   { border-color: #7a3030; color: #e05a5a; background: #1a0d0d; }

/* ── SCORE DISPLAY ── */
.score-block {
    display: flex;
    align-items: baseline;
    gap: 0.5rem;
    margin: 1rem 0;
}
.score-num {
    font-family: 'IBM Plex Mono', monospace;
    font-size: 3.5rem;
    font-weight: 600;
    color: #f0a500;
    line-height: 1;
}
.score-denom {
    font-family: 'IBM Plex Mono', monospace;
    font-size: 1.2rem;
    color: #444;
}
.score-label {
    font-size: 0.78rem;
    color: #666;
    text-transform: uppercase;
    letter-spacing: 0.08em;
    margin-left: 4px;
}

/* ── ELIGIBILITY BADGE ── */
.badge-eligible {
    display: inline-block;
    background: #0d1f14;
    border: 1px solid #2a6e3f;
    color: #4caf78;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.72rem;
    padding: 4px 12px;
    border-radius: 3px;
    letter-spacing: 0.06em;
}
.badge-ineligible {
    display: inline-block;
    background: #1a0d0d;
    border: 1px solid #7a3030;
    color: #e05a5a;
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.72rem;
    padding: 4px 12px;
    border-radius: 3px;
    letter-spacing: 0.06em;
}

/* ── Q&A HISTORY ── */
.qa-block {
    background: #111;
    border-left: 2px solid #f0a500;
    padding: 1rem 1.25rem;
    margin-bottom: 1.25rem;
    border-radius: 0 4px 4px 0;
}
.qa-label {
    font-family: 'IBM Plex Mono', monospace;
    font-size: 0.65rem;
    color: #555;
    letter-spacing: 0.1em;
    text-transform: uppercase;
    margin-bottom: 4px;
}
.qa-question { font-weight: 500; color: #e8e3d9; margin-bottom: 0.75rem; }
.qa-answer   { color: #aaa; font-size: 0.9rem; margin-bottom: 0.75rem; }
.qa-feedback { color: #ccc; font-size: 0.85rem; font-style: italic; }
.qa-score {
    font-family: 'IBM Plex Mono', monospace;
    color: #f0a500;
    font-size: 0.85rem;
    margin-top: 0.5rem;
}

/* ── STREAMLIT WIDGET OVERRIDES ── */
.stButton > button {
    background: #f0a500 !important;
    color: #0f0f0f !important;
    font-family: 'IBM Plex Mono', monospace !important;
    font-size: 0.8rem !important;
    font-weight: 600 !important;
    letter-spacing: 0.08em !important;
    text-transform: uppercase !important;
    border: none !important;
    border-radius: 3px !important;
    height: 44px !important;
    padding: 0 24px !important;
    width: auto !important;
}
.stButton > button:hover {
    background: #ffc13a !important;
    transform: none !important;
}
.stTextArea textarea, .stTextInput input {
    background: #161616 !important;
    border: 1px solid #2a2a2a !important;
    border-radius: 4px !important;
    color: #e8e3d9 !important;
    font-family: 'IBM Plex Sans', sans-serif !important;
}
.stTextArea textarea:focus, .stTextInput input:focus {
    border-color: #f0a500 !important;
    box-shadow: 0 0 0 1px #f0a500 !important;
}
[data-testid="stFileUploader"] {
    background: #161616 !important;
    border: 1px dashed #2a2a2a !important;
    border-radius: 4px !important;
    padding: 1rem !important;
}
.stRadio > div { gap: 1rem; }
.stRadio label { color: #aaa !important; font-size: 0.9rem !important; }
.stSuccess, .stWarning, .stError { border-radius: 4px !important; }

/* success green → amber tint */
[data-testid="stNotification"] {
    background: #1a1500 !important;
    border-color: #f0a500 !important;
}

div[data-testid="stExpander"] {
    background: #161616;
    border: 1px solid #242424;
    border-radius: 4px;
}
</style>
""", unsafe_allow_html=True)


# ── HEADER ──────────────────────────────────────────────
st.markdown("""
<div class="hr-header">
    <div class="hr-wordmark">HireReady</div>
    <div class="hr-tagline">AI-Powered Resume Analysis & Interview Simulator</div>
</div>
""", unsafe_allow_html=True)


# ----------------------------
# OLLAMA CALL
# ----------------------------
MODEL = "mistral"

def ask_ai(prompt):
    try:
        res = requests.post(
            "http://localhost:11434/api/generate",
            json={"model": MODEL, "prompt": prompt, "stream": False},
            timeout=120
        )
        data = res.json()
        if "response" in data:
            return data["response"]
        elif "error" in data:
            return "OLLAMA ERROR: " + data["error"]
        else:
            return str(data)
    except Exception as e:
        return f"REQUEST FAILED: {str(e)}"


# ----------------------------
# TEXT CLEANING  (don't lowercase before sending to AI)
# ----------------------------
def clean_whitespace(text):
    return re.sub(r"\s+", " ", text).strip()

def clean_for_matching(text):
    return re.sub(r"\s+", " ", text.lower()).strip()


# ----------------------------
# FILE EXTRACTION
# ----------------------------
def extract_pdf(file):
    text = ""
    with pdfplumber.open(file) as pdf:
        for p in pdf.pages:
            if p.extract_text():
                text += p.extract_text() + " "
    return text

def extract_docx(file):
    doc = Document(file)
    return " ".join([p.text for p in doc.paragraphs])


# ----------------------------
# SESSION STATE
# ----------------------------
defaults = {
    "resume": "", "jd": "", "score": None,
    "eligible": False, "question": "", "history": [],
    "waiting_answer": False, "ats_result": None
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ════════════════════════════════════════════════
# STEP 1 — RESUME UPLOAD
# ════════════════════════════════════════════════
st.markdown('<div class="step-label">Step 01</div>', unsafe_allow_html=True)
st.markdown('<div class="step-title">Upload Resume</div>', unsafe_allow_html=True)

resume_file = st.file_uploader("PDF or DOCX only", type=["pdf", "docx"], label_visibility="collapsed")

if resume_file:
    raw = extract_pdf(resume_file) if resume_file.name.endswith(".pdf") else extract_docx(resume_file)
    st.session_state.resume = clean_whitespace(raw)
    st.success("Resume parsed successfully")
    with st.expander("Preview extracted text"):
        st.text(st.session_state.resume[:2000] + ("…" if len(st.session_state.resume) > 2000 else ""))

st.markdown('<hr class="hr-rule">', unsafe_allow_html=True)


# ════════════════════════════════════════════════
# STEP 2 — JOB DESCRIPTION
# ════════════════════════════════════════════════
st.markdown('<div class="step-label">Step 02</div>', unsafe_allow_html=True)
st.markdown('<div class="step-title">Job Description</div>', unsafe_allow_html=True)

jd_method = st.radio("Input method", ["Paste text", "Upload file"], horizontal=True, label_visibility="collapsed")
jd_text = ""

if jd_method == "Paste text":
    jd_text = st.text_area("Paste the job description here", height=180, label_visibility="collapsed",
                           placeholder="Paste the full job description here…")
else:
    jd_file = st.file_uploader("Upload JD (PDF / DOCX)", type=["pdf", "docx"], key="jd_upload")
    if jd_file:
        jd_text = extract_pdf(jd_file) if jd_file.name.endswith(".pdf") else extract_docx(jd_file)
        st.success("Job description extracted")
        with st.expander("Preview JD text"):
            st.text(jd_text[:1500])

if jd_text:
    st.session_state.jd = clean_whitespace(jd_text)

st.markdown('<hr class="hr-rule">', unsafe_allow_html=True)


# ════════════════════════════════════════════════
# STEP 3 — ATS ANALYSIS
# ════════════════════════════════════════════════
st.markdown('<div class="step-label">Step 03</div>', unsafe_allow_html=True)
st.markdown('<div class="step-title">ATS Analysis</div>', unsafe_allow_html=True)

def run_ats():
    prompt = f"""Return ONLY valid JSON with no markdown, no explanation, no backticks.

{{
  "score": <integer 0-100>,
  "matched_skills": [<list of strings>],
  "missing_skills": [<list of strings>],
  "eligibility": <true or false>
}}

Resume:
{st.session_state.resume}

Job Description:
{st.session_state.jd}
"""
    return ask_ai(prompt)


if st.session_state.resume and st.session_state.jd:
    if st.button("Run ATS Check"):
        with st.spinner("Analysing…"):
            st.session_state.ats_result = run_ats()

    if st.session_state.ats_result:
        raw_out = st.session_state.ats_result

        # Strip markdown fences if model wraps in them
        cleaned = re.sub(r"```json|```", "", raw_out).strip()

        try:
            data = json.loads(cleaned)
            st.session_state.score    = float(data.get("score", 0))
            st.session_state.eligible = data.get("eligibility", False)
            matched = data.get("matched_skills", [])
            missing = data.get("missing_skills", [])
            parse_ok = True
        except json.JSONDecodeError:
            st.session_state.score    = 0
            st.session_state.eligible = False
            matched, missing = [], []
            parse_ok = False
            st.error("Could not parse model output. Raw output shown below.")
            st.code(raw_out)

        if parse_ok:
            col1, col2 = st.columns([1, 2])

            with col1:
                st.markdown(f"""
                <div class="hr-card">
                    <div class="score-label">ATS Match Score</div>
                    <div class="score-block">
                        <span class="score-num">{int(st.session_state.score)}</span>
                        <span class="score-denom">/100</span>
                    </div>
                    {"<span class='badge-eligible'>✓ ELIGIBLE</span>" if st.session_state.eligible
                     else "<span class='badge-ineligible'>✗ NOT ELIGIBLE</span>"}
                </div>
                """, unsafe_allow_html=True)

            with col2:
                if matched:
                    st.markdown('<div class="hr-card"><div class="score-label">Matched Skills</div>'
                                '<div class="tag-row">'
                                + "".join(f'<span class="tag tag-match">{s}</span>' for s in matched)
                                + '</div></div>', unsafe_allow_html=True)
                if missing:
                    st.markdown('<div class="hr-card"><div class="score-label">Missing Skills</div>'
                                '<div class="tag-row">'
                                + "".join(f'<span class="tag tag-miss">{s}</span>' for s in missing)
                                + '</div></div>', unsafe_allow_html=True)
else:
    st.markdown('<div style="color:#555;font-size:0.85rem;">Upload a resume and job description to unlock ATS analysis.</div>',
                unsafe_allow_html=True)

st.markdown('<hr class="hr-rule">', unsafe_allow_html=True)


# ════════════════════════════════════════════════
# STEP 4 — INTERVIEW
# ════════════════════════════════════════════════
st.markdown('<div class="step-label">Step 04</div>', unsafe_allow_html=True)
st.markdown('<div class="step-title">Interview Simulator</div>', unsafe_allow_html=True)

if not st.session_state.eligible:
    st.markdown('<div style="color:#555;font-size:0.85rem;">Complete ATS analysis and meet eligibility threshold to unlock interview.</div>',
                unsafe_allow_html=True)
else:
    if not st.session_state.waiting_answer:
        if st.button("Begin Interview"):
            with st.spinner("Generating first question…"):
                q_prompt = f"""You are a strict but fair technical interviewer.

Ask ONE clear, specific interview question based on the resume and job description below.
Return ONLY the question text. No preamble.

Resume:
{st.session_state.resume}

Job Description:
{st.session_state.jd}
"""
                st.session_state.question = ask_ai(q_prompt)
                st.session_state.waiting_answer = True
                st.rerun()

    if st.session_state.waiting_answer and st.session_state.question:
        st.markdown(f"""
        <div class="hr-card">
            <div class="score-label">Question {len(st.session_state.history) + 1}</div>
            <div style="font-size:1.05rem;margin-top:0.5rem;line-height:1.6;">{st.session_state.question}</div>
        </div>
        """, unsafe_allow_html=True)

        answer = st.text_area(
            "Your answer",
            placeholder="Type your answer here…",
            height=150,
            key=f"answer_{len(st.session_state.history)}",
            label_visibility="collapsed"
        )

        if st.button("Submit Answer") and answer.strip():
            with st.spinner("Evaluating…"):
                fb_prompt = f"""You are a technical interviewer evaluating a candidate's answer.

Question:
{st.session_state.question}

Candidate Answer:
{answer}

Respond in EXACTLY this format with no extra text:

Feedback: (2-3 lines of specific, honest feedback)
Score: (X/10)
Next Question: (one new question based on the conversation so far)
"""
                response = ask_ai(fb_prompt)

            feedback, score, next_q = "", "", ""

            if "Feedback:" in response:
                feedback = response.split("Feedback:")[1].split("Score:")[0].strip()
            if "Score:" in response:
                score = response.split("Score:")[1].split("Next Question:")[0].strip()
            if "Next Question:" in response:
                next_q = response.split("Next Question:")[1].strip()
            else:
                next_q = "Can you walk me through your most challenging technical project?"

            st.session_state.history.append({
                "question": st.session_state.question,
                "answer": answer,
                "feedback": feedback,
                "score": score
            })

            st.session_state.question = next_q
            st.rerun()

st.markdown('<hr class="hr-rule">', unsafe_allow_html=True)


# ════════════════════════════════════════════════
# INTERVIEW HISTORY
# ════════════════════════════════════════════════
if st.session_state.history:
    st.markdown('<div class="step-label">Session Log</div>', unsafe_allow_html=True)
    st.markdown('<div class="step-title">Interview History</div>', unsafe_allow_html=True)

    for i, h in enumerate(st.session_state.history, 1):
        st.markdown(f"""
        <div class="qa-block">
            <div class="qa-label">Q{i}</div>
            <div class="qa-question">{h['question']}</div>
            <div class="qa-label">Your Answer</div>
            <div class="qa-answer">{h['answer']}</div>
            <div class="qa-label">Feedback</div>
            <div class="qa-feedback">{h['feedback']}</div>
            <div class="qa-score">Score: {h['score']}</div>
        </div>
        """, unsafe_allow_html=True)