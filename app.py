import json
import re
import streamlit as st
import pdfplumber
from docx import Document
import requests

st.set_page_config(
    page_title="InterviewIQ – Local AI Interview System",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700&family=JetBrains+Mono:wght@400;600&display=swap');

*, *::before, *::after { box-sizing: border-box; }

[data-testid="stAppViewContainer"] {
    background: #f5f5f0;
    font-family: 'Inter', sans-serif;
}
[data-testid="stHeader"],
[data-testid="stToolbar"] { background: transparent !important; }
[data-testid="stSidebar"] { display: none; }

html, body, [class*="css"] {
    color: #1a1a1a;
    font-family: 'Inter', sans-serif;
}

[data-testid="stMain"],
section.main,
.main .block-container {
    background: #f5f5f0 !important;
    color: #1a1a1a !important;
}

p, div, span, label, h1, h2, h3 {
    color: #1a1a1a !important;
}

.block-container {
    padding: 2rem 4rem 4rem !important;
    max-width: 900px !important;
    margin: 0 auto !important;
}
            
/* ── TOP NAV ── */
.iq-nav {
    background: #ffffff;
    border-bottom: 1px solid #e5e5e0;
    padding: 0 3rem;
    height: 56px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    position: sticky;
    top: 0;
    z-index: 100;
}
.iq-logo {
    font-family: 'JetBrains Mono', monospace;
    font-size: 0.95rem;
    font-weight: 600;
    color: #1a1a1a;
    letter-spacing: -0.02em;
}
.iq-logo span { color: #2563eb; }
.iq-nav-tag {
    font-size: 0.72rem;
    color: #888;
    background: #f0f0eb;
    padding: 3px 10px;
    border-radius: 20px;
    font-family: 'JetBrains Mono', monospace;
}

/* ── MAIN LAYOUT ── */
.iq-main {
    max-width: 900px;
    margin: 0 auto;
    padding: 2.5rem 2rem 4rem;
}

/* ── SECTION HEADERS ── */
.iq-section {
    margin-bottom: 2rem;
}
.iq-section-num {
    font-family: 'JetBrains Mono', monospace;
    font-size: 0.65rem;
    color: #2563eb;
    font-weight: 600;
    letter-spacing: 0.1em;
    text-transform: uppercase;
    margin-bottom: 4px;
}
.iq-section-title {
    font-size: 1.1rem;
    font-weight: 600;
    color: #1a1a1a;
    margin-bottom: 1rem;
}

/* ── DIVIDER ── */
.iq-divider {
    border: none;
    border-top: 1px solid #e5e5e0;
    margin: 2rem 0;
}

/* ── CARDS ── */
.iq-card {
    background: #ffffff;
    border: 1px solid #e5e5e0;
    border-radius: 8px;
    padding: 1.25rem 1.5rem;
    margin-bottom: 0.75rem;
}
.iq-card-muted {
    background: #fafaf8;
    border: 1px solid #e5e5e0;
    border-radius: 8px;
    padding: 1.25rem 1.5rem;
    margin-bottom: 0.75rem;
}

/* ── SCORE ── */
.iq-score-wrap {
    display: flex;
    align-items: flex-end;
    gap: 4px;
    margin: 0.5rem 0 1rem;
}
.iq-score-num {
    font-family: 'JetBrains Mono', monospace;
    font-size: 3rem;
    font-weight: 700;
    color: #1a1a1a;
    line-height: 1;
}
.iq-score-den {
    font-family: 'JetBrains Mono', monospace;
    font-size: 1rem;
    color: #aaa;
    padding-bottom: 6px;
}
.iq-meta {
    font-size: 0.72rem;
    color: #888;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    margin-bottom: 4px;
}

/* ── BADGES ── */
.badge {
    display: inline-flex;
    align-items: center;
    gap: 5px;
    font-size: 0.72rem;
    font-weight: 500;
    padding: 4px 10px;
    border-radius: 4px;
    font-family: 'JetBrains Mono', monospace;
}
.badge-green { background: #dcfce7; color: #16a34a; }
.badge-red   { background: #fee2e2; color: #dc2626; }
.badge-blue  { background: #dbeafe; color: #2563eb; }
.badge-amber { background: #fef3c7; color: #d97706; }
.badge-purple{ background: #ede9fe; color: #7c3aed; }

/* ── SKILL TAGS ── */
.tag-row { display: flex; flex-wrap: wrap; gap: 6px; margin-top: 0.5rem; }
.iq-tag {
    font-size: 0.72rem;
    padding: 3px 10px;
    border-radius: 4px;
    font-family: 'JetBrains Mono', monospace;
    font-weight: 500;
}
.iq-tag-match { background: #dcfce7; color: #16a34a; }
.iq-tag-miss  { background: #fee2e2; color: #dc2626; }

/* ── RATING ── */
.iq-rating {
    font-family: 'JetBrains Mono', monospace;
    font-size: 1.2rem;
    font-weight: 700;
    margin: 0.25rem 0;
}
.iq-rating-basic  { color: #dc2626; }
.iq-rating-mid    { color: #d97706; }
.iq-rating-top    { color: #16a34a; }

/* ── SUGGESTION ── */
.iq-suggestion {
    display: flex;
    gap: 0.75rem;
    padding: 0.75rem 0;
    border-bottom: 1px solid #f0f0eb;
    font-size: 0.88rem;
    color: #444;
    line-height: 1.5;
}
.iq-suggestion:last-child { border-bottom: none; }
.iq-suggestion-num {
    font-family: 'JetBrains Mono', monospace;
    font-size: 0.7rem;
    color: #2563eb;
    font-weight: 600;
    min-width: 20px;
    padding-top: 2px;
}

/* ── QUESTION CARD ── */
.iq-question-card {
    background: #ffffff;
    border: 1px solid #e5e5e0;
    border-top: 3px solid #2563eb;
    border-radius: 8px;
    padding: 1.5rem;
    margin-bottom: 1rem;
}
.iq-question-header {
    display: flex;
    justify-content: space-between;
    align-items: center;
    margin-bottom: 1rem;
}
.iq-question-text {
    font-size: 1rem;
    font-weight: 500;
    color: #1a1a1a;
    line-height: 1.6;
}

/* ── QA HISTORY ── */
.iq-qa {
    background: #ffffff;
    border: 1px solid #e5e5e0;
    border-radius: 8px;
    padding: 1.25rem 1.5rem;
    margin-bottom: 0.75rem;
}
.iq-qa-q {
    font-weight: 600;
    color: #1a1a1a;
    margin-bottom: 0.5rem;
    font-size: 0.95rem;
}
.iq-qa-a {
    color: #555;
    font-size: 0.88rem;
    margin-bottom: 0.75rem;
    line-height: 1.5;
    padding-left: 0.75rem;
    border-left: 2px solid #e5e5e0;
}
.iq-qa-fb {
    font-size: 0.82rem;
    color: #666;
    font-style: italic;
    margin-bottom: 0.5rem;
}
.iq-qa-score {
    font-family: 'JetBrains Mono', monospace;
    font-size: 0.78rem;
    color: #2563eb;
    font-weight: 600;
}

/* ── SUMMARY ── */
.iq-summary {
    background: #ffffff;
    border: 1px solid #e5e5e0;
    border-radius: 8px;
    padding: 2rem;
    text-align: center;
}
.iq-summary-title {
    font-size: 1.1rem;
    font-weight: 600;
    margin-bottom: 0.25rem;
}
.iq-summary-sub {
    font-size: 0.82rem;
    color: #888;
    margin-bottom: 1.5rem;
}

/* ── PROGRESS BAR ── */
.iq-progress-wrap {
    background: #f0f0eb;
    border-radius: 4px;
    height: 4px;
    margin-bottom: 1.5rem;
    overflow: hidden;
}
.iq-progress-bar {
    height: 4px;
    background: #2563eb;
    border-radius: 4px;
    transition: width 0.3s ease;
}

/* ── EMPTY STATE ── */
.iq-empty {
    color: #aaa;
    font-size: 0.82rem;
    padding: 0.5rem 0;
}

/* ── STREAMLIT OVERRIDES ── */
.stButton > button {
    background: #2563eb !important;
    color: #ffffff !important;
    font-family: 'Inter', sans-serif !important;
    font-size: 0.82rem !important;
    font-weight: 500 !important;
    border: none !important;
    border-radius: 6px !important;
    height: 38px !important;
    padding: 0 18px !important;
    width: auto !important;
    letter-spacing: 0 !important;
    text-transform: none !important;
}
.stButton > button:hover {
    background: #1d4ed8 !important;
}
.stTextArea textarea {
    background: #ffffff !important;
    border: 1px solid #e5e5e0 !important;
    border-radius: 6px !important;
    color: #1a1a1a !important;
    font-family: 'Inter', sans-serif !important;
    font-size: 0.9rem !important;
}
.stTextArea textarea:focus {
    border-color: #2563eb !important;
    box-shadow: 0 0 0 3px rgba(37,99,235,0.1) !important;
}
[data-testid="stFileUploader"] {
    background: #ffffff !important;
    border: 1px dashed #d0d0c8 !important;
    border-radius: 6px !important;
    padding: 0.75rem !important;
}
div[data-testid="stExpander"] {
    background: #fafaf8;
    border: 1px solid #e5e5e0 !important;
    border-radius: 6px !important;
}
.stRadio > div { gap: 1.5rem; }
.stRadio label { color: #444 !important; font-size: 0.88rem !important; }
</style>
""", unsafe_allow_html=True)


# ── NAV ──────────────────────────────────────────────
st.markdown("""
<div class="iq-nav">
    <div class="iq-logo">Interview<span>IQ</span></div>
    <div class="iq-nav-tag">local · mistral</div>
</div>
<div class="iq-main">
""", unsafe_allow_html=True)


# ----------------------------
# OLLAMA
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
        return str(data)
    except Exception as e:
        return f"REQUEST FAILED: {str(e)}"


def safe_parse_json(raw):
    cleaned = re.sub(r"```json|```", "", raw).strip()
    return json.loads(cleaned)

def clean_whitespace(text):
    return re.sub(r"\s+", " ", text).strip()

def truncate(text, limit=1200):
    return text[:limit] + "..." if len(text) > limit else text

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
    "resume": "",
    "jd": "",
    "ats_result": None,
    "score": None,
    "eligible": False,
    "matched_skills": [],
    "missing_skills": [],
    "rating": "",
    "rating_reason": "",
    "suggestions": [],
    "qa_log": [],
    "question": "",
    "waiting_answer": False,
    "interview_done": False,
    "consecutive_high_scores": 0,
    "current_category_index": 0,
}
for k, v in defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v


# ════════════════════════════════════════════════
# STEP 1 — RESUME
# ════════════════════════════════════════════════
st.markdown("""
<div class="iq-section">
    <div class="iq-section-num">Step 01</div>
    <div class="iq-section-title">Upload Resume</div>
</div>
""", unsafe_allow_html=True)

resume_file = st.file_uploader("Resume", type=["pdf", "docx"], label_visibility="collapsed")

if resume_file:
    raw = extract_pdf(resume_file) if resume_file.name.endswith(".pdf") else extract_docx(resume_file)
    st.session_state.resume = clean_whitespace(raw)
    st.success("Resume parsed successfully")
    with st.expander("Preview extracted text"):
        st.text(st.session_state.resume[:2000] + ("…" if len(st.session_state.resume) > 2000 else ""))

st.markdown('<hr class="iq-divider">', unsafe_allow_html=True)


# ════════════════════════════════════════════════
# STEP 2 — JOB DESCRIPTION
# ════════════════════════════════════════════════
st.markdown("""
<div class="iq-section">
    <div class="iq-section-num">Step 02</div>
    <div class="iq-section-title">Job Description</div>
</div>
""", unsafe_allow_html=True)

jd_method = st.radio("Method", ["Paste text", "Upload file"], horizontal=True, label_visibility="collapsed")
jd_text = ""

if jd_method == "Paste text":
    jd_text = st.text_area("JD", height=160, label_visibility="collapsed",
                           placeholder="Paste the full job description here…")
else:
    jd_file = st.file_uploader("JD File", type=["pdf", "docx"], key="jd_upload", label_visibility="collapsed")
    if jd_file:
        jd_text = extract_pdf(jd_file) if jd_file.name.endswith(".pdf") else extract_docx(jd_file)
        st.success("Job description extracted")
        with st.expander("Preview"):
            st.text(jd_text[:1500])

if jd_text:
    st.session_state.jd = clean_whitespace(jd_text)

st.markdown('<hr class="iq-divider">', unsafe_allow_html=True)


# ════════════════════════════════════════════════
# STEP 3 — ANALYSIS
# ════════════════════════════════════════════════
st.markdown("""
<div class="iq-section">
    <div class="iq-section-num">Step 03</div>
    <div class="iq-section-title">Resume Analysis</div>
</div>
""", unsafe_allow_html=True)

if st.session_state.resume and st.session_state.jd:

    if st.button("Run Analysis"):
        r = truncate(st.session_state.resume)
        j = truncate(st.session_state.jd)

        with st.spinner("Running ATS check…"):
            ats_raw = ask_ai(f"""Return ONLY valid JSON, no markdown, no backticks.

{{
  "score": <integer 0-100>,
  "matched_skills": [<list of strings>],
  "missing_skills": [<list of strings>],
  "eligibility": <true or false>
}}

Resume: {r}
Job Description: {j}""")

        with st.spinner("Rating resume…"):
            rating_raw = ask_ai(f"""Return ONLY valid JSON, no markdown, no backticks.

{{
  "rating": "<Basic | Intermediate | Top-Tier>",
  "reason": "<one sentence>"
}}

Resume: {r}""")

        with st.spinner("Generating suggestions…"):
            sug_raw = ask_ai(f"""Return ONLY valid JSON, no markdown, no backticks.

{{
  "suggestions": ["<suggestion 1>","<suggestion 2>","<suggestion 3>","<suggestion 4>","<suggestion 5>"]
}}

Resume: {r}
Job Description: {j}""")

        try:
            d = safe_parse_json(ats_raw)
            st.session_state.score          = float(d.get("score", 0))
            st.session_state.eligible       = d.get("eligibility", False)
            st.session_state.matched_skills = d.get("matched_skills", [])
            st.session_state.missing_skills = d.get("missing_skills", [])
        except:
            st.session_state.score          = 0
            st.session_state.eligible       = False
            st.session_state.matched_skills = []
            st.session_state.missing_skills = []
            st.error("ATS parse failed")
            st.code(ats_raw)

        try:
            d = safe_parse_json(rating_raw)
            st.session_state.rating        = d.get("rating", "")
            st.session_state.rating_reason = d.get("reason", "")
        except:
            st.session_state.rating        = ""
            st.session_state.rating_reason = ""

        try:
            d = safe_parse_json(sug_raw)
            st.session_state.suggestions = d.get("suggestions", [])
        except:
            st.session_state.suggestions = []

        st.session_state.ats_result = True

    if st.session_state.ats_result:

        col1, col2 = st.columns([1, 1])

        with col1:
            badge = "<span class='badge badge-green'>✓ Eligible</span>" if st.session_state.eligible \
                    else "<span class='badge badge-red'>✗ Not Eligible</span>"
            st.markdown(f"""
            <div class="iq-card">
                <div class="iq-meta">ATS Match Score</div>
                <div class="iq-score-wrap">
                    <span class="iq-score-num">{int(st.session_state.score) if st.session_state.score else 0}</span>
                    <span class="iq-score-den">/100</span>
                </div>
                {badge}
            </div>
            """, unsafe_allow_html=True)

        with col2:
            if st.session_state.rating:
                r = st.session_state.rating
                css = {"Basic": "iq-rating-basic", "Intermediate": "iq-rating-mid", "Top-Tier": "iq-rating-top"}.get(r, "")
                badge_css = {"Basic": "badge-red", "Intermediate": "badge-amber", "Top-Tier": "badge-green"}.get(r, "")
                st.markdown(f"""
                <div class="iq-card">
                    <div class="iq-meta">Resume Rating</div>
                    <div style="margin: 0.5rem 0;">
                        <span class="badge {badge_css}">{r}</span>
                    </div>
                    <div style="font-size:0.82rem;color:#666;margin-top:0.5rem;">{st.session_state.rating_reason}</div>
                </div>
                """, unsafe_allow_html=True)

        if st.session_state.matched_skills or st.session_state.missing_skills:
            st.markdown('<div class="iq-card">', unsafe_allow_html=True)
            if st.session_state.matched_skills:
                st.markdown('<div class="iq-meta">Matched Skills</div><div class="tag-row">'
                            + "".join(f'<span class="iq-tag iq-tag-match">{s}</span>' for s in st.session_state.matched_skills)
                            + '</div>', unsafe_allow_html=True)
            if st.session_state.missing_skills:
                st.markdown('<div class="iq-meta" style="margin-top:1rem;">Missing Skills</div><div class="tag-row">'
                            + "".join(f'<span class="iq-tag iq-tag-miss">{s}</span>' for s in st.session_state.missing_skills)
                            + '</div>', unsafe_allow_html=True)
            st.markdown('</div>', unsafe_allow_html=True)

        if st.session_state.suggestions:
            st.markdown('<div class="iq-card"><div class="iq-meta" style="margin-bottom:0.75rem;">Improvement Suggestions</div>', unsafe_allow_html=True)
            for i, s in enumerate(st.session_state.suggestions, 1):
                st.markdown(f'<div class="iq-suggestion"><span class="iq-suggestion-num">{i:02d}</span><span>{s}</span></div>', unsafe_allow_html=True)
            st.markdown('</div>', unsafe_allow_html=True)

else:
    st.markdown('<div class="iq-empty">Upload a resume and job description to run analysis.</div>', unsafe_allow_html=True)

st.markdown('<hr class="iq-divider">', unsafe_allow_html=True)


# ════════════════════════════════════════════════
# STEP 4 — INTERVIEW
# ════════════════════════════════════════════════
st.markdown("""
<div class="iq-section">
    <div class="iq-section-num">Step 04</div>
    <div class="iq-section-title">Interview Simulator</div>
</div>
""", unsafe_allow_html=True)

CATEGORIES = [
    "technical", "technical", "behavioral",
    "hr", "role specific", "technical",
    "behavioral", "role specific", "hr", "technical"
]
CATEGORY_BADGE = {
    "technical":    "badge-blue",
    "behavioral":   "badge-purple",
    "hr":           "badge-amber",
    "role specific":"badge-green",
}
MIN_Q       = 4
MAX_Q       = 10
STREAK_MIN  = 8
STREAK_SIZE = 3

SYSTEM_PROMPT = f"""You are a strict but fair interviewer conducting a real job interview.
Ask questions specific to the candidate's background and the role.
Do not repeat questions. Build on previous answers.

Resume: {truncate(st.session_state.resume, 600)}
Job Description: {truncate(st.session_state.jd, 600)}"""

if not st.session_state.eligible:
    st.markdown('<div class="iq-empty">Complete analysis and meet eligibility threshold to unlock interview.</div>', unsafe_allow_html=True)

elif st.session_state.interview_done:
    total, count, highs = 0, 0, 0
    for h in st.session_state.qa_log:
        try:
            n = float(re.search(r"(\d+(?:\.\d+)?)", h["score"]).group(1))
            total += n
            count += 1
            if n >= STREAK_MIN:
                highs += 1
        except:
            pass

    avg = round(total / count, 1) if count else 0
    early = st.session_state.consecutive_high_scores >= STREAK_SIZE and count < MAX_Q

    if avg >= 8:   perf, perf_badge = "Outstanding",        "badge-green"
    elif avg >= 6: perf, perf_badge = "Good",               "badge-blue"
    else:          perf, perf_badge = "Needs Improvement",  "badge-red"

    st.markdown(f"""
    <div class="iq-summary">
        <div class="iq-summary-title">Interview Complete</div>
        <div class="iq-summary-sub">{count} questions answered · {highs} high scores
        {"· Early completion — strong performance 🎯" if early else ""}</div>
        <div class="iq-meta">Average Score</div>
        <div class="iq-score-wrap" style="justify-content:center;">
            <span class="iq-score-num">{avg}</span>
            <span class="iq-score-den">/10</span>
        </div>
        <span class="badge {perf_badge}">{perf}</span>
    </div>
    """, unsafe_allow_html=True)

    st.write("")
    if st.button("Restart Interview"):
        for k in ["qa_log","question","waiting_answer","interview_done","consecutive_high_scores","current_category_index"]:
            st.session_state[k] = defaults[k]
        st.rerun()

else:
    q_num = len(st.session_state.qa_log) + 1
    pct   = int((q_num - 1) / MAX_Q * 100)

    st.markdown(f"""
    <div class="iq-progress-wrap">
        <div class="iq-progress-bar" style="width:{pct}%"></div>
    </div>
    """, unsafe_allow_html=True)

    if not st.session_state.waiting_answer:
        if st.button("Begin Interview"):
            with st.spinner("Preparing first question…"):
                cat = CATEGORIES[0]
                q   = ask_ai(f"""{SYSTEM_PROMPT}

Ask ONE {cat} interview question. Return ONLY the question, no preamble.""")
                st.session_state.question       = q
                st.session_state.waiting_answer = True
                st.rerun()

    if st.session_state.waiting_answer and st.session_state.question:
        cat       = CATEGORIES[min(st.session_state.current_category_index, MAX_Q - 1)]
        badge_css = CATEGORY_BADGE.get(cat, "badge-blue")

        st.markdown(f"""
        <div class="iq-question-card">
            <div class="iq-question-header">
                <span class="iq-meta">Question {q_num}</span>
                <span class="badge {badge_css}">{cat}</span>
            </div>
            <div class="iq-question-text">{st.session_state.question}</div>
        </div>
        """, unsafe_allow_html=True)

        answer = st.text_area("Answer", placeholder="Type your answer here…",
                              height=140, key=f"ans_{q_num}", label_visibility="collapsed")

        c1, c2 = st.columns([1, 6])
        with c1:
            submit = st.button("Submit")
        with c2:
            end = st.button("End Interview")

        if end:
            st.session_state.interview_done = True
            st.rerun()

        if submit and answer.strip():
            with st.spinner("Evaluating…"):
                is_last    = q_num >= MAX_Q
                next_idx   = st.session_state.current_category_index + 1
                next_cat   = CATEGORIES[min(next_idx, MAX_Q - 1)]

                if is_last:
                    instruction = "Give feedback in 2-3 lines and a score out of 10. Do NOT ask another question."
                else:
                    instruction = f"Give feedback in 2-3 lines, a score out of 10, then ask one {next_cat} question."

                fb_prompt = f"""Question: {st.session_state.question}
Candidate Answer: {answer}

{instruction}

Format:
Feedback: ...
Score: X/10
{"Next Question: ..." if not is_last else ""}"""

                response = ask_ai(fb_prompt)

            feedback, score_text, next_q = "", "", ""

            if "Feedback:" in response:
                feedback = response.split("Feedback:")[1].split("Score:")[0].strip()
            else:
                feedback = response.split("\n")[0]

            sm = re.search(r"[Ss]core[:\s]+(\d+(?:\.\d+)?)\s*/\s*10", response)
            score_text = sm.group(0) if sm else "Score not parsed"

            try:
                numeric = float(re.search(r"(\d+(?:\.\d+)?)", score_text).group(1))
            except:
                numeric = 0

            if numeric >= STREAK_MIN:
                st.session_state.consecutive_high_scores += 1
            else:
                st.session_state.consecutive_high_scores = 0

            if not is_last:
                lines  = response.strip().split("\n")
                next_q = lines[-1].strip() if lines else "Tell me about a challenge you faced."

            st.session_state.qa_log.append({
                "question": st.session_state.question,
                "answer":   answer,
                "feedback": feedback,
                "score":    score_text,
                "category": cat,
            })

            st.session_state.current_category_index = next_idx
            streak_done = st.session_state.consecutive_high_scores >= STREAK_SIZE and q_num >= MIN_Q

            if is_last or streak_done:
                st.session_state.interview_done = True
                st.session_state.waiting_answer = False
            else:
                st.session_state.question = next_q

            st.rerun()

st.markdown('<hr class="iq-divider">', unsafe_allow_html=True)


# ════════════════════════════════════════════════
# HISTORY
# ════════════════════════════════════════════════
if st.session_state.qa_log:
    st.markdown("""
    <div class="iq-section">
        <div class="iq-section-num">Session Log</div>
        <div class="iq-section-title">Interview History</div>
    </div>
    """, unsafe_allow_html=True)

    for i, h in enumerate(st.session_state.qa_log, 1):
        cat       = h.get("category", "technical")
        badge_css = CATEGORY_BADGE.get(cat, "badge-blue")
        st.markdown(f"""
        <div class="iq-qa">
            <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:0.75rem;">
                <span style="font-size:0.72rem;color:#888;font-family:'JetBrains Mono',monospace;">Q{i}</span>
                <span class="badge {badge_css}">{cat}</span>
            </div>
            <div class="iq-qa-q">{h['question']}</div>
            <div class="iq-qa-a">{h['answer']}</div>
            <div class="iq-qa-fb">{h['feedback']}</div>
            <div class="iq-qa-score">{h['score']}</div>
        </div>
        """, unsafe_allow_html=True)

st.markdown('</div>', unsafe_allow_html=True)