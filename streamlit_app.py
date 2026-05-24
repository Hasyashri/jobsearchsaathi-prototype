from pathlib import Path
import sys
import csv
from datetime import datetime
import pdfplumber
import streamlit as st

APP_DIR = Path(__file__).resolve().parent / "app"
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

from readiness_engine import analyze, create_docx

GOOGLE_FEEDBACK_FORM_URL = "https://forms.gle/nxQsaEc1t8RAvwyb8"


st.set_page_config(page_title="JobSearchSaathi", page_icon="JS", layout="wide", initial_sidebar_state="collapsed")

st.markdown("""
<style>
#MainMenu, header, footer, [data-testid="stSidebar"] {display:none !important;}
.stDeployButton {display:none !important;}
:root{--navy:#0f172a;--blue:#2563eb;--muted:#64748b;--line:#e2e8f0;--bg:#f7f9fc;--green:#16a34a;--orange:#d97706;--red:#dc2626;}
html,body,[data-testid="stAppViewContainer"]{background:var(--bg);} .block-container{max-width:1180px;padding-top:1.1rem;padding-bottom:2rem;}
*{font-family:Inter,Segoe UI,system-ui,-apple-system,sans-serif;}
.hero{background:linear-gradient(135deg,#0f172a,#1d4ed8);color:white;padding:24px 28px;border-radius:24px;box-shadow:0 18px 40px rgba(15,23,42,.16);margin-bottom:18px;}
.hero h1{font-size:2rem;line-height:1.1;margin:0;font-weight:850;letter-spacing:-.04em}.hero p{margin:.5rem 0 0;color:#dbeafe;max-width:760px;font-size:1rem}.tag{display:inline-block;margin-top:12px;border:1px solid rgba(255,255,255,.28);border-radius:999px;padding:6px 11px;color:#e0f2fe;font-size:.78rem;font-weight:700}
.card{background:white;border:1px solid var(--line);border-radius:18px;padding:18px 20px;margin-bottom:14px;box-shadow:0 10px 26px rgba(15,23,42,.045)}
.card h3{margin:0 0 10px;color:var(--navy);font-size:1.03rem}.small{color:var(--muted);font-size:.88rem;line-height:1.45}.label{font-size:.72rem;text-transform:uppercase;letter-spacing:.09em;color:#64748b;font-weight:850;margin-bottom:5px}.route{font-size:1.65rem;font-weight:900;letter-spacing:-.04em;color:var(--navy)}.reason{color:#334155;font-size:.96rem;line-height:1.5}.score{font-size:2.5rem;font-weight:900;letter-spacing:-.05em;color:#0f172a;line-height:1}.bar{height:10px;background:#e5e7eb;border-radius:999px;overflow:hidden;margin-top:10px}.fill{height:100%;border-radius:999px}.grid3{display:grid;grid-template-columns:repeat(3,1fr);gap:12px}.grid2{display:grid;grid-template-columns:repeat(2,1fr);gap:12px}.mini{background:#f8fafc;border:1px solid #e2e8f0;border-radius:14px;padding:13px}.mini b{display:block;color:#0f172a;font-size:1.1rem}.mini span{color:#64748b;font-size:.78rem}.pillwrap{display:flex;flex-wrap:wrap;gap:7px;margin-top:8px}.pill{border-radius:999px;padding:5px 10px;font-size:.8rem;font-weight:700}.good{background:#dcfce7;color:#166534;border:1px solid #bbf7d0}.bad{background:#fee2e2;color:#991b1b;border:1px solid #fecaca}.warn{background:#fef3c7;color:#92400e;border:1px solid #fde68a}.blue{background:#dbeafe;color:#1e40af;border:1px solid #bfdbfe}.resume{border:1px solid #cbd5e1;border-radius:16px;padding:22px;background:#fff}.rname{text-align:center;font-weight:900;color:#0f172a;font-size:1.4rem}.rcontact{text-align:center;color:#64748b;font-size:.85rem;margin-bottom:14px}.rhead{font-size:.82rem;font-weight:900;letter-spacing:.08em;color:#0f172a;border-bottom:1px solid #cbd5e1;padding-bottom:4px;margin-top:16px}.rtext{color:#1f2937;font-size:.92rem;line-height:1.55}ul{margin-top:8px;padding-left:1.25rem}li{margin-bottom:6px;line-height:1.45}.stButton>button,.stDownloadButton>button{border-radius:12px;font-weight:800;padding:.65rem 1rem;border:0}.stButton>button{background:#2563eb;color:white}.stDownloadButton>button{background:#0f172a;color:white}textarea{border-radius:14px!important}hr{border:0;border-top:1px solid #e2e8f0;margin:16px 0}@media(max-width:760px){.grid3,.grid2{grid-template-columns:1fr}.hero h1{font-size:1.55rem}}

.feedback-banner{background:#ecfdf5;border:1px solid #bbf7d0;border-radius:18px;padding:16px 18px;margin:12px 0 16px;display:flex;gap:14px;align-items:center;justify-content:space-between;box-shadow:0 10px 24px rgba(22,163,74,.08)}
.feedback-banner h3{margin:0;color:#14532d;font-size:1rem}.feedback-banner p{margin:4px 0 0;color:#166534;font-size:.9rem;line-height:1.35}.feedback-btn{display:inline-block;background:#16a34a;color:white!important;text-decoration:none;font-weight:900;border-radius:12px;padding:12px 16px;white-space:nowrap}.feedback-btn:hover{background:#15803d;color:white!important}.feedback-mini{background:#fff7ed;border:1px solid #fed7aa;border-radius:14px;padding:12px;margin:10px 0}.feedback-mini b{color:#9a3412}.feedback-mini a{font-weight:900;color:#ea580c;text-decoration:none}
@media(max-width:760px){.feedback-banner{display:block}.feedback-btn{display:block;text-align:center;margin-top:12px}}

</style>
""", unsafe_allow_html=True)


def read_pdf(file):
    if not file:
        return ""
    try:
        with pdfplumber.open(file) as pdf:
            return "\n".join(page.extract_text() or "" for page in pdf.pages).strip()
    except Exception:
        return ""


def color(score):
    return "#16a34a" if score >= 70 else "#d97706" if score >= 45 else "#dc2626"


def pills(items, klass="good", empty="None detected"):
    if not items:
        return f'<div class="small">{empty}</div>'
    return '<div class="pillwrap">' + ''.join(f'<span class="pill {klass}">{str(x).title()}</span>' for x in items[:12]) + '</div>'


def score_card(title, value, note=""):
    return f'<div class="mini"><b>{value}</b><span>{title}</span><div class="small">{note}</div></div>'


def render_google_feedback_cta(location="top"):
    # Normal HTML anchor is used so the feedback link is visible even if st.link_button does not render in some environments.
    st.markdown(
        f"""
<div class="feedback-banner">
  <div>
    <h3>Tested the prototype? Please share 1-minute feedback</h3>
    <p>Your feedback helps validate whether JobSearchSaathi gives a clear, useful, and trustworthy readiness decision.</p>
  </div>
  <a class="feedback-btn" href="{GOOGLE_FEEDBACK_FORM_URL}" target="_blank" rel="noopener noreferrer">Open Feedback Form -&gt;</a>
</div>
""",
        unsafe_allow_html=True,
    )



def _safe_feedback_text(value, limit=140):
    text = str(value or "").strip().replace("<", "").replace(">", "")
    if len(text) > limit:
        text = text[:limit].rstrip() + "..."
    return text


def load_feedback_rows(limit=50):
    feedback_path = Path(__file__).resolve().parent / "data" / "feedback.csv"
    if not feedback_path.exists():
        return []
    try:
        with feedback_path.open("r", newline="", encoding="utf-8") as f:
            rows = list(csv.DictReader(f))
        return rows[-limit:]
    except Exception:
        return []


def render_feedback_summary():
    rows = load_feedback_rows()
    if not rows:
        st.markdown("""
<div class="card"><h3>Prototype validation</h3>
<div class="small">No feedback submitted yet. Ask testers to use the feedback form. Responses will be saved in <b>data/feedback.csv</b> and this section will update automatically.</div>
</div>
""", unsafe_allow_html=True)
        return

    def avg(field):
        vals = []
        for row in rows:
            try:
                vals.append(float(row.get(field, 0)))
            except Exception:
                pass
        return round(sum(vals) / len(vals), 1) if vals else "-"

    # Count tester types and decisions for a simple validation snapshot.
    user_counts = {}
    decision_counts = {}
    for row in rows:
        user_type = _safe_feedback_text(row.get("user_type"), 35) or "Unknown"
        decision = _safe_feedback_text(row.get("decision"), 35) or "No result"
        user_counts[user_type] = user_counts.get(user_type, 0) + 1
        decision_counts[decision] = decision_counts.get(decision, 0) + 1

    def top_counts(counts, klass="blue"):
        if not counts:
            return '<div class="small">No data yet</div>'
        ordered = sorted(counts.items(), key=lambda x: x[1], reverse=True)[:6]
        return '<div class="pillwrap">' + ''.join(f'<span class="pill {klass}">{k}: {v}</span>' for k, v in ordered) + '</div>'

    # Show only comments the user allowed, but fall back to recent anonymous comments for local demos.
    public_rows = [r for r in rows if str(r.get("show_public", "")).lower() in ["yes", "true", "1"]]
    quote_rows = list(reversed(public_rows or rows))[:4]
    quote_cards = ""
    for row in quote_rows:
        useful = _safe_feedback_text(row.get("most_useful"), 160)
        improve = _safe_feedback_text(row.get("improve_next"), 160)
        felt = _safe_feedback_text(row.get("felt"), 40)
        user_type = _safe_feedback_text(row.get("user_type"), 50)
        quote = useful or improve or "Feedback submitted."
        quote_cards += f"""
        <div class="mini">
            <b style="font-size:.95rem">{felt}</b><span>{user_type}</span>
            <div class="small" style="margin-top:6px">“{quote}”</div>
        </div>
        """

    st.markdown(f"""
<div class="card"><h3>Prototype validation</h3>
<div class="small">Live feedback from testers. Use this section as a competition screenshot to show early validation without overclaiming results.</div>
<div class="grid3" style="margin-top:12px">
  <div class="mini"><b>{len(rows)}</b><span>Responses collected</span></div>
  <div class="mini"><b>{avg('useful_score')}/5</b><span>Average usefulness</span></div>
  <div class="mini"><b>{avg('trust_score')}/5</b><span>Average trust</span></div>
</div>
<div class="grid3" style="margin-top:12px">
  <div class="mini"><b>{avg('clarity_score')}/5</b><span>Average clarity</span></div>
  <div class="mini"><b>{len(user_counts)}</b><span>Tester groups</span></div>
  <div class="mini"><b>{len(decision_counts)}</b><span>Decision types tested</span></div>
</div>
<hr>
<div class="label">Who tested it?</div>
{top_counts(user_counts, 'blue')}
<div class="label" style="margin-top:12px">What results were tested?</div>
{top_counts(decision_counts, 'warn')}
<div class="label" style="margin-top:12px">Latest tester comments</div>
<div class="grid2" style="margin-top:8px">{quote_cards}</div>
<div class="small" style="margin-top:10px">All feedback is stored locally in <b>data/feedback.csv</b>. Do not treat this as scientific validation; it is early prototype feedback.</div>
</div>
""", unsafe_allow_html=True)

    # CSV export for the project owner.
    feedback_path = Path(__file__).resolve().parent / "data" / "feedback.csv"
    if feedback_path.exists():
        st.download_button(
            "Download feedback CSV",
            data=feedback_path.read_bytes(),
            file_name="jobsearchsaathi_feedback.csv",
            mime="text/csv",
            use_container_width=True,
        )

def action_cards(next_steps):
    if not next_steps:
        return ""
    items = next_steps.get("items", [])[:3]
    html = '<div class="card"><h3>{}</h3><div class="small">{}</div><div class="grid3" style="margin-top:12px">'.format(next_steps.get("kind", "Next step"), next_steps.get("intro", ""))
    for it in items:
        title = it.get("title", "Resource")
        source = it.get("provider", it.get("source", ""))
        why = it.get("why", "")
        url = it.get("url", "#")
        html += '<div class="mini"><b style="font-size:.95rem">{}</b><span>{}</span><div class="small" style="margin-top:6px">{}</div><a href="{}" target="_blank" style="display:inline-block;margin-top:8px;font-weight:800;color:#2563eb;text-decoration:none">Open link →</a></div>'.format(title, source, why, url)
    html += '</div><div class="small" style="margin-top:10px">Check dates, eligibility, fees, location, and whether the opportunity is still active before applying.</div></div>'
    return html




def render_feedback_form(location_key="main"):
    st.markdown('<div class="card"><h3>Share feedback</h3><div class="small">This is a rapid prototype. Your feedback helps us test if the result is useful, clear, and trustworthy. Feedback is saved locally in <b>data/feedback.csv</b>.</div></div>', unsafe_allow_html=True)
    with st.form(f"feedback_form_{location_key}", clear_on_submit=True):
        f1, f2, f3 = st.columns(3)
        with f1:
            useful = st.slider("Useful?", 1, 5, 4, key=f"useful_{location_key}")
        with f2:
            clear = st.slider("Clear?", 1, 5, 4, key=f"clear_{location_key}")
        with f3:
            trust = st.slider("Trust?", 1, 5, 3, key=f"trust_{location_key}")
        user_type = st.selectbox("You are a...", ["Newcomer", "New grad", "Career changer", "Experienced worker", "Career advisor", "Other"], key=f"user_type_{location_key}")
        felt = st.selectbox("How did it make you feel?", ["Clearer", "Motivated", "Confused", "Discouraged", "Surprised", "Other"], key=f"felt_{location_key}")
        useful_text = st.text_area("What was useful?", height=70, key=f"useful_text_{location_key}")
        dislike_text = st.text_area("What felt wrong or missing?", height=70, key=f"dislike_{location_key}")
        improve_text = st.text_area("What should improve next?", height=70, key=f"improve_{location_key}")
        show_public = st.checkbox("Allow my comment to be shown anonymously on the prototype page", value=True, key=f"public_{location_key}")
        submitted = st.form_submit_button("Submit feedback", use_container_width=True)
        if submitted:
            feedback_dir = Path(__file__).resolve().parent / "data"
            feedback_dir.mkdir(exist_ok=True)
            feedback_path = feedback_dir / "feedback.csv"
            row = {
                "timestamp": datetime.now().isoformat(timespec="seconds"),
                "decision": (st.session_state.result or {}).get("decision", {}).get("label", "No result"),
                "candidate_context": (st.session_state.result or {}).get("candidate_context", {}).get("label", "No context"),
                "user_type": user_type,
                "useful_score": useful,
                "clarity_score": clear,
                "trust_score": trust,
                "felt": felt,
                "most_useful": useful_text,
                "dislike_or_wrong": dislike_text,
                "improve_next": improve_text,
                "show_public": "yes" if show_public else "no",
                "form_location": location_key,
            }
            write_header = not feedback_path.exists()
            with feedback_path.open("a", newline="", encoding="utf-8") as f:
                writer = csv.DictWriter(f, fieldnames=list(row.keys()))
                if write_header:
                    writer.writeheader()
                writer.writerow(row)
            st.session_state.feedback_saved = True
            st.rerun()

st.markdown("""
<div class="hero">
  <h1>JobSearchSaathi</h1>
  <p>A simple career-readiness checker: see if you are apply-ready, missing skills, missing proof, or only need resume optimization — then get the right next step.</p>
  <span class="tag">Honest diagnosis • Safe resume draft • No fake claims</span>
</div>
""", unsafe_allow_html=True)

# Keep feedback visible but not repeated: one compact button near the top.
st.markdown('<div class="card"><div class="grid2"><div><h3>Testing this prototype?</h3><div class="small">After you check one resume and job posting, please share 1-minute feedback. Your feedback helps improve the next version.</div></div><div style="display:flex;align-items:center;justify-content:flex-end"><a class="feedback-btn" href="https://forms.gle/nxQsaEc1t8RAvwyb8" target="_blank" rel="noopener noreferrer">Give Feedback -&gt;</a></div></div></div>', unsafe_allow_html=True)

if "result" not in st.session_state:
    st.session_state.result = None
if "feedback_saved" not in st.session_state:
    st.session_state.feedback_saved = False
if st.session_state.feedback_saved:
    st.success("Thank you — feedback saved locally and the feedback summary has been updated.")
    st.session_state.feedback_saved = False

with st.expander("Prototype feedback collected so far", expanded=False):
    render_feedback_summary()

left, right = st.columns([0.95, 1.05], gap="large")

with left:
    st.markdown('<div class="card"><h3>1. Add resume and target job</h3><div class="small">The app checks only visible evidence. Missing items become gaps, not fake resume claims.</div></div>', unsafe_allow_html=True)
    name = st.text_input("Candidate name", value="Candidate Name")
    goal = st.selectbox("Goal", ["Apply now", "Improve resume first", "Career change", "Build experience", "Promotion / higher role"])
    role = st.selectbox("Target role", ["Auto-detect", "Data Analyst", "IT Support", "Business Analyst", "Project Coordinator", "Customer Service", "Insurance", "AI / ML Scientist", "Software Developer", "General"])
    upload = st.file_uploader("Resume PDF optional", type=["pdf"])
    default_resume = read_pdf(upload)
    resume_text = st.text_area("Resume text", value=default_resume, height=210, placeholder="Paste resume text here...")
    jd_text = st.text_area("Target job description", height=210, placeholder="Paste job posting here...")
    if st.button("Check readiness", use_container_width=True):
        if len(resume_text.strip()) < 30 or len(jd_text.strip()) < 30:
            st.error("Please add both resume text and job description.")
        else:
            st.session_state.result = analyze(resume_text, jd_text, goal=goal, selected_role=role, name=name)

with right:
    r = st.session_state.result
    if not r:
        st.markdown("""
<div class="card"><h3>What this MVP answers</h3>
<div class="grid2">
  <div class="mini"><b>Apply Ready?</b><span>Clear route, not vague advice</span></div>
  <div class="mini"><b>Main Gap</b><span>Skill, proof, local, or resume</span></div>
  <div class="mini"><b>Safe Resume</b><span>Uses only visible evidence</span></div>
  <div class="mini"><b>Next Action</b><span>One practical step</span></div>
</div></div>
<div class="card"><h3>Simple promise</h3><div class="reason">The app does not guess experience. If a job requires something that is not visible in the resume, it marks it as a gap.</div></div>
""", unsafe_allow_html=True)
    else:
        d = r["decision"]
        s = r["scores"]
        res = r["resume"]
        readiness = s["readiness"]
        st.markdown(f"""
<div class="card">
  <div class="label">Decision</div>
  <div class="route">{d['label']}</div>
  <div class="reason"><b>{d['status']}</b><br>{d['why']}</div>
  <div class="bar"><div class="fill" style="width:{max(3, min(100, readiness))}%; background:{color(readiness)}"></div></div>
</div>
""", unsafe_allow_html=True)
        st.markdown('<div class="card"><div class="grid3">' +
                    score_card("Readiness", f"{s['readiness']}%") +
                    score_card("Skill Match", f"{s['skill_match']}%") +
                    score_card("Proof Strength", f"{s['proof_strength']}%") +
                    '</div></div>', unsafe_allow_html=True)
        st.markdown(f"""
<div class="card"><h3>Main gap</h3>
<div class="reason"><b>{d['gap']}</b><br>{d['action']}</div></div>
""", unsafe_allow_html=True)
        ctx = r.get("candidate_context", {"label": "General job seeker", "summary": ""})
        st.markdown(f"""
<div class="card"><h3>Candidate situation</h3>
<div class="reason"><b>{ctx.get('label', 'General job seeker')}</b><br>{ctx.get('summary', '')}</div></div>
""", unsafe_allow_html=True)
        st.markdown(action_cards(r.get("next_steps")), unsafe_allow_html=True)
        a,b = st.columns(2)
        with a:
            st.markdown('<div class="card"><h3>Visible match</h3>' + pills(r["matched_skills"], "good", "No core skills visible yet") + '</div>', unsafe_allow_html=True)
        with b:
            st.markdown('<div class="card"><h3>Missing / not visible</h3>' + pills(r["missing_skills"], "bad", "No major missing skills") + '</div>', unsafe_allow_html=True)

        tabs = st.tabs(["Resume", "Interview", "Evidence"])
        with tabs[0]:
            st.markdown(f"""
<div class="resume">
  <div class="rname">{res['name']}</div>
  <div class="rcontact">City, Province | email@example.com | LinkedIn | Phone</div>
  <div class="rhead">PROFESSIONAL SUMMARY</div>
  <div class="rtext">{res['summary']}</div>
  <div class="rhead">CORE SKILLS</div>
  <div class="rtext">{' · '.join([x.title() for x in res['skills']])}</div>
  <div class="rhead">EXPERIENCE & PROJECTS</div>
  <ul>{''.join(f'<li>{b}</li>' for b in res['bullets'])}</ul>
</div>
""", unsafe_allow_html=True)
            st.download_button("Download resume DOCX", data=create_docx(res), file_name="JobSearchSaathi_resume_draft.docx", mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
        with tabs[1]:
            for item in r["interview"]:
                st.markdown(f'<div class="card"><h3>{item["question"]}</h3><div class="reason">{item["answer"]}</div></div>', unsafe_allow_html=True)
        with tabs[2]:
            p = r["profile"]
            st.markdown('<div class="card"><h3>Evidence signals</h3><div class="grid3">' +
                        score_card("Work visible", "Yes" if p["has_work"] else "No") +
                        score_card("Project visible", "Yes" if p["has_project"] else "No") +
                        score_card("Local proof", "Yes" if p["has_local"] else "No") +
                        score_card("Metrics", "Yes" if p["has_metrics"] else "No") +
                        score_card("Resume words", str(p["word_count"])) +
                        score_card("Usable bullets", str(p["bullet_count"])) +
                        '</div></div>', unsafe_allow_html=True)



# One clean feedback section at the bottom. Keep this as the only full feedback form.
st.markdown("---")
st.markdown('<div class="card"><h3>Share feedback after testing</h3><div class="small">Use either the quick Google Form or the in-app form below. This section appears once to avoid clutter.</div><div style="margin-top:10px"><a class="feedback-btn" href="https://forms.gle/nxQsaEc1t8RAvwyb8" target="_blank" rel="noopener noreferrer">Open Google Feedback Form -&gt;</a></div></div>', unsafe_allow_html=True)
render_feedback_form("bottom")
