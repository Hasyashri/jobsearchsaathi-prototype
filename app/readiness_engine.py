"""JobSearchSaathi readiness engine.
Simple, conservative, deterministic. No hallucinated resume claims.
"""
from __future__ import annotations

import io
import re
from dataclasses import dataclass
from difflib import SequenceMatcher
from typing import Dict, List, Tuple

from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

ROLE_SKILLS: Dict[str, Dict[str, List[str]]] = {
    "Data Analyst": {
        "core": ["excel", "sql", "power bi", "tableau", "python", "data cleaning", "dashboard", "reporting", "kpi", "analysis", "statistics"],
        "proof": ["dashboard", "report", "dataset", "insight", "visualization", "query", "cleaned", "analyzed", "power bi", "excel", "sql"],
    },
    "IT Support": {
        "core": ["troubleshooting", "windows", "office 365", "active directory", "ticketing", "vpn", "hardware", "software", "printer", "network", "customer support"],
        "proof": ["ticket", "resolved", "troubleshoot", "configured", "installed", "support", "helpdesk", "user", "device", "printer", "vpn"],
    },
    "Business Analyst": {
        "core": ["requirements", "stakeholder", "process mapping", "documentation", "uat", "sql", "excel", "reporting", "workflow", "business analysis"],
        "proof": ["requirements", "stakeholder", "process", "documented", "workflow", "uat", "analysis", "report", "meeting"],
    },
    "Project Coordinator": {
        "core": ["coordination", "schedule", "stakeholder", "documentation", "tracking", "communication", "risk", "timeline", "jira", "ms project", "reporting"],
        "proof": ["coordinated", "tracked", "scheduled", "organized", "timeline", "status", "stakeholder", "meeting", "follow up"],
    },
    "Customer Service": {
        "core": ["customer service", "communication", "problem solving", "call handling", "crm", "data entry", "conflict resolution", "sales", "support"],
        "proof": ["customer", "client", "call", "resolved", "handled", "service", "support", "inquiry", "complaint", "crm"],
    },
    "Insurance": {
        "core": ["customer service", "sales", "insurance", "policy", "quote", "crm", "communication", "compliance", "rib o", "ribo", "claims"],
        "proof": ["customer", "sales", "policy", "quote", "insurance", "client", "compliance", "license", "ribo"],
    },
    "AI / ML Scientist": {
        "core": ["machine learning", "artificial intelligence", "computer vision", "python", "pytorch", "tensorflow", "opencv", "model training", "model evaluation", "validation", "deployment", "mlops", "data pipeline", "etl", "api", "monitoring", "drift", "predictive model", "anomaly detection", "forecasting", "data science", "statistics"],
        "proof": ["machine learning", "computer vision", "python", "model", "trained", "validated", "deployed", "pipeline", "mlops", "prediction", "forecast", "tensorflow", "pytorch", "opencv", "api", "etl", "experiment"],
    },
    "Software Developer": {
        "core": ["python", "javascript", "react", "api", "git", "sql", "testing", "debugging", "frontend", "backend", "database"],
        "proof": ["built", "developed", "api", "react", "python", "github", "deployed", "tested", "database", "application"],
    },
    "General": {
        "core": ["communication", "teamwork", "customer service", "excel", "documentation", "problem solving", "organization", "reporting"],
        "proof": ["supported", "handled", "coordinated", "documented", "reported", "resolved", "organized", "improved"],
    },
}

ROLE_ALIASES = {
    "data": "Data Analyst", "analyst": "Data Analyst", "dashboard": "Data Analyst", "power bi": "Data Analyst", "sql": "Data Analyst",
    "helpdesk": "IT Support", "help desk": "IT Support", "it support": "IT Support", "technical support": "IT Support", "office 365": "IT Support",
    "business analyst": "Business Analyst", "requirements": "Business Analyst", "uat": "Business Analyst",
    "project coordinator": "Project Coordinator", "coordinator": "Project Coordinator", "pmp": "Project Coordinator",
    "customer service": "Customer Service", "call center": "Customer Service", "retail": "Customer Service",
    "insurance": "Insurance", "ribo": "Insurance", "broker": "Insurance",
    "applied machine learning": "AI / ML Scientist", "machine learning": "AI / ML Scientist", "artificial intelligence": "AI / ML Scientist", "computer vision": "AI / ML Scientist", "mlops": "AI / ML Scientist", "predictive model": "AI / ML Scientist", "predictive models": "AI / ML Scientist", "model training": "AI / ML Scientist", "model deployment": "AI / ML Scientist", "anomaly detection": "AI / ML Scientist", "forecasting": "AI / ML Scientist", "pytorch": "AI / ML Scientist", "tensorflow": "AI / ML Scientist", "opencv": "AI / ML Scientist", "bioinformatics": "AI / ML Scientist",
    "developer": "Software Developer", "software": "Software Developer", "react": "Software Developer", "javascript": "Software Developer",
}

TRANSFERABLE = [
    "communication", "customer service", "documentation", "problem solving", "teamwork", "training", "reporting", "coordination", "data entry", "excel"
]

CONTACT_PATTERNS = [r"@", r"linkedin", r"github", r"phone", r"email", r"\+?\d[\d\s().-]{7,}", r"www\."]
HEADING_PATTERNS = ["summary", "profile", "professional summary", "professional highlights", "highlights", "skills", "experience", "work experience", "professional experience", "education", "certification", "certifications", "projects", "contact", "objective", "references", "languages", "additional information"]
ACTION_WORDS = ["managed", "led", "created", "built", "developed", "analyzed", "supported", "handled", "resolved", "coordinated", "improved", "prepared", "documented", "trained", "reported", "configured", "installed", "assisted", "served", "maintained", "delivered", "processed", "identified", "used"]
LOCAL_WORDS = ["canada", "canadian", "ontario", "toronto", "kitchener", "waterloo", "cambridge", "conestoga", "employment ontario", "volunteer", "co-op", "coop", "internship"]
FOREIGN_WORDS = ["india", "indian", "gujarat", "ahmedabad", "mumbai", "delhi", "pune", "bangalore", "surat", "vadodara", "pakistan", "philippines", "uae", "dubai", "qatar", "saudi", "nigeria", "china", "international", "overseas", "foreign"]
EDUCATION_WORDS = ["student", "graduate", "new grad", "college", "university", "diploma", "degree", "bachelor", "master", "postgraduate", "conestoga", "course", "capstone"]
WORK_WORDS = ["experience", "worked", "role", "company", "employer", "assistant", "analyst", "support", "specialist", "coordinator", "manager", "representative", "technician", "intern", "volunteer", "freelance"]
PROJECT_WORDS = ["project", "portfolio", "capstone", "github", "dashboard", "case study", "prototype", "built", "developed"]
CERT_WORDS = ["certificate", "certification", "certified", "diploma", "degree", "license", "licensed", "ribo", "pmp", "ibm", "microsoft"]


def norm(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").lower()).strip()


def contains_term(text: str, term: str) -> bool:
    t = norm(text)
    term_n = norm(term)
    if not term_n:
        return False
    if term_n in t:
        return True
    # light fuzzy fallback for multi-word/variant terms
    if len(term_n) >= 6:
        tokens = set(re.findall(r"[a-z0-9+#.]+", t))
        if term_n in tokens:
            return True
        for token in tokens:
            if abs(len(token) - len(term_n)) <= 2 and SequenceMatcher(None, token, term_n).ratio() >= 0.88:
                return True
    return False


def infer_role(jd: str, selected: str = "Auto-detect") -> str:
    if selected and selected != "Auto-detect":
        return selected
    jd_l = norm(jd)

    # Specialized roles must win over generic transferable terms.
    # Example: an Applied ML/Computer Vision JD also contains words like
    # stakeholder, documentation, reporting and communication. Those generic
    # terms must not make the app classify it as Business Analyst.
    ml_signals = [
        "applied machine learning", "machine learning", "artificial intelligence",
        "computer vision", "mlops", "model training", "model evaluation",
        "predictive model", "predictive models", "anomaly detection", "forecasting",
        "pytorch", "tensorflow", "opencv", "bioinformatics", "data science"
    ]
    if sum(1 for x in ml_signals if x in jd_l) >= 2:
        return "AI / ML Scientist"

    counts: Dict[str, int] = {role: 0 for role in ROLE_SKILLS}
    for key, role in ROLE_ALIASES.items():
        if key in jd_l:
            counts[role] += 4 if role == "AI / ML Scientist" else 3
    for role, data in ROLE_SKILLS.items():
        counts[role] += sum(1 for s in data["core"] if contains_term(jd_l, s))
    best = max(counts, key=counts.get)
    return best if counts[best] > 0 else "General"


def jd_skill_list(jd: str, role: str) -> List[str]:
    base = ROLE_SKILLS.get(role, ROLE_SKILLS["General"])["core"][:]
    jd_l = norm(jd)
    found = [s for s in base if contains_term(jd_l, s)]
    # if JD is sparse, still use role essentials
    skills = found if len(found) >= 4 else base[:8]
    # add transferable skills actually mentioned
    for s in TRANSFERABLE:
        if contains_term(jd_l, s) and s not in skills:
            skills.append(s)
    return list(dict.fromkeys(skills))[:14]


def has_any(text: str, words: List[str]) -> bool:
    t = norm(text)
    return any(w in t for w in words)


def profile_resume(resume: str) -> Dict:
    r = norm(resume)
    word_count = len(re.findall(r"\b\w+\b", resume or ""))
    lines = [line.strip() for line in (resume or "").splitlines() if line.strip()]
    bullets = extract_resume_evidence_lines(resume, max_lines=12)
    return {
        "word_count": word_count,
        "has_work": has_any(r, WORK_WORDS),
        "has_project": has_any(r, PROJECT_WORDS),
        "has_cert": has_any(r, CERT_WORDS),
        "has_local": has_any(r, LOCAL_WORDS),
        "has_foreign": has_any(r, FOREIGN_WORDS),
        "has_education": has_any(r, EDUCATION_WORDS),
        "has_metrics": bool(re.search(r"\b\d+\s*(%|percent|users|clients|customers|tickets|reports|projects|calls|students|hours|days|weeks|months|years)?\b", resume or "", re.I)),
        "bullet_count": len(bullets),
        "line_count": len(lines),
    }


def detect_candidate_context(resume: str, goal: str, profile: Dict) -> Dict:
    """Classify the user's situation so the next action is specific, not generic."""
    r = norm(resume)
    goal_l = norm(goal)
    has_foreign = has_any(r, FOREIGN_WORDS)
    has_education = has_any(r, EDUCATION_WORDS) or profile.get("has_cert", False)
    no_canadian_proof = not profile.get("has_local", False)
    weak_work = (not profile.get("has_work", False)) or profile.get("bullet_count", 0) <= 1
    career_changer = "career change" in goal_l or "change" in goal_l or "switch" in goal_l

    if has_foreign and profile.get("has_work", False) and no_canadian_proof:
        label = "International experience - Canadian proof gap"
        summary = "The resume shows experience outside Canada, but Canadian/local proof is not visible yet."
    elif weak_work and has_education:
        label = "New grad / limited work experience"
        summary = "The resume shows education or training, but not enough workplace or internship evidence yet."
    elif career_changer:
        label = "Career changer"
        summary = "The resume may contain transferable experience, but target-role proof needs to be built or translated."
    elif profile.get("has_local", False) and profile.get("has_work", False):
        label = "Canadian/local experience visible"
        summary = "The resume already shows some local/workplace proof; focus on role alignment and resume clarity."
    else:
        label = "General job seeker"
        summary = "The resume has some evidence, but the next step depends on the main readiness gap."
    return {"label": label, "summary": summary}


def extract_resume_evidence_lines(resume: str, max_lines: int = 8) -> List[str]:
    lines: List[str] = []
    current_section = ""
    allowed_sections = {"experience", "projects", "project", "work experience", "professional experience", "employment", "volunteer experience"}
    for raw in (resume or "").splitlines():
        original = raw.strip()
        if not original:
            continue
        section_key = norm(original).strip(":")
        if section_key in HEADING_PATTERNS or section_key in allowed_sections:
            current_section = section_key
            continue
        line = re.sub(r"^[•\-*–—\d.)\s]+", "", original)
        line = re.sub(r"\s+", " ", line).strip(" -–—|•")
        if len(line) < 20 or len(line) > 190:
            continue
        l = norm(line)
        if any(re.search(p, l) for p in CONTACT_PATTERNS):
            continue
        if l.rstrip(":") in HEADING_PATTERNS:
            continue
        # Skip likely job-title/header lines such as "MIS Specialist, Municipal Office".
        has_action = any(w in l for w in ACTION_WORDS)
        if not has_action and ("," in line and len(line.split()) <= 6):
            continue
        # For resume bullets, be conservative: use only real action/evidence lines
        # from work/project/volunteer sections. Do not turn summary, highlights,
        # education, certification, contact, or role-title lines into fake bullets.
        if current_section not in allowed_sections:
            continue
        if not has_action:
            continue
        score = 0
        if has_action: score += 3
        if any(w in l for w in WORK_WORDS + PROJECT_WORDS): score += 2
        if re.search(r"\d", line): score += 1
        if any(w in l for w in TRANSFERABLE): score += 1
        if score >= 3:
            lines.append(line)
    out = []
    seen = set()
    for line in lines:
        key = norm(line)[:80]
        if key not in seen:
            seen.add(key)
            out.append(line)
        if len(out) >= max_lines:
            break
    return out



ACTION_LINKS = {
    "Data Analyst": {
        "certs": [
            {"title": "Microsoft Power BI Data Analyst (PL-300)", "provider": "Microsoft Learn", "url": "https://learn.microsoft.com/en-us/credentials/certifications/power-bi-data-analyst-associate/", "why": "Best when Power BI, dashboards, reporting, or KPI skills are missing."},
            {"title": "Google Data Analytics Certificate", "provider": "Coursera / Google", "url": "https://www.coursera.org/professional-certificates/google-data-analytics", "why": "Good beginner path for spreadsheets, SQL basics, dashboards, and analysis workflow."},
            {"title": "Ontario micro-credentials", "provider": "MicroLearn Ontario", "url": "https://microlearnontario.ca/", "why": "Short Ontario-based training options; useful for local proof and targeted skill upgrades."},
        ],
        "opps": [
            {"title": "Nonprofit reporting or admin volunteer roles", "source": "CharityVillage Volunteer", "url": "https://www.charityvillage.com/jobs/unpaid-volunteer-position", "why": "Look for reporting, database, Excel, fundraising, or admin roles where you can create a small dashboard or tracker."},
            {"title": "Local volunteer roles in Waterloo Region", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Use this to find local organizations that may need data entry, reporting, event tracking, or program support."},
            {"title": "Build a public-data dashboard project", "source": "Open Canada Data", "url": "https://open.canada.ca/data/en/dataset", "why": "Create one portfolio dashboard with 3 insights, screenshots, and a short write-up."},
        ],
    },
    "IT Support": {
        "certs": [
            {"title": "CompTIA A+", "provider": "CompTIA", "url": "https://www.comptia.org/certifications/a", "why": "Entry-level signal for troubleshooting, hardware, operating systems, and support fundamentals."},
            {"title": "Google IT Support Certificate", "provider": "Coursera / Google", "url": "https://www.coursera.org/professional-certificates/google-it-support", "why": "Beginner path for help desk, troubleshooting, networking, and customer support basics."},
            {"title": "Microsoft Azure Fundamentals (AZ-900)", "provider": "Microsoft Learn", "url": "https://learn.microsoft.com/en-us/credentials/certifications/azure-fundamentals/", "why": "Useful if roles mention Microsoft 365, Azure, cloud, identity, or basic admin support."},
        ],
        "opps": [
            {"title": "Community tech-help volunteer roles", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Search computer coach, digital literacy, admin support, or device-help roles."},
            {"title": "Region of Waterloo volunteer roles", "source": "Region of Waterloo", "url": "https://www.regionofwaterloo.ca/programs-and-services/seniors-and-long-term-care/volunteer-student-placements-and-careers/", "why": "Look for computer coach, clerical support, or resident-support roles."},
            {"title": "Good-first-issue technical contributions", "source": "GitHub", "url": "https://github.com/search?q=good-first-issue&type=issues", "why": "Small documentation, bug, or support-style tasks can show troubleshooting and follow-through."},
        ],
    },
    "Business Analyst": {
        "certs": [
            {"title": "Entry Certificate in Business Analysis (ECBA)", "provider": "IIBA", "url": "https://www.iiba.org/business-analysis-certifications/ecba/", "why": "Good if requirements, process mapping, stakeholder analysis, or BA language is missing."},
            {"title": "Microsoft Excel / Power BI learning paths", "provider": "Microsoft Learn", "url": "https://learn.microsoft.com/en-us/training/", "why": "Useful when analysis, reporting, and stakeholder documentation skills need proof."},
            {"title": "Ontario micro-credentials", "provider": "MicroLearn Ontario", "url": "https://microlearnontario.ca/", "why": "Search for business analysis, data, project, or process-improvement programs."},
        ],
        "opps": [
            {"title": "Nonprofit process-mapping or admin volunteer roles", "source": "CharityVillage Volunteer", "url": "https://www.charityvillage.com/jobs/unpaid-volunteer-position", "why": "Look for coordinator, admin, program support, or operations roles."},
            {"title": "Local volunteering with operational tasks", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Search event support, program support, admin, or reporting tasks."},
            {"title": "Small business process-improvement project", "source": "Kitchener business community", "url": "https://www.kitchener.ca/en/business-in-kitchener.aspx", "why": "Offer a short volunteer/process audit and document before/after improvements."},
        ],
    },
    "Project Coordinator": {
        "certs": [
            {"title": "Certified Associate in Project Management (CAPM)", "provider": "PMI", "url": "https://www.pmi.org/certifications/certified-associate-capm", "why": "Recognized entry-level project credential when PM terminology and lifecycle proof are missing."},
            {"title": "Google Project Management Certificate", "provider": "Coursera / Google", "url": "https://www.coursera.org/professional-certificates/google-project-management", "why": "Beginner path for planning, risk, stakeholder communication, and project documentation."},
            {"title": "Ontario micro-credentials", "provider": "MicroLearn Ontario", "url": "https://microlearnontario.ca/", "why": "Search for project management, leadership, operations, and workplace communication."},
        ],
        "opps": [
            {"title": "Event/program support volunteer roles", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Look for event assistant, program coordinator, scheduler, or volunteer coordination roles."},
            {"title": "Nonprofit coordinator volunteer roles", "source": "CharityVillage Volunteer", "url": "https://www.charityvillage.com/jobs/unpaid-volunteer-position", "why": "Search coordinator/admin/program terms to build planning and stakeholder proof."},
            {"title": "Canada Service Corps opportunities", "source": "Government of Canada", "url": "https://www.canada.ca/en/services/youth/canada-service-corps.html", "why": "Good for structured project, community, and teamwork proof."},
        ],
    },
    "Customer Service": {
        "certs": [
            {"title": "Customer service and communication micro-credentials", "provider": "MicroLearn Ontario", "url": "https://microlearnontario.ca/", "why": "Search communication, service, conflict resolution, and workplace readiness training."},
            {"title": "Conestoga micro-credentials", "provider": "Conestoga Continuing Education", "url": "https://continuing-education.conestogac.on.ca/micro-credentials", "why": "Local short programs can help show Canadian learning proof."},
            {"title": "Job Bank career tools", "provider": "Government of Canada Job Bank", "url": "https://www.jobbank.gc.ca/career-planning", "why": "Use career-planning tools to understand role expectations and language."},
        ],
        "opps": [
            {"title": "Front-desk, reception, or event volunteer roles", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Build Canadian client-facing examples, communication proof, and references."},
            {"title": "Public-facing nonprofit volunteer roles", "source": "CharityVillage Volunteer", "url": "https://www.charityvillage.com/jobs/unpaid-volunteer-position", "why": "Look for phone, email, scheduling, reception, or visitor-support roles."},
            {"title": "Employment Ontario free support", "source": "Ontario", "url": "https://www.ontario.ca/page/employment-ontario", "why": "Free resume, interview, and job-search support."},
        ],
    },
    "Insurance": {
        "certs": [
            {"title": "RIBO licensing information", "provider": "RIBO", "url": "https://www.ribo.com/", "why": "Important if the target role is an Ontario insurance broker role requiring RIBO licensing."},
            {"title": "OTL licensing information", "provider": "FSRA Ontario", "url": "https://www.fsrao.ca/", "why": "Relevant for some Ontario insurance agent roles; verify the exact job posting."},
            {"title": "Customer service / sales micro-credentials", "provider": "MicroLearn Ontario", "url": "https://microlearnontario.ca/", "why": "Useful if the role emphasizes client service, sales communication, or documentation."},
        ],
        "opps": [
            {"title": "Admin/client-service volunteer roles", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Build proof in calls, documentation, customer questions, scheduling, and record accuracy."},
            {"title": "Nonprofit finance/admin roles", "source": "CharityVillage Volunteer", "url": "https://www.charityvillage.com/jobs/unpaid-volunteer-position", "why": "Look for treasurer, admin, fundraising, or client-service roles."},
            {"title": "Entry-level insurance jobs search", "source": "Job Bank", "url": "https://www.jobbank.gc.ca/jobsearch/jobsearch?searchstring=insurance&locationstring=Ontario", "why": "Use real postings to identify whether the blocker is licensing, sales proof, or customer-service proof."},
        ],
    },
    "AI / ML Scientist": {
        "certs": [
            {"title": "Machine Learning Specialization", "provider": "DeepLearning.AI / Coursera", "url": "https://www.coursera.org/specializations/machine-learning-introduction", "why": "Useful when core ML concepts, model training, and evaluation proof are missing."},
            {"title": "Computer Vision learning paths", "provider": "OpenCV University", "url": "https://opencv.org/university/", "why": "Good fit when the target role asks for image/video pipelines or computer vision proof."},
            {"title": "Microsoft Learn: Azure AI Engineer path", "provider": "Microsoft Learn", "url": "https://learn.microsoft.com/en-us/training/browse/?roles=ai-engineer", "why": "Useful if the role mentions AI deployment, monitoring, APIs, or cloud-based ML services."},
        ],
        "opps": [
            {"title": "Build a computer-vision portfolio project", "source": "Open Images Dataset", "url": "https://storage.googleapis.com/openimages/web/index.html", "why": "Create one image-classification/detection project with dataset notes, evaluation metrics, and a short write-up."},
            {"title": "Good-first-issue ML tasks", "source": "GitHub", "url": "https://github.com/search?q=machine+learning+good-first-issue&type=issues", "why": "Small ML documentation, testing, or example-notebook contributions can create visible proof."},
            {"title": "AI/ML internships and entry roles", "source": "Job Bank", "url": "https://www.jobbank.gc.ca/jobsearch/jobsearch?searchstring=machine+learning&locationstring=Ontario", "why": "Search junior, internship, analyst, data, or research assistant versions before targeting scientist roles."},
        ],
    },
    "Software Developer": {
        "certs": [
            {"title": "Microsoft Learn developer paths", "provider": "Microsoft Learn", "url": "https://learn.microsoft.com/en-us/training/browse/?roles=developer", "why": "Useful for cloud, APIs, databases, and software fundamentals."},
            {"title": "Google IT Automation with Python", "provider": "Coursera / Google", "url": "https://www.coursera.org/professional-certificates/google-it-automation", "why": "Helpful if Python, automation, scripting, or Git proof is missing."},
            {"title": "Ontario micro-credentials", "provider": "MicroLearn Ontario", "url": "https://microlearnontario.ca/", "why": "Search for short software, cloud, data, or AI programs."},
        ],
        "opps": [
            {"title": "Good-first-issue software tasks", "source": "GitHub", "url": "https://github.com/search?q=good-first-issue&type=issues", "why": "Build real contribution proof through small bugs, docs, tests, or features."},
            {"title": "Nonprofit tech volunteer roles", "source": "CharityVillage Volunteer", "url": "https://www.charityvillage.com/jobs/unpaid-volunteer-position", "why": "Search web, database, automation, admin, or reporting volunteer roles."},
            {"title": "Local volunteer search", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Search for website, digital, data, or admin roles where tech can help."},
        ],
    },
    "General": {
        "certs": [
            {"title": "Ontario micro-credentials", "provider": "MicroLearn Ontario", "url": "https://microlearnontario.ca/", "why": "Search by the missing skill shown above and choose a short program from an Ontario institution."},
            {"title": "Conestoga micro-credentials", "provider": "Conestoga Continuing Education", "url": "https://continuing-education.conestogac.on.ca/micro-credentials", "why": "Useful local training proof for Kitchener-Waterloo candidates."},
            {"title": "Job Bank career planning", "provider": "Government of Canada", "url": "https://www.jobbank.gc.ca/career-planning", "why": "Use it to compare role requirements and labour-market language."},
        ],
        "opps": [
            {"title": "Local volunteer search", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Search by target role keywords and pick roles that create real workplace-style evidence."},
            {"title": "Canadian nonprofit volunteer postings", "source": "CharityVillage", "url": "https://www.charityvillage.com/jobs/unpaid-volunteer-position", "why": "Good source for remote and local volunteer roles that can build Canadian proof."},
            {"title": "Employment services near you", "source": "Employment Ontario", "url": "https://feat.findhelp.ca/", "why": "Find free local support for job search, training, resume help, and employer connections."},
        ],
    },
}

RESUME_HELP_LINKS = [
    {"title": "Job Bank Resume Builder", "provider": "Government of Canada", "url": "https://www.jobbank.gc.ca/findajob/resume-builder", "why": "Use for structure, templates, and Canadian job application basics."},
    {"title": "How to write a good resume", "provider": "Government of Canada Job Bank", "url": "https://www.jobbank.gc.ca/findajob/resources/write-good-resume", "why": "Use to check whether your resume is clear, concise, and employer-focused."},
    {"title": "Employment Ontario", "provider": "Ontario", "url": "https://www.ontario.ca/page/employment-ontario", "why": "Free support for resume writing, interviews, and job search."},
]


CONTEXT_OPPORTUNITY_LINKS = {
    "International experience - Canadian proof gap": [
        {"title": "Local volunteer roles to build Canadian references", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Good first step when experience exists outside Canada but local proof or references are missing."},
        {"title": "Ontario employment services near you", "source": "Employment Ontario / FindHelp", "url": "https://feat.findhelp.ca/", "why": "Find free newcomer-friendly employment support, resume help, workshops, and employer connections."},
        {"title": "Nonprofit admin / program support roles", "source": "CharityVillage volunteer search", "url": "https://www.charityvillage.com/jobs/unpaid-volunteer-position", "why": "Search roles that create Canadian examples: client service, reporting, coordination, database, or office support."},
    ],
    "New grad / limited work experience": [
        {"title": "Student and entry-level opportunities", "source": "Job Bank student jobs", "url": "https://www.jobbank.gc.ca/studentjobsearch", "why": "Use this for student, recent graduate, seasonal, and entry-level postings when work experience is limited."},
        {"title": "Internship and youth opportunities", "source": "Government of Canada youth services", "url": "https://www.canada.ca/en/services/youth.html", "why": "Good starting point for internships, youth programs, and early career work experience."},
        {"title": "Volunteer roles that become resume proof", "source": "Volunteer Waterloo Region", "url": "https://volunteerwr.ca/", "why": "Pick roles connected to your target job so you can build 2-3 real resume bullets."},
    ],
    "Career changer": [
        {"title": "Bridge role search", "source": "Job Bank Ontario", "url": "https://www.jobbank.gc.ca/jobsearch/jobsearch?locationstring=Ontario", "why": "Search assistant, coordinator, junior, trainee, support, or entry-level versions of the target role."},
        {"title": "Project/portfolio proof", "source": "Open Canada Data", "url": "https://open.canada.ca/data/en/dataset", "why": "Build one role-relevant project that converts your old experience into target-role proof."},
        {"title": "Targeted volunteer experience", "source": "CharityVillage volunteer search", "url": "https://www.charityvillage.com/jobs/unpaid-volunteer-position", "why": "Search target-role keywords and build examples before applying broadly."},
    ],
}


def recommend_next_steps(decision: Dict, role: str, missing: List[str], context: Dict) -> Dict:
    """Return role + user-context aware next-step links without pretending to verify eligibility."""
    role_key = role if role in ACTION_LINKS else "General"
    label = decision.get("label", "")
    context_label = context.get("label", "General job seeker")
    missing_txt = ", ".join(missing[:3]) if missing else "the missing requirements above"

    if label in {"Skill Gap", "Skill Visibility Gap"}:
        return {
            "kind": "Training to close the skill gap",
            "intro": f"Best fit for this result: build or prove {missing_txt}. Pick one credential, then create a small proof project.",
            "items": ACTION_LINKS[role_key]["certs"],
        }

    if label in {"Experience / Proof Gap", "Canadian / Local Proof Gap", "Promotion Proof Gap"}:
        if context_label in CONTEXT_OPPORTUNITY_LINKS:
            if context_label == "International experience - Canadian proof gap":
                intro = "Your experience may be useful, but Canadian/local proof is weak. Start with roles that can create local references and Canadian workplace examples."
            elif context_label == "New grad / limited work experience":
                intro = "Your next step is not another generic resume rewrite. Build first experience through internships, student jobs, volunteer roles, or small projects."
            elif context_label == "Career changer":
                intro = "Use bridge roles, volunteer projects, or portfolio work to translate past experience into target-role proof."
            else:
                intro = "Find proof-building opportunities connected to the target role."
            return {"kind": f"Experience path: {context_label}", "intro": intro, "items": CONTEXT_OPPORTUNITY_LINKS[context_label]}
        return {
            "kind": "Real experience opportunities",
            "intro": "Find volunteer, project, internship, or entry-level proof-building opportunities. Choose options that create interview evidence.",
            "items": ACTION_LINKS[role_key]["opps"],
        }

    if label in {"Apply Ready", "Resume Optimization Gap", "Improve First"}:
        return {
            "kind": "Resume improvement before applying",
            "intro": "You are close enough to apply or re-apply after tightening the resume. Improve clarity, keywords, and proof — do not add unsupported claims.",
            "items": RESUME_HELP_LINKS,
        }

    return {
        "kind": "Next best action",
        "intro": "Start with one small action that creates visible proof for the target role.",
        "items": ACTION_LINKS[role_key]["opps"],
    }


def role_critical_terms(role: str) -> List[str]:
    """Terms that must be visibly present for specialized roles.
    Generic transferable terms are not enough for these roles.
    """
    if role == "AI / ML Scientist":
        return [
            "machine learning", "artificial intelligence", "computer vision", "python",
            "pytorch", "tensorflow", "opencv", "model training", "model evaluation",
            "deployment", "mlops", "data pipeline", "etl", "predictive model",
            "anomaly detection", "forecasting", "data science"
        ]
    if role == "IT Support":
        return ["troubleshooting", "windows", "office 365", "active directory", "ticketing", "hardware", "software", "printer", "network", "vpn"]
    if role == "Data Analyst":
        return ["excel", "sql", "power bi", "tableau", "python", "data cleaning", "dashboard", "kpi", "statistics"]
    if role == "Software Developer":
        return ["python", "javascript", "react", "api", "git", "sql", "testing", "debugging", "frontend", "backend", "database"]
    return ROLE_SKILLS.get(role, ROLE_SKILLS["General"])["core"]


def critical_skill_match(resume: str, role: str) -> Tuple[int, List[str], List[str]]:
    terms = role_critical_terms(role)
    matched = [s for s in terms if contains_term(resume, s)]
    missing = [s for s in terms if s not in matched]
    score = round(100 * len(matched) / max(1, len(terms)))
    return score, matched, missing

def analyze(resume: str, jd: str, goal: str = "Apply now", selected_role: str = "Auto-detect", name: str = "Candidate Name") -> Dict:
    role = infer_role(jd, selected_role)
    required = jd_skill_list(jd, role)
    resume_l = norm(resume)
    matched = [s for s in required if contains_term(resume_l, s)]
    missing = [s for s in required if s not in matched]
    critical_score, critical_matched, critical_missing = critical_skill_match(resume_l, role)
    profile = profile_resume(resume)
    context = detect_candidate_context(resume, goal, profile)

    # Skill score blends JD wording match with role-critical match.
    # This prevents generic words from creating false "Apply Ready" results for specialized jobs.
    jd_match_score = round(100 * len(matched) / max(1, len(required)))
    skill_score = round(jd_match_score * 0.45 + critical_score * 0.55)
    proof_score = 0
    proof_score += 30 if profile["has_work"] else 0
    proof_score += 25 if profile["has_project"] else 0
    proof_score += 15 if profile["has_cert"] else 0
    proof_score += 15 if profile["has_metrics"] else 0
    proof_score += 15 if profile["bullet_count"] >= 3 else (8 if profile["bullet_count"] else 0)
    proof_score = min(100, proof_score)

    resume_score = 0
    resume_score += 25 if profile["word_count"] >= 250 else (15 if profile["word_count"] >= 140 else 5)
    resume_score += 25 if profile["bullet_count"] >= 5 else (15 if profile["bullet_count"] >= 2 else 5)
    resume_score += 20 if profile["has_metrics"] else 5
    resume_score += 15 if len(matched) >= 4 else 5
    resume_score += 15 if profile["has_cert"] or profile["has_project"] else 5
    resume_score = min(100, resume_score)

    local_score = 100 if profile["has_local"] else 35
    readiness = round(skill_score * 0.40 + proof_score * 0.35 + resume_score * 0.20 + local_score * 0.05)

    decision = decide_route(readiness, skill_score, proof_score, resume_score, local_score, profile, missing, role, goal, critical_score, critical_missing)
    combined_matched = list(dict.fromkeys(matched + critical_matched))
    combined_missing = list(dict.fromkeys(critical_missing + missing))
    resume_draft = build_resume(name, role, resume, combined_matched, combined_missing, profile, decision)
    interview = build_interview_pack(role, combined_matched, combined_missing, decision, profile)

    return {
        "role": role,
        "required_skills": required,
        "matched_skills": list(dict.fromkeys(matched + critical_matched)),
        "missing_skills": list(dict.fromkeys(critical_missing + missing)),
        "scores": {
            "readiness": readiness,
            "skill_match": skill_score,
            "role_critical_match": critical_score,
            "proof_strength": proof_score,
            "resume_clarity": resume_score,
            "local_proof": local_score,
        },
        "profile": profile,
        "candidate_context": context,
        "decision": decision,
        "next_steps": recommend_next_steps(decision, role, missing, context),
        "resume": resume_draft,
        "interview": interview,
    }


def decide_route(readiness: int, skill: int, proof: int, resume_score: int, local: int, profile: Dict, missing: List[str], role: str, goal: str, critical_score: int = 100, critical_missing: List[str] | None = None) -> Dict:
    goal_l = norm(goal)
    specialized_roles = {"AI / ML Scientist", "IT Support", "Data Analyst", "Software Developer"}
    # Hard safety rule: specialized technical roles cannot be marked Apply Ready
    # when the role-critical skills are not visible in the resume.
    if role in specialized_roles and critical_score < 35:
        label = "Skill Gap"
        status = "Not ready yet"
        gap = "Core target-role skills are missing or not visible"
        missing_txt = ", ".join((critical_missing or missing)[:4]) or "the core technical skills"
        why = f"The job is classified as {role}, but the resume does not show enough role-critical evidence yet. Missing/not visible: {missing_txt}."
        action = "Build 1-2 role-specific projects or credentials first, then tailor the resume with real evidence."
        return {"label": label, "status": status, "gap": gap, "why": why, "action": action}

    if skill >= 70 and critical_score >= 60 and proof >= 55 and resume_score >= 55:
        label = "Apply Ready"
        status = "Ready to apply after tailoring"
        gap = "No major blocker"
        why = "Your resume shows enough visible skill and proof signals for this target role."
        action = "Tailor the top summary and 4-6 bullets to the job description, then apply."
    elif profile.get("has_foreign", False) and profile.get("has_work", False) and local < 60 and skill >= 25:
        label = "Canadian / Local Proof Gap"
        status = "Build Canadian proof before broad applications"
        gap = "International experience is visible, but Canadian/local proof is missing"
        why = "The resume shows work experience outside Canada, but does not show Canadian workplace, volunteer, school, project, or reference proof yet."
        action = "Find one local volunteer, internship, bridge, or entry-level proof opportunity connected to this role."
    elif (not profile.get("has_work", False) or profile.get("bullet_count", 0) <= 1) and (profile.get("has_education", False) or profile.get("has_cert", False)) and skill >= 25:
        label = "Experience / Proof Gap"
        status = "Build first experience before broad applications"
        gap = "Education or training is visible, but workplace proof is weak"
        why = "The resume shows learning, certificates, or projects, but not enough internship, volunteer, work, or measurable role evidence yet."
        action = "Apply for internship, student, volunteer, or small project opportunities that create 2-3 real resume bullets."
    elif skill < 45 or (role in specialized_roles and critical_score < 50):
        label = "Skill Gap"
        status = "Not ready yet"
        gap = "Core skills are missing or not visible"
        why = f"The resume shows only {skill}% of the role skills needed for {role}."
        action = "Build or clearly show 2-3 missing core skills before applying widely."
    elif local < 60 and profile.get("has_foreign", False) and profile.get("has_work", False):
        label = "Canadian / Local Proof Gap"
        status = "Build local proof before broad applications"
        gap = "Canadian/local experience is not visible"
        why = "The resume may show experience, but Canadian workplace, volunteer, school, project, or reference proof is not visible yet."
        action = "Add one local volunteer, internship, project, co-op, or entry-level proof example connected to the target role."
    elif proof < 45:
        label = "Experience / Proof Gap"
        status = "Build proof before broad applications"
        gap = "Skills may exist, but evidence is weak"
        why = "The resume does not show enough work, project, volunteer, or measurable proof."
        action = "Create one role-relevant project or volunteer example, then add 2-3 truthful bullets."
    elif local < 60 and profile.get("has_work", False):
        label = "Canadian / Local Proof Gap"
        status = "Improve proof first"
        gap = "Local or Canadian-style evidence is not visible"
        why = "For many Canadian entry and transition roles, local school, volunteer, project, or workplace proof helps reduce employer risk."
        action = "Add local education, volunteer work, co-op, project, reference, or community experience if true."
    elif resume_score < 55:
        label = "Resume Optimization Gap"
        status = "Can apply after fixing resume"
        gap = "Resume evidence is unclear"
        why = "The resume may have useful background, but the bullets are too vague, too short, or not aligned to the job language."
        action = "Rewrite bullets with action + task + tool + outcome. Do not add unsupported skills."
    elif skill < 65 and proof >= 55:
        label = "Skill Visibility Gap"
        status = "Almost ready, but tailor before applying"
        gap = "Some required skills are not visible"
        why = "The resume has proof, but several job-description skills are missing from the visible evidence."
        action = "Add only truthful examples for the missing skills, or remove this role from your target list until you build them."
    elif "promotion" in goal_l or "higher" in goal_l:
        label = "Promotion Proof Gap"
        status = "Needs higher-scope evidence"
        gap = "Leadership or scope evidence is not strong enough"
        why = "Higher-level roles need proof of ownership, stakeholder influence, mentoring, or measurable business impact."
        action = "Add examples showing scope, decisions, people/process impact, and measurable results."
    else:
        label = "Improve First"
        status = "Close gaps before applying widely"
        gap = "Partial match"
        why = "The resume has useful evidence, but not enough to stand out for this exact job."
        action = "Fix the top missing skills/proof items, then apply to this role or a bridge role."

    return {"label": label, "status": status, "gap": gap, "why": why, "action": action}


def clean_candidate_name(name: str) -> str:
    name = re.sub(r"[^A-Za-z .'-]", "", name or "Candidate Name").strip()
    return name or "Candidate Name"


def build_resume(name: str, role: str, resume: str, matched: List[str], missing: List[str], profile: Dict, decision: Dict) -> Dict:
    name = clean_candidate_name(name)
    evidence = extract_resume_evidence_lines(resume, max_lines=7)
    visible_skills = list(dict.fromkeys(matched + [s for s in TRANSFERABLE if contains_term(resume, s)]))[:12]
    if not visible_skills:
        visible_skills = ["communication", "documentation", "problem solving"]

    if decision["label"] == "Apply Ready":
        summary = f"{role} candidate with visible experience in {', '.join(visible_skills[:4])}. Brings practical evidence from the resume and a focus on clear communication, accuracy, and role-relevant delivery."
    elif decision["label"] == "Resume Optimization Gap":
        summary = f"Candidate targeting {role} roles with relevant background that needs clearer job-aligned wording. Strengths visible in {', '.join(visible_skills[:4])}; resume should emphasize proof, tools, and outcomes."
    else:
        summary = f"Candidate preparing for {role} roles with visible strengths in {', '.join(visible_skills[:4])}. Next step is to strengthen proof for missing requirements before broad applications."

    bullets: List[str] = []
    for line in evidence:
        bullet = rewrite_bullet(line, role, matched)
        if bullet and bullet not in bullets:
            bullets.append(bullet)
        if len(bullets) >= 5:
            break
    if not bullets:
        bullets = [
            f"Add a truthful {role.lower()} project, volunteer role, or work example showing the tools and tasks used.",
            "Add 2-3 bullets with action, task, tool, and outcome; include numbers only when they are true.",
            "Do not add missing skills from the job description until there is real evidence to support them.",
        ]

    not_ready = [s for s in missing[:6] if s not in visible_skills]
    return {"name": name, "role": role, "summary": summary, "skills": visible_skills, "bullets": bullets, "not_ready": not_ready}


def rewrite_bullet(line: str, role: str, matched: List[str]) -> str:
    text = line.strip().rstrip(".")
    # Keep truth from original line; only improve format lightly.
    if not re.match(r"^(Resolved|Supported|Handled|Coordinated|Created|Built|Developed|Analyzed|Prepared|Documented|Managed|Led|Assisted|Configured|Installed|Delivered|Improved|Maintained|Served|Reported|Identified|Used)\b", text, re.I):
        text = "Supported " + text[0].lower() + text[1:] if text else ""
    text = re.sub(r"\s+", " ", text).strip()
    if len(text) > 170:
        text = text[:167].rstrip() + "..."
    return text + "."


def build_interview_pack(role: str, matched: List[str], missing: List[str], decision: Dict, profile: Dict) -> List[Dict[str, str]]:
    top_skill = matched[0] if matched else "your strongest relevant skill"
    gap = missing[0] if missing else "one area you are improving"
    return [
        {
            "question": "Tell me about yourself.",
            "answer": f"I am targeting {role} roles. My strongest visible fit is {top_skill}. I am focusing on building clearer proof through practical examples and honest resume evidence.",
        },
        {
            "question": f"What is your experience with {gap}?",
            "answer": f"I want to be transparent: {gap} is not strongly visible in my resume yet. I am closing that gap by [course/project/volunteer task], and I can explain related experience from [specific example].",
        },
        {
            "question": "Why should we consider you for this role?",
            "answer": f"I bring relevant strengths for {role}, and I communicate honestly about what I have done. I can show examples, learn quickly, and turn feedback into measurable improvement.",
        },
    ]


def create_docx(resume: Dict) -> bytes:
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = sec.bottom_margin = Inches(0.55)
        sec.left_margin = sec.right_margin = Inches(0.72)
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(10.5)
    navy = RGBColor(0x0F, 0x17, 0x2A)

    def heading(text: str):
        p = doc.add_paragraph()
        r = p.add_run(text.upper())
        r.bold = True
        r.font.color.rgb = navy
        r.font.size = Pt(10.5)
        p.paragraph_format.space_before = Pt(9)
        p.paragraph_format.space_after = Pt(2)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(resume.get("name", "Candidate Name"))
    run.bold = True
    run.font.size = Pt(16)
    run.font.color.rgb = navy
    contact = doc.add_paragraph("City, Province | email@example.com | LinkedIn | Phone")
    contact.alignment = WD_ALIGN_PARAGRAPH.CENTER

    heading("Professional Summary")
    doc.add_paragraph(resume.get("summary", ""))
    heading("Core Skills")
    doc.add_paragraph(" · ".join(resume.get("skills", [])))
    heading("Experience & Projects")
    for bullet in resume.get("bullets", []):
        doc.add_paragraph(str(bullet), style="List Bullet")

    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio.read()
