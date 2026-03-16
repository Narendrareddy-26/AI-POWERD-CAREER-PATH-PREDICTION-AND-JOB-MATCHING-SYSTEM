"""
AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM
=======================================================
Run:  streamlit run app.py
"""

import streamlit as st
import pickle, io, re, os, html
import numpy as np
import pandas as pd
import plotly.graph_objects as go

try:
    import requests; REQUESTS_OK = True
except ImportError:
    REQUESTS_OK = False

try:
    import pdfplumber; PDF_OK = True
except ImportError:
    PDF_OK = False
try:
    from docx import Document as DocxDoc; DOCX_OK = True
except ImportError:
    DOCX_OK = False

st.set_page_config(
    page_title="AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@300;400;500;600;700;800;900&display=swap');
:root{
    --brand-blue:#2563eb;
    --brand-blue-dark:#1d4ed8;
    --surface-1:#0f172a;
    --surface-2:#1e293b;
    --text-main:#e2e8f0;
    --text-muted:#94a3b8;
}
html,body,[class*="css"]{font-family:'Inter',sans-serif;}
[data-testid="stAppViewContainer"]{
    background:
        radial-gradient(1200px 500px at 88% -5%, rgba(37,99,235,.10), transparent 55%),
        radial-gradient(900px 420px at -5% 120%, rgba(14,116,144,.08), transparent 50%),
        linear-gradient(180deg,#f4f8ff 0%,#eef3fb 45%,#e8eef7 100%);
}
[data-testid="stHeader"]{background:transparent;}
[data-testid="stToolbar"]{right:1rem;}
[data-testid="stSidebar"]{background:linear-gradient(180deg,#0a0f1e,#111827,#0f172a);border-right:1px solid #1e293b;}
[data-testid="stSidebar"] *{color:#e2e8f0!important;}
[data-testid="stSidebar"] .stRadio label{padding:11px 14px;border-radius:12px;transition:all .2s;font-size:.9rem;display:block;margin-bottom:4px;border:1px solid transparent;}
[data-testid="stSidebar"] .stRadio label:hover{background:#1e293b;border-color:#334155;}
[data-testid="stSidebar"] .stRadio label:has(input:checked){
    background:linear-gradient(90deg,rgba(37,99,235,.32),rgba(29,78,216,.18));
    border-color:rgba(59,130,246,.65);
    box-shadow:inset 0 0 0 1px rgba(96,165,250,.35);
}
[data-testid="stSidebar"] .stRadio label:has(input:checked) p{color:#dbeafe!important;font-weight:700;}
[data-testid="stSidebar"] .stRadio [data-baseweb="radio"] div[aria-checked="true"]{
    box-shadow:0 0 0 2px rgba(37,99,235,.45);
    border-color:#60a5fa!important;
}
.sec-header{background:linear-gradient(90deg,#1d4ed8,#2563eb);color:#fff!important;padding:16px 24px;border-radius:14px;margin-bottom:28px;font-size:1.1rem;font-weight:700;box-shadow:0 6px 22px rgba(29,78,216,.28);}
.kpi{background:linear-gradient(135deg,#1e293b,#0f172a);border:1px solid #334155;border-radius:18px;padding:22px 24px;text-align:center;box-shadow:0 4px 20px rgba(0,0,0,.4);transition:transform .2s;}
.kpi:hover{transform:translateY(-4px);}
.kpi .icon{font-size:1.9rem;margin-bottom:8px;}
.kpi .val{font-size:2.2rem;font-weight:900;margin:2px 0;}
.kpi .lbl{font-size:.75rem;color:#64748b;text-transform:uppercase;letter-spacing:.04em;}
.form-card{background:#f8fafc;border:1px solid #e2e8f0;border-radius:14px;padding:12px 14px;margin:14px 0 10px;}
.form-card .form-title{display:inline-flex;align-items:center;gap:8px;background:#eef2ff;color:#1e3a8a;border:1px solid #c7d2fe;border-radius:10px;padding:8px 12px;margin:0;font-size:.84rem;font-weight:700;letter-spacing:.02em;text-transform:none;}
.badge{display:inline-block;border-radius:20px;padding:4px 12px;font-size:.76rem;margin:3px;font-weight:500;}
.badge.has{background:#14532d;color:#bbf7d0;border:1px solid #166534;}
.badge.miss{background:#7f1d1d;color:#fecaca;border:1px solid #991b1b;}
.badge.neu{background:#1e3a5f;color:#bae6fd;border:1px solid #1e40af;}
.pbar-wrap{background:#0f172a;border-radius:999px;height:34px;overflow:hidden;width:100%;border:1px solid #1e293b;}
.pbar-fill{height:100%;border-radius:999px;display:flex;align-items:center;padding-left:16px;color:#fff;font-weight:700;font-size:.9rem;}
.result-box{border-radius:20px;padding:32px;text-align:center;margin:16px 0;}
.profile-hero{background:linear-gradient(135deg,#1e293b,#0f172a);border:1px solid #4f46e5;border-radius:22px;padding:30px;}
.stat-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:14px;margin:18px 0;}
.stat-item{background:#0f172a;border-radius:12px;padding:14px;text-align:center;border:1px solid #1e293b;}
.stat-item .sv{font-size:1.5rem;font-weight:800;margin:0;}
.stat-item .sk{font-size:.7rem;color:#64748b;margin:4px 0 0;text-transform:uppercase;letter-spacing:.04em;}
.ctag{display:inline-flex;align-items:center;gap:6px;background:#1e293b;border:1px solid #334155;border-radius:8px;padding:5px 11px;font-size:.78rem;margin:3px;color:#e2e8f0;}
.jcard{background:#1e293b;border:1px solid #334155;border-radius:16px;padding:20px 22px;margin-bottom:14px;transition:border-color .2s;}
.jcard:hover{border-color:#4f46e5;}
.jcard h4{color:#e2e8f0;margin:0 0 6px;font-size:1rem;font-weight:700;}
.step-card{background:#1e293b;border-left:4px solid #6366f1;border-radius:0 12px 12px 0;padding:16px 20px;margin-bottom:10px;}
.alert-info{background:#1e3a5f;border:1px solid #1d4ed8;border-radius:12px;padding:14px 18px;margin:12px 0;color:#bae6fd;font-size:.88rem;}
.alert-success{background:#14532d;border:1px solid #166534;border-radius:12px;padding:14px 18px;margin:12px 0;color:#bbf7d0;font-size:.88rem;}
.alert-warn{background:#78350f;border:1px solid #92400e;border-radius:12px;padding:14px 18px;margin:12px 0;color:#fde68a;font-size:.88rem;}
hr{border-color:#1e293b!important;}
[data-testid="metric-container"]{background:#1e293b;border:1px solid #334155;border-radius:12px;padding:14px;}
[data-testid="stFormSubmitButton"] button{background:linear-gradient(90deg,#0ea5e9,#2563eb)!important;color:#ffffff!important;border:1px solid #1d4ed8!important;border-radius:12px!important;font-weight:700!important;letter-spacing:.01em;box-shadow:0 8px 18px rgba(37,99,235,.28);}
[data-testid="stFormSubmitButton"] button:hover{background:linear-gradient(90deg,#0284c7,#1d4ed8)!important;border-color:#1e40af!important;transform:translateY(-1px);}
[data-testid="stMainBlockContainer"]{padding-top:1.1rem;}
</style>
""", unsafe_allow_html=True)

# ── Load models ───────────────────────────────────────────────────────────────
@st.cache_resource
def load_models():
    base = os.path.dirname(os.path.abspath(__file__))
    for fn in ["placement_model.pkl", "placement_encoders.pkl", "career_model.pkl"]:
        if not os.path.exists(os.path.join(base, fn)):
            st.error(f"❌ {fn} not found. Run `python train_models.py` first."); st.stop()
    with open(os.path.join(base, "placement_model.pkl"), "rb") as f: pm = pickle.load(f)
    with open(os.path.join(base, "placement_encoders.pkl"), "rb") as f: pe = pickle.load(f)
    with open(os.path.join(base, "career_model.pkl"), "rb") as f: ca = pickle.load(f)
    return pm, pe, ca

placement_model, placement_enc, career_arts = load_models()

@st.cache_data
def load_data():
    base = os.path.dirname(os.path.abspath(__file__))
    dp = pd.read_csv(os.path.join(base, "Job_Placement_Data.csv")) if os.path.exists(os.path.join(base, "Job_Placement_Data.csv")) else pd.DataFrame()
    dc = pd.read_csv(os.path.join(base, "career_path_data.csv")) if os.path.exists(os.path.join(base, "career_path_data.csv")) else pd.DataFrame()
    return dp, dc

df_place, df_career = load_data()

def predict_placement(gender, ssc_p, ssc_b, hsc_p, hsc_b, hsc_s, deg_p, deg_t, workex, etest_p, spec, mba_p):
    enc = placement_enc
    def se(le, v): return le.transform([v])[0] if v in le.classes_ else 0
    X = [[se(enc["gender"],gender),ssc_p,se(enc["ssc_board"],ssc_b),hsc_p,se(enc["hsc_board"],hsc_b),
          se(enc["hsc_subject"],hsc_s),deg_p,se(enc["undergrad_degree"],deg_t),
          se(enc["work_experience"],workex),etest_p,se(enc["specialisation"],spec),mba_p]]
    proba = placement_model.predict_proba(X)[0]
    classes = list(getattr(placement_model, "classes_", []))
    placed_idx = classes.index(1) if 1 in classes else (1 if len(proba) > 1 else 0)
    return float(proba[placed_idx] * 100), placement_model.predict(X)[0]

def predict_career(deg_type, spec, skills_list, mba_pct):
    m=career_arts["model"]; le_car=career_arts["label_encoder"]; mlb=career_arts["mlb"]
    le_deg=career_arts["le_degree"]; le_sp=career_arts["le_spec"]
    d_enc=le_deg.transform([deg_type])[0] if deg_type in le_deg.classes_ else 0
    s_enc=le_sp.transform([spec])[0] if spec in le_sp.classes_ else 0
    filt=[s for s in skills_list if s in set(career_arts["all_skills"])]
    sv=mlb.transform([filt])
    X=np.hstack([[d_enc,s_enc,mba_pct],sv[0]]).reshape(1,-1)
    proba=m.predict_proba(X)[0]
    return sorted(zip(le_car.classes_,proba*100),key=lambda x:x[1],reverse=True)

# ── Knowledge Base ─────────────────────────────────────────────────────────────
ROLE_DATA = {
    "Data Analyst":       {"skills":["Python","SQL","Excel","Statistics","Power BI","Tableau","Data Analysis"],"courses":["Google Data Analytics – Coursera (free)","SQL Mode Tutorial","Power BI – Microsoft Learn"],"demand":"High","salary":"₹4–12 LPA","trend":"📈 BFSI & e-commerce entry roles"},
    "Data Scientist":     {"skills":["Python","ML","Statistics","SQL","DL","NLP"],"courses":["IBM Data Science – Coursera","Fast.ai (free)","Kaggle Learn"],"demand":"Very High","salary":"₹8–22 LPA","trend":"🔥 LLM + RAG most demanded 2026"},
    "ML Engineer":        {"skills":["Python","ML","DL","Docker","AWS","APIs"],"courses":["DeepLearning.AI MLOps Specialization","Hugging Face Course (free)","AWS ML Cert"],"demand":"Very High","salary":"₹10–28 LPA","trend":"🚀 Top-paid fresher role India 2026"},
    "Software Engineer":  {"skills":["Python","Java","DSA","OOPS","SQL","Git"],"courses":["CS50 Harvard (free)","Java Masterclass – Udemy","LeetCode 150"],"demand":"Very High","salary":"₹6–18 LPA","trend":"🔥 Evergreen — GenAI skills added"},
    "Backend Developer":  {"skills":["Python","Django","APIs","SQL","Docker","Git"],"courses":["Django REST – Udemy","FastAPI Official Docs","PostgreSQL Tutorial"],"demand":"High","salary":"₹6–15 LPA","trend":"📈 API + microservices growing"},
    "Cloud Engineer":     {"skills":["AWS","Cloud","DevOps","Linux","Docker","Kubernetes"],"courses":["AWS Cloud Practitioner (free)","Google ACE","KodeKloud DevOps"],"demand":"Very High","salary":"₹7–20 LPA","trend":"☁️ Cloud-native up 40% YoY"},
    "Business Analyst":   {"skills":["Excel","SQL","Communication","Power BI","Finance"],"courses":["Business Analysis – Coursera","Excel Analytics","SQL Mode"],"demand":"High","salary":"₹5–12 LPA","trend":"📊 Bridge role: CS + communication"},
    "HR Executive":       {"skills":["Communication","HRMS","Management","Excel"],"courses":["HR Analytics – Coursera","People Analytics – Wharton"],"demand":"Medium","salary":"₹3–8 LPA","trend":"📋 Stable demand in corporates"},
    "Marketing Analyst":  {"skills":["Marketing","Sales","Strategy","Excel","Communication"],"courses":["Google Digital Marketing (free)","HubSpot Academy (free)"],"demand":"Medium","salary":"₹4–10 LPA","trend":"📣 D2C brand roles growing"},
    "Content Specialist": {"skills":["Writing","Communication","Content","Management"],"courses":["Content Writing – Udemy","SEO Fundamentals – Moz"],"demand":"Medium","salary":"₹3–8 LPA","trend":"✍️ Content + AI combo in demand"},
}
ATS_KW = {
    "Data Analyst":       ["sql","excel","python","power bi","tableau","statistics","data analysis","kpi"],
    "Data Scientist":     ["machine learning","deep learning","python","nlp","statistics","tensorflow","scikit-learn"],
    "ML Engineer":        ["mlops","pytorch","docker","kubernetes","aws","model deployment","feature engineering"],
    "Software Engineer":  ["python","java","algorithms","data structures","oop","system design","sql","git"],
    "Backend Developer":  ["python","django","rest api","postgresql","docker","git","microservices"],
    "Cloud Engineer":     ["aws","gcp","azure","docker","kubernetes","terraform","ci/cd","linux"],
    "Business Analyst":   ["sql","excel","requirements","agile","power bi","data analysis","kpi"],
    "HR Executive":       ["recruitment","hrms","onboarding","payroll","performance management","excel"],
    "Marketing Analyst":  ["digital marketing","seo","analytics","google ads","crm","campaign"],
    "Content Specialist": ["seo","content strategy","copywriting","cms","editorial","blog"],
}
TRENDING_2026 = [
    {"title":"AI/ML Engineer","demand":98,"yoe":"0-2 yrs","note":"LLM + RAG engineers most-hired. PyTorch + HuggingFace = must-have.","skills":["Python","ML","DL","Cloud","LLM"]},
    {"title":"Prompt / LLM Engineer","demand":96,"yoe":"Fresher","note":"Brand-new title exploding. LangChain + OpenAI API are entry points.","skills":["Python","LLM","Prompt Engg","LangChain","APIs"]},
    {"title":"Full Stack Dev (Next.js)","demand":94,"yoe":"0-2 yrs","note":"Next.js + TypeScript dominating product companies 2026.","skills":["React","Next.js","TypeScript","Node.js","SQL"]},
    {"title":"Cloud / DevOps Engineer","demand":91,"yoe":"0-3 yrs","note":"40% YoY growth. AWS + GCP certs open MNC doors.","skills":["AWS","Docker","Kubernetes","Linux","Terraform"]},
    {"title":"Data Analyst (BI)","demand":88,"yoe":"0-1 yr","note":"BFSI sector 12K+ roles Q1 2026. SQL + Power BI non-negotiable.","skills":["SQL","Power BI","Python","Excel","Statistics"]},
    {"title":"Cybersecurity Analyst","demand":85,"yoe":"0-2 yrs","note":"DPDP Act + RBI mandates driving massive demand.","skills":["Networking","Linux","Python","SIEM","Hacking"]},
    {"title":"Business Analyst","demand":80,"yoe":"0-1 yr","note":"Bridge between tech and business — high growth in BFSI.","skills":["SQL","Excel","Communication","Power BI","Agile"]},
    {"title":"Embedded / IoT Engineer","demand":78,"yoe":"0-2 yrs","note":"Semiconductor boom: TI, Qualcomm, Bosch hiring aggressively.","skills":["C/C++","Embedded C","RTOS","Protocols","Arduino"]},
]

TECH_TERMS = [
    "developer", "engineer", "data", "analyst", "scientist", "ml", "ai", "software", "backend",
    "frontend", "full stack", "devops", "cloud", "security", "cyber", "python", "java", "node"
]

LIVE_ROLE_KEYWORDS = {
    "Data Analyst": ["data analyst", "business analyst", "bi analyst"],
    "Data Scientist": ["data scientist", "ai scientist"],
    "ML Engineer": ["ml engineer", "machine learning engineer", "ai engineer", "llm engineer"],
    "Software Engineer": ["software engineer", "sde", "application engineer", "software developer"],
    "Backend Developer": ["backend", "back-end", "api developer"],
    "Cloud Engineer": ["cloud", "devops", "site reliability", "sre", "platform engineer"],
    "Cybersecurity Analyst": ["cyber", "security", "soc analyst", "security analyst"],
    "Full Stack Developer": ["full stack", "fullstack", "front end", "frontend", "react", "next.js"]
}

def _is_tech_job(title, location):
    txt = f"{str(title).lower()} {str(location).lower()}"
    return any(term in txt for term in TECH_TERMS)

def _map_live_role(title):
    t = str(title).lower()
    for role, words in LIVE_ROLE_KEYWORDS.items():
        if any(w in t for w in words):
            return role
    return "Other Tech"

@st.cache_data(ttl=900)
def fetch_live_india_jobs(max_jobs=120):
    if not REQUESTS_OK:
        return [], "Live jobs unavailable: `requests` package missing."

    jobs = []
    india_jobs = []
    remote_jobs = []
    seen = set()
    errors = []

    # Source 1: Remotive (public API)
    try:
        rr = requests.get("https://remotive.com/api/remote-jobs", timeout=12)
        rr.raise_for_status()
        for j in rr.json().get("jobs", []):
            title = str(j.get("title", "")).strip()
            company = str(j.get("company_name", "")).strip() or "Unknown"
            location = str(j.get("candidate_required_location", "")).strip() or "Remote"
            url = str(j.get("url", "")).strip()
            posted = str(j.get("publication_date", "")).strip()
            if not title or not url:
                continue
            if not _is_tech_job(title, location):
                continue
            if url in seen:
                continue
            seen.add(url)
            job_item = {
                "title": title,
                "company": company,
                "location": location,
                "url": url,
                "posted": posted,
                "source": "Remotive",
                "role": _map_live_role(title)
            }
            loc = location.lower()
            if "india" in loc:
                job_item["market_tag"] = "India"
                india_jobs.append(job_item)
            elif any(k in loc for k in ["remote", "anywhere", "worldwide", "global", "all countries"]):
                job_item["market_tag"] = "Global Remote"
                remote_jobs.append(job_item)
    except Exception as e:
        errors.append(f"Remotive: {e}")

    # Source 2: Arbeitnow (public API)
    for page_no in [1, 2, 3]:
        try:
            ar = requests.get(f"https://www.arbeitnow.com/api/job-board-api?page={page_no}", timeout=12)
            ar.raise_for_status()
            data = ar.json().get("data", [])
            if not data:
                break
            for j in data:
                title = str(j.get("title", "")).strip()
                company = str(j.get("company_name", "")).strip() or "Unknown"
                location = str(j.get("location", "")).strip() or "Remote"
                url = str(j.get("url", "")).strip()
                posted = str(j.get("created_at", "")).strip()
                if not title or not url:
                    continue
                if not _is_tech_job(title, location):
                    continue
                if url in seen:
                    continue
                seen.add(url)
                job_item = {
                    "title": title,
                    "company": company,
                    "location": location,
                    "url": url,
                    "posted": posted,
                    "source": "Arbeitnow",
                    "role": _map_live_role(title)
                }
                loc = location.lower()
                if "india" in loc:
                    job_item["market_tag"] = "India"
                    india_jobs.append(job_item)
                elif any(k in loc for k in ["remote", "anywhere", "worldwide", "global", "all countries"]):
                    job_item["market_tag"] = "Global Remote"
                    remote_jobs.append(job_item)
        except Exception as e:
            errors.append(f"Arbeitnow p{page_no}: {e}")
            break

    india_jobs = sorted(india_jobs, key=lambda x: str(x.get("posted", "")), reverse=True)
    remote_jobs = sorted(remote_jobs, key=lambda x: str(x.get("posted", "")), reverse=True)
    if len(india_jobs) >= max_jobs:
        jobs = india_jobs[:max_jobs]
    else:
        jobs = india_jobs + remote_jobs[:max_jobs - len(india_jobs)]
    err_msg = " | ".join(errors) if errors else ""
    return jobs[:max_jobs], err_msg

def get_live_job_role_counts(jobs, top_n=8):
    if not jobs:
        return []
    counts = {}
    for j in jobs:
        role = j.get("role", "Other Tech")
        counts[role] = counts.get(role, 0) + 1
    out = sorted(counts.items(), key=lambda x: x[1], reverse=True)
    return out[:top_n]

LEARNING_ROADMAP = {
    "Python":"Automate the Boring Stuff (free) → Python.org → LeetCode easy",
    "SQL":"SQLZoo (free) → Mode SQL Tutorial → Kaggle SQL",
    "ML":"Andrew Ng Coursera → Scikit-learn docs → Kaggle competitions",
    "DL":"fast.ai (free) → PyTorch tutorial → CNN project on GitHub",
    "Statistics":"Khan Academy → StatQuest YouTube → Think Stats (free)",
    "AWS":"AWS Skill Builder (free) → Cloud Practitioner cert",
    "Docker":"play-with-docker.com → TechWorld DevOps YouTube",
    "Kubernetes":"KodeKloud free → k8s.io official docs",
    "DSA":"Neetcode.io → LeetCode 75 → Striver A2Z Sheet",
    "Java":"MOOC Helsinki (free) → Effective Java book",
    "OOPS":"CS50P → OOP with Python/Java (Udemy)",
    "Django":"Django official tutorial → DRF Django REST Framework",
    "APIs":"REST API basics → FastAPI → Postman fundamentals",
    "PowerBI":"Microsoft PL-300 free → Guy in a Cube YouTube",
    "Excel":"ExcelJet.net → CFI Excel course (free)",
    "Communication":"Toastmasters → GD/PI practice → Mock interviews",
    "Marketing":"Google Digital Marketing (free) → HubSpot Academy",
    "Finance":"Khan Academy Finance → CFA intro → Zerodha Varsity",
    "Cloud":"Google ACE (free tier) → Cloud Guru",
    "DevOps":"KodeKloud DevOps → GitHub Actions docs",
    "Writing":"Coursera Technical Writing → UX Writing Hub",
    "Sales":"HubSpot Sales (free) → SPIN Selling book",
    "Content":"Coursera Content Strategy → Moz SEO beginner",
    "HRMS":"HR Analytics Coursera → SAP HR module basics",
    "Management":"Coursera Intro to Management → Google PM Certificate",
    "Accounting":"Accounting Basics – Khan Academy → Tally ERP practice",
}
BRANCH_OPTIONS=["Computer Science Engineering (CSE)","Information Technology (IT)","CSE – AI & Machine Learning (CSE-AIML)","CSE – Data Science (CSE-DS)","CSE – Cyber Security","CSE – IoT","Electronics & Communication Engineering (ECE)","Electrical & Electronics Engineering (EEE)","Electrical Engineering (EE)","Mechanical Engineering (ME)","Civil Engineering (CE)","Aeronautical / Aerospace Engineering","Chemical Engineering","Biotechnology Engineering","Biomedical Engineering","Instrumentation & Control Engineering","Industrial Engineering","Petroleum Engineering","Mining Engineering","Agriculture Engineering","Food Technology","Textile Technology","Marine Engineering","Naval Architecture","Automobile Engineering","Production / Manufacturing Engineering","Metallurgical Engineering","Environmental Engineering","Other"]
UG_DEGREE_OPTIONS=["B.Tech – Engineering","B.E – Engineering","B.Sc – Science","BCA – Computer Applications","B.Com – Commerce","BBA – Business Administration","B.Arch – Architecture","Diploma – Engineering (3 year)","Polytechnic Diploma","B.Pharma","Other"]
SSC_BOARD=["State Board","CBSE (Central Board)","ICSE / ISC","NIOS (National Open School)","Other"]
HSC_BOARD=["State Board","CBSE (Central Board)","ICSE / ISC","NIOS (National Open School)","Other"]
HSC_STREAM=["Science (PCM – Physics, Chemistry, Maths)","Science (PCB – Physics, Chemistry, Biology)","Commerce","Arts / Humanities","Vocational","Diploma (Polytechnic – 3 year)"]
SPEC_OPTIONS=["Mkt&Fin","Mkt&HR","Comm&Mgmt","Not Applicable"]
CERT_OPTIONS=["AWS Cloud Practitioner","AWS Solutions Architect","Google Cloud ACE","Azure Fundamentals (AZ-900)","Google Data Analytics (Coursera)","IBM Data Science (Coursera)","DeepLearning.AI TensorFlow Developer","Meta Front-End Developer","Google UX Design","CompTIA Security+","NPTEL Python Programming","NPTEL Data Science","NPTEL Machine Learning","NPTEL Cloud Computing","Coursera Machine Learning (Andrew Ng)","Coursera Deep Learning Specialization","Cisco CyberOps Associate","Oracle Java SE Certification","Microsoft PL-300 (Power BI)","HubSpot Digital Marketing","Google Analytics Certification","Scrum Master (PSM I)","GATE Qualified","CAT Qualified","Other"]
INTERN_OPTIONS=["No internship experience","1-month internship","2-month internship","3-month internship (1 semester)","6-month internship","1 full year (industrial training)","Multiple internships (2+)","Research internship (IIT/NIT/Lab)","Startup internship","MNC internship (TCS/Infosys/Wipro etc.)","Product company internship","Government / PSU internship","Remote freelance project"]
PROJECT_TYPES=["Final Year / Major Project","Mini Project (Semester)","Capstone Project","Open Source Contribution","Hackathon Project","Personal GitHub Project","Research Paper / Publication","Industry-sponsored Project","College IEEE / Technical Fest Project","NPTEL / MOOC Project","Android / iOS App","Web Application","Machine Learning / AI Project","IoT / Embedded Project","Data Analytics / Dashboard Project"]
ALL_SKILLS=["Python","Java","C","C++","C#","JavaScript","TypeScript","R","MATLAB","Kotlin","Swift","SQL","MySQL","PostgreSQL","MongoDB","Excel","Power BI","Tableau","Data Analysis","Statistics","Machine Learning (ML)","Deep Learning (DL)","NLP","Computer Vision","HTML/CSS","React","Next.js","Angular","Vue.js","Node.js","Django","Flask","FastAPI","REST APIs","GraphQL","Spring Boot","AWS","Google Cloud (GCP)","Azure","Docker","Kubernetes","Terraform","Linux","Git","CI/CD","DevOps","Communication","Management","Marketing","Sales","Finance","Accounting","HRMS","Content Writing","SEO","Digital Marketing","Embedded C","RTOS","Arduino","Raspberry Pi","MATLAB/Simulink","PCB Design","Networking (CCNA)","Ethical Hacking","Cybersecurity"]
SKILL_MAP={"Python":"Python","SQL":"SQL","MySQL":"SQL","PostgreSQL":"SQL","Excel":"Excel","Power BI":"PowerBI","Data Analysis":"Python","Statistics":"Statistics","Machine Learning (ML)":"ML","Deep Learning (DL)":"DL","NLP":"ML","Java":"Java","C":"Java","C++":"Java","Django":"Django","REST APIs":"APIs","FastAPI":"APIs","AWS":"AWS","Google Cloud (GCP)":"Cloud","Azure":"Cloud","Docker":"Cloud","Kubernetes":"DevOps","Terraform":"DevOps","DevOps":"DevOps","Linux":"DevOps","Communication":"Communication","Management":"Management","Marketing":"Marketing","Sales":"Sales","Finance":"Finance","Accounting":"Accounting","HRMS":"HRMS","Content Writing":"Writing","SEO":"Content","Digital Marketing":"Marketing"}

def map_board(b): return "Central" if ("CBSE" in b or "Central" in b) else "Others"
def map_stream(s):
    if "Science" in s: return "Science"
    if "Commerce" in s: return "Commerce"
    return "Arts"
def map_ug_model(u):
    st_list=["B.Tech – Engineering","B.E – Engineering","B.Sc – Science","BCA – Computer Applications","B.Arch – Architecture","Diploma – Engineering (3 year)","Polytechnic Diploma"]
    return "Sci&Tech" if u in st_list else ("Comm&Mgmt" if u in ["B.Com – Commerce","BBA – Business Administration"] else "Others")
def map_ug_career(u):
    st_list=["B.Tech – Engineering","B.E – Engineering","B.Sc – Science","BCA – Computer Applications","B.Arch – Architecture","Diploma – Engineering (3 year)","Polytechnic Diploma"]
    return "Sci&Tech" if u in st_list else ("Commerce" if u in ["B.Com – Commerce","BBA – Business Administration"] else "Arts")
def sg(k,d=None): return st.session_state.get(k,d)
def profile_complete(): return bool(sg("p_name"))
def no_profile_banner():
    st.markdown("""<div class="alert-info">
        👈 <strong>Complete your Student Profile first!</strong><br>
        Go to <strong>👤 Student Profile</strong> in the sidebar, fill all details and click Save & Continue.
        All features use your profile data automatically — no repeated entry needed.
    </div>""", unsafe_allow_html=True); st.stop()

# ── Sidebar ─────────────────────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("""<div style='text-align:center;padding:22px 0 12px;'>
        <div style='font-size:2.8rem;'>🎓</div>
        <h2 style='margin:8px 0 3px;font-size:1.05rem;font-weight:800;'>AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM</h2>
        <p style='font-size:.7rem;color:#475569;margin:0;'>B.Tech Career Intelligence · 2026</p>
    </div>""", unsafe_allow_html=True)
    st.markdown("---")
    nav = st.radio("Menu",["🏠  Dashboard","👤  Student Profile","🔮  Placement Prediction","🎯  Career Path Prediction","📄  Resume Analyzer","🧩  Skill Gap Analysis","💡  Career Recommendations","🔥  Trending Jobs 2026","ℹ️   About"],label_visibility="collapsed")
    st.markdown("---")
    if sg("p_name"):
        name = sg("p_name", "")
        initials = "".join([part[0] for part in name.split() if part][:2]).upper() or "ST"
        st.markdown(f"""<div style='background:#1e293b;border:1px solid #334155;border-radius:14px;padding:14px 16px;margin-top:6px;'>
            <p style='margin:0 0 10px;font-size:.66rem;color:#64748b;text-transform:uppercase;letter-spacing:.08em;'>Profile Summary</p>
            <div style='display:flex;align-items:center;gap:10px;margin-bottom:10px;'>
                <div style='width:34px;height:34px;border-radius:50%;background:#334155;color:#e2e8f0;display:flex;align-items:center;justify-content:center;font-size:.76rem;font-weight:800;'>{initials}</div>
                <div>
                    <p style='margin:0;font-size:.86rem;font-weight:700;color:#e2e8f0;line-height:1.2;'>{name}</p>
                    <p style='margin:2px 0 0;font-size:.68rem;color:#94a3b8;line-height:1.2;'>{sg("p_branch","—")}</p>
                </div>
            </div>
            <div style='display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:8px;'>
                <div style='background:#0f172a;border:1px solid #334155;border-radius:10px;padding:6px 8px;text-align:center;'>
                    <p style='margin:0;font-size:.58rem;color:#64748b;text-transform:uppercase;letter-spacing:.06em;'>CGPA</p>
                    <p style='margin:2px 0 0;font-size:.8rem;color:#22c55e;font-weight:700;'>{sg("p_deg",0)/10:.1f}</p>
                </div>
                <div style='background:#0f172a;border:1px solid #334155;border-radius:10px;padding:6px 8px;text-align:center;'>
                    <p style='margin:0;font-size:.58rem;color:#64748b;text-transform:uppercase;letter-spacing:.06em;'>Certifications</p>
                    <p style='margin:2px 0 0;font-size:.8rem;color:#38bdf8;font-weight:700;'>{sg("p_cert_count",0)}</p>
                </div>
                <div style='background:#0f172a;border:1px solid #334155;border-radius:10px;padding:6px 8px;text-align:center;'>
                    <p style='margin:0;font-size:.58rem;color:#64748b;text-transform:uppercase;letter-spacing:.06em;'>Projects</p>
                    <p style='margin:2px 0 0;font-size:.8rem;color:#fb923c;font-weight:700;'>{sg("p_proj_count",0)}</p>
                </div>
            </div>
        </div>""", unsafe_allow_html=True)
    else:
        st.markdown("""<div style='background:#1e293b;border:1px solid #334155;border-radius:14px;padding:12px 14px;margin-top:6px;'>
            <p style='margin:0 0 3px;font-size:.66rem;color:#64748b;text-transform:uppercase;letter-spacing:.08em;'>Profile Summary</p>
            <p style='margin:0;font-size:.76rem;color:#94a3b8;'>No active profile. Complete Student Profile to personalize predictions.</p>
        </div>""", unsafe_allow_html=True)

page = nav.split("  ",1)[-1].strip()

# ═══════════════════════════════════════════════════════════════════════════════
# DASHBOARD
# ═══════════════════════════════════════════════════════════════════════════════
if page == "Dashboard":
    st.markdown('<div class="sec-header">🏠 Dashboard — AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM</div>', unsafe_allow_html=True)
    name_str = f", {sg('p_name','')}" if sg("p_name") else ""
    st.markdown(f"""<div style='background:linear-gradient(135deg,#1e293b,#0f172a);border:1px solid #334155;
         border-radius:22px;padding:30px 36px;margin-bottom:30px;'>
        <div style='display:flex;align-items:center;gap:22px;'>
            <div style='font-size:3.2rem;'>🎓</div>
            <div>
                <h2 style='color:#e2e8f0;margin:0 0 8px;font-size:1.5rem;font-weight:900;'>Welcome{name_str} to AI POWERD CAREER PATH PREDICTION AND JOB MATCHING SYSTEM!</h2>
                <p style='color:#64748b;margin:0;font-size:.92rem;line-height:1.6;'>
                    Your intelligent career planning assistant — powered by 2 real ML models trained on campus placement data.<br>
                    Start by filling your <strong style='color:#a78bfa;'>Student Profile</strong> to unlock all AI predictions.
                </p>
            </div>
        </div>
    </div>""", unsafe_allow_html=True)
    if not sg("p_name"):
        st.markdown("""<div class="alert-warn" style='margin-top:24px;'>
            ⚠️ <strong>Profile not set up yet!</strong>
            Go to <strong>👤 Student Profile</strong> and fill in your details.
            Career Path Prediction uses your profile skills — no manual re-entry needed.
        </div>""", unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    st.subheader("🚀 What Can You Do Here?")
    features=[("🔮","Placement Prediction","ML predicts your campus placement probability from your saved academic profile.","#6366f1"),("🎯","Career Path Prediction","AI predicts your best-fit career paths automatically from your profile skills.","#22c55e"),("📄","Resume Analyzer","Upload resume → ATS score + missing keyword gap analysis instantly.","#38bdf8"),("🧩","Skill Gap Analysis","See exactly which skills you're missing for your target role + learning roadmap.","#f59e0b"),("💡","Career Recommendations","Personalised role recommendations ranked by your current skill match.","#a78bfa"),("🔥","Trending Jobs 2026","Hottest job roles in India's tech market right now with your match %.","#fb923c")]
    r1=st.columns(3); r2=st.columns(3)
    for i,(icon,title,desc,color) in enumerate(features):
        col=r1[i] if i<3 else r2[i-3]
        col.markdown(f"""<div style='background:#1e293b;border:1px solid #334155;border-top:4px solid {color};
             border-radius:16px;padding:20px;margin-bottom:14px;min-height:130px;'>
            <div style='font-size:1.8rem;margin-bottom:8px;'>{icon}</div>
            <h4 style='color:#e2e8f0;margin:0 0 6px;font-size:.95rem;font-weight:700;'>{title}</h4>
            <p style='color:#64748b;font-size:.8rem;margin:0;line-height:1.5;'>{desc}</p>
        </div>""", unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    st.subheader("🗺 How to Get Started")
    steps=[("1","Fill Student Profile","Go to 👤 Student Profile — fill scores, branch, skills, certifications & internships.","#6366f1"),("2","Placement Prediction","🔮 ML predicts your placement probability from your saved profile.","#22c55e"),("3","Career Path Prediction","🎯 AI predicts career paths directly from your saved profile skills.","#38bdf8"),("4","Analyze Resume","📄 Resume Analyzer — upload resume → ATS score + keyword analysis.","#f59e0b"),("5","Close Skill Gaps","🧩 Skill Gap Analysis — see what to learn with a step-by-step roadmap.","#a78bfa")]
    for num,title,desc,color in steps:
        st.markdown(f"""<div class="step-card" style="border-left-color:{color};">
            <div style='display:flex;align-items:center;gap:16px;'>
                <div style='background:{color};color:#fff;border-radius:50%;width:32px;height:32px;
                     display:flex;align-items:center;justify-content:center;font-weight:900;font-size:.9rem;flex-shrink:0;'>{num}</div>
                <div>
                    <h4 style='color:#e2e8f0;margin:0 0 3px;font-size:.9rem;font-weight:700;'>{title}</h4>
                    <p style='color:#64748b;margin:0;font-size:.8rem;line-height:1.4;'>{desc}</p>
                </div>
            </div>
        </div>""", unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    st.subheader("📡 Live India Tech Jobs Stream")
    live_jobs, live_err = fetch_live_india_jobs(max_jobs=120)
    if live_jobs:
        role_counts = get_live_job_role_counts(live_jobs, top_n=8)
        india_count = sum(1 for j in live_jobs if j.get("market_tag") == "India")
        remote_count = sum(1 for j in live_jobs if j.get("market_tag") == "Global Remote")
        st.markdown(f"""<div class="alert-info">
            ✅ Showing <strong>{len(live_jobs)}</strong> live openings: <strong>{india_count}</strong> India + <strong>{remote_count}</strong> global remote tech jobs (last 15-minute cache).<br>
            Updated at: <strong>{pd.Timestamp.now().strftime('%d %b %Y, %I:%M %p')}</strong>
        </div>""", unsafe_allow_html=True)
        rc_labels = [x[0] for x in role_counts][::-1]
        rc_vals = [x[1] for x in role_counts][::-1]
        rc_colors = ["#22c55e" if v >= 8 else "#f59e0b" if v >= 4 else "#94a3b8" for v in rc_vals]
        fig = go.Figure(go.Bar(
            x=rc_vals,
            y=rc_labels,
            orientation="h",
            marker_color=rc_colors,
            text=[f"{v} jobs" for v in rc_vals],
            textposition="outside"
        ))
        fig.update_layout(
            template="plotly_dark",
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            height=340,
            xaxis_range=[0, max(rc_vals) + 3],
            margin=dict(l=0, r=80, t=10, b=0),
            xaxis_title="Open Roles (live count)",
            font=dict(color="#e2e8f0")
        )
        st.plotly_chart(fig, width="stretch")
        st.markdown("**🔴 Latest Live Openings (India)**")
        for job in live_jobs[:8]:
            title = html.escape(job.get("title", "Tech Role"))
            company = html.escape(job.get("company", "Unknown"))
            location = html.escape(job.get("location", "India"))
            source = html.escape(job.get("source", "API"))
            tag = html.escape(job.get("market_tag", "Live"))
            url = html.escape(job.get("url", "#"))
            st.markdown(
                f"""<div class='jcard' style='padding:12px 14px;'>
                    <p style='margin:0 0 5px;font-size:.9rem;font-weight:700;color:#e2e8f0;'>{title}</p>
                    <p style='margin:0;color:#94a3b8;font-size:.78rem;'>{company} · {location} · {tag} · Source: {source}</p>
                    <a href='{url}' target='_blank' style='font-size:.78rem;color:#38bdf8;text-decoration:none;'>Apply Now →</a>
                </div>""",
                unsafe_allow_html=True
            )
    else:
        st.markdown("""<div class="alert-warn">
            ⚠️ Live India job APIs are unavailable right now. Showing snapshot demand data as fallback.
        </div>""", unsafe_allow_html=True)
        if live_err:
            st.caption(f"API info: {live_err}")
        titles_d=[j["title"] for j in TRENDING_2026]; demand_d=[j["demand"] for j in TRENDING_2026]
        colors_d=["#22c55e" if d>=90 else "#f59e0b" if d>=80 else "#94a3b8" for d in demand_d]
        fig=go.Figure(go.Bar(x=demand_d,y=titles_d,orientation="h",marker_color=colors_d,text=[f"{d}%" for d in demand_d],textposition="outside"))
        fig.update_layout(template="plotly_dark",paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",height=340,xaxis_range=[0,115],margin=dict(l=0,r=80,t=10,b=0),xaxis_title="Demand Score (%)",font=dict(color="#e2e8f0"))
        st.plotly_chart(fig, width="stretch")
# ═══════════════════════════════════════════════════════════════════════════════
# STUDENT PROFILE
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Student Profile":
    st.markdown('<div class="sec-header">👤 Student Profile — Fill Once, Powers All Features</div>', unsafe_allow_html=True)
    st.markdown("""<div class="alert-info">
        ℹ️ <strong>How it works:</strong> Fill in all your details below and click Save & Continue.
        Your saved data automatically powers <strong>Placement Prediction</strong>, <strong>Career Path Prediction</strong>,
        <strong>Skill Gap Analysis</strong>, and <strong>Career Recommendations</strong>.
    </div>""", unsafe_allow_html=True)
    with st.form("profile_form",clear_on_submit=False):
        st.markdown('<div class="form-card"><div class="form-title">🧑 Personal Information</div>', unsafe_allow_html=True)
        p1,p2,p3=st.columns(3)
        with p1:
            name=st.text_input("Full Name *",placeholder="e.g. Arjun Mehta",value=sg("p_name",""))
            email=st.text_input("Email Address",placeholder="arjun@example.com",value=sg("p_email",""))
        with p2:
            phone=st.text_input("Phone Number",placeholder="+91 9876543210",value=sg("p_phone",""))
            gender=st.selectbox("Gender",["Male","Female","Other","Prefer not to say"],index=sg("p_gi",0))
        with p3:
            branch=st.selectbox("Engineering Branch *",BRANCH_OPTIONS,index=sg("p_bi",0))
            grad_yr=st.number_input("Expected Graduation Year",2020,2030,value=sg("p_yr",2025))
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">📚 Academic Scores</div>', unsafe_allow_html=True)
        a1,a2=st.columns(2)
        with a1:
            st.markdown("**10th Standard (SSC)**")
            ssc_p=st.slider("SSC / 10th %",40.0,100.0,sg("p_ssc",70.0),0.5)
            ssc_b=st.selectbox("SSC Board",SSC_BOARD,index=sg("p_ssci",0))
            st.markdown("**12th Standard (HSC / Diploma)**")
            hsc_p=st.slider("12th / HSC %",40.0,100.0,sg("p_hsc",72.0),0.5)
            hsc_b=st.selectbox("12th Board",HSC_BOARD,index=sg("p_hsbi",0))
            hsc_s=st.selectbox("12th Stream",HSC_STREAM,index=sg("p_hssi",0))
        with a2:
            st.markdown("**Under-Graduation (B.Tech / B.E / B.Sc / BCA)**")
            ug_degree=st.selectbox("UG Degree *",UG_DEGREE_OPTIONS,index=sg("p_dti",0))
            deg_p=st.slider("B.Tech / UG CGPA × 10 (e.g. 8.2 CGPA → 82.0)",40.0,100.0,sg("p_deg",72.0),0.5)
            st.markdown("**MBA / PG (if applicable)**")
            spec=st.selectbox("MBA / PG Specialisation",SPEC_OPTIONS,index=sg("p_spi",0))
            etest_p=st.slider("Aptitude / AMCAT Score (%)",40.0,100.0,sg("p_et",65.0),0.5)
            mba_p=st.slider("MBA / PG % (0 if not applicable)",0.0,100.0,sg("p_mba",0.0),0.5)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">🛠 Technical & Soft Skills</div>', unsafe_allow_html=True)
        skills=st.multiselect("Select All Your Skills *",options=ALL_SKILLS,default=sg("p_skills",[]),help="Select every skill you are comfortable using")
        mapped_skills=list(set(SKILL_MAP.get(s,s) for s in skills))
        st.markdown("<p style='color:#64748b;font-size:.78rem;margin:6px 0 0;'>✅ Selected skills will be used for Career Path Prediction after you click <strong>Save & Continue</strong>.</p>", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">📜 Certifications</div>', unsafe_allow_html=True)
        cc1,cc2=st.columns([2,1])
        with cc1:
            certs_sel=st.multiselect("Select Your Certifications",options=CERT_OPTIONS,default=sg("p_certs_list",[]))
        with cc2:
            cert_count=len(certs_sel)
            cert_label="🏆 Excellent" if cert_count>=4 else "✅ Good" if cert_count>=2 else "⚠️ Improve" if cert_count==1 else "❌ None"
            cert_color="#22c55e" if cert_count>=4 else "#38bdf8" if cert_count>=2 else "#f59e0b" if cert_count==1 else "#ef4444"
            st.markdown(f"""<div style='background:#0f172a;border-radius:12px;padding:12px;text-align:center;margin-top:16px;border:1px solid #1e293b;max-width:280px;margin-left:auto;margin-right:auto;'>
                <h2 style='color:{cert_color};margin:0;font-size:2rem;font-weight:900;line-height:1.1;'>{cert_count}</h2>
                <p style='color:#64748b;margin:4px 0 0;font-size:.74rem;'>Certifications</p>
                <p style='color:#94a3b8;margin:5px 0 0;font-size:.78rem;font-weight:600;'>{cert_label}</p>
            </div>""", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">💼 Internship & Work Experience</div>', unsafe_allow_html=True)
        ic1,ic2=st.columns([2,1])
        with ic1:
            intern_type=st.selectbox("Internship / Work Experience *",options=INTERN_OPTIONS,index=sg("p_intern_idx",0))
            intern_co=st.text_input("Internship Company (optional)",placeholder="e.g. Infosys, IIT Madras Lab, Startup",value=sg("p_intern_co",""))
            intern_role=st.text_input("Internship Role (optional)",placeholder="e.g. Data Science Intern, Web Dev Intern",value=sg("p_intern_role",""))
        with ic2:
            workex_val="No" if intern_type=="No internship experience" else "Yes"
            ic="#22c55e" if workex_val=="Yes" else "#ef4444"
            ii="✅" if workex_val=="Yes" else "❌"
            exp_label="Has Experience" if workex_val=="Yes" else "No Experience"
            st.markdown(f"""<div style='background:#0f172a;border-radius:12px;padding:12px;text-align:center;margin-top:16px;border:1px solid #1e293b;max-width:280px;margin-left:auto;margin-right:auto;'>
                <div style='font-size:1.9rem;line-height:1;'>{ii}</div>
                <h3 style='color:{ic};margin:6px 0 3px;font-size:.92rem;font-weight:700;'>{exp_label}</h3>
                <p style='color:#64748b;font-size:.7rem;margin:0;'>Used in ML placement<br>prediction model</p>
            </div>""", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">🔨 Projects</div>', unsafe_allow_html=True)
        prj1,prj2=st.columns([2,1])
        with prj1:
            proj_types=st.multiselect("Types of Projects Completed",options=PROJECT_TYPES,default=sg("p_proj_types",[]))
            proj_tech=st.text_input("Key Technologies Used (optional)",placeholder="e.g. Python, TensorFlow, React",value=sg("p_proj_tech",""))
        with prj2:
            proj_count=len(proj_types)
            proj_label="🏆 Excellent" if proj_count>=4 else "✅ Good" if proj_count>=2 else "⚠️ Build more" if proj_count==1 else "❌ None"
            proj_color="#22c55e" if proj_count>=4 else "#38bdf8" if proj_count>=2 else "#f59e0b" if proj_count==1 else "#ef4444"
            st.markdown(f"""<div style='background:#0f172a;border-radius:12px;padding:12px;text-align:center;margin-top:16px;border:1px solid #1e293b;max-width:280px;margin-left:auto;margin-right:auto;'>
                <h2 style='color:{proj_color};margin:0;font-size:2rem;font-weight:900;line-height:1.1;'>{proj_count}</h2>
                <p style='color:#64748b;margin:4px 0 0;font-size:.74rem;'>Project Types</p>
                <p style='color:#94a3b8;margin:5px 0 0;font-size:.78rem;font-weight:600;'>{proj_label}</p>
            </div>""", unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)
        st.markdown('<div class="form-card"><div class="form-title">🎯 Career Goal & Online Presence</div>', unsafe_allow_html=True)
        gc1,gc2=st.columns(2)
        with gc1:
            comm=st.selectbox("Communication Skill Level",["Beginner","Intermediate","Advanced","Fluent/Expert"],index=sg("p_ci",1))
            target_role=st.selectbox("Target Job Role",list(ROLE_DATA.keys()),index=sg("p_ri",0))
        with gc2:
            linkedin=st.text_input("LinkedIn URL (optional)",placeholder="https://linkedin.com/in/yourname",value=sg("p_linkedin",""))
            github=st.text_input("GitHub URL (optional)",placeholder="https://github.com/yourname",value=sg("p_github",""))
        st.markdown('</div>', unsafe_allow_html=True)
        submitted=st.form_submit_button("🚀 Save & Continue",type="primary",width="stretch")
    if submitted:
        if not name.strip():
            st.error("❌ Full Name is required.")
        else:
            st.session_state.update({
                "p_name":name.strip(),"p_email":email,"p_phone":phone,
                "p_gi":["Male","Female","Other","Prefer not to say"].index(gender),
                "p_bi":BRANCH_OPTIONS.index(branch),"p_yr":grad_yr,
                "p_ssc":ssc_p,"p_ssci":SSC_BOARD.index(ssc_b),
                "p_hsc":hsc_p,"p_hsbi":HSC_BOARD.index(hsc_b),"p_hssi":HSC_STREAM.index(hsc_s),
                "p_dti":UG_DEGREE_OPTIONS.index(ug_degree),"p_deg":deg_p,
                "p_spi":SPEC_OPTIONS.index(spec),"p_et":etest_p,"p_mba":mba_p,
                "p_skills":skills,"p_mapped_skills":mapped_skills,
                "p_certs_list":certs_sel,"p_cert_count":cert_count,
                "p_intern_idx":INTERN_OPTIONS.index(intern_type),
                "p_intern_co":intern_co,"p_intern_role":intern_role,
                "p_proj_types":proj_types,"p_proj_count":proj_count,"p_proj_tech":proj_tech,
                "p_ci":["Beginner","Intermediate","Advanced","Fluent/Expert"].index(comm),
                "p_ri":list(ROLE_DATA.keys()).index(target_role),
                "p_gender":gender,"p_branch":branch,
                "p_ssc_b":map_board(ssc_b),"p_hsc_b":map_board(hsc_b),"p_hsc_s":map_stream(hsc_s),
                "p_deg_t":map_ug_model(ug_degree),"p_career_deg":map_ug_career(ug_degree),
                "p_workex":workex_val,
                "p_spec":spec if spec in ["Mkt&Fin","Mkt&HR","Comm&Mgmt"] else "Mkt&Fin",
                "p_role":target_role,"p_comm":comm,"p_linkedin":linkedin,"p_github":github,
                "p_ug_display":ug_degree,
            })
            st.success("✅ Profile saved! All pages now use your saved details automatically.")
            st.balloons()
    if sg("p_name"):
        st.markdown("---")
        st.subheader("📋 Your Profile Card")
        sk_b=" ".join([f'<span class="badge neu">{s}</span>' for s in sg("p_skills",[])])
        ct_b=" ".join([f'<span class="ctag">📜 {c}</span>' for c in sg("p_certs_list",[])])
        pr_b=" ".join([f'<span class="ctag">🔨 {p}</span>' for p in sg("p_proj_types",[])])
        in_str=f'<span class="ctag">💼 {sg("p_intern_role","Intern")} @ {sg("p_intern_co","—")}</span>' if sg("p_intern_co") else ""
        lnk=f'<a href="{sg("p_linkedin","")}" style="color:#38bdf8;" target="_blank">LinkedIn</a>' if sg("p_linkedin") else ""
        ghk=f'<a href="{sg("p_github","")}" style="color:#e2e8f0;" target="_blank">GitHub</a>' if sg("p_github") else ""
        links=" &nbsp;·&nbsp; ".join(filter(None,[lnk,ghk]))
        links_html=f" &nbsp;·&nbsp; {links}" if links else ""
        workex_icon="✅" if sg("p_workex","No")=="Yes" else "❌"
        skills_empty="<em style='color:#475569;font-size:.8rem;'>No skills added yet</em>"
        skills_html=sk_b if sk_b else skills_empty
        certs_section=f"<p style='color:#94a3b8;font-size:.78rem;margin:14px 0 6px;font-weight:600;text-transform:uppercase;'>📜 Certifications</p>{ct_b}" if ct_b else ""
        projs_section=f"<p style='color:#94a3b8;font-size:.78rem;margin:14px 0 6px;font-weight:600;text-transform:uppercase;'>🔨 Projects</p>{pr_b}" if pr_b else ""
        num_skills=len(sg("p_skills",[]))
        profile_card_html=(
            f"<div class='profile-hero'>"
            f"<h2 style='color:#a78bfa;margin:0 0 4px;font-size:1.7rem;font-weight:900;'>{sg('p_name', '')}</h2>"
            f"<p style='color:#64748b;font-size:.83rem;margin:0 0 14px;'>"
            f"📧 {sg('p_email', '—')} &nbsp;·&nbsp; 📱 {sg('p_phone', '—')} &nbsp;·&nbsp; "
            f"🎓 {sg('p_branch', '—')} &nbsp;·&nbsp; 🗓 Class of {sg('p_yr', 2025)}{links_html}"
            f"</p>"
            f"<div class='stat-grid'>"
            f"<div class='stat-item'><p class='sv' style='color:#22c55e;'>{sg('p_deg', 0)}%</p><p class='sk'>B.Tech %</p></div>"
            f"<div class='stat-item'><p class='sv' style='color:#38bdf8;'>{sg('p_proj_count', 0)}</p><p class='sk'>Projects</p></div>"
            f"<div class='stat-item'><p class='sv' style='color:#fb923c;'>{sg('p_cert_count', 0)}</p><p class='sk'>Certs</p></div>"
            f"<div class='stat-item'><p class='sv' style='color:#a78bfa;'>{workex_icon}</p><p class='sk'>Work Exp</p></div>"
            f"</div>"
            f"<p style='color:#94a3b8;font-size:.78rem;margin:12px 0 6px;font-weight:600;text-transform:uppercase;letter-spacing:.04em;'>🛠 Skills ({num_skills})</p>"
            f"{skills_html}{certs_section}{projs_section}{in_str}"
            f"</div>"
        )
        st.markdown(profile_card_html, unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# PLACEMENT PREDICTION
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Placement Prediction":
    st.markdown('<div class="sec-header">🔮 Placement Prediction — GradientBoosting ML Model (83.7% Accuracy)</div>', unsafe_allow_html=True)
    if not profile_complete(): no_profile_banner()
    st.markdown(f"""<div class="alert-info">
        ✅ Using saved profile for <strong>{sg("p_name","")}</strong> · {sg("p_branch","—")} · Class of {sg("p_yr",2025)}.
        To update, go back to <strong>👤 Student Profile</strong>.
    </div>""", unsafe_allow_html=True)
    c1,c2,c3,c4,c5=st.columns(5)
    c1.metric("SSC %",f"{sg('p_ssc',0)}%")
    c2.metric("12th %",f"{sg('p_hsc',0)}%")
    c3.metric("B.Tech %",f"{sg('p_deg',0)}%")
    c4.metric("Aptitude %",f"{sg('p_et',0)}%")
    c5.metric("Work Exp",sg("p_workex","No"))
    st.markdown("<br>", unsafe_allow_html=True)
    if st.button("🔮 Run Placement Prediction from My Profile",type="primary",width="stretch"):
        mba_val=sg("p_mba",0.0) if sg("p_mba",0.0)>10 else sg("p_deg",70.0)
        prob,pred=predict_placement(sg("p_gender","Male"),sg("p_ssc",70.0),sg("p_ssc_b","Others"),sg("p_hsc",72.0),sg("p_hsc_b","Others"),sg("p_hsc_s","Science"),sg("p_deg",72.0),sg("p_deg_t","Sci&Tech"),sg("p_workex","No"),sg("p_et",65.0),sg("p_spec","Mkt&Fin"),mba_val)
        sk_n=len(sg("p_skills",[])); pr_n=sg("p_proj_count",0); ce_n=sg("p_cert_count",0)
        co_l=sg("p_comm","Beginner"); wi=sg("p_intern_idx",0)
        sk_b=min(sk_n*1.1,11); pr_b=min(pr_n*1.8,9); ce_b=min(ce_n*1.2,7)
        co_b={"Beginner":0,"Intermediate":2,"Advanced":3.5,"Fluent/Expert":5}[co_l]
        in_b=0 if wi==0 else (2 if wi<=2 else 4 if wi<=5 else 6)
        bonus_raw=sk_b+pr_b+ce_b+co_b+in_b
        max_bonus=38.0  # 11 + 9 + 7 + 5 + 6
        bonus_scale=min(max(bonus_raw/max_bonus,0),1)
        adj=prob+((100-prob)*bonus_scale*0.55)
        adj=min(max(adj,0),99.5)
        if adj>=70: col="#22c55e"; verdict="HIGH PLACEMENT PROBABILITY"; ico="✅"
        elif adj>=40: col="#f59e0b"; verdict="MODERATE PLACEMENT PROBABILITY"; ico="⚠️"
        else: col="#ef4444"; verdict="LOW PLACEMENT PROBABILITY"; ico="❌"
        msgs={"✅":"🎉 Strong profile! Academic scores + practical experience make you competitive. Focus on interview prep now.","⚠️":"📌 Decent chances. Gain 1 more internship, 2+ certifications, and build a GitHub portfolio.","❌":"📚 Focus on CGPA, online certifications, projects, and aptitude tests before placement season."}
        st.markdown(f"""<div class="result-box" style='background:#1e293b;border:2px solid {col};'>
            <div style='font-size:3rem;margin-bottom:8px;'>{ico}</div>
            <h1 style='color:{col};font-size:4.5rem;margin:6px 0;font-weight:900;'>{adj:.1f}%</h1>
            <p style='color:{col};font-weight:700;font-size:1rem;margin:0 0 16px;letter-spacing:.05em;text-transform:uppercase;'>{verdict}</p>
            <div class="pbar-wrap"><div class="pbar-fill" style="width:{adj:.0f}%;background:{col};">{adj:.1f}%</div></div>
            <p style='color:#94a3b8;font-size:.9rem;margin:16px 0 0;line-height:1.6;'>{msgs[ico]}</p>
        </div>""", unsafe_allow_html=True)
        st.subheader("📊 Score Breakdown")
        bd={"📚 ML Academic Score (real model)":round(prob,1),"🛠 Skills Bonus":round(sk_b,1),"🔨 Projects Bonus":round(pr_b,1),"📜 Certifications Bonus":round(ce_b,1),"🗣 Communication Bonus":round(co_b,1),"💼 Internship Bonus":round(in_b,1)}
        fig=go.Figure(go.Bar(x=list(bd.values()),y=list(bd.keys()),orientation="h",marker_color=["#6366f1","#22c55e","#38bdf8","#fb923c","#a78bfa","#f59e0b"],text=[f"+{v}" for v in bd.values()],textposition="outside"))
        fig.update_layout(template="plotly_dark",paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",height=280,xaxis_range=[0,max(bd.values())*1.4+5],margin=dict(l=0,r=80,t=0,b=0))
        st.plotly_chart(fig, width="stretch")
        st.subheader("💡 Personalised Action Plan")
        tips=[]
        if sg("p_deg",0)<70: tips.append(("🎓","CGPA Below 7.0","Focus on scoring above 7.5 CGPA. Solve previous year papers, attend extra classes.","#ef4444"))
        if sg("p_workex","No")=="No": tips.append(("💼","No Internship","Apply on Internshala, LinkedIn, WelFound. Even a 1-month internship significantly helps.","#f59e0b"))
        if sg("p_et",0)<65: tips.append(("📐","Low Aptitude Score","Practice on IndiaBix, TCS iON mocks. Target 75%+ in campus aptitude.","#f59e0b"))
        if sk_n<5: tips.append(("🛠","Few Technical Skills","Build at least 5–6 technical skills. Update your profile after learning.","#f59e0b"))
        if pr_n<2: tips.append(("🔨","Limited Projects","Complete 2+ projects and push them to GitHub with documentation.","#f59e0b"))
        if ce_n<2: tips.append(("📜","Few Certifications","Complete NPTEL/Google/AWS free certifications. 2–3 certs boost significantly.","#f59e0b"))
        if co_l=="Beginner": tips.append(("🗣","Weak Communication","Join GD/PI prep groups. Practice HR questions. Attend mock interviews.","#ef4444"))
        if not sg("p_github"): tips.append(("💻","No GitHub Profile","Create GitHub and push your projects. Most tech companies check GitHub.","#94a3b8"))
        if not tips:
            st.markdown('<div class="alert-success">🚀 Excellent profile! Focus on interview prep, company research, and DSA/system design practice.</div>', unsafe_allow_html=True)
        else:
            for ic2,title,desc,c in tips:
                st.markdown(f"""<div style='background:#1e293b;border-left:4px solid {c};border-radius:0 12px 12px 0;padding:14px 18px;margin-bottom:10px;'>
                    <h5 style='color:#e2e8f0;margin:0 0 4px;font-size:.9rem;font-weight:700;'>{ic2} {title}</h5>
                    <p style='color:#94a3b8;margin:0;font-size:.82rem;line-height:1.5;'>{desc}</p>
                </div>""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# CAREER PATH PREDICTION — AUTO from saved profile
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Career Path Prediction":
    st.markdown('<div class="sec-header">🎯 Career Path Prediction — RandomForest ML Model</div>', unsafe_allow_html=True)
    if not profile_complete(): no_profile_banner()
    if not sg("p_mapped_skills") and not sg("p_skills"):
        st.markdown("""<div class="alert-warn">
            ⚠️ <strong>No skills found in your profile!</strong><br>
            Go to <strong>👤 Student Profile</strong>, add your skills, and save. Career Path Prediction reads your skills from the saved profile.
        </div>""", unsafe_allow_html=True); st.stop()
    all_sk=list(career_arts["all_skills"]); kd=list(career_arts["le_degree"].classes_); ks=list(career_arts["le_spec"].classes_)
    profile_deg=sg("p_career_deg","Sci&Tech")
    profile_spec=sg("p_spec","Mkt&Fin")
    profile_mba=sg("p_mba",0.0) if sg("p_mba",0.0)>10 else sg("p_deg",72.0)
    profile_skills_raw=sg("p_mapped_skills",[])
    profile_skills_valid=[s for s in profile_skills_raw if s in all_sk]
    if not profile_skills_valid:
        profile_skills_valid=[s for s in sg("p_skills",[]) if s in all_sk]
    st.markdown(f"""<div class="alert-success">
        ✅ <strong>Profile data loaded automatically</strong> for <strong>{sg("p_name","")}</strong>.<br>
        The ML model runs on your saved degree, specialisation, skills, and academic scores. No manual input needed.
        Update your <strong>👤 Student Profile</strong> to change inputs.
    </div>""", unsafe_allow_html=True)
    st.markdown("---")
    st.subheader("📋 Profile Data Being Used by the ML Model")
    di1,di2,di3,di4=st.columns(4)
    di1.metric("Degree Type",profile_deg if profile_deg in kd else "Sci&Tech")
    di2.metric("Specialisation",profile_spec if profile_spec in ks else "Mkt&Fin")
    di3.metric("Degree %",f"{profile_mba:.1f}%")
    di4.metric("Skills Matched",f"{len(profile_skills_valid)} / {len(all_sk)}")
    if profile_skills_valid:
        sk_str=" ".join([f'<span class="badge has">{s}</span>' for s in profile_skills_valid])
    else:
        sk_str="<span style='color:#64748b;font-size:.8rem;'>No matching model skill tokens found. Add technical skills to your profile.</span>"
    miss_skills=[s for s in sg("p_mapped_skills",[]) if s not in all_sk]
    miss_str=" ".join([f'<span class="badge miss">{s}</span>' for s in miss_skills]) if miss_skills else ""
    miss_section=""
    if miss_str:
        miss_section=f"<p style='color:#64748b;font-size:.75rem;text-transform:uppercase;letter-spacing:.04em;margin:14px 0 8px;'>🔶 Skills Not in Model Vocabulary (ignored):</p>{miss_str}"
    skills_card_html=(
        "<div style='background:#1e293b;border:1px solid #334155;border-radius:14px;padding:18px 20px;margin:12px 0;'>"
        "<p style='color:#64748b;font-size:.75rem;text-transform:uppercase;letter-spacing:.04em;margin:0 0 8px;'>✅ Model Skill Tokens Found in Your Profile:</p>"
        f"{sk_str}{miss_section}"
        f"<p style='color:#475569;font-size:.73rem;margin:10px 0 0;'>Model vocabulary: {', '.join(all_sk)}</p>"
        "</div>"
    )
    st.markdown(skills_card_html, unsafe_allow_html=True)
    if not profile_skills_valid:
        st.markdown(f"""<div class="alert-warn">
            ⚠️ None of your profile skills match the model's vocabulary.<br>
            The model was trained on: <strong>{", ".join(all_sk)}</strong>.<br>
            Update your Student Profile and add skills like Python, SQL, ML, Java, Communication, etc.
        </div>""", unsafe_allow_html=True); st.stop()
    st.markdown("---")
    deg_input=profile_deg if profile_deg in kd else kd[0]
    spec_input=profile_spec if profile_spec in ks else ks[0]
    results=predict_career(deg_input,spec_input,profile_skills_valid,profile_mba)
    labels=[r[0] for r in results]; probs=[round(r[1],1) for r in results]
    colors2=["#22c55e" if p>=30 else "#f59e0b" if p>=10 else "#64748b" for p in probs]
    st.subheader("📊 Career Path Probability Chart")
    fig=go.Figure(go.Bar(x=probs,y=labels,orientation="h",marker_color=colors2,text=[f"{p}%" for p in probs],textposition="outside"))
    fig.update_layout(template="plotly_dark",paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",height=420,xaxis_range=[0,125],margin=dict(l=0,r=80,t=10,b=0),title={"text":f"Career Path Probabilities for {sg('p_name','You')}","font":{"color":"#e2e8f0"}},xaxis_title="Probability (%)")
    st.plotly_chart(fig, width="stretch")
    st.subheader("🏆 Your Top 3 Career Paths")
    for i,(career,pct) in enumerate(results[:3]):
        rd=ROLE_DATA.get(career,{}); c=colors2[i]; medal=["🥇","🥈","🥉"][i]
        user_display=set(sg("p_skills",[])); req_display=set(rd.get("skills",[]))
        hb=" ".join([f'<span class="badge has">{s}</span>' for s in req_display&user_display])
        nb=" ".join([f'<span class="badge miss">{s}</span>' for s in req_display-user_display])
        cs="".join([f"<li style='color:#94a3b8;font-size:.8rem;margin-bottom:4px;'>📘 {x}</li>" for x in rd.get("courses",[])])
        st.markdown(f"""<div class="jcard" style='border-color:{c};'>
            <div style='display:flex;justify-content:space-between;align-items:center;'>
                <h4>{medal} {career}</h4>
                <span style='font-size:1.8rem;font-weight:900;color:{c};'>{pct:.1f}%</span>
            </div>
            <p style='color:#64748b;font-size:.8rem;margin:4px 0 10px;'>💰 {rd.get("salary","—")} &nbsp;·&nbsp; 📈 {rd.get("demand","—")} demand &nbsp;·&nbsp; {rd.get("trend","")}</p>
            <p style='color:#94a3b8;font-size:.75rem;margin:0 0 6px;font-weight:600;'>Your Skills ✅ / Missing Skills ❌:</p>
            {hb}{nb}
            <ul style='margin:12px 0 0;padding-left:16px;'>{cs}</ul>
        </div>""", unsafe_allow_html=True)
# ═══════════════════════════════════════════════════════════════════════════════
# RESUME ANALYZER
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Resume Analyzer":
    st.markdown('<div class="sec-header">📄 Resume Analyzer & ATS Score Checker</div>', unsafe_allow_html=True)
    st.markdown("""<div class="alert-info">
        📌 <strong>How it works:</strong> Upload your resume (PDF or DOCX), select your target job role,
        and get an instant ATS compatibility score + keyword gap analysis.
    </div>""", unsafe_allow_html=True)
    col_r1,col_r2=st.columns([2,1])
    with col_r1:
        role=st.selectbox("🎯 Target Job Role",list(ATS_KW.keys()),index=sg("p_ri",0))
    with col_r2:
        st.markdown(f"<p style='color:#64748b;font-size:.8rem;margin:32px 0 0;'>Checking {len(ATS_KW[role])} ATS keywords for {role}</p>", unsafe_allow_html=True)
    upload=st.file_uploader("📂 Upload Resume (PDF or DOCX)",type=["pdf","docx"])
    if upload:
        text=""
        if upload.name.endswith(".pdf"):
            if PDF_OK:
                with pdfplumber.open(upload) as pdf:
                    for pg in pdf.pages: text+=(pg.extract_text() or "")+" "
            else: st.error("❌ pdfplumber not installed. Run: pip install pdfplumber")
        else:
            if DOCX_OK:
                doc=DocxDoc(io.BytesIO(upload.read())); text=" ".join(p.text for p in doc.paragraphs)
            else: st.error("❌ python-docx not installed. Run: pip install python-docx")
        if text.strip():
            tl=text.lower(); kws=ATS_KW[role]
            found=[k for k in kws if k in tl]; miss=[k for k in kws if k not in tl]
            ats=int(len(found)/len(kws)*100); wc=len(text.split())
            has_em=bool(re.search(r'\b[\w.]+@[\w.]+\.\w+\b',text))
            has_ph=bool(re.search(r'[\+\d][\d\s\-\(\)]{8,}',text))
            has_li="linkedin" in tl; has_gh="github" in tl
            has_ed=any(w in tl for w in ["education","university","college","b.tech","bachelor"])
            has_ex=any(w in tl for w in ["experience","internship","worked","employment"])
            has_sk="skills" in tl; has_pr="project" in tl
            has_obj=any(w in tl for w in ["objective","summary","profile","about"])
            sec_score=sum([has_ed,has_ex,has_sk,has_pr,has_em,has_ph])/6*100
            final=int(ats*.5+sec_score*.3+min(wc/400*100,100)*.2)
            fc="#22c55e" if final>=70 else "#f59e0b" if final>=45 else "#ef4444"
            grade="Excellent ✅" if final>=70 else "Needs Improvement ⚠️" if final>=45 else "Poor ❌"
            m1,m2,m3,m4=st.columns(4)
            m1.markdown(f'<div class="kpi" style="border-color:{fc};"><div class="icon">📊</div><div class="val" style="color:{fc};">{final}%</div><div class="lbl">ATS Score — {grade}</div></div>', unsafe_allow_html=True)
            m2.markdown(f'<div class="kpi"><div class="icon">🔑</div><div class="val" style="color:#38bdf8;">{len(found)}/{len(kws)}</div><div class="lbl">Keywords Found</div></div>', unsafe_allow_html=True)
            m3.markdown(f'<div class="kpi"><div class="icon">📝</div><div class="val" style="color:#a78bfa;">{wc}</div><div class="lbl">Word Count</div></div>', unsafe_allow_html=True)
            m4.markdown(f'<div class="kpi"><div class="icon">📋</div><div class="val" style="color:#fb923c;">{int(sec_score)}%</div><div class="lbl">Section Coverage</div></div>', unsafe_allow_html=True)
            st.markdown("<br>", unsafe_allow_html=True)
            fig_g=go.Figure(go.Indicator(mode="gauge+number+delta",value=final,title={"text":f"ATS Score — {role}","font":{"color":"#e2e8f0","size":16}},gauge={"axis":{"range":[0,100],"tickcolor":"#64748b"},"bar":{"color":fc},"steps":[{"range":[0,45],"color":"#7f1d1d"},{"range":[45,70],"color":"#78350f"},{"range":[70,100],"color":"#14532d"}],"threshold":{"line":{"color":"#fff","width":2},"thickness":0.75,"value":70}},number={"suffix":"%","font":{"color":"#e2e8f0","size":40}},delta={"reference":70,"increasing":{"color":"#22c55e"},"decreasing":{"color":"#ef4444"}}))
            fig_g.update_layout(paper_bgcolor="rgba(0,0,0,0)",font_color="#e2e8f0",height=300)
            st.plotly_chart(fig_g, width="stretch")
            cf,cm=st.columns(2)
            with cf:
                st.markdown("**✅ Found Keywords**")
                st.markdown(" ".join([f'<span class="badge has">{k}</span>' for k in found]) or "*None found*", unsafe_allow_html=True)
            with cm:
                st.markdown("**❌ Missing Keywords**")
                st.markdown(" ".join([f'<span class="badge miss">{k}</span>' for k in miss]) or "🎉 All keywords found!", unsafe_allow_html=True)
            st.markdown("---")
            st.subheader("📋 Resume Section Checklist")
            sections={"📧 Email":has_em,"📞 Phone":has_ph,"🎓 Education":has_ed,"💼 Experience":has_ex,"🛠 Skills":has_sk,"🔨 Projects":has_pr,"📝 Objective/Summary":has_obj,"🔗 LinkedIn":has_li,"💻 GitHub":has_gh}
            cols=st.columns(3)
            for i,(lbl,ok) in enumerate(sections.items()):
                color="#22c55e" if ok else "#ef4444"
                tick="✅" if ok else "❌"
                cols[i%3].markdown(f"<span style='color:{color};font-size:.88rem;'>{tick} {lbl}</span>", unsafe_allow_html=True)
            st.markdown("---")
            st.subheader("💡 Improvement Suggestions")
            sugs=[]
            if miss: sugs.append(f"🔑 Add missing keywords: **{', '.join(miss[:6])}**")
            if not has_li: sugs.append("🔗 Add your LinkedIn profile URL")
            if not has_gh: sugs.append("💻 Add your GitHub profile URL")
            if not has_pr: sugs.append("🔨 Add a 'Projects' section with descriptions")
            if not has_obj: sugs.append("📝 Add a career objective or professional summary")
            if wc<250: sugs.append("📝 Resume too short — expand to 300–500 words")
            if wc>800: sugs.append("✂️ Resume too long — trim under 700 words for freshers")
            if ats<60: sugs.append(f"⚡ ATS keyword match below 60% — add more {role} terminology")
            if sugs:
                for s in sugs:
                    st.markdown(f"<div style='background:#1e293b;border-left:3px solid #f59e0b;border-radius:0 10px 10px 0;padding:10px 14px;margin-bottom:8px;color:#e2e8f0;font-size:.85rem;'>{s}</div>", unsafe_allow_html=True)
            else:
                st.markdown('<div class="alert-success">🚀 Great resume! All key sections present and strong keyword coverage.</div>', unsafe_allow_html=True)
        else: st.warning("⚠️ Could not extract text. Try a text-based PDF or DOCX.")
    else:
        st.markdown("""<div style='background:#1e293b;border:2px dashed #334155;border-radius:16px;padding:40px;text-align:center;margin-top:20px;'>
            <div style='font-size:3rem;margin-bottom:12px;'>📂</div>
            <h3 style='color:#64748b;margin:0 0 8px;font-size:1rem;'>Upload your resume to get started</h3>
            <p style='color:#475569;font-size:.82rem;margin:0;'>Supported: PDF, DOCX</p>
        </div>""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# SKILL GAP ANALYSIS
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Skill Gap Analysis":
    st.markdown('<div class="sec-header">🧩 Skill Gap Analysis & Learning Roadmap</div>', unsafe_allow_html=True)
    if not profile_complete(): no_profile_banner()
    st.markdown(f"""<div class="alert-info">
        ✅ Analysing skill gaps for <strong>{sg("p_name","")}</strong> from your saved profile. Select target role to see what you're missing.
    </div>""", unsafe_allow_html=True)
    all_role_skills=sorted({s for v in ROLE_DATA.values() for s in v["skills"]}|set(career_arts["all_skills"]))
    role=st.selectbox("🎯 Target Role for Gap Analysis",list(ROLE_DATA.keys()),index=sg("p_ri",0))
    valid_defaults=[s for s in sg("p_skills",[]) if s in all_role_skills]
    user_sk2=st.multiselect("Your Skills (auto-filled from profile)",all_role_skills,default=valid_defaults,help="Pre-filled from profile. Add/remove as needed.")
    req=set(ROLE_DATA[role]["skills"]); us=set(user_sk2)
    have=req&us; need=req-us; readiness=int(len(have)/len(req)*100) if req else 0
    g_color="#22c55e" if readiness>=70 else "#f59e0b" if readiness>=40 else "#ef4444"
    fig_g=go.Figure(go.Indicator(mode="gauge+number",value=readiness,title={"text":f"Skill Readiness for {role}","font":{"color":"#e2e8f0","size":16}},gauge={"axis":{"range":[0,100],"tickcolor":"#64748b"},"bar":{"color":g_color},"steps":[{"range":[0,40],"color":"#7f1d1d"},{"range":[40,70],"color":"#78350f"},{"range":[70,100],"color":"#14532d"}]},number={"suffix":"%","font":{"color":"#e2e8f0","size":48}}))
    fig_g.update_layout(paper_bgcolor="rgba(0,0,0,0)",font_color="#e2e8f0",height=290)
    st.plotly_chart(fig_g, width="stretch")
    ch2,cn2=st.columns(2)
    with ch2:
        st.markdown("**✅ Skills You Have**")
        st.markdown(" ".join([f'<span class="badge has">{s}</span>' for s in sorted(have)]) or "*None yet*", unsafe_allow_html=True)
    with cn2:
        st.markdown("**❌ Skills to Learn**")
        st.markdown(" ".join([f'<span class="badge miss">{s}</span>' for s in sorted(need)]) or "🎉 You have all required skills!", unsafe_allow_html=True)
    if need:
        st.markdown("---"); st.subheader("🗺 Personalised Learning Roadmap")
        st.markdown(f"<p style='color:#64748b;font-size:.85rem;'>You need <strong style='color:#e2e8f0;'>{len(need)}</strong> more skills for <strong style='color:#a78bfa;'>{role}</strong>:</p>", unsafe_allow_html=True)
        for sk in sorted(need):
            with st.expander(f"📘 {sk} — Step-by-step guide"):
                path=LEARNING_ROADMAP.get(sk,f"Search '{sk} tutorial for beginners' on YouTube → practice → build 1 project on GitHub.")
                steps_learn=[s.strip() for s in path.split("→")]
                for i,step in enumerate(steps_learn):
                    st.markdown(f"""<div class="step-card" style="border-left-color:#6366f1;">
                        <div style='display:flex;align-items:center;gap:12px;'>
                            <div style='background:#6366f1;color:#fff;border-radius:50%;width:26px;height:26px;
                                 display:flex;align-items:center;justify-content:center;font-weight:800;font-size:.8rem;flex-shrink:0;'>{i+1}</div>
                            <p style='color:#e2e8f0;margin:0;font-size:.86rem;'>{step}</p>
                        </div>
                    </div>""", unsafe_allow_html=True)
    else:
        st.markdown(f'<div class="alert-success">🚀 You have all required skills for <strong>{role}</strong>! Focus on projects and interview practice.</div>', unsafe_allow_html=True)
    st.markdown("---"); st.subheader("📊 Your Readiness Across All Roles")
    all_readiness={}
    for r in ROLE_DATA:
        rq=set(ROLE_DATA[r]["skills"]); all_readiness[r]=int(len(rq&us)/len(rq)*100) if rq else 0
    sorted_ready=sorted(all_readiness.items(),key=lambda x:x[1],reverse=True)
    fig_bar=go.Figure(go.Bar(x=[v for _,v in sorted_ready],y=[k for k,_ in sorted_ready],orientation="h",marker_color=["#22c55e" if v>=70 else "#f59e0b" if v>=40 else "#ef4444" for _,v in sorted_ready],text=[f"{v}%" for _,v in sorted_ready],textposition="outside"))
    fig_bar.update_layout(template="plotly_dark",paper_bgcolor="rgba(0,0,0,0)",plot_bgcolor="rgba(0,0,0,0)",height=360,xaxis_range=[0,115],margin=dict(l=0,r=60,t=10,b=0))
    st.plotly_chart(fig_bar, width="stretch")

# ═══════════════════════════════════════════════════════════════════════════════
# CAREER RECOMMENDATIONS
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Career Recommendations":
    st.markdown('<div class="sec-header">💡 Personalised Career Recommendations</div>', unsafe_allow_html=True)
    if not profile_complete(): no_profile_banner()
    st.markdown(f"""<div class="alert-info">
        ✅ Generating personalised recommendations for <strong>{sg("p_name","")}</strong>
        based on skills, academic scores, projects, and certifications from your saved profile.
    </div>""", unsafe_allow_html=True)
    user_sk3=set(sg("p_skills",[])); deg_p=sg("p_deg",0); proj=sg("p_proj_count",0); cert=sg("p_cert_count",0); intern=1 if sg("p_workex","No")=="Yes" else 0
    role_scores={}
    for r,data in ROLE_DATA.items():
        req=set(data["skills"]); match=len(req&user_sk3)/len(req)*100 if req else 0
        match+=max(0,(deg_p-60)*.2)+proj*1.5+cert*1.0+intern*5.0; role_scores[r]=min(match,100)
    sorted_roles=sorted(role_scores.items(),key=lambda x:x[1],reverse=True)
    top_role=sorted_roles[0][0]; top_score=sorted_roles[0][1]
    st.markdown(f"""<div style='background:linear-gradient(135deg,#1e293b,#0f172a);border:2px solid #22c55e;border-radius:18px;padding:24px 28px;margin-bottom:24px;'>
        <div style='display:flex;align-items:center;gap:16px;'>
            <div style='font-size:2.5rem;'>🏆</div>
            <div>
                <h3 style='color:#22c55e;margin:0 0 4px;font-size:1.2rem;font-weight:800;'>Best Match: {top_role}</h3>
                <p style='color:#64748b;margin:0;font-size:.88rem;'>{top_score:.0f}% skill match · 💰 {ROLE_DATA[top_role]["salary"]} · {ROLE_DATA[top_role]["trend"]}</p>
            </div>
        </div>
    </div>""", unsafe_allow_html=True)
    for i,(role,score) in enumerate(sorted_roles[:6]):
        data=ROLE_DATA[role]; color="#22c55e" if score>=60 else "#f59e0b" if score>=35 else "#ef4444"
        medal=["🥇","🥈","🥉","4️⃣","5️⃣","6️⃣"][i]
        with st.expander(f"{medal} {role} — {score:.0f}% match  |  💰 {data['salary']}  |  {data['trend']}",expanded=(i==0)):
            ca4,cb4=st.columns([3,1])
            with ca4:
                rs=set(data["skills"]); hv=rs&user_sk3; nd=rs-user_sk3
                st.markdown(" ".join([f'<span class="badge has">{s}</span>' for s in hv])+" ".join([f'<span class="badge miss">{s}</span>' for s in nd]), unsafe_allow_html=True)
                st.markdown("<br>", unsafe_allow_html=True)
                st.markdown("**📘 Recommended Courses:**")
                for c in data["courses"]: st.markdown(f"- {c}")
                if nd: st.markdown(f"<br><p style='color:#94a3b8;font-size:.8rem;'>💡 <strong>Quick win:</strong> Focus on {list(nd)[0]} first — highest impact for this role.</p>", unsafe_allow_html=True)
            with cb4:
                fig_d=go.Figure(go.Pie(values=[score,100-score],hole=.68,marker_colors=[color,"#1e293b"],textinfo="none"))
                fig_d.add_annotation(text=f"{score:.0f}%",x=.5,y=.5,font=dict(size=22,color=color),showarrow=False)
                fig_d.update_layout(showlegend=False,paper_bgcolor="rgba(0,0,0,0)",margin=dict(l=0,r=0,t=0,b=0),height=170)
                st.plotly_chart(fig_d, width="stretch", key=f"career_reco_donut_{i}_{role}")
# ═══════════════════════════════════════════════════════════════════════════════
# TRENDING JOBS 2026
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "Trending Jobs 2026":
    st.markdown('<div class="sec-header">🔥 Live India Tech Jobs Stream</div>', unsafe_allow_html=True)
    st.markdown("""<div class="alert-info">
        📡 Real-time openings pulled from public jobs APIs and refreshed every 15 minutes.
        India openings are prioritized; when India-tagged jobs are fewer, global remote tech jobs are added.
    </div>""", unsafe_allow_html=True)

    live_jobs, live_err = fetch_live_india_jobs(max_jobs=220)
    if live_jobs:
        role_counts = get_live_job_role_counts(live_jobs, top_n=10)
        india_count = sum(1 for j in live_jobs if j.get("market_tag") == "India")
        remote_count = sum(1 for j in live_jobs if j.get("market_tag") == "Global Remote")
        m1, m2, m3 = st.columns(3)
        m1.markdown(f'<div class="kpi"><div class="icon">🟢</div><div class="val" style="color:#22c55e;">{india_count}</div><div class="lbl">India Jobs</div></div>', unsafe_allow_html=True)
        m2.markdown(f'<div class="kpi"><div class="icon">🌐</div><div class="val" style="color:#38bdf8;">{remote_count}</div><div class="lbl">Remote Tech Jobs</div></div>', unsafe_allow_html=True)
        m3.markdown(f'<div class="kpi"><div class="icon">⏱</div><div class="val" style="color:#a78bfa;font-size:1.1rem;">{pd.Timestamp.now().strftime("%H:%M")}</div><div class="lbl">Last Sync Time</div></div>', unsafe_allow_html=True)

        st.markdown("<br>", unsafe_allow_html=True)
        st.subheader("📊 Live Job Openings by Role")
        rc_labels = [x[0] for x in role_counts][::-1]
        rc_vals = [x[1] for x in role_counts][::-1]
        rc_colors = ["#22c55e" if v >= 8 else "#f59e0b" if v >= 4 else "#94a3b8" for v in rc_vals]
        fig_t = go.Figure(go.Bar(
            x=rc_vals,
            y=rc_labels,
            orientation="h",
            marker_color=rc_colors,
            text=[f"{v} jobs" for v in rc_vals],
            textposition="outside"
        ))
        fig_t.update_layout(
            template="plotly_dark",
            paper_bgcolor="rgba(0,0,0,0)",
            plot_bgcolor="rgba(0,0,0,0)",
            height=390,
            margin=dict(l=0, r=80, t=10, b=0),
            xaxis_title="Number of open jobs (live)",
            font=dict(color="#e2e8f0")
        )
        st.plotly_chart(fig_t, width="stretch")

        st.subheader("🔴 Latest Openings")
        for job in live_jobs[:25]:
            title = html.escape(job.get("title", "Tech Role"))
            company = html.escape(job.get("company", "Unknown"))
            location = html.escape(job.get("location", "India"))
            source = html.escape(job.get("source", "API"))
            posted = html.escape(str(job.get("posted", "")))
            role = html.escape(job.get("role", "Other Tech"))
            tag = html.escape(job.get("market_tag", "Live"))
            url = html.escape(job.get("url", "#"))
            st.markdown(
                f"""<div class='jcard'>
                    <div style='display:flex;justify-content:space-between;align-items:start;'>
                        <div>
                            <h4>💼 {title}</h4>
                            <p style='color:#94a3b8;font-size:.8rem;margin:4px 0;'>🏢 {company} · 📍 {location}</p>
                            <p style='color:#64748b;font-size:.76rem;margin:0;'>Role Bucket: {role} · {tag} · Source: {source}</p>
                        </div>
                        <div style='text-align:right;'>
                            <p style='color:#64748b;font-size:.68rem;margin:0 0 6px;'>Posted</p>
                            <p style='color:#e2e8f0;font-size:.75rem;margin:0;'>{posted[:16] if posted else 'Recent'}</p>
                        </div>
                    </div>
                    <a href='{url}' target='_blank' style='font-size:.82rem;color:#38bdf8;text-decoration:none;'>Apply Now →</a>
                </div>""",
                unsafe_allow_html=True
            )
        if live_err:
            st.caption(f"Partial API info: {live_err}")
    else:
        st.markdown("""<div class="alert-warn">
            ⚠️ Could not fetch live India jobs right now. Showing static fallback trends.
        </div>""", unsafe_allow_html=True)
        if live_err:
            st.caption(f"API info: {live_err}")
        for job in TRENDING_2026:
            dc="#22c55e" if job["demand"]>=90 else "#f59e0b" if job["demand"]>=80 else "#94a3b8"
            st.markdown(
                f"""<div class='jcard' style='border-color:{dc};'>
                    <h4>📈 {job['title']}</h4>
                    <p style='color:#94a3b8;font-size:.84rem;margin:8px 0;'>💡 {job['note']}</p>
                    <p style='color:#64748b;font-size:.78rem;margin:0;'>Fallback demand score: {job['demand']}%</p>
                </div>""",
                unsafe_allow_html=True
            )

# ═══════════════════════════════════════════════════════════════════════════════
# ABOUT
# ═══════════════════════════════════════════════════════════════════════════════
elif page == "About":
    st.markdown('<div class="sec-header">ℹ️ About This Platform</div>', unsafe_allow_html=True)
    st.markdown("""<div style='background:linear-gradient(135deg,#1e293b,#0f172a);border:1px solid #334155;border-radius:20px;padding:28px 32px;'>
        <h2 style='color:#a78bfa;margin:0 0 16px;font-size:1.3rem;font-weight:800;'>🎓 AI Career Guidance & Job Placement Prediction System</h2>
        <p style='color:#94a3b8;font-size:.88rem;line-height:1.7;margin:0;'>
            An industry-grade career intelligence platform for B.Tech students. Fill your profile once — the system automatically
            powers all AI features: placement prediction, career path prediction, skill gap analysis, and personalised recommendations.
        </p>
    </div>""", unsafe_allow_html=True)
    st.markdown("<br>", unsafe_allow_html=True)
    col_a,col_b=st.columns(2)
    with col_a:
        st.markdown("""<div class="form-card"><div class="form-title">🤖 Placement Model</div>
            <table style='width:100%;border-collapse:collapse;font-size:.84rem;'>
                <tr><td style='color:#64748b;padding:6px 0;'>Algorithm</td><td style='color:#e2e8f0;'>GradientBoostingClassifier</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Task</td><td style='color:#22c55e;'>Placed / Not Placed prediction</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Accuracy</td><td style='color:#e2e8f0;'><strong>83.7%</strong></td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Dataset</td><td style='color:#e2e8f0;'>Job_Placement_Data.csv (215 records)</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Features</td><td style='color:#e2e8f0;'>12 academic + experience features</td></tr>
            </table></div>""", unsafe_allow_html=True)
    with col_b:
        st.markdown("""<div class="form-card"><div class="form-title">🎯 Career Path Model</div>
            <table style='width:100%;border-collapse:collapse;font-size:.84rem;'>
                <tr><td style='color:#64748b;padding:6px 0;'>Algorithm</td><td style='color:#e2e8f0;'>RandomForestClassifier</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Task</td><td style='color:#22c55e;'>Career path prediction (10 paths)</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Dataset</td><td style='color:#e2e8f0;'>career_path_data.csv</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Input</td><td style='color:#e2e8f0;'>Degree + Spec + Skills + % from profile</td></tr>
                <tr><td style='color:#64748b;padding:6px 0;'>Output</td><td style='color:#e2e8f0;'>Probability for each career path</td></tr>
            </table></div>""", unsafe_allow_html=True)
    st.markdown("""<div class="form-card"><div class="form-title">🚀 How to Run</div>
        <pre style='background:#0f172a;border-radius:10px;padding:16px;color:#e2e8f0;font-size:.82rem;line-height:1.7;overflow-x:auto;'>
# 1. Install dependencies
pip install -r requirements.txt

# 2. Train ML models (generates .pkl files)
python train_models.py

# 3. Launch the app
streamlit run app.py
        </pre></div>""", unsafe_allow_html=True)
    st.markdown("""<div class="form-card"><div class="form-title">📋 All Features</div>
        <div style='display:grid;grid-template-columns:1fr 1fr;gap:10px;font-size:.84rem;'>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Student Profile (one-time fill)</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Placement ML Prediction from profile</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Career Path ML (auto from profile)</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Resume ATS Analyzer (PDF/DOCX)</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Skill Gap Analysis + Learning Roadmap</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Personalised Career Recommendations</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Trending Jobs 2026 + Your Match %</span></div>
            <div><span style='color:#22c55e;'>✅</span> <span style='color:#e2e8f0;'>Interactive Plotly Charts & Radar</span></div>
        </div></div>""", unsafe_allow_html=True)

st.markdown("<hr><p style='text-align:center;color:#334155;font-size:.74rem;margin:20px 0;'>🎓 AI Career Compass · B.Tech Edition 2026 · GradientBoosting + RandomForest ML · Built with Streamlit</p>", unsafe_allow_html=True)
