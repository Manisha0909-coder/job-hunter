import re, os, json, hashlib, smtplib, datetime as dt
import requests, pandas as pd, streamlit as st
from email.message import EmailMessage
from docx import Document
from docx.shared import Pt, Inches
from pypdf import PdfReader

import resume_builder

KEYWORDS=["llm","genai","generative ai","rag","agent","ai engineer","applied ai","evaluation","mlops","llmops","conversational","prompt","ai solutions","ai product","nlp","ai safety","ai quality",
          "machine learning","ml engineer","data scientist","research engineer","research scientist","applied scientist","member of technical staff","ai researcher","ai scientist",
          "deep learning","computer vision","nlp engineer","ai/ml","ai platform","applied ml","ml infrastructure","foundation model","llm engineer","prompt engineer","ai architect"]
DESC_KEYWORDS=["llm","genai","generative ai","rag ","retrieval augmented generation","langchain","langgraph","vector database","embeddings","fine-tuning","fine tuning",
               "prompt engineering","ai agent","mlops","llmops","transformer model","foundation model","machine learning model","nlp model","openai api","hugging face"]
SECURE=["google","microsoft","amazon","aws","oracle","sap","salesforce","servicenow","adobe","workday","jpmorgan","goldman","visa","mastercard","accenture","deloitte","ibm","nvidia","anthropic","openai","cohere","atlassian","shopify","stripe","siemens","philips","roche","cisco","intel","dell","paypal","thoughtworks","elastic","databricks","snowflake","mongodb","gitlab","zapier","canonical","automattic",
        "mistral","perplexity","hugging face","huggingface","scale ai","xai","together ai","groq","meta","apple","netflix","uber","linkedin","deepmind","figma","notion","razorpay","freshworks","postman","zoho","flipkart","swiggy","phonepe"]
HDR={"User-Agent":"job-hunter/1.0"}

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
GENERATED_DIR = os.path.join(BASE_DIR, "generated")
TRACKER_PATH = os.path.join(BASE_DIR, "applications.xlsx")
MASTER_RESUME_PATH = os.path.join(BASE_DIR, "resume_master.json")

STATUS_OPTIONS = ["Not Applied", "Draft Ready", "Applied", "Interview", "Rejected", "Offer"]
TRACKER_COLUMNS = ["job_id","title","company","location","source","url","score","status",
                   "resume_path","cover_letter_path","email_subject","email_body","recruiter_email",
                   "generated_at","updated_at","sent_at"]

SMTP_PRESETS = {
    "Gmail": ("smtp.gmail.com", 587),
    "Outlook / Office365": ("smtp.office365.com", 587),
}

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}")
EMAIL_BLOCKLIST_DOMAINS = {"example.com","sentry.io","wixpress.com","yourcompany.com",
                            "domain.com","email.com","company.com","noreply.github.com"}
EMAIL_BAD_LOCALPART = re.compile(r"accommodat|^ada[-_.]|privacy|unsubscribe|webmaster|no.?reply|^support$|press|media|^legal$|security|billing|^sales$")
EMAIL_GOOD_LOCALPART = re.compile(r"job|career|recruit|talent|hiring|^hr|apply|people")

def find_recruiter_email(description):
    candidates = []
    for m in EMAIL_RE.findall(description or ""):
        local, _, domain = m.partition("@")
        if domain.lower() in EMAIL_BLOCKLIST_DOMAINS: continue
        if EMAIL_BAD_LOCALPART.search(local.lower()): continue
        candidates.append(m)
    if not candidates:
        return ""
    preferred = [c for c in candidates if EMAIL_GOOD_LOCALPART.search(c.split("@")[0].lower())]
    return (preferred or candidates)[0]

def parse(s):
    try: return pd.to_datetime(s,utc=True)
    except Exception: return pd.NaT

def get(url,**k):
    try: return requests.get(url,headers=HDR,timeout=20,**k)
    except Exception: return None

def strip_html(html):
    if not html: return ""
    text = re.sub(r"<[^>]+>", " ", html)
    text = re.sub(r"\s+", " ", text).strip()
    return text[:3000]

def remotive():
    r=get("https://remotive.com/api/remote-jobs",params={"search":"AI","limit":200}); out=[]; skipped=0
    for j in (r.json().get("jobs",[]) if r and r.ok else []):
        try:
            out.append(dict(source="Remotive",title=j["title"],company=j.get("company_name",""),location=j.get("candidate_required_location",""),salary=j.get("salary",""),posted=parse(j.get("publication_date")),url=j.get("url",""),description=strip_html(j.get("description","")),remote=True))
        except Exception: skipped+=1
    return out, skipped

def arbeitnow():
    r=get("https://www.arbeitnow.com/api/job-board-api"); out=[]; skipped=0
    for j in (r.json().get("data",[]) if r and r.ok else []):
        try:
            out.append(dict(source="Arbeitnow",title=j["title"],company=j.get("company_name",""),location=j.get("location",""),salary="",posted=pd.to_datetime(j.get("created_at"),unit="s",utc=True),url=j.get("url",""),description=strip_html(j.get("description","")),remote=bool(j.get("remote",False))))
        except Exception: skipped+=1
    return out, skipped

def remoteok():
    r=get("https://remoteok.com/api"); out=[]; skipped=0
    for j in (r.json()[1:] if r and r.ok else []):
        try:
            s=f"${j.get('salary_min')}-{j.get('salary_max')}" if j.get("salary_min") else ""
            out.append(dict(source="RemoteOK",title=j.get("position",""),company=j.get("company",""),location=j.get("location","Remote"),salary=s,posted=parse(j.get("date")),url=j.get("url",""),description=strip_html(j.get("description","")),remote=True))
        except Exception: skipped+=1
    return out, skipped

def jobicy():
    r=get("https://jobicy.com/api/v2/remote-jobs",params={"count":100,"tag":"ai"}); out=[]; skipped=0
    for j in (r.json().get("jobs",[]) if r and r.ok else []):
        try:
            s=f"{j.get('salaryMin','')}-{j.get('salaryMax','')} {j.get('salaryCurrency','')}" if j.get("salaryMin") else ""
            out.append(dict(source="Jobicy",title=j.get("jobTitle",""),company=j.get("companyName",""),location=j.get("jobGeo",""),salary=s,posted=parse(j.get("pubDate")),url=j.get("url",""),description=strip_html(j.get("jobDescription","")),remote=True))
        except Exception: skipped+=1
    return out, skipped

def adzuna(app_id,app_key,hours,home_city="Bangalore",what="LLM AI engineer",country="in"):
    out=[]; skipped=0
    if not app_id: return out, skipped
    max_days_old = max(1, -(-hours // 24))  # ceil(hours/24), so the slider actually controls Adzuna's lookback too
    r=get(f"https://api.adzuna.com/v1/api/jobs/{country}/search/1",params=dict(app_id=app_id,app_key=app_key,what=what,where=home_city,max_days_old=max_days_old,results_per_page=50,sort_by="date"))
    for j in (r.json().get("results",[]) if r and r.ok else []):
        try:
            out.append(dict(source="Adzuna",title=j["title"],company=j.get("company",{}).get("display_name",""),location=j.get("location",{}).get("display_name",""),salary=f"{j.get('salary_min','')}-{j.get('salary_max','')}",posted=parse(j.get("created")),url=j.get("redirect_url",""),description=strip_html(j.get("description","")),remote=True))
        except Exception: skipped+=1
    return out, skipped

WORK_MODES = ["Remote", "Hybrid", "Office", "Unknown"]

def classify_work_mode(r):
    text = f"{r.get('location','')} {r.get('title','')} {r.get('description','')}".lower()
    is_hybrid = bool(re.search(r"\bhybrid\b", text))
    is_remote = bool(r.get("remote", False)) or bool(re.search(r"\bremote\b|work from home|\bwfh\b|anywhere|worldwide", text))
    is_office = bool(re.search(r"\bonsite\b|on-site|office[- ]based|in[- ]office|in[- ]person|from office|from the office|work from office", text))
    if is_hybrid: return "Hybrid"
    if is_remote: return "Remote"
    if is_office: return "Office"
    return "Unknown"

LPA_RE = re.compile(r"(\d+(?:\.\d+)?)\s*(?:lpa|lakhs?|lac)", re.I)
INR_LAKH_GROUP_RE = re.compile(r"\d{1,2},\d{2},\d{3}")

def has_high_salary(salary_text):
    s = str(salary_text).lower()
    for m in LPA_RE.finditer(s):
        try:
            if float(m.group(1)) >= 15: return True
        except ValueError: pass
    if INR_LAKH_GROUP_RE.search(s): return True
    return bool(re.search(r"1\d\d,?\d{3}|1\d\dk|[2-9]\d\d,?\d{3}", s))

def score(r,title_keywords):
    t=r["title"].lower(); loc=str(r["location"]).lower()
    s=sum(k in t for k in title_keywords)*2
    s+=5 if any(c in str(r["company"]).lower() for c in SECURE) else 0
    s+=2 if (not loc or re.search(r"remote|anywhere|india|worldwide|apac|asia",loc+" "+t)) else 0
    s+=3 if has_high_salary(r["salary"]) else 0
    return s

def passes_keyword_filter(r,title_keywords,desc_keywords):
    t = r["title"].lower()
    if any(k in t for k in title_keywords): return True
    d = str(r.get("description","")).lower()
    return any(k in d for k in desc_keywords)

def run(hours,app_id,app_key,title_keywords,desc_keywords,home_city="Bangalore"):
    source_stats = {}
    jobs = []
    for name, fn in [("Remotive", remotive), ("Arbeitnow", arbeitnow), ("RemoteOK", remoteok), ("Jobicy", jobicy)]:
        try:
            out, skipped = fn()
            jobs += out
            source_stats[name] = dict(count=len(out), skipped=skipped, error=None)
        except Exception as e:
            source_stats[name] = dict(count=0, skipped=0, error=str(e))
    try:
        out, skipped = adzuna(app_id, app_key, hours, home_city=home_city)
        jobs += out
        source_stats["Adzuna"] = dict(count=len(out), skipped=skipped, error=None) if app_id else dict(count=0, skipped=0, error="no App ID set")
    except Exception as e:
        source_stats["Adzuna"] = dict(count=0, skipped=0, error=str(e))

    df=pd.DataFrame(jobs)
    if df.empty: return df, source_stats
    df=df[df.posted.notna()]
    df=df[df.posted>=pd.Timestamp.now(tz="UTC")-pd.Timedelta(hours=hours)]
    df=df[df.apply(lambda r: passes_keyword_filter(r,title_keywords,desc_keywords),axis=1)].copy()
    if df.empty: return df, source_stats
    df["score"]=df.apply(lambda r: score(r,title_keywords),axis=1)
    df["secure_company"]=df.company.str.lower().apply(lambda c:any(s in c for s in SECURE))
    df["work_mode"]=df.apply(classify_work_mode,axis=1)
    df=df.sort_values(["score","posted"],ascending=False).drop_duplicates(["title","company"],keep="first")
    return df, source_stats

# ---------------- application tracker ----------------

def job_id_for(url, title, company):
    key = url or f"{title}|{company}"
    return hashlib.md5(str(key).encode("utf-8")).hexdigest()[:12]

def load_tracker():
    if os.path.exists(TRACKER_PATH):
        df = pd.read_excel(TRACKER_PATH, dtype=str)
        for c in TRACKER_COLUMNS:
            if c not in df.columns: df[c] = ""
        return df[TRACKER_COLUMNS].fillna("")
    return pd.DataFrame(columns=TRACKER_COLUMNS)

def save_tracker(df):
    df.to_excel(TRACKER_PATH, index=False)

def upsert_tracker(rows):
    df = load_tracker()
    for row in rows:
        row = {k: ("" if v is None else v) for k, v in row.items()}
        mask = df["job_id"] == row["job_id"]
        if mask.any():
            for k, v in row.items():
                df.loc[mask, k] = v
        else:
            full = {c: row.get(c, "") for c in TRACKER_COLUMNS}
            df = pd.concat([df, pd.DataFrame([full])], ignore_index=True)
    save_tracker(df)
    return df

# ---------------- application pack generation ----------------

def load_master_resume():
    with open(MASTER_RESUME_PATH, encoding="utf-8") as f:
        return json.load(f)

STOPWORDS = {"the","and","for","with","you","your","our","are","will","have","this","that",
             "from","into","who","can","all","not","but","its","using","use","per","via",
             "about","over","than","then","they","them","their","role","team","work","job",
             "years","year","experience","strong","good","excellent","ability","skills",
             "including","etc","such","also","more","most","any","new","well","looking",
             "join","company","candidate","candidates","required","preferred","responsible",
             "responsibilities","requirements","qualifications","benefits","apply","please"}

def tokenize(text):
    return {w for w in re.findall(r"[a-zA-Z][a-zA-Z0-9+#./\-]{2,}", (text or "").lower())
            if w not in STOPWORDS}

def overlap_score(job_tokens, candidate_text):
    return len(job_tokens & tokenize(candidate_text))

# ---------------- profile-driven config (derived from the uploaded resume) ----------------

def derive_title_keywords(master):
    titles = {t.strip().lower() for t in master.get("target_titles", []) if t and t.strip()}
    return sorted(titles | set(KEYWORDS)) if titles else KEYWORDS

def derive_desc_keywords(master):
    skills_text = " ".join(f"{s.get('label','')} {s.get('items','')}" for s in master.get("skills", []))
    derived = tokenize(skills_text)
    return sorted(derived | set(DESC_KEYWORDS)) if derived else DESC_KEYWORDS

def derive_home_city(master):
    return (master.get("home_city") or "Bangalore").strip() or "Bangalore"

# ---------------- resume upload: text extraction + heuristic parsing ----------------

def extract_resume_text(uploaded_file):
    name = (uploaded_file.name or "").lower()
    if name.endswith(".pdf"):
        reader = PdfReader(uploaded_file)
        return "\n".join(page.extract_text() or "" for page in reader.pages)
    doc = Document(uploaded_file)
    return "\n".join(p.text for p in doc.paragraphs)

SECTION_ALIASES = {
    "summary": ["summary", "professional summary", "about", "profile", "objective"],
    "skills": ["skills", "technical skills", "core skills", "core technical skills", "skills summary"],
    "experience": ["experience", "professional experience", "work experience", "employment history",
                   "career history", "work history"],
    "projects": ["projects", "key projects", "personal projects", "academic projects"],
    "education": ["education", "academic background", "education & certifications", "education and certifications"],
    "certifications": ["certifications", "certificates", "licenses", "certifications & courses"],
    "achievements": ["achievements", "awards", "achievements & awards", "accomplishments"],
}
DATE_RANGE_RE = re.compile(r"(19|20)\d{2}.{0,25}?(–|-|to|–)\s*((19|20)\d{2}|present|current)", re.I)
EMAIL_FIND_RE = re.compile(r"[\w.+-]+@[\w-]+\.[\w.-]+")
PHONE_FIND_RE = re.compile(r"\+?\d[\d\-\s]{7,}\d")
URL_FIND_RE = re.compile(r"(linkedin\.com/\S+|github\.com/\S+)", re.I)

def _match_section(line):
    cleaned = re.sub(r"[^a-z& ]", "", line.lower()).strip()
    for key, aliases in SECTION_ALIASES.items():
        if cleaned in aliases:
            return key
    return None

def _split_entries(section_lines, require_date):
    if require_date:
        boundaries = [i for i, l in enumerate(section_lines) if DATE_RANGE_RE.search(l)]
    else:
        boundaries = [i for i, l in enumerate(section_lines) if (len(l) < 140 and not l.endswith(".")) or "|" in l]
    if not boundaries:
        return [{"meta": "", "title_line": "", "bullets": section_lines}] if section_lines else []
    entries = []
    for bi, start in enumerate(boundaries):
        end = boundaries[bi + 1] if bi + 1 < len(boundaries) else len(section_lines)
        meta_line = section_lines[start]
        next_idx = start + 1
        title_line = ""
        if next_idx < end and not DATE_RANGE_RE.search(section_lines[next_idx]) \
                and len(section_lines[next_idx]) < 100 and not section_lines[next_idx].endswith("."):
            title_line = section_lines[next_idx]
            next_idx += 1
        entries.append({"meta": meta_line, "title_line": title_line, "bullets": section_lines[next_idx:end]})
    return entries

def _parse_experience_header(meta_line, title_line):
    # Resumes built by this app's own resume_builder.py render a header as
    # "{title} | {company}\t{location} | {dates}" on a single line — parse that
    # directly instead of the generic comma-split, which misreads it.
    if "\t" in meta_line and "|" in meta_line:
        left, _, right = meta_line.partition("\t")
        left_parts = [p.strip() for p in left.split("|")]
        right_parts = [p.strip() for p in right.split("|")]
        title = left_parts[0] if left_parts else ""
        company = left_parts[1] if len(left_parts) > 1 else ""
        location = right_parts[0] if len(right_parts) > 1 else ""
        dates = right_parts[-1] if right_parts else ""
        return title, company, location, dates
    m = DATE_RANGE_RE.search(meta_line)
    dates = m.group(0) if m else ""
    rest = (meta_line[:m.start()] + meta_line[m.end():]).strip(" ,|\t") if m else meta_line
    parts = [p.strip() for p in rest.split(",") if p.strip()]
    company = parts[0] if parts else rest
    location = parts[1] if len(parts) > 1 else ""
    return title_line, company, location, dates

def parse_resume_text(text):
    lines = [re.sub(r"^[•●‣▪\-\*•]+[\s\t]*", "", l.strip()).strip() for l in (text or "").splitlines() if l.strip()]
    lines = [l for l in lines if l]
    draft = dict(name="", headline="", contact=[], summary="", skills=[], experience=[], projects=[],
                 education=[], certifications=[], achievements=[], target_titles=[], home_city="",
                 compact=True)
    if not lines:
        return draft

    draft["name"] = lines[0]

    contact_tokens, header_end = [], 1
    for i, l in enumerate(lines[1:8], start=1):
        if _match_section(l):
            header_end = i
            break
        m = EMAIL_FIND_RE.search(l)
        if m: contact_tokens.append(m.group(0))
        m = PHONE_FIND_RE.search(l)
        if m: contact_tokens.append(m.group(0).strip())
        for m in URL_FIND_RE.finditer(l):
            contact_tokens.append(m.group(0))
        header_end = i + 1
    draft["contact"] = list(dict.fromkeys(contact_tokens))

    header_candidates = [l for l in lines[1:header_end] if l not in draft["contact"] and l != draft["name"]
                          and not EMAIL_FIND_RE.search(l) and not PHONE_FIND_RE.search(l)]
    pipe_candidates = [l for l in header_candidates if "|" in l]
    for l in pipe_candidates or header_candidates:
        if l in pipe_candidates or len(l.split()) <= 10:
            draft["headline"] = l
            break

    for l in lines[1:header_end]:
        if l == draft.get("headline"):
            continue
        for seg in l.split("|"):
            seg = seg.strip()
            if "," in seg and not EMAIL_FIND_RE.search(seg) and not PHONE_FIND_RE.search(seg) and not URL_FIND_RE.search(seg):
                draft["home_city"] = seg.split(",")[0].strip()
                break
        if draft["home_city"]:
            break

    sections, current = {}, None
    for l in lines[header_end:]:
        key = _match_section(l)
        if key:
            current = key
            sections.setdefault(current, [])
            continue
        if current:
            sections.setdefault(current, []).append(l)

    if "summary" in sections:
        draft["summary"] = " ".join(sections["summary"])

    if "skills" in sections:
        groups, leftover = [], []
        for l in sections["skills"]:
            m = re.match(r"^([A-Za-z0-9 /&\-]{2,40}):\s*(.+)$", l)
            if m:
                groups.append({"label": m.group(1).strip(), "items": m.group(2).strip()})
            else:
                leftover.append(l)
        if leftover:
            groups.append({"label": "Additional Skills", "items": ", ".join(leftover)})
        draft["skills"] = groups

    if "experience" in sections:
        experience = []
        for e in _split_entries(sections["experience"], require_date=True):
            title, company, location, dates = _parse_experience_header(e["meta"], e["title_line"])
            experience.append({"title": title, "company": company, "location": location,
                                "dates": dates, "bullets": e["bullets"]})
        draft["experience"] = experience

    if "projects" in sections:
        projects = []
        for e in _split_entries(sections["projects"], require_date=False):
            name_line = e["meta"]
            name, tech = name_line, ""
            if "|" in name_line:
                name, tech = (x.strip() for x in name_line.split("|", 1))
            projects.append({"name": name, "tech": tech, "bullets": e["bullets"]})
        draft["projects"] = projects

    draft["education"] = sections.get("education", [])
    draft["certifications"] = sections.get("certifications", [])
    draft["achievements"] = sections.get("achievements", [])

    guesses = []
    if draft["headline"]:
        guesses.append(draft["headline"].split("|")[0].strip())
    if draft["experience"] and draft["experience"][0].get("title"):
        guesses.append(draft["experience"][0]["title"])
    draft["target_titles"] = sorted({g for g in guesses if g})

    return draft

def generate_template_pack(master, job):
    job_tokens = tokenize(f"{job.get('title','')} {job.get('description','') or ''}")

    skills_ranked = sorted(master["skills"], key=lambda s: -overlap_score(job_tokens, s["label"] + " " + s["items"]))
    skill_order = [s["label"] for s in skills_ranked]

    experience_bullets, scored_bullets = [], []
    for exp in master.get("experience", []):
        bullets = exp.get("bullets", [])
        experience_bullets.append(sorted(bullets, key=lambda b: -overlap_score(job_tokens, b)))
        scored_bullets += [(overlap_score(job_tokens, b), b) for b in bullets]

    project_bullets = []
    for pr in master.get("projects", []):
        bullets = pr.get("bullets", [])
        project_bullets.append(sorted(bullets, key=lambda b: -overlap_score(job_tokens, b)))
        scored_bullets += [(overlap_score(job_tokens, b), b) for b in bullets]

    top_bullets = [b for score, b in sorted(scored_bullets, key=lambda x: -x[0])[:2] if score > 0]
    if not top_bullets and scored_bullets:
        top_bullets = [scored_bullets[0][1]]
    top_skills = skill_order[:3]

    role = job.get("title") or "this role"
    company = job.get("company") or "your team"

    cover_paragraphs = [
        f"I'm writing to apply for the {role} position at {company}. {master.get('summary','')}",
    ]
    if top_bullets:
        ach = " ".join(f"On a recent project, {b[0].lower() + b[1:]}" for b in top_bullets)
        cover_paragraphs.append(ach)
    cover_paragraphs.append(
        f"My strongest areas overlapping with this role are {', '.join(top_skills)}. "
        f"I'd welcome the chance to bring this experience to {company} and can start within my current 30-day notice period."
    )
    cover_letter = "\n\n".join(cover_paragraphs)

    email_subject = f"Application for {role} at {company} – {master.get('name','')}"
    email_body = (
        f"Hi there,\n\nI'm applying for the {role} role at {company}. {master.get('summary','')} "
        f"My background in {', '.join(top_skills)} lines up closely with this role. "
        f"My resume and cover letter are attached with more detail — happy to share more or jump on a call.\n\n"
        f"Thank you for your time and consideration."
    )

    return dict(headline=master.get("headline"), summary=master.get("summary"),
                skill_order=skill_order, experience_bullets=experience_bullets,
                project_bullets=project_bullets, cover_letter=cover_letter,
                email_subject=email_subject, email_body=email_body)

def build_tailored_resume(master, ai):
    labels = [s["label"] for s in master["skills"]]
    order = [l for l in ai.get("skill_order", []) if l in labels]
    order += [l for l in labels if l not in order]
    skills = [next(s for s in master["skills"] if s["label"] == l) for l in order]

    experience = []
    ai_exp = ai.get("experience_bullets", [])
    for i, job in enumerate(master.get("experience", [])):
        bullets = job.get("bullets", [])
        if i < len(ai_exp) and isinstance(ai_exp[i], list) and ai_exp[i]:
            bullets = [b for b in ai_exp[i] if isinstance(b, str)]
        experience.append({**job, "bullets": bullets})

    projects = []
    ai_proj = ai.get("project_bullets", [])
    for i, pr in enumerate(master.get("projects", [])):
        bullets = pr.get("bullets", [])
        if i < len(ai_proj) and isinstance(ai_proj[i], list) and ai_proj[i]:
            bullets = [b for b in ai_proj[i] if isinstance(b, str)]
        projects.append({**pr, "bullets": bullets})

    return {
        **master,
        "headline": ai.get("headline") or master.get("headline"),
        "summary": ai.get("summary") or master.get("summary"),
        "skills": skills,
        "experience": experience,
        "projects": projects,
    }

def safe_slug(text):
    return re.sub(r"[^A-Za-z0-9]+", "_", str(text)).strip("_")[:40] or "x"

def build_cover_letter_docx(path, candidate_name, contact_line, company, role, body_text):
    doc = Document()
    for s in doc.sections:
        s.top_margin = s.bottom_margin = Inches(0.8)
        s.left_margin = s.right_margin = Inches(0.9)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)
    doc.add_paragraph(candidate_name)
    doc.add_paragraph(contact_line)
    doc.add_paragraph("")
    doc.add_paragraph(dt.date.today().strftime("%B %d, %Y"))
    doc.add_paragraph("")
    doc.add_paragraph(f"Re: Application for {role} at {company}")
    doc.add_paragraph("")
    doc.add_paragraph("Dear Hiring Manager,")
    doc.add_paragraph("")
    for para in (body_text or "").split("\n\n"):
        if para.strip():
            doc.add_paragraph(para.strip())
            doc.add_paragraph("")
    doc.add_paragraph("Sincerely,")
    doc.add_paragraph(candidate_name)
    os.makedirs(os.path.dirname(path), exist_ok=True)
    doc.save(path)

def generate_application_pack(master, job):
    ai = generate_template_pack(master, job)
    resume_json = build_tailored_resume(master, ai)
    jid = job["job_id"]
    folder = os.path.join(GENERATED_DIR, f"{jid}_{safe_slug(job['company'])}_{safe_slug(job['title'])}")
    os.makedirs(folder, exist_ok=True)
    resume_base = os.path.join(folder, f"{safe_slug(master.get('name','Resume'))}_Resume")
    resume_builder.build(resume_json, resume_base)
    resume_path = resume_base + ".docx"
    contact_line = " | ".join(master.get("contact", []))
    cover_path = os.path.join(folder, "Cover_Letter.docx")
    build_cover_letter_docx(cover_path, master["name"], contact_line, job["company"], job["title"], ai.get("cover_letter", ""))
    email_path = os.path.join(folder, "Email_Draft.txt")
    with open(email_path, "w", encoding="utf-8") as f:
        f.write(f"Subject: {ai.get('email_subject','')}\n\n{ai.get('email_body','')}\n\nBest regards,\n{master['name']}\n{contact_line}\n")
    return dict(resume_path=resume_path, cover_letter_path=cover_path,
                email_subject=ai.get("email_subject", ""), email_body=ai.get("email_body", ""),
                recruiter_email=find_recruiter_email(job.get("description", "")))

def send_application_email(smtp_host, smtp_port, from_email, app_password, from_name,
                            to_email, subject, body, resume_path, cover_letter_path):
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = f"{from_name} <{from_email}>" if from_name else from_email
    msg["To"] = to_email
    msg.set_content(body)
    for path in (resume_path, cover_letter_path):
        if path and os.path.exists(str(path)):
            with open(path, "rb") as f:
                msg.add_attachment(f.read(),
                                    maintype="application",
                                    subtype="vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    filename=os.path.basename(path))
    with smtplib.SMTP(smtp_host, smtp_port, timeout=30) as server:
        server.starttls()
        server.login(from_email, app_password)
        server.send_message(msg)

# ---------------- UI ----------------

def secret(key, default=""):
    try:
        return st.secrets[key]
    except Exception:
        return os.environ.get(key, default)

st.set_page_config(page_title="Daily AI Job Hunter",layout="wide")

app_lock_password = secret("APP_PASSWORD")
if app_lock_password and not st.session_state.get("authed"):
    st.title("Daily AI Job Hunter")
    pw = st.text_input("Password", type="password")
    if st.button("Unlock"):
        if pw == app_lock_password:
            st.session_state["authed"] = True
            st.rerun()
        else:
            st.error("Wrong password.")
    st.stop()

st.title("Daily AI Job Hunter")

def _new_entry_ids(items):
    for idx, item in enumerate(items):
        item["_id"] = idx
    return items

def render_profile_review_form():
    draft = st.session_state["profile_draft"]
    st.info("Review and correct anything the parser got wrong, then save. Nothing is used to search or draft applications until you save.")

    st.text_input("Full name", value=draft.get("name",""), key="pf_name")
    st.text_input("Headline", value=draft.get("headline",""), key="pf_headline")
    st.text_input("Home city (used to search jobs near you)", value=draft.get("home_city",""), key="pf_home_city")
    st.text_area("Contact details — one per line (email, phone, LinkedIn, GitHub...)",
                 value="\n".join(draft.get("contact",[])), key="pf_contact", height=100)
    st.text_area("Target job titles — one per line, drives which jobs match you",
                 value="\n".join(draft.get("target_titles",[])), key="pf_target_titles", height=80)
    st.text_area("Summary", value=draft.get("summary",""), key="pf_summary", height=100)

    st.markdown("**Skills** (label + comma-separated items — add/remove rows as needed)")
    skills_df = pd.DataFrame(draft.get("skills") or [{"label":"","items":""}])
    skills_edited = st.data_editor(skills_df, num_rows="dynamic", key="pf_skills", width="stretch", hide_index=True)

    st.markdown("**Experience**")
    for exp in draft.get("experience", []):
        eid = exp["_id"]
        with st.container(border=True):
            c1, c2, c3, c4 = st.columns(4)
            c1.text_input("Title", value=exp.get("title",""), key=f"pf_exp_title_{eid}")
            c2.text_input("Company", value=exp.get("company",""), key=f"pf_exp_company_{eid}")
            c3.text_input("Location", value=exp.get("location",""), key=f"pf_exp_location_{eid}")
            c4.text_input("Dates", value=exp.get("dates",""), key=f"pf_exp_dates_{eid}")
            st.text_area("Bullets — one per line", value="\n".join(exp.get("bullets",[])), key=f"pf_exp_bullets_{eid}", height=100)
            if st.button("🗑️ Remove this experience entry", key=f"pf_exp_remove_{eid}"):
                draft["experience"] = [e for e in draft["experience"] if e["_id"] != eid]
                st.rerun()
    if st.button("+ Add experience entry"):
        draft.setdefault("experience", []).append({"_id": draft.get("_exp_next_id", 0), "title":"","company":"","location":"","dates":"","bullets":[]})
        draft["_exp_next_id"] = draft.get("_exp_next_id", 0) + 1
        st.rerun()

    st.markdown("**Projects**")
    for pr in draft.get("projects", []):
        pid = pr["_id"]
        with st.container(border=True):
            c1, c2 = st.columns([2,1])
            c1.text_input("Project name", value=pr.get("name",""), key=f"pf_proj_name_{pid}")
            c2.text_input("Tech / link", value=pr.get("tech",""), key=f"pf_proj_tech_{pid}")
            st.text_area("Bullets — one per line", value="\n".join(pr.get("bullets",[])), key=f"pf_proj_bullets_{pid}", height=80)
            if st.button("🗑️ Remove this project", key=f"pf_proj_remove_{pid}"):
                draft["projects"] = [p for p in draft["projects"] if p["_id"] != pid]
                st.rerun()
    if st.button("+ Add project"):
        draft.setdefault("projects", []).append({"_id": draft.get("_proj_next_id", 0), "name":"","tech":"","bullets":[]})
        draft["_proj_next_id"] = draft.get("_proj_next_id", 0) + 1
        st.rerun()

    edu_lines = draft.get("education", [])
    edu_lines = edu_lines if all(isinstance(e, str) for e in edu_lines) else \
        [f"{e.get('degree','')}, {e.get('school','')}" + (f" ({e.get('dates','')})" if e.get("dates") else "") for e in edu_lines]
    st.text_area("Education — one entry per line", value="\n".join(edu_lines), key="pf_education", height=80)
    st.text_area("Certifications — one per line", value="\n".join(draft.get("certifications",[])), key="pf_certifications", height=80)
    st.text_area("Achievements — one per line (optional)", value="\n".join(draft.get("achievements",[])), key="pf_achievements", height=60)

    def _clear_draft():
        for k in list(st.session_state.keys()):
            if k.startswith("pf_"): del st.session_state[k]
        del st.session_state["profile_draft"]

    col_save, col_cancel = st.columns(2)
    if col_save.button("💾 Save profile", type="primary"):
        experience = [{
            "title": st.session_state[f"pf_exp_title_{e['_id']}"],
            "company": st.session_state[f"pf_exp_company_{e['_id']}"],
            "location": st.session_state[f"pf_exp_location_{e['_id']}"],
            "dates": st.session_state[f"pf_exp_dates_{e['_id']}"],
            "bullets": [b.strip() for b in st.session_state[f"pf_exp_bullets_{e['_id']}"].splitlines() if b.strip()],
        } for e in draft.get("experience", [])]
        projects = [{
            "name": st.session_state[f"pf_proj_name_{p['_id']}"],
            "tech": st.session_state[f"pf_proj_tech_{p['_id']}"],
            "bullets": [b.strip() for b in st.session_state[f"pf_proj_bullets_{p['_id']}"].splitlines() if b.strip()],
        } for p in draft.get("projects", [])]
        skills = [{"label": str(r["label"]).strip(), "items": str(r["items"]).strip()}
                  for r in skills_edited.to_dict("records") if str(r.get("label","")).strip()]
        final = dict(
            compact=True,
            name=st.session_state["pf_name"].strip(),
            headline=st.session_state["pf_headline"].strip(),
            contact=[c.strip() for c in st.session_state["pf_contact"].splitlines() if c.strip()],
            home_city=st.session_state["pf_home_city"].strip(),
            target_titles=[t.strip() for t in st.session_state["pf_target_titles"].splitlines() if t.strip()],
            summary=st.session_state["pf_summary"].strip(),
            skills=skills, experience=experience, projects=projects,
            education=[e.strip() for e in st.session_state["pf_education"].splitlines() if e.strip()],
            certifications=[c.strip() for c in st.session_state["pf_certifications"].splitlines() if c.strip()],
            achievements=[a.strip() for a in st.session_state["pf_achievements"].splitlines() if a.strip()],
        )
        if not final["name"]:
            st.error("Name is required.")
        else:
            with open(MASTER_RESUME_PATH, "w", encoding="utf-8") as f:
                json.dump(final, f, indent=2, ensure_ascii=False)
            _clear_draft()
            st.success("Profile saved. It will now be used to search and tailor jobs.")
            st.rerun()
    if col_cancel.button("Cancel"):
        _clear_draft()
        st.rerun()

profile_exists = os.path.exists(MASTER_RESUME_PATH)
with st.expander("👤 Your profile" + ("" if profile_exists else " — upload your resume to get started"), expanded=not profile_exists):
    if "profile_draft" in st.session_state:
        render_profile_review_form()
    else:
        if profile_exists:
            m = load_master_resume()
            st.caption(f"Using saved profile: **{m.get('name','')}** — {m.get('headline','')} · home city: {m.get('home_city') or '(not set)'}")
        uploaded = st.file_uploader("Upload your resume (.docx or .pdf) to set up or replace your profile", type=["docx","pdf"])
        if uploaded and st.button("🔍 Parse resume"):
            try:
                text = extract_resume_text(uploaded)
                draft = parse_resume_text(text)
                draft["experience"] = _new_entry_ids(draft.get("experience", []))
                draft["projects"] = _new_entry_ids(draft.get("projects", []))
                draft["_exp_next_id"] = len(draft["experience"])
                draft["_proj_next_id"] = len(draft["projects"])
                st.session_state["profile_draft"] = draft
                st.rerun()
            except Exception as e:
                st.error(f"Could not read that file: {e}")

if not profile_exists and "profile_draft" not in st.session_state:
    st.info("Upload your resume above to build your profile — job search and application drafting start once it's saved.")
    st.stop()
if "profile_draft" in st.session_state:
    st.stop()

master = load_master_resume()
title_keywords = derive_title_keywords(master)
desc_keywords = derive_desc_keywords(master)
home_city = derive_home_city(master)

with st.sidebar:
    hours=st.slider("Posted within (hours)",6,72,24)
    work_modes=st.multiselect("Work mode",WORK_MODES,default=WORK_MODES,
                               help="Uncheck a mode to hide it. Nothing is dropped automatically — keep Hybrid/Office checked so you don't miss high-paying roles that aren't remote.")
    only_secure=st.checkbox("Only stable companies",False)
    app_id=st.text_input("Adzuna App ID (optional)")
    app_key=st.text_input("Adzuna App Key",type="password")
    st.divider()
    st.subheader("Send applications by email")
    st.caption("Only jobs where a recruiter email was found in the posting can be auto-emailed. Nothing sends until you click Send on that job.")
    provider = st.selectbox("Provider", list(SMTP_PRESETS.keys()))
    smtp_host, smtp_port = SMTP_PRESETS[provider]
    from_email = st.text_input("Your email address", value=secret("SENDER_EMAIL"))
    app_password = st.text_input("App password", type="password",
                                  value=secret("SENDER_APP_PASSWORD"),
                                  help="Not your normal password. Create one in your email provider's security settings (e.g. myaccount.google.com/apppasswords for Gmail).")
    from_name = st.text_input("Display name", value=master.get("name",""))

if st.button("Refresh jobs now",type="primary"):
    with st.spinner("Searching all sources..."):
        df, source_stats = run(hours,app_id,app_key,title_keywords,desc_keywords,home_city)
    st.session_state["df"]=df
    st.session_state["source_stats"]=source_stats
    if not df.empty: df.to_csv(f"jobs_{dt.date.today()}.csv",index=False)

source_stats = st.session_state.get("source_stats")
if source_stats:
    parts = []
    for name, s in source_stats.items():
        if s["error"]:
            parts.append(f"**{name}**: failed ({s['error']})")
        else:
            txt = f"**{name}**: {s['count']}"
            if s["skipped"]: txt += f" ({s['skipped']} skipped)"
            parts.append(txt)
    st.caption("Fetched — " + " · ".join(parts))

with st.expander("➕ Add a job manually (from a LinkedIn/Naukri alert, etc.)"):
    with st.form("manual_job_form", clear_on_submit=True):
        mc1, mc2 = st.columns(2)
        m_title = mc1.text_input("Job title *")
        m_company = mc2.text_input("Company *")
        mc3, mc4 = st.columns(2)
        m_location = mc3.text_input("Location", value="Bangalore")
        m_source = mc4.selectbox("Source", ["LinkedIn", "Naukri", "Other"])
        m_url = st.text_input("Job posting URL")
        m_salary = st.text_input("Salary (optional, e.g. 25 LPA)")
        m_description = st.text_area("Job description (paste as much as you have — used to tailor the resume and find a recruiter email)", height=120)
        if st.form_submit_button("Add job", type="primary"):
            if not m_title or not m_company:
                st.error("Job title and company are required.")
            else:
                row = dict(source=m_source, title=m_title, company=m_company, location=m_location,
                           salary=m_salary, posted=pd.Timestamp.now(tz="UTC"), url=m_url,
                           description=m_description, remote=bool(re.search(r"\bremote\b", m_location.lower())))
                row["score"] = score(row, title_keywords)
                row["secure_company"] = any(s in m_company.lower() for s in SECURE)
                row["work_mode"] = classify_work_mode(row)
                existing = st.session_state.get("df")
                new_row = pd.DataFrame([row])
                st.session_state["df"] = pd.concat([existing, new_row], ignore_index=True) if existing is not None and not existing.empty else new_row
                st.success(f"Added {m_title} @ {m_company}. Scroll down to select it and generate drafts.")
                st.rerun()

df=st.session_state.get("df")

if df is not None and not df.empty:
    view = df.copy()
    view = view[view.work_mode.isin(work_modes)]
    if only_secure: view = view[view.secure_company]
    view["job_id"] = view.apply(lambda r: job_id_for(r["url"], r["title"], r["company"]), axis=1)
    tracker = load_tracker()
    if not tracker.empty:
        view = view.merge(tracker[["job_id","status"]], on="job_id", how="left")
    else:
        view["status"] = pd.NA
    view["status"] = view["status"].fillna("Not Applied")
    view.insert(0, "Select", False)
    st.write(f"{len(view)} new roles")

    display_cols = ["Select","score","title","company","location","work_mode","salary","posted","source","url","status","job_id","description"]
    edited = st.data_editor(
        view[display_cols],
        column_config={
            "url": st.column_config.LinkColumn("Apply"),
            "Select": st.column_config.CheckboxColumn("Select"),
            "status": st.column_config.SelectboxColumn("Status", options=STATUS_OPTIONS),
            "work_mode": st.column_config.TextColumn("Work mode"),
            "job_id": None,
            "description": None,
        },
        disabled=["score","title","company","location","work_mode","salary","posted","source","url"],
        hide_index=True, width="stretch", key="job_editor",
    )

    c1, c2 = st.columns(2)
    gen_clicked = c1.button("📝 Generate drafts for selected", type="primary")
    save_clicked = c2.button("💾 Save status changes")

    if save_clicked:
        tr = load_tracker()
        rows = []
        for r in edited.to_dict("records"):
            existing = tr[tr.job_id == r["job_id"]]
            extra = {k: existing.iloc[0][k] for k in ["resume_path","cover_letter_path","email_subject","email_body","recruiter_email","generated_at","sent_at"]} if not existing.empty else {}
            rows.append({**extra, "job_id": r["job_id"], "title": r["title"], "company": r["company"],
                         "location": r["location"], "source": r["source"], "url": r["url"],
                         "score": r["score"], "status": r["status"],
                         "updated_at": dt.datetime.now().isoformat(timespec="seconds")})
        upsert_tracker(rows)
        st.success("Status updates saved.")
        st.rerun()

    if gen_clicked:
        selected = edited[edited["Select"]]
        if selected.empty:
            st.warning("Select at least one job first.")
        else:
            results = []
            progress = st.progress(0.0)
            n = len(selected)
            for i, (_, job) in enumerate(selected.iterrows()):
                job = job.to_dict()
                with st.spinner(f"Drafting for {job['title']} @ {job['company']}..."):
                    try:
                        out = generate_application_pack(master, job)
                        results.append(dict(job_id=job["job_id"], title=job["title"], company=job["company"],
                                             location=job["location"], source=job["source"], url=job["url"],
                                             score=job["score"], status="Draft Ready",
                                             generated_at=dt.datetime.now().isoformat(timespec="seconds"),
                                             updated_at=dt.datetime.now().isoformat(timespec="seconds"), **out))
                    except Exception as e:
                        st.error(f"Failed for {job['title']} @ {job['company']}: {e}")
                progress.progress((i+1)/n)
            if results:
                upsert_tracker(results)
                st.success(f"Generated {len(results)} application pack(s). See the tracker below.")
                st.rerun()

st.divider()
st.subheader("📂 Application Tracker")
tracker = load_tracker()
if tracker.empty:
    st.caption("No drafts or applications tracked yet.")
else:
    st.dataframe(tracker[["title","company","status","source","score","recruiter_email","sent_at","url"]],
                 column_config={"url": st.column_config.LinkColumn("Job")}, width="stretch", hide_index=True)

    with open(TRACKER_PATH, "rb") as f:
        st.download_button("⬇️ Download tracker (Excel)", f, file_name="applications.xlsx")

    st.caption("Open a row below to review, download files, or copy the email draft.")
    for _, row in tracker.sort_values("generated_at", ascending=False).iterrows():
        with st.expander(f"{row['title']} — {row['company']} ({row['status']})"):
            cols = st.columns(4)
            if row.get("resume_path") and os.path.exists(str(row["resume_path"])):
                with open(row["resume_path"], "rb") as f:
                    cols[0].download_button("Resume (.docx)", f, file_name=os.path.basename(row["resume_path"]), key=f"r_{row['job_id']}")
            if row.get("cover_letter_path") and os.path.exists(str(row["cover_letter_path"])):
                with open(row["cover_letter_path"], "rb") as f:
                    cols[1].download_button("Cover letter (.docx)", f, file_name=os.path.basename(row["cover_letter_path"]), key=f"c_{row['job_id']}")
            if row.get("url"):
                cols[2].link_button("🔗 Apply", row["url"])
            if cols[3].button("✅ Mark Applied", key=f"applied_{row['job_id']}", disabled=row["status"]=="Applied"):
                upsert_tracker([{**row.to_dict(), "status": "Applied",
                                 "updated_at": dt.datetime.now().isoformat(timespec="seconds")}])
                st.success("Marked Applied.")
                st.rerun()
            if row.get("email_subject") or row.get("email_body"):
                subject_val = st.text_input("Email subject", value=row.get("email_subject",""), key=f"es_{row['job_id']}")
                body_val = st.text_area("Email body", value=row.get("email_body",""), height=150, key=f"eb_{row['job_id']}")
                to_val = st.text_input("Send to (recruiter email)", value=row.get("recruiter_email",""),
                                        key=f"to_{row['job_id']}",
                                        help="Auto-filled only if an email address was found in the job posting text. Edit it if you have a better one, or leave blank and use the job link instead.")
                if not to_val:
                    st.info("No recruiter email found in this posting — click **🔗 Apply** above to open it, submit your application there with the downloaded resume/cover letter, then click **✅ Mark Applied**.")
                else:
                    st.warning(f"Clicking Send emails this now from **{from_email or '(no sender set)'}** to **{to_val}**, with the resume and cover letter attached. This is not a draft.")
                    if st.button("📧 Send email now", key=f"send_{row['job_id']}", type="primary"):
                        if not from_email or not app_password:
                            st.error("Add your sending email address and app password in the sidebar first.")
                        else:
                            try:
                                send_application_email(smtp_host, smtp_port, from_email, app_password, from_name,
                                                        to_val, subject_val, body_val,
                                                        row.get("resume_path",""), row.get("cover_letter_path",""))
                                upsert_tracker([{**row.to_dict(), "status": "Applied", "recruiter_email": to_val,
                                                 "email_subject": subject_val, "email_body": body_val,
                                                 "sent_at": dt.datetime.now().isoformat(timespec="seconds"),
                                                 "updated_at": dt.datetime.now().isoformat(timespec="seconds")}])
                                st.success(f"Sent to {to_val} and marked Applied.")
                                st.rerun()
                            except Exception as e:
                                st.error(f"Send failed: {e}")
            new_status = st.selectbox("Status", STATUS_OPTIONS,
                                       index=STATUS_OPTIONS.index(row["status"]) if row["status"] in STATUS_OPTIONS else 0,
                                       key=f"st_{row['job_id']}")
            if st.button("Update status", key=f"upd_{row['job_id']}"):
                upsert_tracker([{**row.to_dict(), "status": new_status, "updated_at": dt.datetime.now().isoformat(timespec="seconds")}])
                st.rerun()
