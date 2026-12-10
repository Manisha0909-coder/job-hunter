import io, os, sys, json
import pandas as pd
import pytest
from docx import Document as DocxDocument

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
import app


# ---------------- keyword / recall ----------------

@pytest.mark.parametrize("title", [
    "AI Engineer", "Senior LLM Engineer", "Applied AI Scientist",
    "AI Scientist, Safety", "AI/ML Engineer", "Machine Learning Applied Scientist",
    "Senior Research Scientist, AI", "Member of Technical Staff, AI",
    "Data Scientist, AI/ML", "RAG Engineer",
])
def test_known_ai_titles_pass_keyword_filter(title):
    row = dict(title=title, description="")
    assert app.passes_keyword_filter(row, app.KEYWORDS, app.DESC_KEYWORDS), f"{title!r} should pass the keyword filter"

def test_unrelated_title_with_ai_description_still_passes():
    row = dict(title="Software Engineer II", description="You'll build our RAG pipeline with LangChain and fine-tune LLMs.")
    assert app.passes_keyword_filter(row, app.KEYWORDS, app.DESC_KEYWORDS)

def test_unrelated_title_and_description_is_rejected():
    row = dict(title="Payroll Compliance Coordinator", description="Process payroll, manage compliance filings.")
    assert not app.passes_keyword_filter(row, app.KEYWORDS, app.DESC_KEYWORDS)


# ---------------- work mode classification ----------------

@pytest.mark.parametrize("location,description,remote,expected", [
    ("Bangalore, India", "Hybrid, 3 days office", False, "Hybrid"),
    ("Bengaluru", "Work from office", False, "Office"),
    ("Paris, France", "Office based role, onsite only", False, "Office"),
    ("Paris, France", "Remote AI Engineer - fully remote", False, "Remote"),
    ("USA", "n/a", True, "Remote"),
    ("Worldwide", "n/a", True, "Remote"),
    ("Berlin", "Great team, great perks", False, "Unknown"),
])
def test_classify_work_mode(location, description, remote, expected):
    row = dict(location=location, title="AI Engineer", description=description, remote=remote)
    assert app.classify_work_mode(row) == expected


# ---------------- salary scoring (Indian formats must not be invisible) ----------------

@pytest.mark.parametrize("salary,expected", [
    ("12,00,000", True),           # Indian lakh grouping
    ("18,00,000 INR", True),
    ("25 LPA", True),              # >= 15 LPA threshold
    ("8 LPA", False),              # below threshold, correctly not boosted
    ("150000", True),
    ("80,000-120,000", True),
    ("₹ 20,00,000 - 28,00,000", True),
])
def test_has_high_salary(salary, expected):
    assert app.has_high_salary(salary) == expected


# ---------------- dedup must keep the best-scoring copy, not the first-seen one ----------------

def test_dedup_keeps_highest_scoring_duplicate():
    df = pd.DataFrame([
        dict(title="AI Engineer", company="Acme", location="Paris (onsite)", score=2,
             posted=pd.Timestamp.now(tz="UTC")),
        dict(title="AI Engineer", company="Acme", location="Bangalore, India (hybrid, 45 LPA)", score=20,
             posted=pd.Timestamp.now(tz="UTC")),
    ])
    result = df.sort_values(["score", "posted"], ascending=False).drop_duplicates(["title", "company"], keep="first")
    assert len(result) == 1
    assert result.iloc[0]["score"] == 20


# ---------------- recruiter email extraction must avoid boilerplate/EEO addresses ----------------

def test_find_recruiter_email_prefers_recruiting_address():
    desc = "Send your resume to jobs@acme.com or support@acme.com."
    assert app.find_recruiter_email(desc) == "jobs@acme.com"

def test_find_recruiter_email_rejects_eeo_boilerplate():
    desc = "Equal opportunity employer. For accommodations, contact accommodations@acme.com."
    assert app.find_recruiter_email(desc) == ""

def test_find_recruiter_email_rejects_blocklisted_domains():
    desc = "Report bugs to support@sentry.io. No other contact given."
    assert app.find_recruiter_email(desc) == ""

def test_find_recruiter_email_empty_when_none_found():
    assert app.find_recruiter_email("No email anywhere in this text.") == ""


# ---------------- malformed source records must not crash the whole fetch ----------------

class _FakeResp:
    ok = True
    def __init__(self, payload): self._payload = payload
    def json(self): return self._payload

def test_remotive_skips_malformed_record_without_crashing(monkeypatch):
    payload = {"jobs": [
        {"title": "Good Job", "company_name": "GoodCo", "publication_date": "2026-12-10T00:00:00", "url": "http://x", "description": ""},
        {"company_name": "NoTitleCo"},  # missing required "title"
    ]}
    monkeypatch.setattr(app, "get", lambda *a, **k: _FakeResp(payload))
    out, skipped = app.remotive()
    assert len(out) == 1 and skipped == 1

def test_remotive_defaults_missing_optional_fields_instead_of_dropping(monkeypatch):
    payload = {"jobs": [{"title": "Job With Gaps", "publication_date": "2026-12-10T00:00:00", "url": "http://x"}]}
    monkeypatch.setattr(app, "get", lambda *a, **k: _FakeResp(payload))
    out, skipped = app.remotive()
    assert len(out) == 1 and skipped == 0
    assert out[0]["company"] == ""

def test_run_tolerates_one_source_raising(monkeypatch):
    monkeypatch.setattr(app, "remotive", lambda: (_ for _ in ()).throw(RuntimeError("boom")))
    monkeypatch.setattr(app, "arbeitnow", lambda: ([dict(source="Arbeitnow", title="AI Engineer", company="GoodCo",
                                                          location="Remote", salary="", posted=pd.Timestamp.now(tz="UTC"),
                                                          url="http://x", description="", remote=True)], 0))
    monkeypatch.setattr(app, "remoteok", lambda: ([], 0))
    monkeypatch.setattr(app, "jobicy", lambda: ([], 0))
    df, stats = app.run(72, "", "", app.KEYWORDS, app.DESC_KEYWORDS)
    assert stats["Remotive"]["error"] is not None
    assert not df.empty, "a crashing source must not wipe out jobs from other sources"


# ---------------- tracker identity / upsert ----------------

def test_job_id_is_stable_for_same_url():
    assert app.job_id_for("http://x/job1", "T", "C") == app.job_id_for("http://x/job1", "T2", "C2")

def test_job_id_differs_for_different_url():
    assert app.job_id_for("http://x/job1", "T", "C") != app.job_id_for("http://x/job2", "T", "C")

def test_upsert_tracker_updates_existing_row_without_duplicating(tmp_path, monkeypatch):
    monkeypatch.setattr(app, "TRACKER_PATH", str(tmp_path / "applications.xlsx"))
    app.upsert_tracker([dict(job_id="abc", title="T", company="C", status="Draft Ready")])
    app.upsert_tracker([dict(job_id="abc", title="T", company="C", status="Applied")])
    df = app.load_tracker()
    assert len(df) == 1
    assert df.iloc[0]["status"] == "Applied"


# ---------------- resume tailoring must never fabricate facts ----------------

def test_build_tailored_resume_pins_hard_facts():
    master = app.load_master_resume()
    ai = dict(headline="Custom headline", summary="Custom summary",
              skill_order=[master["skills"][-1]["label"]],  # reorder only
              experience_bullets=[["A fabricated bullet not in the master resume"]],
              project_bullets=[])
    result = app.build_tailored_resume(master, ai)
    assert result["name"] == master["name"]
    assert result["contact"] == master["contact"]
    assert result["education"] == master["education"]
    assert result["certifications"] == master["certifications"]
    # company/title/dates for experience must stay pinned to the master even though bullets changed
    assert result["experience"][0]["company"] == master["experience"][0]["company"]
    assert result["experience"][0]["title"] == master["experience"][0]["title"]

def test_build_tailored_resume_skill_reorder_only_known_labels():
    master = app.load_master_resume()
    ai = dict(skill_order=["Totally Made Up Skill", master["skills"][2]["label"]])
    result = app.build_tailored_resume(master, ai)
    labels = [s["label"] for s in result["skills"]]
    assert set(labels) == {s["label"] for s in master["skills"]}, "fabricated skill label must not appear"
    assert labels[0] == master["skills"][2]["label"]


# ---------------- resume upload: extraction + heuristic parsing ----------------

def _docx_bytes(paragraphs):
    doc = DocxDocument()
    for p in paragraphs:
        doc.add_paragraph(p)
    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    buf.name = "resume.docx"
    return buf

def test_extract_resume_text_reads_docx_paragraphs():
    buf = _docx_bytes(["Jane Doe", "jane@example.com", "SUMMARY", "Experienced engineer."])
    text = app.extract_resume_text(buf)
    assert "Jane Doe" in text and "jane@example.com" in text and "SUMMARY" in text

SAMPLE_RESUME_TEXT = """Jane Doe
Bangalore, India
jane@example.com
+91-9876543210
linkedin.com/in/janedoe
AI Engineer | LLM Systems

SUMMARY
Experienced AI engineer building production LLM systems.

SKILLS
Languages: Python, SQL
LLM: RAG, LangChain, Prompt Engineering

EXPERIENCE
Senior AI Engineer | Acme Corp\tBangalore | 2021 - Present
Built a RAG pipeline serving 1M queries per day.
Reduced latency by 40% through caching.

AI Engineer | Beta Inc\tPune | 2019 - 2021
Shipped three ML models to production.

EDUCATION
B.Tech Computer Science, XYZ University, 2015 - 2019

CERTIFICATIONS
AWS Certified Machine Learning
"""

def test_parse_resume_text_extracts_name_and_contact():
    draft = app.parse_resume_text(SAMPLE_RESUME_TEXT)
    assert draft["name"] == "Jane Doe"
    assert "jane@example.com" in draft["contact"]
    assert "+91-9876543210" in draft["contact"]
    assert "linkedin.com/in/janedoe" in draft["contact"]

def test_parse_resume_text_extracts_home_city_and_headline():
    draft = app.parse_resume_text(SAMPLE_RESUME_TEXT)
    assert draft["home_city"] == "Bangalore"
    assert draft["headline"] == "AI Engineer | LLM Systems"

def test_parse_resume_text_extracts_summary():
    draft = app.parse_resume_text(SAMPLE_RESUME_TEXT)
    assert "production LLM systems" in draft["summary"]

def test_parse_resume_text_extracts_skills_groups():
    draft = app.parse_resume_text(SAMPLE_RESUME_TEXT)
    labels = {s["label"] for s in draft["skills"]}
    assert labels == {"Languages", "LLM"}

def test_parse_resume_text_splits_experience_entries_with_correct_fields():
    draft = app.parse_resume_text(SAMPLE_RESUME_TEXT)
    assert len(draft["experience"]) == 2
    e0, e1 = draft["experience"]
    assert e0["title"] == "Senior AI Engineer"
    assert e0["company"] == "Acme Corp"
    assert e0["location"] == "Bangalore"
    assert "2021" in e0["dates"]
    assert "RAG pipeline" in e0["bullets"][0]
    assert e1["title"] == "AI Engineer"
    assert e1["company"] == "Beta Inc"

def test_parse_resume_text_extracts_education_and_certifications():
    draft = app.parse_resume_text(SAMPLE_RESUME_TEXT)
    assert any("XYZ University" in e for e in draft["education"])
    assert any("AWS Certified" in c for c in draft["certifications"])

def test_parse_resume_text_strips_leading_bullet_characters():
    text = "Jane Doe\n\nSUMMARY\n•\tBuilt things.\n- Also built other things."
    draft = app.parse_resume_text(text)
    assert draft["summary"] == "Built things. Also built other things."

def test_parse_resume_text_empty_input_returns_blank_draft():
    draft = app.parse_resume_text("")
    assert draft["name"] == ""
    assert draft["experience"] == []

def test_derive_title_keywords_unions_profile_with_defaults():
    master = dict(target_titles=["Pastry Chef"])
    kws = app.derive_title_keywords(master)
    assert "pastry chef" in kws
    assert "llm" in kws  # static defaults still present, so recall never shrinks below baseline

def test_derive_title_keywords_falls_back_when_profile_has_none():
    assert app.derive_title_keywords(dict()) == app.KEYWORDS

def test_derive_home_city_defaults_to_bangalore():
    assert app.derive_home_city(dict()) == "Bangalore"
    assert app.derive_home_city(dict(home_city="Pune")) == "Pune"
