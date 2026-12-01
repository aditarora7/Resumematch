from __future__ import annotations

import base64
import csv
import hashlib
import html
import io
import json
import os
import re
import time
import urllib.error
import urllib.request
import uuid
from datetime import datetime
from pathlib import Path

import streamlit as st
from docx import Document
from pypdf import PdfReader


# ============================================================
# RESUMEMATCH — MODERN AI RECRUITER WORKSPACE
# Created by Adit Arora (https://www.linkedin.com/in/adittarora/)
# ============================================================

APP_VERSION = "5.0"
CREATOR_NAME = "Adit Arora"
CREATOR_LINKEDIN = "https://www.linkedin.com/in/adittarora/"
WORKSPACE_FILE = Path(__file__).resolve().parent / "resumematch_workspace.json"

# Embedded transparent brand assets (Light logo, Dark-adapted logo, Square Icon)
LOGO_LIGHT_B64 = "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"
LOGO_DARK_B64 = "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"
ICON_B64 = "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"

DEFAULT_MODELS = [
    "gemini-3.5-flash-lite",
    "gemini-3.8-flash",
    "gemini-3.6-flash",
    "gemini-4-hydrogen",
    "gemini-3.1-flash-lite",
    "Custom model ID...",
]

NAV_ITEMS = [
    ("Dashboard", "◫", "Overview"),
    ("Jobs", "⊞", "Requisitions"),
    ("Screening", "✦", "AI Screener"),
    ("Candidates", "◎", "Pipeline"),
    ("Reports", "▤", "Analytics"),
]

CANDIDATE_STAGES = [
    "Needs review",
    "In review",
    "Shortlisted",
    "Interviewing",
    "Offer",
    "Hired",
    "Rejected",
]

ACTIVE_KANBAN_STAGES = [
    "Needs review",
    "In review",
    "Shortlisted",
    "Interviewing",
    "Offer",
]

JOB_STATUSES = ["Open", "On hold", "Closed"]
EMPLOYMENT_TYPES = ["Full-time", "Part-time", "Contract", "Internship"]
WORK_MODES = ["Hybrid", "On-site", "Remote"]
EMAIL_TYPES = ["Interview Invitation", "Screening Follow-up", "Polite Rejection"]


# -------------------- Page Config --------------------

def get_favicon():
    try:
        from PIL import Image
        return Image.open(io.BytesIO(base64.b64decode(ICON_B64)))
    except Exception:
        return "📄"


def configure_page():
    st.set_page_config(
        page_title="ResumeMatch | Recruiter Workspace",
        page_icon=get_favicon(),
        layout="wide",
        initial_sidebar_state="expanded",
    )


# -------------------- Safe HTML Rendering --------------------

def esc(value) -> str:
    return html.escape(str(value or ""))


def render_html(markup: str):
    """Collapses indentation and linebreaks so CommonMark never renders HTML as code blocks."""
    compact = "".join(line.strip() for line in markup.strip().splitlines() if line.strip())
    st.markdown(compact, unsafe_allow_html=True)


# -------------------- Persistence & Normalization --------------------

def clamp_score(value, default: float = 0.0) -> float:
    try:
        return round(max(0.0, min(100.0, float(value))), 1)
    except (TypeError, ValueError):
        return float(default)


def safe_list(value) -> list:
    return value if isinstance(value, list) else []


def get_initials(name: str) -> str:
    parts = [p for p in re.split(r"[\s_\-]+", str(name or "").strip()) if p]
    if not parts:
        return "RM"
    if len(parts) == 1:
        return parts[0][:2].upper()
    return (parts[0][0] + parts[-1][0]).upper()


def normalize_job(raw: dict) -> dict:
    job = dict(raw) if isinstance(raw, dict) else {}
    job["id"] = str(job.get("id") or f"JOB-{uuid.uuid4().hex[:6].upper()}")
    job["title"] = str(job.get("title") or "Untitled Role").strip()
    job["department"] = str(job.get("department") or "General").strip()
    job["location"] = str(job.get("location") or "Not specified").strip()
    job["work_mode"] = job.get("work_mode") if job.get("work_mode") in WORK_MODES else "Hybrid"
    job["type"] = job.get("type") if job.get("type") in EMPLOYMENT_TYPES else "Full-time"
    job["experience_band"] = str(job.get("experience_band") or "Not specified").strip()
    job["hiring_manager"] = str(job.get("hiring_manager") or "Not assigned").strip()
    try:
        job["headcount"] = max(1, int(job.get("headcount", 1)))
    except (TypeError, ValueError):
        job["headcount"] = 1
    job["must_have_skills"] = str(job.get("must_have_skills") or "").strip()
    job["description"] = str(job.get("description") or "").strip()
    job["status"] = job.get("status") if job.get("status") in JOB_STATUSES else "Open"
    job["created_on"] = str(job.get("created_on") or datetime.now().strftime("%d %b %Y"))
    return job


def normalize_candidate(raw: dict) -> dict:
    cand = dict(raw) if isinstance(raw, dict) else {}
    cand["id"] = str(cand.get("id") or f"CAND-{uuid.uuid4().hex[:8].upper()}")
    cand["job_id"] = str(cand.get("job_id") or "")
    cand["job_title"] = str(cand.get("job_title") or "Custom job description").strip()
    fallback_name = str(cand.get("Candidate") or cand.get("filename") or "Candidate").strip()
    cand["filename"] = str(cand.get("filename") or fallback_name).strip()
    cand["candidate_name"] = str(cand.get("candidate_name") or fallback_name).strip()
    cand["Candidate"] = cand["filename"]
    cand["email"] = str(cand.get("email") or "").strip()
    cand["phone"] = str(cand.get("phone") or "").strip()
    cand["location"] = str(cand.get("location") or "Not stated").strip()
    cand["current_role"] = str(cand.get("current_role") or "Not stated").strip()
    cand["years_experience"] = str(cand.get("years_experience") or "Not stated").strip()
    cand["resume_text"] = str(cand.get("resume_text") or "")[:24000]
    cand["match_score"] = clamp_score(cand.get("match_score", 0.0))

    raw_sub = cand.get("subscores") if isinstance(cand.get("subscores"), dict) else {}
    cand["subscores"] = {
        "skills_fit": clamp_score(raw_sub.get("skills_fit", cand["match_score"])),
        "experience_fit": clamp_score(raw_sub.get("experience_fit", cand["match_score"])),
        "role_alignment": clamp_score(raw_sub.get("role_alignment", cand["match_score"])),
    }

    cand["overall_assessment"] = str(cand.get("overall_assessment") or "No assessment returned.").strip()
    cand["relevant_experience"] = [str(x).strip() for x in safe_list(cand.get("relevant_experience")) if str(x).strip()]
    cand["matching_skills"] = [str(x).strip() for x in safe_list(cand.get("matching_skills")) if str(x).strip()]
    cand["missing_priority_skills"] = [str(x).strip() for x in safe_list(cand.get("missing_priority_skills")) if str(x).strip()]
    cand["potential_gaps"] = [str(x).strip() for x in safe_list(cand.get("potential_gaps")) if str(x).strip()]
    cand["evidence"] = [e for e in safe_list(cand.get("evidence")) if isinstance(e, dict)]
    cand["recruiter_questions"] = [str(x).strip() for x in safe_list(cand.get("recruiter_questions")) if str(x).strip()]

    confidence = str(cand.get("confidence") or "Medium").strip().title()
    cand["confidence"] = confidence if confidence in ("Low", "Medium", "High") else "Medium"

    status = str(cand.get("status") or "Needs review").strip()
    cand["status"] = status if status in CANDIDATE_STAGES else "Needs review"
    try:
        cand["rating"] = max(0, min(5, int(cand.get("rating", 0))))
    except (TypeError, ValueError):
        cand["rating"] = 0
    cand["notes"] = str(cand.get("notes") or "")
    cand["added_on"] = str(cand.get("added_on") or datetime.now().strftime("%d %b %Y"))
    cand["updated_on"] = str(cand.get("updated_on") or cand["added_on"])
    return cand


def get_reusable_resume_text(cand: dict) -> tuple[str, bool]:
    """Returns (text_to_screen, has_full_resume) for cross-role talent pool re-screening."""
    full_text = str(cand.get("resume_text") or "").strip()
    if len(full_text) >= 40:
        return full_text, True

    sections = [
        f"Candidate Name: {cand.get('candidate_name', 'Unknown')}",
        f"Current Role: {cand.get('current_role', 'Not stated')}",
        f"Experience: {cand.get('years_experience', 'Not stated')}",
        f"Location: {cand.get('location', 'Not stated')}",
    ]
    if cand.get("email"):
        sections.append(f"Email: {cand['email']}")
    if cand.get("phone"):
        sections.append(f"Phone: {cand['phone']}")
    if cand.get("matching_skills"):
        sections.append("Skills: " + ", ".join(cand["matching_skills"]))
    if cand.get("overall_assessment"):
        sections.append("Profile Summary: " + cand["overall_assessment"])
    if cand.get("relevant_experience"):
        sections.append("Experience Highlights:\n- " + "\n- ".join(cand["relevant_experience"]))
    ev_lines = [
        str(e.get("resume_evidence", "")).strip()
        for e in safe_list(cand.get("evidence"))
        if isinstance(e, dict) and str(e.get("resume_evidence", "")).strip()
    ]
    if ev_lines:
        sections.append("Prior Resume Excerpts:\n- " + "\n- ".join(ev_lines))
    if cand.get("notes"):
        sections.append("Recruiter Notes: " + cand["notes"])
    return "\n".join(sections), False


def build_unique_talent_pool(candidates: list) -> list[dict]:
    """Deduplicates previously screened candidates across roles while retaining richest resume_text."""
    pool_map: dict[str, dict] = {}
    for cand in candidates:
        key = (cand.get("filename") or cand.get("candidate_name") or cand["id"]).strip().lower()
        existing = pool_map.get(key)
        if existing is None:
            pool_map[key] = {
                "pool_key": key,
                "candidate": cand,
                "roles": [cand.get("job_title", "Custom")],
                "stages": {cand.get("status", "Needs review")},
                "job_ids": {cand.get("job_id", "")},
            }
        else:
            if cand.get("job_title") and cand["job_title"] not in existing["roles"]:
                existing["roles"].append(cand["job_title"])
            existing["stages"].add(cand.get("status", "Needs review"))
            existing["job_ids"].add(cand.get("job_id", ""))
            if len(str(cand.get("resume_text") or "")) > len(str(existing["candidate"].get("resume_text") or "")):
                existing["candidate"] = cand
    return list(pool_map.values())


def load_workspace_from_disk() -> dict:
    if not WORKSPACE_FILE.exists():
        return {"jobs": [], "candidates": []}
    try:
        data = json.loads(WORKSPACE_FILE.read_text(encoding="utf-8"))
        jobs = [normalize_job(j) for j in data.get("jobs", []) if isinstance(j, dict)]
        candidates = [normalize_candidate(c) for c in data.get("candidates", []) if isinstance(c, dict)]
        return {"jobs": jobs, "candidates": candidates}
    except Exception:
        return {"jobs": [], "candidates": []}


def save_workspace_to_disk() -> bool:
    payload = {
        "version": APP_VERSION,
        "saved_at": datetime.now().isoformat(timespec="seconds"),
        "jobs": st.session_state.jobs,
        "candidates": st.session_state.candidates,
    }
    try:
        WORKSPACE_FILE.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
        return True
    except Exception:
        return False


def get_sample_workspace() -> dict:
    job1_id = "JOB-OPS-101"
    job2_id = "JOB-ANA-102"
    today = datetime.now().strftime("%d %b %Y")
    jobs = [
        normalize_job({
            "id": job1_id,
            "title": "Manager - Placement & Campus Operations",
            "department": "Recruitment Success",
            "location": "Gurugram, India",
            "work_mode": "Hybrid",
            "type": "Full-time",
            "experience_band": "4–7 years",
            "hiring_manager": "Head of Operations",
            "headcount": 2,
            "must_have_skills": "Campus placements, Employer partnerships, Excel/Sheets automation, Stakeholder management",
            "description": (
                "Lead student internship and placement operations across partner campuses. "
                "Build employer pipelines, track placement funnels in Google Sheets/CRM, "
                "manage campus teams, improve interview conversion rates, and deliver weekly "
                "executive placement dashboards."
            ),
            "status": "Open",
            "created_on": today,
        }),
        normalize_job({
            "id": job2_id,
            "title": "Operations Data Analyst",
            "department": "Business Intelligence",
            "location": "Bengaluru / Remote",
            "work_mode": "Remote",
            "type": "Full-time",
            "experience_band": "2–5 years",
            "hiring_manager": "Director of Analytics",
            "headcount": 1,
            "must_have_skills": "SQL, Python, Looker Studio / Power BI, Funnel analytics",
            "description": (
                "Own operational reporting, funnel diagnostics, and KPI dashboards across "
                "recruitment and student lifecycle teams. Write production SQL queries, "
                "automate recurring reports in Python or Apps Script, and partner with ops leaders."
            ),
            "status": "Open",
            "created_on": today,
        }),
    ]
    candidates = [
        normalize_candidate({
            "id": "CAND-DEMO-01",
            "job_id": job1_id,
            "job_title": jobs[0]["title"],
            "filename": "Rohan_Mehta_Resume.pdf",
            "candidate_name": "Rohan Mehta",
            "email": "rohan.mehta@example.com",
            "phone": "+91 98100 00112",
            "location": "Gurugram",
            "current_role": "Lead - Corporate Relations & Placements",
            "years_experience": "5.5 years",
            "resume_text": (
                "Rohan Mehta | Gurugram | rohan.mehta@example.com | +91 98100 00112. "
                "Lead - Corporate Relations & Placements (5.5 years experience). "
                "Managed 45+ healthcare and tech hiring partners across NCR campuses. "
                "Increased student interview-to-offer ratio from 24% to 38% over two quarters. "
                "Automated weekly placement MIS reporting using Google Apps Script and SQL exports. "
                "Skills: Campus Placements, Employer Partnerships, Google Sheets Automation, "
                "Stakeholder Management, Funnel Tracking, SQL basics, Team Leadership."
            ),
            "match_score": 88.5,
            "subscores": {"skills_fit": 91.0, "experience_fit": 87.0, "role_alignment": 87.5},
            "overall_assessment": (
                "Strong direct alignment with campus placement operations and employer onboarding. "
                "Demonstrated measurable improvement in placement conversion and built automated "
                "Google Sheets trackers for multi-campus cohorts."
            ),
            "relevant_experience": [
                "Managed 45+ healthcare and tech hiring partners across NCR campuses.",
                "Increased student interview-to-offer ratio from 24% to 38% over two quarters.",
                "Automated weekly placement MIS reporting using Google Apps Script.",
            ],
            "matching_skills": [
                "Campus Placements", "Employer Partnerships", "Google Sheets Automation",
                "Stakeholder Management", "Funnel Tracking", "Team Leadership",
            ],
            "missing_priority_skills": [],
            "potential_gaps": [
                "Resume does not specify the largest cohort size managed simultaneously.",
            ],
            "evidence": [
                {
                    "requirement": "Employer partnerships & placement pipelines",
                    "resume_evidence": "Onboarded 45+ corporate recruiters and ran monthly placement drives.",
                    "assessment": "Directly demonstrates end-to-end employer pipeline ownership.",
                },
                {
                    "requirement": "Sheets/CRM reporting automation",
                    "resume_evidence": "Built Apps Script placement tracker consolidating 6 campus sheets.",
                    "assessment": "Strong fit for operational dashboarding expectations.",
                },
            ],
            "recruiter_questions": [
                "Walk me through how you rebuilt employer pipelines during a slow hiring quarter.",
                "How many campus coordinators reported into you directly or dotted-line?",
            ],
            "confidence": "High",
            "status": "Shortlisted",
            "rating": 5,
            "notes": "Strong operational clarity and hands-on automation experience. Ready for HM round.",
            "added_on": today,
        }),
        normalize_candidate({
            "id": "CAND-DEMO-02",
            "job_id": job1_id,
            "job_title": jobs[0]["title"],
            "filename": "Ananya_Kapoor_CV.docx",
            "candidate_name": "Ananya Kapoor",
            "email": "ananya.kapoor@example.com",
            "phone": "+91 98200 00451",
            "location": "Noida",
            "current_role": "Senior Program Manager - EdTech",
            "years_experience": "4 years",
            "resume_text": (
                "Ananya Kapoor | Noida | ananya.kapoor@example.com | +91 98200 00451. "
                "Senior Program Manager - EdTech (4 years experience). "
                "Managed learner lifecycle and career-readiness bootcamps for 600+ students with 92% completion. "
                "Coordinated mock interviews and resume reviews with external industry mentors. "
                "Built Excel and Google Sheets cohort trackers for leadership weekly reviews. "
                "Skills: Stakeholder Management, Program Operations, Student Counseling, Excel Reporting, KPI Dashboards."
            ),
            "match_score": 73.0,
            "subscores": {"skills_fit": 70.0, "experience_fit": 76.0, "role_alignment": 73.0},
            "overall_assessment": (
                "Solid transferable background in EdTech student success and stakeholder coordination. "
                "Strong communication and cohort tracking experience, though direct corporate hiring "
                "partnership development is less explicitly documented."
            ),
            "relevant_experience": [
                "Managed learner lifecycle and career-readiness bootcamps for 600+ students.",
                "Coordinated mock interviews and resume reviews with external mentors.",
            ],
            "matching_skills": [
                "Stakeholder Management", "Program Operations", "Student Counseling", "Excel Reporting",
            ],
            "missing_priority_skills": ["Employer partnerships"],
            "potential_gaps": [
                "Limited direct B2B employer acquisition or corporate placement quota evidence.",
                "No explicit mention of CRM or Apps Script automation.",
            ],
            "evidence": [
                {
                    "requirement": "Student operations & stakeholder management",
                    "resume_evidence": "Led learner operations for 600+ cohort with 92% completion rate.",
                    "assessment": "Strong student-side operations execution.",
                },
            ],
            "recruiter_questions": [
                "Have you directly pitched employers or owned placement conversion targets?",
                "What tools have you used to automate weekly cohort trackers?",
            ],
            "confidence": "Medium",
            "status": "In review",
            "rating": 4,
            "notes": "Great student-ops pedigree; probe employer outreach depth in screening call.",
            "added_on": today,
        }),
        normalize_candidate({
            "id": "CAND-DEMO-03",
            "job_id": job2_id,
            "job_title": jobs[1]["title"],
            "filename": "Siddharth_Nair_Data.pdf",
            "candidate_name": "Siddharth Nair",
            "email": "sid.nair@example.com",
            "phone": "+91 99000 12340",
            "location": "Bengaluru",
            "current_role": "Business Analyst",
            "years_experience": "3.2 years",
            "resume_text": (
                "Siddharth Nair | Bengaluru | sid.nair@example.com | +91 99000 12340. "
                "Business Analyst (3.2 years experience). "
                "Designed executive KPI dashboards tracking lead-to-placement conversion in Looker Studio and Power BI. "
                "Wrote production BigQuery SQL models and automated Python ETL pipelines reducing manual reporting by 8 hours/week. "
                "Partnered with operations managers to diagnose drop-offs across hiring funnels. "
                "Skills: SQL, Python, Looker Studio, Power BI, Funnel Analytics, BigQuery, Google Apps Script."
            ),
            "match_score": 82.0,
            "subscores": {"skills_fit": 86.0, "experience_fit": 79.0, "role_alignment": 81.0},
            "overall_assessment": (
                "Well-rounded analytics profile combining SQL, Python, and Looker Studio dashboarding. "
                "Built recruitment and sales funnel diagnostics with clear business impact."
            ),
            "relevant_experience": [
                "Designed executive KPI dashboards tracking lead-to-placement conversion in Looker Studio.",
                "Wrote automated Python ETL pipelines reducing manual reporting by 8 hours/week.",
            ],
            "matching_skills": ["SQL", "Python", "Looker Studio", "Funnel Analytics", "BigQuery"],
            "missing_priority_skills": [],
            "potential_gaps": [
                "No direct exposure to education or healthcare staffing domain mentioned.",
            ],
            "evidence": [
                {
                    "requirement": "SQL, Python, and BI dashboards",
                    "resume_evidence": "Owned BigQuery SQL models and Looker Studio executive dashboards.",
                    "assessment": "Strong direct match on core analytics stack.",
                },
            ],
            "recruiter_questions": [
                "Tell me about a messy operational dataset you cleaned and turned into an automated KPI view.",
            ],
            "confidence": "High",
            "status": "Interviewing",
            "rating": 4,
            "notes": "Cleared SQL screening cleanly; scheduling panel round.",
            "added_on": today,
        }),
    ]
    return {"jobs": jobs, "candidates": candidates}


# -------------------- Session State --------------------

def initialise_state():
    disk_data = load_workspace_from_disk() if "workspace_loaded" not in st.session_state else None
    defaults = {
        "workspace_loaded": True,
        "page": "Dashboard",
        "theme": "Light",
        "selected_model": DEFAULT_MODELS[0],
        "custom_model": "",
        "api_key_override": "",
        "auto_fallback": True,
        "jobs": disk_data["jobs"] if disk_data else [],
        "candidates": disk_data["candidates"] if disk_data else [],
        "screening_results": [],
        "screening_errors": [],
        "last_screened_job_title": "",
        "last_screened_job_id": "",
        "editing_job_id": None,
        "confirm_clear_workspace": False,
        "ai_draft_jd": "",
        "generated_emails": {},
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value


# -------------------- Production SaaS Design System --------------------

def inject_styles(theme_name: str):
    if theme_name == "Dark":
        p = {
            "color_scheme": "dark",
            "bg": "#080D18",
            "sidebar": "#0C1220",
            "surface": "#111827",
            "surface_elev": "#172033",
            "surface_hover": "#1C2740",
            "input": "#0B1120",
            "code_bg": "#17223B",
            "border": "#1E293B",
            "border_strong": "#334155",
            "text": "#F8FAFC",
            "text_sec": "#CBD5E1",
            "muted": "#8B9CB6",
            "brand": "#1D7AFC",
            "brand_hover": "#0B66F0",
            "brand_soft": "rgba(29, 122, 252, 0.16)",
            "brand_border": "rgba(59, 130, 246, 0.42)",
            "brand_text": "#7CC0FF",
            "emerald": "#10B981",
            "good_bg": "rgba(16, 185, 129, 0.13)",
            "good_txt": "#6EE7B7",
            "good_bd": "rgba(16, 185, 129, 0.34)",
            "warn_bg": "rgba(245, 158, 11, 0.13)",
            "warn_txt": "#FCD34D",
            "warn_bd": "rgba(245, 158, 11, 0.34)",
            "bad_bg": "rgba(244, 63, 94, 0.13)",
            "bad_txt": "#FDA4AF",
            "bad_bd": "rgba(244, 63, 94, 0.34)",
            "info_bg": "rgba(29, 122, 252, 0.14)",
            "info_txt": "#7CC0FF",
            "info_bd": "rgba(59, 130, 246, 0.36)",
            "neut_bg": "rgba(148, 163, 184, 0.12)",
            "neut_txt": "#CBD5E1",
            "neut_bd": "rgba(148, 163, 184, 0.25)",
            "alert_bg": "#111D35",
            "card_shadow": "0 1px 2px rgba(0,0,0,0.35), 0 8px 24px rgba(0,0,0,0.28)",
            "card_inset": "inset 0 1px 0 rgba(255,255,255,0.03)",
        }
    else:
        p = {
            "color_scheme": "light",
            "bg": "#F6F8FC",
            "sidebar": "#FFFFFF",
            "surface": "#FFFFFF",
            "surface_elev": "#F1F5F9",
            "surface_hover": "#F8FAFC",
            "input": "#FFFFFF",
            "code_bg": "#EFF6FF",
            "border": "#E2E8F0",
            "border_strong": "#CBD5E1",
            "text": "#091E42",
            "text_sec": "#334155",
            "muted": "#64748B",
            "brand": "#0B66F0",
            "brand_hover": "#0852C4",
            "brand_soft": "#EFF6FF",
            "brand_border": "#BFDBFE",
            "brand_text": "#0B5ED7",
            "emerald": "#059669",
            "good_bg": "#ECFDF5",
            "good_txt": "#047857",
            "good_bd": "#A7F3D0",
            "warn_bg": "#FFFBEB",
            "warn_txt": "#B45309",
            "warn_bd": "#FDE68A",
            "bad_bg": "#FFF1F2",
            "bad_txt": "#BE123C",
            "bad_bd": "#FECDD3",
            "info_bg": "#EFF6FF",
            "info_txt": "#0B5ED7",
            "info_bd": "#BFDBFE",
            "neut_bg": "#F1F5F9",
            "neut_txt": "#475569",
            "neut_bd": "#CBD5E1",
            "alert_bg": "#EFF6FF",
            "card_shadow": "0 1px 2px rgba(9,30,66,0.04), 0 4px 14px rgba(9,30,66,0.035)",
            "card_inset": "inset 0 1px 0 rgba(255,255,255,0.9)",
        }

    st.markdown(
        f"""
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Plus+Jakarta+Sans:wght@600;700;800&display=swap');

        :root {{
            color-scheme: {p["color_scheme"]};
            --background-color: {p["bg"]};
            --secondary-background-color: {p["surface"]};
            --text-color: {p["text"]};
            --primary-color: {p["brand"]};
            --bg: {p["bg"]};
            --sidebar: {p["sidebar"]};
            --surface: {p["surface"]};
            --surface-elev: {p["surface_elev"]};
            --surface-hover: {p["surface_hover"]};
            --input: {p["input"]};
            --code-bg: {p["code_bg"]};
            --border: {p["border"]};
            --border-strong: {p["border_strong"]};
            --text: {p["text"]};
            --text-sec: {p["text_sec"]};
            --muted: {p["muted"]};
            --brand: {p["brand"]};
            --brand-hover: {p["brand_hover"]};
            --brand-soft: {p["brand_soft"]};
            --brand-border: {p["brand_border"]};
            --brand-text: {p["brand_text"]};
            --emerald: {p["emerald"]};
            --good-bg: {p["good_bg"]};
            --good-txt: {p["good_txt"]};
            --good-bd: {p["good_bd"]};
            --warn-bg: {p["warn_bg"]};
            --warn-txt: {p["warn_txt"]};
            --warn-bd: {p["warn_bd"]};
            --bad-bg: {p["bad_bg"]};
            --bad-txt: {p["bad_txt"]};
            --bad-bd: {p["bad_bd"]};
            --info-bg: {p["info_bg"]};
            --info-txt: {p["info_txt"]};
            --info-bd: {p["info_bd"]};
            --neut-bg: {p["neut_bg"]};
            --neut-txt: {p["neut_txt"]};
            --neut-bd: {p["neut_bd"]};
            --alert-bg: {p["alert_bg"]};
            --card-shadow: {p["card_shadow"]};
            --card-inset: {p["card_inset"]};
        }}

        /* ---- Hide default Streamlit chrome (Deploy, Top-right Theme/Menu, Footer, Rainbow Bar) ---- */
        #MainMenu,
        [data-testid="stMainMenu"],
        [data-testid="stToolbarActions"],
        [data-testid="stDeployButton"],
        [data-testid="stAppDeployButton"],
        [data-testid="stDecoration"],
        [data-testid="stStatusWidget"],
        footer {{
            display: none !important;
            visibility: hidden !important;
        }}

        /* Keep header ultra-clean & non-intrusive while preserving sidebar expand control */
        [data-testid="stHeader"] {{
            background: transparent !important;
            border-bottom: none !important;
            height: 2.6rem !important;
        }}
        [data-testid="stHeader"] button,
        [data-testid="stHeader"] svg {{
            color: var(--muted) !important;
            fill: var(--muted) !important;
        }}

        html, body, [class*="css"], .stApp {{
            font-family: 'Inter', -apple-system, BlinkMacSystemFont, sans-serif !important;
            accent-color: var(--brand) !important;
            -webkit-font-smoothing: antialiased;
        }}

        .stApp,
        [data-testid="stAppViewContainer"],
        [data-testid="stMain"] {{
            background-color: var(--bg) !important;
            color: var(--text) !important;
        }}

        .block-container {{
            padding-top: 1.15rem !important;
            padding-bottom: 2.6rem !important;
            padding-left: 2.4rem !important;
            padding-right: 2.4rem !important;
            max-width: 1280px !important;
        }}

        /* Typography */
        .stApp p, .stApp li, .stApp label, .stApp span,
        .stApp [data-testid="stMarkdownContainer"] {{
            color: var(--text-sec);
        }}
        .stApp h1, .stApp h2, .stApp h3, .stApp h4 {{
            font-family: 'Plus Jakarta Sans', 'Inter', sans-serif !important;
            color: var(--text) !important;
            letter-spacing: -0.025em;
        }}
        .stApp strong, .stApp b {{
            color: var(--text) !important;
        }}
        .stApp [data-testid="stCaptionContainer"] p {{
            color: var(--muted) !important;
            font-size: 0.82rem !important;
        }}
        .stApp code {{
            background-color: var(--code-bg) !important;
            color: var(--brand-text) !important;
            border: 1px solid var(--brand-border) !important;
            padding: 0.14rem 0.44rem !important;
            border-radius: 6px !important;
            font-size: 0.81em !important;
        }}

        /* ---- Sidebar (Production SaaS Left Rail) ---- */
        [data-testid="stSidebar"],
        [data-testid="stSidebar"] > div,
        [data-testid="stSidebarContent"] {{
            background-color: var(--sidebar) !important;
        }}
        [data-testid="stSidebar"] {{
            border-right: 1px solid var(--border) !important;
            min-width: 268px !important;
        }}
        [data-testid="stSidebar"] > div:first-child {{
            padding-top: 1rem !important;
        }}
        [data-testid="stSidebar"] p,
        [data-testid="stSidebar"] label,
        [data-testid="stSidebar"] span {{
            color: var(--text-sec) !important;
        }}
        [data-testid="stSidebar"] strong {{
            color: var(--text) !important;
        }}

        /* Logo lockup in sidebar */
        .sb-logo-box {{
            padding: 0.25rem 0.2rem 0.45rem 0.2rem;
            margin-bottom: 0.2rem;
        }}
        .sb-logo-box img {{
            width: 100%;
            max-width: 214px;
            height: auto;
            display: block;
        }}
        .sb-section-lbl {{
            font-size: 0.69rem;
            font-weight: 700;
            letter-spacing: 0.09em;
            text-transform: uppercase;
            color: var(--muted) !important;
            margin: 0.85rem 0 0.42rem 0.2rem;
        }}

        /* Sidebar navigation buttons (replaces default Streamlit radio circles) */
        [data-testid="stSidebar"] div.stButton {{
            margin-bottom: -0.35rem;
        }}
        [data-testid="stSidebar"] div.stButton > button {{
            justify-content: flex-start !important;
            text-align: left !important;
            padding: 0.52rem 0.78rem !important;
            min-height: 2.35rem !important;
            border-radius: 9px !important;
            border: 1px solid transparent !important;
            background: transparent !important;
            color: var(--text-sec) !important;
            font-weight: 500 !important;
            font-size: 0.89rem !important;
            box-shadow: none !important;
        }}
        [data-testid="stSidebar"] div.stButton > button:hover {{
            background: var(--surface-elev) !important;
            color: var(--text) !important;
            border-color: var(--border) !important;
        }}
        [data-testid="stSidebar"] div.stButton > button[kind="primary"],
        [data-testid="stSidebar"] div.stButton > button[data-testid="stBaseButton-primary"] {{
            background: var(--brand-soft) !important;
            border: 1px solid var(--brand-border) !important;
            color: var(--brand-text) !important;
            font-weight: 600 !important;
        }}
        [data-testid="stSidebar"] div.stButton > button[kind="primary"] *,
        [data-testid="stSidebar"] div.stButton > button[data-testid="stBaseButton-primary"] * {{
            color: var(--brand-text) !important;
        }}

        /* Sidebar compact stats tile */
        .sb-stats-card {{
            background: var(--surface-elev);
            border: 1px solid var(--border);
            border-radius: 11px;
            padding: 0.72rem 0.85rem;
            display: grid;
            grid-template-columns: repeat(3, 1fr);
            gap: 0.35rem;
            margin: 0.4rem 0 0.85rem 0;
        }}
        .sb-stat-val {{
            font-family: 'Plus Jakarta Sans', 'Inter', sans-serif;
            font-size: 1.05rem;
            font-weight: 800;
            color: var(--text) !important;
            font-variant-numeric: tabular-nums;
            line-height: 1.15;
        }}
        .sb-stat-lbl {{
            font-size: 0.67rem;
            font-weight: 600;
            color: var(--muted) !important;
            text-transform: uppercase;
            letter-spacing: 0.04em;
        }}

        /* ---- Top SaaS Workspace Bar ---- */
        .top-bar {{
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: center;
            gap: 0.75rem;
            padding-bottom: 0.9rem;
            margin-bottom: 1.35rem;
            border-bottom: 1px solid var(--border);
        }}
        .crumb {{
            display: flex;
            align-items: center;
            gap: 0.45rem;
            font-size: 0.82rem;
            color: var(--muted) !important;
        }}
        .crumb-active {{
            color: var(--text) !important;
            font-weight: 600;
        }}
        .top-status-group {{
            display: flex;
            align-items: center;
            gap: 0.55rem;
        }}
        .status-chip {{
            display: inline-flex;
            align-items: center;
            gap: 0.4rem;
            padding: 0.26rem 0.68rem;
            border-radius: 999px;
            font-size: 0.74rem;
            font-weight: 600;
            background: var(--surface);
            border: 1px solid var(--border);
            color: var(--text-sec) !important;
        }}
        .dot-live {{
            width: 7px; height: 7px;
            border-radius: 999px;
            background: var(--emerald);
            display: inline-block;
            box-shadow: 0 0 0 3px var(--good-bg);
        }}
        .dot-off {{
            width: 7px; height: 7px;
            border-radius: 999px;
            background: #F43F5E;
            display: inline-block;
        }}

        /* Page Hero Header */
        .page-hdr {{ margin-bottom: 1.35rem; }}
        .page-title {{
            font-family: 'Plus Jakarta Sans', 'Inter', sans-serif !important;
            color: var(--text) !important;
            font-size: 1.85rem;
            font-weight: 800;
            letter-spacing: -0.035em;
            line-height: 1.15;
            margin: 0;
        }}
        .page-sub {{
            color: var(--muted) !important;
            font-size: 0.92rem;
            margin-top: 0.3rem;
        }}

        /* KPI Cards */
        .kpi-card {{
            background: var(--surface);
            border: 1px solid var(--border);
            border-radius: 13px;
            padding: 1.05rem 1.2rem;
            box-shadow: var(--card-shadow), var(--card-inset);
            transition: border-color 0.16s ease, transform 0.16s ease;
        }}
        .kpi-card:hover {{
            border-color: var(--brand-border);
        }}
        .kpi-top {{
            display: flex;
            justify-content: space-between;
            align-items: center;
        }}
        .kpi-label {{
            color: var(--muted) !important;
            font-size: 0.75rem;
            font-weight: 600;
            letter-spacing: 0.02em;
        }}
        .kpi-dot {{
            width: 8px; height: 8px;
            border-radius: 999px;
        }}
        .kpi-val {{
            font-family: 'Plus Jakarta Sans', 'Inter', sans-serif !important;
            color: var(--text) !important;
            font-size: 1.9rem;
            font-weight: 800;
            letter-spacing: -0.03em;
            font-variant-numeric: tabular-nums;
            margin-top: 0.35rem;
            line-height: 1.1;
        }}
        .kpi-foot {{
            color: var(--muted) !important;
            font-size: 0.76rem;
            margin-top: 0.32rem;
        }}

        /* Cards & Forms */
        div[data-testid="stVerticalBlockBorderWrapper"] {{
            background-color: var(--surface) !important;
            border: 1px solid var(--border) !important;
            border-radius: 13px !important;
            box-shadow: var(--card-shadow), var(--card-inset);
        }}
        div[data-testid="stForm"] {{
            background-color: var(--surface) !important;
            border: 1px solid var(--border) !important;
            border-radius: 13px !important;
            padding: 1.2rem !important;
        }}

        /* Candidate Header Row with Avatar */
        .cand-row-hdr {{
            display: flex;
            align-items: center;
            gap: 0.85rem;
        }}
        .cand-avatar {{
            width: 42px;
            height: 42px;
            border-radius: 11px;
            background: linear-gradient(135deg, var(--brand), #0284C7);
            color: #FFFFFF !important;
            font-family: 'Plus Jakarta Sans', 'Inter', sans-serif;
            font-weight: 700;
            font-size: 0.9rem;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            flex-shrink: 0;
            box-shadow: 0 3px 10px rgba(11, 102, 240, 0.22);
        }}
        .cand-name-line {{
            font-family: 'Plus Jakarta Sans', 'Inter', sans-serif;
            font-size: 1.06rem;
            font-weight: 700;
            color: var(--text) !important;
            line-height: 1.2;
        }}
        .cand-meta-line {{
            font-size: 0.81rem;
            color: var(--muted) !important;
            margin-top: 0.16rem;
        }}

        /* ---- Controls: Inputs, Selects, Multiselect, Sliders, Checkboxes (Zero Red Bleed) ---- */
        .stApp [data-baseweb="input"],
        .stApp [data-baseweb="base-input"],
        .stApp [data-baseweb="textarea"],
        .stApp .stTextInput input,
        .stApp .stTextArea textarea,
        .stApp .stNumberInput input,
        .stApp [data-testid="stSelectbox"] [data-baseweb="select"] > div,
        .stApp [data-testid="stMultiSelect"] [data-baseweb="select"] > div,
        [data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] > div,
        [data-testid="stSidebar"] [data-baseweb="input"],
        [data-testid="stSidebar"] input {{
            background-color: var(--input) !important;
            color: var(--text) !important;
            border-color: var(--border-strong) !important;
            border-radius: 9px !important;
        }}
        .stApp [data-testid="stSelectbox"] [data-baseweb="select"] > div > div,
        .stApp [data-testid="stMultiSelect"] [data-baseweb="select"] > div > div,
        [data-testid="stSidebar"] [data-testid="stSelectbox"] [data-baseweb="select"] > div > div {{
            background-color: transparent !important;
            color: var(--text) !important;
        }}
        .stApp [data-testid="stNumberInput"] button {{
            background-color: var(--surface-elev) !important;
            color: var(--text) !important;
            border-color: var(--border-strong) !important;
        }}
        .stApp [data-testid="stNumberInput"] button svg {{
            fill: var(--text) !important;
        }}
        .stApp .stTextInput input:focus,
        .stApp .stTextArea textarea:focus,
        .stApp [data-baseweb="select"] > div:focus-within {{
            border-color: var(--brand) !important;
            box-shadow: 0 0 0 2px var(--brand-soft) !important;
        }}
        .stApp input::placeholder,
        .stApp textarea::placeholder {{
            color: var(--muted) !important;
            opacity: 0.85 !important;
        }}
        .stApp [data-baseweb="select"] span,
        .stApp [data-baseweb="select"] div,
        .stApp [data-baseweb="select"] input,
        .stApp [data-baseweb="select"] svg,
        [data-testid="stSidebar"] [data-baseweb="select"] span,
        [data-testid="stSidebar"] [data-baseweb="select"] div,
        [data-testid="stSidebar"] [data-baseweb="select"] svg {{
            color: var(--text) !important;
            fill: var(--muted) !important;
        }}

        /* Dropdown popovers */
        [data-baseweb="popover"],
        [data-baseweb="popover"] > div,
        [data-baseweb="menu"],
        ul[role="listbox"] {{
            background-color: var(--surface) !important;
            border: 1px solid var(--border-strong) !important;
            border-radius: 10px !important;
            box-shadow: 0 10px 30px rgba(0, 0, 0, 0.16) !important;
        }}
        ul[role="listbox"] li,
        [data-baseweb="menu"] li,
        [role="option"] {{
            color: var(--text) !important;
            background-color: var(--surface) !important;
        }}
        ul[role="listbox"] li:hover,
        [data-baseweb="menu"] li:hover,
        [role="option"]:hover,
        [role="option"][aria-selected="true"] {{
            background-color: var(--brand-soft) !important;
            color: var(--brand-text) !important;
        }}

        /* Override Streamlit default red on Checkboxes, Radios, Sliders, Progress, Multiselect Tags */
        [data-testid="stCheckbox"] label span[data-checked="true"],
        [data-testid="stCheckbox"] input:checked + div,
        [data-baseweb="checkbox"] [aria-checked="true"] {{
            background-color: var(--brand) !important;
            border-color: var(--brand) !important;
        }}
        [data-testid="stSlider"] [role="slider"] {{
            background-color: var(--brand) !important;
            border: 2px solid #FFFFFF !important;
            box-shadow: 0 1px 4px rgba(0,0,0,0.25) !important;
        }}
        [data-testid="stSlider"] [data-testid="stThumbValue"] {{
            color: var(--brand-text) !important;
            font-weight: 700 !important;
        }}
        [data-testid="stSlider"] div[data-baseweb="slider"] > div > div > div {{
            background: var(--brand) !important;
        }}
        [data-testid="stProgress"] > div > div > div > div {{
            background-color: var(--brand) !important;
        }}
        .stApp [data-testid="stMultiSelect"] [data-baseweb="tag"],
        .stApp [data-baseweb="tag"] {{
            background-color: var(--brand-soft) !important;
            border: 1px solid var(--brand-border) !important;
            border-radius: 7px !important;
        }}
        .stApp [data-testid="stMultiSelect"] [data-baseweb="tag"] span,
        .stApp [data-baseweb="tag"] span {{
            color: var(--brand-text) !important;
            font-weight: 600 !important;
        }}
        .stApp [data-testid="stMultiSelect"] [data-baseweb="tag"] svg,
        .stApp [data-baseweb="tag"] svg {{
            fill: var(--brand-text) !important;
        }}

        /* Expanders */
        .stApp [data-testid="stExpander"],
        [data-testid="stSidebar"] [data-testid="stExpander"],
        .stApp [data-testid="stExpander"] > details,
        [data-testid="stSidebar"] [data-testid="stExpander"] > details {{
            background-color: var(--surface) !important;
            border: 1px solid var(--border) !important;
            border-radius: 11px !important;
            overflow: hidden;
        }}
        .stApp [data-testid="stExpander"] > details > summary,
        [data-testid="stSidebar"] [data-testid="stExpander"] > details > summary {{
            background-color: var(--surface) !important;
            color: var(--text) !important;
            padding: 0.68rem 0.9rem !important;
        }}
        .stApp [data-testid="stExpander"] > details > summary:hover,
        [data-testid="stSidebar"] [data-testid="stExpander"] > details > summary:hover {{
            background-color: var(--surface-elev) !important;
        }}
        .stApp [data-testid="stExpander"] summary p,
        .stApp [data-testid="stExpander"] summary span,
        .stApp [data-testid="stExpander"] summary svg,
        [data-testid="stSidebar"] [data-testid="stExpander"] summary p,
        [data-testid="stSidebar"] [data-testid="stExpander"] summary span,
        [data-testid="stSidebar"] [data-testid="stExpander"] summary svg {{
            color: var(--text) !important;
            fill: var(--muted) !important;
            font-weight: 600 !important;
        }}
        .stApp [data-testid="stExpanderDetails"],
        [data-testid="stSidebar"] [data-testid="stExpanderDetails"] {{
            background-color: var(--surface) !important;
        }}

        /* File uploader */
        .stApp [data-testid="stFileUploaderDropzone"] {{
            background-color: var(--input) !important;
            border: 1.5px dashed var(--border-strong) !important;
            border-radius: 12px !important;
            padding: 1.25rem !important;
        }}
        .stApp [data-testid="stFileUploaderDropzone"] span,
        .stApp [data-testid="stFileUploaderDropzone"] div,
        .stApp [data-testid="stFileUploaderDropzone"] p {{
            color: var(--text-sec) !important;
        }}
        .stApp [data-testid="stFileUploaderDropzone"] small {{
            color: var(--muted) !important;
        }}
        .stApp [data-testid="stFileUploaderDropzone"] button,
        .stApp [data-testid="stBaseButton-secondary"] {{
            background-color: var(--surface-elev) !important;
            color: var(--text) !important;
            border: 1px solid var(--border-strong) !important;
            border-radius: 9px !important;
        }}
        .stApp [data-testid="stFileUploaderDropzone"] button *,
        .stApp [data-testid="stFileUploaderDropzone"] button svg {{
            color: var(--text) !important;
            fill: var(--text) !important;
        }}
        .stApp [data-testid="stFileUploaderFile"] {{
            background-color: var(--surface-elev) !important;
            border-radius: 8px !important;
            color: var(--text) !important;
        }}

        /* Main Area Buttons */
        [data-testid="stMain"] div.stButton > button,
        [data-testid="stMain"] div.stDownloadButton > button,
        [data-testid="stMain"] div[data-testid="stFormSubmitButton"] > button {{
            border-radius: 9px !important;
            font-weight: 600 !important;
            font-size: 0.87rem !important;
            min-height: 2.38rem !important;
            border: 1px solid var(--border-strong) !important;
            background-color: var(--surface) !important;
            color: var(--text) !important;
            transition: all 0.14s ease;
        }}
        [data-testid="stMain"] div.stButton > button p,
        [data-testid="stMain"] div.stDownloadButton > button p,
        [data-testid="stMain"] div[data-testid="stFormSubmitButton"] > button p {{
            color: var(--text) !important;
        }}
        [data-testid="stMain"] div.stButton > button:hover,
        [data-testid="stMain"] div.stDownloadButton > button:hover {{
            border-color: var(--brand) !important;
            background-color: var(--brand-soft) !important;
        }}
        [data-testid="stMain"] button[kind="primary"],
        [data-testid="stMain"] button[data-testid="stBaseButton-primary"],
        [data-testid="stMain"] button[data-testid="stBaseButton-primaryFormSubmit"] {{
            background: linear-gradient(135deg, var(--brand), var(--brand-hover)) !important;
            border-color: var(--brand) !important;
            color: #FFFFFF !important;
            box-shadow: 0 2px 10px rgba(11, 102, 240, 0.24) !important;
        }}
        [data-testid="stMain"] button[kind="primary"] *,
        [data-testid="stMain"] button[data-testid="stBaseButton-primary"] *,
        [data-testid="stMain"] button[data-testid="stBaseButton-primaryFormSubmit"] * {{
            color: #FFFFFF !important;
        }}

        /* Tabs — crisp SaaS segmented underline in Brand Blue */
        .stApp button[data-baseweb="tab"] {{
            color: var(--muted) !important;
            font-weight: 600 !important;
            font-size: 0.88rem !important;
            background: transparent !important;
            padding-bottom: 0.6rem !important;
        }}
        .stApp button[data-baseweb="tab"][aria-selected="true"] {{
            color: var(--brand-text) !important;
        }}
        .stApp [data-baseweb="tab-highlight"] {{
            background-color: var(--brand) !important;
            height: 2.5px !important;
        }}
        .stApp [data-baseweb="tab-border"] {{
            background-color: var(--border) !important;
        }}

        /* Alerts */
        .stApp [data-testid="stAlert"] {{
            background-color: var(--alert-bg) !important;
            border: 1px solid var(--brand-border) !important;
            border-radius: 11px !important;
        }}
        .stApp [data-testid="stAlert"] p,
        .stApp [data-testid="stAlert"] div {{
            color: var(--text) !important;
        }}

        /* Badges, Chips, Score Pills, Tables */
        .badge {{
            display: inline-flex;
            align-items: center;
            gap: 0.3rem;
            padding: 0.18rem 0.6rem;
            border-radius: 999px;
            font-size: 0.73rem;
            font-weight: 600;
            border: 1px solid transparent;
            white-space: nowrap;
        }}
        .b-good {{ background: var(--good-bg); color: var(--good-txt) !important; border-color: var(--good-bd); }}
        .b-warn {{ background: var(--warn-bg); color: var(--warn-txt) !important; border-color: var(--warn-bd); }}
        .b-bad  {{ background: var(--bad-bg);  color: var(--bad-txt) !important;  border-color: var(--bad-bd); }}
        .b-info {{ background: var(--info-bg); color: var(--info-txt) !important; border-color: var(--info-bd); }}
        .b-neut {{ background: var(--neut-bg); color: var(--neut-txt) !important; border-color: var(--neut-bd); }}

        .score-badge {{
            display: inline-flex;
            align-items: center;
            gap: 0.35rem;
            padding: 0.32rem 0.76rem;
            border-radius: 10px;
            font-family: 'Plus Jakarta Sans', 'Inter', sans-serif;
            font-size: 0.98rem;
            font-weight: 800;
            font-variant-numeric: tabular-nums;
            border: 1px solid transparent;
        }}

        .chip-row {{
            display: flex;
            flex-wrap: wrap;
            gap: 0.36rem;
            margin: 0.38rem 0 0.65rem 0;
        }}
        .chip {{
            background: var(--neut-bg);
            color: var(--text-sec) !important;
            border: 1px solid var(--border);
            padding: 0.18rem 0.56rem;
            border-radius: 6px;
            font-size: 0.75rem;
            font-weight: 500;
        }}
        .chip-miss {{
            background: var(--warn-bg);
            color: var(--warn-txt) !important;
            border: 1px solid var(--warn-bd);
        }}

        .sub-grid {{
            display: grid;
            grid-template-columns: repeat(3, minmax(0, 1fr));
            gap: 0.65rem;
            margin: 0.55rem 0 0.85rem 0;
        }}
        .sub-grid-compact {{
            display: grid;
            grid-template-columns: 1fr;
            gap: 0.48rem;
            margin: 0.55rem 0 0.8rem 0;
        }}
        .sub-card {{
            background: var(--surface-elev);
            border: 1px solid var(--border);
            border-radius: 9px;
            padding: 0.56rem 0.74rem;
        }}
        .sub-top {{
            display: flex;
            justify-content: space-between;
            font-size: 0.75rem;
            font-weight: 600;
            font-variant-numeric: tabular-nums;
            color: var(--text-sec) !important;
            margin-bottom: 0.32rem;
        }}
        .bar-track {{
            width: 100%;
            height: 6px;
            background: var(--border);
            border-radius: 999px;
            overflow: hidden;
        }}
        .bar-fill {{
            height: 100%;
            border-radius: 999px;
        }}

        .funnel-row {{ margin-bottom: 0.66rem; }}
        .funnel-top {{
            display: flex;
            justify-content: space-between;
            font-size: 0.81rem;
            font-variant-numeric: tabular-nums;
            margin-bottom: 0.25rem;
        }}
        .funnel-label {{ color: var(--text-sec) !important; font-weight: 600; }}
        .funnel-val {{ color: var(--muted) !important; font-weight: 600; }}

        .ev-table {{
            width: 100%;
            border-collapse: collapse;
            font-size: 0.83rem;
            margin-top: 0.4rem;
        }}
        .ev-table th {{
            text-align: left;
            padding: 0.55rem 0.68rem;
            border-bottom: 1px solid var(--border-strong);
            color: var(--muted) !important;
            font-size: 0.71rem;
            text-transform: uppercase;
            letter-spacing: 0.06em;
        }}
        .ev-table td {{
            padding: 0.58rem 0.68rem;
            border-bottom: 1px solid var(--border);
            color: var(--text-sec) !important;
            vertical-align: top;
        }}
        .cmp-win {{
            color: var(--good-txt) !important;
            font-weight: 700 !important;
        }}

        .queue-banner {{
            background: var(--brand-soft);
            border: 1px solid var(--brand-border);
            border-radius: 10px;
            padding: 0.64rem 0.9rem;
            font-size: 0.84rem;
            color: var(--text) !important;
            margin: 0.55rem 0;
        }}

        .kanban-col-hdr {{
            background: var(--surface-elev);
            border: 1px solid var(--border);
            border-radius: 10px;
            padding: 0.52rem 0.74rem;
            margin-bottom: 0.6rem;
            display: flex;
            justify-content: space-between;
            align-items: center;
            font-size: 0.8rem;
            font-weight: 700;
            color: var(--text) !important;
        }}
        .kanban-count {{
            background: var(--brand-soft);
            color: var(--brand-text) !important;
            padding: 0.1rem 0.48rem;
            border-radius: 999px;
            font-size: 0.71rem;
            font-variant-numeric: tabular-nums;
        }}

        /* Footer & LinkedIn Credit */
        .saas-footer {{
            margin-top: 2.4rem;
            padding-top: 1.15rem;
            border-top: 1px solid var(--border);
            display: flex;
            flex-wrap: wrap;
            justify-content: space-between;
            align-items: center;
            gap: 0.75rem;
            font-size: 0.79rem;
            color: var(--muted) !important;
        }}
        .creator-link {{
            display: inline-flex;
            align-items: center;
            gap: 0.42rem;
            background: var(--surface);
            border: 1px solid var(--border-strong);
            border-radius: 999px;
            padding: 0.34rem 0.92rem;
            font-size: 0.8rem;
            color: var(--text-sec) !important;
            text-decoration: none !important;
            transition: all 0.16s ease;
        }}
        .creator-link:hover {{
            border-color: var(--brand) !important;
            background: var(--brand-soft) !important;
            transform: translateY(-1px);
        }}
        .creator-name {{
            color: var(--brand-text) !important;
            font-weight: 700;
        }}
        hr {{ border-color: var(--border) !important; }}
        </style>
        """,
        unsafe_allow_html=True,
    )


# -------------------- UI Helpers --------------------

def get_api_key() -> str:
    if st.session_state.api_key_override.strip():
        return st.session_state.api_key_override.strip()
    try:
        value = st.secrets.get("GEMINI_API_KEY", "")
    except Exception:
        value = ""
    if not value:
        value = os.environ.get("GEMINI_API_KEY", "")
    return str(value).strip()


def get_active_model() -> str:
    if st.session_state.selected_model == "Custom model ID...":
        return st.session_state.custom_model.strip() or DEFAULT_MODELS[0]
    return st.session_state.selected_model


def get_job_by_id(job_id: str):
    return next((j for j in st.session_state.jobs if j["id"] == job_id), None)


def get_job_candidates(job_id: str) -> list:
    return [c for c in st.session_state.candidates if c.get("job_id") == job_id]


def score_meta(score: float):
    if score >= 75:
        return "b-good", "#10B981", "Strong fit"
    if score >= 50:
        return "b-warn", "#F59E0B", "Moderate fit"
    return "b-bad", "#F43F5E", "Low fit"


def stage_badge_html(status: str) -> str:
    mapping = {
        "Hired": "b-good",
        "Offer": "b-good",
        "Shortlisted": "b-good",
        "Interviewing": "b-info",
        "In review": "b-warn",
        "Needs review": "b-neut",
        "Rejected": "b-bad",
        "Open": "b-good",
        "On hold": "b-warn",
        "Closed": "b-neut",
    }
    return f'<span class="badge {mapping.get(status, "b-neut")}">{esc(status)}</span>'


def score_badge_html(score: float) -> str:
    cls, _, _ = score_meta(score)
    return f'<span class="score-badge {cls}">{score:.0f}%</span>'


def stars_html(rating: int) -> str:
    r = max(0, min(5, int(rating or 0)))
    return "★" * r + "☆" * (5 - r)


def render_top_bar(section_label: str):
    has_key = bool(get_api_key())
    dot_cls = "dot-live" if has_key else "dot-off"
    key_txt = "AI Engine Ready" if has_key else "API Key Required"
    model_name = get_active_model()
    render_html(
        f'<div class="top-bar">'
        f'<div class="crumb"><span>ResumeMatch</span><span>/</span><span class="crumb-active">{esc(section_label)}</span></div>'
        f'<div class="top-status-group">'
        f'<span class="status-chip"><span class="{dot_cls}"></span>{esc(key_txt)}</span>'
        f'<span class="status-chip">{esc(model_name)}</span>'
        f'</div>'
        f'</div>'
    )


def render_page_header(section_label: str, title: str, subtitle: str):
    render_top_bar(section_label)
    render_html(
        f'<div class="page-hdr">'
        f'<div class="page-title">{esc(title)}</div>'
        f'<div class="page-sub">{esc(subtitle)}</div>'
        f'</div>'
    )


def render_kpi(label: str, value, foot: str = "", dot_color: str = "#0B66F0"):
    render_html(
        f'<div class="kpi-card">'
        f'<div class="kpi-top"><span class="kpi-label">{esc(label)}</span>'
        f'<span class="kpi-dot" style="background:{dot_color};"></span></div>'
        f'<div class="kpi-val">{esc(value)}</div>'
        f'<div class="kpi-foot">{esc(foot)}</div>'
        f'</div>'
    )


def render_bar_list(items: list, color_map: dict | None = None):
    max_val = max((cnt for _, cnt, _ in items), default=1) or 1
    blocks = []
    for label, count, right_text in items:
        pct = (count / max_val) * 100.0 if max_val else 0.0
        fill_color = (color_map or {}).get(label, "#0B66F0")
        blocks.append(
            f'<div class="funnel-row">'
            f'<div class="funnel-top">'
            f'<span class="funnel-label">{esc(label)}</span>'
            f'<span class="funnel-val">{esc(right_text)}</span>'
            f'</div>'
            f'<div class="bar-track">'
            f'<div class="bar-fill" style="width:{pct:.1f}%; background:{fill_color};"></div>'
            f'</div>'
            f'</div>'
        )
    render_html("".join(blocks))


def render_chips(items: list, missing: bool = False, limit: int = 16):
    cleaned = [str(s).strip() for s in safe_list(items) if str(s).strip()]
    if not cleaned:
        st.caption("None flagged." if missing else "No skills identified.")
        return
    cls = "chip chip-miss" if missing else "chip"
    shown = cleaned[:limit]
    html_chips = "".join(f'<span class="{cls}">{esc(x)}</span>' for x in shown)
    if len(cleaned) > limit:
        html_chips += f'<span class="chip">+{len(cleaned) - limit} more</span>'
    render_html(f'<div class="chip-row">{html_chips}</div>')


def render_subscores(subscores: dict, compact: bool = False):
    if not isinstance(subscores, dict) or not subscores:
        return
    specs = [
        ("Skills Fit", subscores.get("skills_fit")),
        ("Experience Fit", subscores.get("experience_fit")),
        ("Role Alignment", subscores.get("role_alignment")),
    ]
    valid = [(lbl, clamp_score(v)) for lbl, v in specs if v is not None]
    if not valid:
        return
    grid_cls = "sub-grid-compact" if compact else "sub-grid"
    cards = []
    for lbl, val in valid:
        _, color, _ = score_meta(val)
        cards.append(
            f'<div class="sub-card">'
            f'<div class="sub-top"><span>{esc(lbl)}</span><span>{val:.0f}%</span></div>'
            f'<div class="bar-track">'
            f'<div class="bar-fill" style="width:{val:.1f}%; background:{color};"></div>'
            f'</div>'
            f'</div>'
        )
    render_html(f'<div class="{grid_cls}">{"".join(cards)}</div>')


def render_evidence_table(evidence_list: list):
    items = [e for e in safe_list(evidence_list) if isinstance(e, dict)]
    if not items:
        st.caption("No requirement-level evidence returned.")
        return
    rows = []
    for item in items:
        rows.append(
            f'<tr>'
            f'<td><strong>{esc(item.get("requirement", "Requirement"))}</strong></td>'
            f'<td>{esc(item.get("resume_evidence", "—"))}</td>'
            f'<td>{esc(item.get("assessment", "—"))}</td>'
            f'</tr>'
        )
    render_html(
        f'<table class="ev-table">'
        f'<thead><tr>'
        f'<th style="width:24%;">Requirement</th>'
        f'<th style="width:38%;">Resume Evidence</th>'
        f'<th style="width:38%;">Assessment</th>'
        f'</tr></thead>'
        f'<tbody>{"".join(rows)}</tbody>'
        f'</table>'
    )


def render_comparison_matrix(selected_cands: list[dict]):
    headers = "<th>Metric</th>" + "".join(
        f'<th>{esc(c["candidate_name"])}<br><span style="font-weight:400;opacity:0.75;text-transform:none;">{esc(c["filename"])}</span></th>'
        for c in selected_cands
    )

    def numeric_row(label: str, vals: list[float], suffix: str = "%") -> str:
        top = max(vals) if vals else 0.0
        cells = []
        for v in vals:
            cls = ' class="cmp-win"' if (v == top and len(set(vals)) > 1) else ""
            cells.append(f'<td{cls}>{v:.0f}{suffix}</td>')
        return f'<tr><td><strong>{esc(label)}</strong></td>{"".join(cells)}</tr>'

    rows = [
        numeric_row("Overall Match", [c.get("match_score", 0.0) for c in selected_cands]),
        numeric_row("Skills Fit", [c.get("subscores", {}).get("skills_fit", 0.0) for c in selected_cands]),
        numeric_row("Experience Fit", [c.get("subscores", {}).get("experience_fit", 0.0) for c in selected_cands]),
        numeric_row("Role Alignment", [c.get("subscores", {}).get("role_alignment", 0.0) for c in selected_cands]),
        (
            "<tr><td><strong>Experience</strong></td>"
            + "".join(f'<td>{esc(c.get("years_experience", "Not stated"))}</td>' for c in selected_cands)
            + "</tr>"
        ),
        (
            "<tr><td><strong>Stage</strong></td>"
            + "".join(f'<td>{stage_badge_html(c.get("status", "Needs review"))}</td>' for c in selected_cands)
            + "</tr>"
        ),
        (
            "<tr><td><strong>Recruiter Rating</strong></td>"
            + "".join(f'<td>{stars_html(c.get("rating", 0))}</td>' for c in selected_cands)
            + "</tr>"
        ),
    ]
    render_html(
        f'<table class="ev-table">'
        f'<thead><tr>{headers}</tr></thead>'
        f'<tbody>{"".join(rows)}</tbody>'
        f'</table>'
    )


# -------------------- File Extraction & Parsing --------------------

def extract_pdf(file_obj) -> str:
    file_obj.seek(0)
    reader = PdfReader(file_obj)
    return "\n".join(page.extract_text() or "" for page in reader.pages)


def extract_docx(file_obj) -> str:
    file_obj.seek(0)
    document = Document(file_obj)
    parts = [p.text.strip() for p in document.paragraphs if p.text and p.text.strip()]
    for table in document.tables:
        for row in table.rows:
            row_text = " | ".join(cell.text.strip() for cell in row.cells if cell.text and cell.text.strip())
            if row_text:
                parts.append(row_text)
    return "\n".join(parts)


def extract_txt(file_obj) -> str:
    file_obj.seek(0)
    raw = file_obj.read()
    return raw.decode("utf-8", errors="replace") if isinstance(raw, (bytes, bytearray)) else str(raw)


def extract_text(uploaded_file) -> str:
    ext = Path(uploaded_file.name).suffix.lower()
    if ext == ".pdf":
        return extract_pdf(uploaded_file)
    if ext == ".docx":
        return extract_docx(uploaded_file)
    if ext == ".txt":
        return extract_txt(uploaded_file)
    raise ValueError("Unsupported file type. Upload PDF, DOCX, or TXT.")


def clean_text(value: str) -> str:
    return re.sub(r"\s+", " ", value or "").strip()


def clean_filename_as_name(filename: str) -> str:
    stem = Path(filename).stem
    stem = re.sub(r"[_\-]+", " ", stem)
    stem = re.sub(r"\b(resume|cv|final|updated|copy|profile|202\d)\b", "", stem, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s+", " ", stem).strip()
    return cleaned.title() if cleaned else filename


def compute_weighted_score(subscores: dict, weights: tuple[int, int, int]) -> float:
    w_skills, w_exp, w_role = weights
    total_w = w_skills + w_exp + w_role
    if total_w <= 0:
        w_skills, w_exp, w_role, total_w = 40, 35, 25, 100
    s_fit = clamp_score(subscores.get("skills_fit", 0))
    e_fit = clamp_score(subscores.get("experience_fit", 0))
    r_fit = clamp_score(subscores.get("role_alignment", 0))
    weighted = (s_fit * w_skills + e_fit * w_exp + r_fit * w_role) / total_w
    return round(max(0.0, min(100.0, weighted)), 1)


def parse_json_response(text: str) -> dict:
    cleaned = (text or "").strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        parsed = json.loads(cleaned)
        if isinstance(parsed, dict):
            return parsed
    except json.JSONDecodeError:
        pass
    start, end = cleaned.find("{"), cleaned.rfind("}")
    if start >= 0 and end > start:
        parsed = json.loads(cleaned[start : end + 1])
        if isinstance(parsed, dict):
            return parsed
    raise ValueError("The analysis service returned an unreadable JSON response.")


# -------------------- Gemini API Client --------------------

def call_gemini_api(
    system_instruction: str,
    prompt: str,
    api_key: str,
    model: str,
    json_mode: bool = True,
    temperature: float = 0.2,
    auto_fallback: bool = True,
) -> str:
    models_to_try = [model]
    if auto_fallback:
        for fb in ("gemini-3.5-flash-lite", "gemini-3.8-flash", "gemini-3.1-flash-lite"):
            if fb not in models_to_try:
                models_to_try.append(fb)

    retryable_codes = {429, 500, 502, 503, 504}
    last_error = None

    for current_model in models_to_try:
        endpoint = f"https://generativelanguage.googleapis.com/v1beta/models/{current_model}:generateContent"
        gen_config = {"temperature": temperature}
        if json_mode:
            gen_config["responseMimeType"] = "application/json"

        payload = {
            "systemInstruction": {"parts": [{"text": system_instruction}]},
            "contents": [{"role": "user", "parts": [{"text": prompt}]}],
            "generationConfig": gen_config,
        }

        for attempt in range(2):
            req = urllib.request.Request(
                endpoint,
                data=json.dumps(payload).encode("utf-8"),
                headers={"Content-Type": "application/json", "x-goog-api-key": api_key},
                method="POST",
            )
            try:
                with urllib.request.urlopen(req, timeout=90) as resp:
                    body = resp.read().decode("utf-8")
                data = json.loads(body)
                return data["candidates"][0]["content"]["parts"][0]["text"]
            except urllib.error.HTTPError as err:
                try:
                    err_json = json.loads(err.read().decode("utf-8", errors="replace"))
                    msg = err_json.get("error", {}).get("message", "Request rejected.")
                except Exception:
                    msg = f"HTTP {err.code} from Gemini API."
                last_error = RuntimeError(f"Service error on {current_model} (HTTP {err.code}): {msg}")
                if err.code in (401, 403):
                    raise last_error
                if err.code in retryable_codes and attempt == 0:
                    time.sleep(1.3)
                    continue
                break
            except urllib.error.URLError as err:
                last_error = RuntimeError(f"Network error: {err.reason}")
                if attempt == 0:
                    time.sleep(1.0)
                    continue
                raise last_error
            except (KeyError, IndexError, TypeError, json.JSONDecodeError) as err:
                last_error = RuntimeError(f"Unexpected API response from {current_model}: {err}")
                break

    raise last_error or RuntimeError("Gemini API call failed.")


def assess_resume(
    job_description: str,
    resume_text: str,
    filename: str,
    api_key: str,
    model: str,
    must_have_skills: str = "",
    weights: tuple[int, int, int] = (40, 35, 25),
    auto_fallback: bool = True,
) -> dict:
    system_instruction = (
        "You are an evidence-focused recruitment assistant. Compare the resume strictly "
        "against job-relevant requirements. Never infer or score age, gender, race, "
        "religion, disability, health, marital/family status, nationality, photographs, "
        "or other protected characteristics. Missing evidence is not proof a candidate "
        "lacks a skill. Never invent facts. Return valid JSON only. Scores are advisory "
        "and require manual human review."
    )

    priority_block = (
        f"\nPRIORITY / MUST-HAVE SKILLS:\n{must_have_skills.strip()}\n"
        if must_have_skills.strip()
        else ""
    )

    prompt = f"""
JOB DESCRIPTION:
{job_description[:12000]}
{priority_block}
RESUME FILE:
{filename}

RESUME TEXT:
{resume_text[:22000]}

Return JSON with exactly this schema:
{{
  "candidate_name": "Full name from resume, or empty string if absent",
  "email": "Email address from resume, or empty string if absent",
  "phone": "Phone number from resume, or empty string if absent",
  "location": "City/region from resume, or 'Not stated'",
  "current_role": "Most recent job title, or 'Not stated'",
  "years_experience": "Approximate relevant experience e.g. '4.5 years' or 'Not stated'",
  "subscores": {{
    "skills_fit": 0,
    "experience_fit": 0,
    "role_alignment": 0
  }},
  "overall_assessment": "2-4 sentence evidence-based summary",
  "relevant_experience": ["relevant or transferable experience bullet"],
  "matching_skills": ["skills supported by resume evidence"],
  "missing_priority_skills": ["priority/must-have skills without clear resume evidence"],
  "potential_gaps": ["job requirement for which evidence was not found"],
  "evidence": [
    {{
      "requirement": "job requirement",
      "resume_evidence": "short faithful excerpt or summary from resume",
      "assessment": "how it relates to the requirement"
    }}
  ],
  "recruiter_questions": ["targeted follow-up interview question"],
  "confidence": "Low, Medium, or High"
}}

Score each subscore from 0 to 100 based on demonstrated responsibilities, measurable impact,
seniority, and transferable capabilities. Do not reward keyword stuffing alone.
"""

    raw_answer = call_gemini_api(
        system_instruction=system_instruction,
        prompt=prompt,
        api_key=api_key,
        model=model,
        json_mode=True,
        temperature=0.2,
        auto_fallback=auto_fallback,
    )
    parsed = parse_json_response(raw_answer)

    raw_sub = parsed.get("subscores") if isinstance(parsed.get("subscores"), dict) else {}
    subscores = {
        "skills_fit": clamp_score(raw_sub.get("skills_fit", parsed.get("match_score", 0))),
        "experience_fit": clamp_score(raw_sub.get("experience_fit", parsed.get("match_score", 0))),
        "role_alignment": clamp_score(raw_sub.get("role_alignment", parsed.get("match_score", 0))),
    }
    weighted_score = compute_weighted_score(subscores, weights)

    raw_name = str(parsed.get("candidate_name") or "").strip()
    return normalize_candidate({
        "filename": filename,
        "candidate_name": raw_name if raw_name else clean_filename_as_name(filename),
        "email": parsed.get("email", ""),
        "phone": parsed.get("phone", ""),
        "location": parsed.get("location", "Not stated"),
        "current_role": parsed.get("current_role", "Not stated"),
        "years_experience": parsed.get("years_experience", "Not stated"),
        "resume_text": resume_text[:24000],
        "match_score": weighted_score,
        "subscores": subscores,
        "overall_assessment": parsed.get("overall_assessment", "No assessment returned."),
        "relevant_experience": parsed.get("relevant_experience", []),
        "matching_skills": parsed.get("matching_skills", []),
        "missing_priority_skills": parsed.get("missing_priority_skills", []),
        "potential_gaps": parsed.get("potential_gaps", []),
        "evidence": parsed.get("evidence", []),
        "recruiter_questions": parsed.get("recruiter_questions", []),
        "confidence": parsed.get("confidence", "Medium"),
    })


def generate_polished_jd(role_title: str, rough_notes: str, api_key: str, model: str, auto_fallback: bool) -> str:
    sys_msg = (
        "You are an expert talent acquisition partner. Rewrite rough hiring notes into a clean, "
        "inclusive, structured job description with sections: Role Overview, Key Responsibilities, "
        "Must-Have Qualifications, and Nice-to-Have Skills. Keep it crisp and free of buzzwords."
    )
    prompt = f"Role Title: {role_title or 'Open Role'}\n\nRough Notes:\n{rough_notes[:6000]}"
    return call_gemini_api(
        system_instruction=sys_msg,
        prompt=prompt,
        api_key=api_key,
        model=model,
        json_mode=False,
        temperature=0.4,
        auto_fallback=auto_fallback,
    ).strip()


def generate_outreach_email(
    candidate: dict,
    email_type: str,
    api_key: str,
    model: str,
    auto_fallback: bool,
) -> str:
    name = candidate.get("candidate_name", "Candidate")
    role = candidate.get("job_title", "the role")
    skills = ", ".join(candidate.get("matching_skills", [])[:4])
    questions = candidate.get("recruiter_questions", [])[:2]

    if not api_key:
        if email_type == "Interview Invitation":
            skill_phrase = f", particularly in {skills}" if skills else ""
            return (
                f"Subject: Interview Invitation — {role}\n\n"
                f"Hi {name},\n\n"
                f"Thank you for applying for the {role} position. We were impressed by your background"
                f"{skill_phrase}, and would love to schedule an initial conversation.\n\n"
                f"Could you please share 2–3 time slots that work well for you over the next few days?\n\n"
                f"Best regards,\nRecruitment Team"
            )
        if email_type == "Screening Follow-up":
            q_lines = "\n".join(f"- {q}" for q in questions) or "- Your current notice period and availability"
            return (
                f"Subject: Quick Follow-up — {role}\n\n"
                f"Hi {name},\n\n"
                f"Thanks for your interest in the {role} role. Before we move to the next step, could you share brief details on:\n"
                f"{q_lines}\n\n"
                f"Looking forward to hearing from you.\n\n"
                f"Best regards,\nRecruitment Team"
            )
        return (
            f"Subject: Update on your application — {role}\n\n"
            f"Hi {name},\n\n"
            f"Thank you for taking the time to apply for the {role} position. After careful review, "
            f"we have decided to move forward with other candidates whose current experience aligns more closely "
            f"with this role's immediate needs.\n\n"
            f"We appreciate your interest and wish you every success in your search.\n\n"
            f"Best regards,\nRecruitment Team"
        )

    sys_msg = (
        "You are a thoughtful, modern recruiter. Write a concise, respectful, human-sounding email "
        "(under 140 words) starting with 'Subject: ...'. Never reference AI scores or automated percentages."
    )
    prompt = (
        f"Email type: {email_type}\n"
        f"Candidate name: {name}\n"
        f"Role: {role}\n"
        f"Relevant highlights: {skills or 'General fit'}\n"
        f"Follow-up questions (if applicable): {questions}\n"
    )
    return call_gemini_api(
        system_instruction=sys_msg,
        prompt=prompt,
        api_key=api_key,
        model=model,
        json_mode=False,
        temperature=0.5,
        auto_fallback=auto_fallback,
    ).strip()


# -------------------- Candidate Mutations & Exports --------------------

def upsert_candidate(result: dict, job_id: str, job_title: str) -> bool:
    """Upsert by filename + job_id while preserving recruiter stage, rating, notes, and full resume_text."""
    for existing in st.session_state.candidates:
        if existing.get("filename") == result["filename"] and existing.get("job_id") == job_id:
            preserved_status = existing.get("status", "Needs review")
            preserved_notes = existing.get("notes", "")
            preserved_rating = existing.get("rating", 0)
            preserved_id = existing["id"]
            preserved_added = existing.get("added_on", datetime.now().strftime("%d %b %Y"))
            preserved_resume = existing.get("resume_text", "")
            existing.update(result)
            existing.update({
                "id": preserved_id,
                "job_id": job_id,
                "job_title": job_title,
                "status": preserved_status,
                "notes": preserved_notes,
                "rating": preserved_rating,
                "added_on": preserved_added,
                "updated_on": datetime.now().strftime("%d %b %Y"),
                "resume_text": result.get("resume_text") or preserved_resume,
            })
            save_workspace_to_disk()
            return False

    new_cand = normalize_candidate(result)
    new_cand["job_id"] = job_id
    new_cand["job_title"] = job_title
    st.session_state.candidates.append(new_cand)
    save_workspace_to_disk()
    return True


def build_candidate_csv(candidates_list: list) -> bytes:
    fieldnames = [
        "Candidate Name",
        "Email",
        "Phone",
        "Location",
        "Source File",
        "Job",
        "Current Role",
        "Experience",
        "Match Score (%)",
        "Skills Fit (%)",
        "Experience Fit (%)",
        "Role Alignment (%)",
        "Stage",
        "Recruiter Rating (1-5)",
        "Assessment",
        "Matching Skills",
        "Missing Priority Skills",
        "Potential Gaps",
        "Recruiter Notes",
        "Confidence",
        "Added On",
    ]
    buffer = io.StringIO()
    writer = csv.DictWriter(buffer, fieldnames=fieldnames)
    writer.writeheader()
    for item in candidates_list:
        sub = item.get("subscores", {})
        writer.writerow({
            "Candidate Name": item.get("candidate_name", ""),
            "Email": item.get("email", ""),
            "Phone": item.get("phone", ""),
            "Location": item.get("location", ""),
            "Source File": item.get("filename", ""),
            "Job": item.get("job_title", ""),
            "Current Role": item.get("current_role", ""),
            "Experience": item.get("years_experience", ""),
            "Match Score (%)": item.get("match_score", 0),
            "Skills Fit (%)": sub.get("skills_fit", ""),
            "Experience Fit (%)": sub.get("experience_fit", ""),
            "Role Alignment (%)": sub.get("role_alignment", ""),
            "Stage": item.get("status", ""),
            "Recruiter Rating (1-5)": item.get("rating", 0),
            "Assessment": item.get("overall_assessment", ""),
            "Matching Skills": ", ".join(safe_list(item.get("matching_skills"))),
            "Missing Priority Skills": ", ".join(safe_list(item.get("missing_priority_skills"))),
            "Potential Gaps": " | ".join(safe_list(item.get("potential_gaps"))),
            "Recruiter Notes": item.get("notes", ""),
            "Confidence": item.get("confidence", ""),
            "Added On": item.get("added_on", ""),
        })
    return buffer.getvalue().encode("utf-8-sig")


def build_interview_guide_md(cand: dict) -> str:
    lines = [
        f"# Interview Guide — {cand.get('candidate_name', 'Candidate')}",
        f"**Role:** {cand.get('job_title', 'N/A')}  ",
        f"**Current Role:** {cand.get('current_role', 'Not stated')} ({cand.get('years_experience', 'Not stated')})  ",
        f"**Advisory Match Score:** {cand.get('match_score', 0)}% (Confidence: {cand.get('confidence', 'Medium')})  ",
        f"**Stage:** {cand.get('status', 'Needs review')}  ",
        "",
        "## Executive Summary",
        cand.get("overall_assessment", ""),
        "",
        "## Verified Matching Skills",
        ", ".join(cand.get("matching_skills", [])) or "None listed",
        "",
        "## Areas to Probe / Potential Gaps",
    ]
    for gap in cand.get("potential_gaps", []):
        lines.append(f"- {gap}")
    lines.append("")
    lines.append("## Suggested Interview Questions")
    for idx, q in enumerate(cand.get("recruiter_questions", []), start=1):
        lines.append(f"{idx}. {q}")
    if cand.get("notes"):
        lines.extend(["", "## Recruiter Notes", cand["notes"]])
    lines.extend(["", "---", f"*Generated with ResumeMatch · Created by [{CREATOR_NAME}]({CREATOR_LINKEDIN})*"])
    return "\n".join(lines)


def build_html_shortlist_report(candidates_list: list, scope_label: str) -> bytes:
    sorted_cands = sorted(candidates_list, key=lambda x: x.get("match_score", 0), reverse=True)
    cards_html = []
    for idx, c in enumerate(sorted_cands, start=1):
        skills = ", ".join(c.get("matching_skills", [])[:10]) or "—"
        gaps = "".join(f"<li>{esc(g)}</li>" for g in c.get("potential_gaps", [])[:4]) or "<li>None flagged</li>"
        qs = "".join(f"<li>{esc(q)}</li>" for q in c.get("recruiter_questions", [])[:3]) or "<li>—</li>"
        notes_text = c.get("notes", "")
        notes_block = f'<p class="notes"><strong>Recruiter Notes:</strong> {esc(notes_text)}</p>' if notes_text else ""
        cards_html.append(
            f'<div class="card">'
            f'<div class="row"><div><h3>#{idx} · {esc(c.get("candidate_name"))}</h3>'
            f'<div class="meta">{esc(c.get("job_title"))} · {esc(c.get("current_role"))} · {esc(c.get("years_experience"))} · Stage: <strong>{esc(c.get("status"))}</strong></div></div>'
            f'<div class="score">{c.get("match_score", 0):.0f}%</div></div>'
            f'<p>{esc(c.get("overall_assessment"))}</p>'
            f'<p><strong>Matching Skills:</strong> {esc(skills)}</p>'
            f'<div class="grid"><div><strong>Potential Gaps</strong><ul>{gaps}</ul></div>'
            f'<div><strong>Suggested Interview Questions</strong><ul>{qs}</ul></div></div>'
            f'{notes_block}'
            f'</div>'
        )

    generated_ts = datetime.now().strftime("%d %b %Y, %H:%M")
    doc = (
        "<!DOCTYPE html>\n<html lang=\"en\">\n<head>\n<meta charset=\"utf-8\" />\n"
        "<title>ResumeMatch Shortlist Report</title>\n"
        "<style>\n"
        "  body { font-family: Inter, -apple-system, sans-serif; color: #091E42; background: #F6F8FC; margin: 0; padding: 32px; }\n"
        "  .wrap { max-width: 960px; margin: 0 auto; }\n"
        "  .brand-top { display: flex; justify-content: space-between; align-items: center; margin-bottom: 20px; padding-bottom: 16px; border-bottom: 1px solid #E2E8F0; }\n"
        "  .brand-top img { height: 42px; width: auto; }\n"
        "  h1 { margin: 0 0 4px 0; font-size: 24px; }\n"
        "  .sub { color: #64748B; margin-bottom: 22px; font-size: 13.5px; }\n"
        "  .card { background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 12px; padding: 20px; margin-bottom: 16px; }\n"
        "  .row { display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; }\n"
        "  h3 { margin: 0 0 4px 0; font-size: 17px; }\n"
        "  .meta { color: #64748B; font-size: 13px; }\n"
        "  .score { background: #EFF6FF; color: #0B5ED7; font-weight: 800; font-size: 19px; padding: 6px 14px; border-radius: 10px; }\n"
        "  .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 16px; font-size: 13px; }\n"
        "  ul { margin: 6px 0 0 18px; padding: 0; }\n"
        "  .notes { background: #F8FAFC; border-left: 3px solid #0B66F0; padding: 8px 12px; font-size: 13px; }\n"
        "  footer { margin-top: 28px; color: #64748B; font-size: 12px; text-align: center; }\n"
        "  footer a { color: #0B66F0; font-weight: 600; text-decoration: none; }\n"
        "</style>\n</head>\n<body>\n  <div class=\"wrap\">\n"
        f"    <div class=\"brand-top\"><img src=\"data:image/png;base64,{LOGO_LIGHT_B64}\" alt=\"ResumeMatch\" />"
        f"<div style=\"font-size:12px;color:#64748B;\">Generated {generated_ts}</div></div>\n"
        f"    <h1>Candidate Shortlist Report</h1>\n"
        f"    <div class=\"sub\">Scope: {esc(scope_label)} · {len(sorted_cands)} candidates</div>\n"
        f"    {''.join(cards_html)}\n"
        f"    <footer>ResumeMatch · Advisory evaluation — human review required · Created by "
        f"<a href=\"{CREATOR_LINKEDIN}\" target=\"_blank\" rel=\"noopener noreferrer\">{CREATOR_NAME}</a></footer>\n"
        "  </div>\n</body>\n</html>\n"
    )
    return doc.encode("utf-8")


# -------------------- Reusable Candidate Details Component --------------------

def render_candidate_details(cand: dict, key_prefix: str):
    with st.expander("View breakdown, evidence, questions & outreach"):
        render_subscores(cand.get("subscores", {}), compact=False)

        contact_parts = [p for p in [cand.get("email"), cand.get("phone"), cand.get("location")] if p and p != "Not stated"]
        if contact_parts:
            st.caption("Contact: " + " · ".join(contact_parts))

        st.markdown("**Matching skills**")
        render_chips(cand.get("matching_skills", []), missing=False, limit=18)

        if cand.get("missing_priority_skills"):
            st.markdown("**Priority skills without clear resume evidence**")
            render_chips(cand.get("missing_priority_skills", []), missing=True, limit=12)

        col_a, col_b = st.columns(2)
        with col_a:
            st.markdown("**Relevant experience**")
            if cand.get("relevant_experience"):
                for item in cand["relevant_experience"]:
                    st.markdown(f"- {item}")
            else:
                st.caption("None highlighted.")
        with col_b:
            st.markdown("**Potential gaps / evidence not found**")
            if cand.get("potential_gaps"):
                for item in cand["potential_gaps"]:
                    st.markdown(f"- {item}")
            else:
                st.caption("No major gaps flagged.")

        st.markdown("**Requirement evidence matrix**")
        render_evidence_table(cand.get("evidence", []))

        st.markdown("**Suggested recruiter questions**")
        if cand.get("recruiter_questions"):
            for i, q in enumerate(cand["recruiter_questions"], start=1):
                st.markdown(f"{i}. {q}")
        else:
            st.caption("No follow-up questions generated.")

        st.divider()
        e1, e2, e3 = st.columns([1.4, 1.1, 1.1])
        with e1:
            email_kind = st.selectbox(
                "Outreach template",
                EMAIL_TYPES,
                key=f"{key_prefix}_etype_{cand['id']}",
                label_visibility="collapsed",
            )
        with e2:
            if st.button("Draft outreach email", key=f"{key_prefix}_ebtn_{cand['id']}", use_container_width=True):
                try:
                    draft = generate_outreach_email(
                        candidate=cand,
                        email_type=email_kind,
                        api_key=get_api_key(),
                        model=get_active_model(),
                        auto_fallback=st.session_state.auto_fallback,
                    )
                    st.session_state.generated_emails[cand["id"]] = draft
                except Exception as err:
                    st.error(f"Could not draft email: {err}")
        with e3:
            safe_slug = re.sub(r"[^a-zA-Z0-9]+", "_", cand["candidate_name"]).strip("_").lower() or "candidate"
            st.download_button(
                "Download interview guide",
                data=build_interview_guide_md(cand).encode("utf-8"),
                file_name=f"interview_guide_{safe_slug}.md",
                mime="text/markdown",
                key=f"{key_prefix}_guide_{cand['id']}",
                use_container_width=True,
            )

        if cand["id"] in st.session_state.generated_emails:
            st.text_area(
                "Generated email draft (copy & send)",
                value=st.session_state.generated_emails[cand["id"]],
                height=175,
                key=f"{key_prefix}_edraft_{cand['id']}",
            )

        has_full = len(str(cand.get("resume_text") or "").strip()) >= 40
        pool_note = "Full resume saved for re-screening" if has_full else "Profile summary available for re-screening"
        st.caption(
            f"Source file: {cand.get('filename', 'N/A')} · "
            f"Confidence: {cand.get('confidence', 'Medium')} · {pool_note}"
        )


# -------------------- Sidebar --------------------

def render_sidebar():
    with st.sidebar:
        logo_b64 = LOGO_DARK_B64 if st.session_state.theme == "Dark" else LOGO_LIGHT_B64
        render_html(
            f'<div class="sb-logo-box">'
            f'<a href="{CREATOR_LINKEDIN}" target="_blank" rel="noopener noreferrer" title="ResumeMatch by {CREATOR_NAME}">'
            f'<img src="data:image/png;base64,{logo_b64}" alt="ResumeMatch by {CREATOR_NAME}" />'
            f'</a>'
            f'</div>'
        )

        # Compact live counters
        open_jobs = sum(1 for j in st.session_state.jobs if j.get("status") == "Open")
        unique_pool = len(build_unique_talent_pool(st.session_state.candidates))
        shortlisted = sum(
            1 for c in st.session_state.candidates
            if c.get("status") in ("Shortlisted", "Interviewing", "Offer", "Hired")
        )
        render_html(
            f'<div class="sb-stats-card">'
            f'<div><div class="sb-stat-val">{open_jobs}</div><div class="sb-stat-lbl">Open</div></div>'
            f'<div><div class="sb-stat-val">{unique_pool}</div><div class="sb-stat-lbl">Talent</div></div>'
            f'<div><div class="sb-stat-val">{shortlisted}</div><div class="sb-stat-lbl">Active</div></div>'
            f'</div>'
        )

        render_html('<div class="sb-section-lbl">Workspace</div>')
        for page_name, icon, _ in NAV_ITEMS:
            is_active = st.session_state.page == page_name
            badge_suffix = ""
            if page_name == "Jobs" and len(st.session_state.jobs):
                badge_suffix = f"  ({len(st.session_state.jobs)})"
            elif page_name == "Candidates" and len(st.session_state.candidates):
                badge_suffix = f"  ({len(st.session_state.candidates)})"
            if st.button(
                f"{icon}  {page_name}{badge_suffix}",
                key=f"nav_{page_name}",
                type="primary" if is_active else "secondary",
                use_container_width=True,
            ):
                if not is_active:
                    st.session_state.page = page_name
                    st.rerun()

        st.write("")
        render_html('<div class="sb-section-lbl">Appearance</div>')
        # Single, unified appearance switcher for the entire app
        th1, th2 = st.columns(2)
        with th1:
            if st.button(
                "☀  Light",
                key="theme_btn_light",
                type="primary" if st.session_state.theme == "Light" else "secondary",
                use_container_width=True,
            ):
                if st.session_state.theme != "Light":
                    st.session_state.theme = "Light"
                    st.rerun()
        with th2:
            if st.button(
                "☾  Dark",
                key="theme_btn_dark",
                type="primary" if st.session_state.theme == "Dark" else "secondary",
                use_container_width=True,
            ):
                if st.session_state.theme != "Dark":
                    st.session_state.theme = "Dark"
                    st.rerun()

        st.write("")
        with st.expander("AI Engine & API", expanded=False):
            model_choice = st.selectbox(
                "Gemini model",
                DEFAULT_MODELS,
                index=DEFAULT_MODELS.index(st.session_state.selected_model)
                if st.session_state.selected_model in DEFAULT_MODELS
                else 0,
            )
            st.session_state.selected_model = model_choice
            if model_choice == "Custom model ID...":
                st.session_state.custom_model = st.text_input(
                    "Custom model ID",
                    value=st.session_state.custom_model,
                    placeholder="e.g. gemini-3.8-flash",
                )

            st.session_state.auto_fallback = st.checkbox(
                "Auto-fallback on 503/rate limit",
                value=st.session_state.auto_fallback,
                help="Automatically tries fallback Flash models if the selected model is temporarily busy.",
            )

            has_key = bool(get_api_key())
            badge_cls = "b-good" if has_key else "b-bad"
            badge_txt = "API key active" if has_key else "API key missing"
            render_html(f'<span class="badge {badge_cls}">{badge_txt}</span>')

            st.session_state.api_key_override = st.text_input(
                "Gemini API Key (session)",
                value=st.session_state.api_key_override,
                type="password",
                placeholder="Uses secrets.toml if empty",
            )

        with st.expander("Demo & Workspace Data", expanded=False):
            if st.button("Load sample workspace", key="sb_load_sample", use_container_width=True):
                sample = get_sample_workspace()
                existing_job_ids = {j["id"] for j in st.session_state.jobs}
                existing_cand_ids = {c["id"] for c in st.session_state.candidates}
                for j in sample["jobs"]:
                    if j["id"] not in existing_job_ids:
                        st.session_state.jobs.append(j)
                for c in sample["candidates"]:
                    if c["id"] not in existing_cand_ids:
                        st.session_state.candidates.append(c)
                save_workspace_to_disk()
                st.rerun()

            if not st.session_state.confirm_clear_workspace:
                if st.button("Clear all data", key="sb_clear_data", use_container_width=True):
                    st.session_state.confirm_clear_workspace = True
                    st.rerun()
            else:
                st.warning("Erase all jobs & candidates?")
                c1, c2 = st.columns(2)
                if c1.button("Confirm", key="sb_clear_ok", type="primary", use_container_width=True):
                    st.session_state.jobs = []
                    st.session_state.candidates = []
                    st.session_state.screening_results = []
                    st.session_state.screening_errors = []
                    st.session_state.generated_emails = {}
                    st.session_state.confirm_clear_workspace = False
                    save_workspace_to_disk()
                    st.rerun()
                if c2.button("Cancel", key="sb_clear_no", use_container_width=True):
                    st.session_state.confirm_clear_workspace = False
                    st.rerun()


# -------------------- Pages --------------------

def render_dashboard():
    render_page_header(
        "Dashboard",
        "Recruitment Overview",
        "Real-time visibility into open requisitions, candidate fit scores, and pipeline velocity.",
    )

    jobs = st.session_state.jobs
    candidates = st.session_state.candidates
    open_jobs = sum(1 for j in jobs if j.get("status") == "Open")
    active_shortlist = sum(1 for c in candidates if c.get("status") in ("Shortlisted", "Interviewing", "Offer", "Hired"))
    pending = sum(1 for c in candidates if c.get("status") in ("Needs review", "In review"))
    avg_score = round(sum(c.get("match_score", 0) for c in candidates) / len(candidates), 1) if candidates else 0.0

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        render_kpi("Open Roles", open_jobs, f"{len(jobs)} total requisitions", "#0B66F0")
    with k2:
        render_kpi("Screened Pool", len(candidates), f"Avg fit score: {avg_score}%", "#0284C7")
    with k3:
        render_kpi("Shortlist & Offer", active_shortlist, "Shortlisted, interviewing, offer, hired", "#10B981")
    with k4:
        render_kpi("Pending Review", pending, "Awaiting recruiter decision", "#F59E0B")

    st.write("")
    a1, a2, a3, a4 = st.columns(4)
    if a1.button("＋ Create Opening", type="primary", use_container_width=True):
        st.session_state.page = "Jobs"
        st.rerun()
    if a2.button("✦ Screen Resumes", use_container_width=True):
        st.session_state.page = "Screening"
        st.rerun()
    if a3.button("◎ Pipeline & Kanban", use_container_width=True):
        st.session_state.page = "Candidates"
        st.rerun()
    if a4.button("▤ Analytics & Export", use_container_width=True):
        st.session_state.page = "Reports"
        st.rerun()

    st.write("")
    left, right = st.columns([1.45, 1])

    with left:
        st.subheader("Top candidate matches")
        if candidates:
            top_cands = sorted(candidates, key=lambda x: x.get("match_score", 0), reverse=True)[:5]
            for cand in top_cands:
                with st.container(border=True):
                    c1, c2 = st.columns([4, 1.1])
                    with c1:
                        render_html(
                            f'<div class="cand-row-hdr">'
                            f'<div class="cand-avatar">{esc(get_initials(cand["candidate_name"]))}</div>'
                            f'<div>'
                            f'<div class="cand-name-line">{esc(cand["candidate_name"])} '
                            f'<span style="color:#F59E0B;font-size:0.85rem;margin-left:0.3rem;">{stars_html(cand.get("rating", 0))}</span></div>'
                            f'<div class="cand-meta-line">{esc(cand["job_title"])} · {esc(cand.get("current_role", "Not stated"))} · {esc(cand.get("years_experience", "Not stated"))}</div>'
                            f'</div>'
                            f'</div>'
                        )
                    with c2:
                        render_html(
                            f'<div style="text-align:right;">'
                            f'{score_badge_html(cand["match_score"])}'
                            f'<div style="margin-top:0.35rem;">{stage_badge_html(cand.get("status", "Needs review"))}</div>'
                            f'</div>'
                        )
        else:
            with st.container(border=True):
                st.markdown("**Your workspace is ready**")
                st.caption(
                    "Create a job opening and screen resumes, or load sample data from "
                    "Sidebar → Demo & Workspace Data to preview the platform."
                )
                b1, b2 = st.columns(2)
                if b1.button("Go to AI Screener", key="dash_go_screen", type="primary", use_container_width=True):
                    st.session_state.page = "Screening"
                    st.rerun()
                if b2.button("Load Demo Data", key="dash_load_demo", use_container_width=True):
                    sample = get_sample_workspace()
                    st.session_state.jobs = sample["jobs"]
                    st.session_state.candidates = sample["candidates"]
                    save_workspace_to_disk()
                    st.rerun()

    with right:
        st.subheader("Pipeline snapshot")
        with st.container(border=True):
            if candidates:
                stage_colors = {
                    "Needs review": "#94A3B8",
                    "In review": "#F59E0B",
                    "Shortlisted": "#10B981",
                    "Interviewing": "#0B66F0",
                    "Offer": "#0284C7",
                    "Hired": "#059669",
                    "Rejected": "#F43F5E",
                }
                funnel_items = []
                for stage in CANDIDATE_STAGES:
                    cnt = sum(1 for c in candidates if c.get("status") == stage)
                    if cnt > 0 or stage in ("Needs review", "Shortlisted", "Interviewing"):
                        funnel_items.append((stage, cnt, f"{cnt}"))
                render_bar_list(funnel_items, stage_colors)
            else:
                st.caption("Pipeline stage distribution appears once candidates are screened.")

        st.subheader("Active requisitions")
        if jobs:
            for job in jobs[-4:][::-1]:
                j_cands = get_job_candidates(job["id"])
                j_short = sum(1 for c in j_cands if c.get("status") in ("Shortlisted", "Interviewing", "Offer", "Hired"))
                with st.container(border=True):
                    j1, j2 = st.columns([3.2, 1])
                    with j1:
                        st.markdown(f"**{job['title']}**")
                        st.caption(f"{job['department']} · {job['location']} ({job['work_mode']})")
                        st.caption(f"{len(j_cands)} screened · {j_short} shortlisted · Target: {job['headcount']}")
                    with j2:
                        render_html(f'<div style="text-align:right;">{stage_badge_html(job["status"])}</div>')
        else:
            with st.container(border=True):
                st.caption("No roles created yet.")


def render_jobs():
    render_page_header(
        "Jobs",
        "Jobs & Requisitions",
        "Manage hiring openings, priority skills, headcount targets, and AI-assisted job descriptions.",
    )

    with st.expander("＋ Create new job opening", expanded=not bool(st.session_state.jobs)):
        with st.container(border=True):
            st.markdown("**AI Job Description Builder (optional)**")
            ai_c1, ai_c2 = st.columns([2.5, 1])
            with ai_c1:
                rough_jd = st.text_input(
                    "Rough role notes",
                    placeholder="e.g. Hiring Placement Ops Manager in Gurugram, 4+ yrs, campus drives, Excel/CRM, team of 3",
                    label_visibility="collapsed",
                )
            with ai_c2:
                if st.button("✦ Draft JD with AI", use_container_width=True):
                    api_key = get_api_key()
                    if not api_key:
                        st.error("Add your Gemini API key in Sidebar → AI Engine & API first.")
                    elif not rough_jd.strip():
                        st.warning("Enter brief role notes first.")
                    else:
                        with st.spinner("Drafting structured job description..."):
                            try:
                                st.session_state.ai_draft_jd = generate_polished_jd(
                                    role_title="",
                                    rough_notes=rough_jd,
                                    api_key=api_key,
                                    model=get_active_model(),
                                    auto_fallback=st.session_state.auto_fallback,
                                )
                                st.success("Draft ready below.")
                            except Exception as err:
                                st.error(f"Could not generate draft: {err}")

        with st.form("create_job_form", clear_on_submit=True):
            c1, c2, c3 = st.columns(3)
            with c1:
                title = st.text_input("Job title *", placeholder="e.g. Manager - Recruitment Operations")
                location = st.text_input("Location", placeholder="e.g. Gurugram, India")
            with c2:
                department = st.text_input("Department", placeholder="e.g. Recruitment Success")
                work_mode = st.selectbox("Work mode", WORK_MODES)
            with c3:
                job_type = st.selectbox("Employment type", EMPLOYMENT_TYPES)
                headcount = st.number_input("Target hires", min_value=1, max_value=100, value=1)

            m1, m2 = st.columns(2)
            with m1:
                exp_band = st.text_input("Experience band", placeholder="e.g. 3–6 years")
            with m2:
                hiring_mgr = st.text_input("Hiring manager", placeholder="e.g. VP Operations")

            must_haves = st.text_input(
                "Priority / must-have skills (comma-separated)",
                placeholder="e.g. Stakeholder management, Campus placements, Google Sheets, CRM",
            )
            description = st.text_area(
                "Job description *",
                value=st.session_state.ai_draft_jd,
                height=190,
                placeholder="Paste role responsibilities, qualifications, and performance expectations...",
            )
            submitted = st.form_submit_button("Create job opening", type="primary", use_container_width=True)

            if submitted:
                if not title.strip() or not description.strip():
                    st.error("Job title and job description are required.")
                else:
                    new_job = normalize_job({
                        "id": f"JOB-{len(st.session_state.jobs) + 1:03d}-{uuid.uuid4().hex[:3].upper()}",
                        "title": title.strip(),
                        "department": department.strip() or "General",
                        "location": location.strip() or "Not specified",
                        "work_mode": work_mode,
                        "type": job_type,
                        "experience_band": exp_band.strip() or "Not specified",
                        "hiring_manager": hiring_mgr.strip() or "Not assigned",
                        "headcount": int(headcount),
                        "must_have_skills": must_haves.strip(),
                        "description": description.strip(),
                        "status": "Open",
                        "created_on": datetime.now().strftime("%d %b %Y"),
                    })
                    st.session_state.jobs.append(new_job)
                    st.session_state.ai_draft_jd = ""
                    save_workspace_to_disk()
                    st.success(f"Created opening: {new_job['title']}")
                    st.rerun()

    st.write("")
    s1, s2 = st.columns([2.5, 1])
    with s1:
        job_search = st.text_input("Search jobs", placeholder="Filter by title, department, or location...").strip().lower()
    with s2:
        status_filter = st.selectbox("Status filter", ["All"] + JOB_STATUSES)

    visible = [
        j for j in st.session_state.jobs
        if (status_filter == "All" or j["status"] == status_filter)
        and (
            not job_search
            or job_search in f"{j['title']} {j['department']} {j['location']} {j['must_have_skills']}".lower()
        )
    ]

    st.caption(f"Showing {len(visible)} of {len(st.session_state.jobs)} job openings")

    if not visible:
        st.info("No job openings match this filter.")
        return

    for job in visible:
        jid = job["id"]
        j_cands = get_job_candidates(jid)
        hired_cnt = sum(1 for c in j_cands if c.get("status") == "Hired")
        avg_j = round(sum(c["match_score"] for c in j_cands) / len(j_cands), 1) if j_cands else 0.0

        with st.container(border=True):
            if st.session_state.editing_job_id == jid:
                with st.form(f"edit_form_{jid}"):
                    st.markdown(f"**Edit requisition · {jid}**")
                    e1, e2, e3 = st.columns(3)
                    with e1:
                        et = st.text_input("Job title *", value=job["title"])
                        el = st.text_input("Location", value=job["location"])
                    with e2:
                        ed = st.text_input("Department", value=job["department"])
                        ew = st.selectbox("Work mode", WORK_MODES, index=WORK_MODES.index(job["work_mode"]))
                    with e3:
                        ey = st.selectbox("Employment type", EMPLOYMENT_TYPES, index=EMPLOYMENT_TYPES.index(job["type"]))
                        eh = st.number_input("Target hires", min_value=1, max_value=100, value=job["headcount"])
                    em1, em2 = st.columns(2)
                    with em1:
                        ex = st.text_input("Experience band", value=job["experience_band"])
                    with em2:
                        ehm = st.text_input("Hiring manager", value=job["hiring_manager"])
                    emust = st.text_input("Priority skills", value=job["must_have_skills"])
                    edesc = st.text_area("Job description *", value=job["description"], height=160)

                    b1, b2 = st.columns(2)
                    save_btn = b1.form_submit_button("Save changes", type="primary", use_container_width=True)
                    cancel_btn = b2.form_submit_button("Cancel", use_container_width=True)

                    if save_btn:
                        if not et.strip() or not edesc.strip():
                            st.error("Job title and description are required.")
                        else:
                            job.update({
                                "title": et.strip(),
                                "department": ed.strip() or "General",
                                "location": el.strip() or "Not specified",
                                "work_mode": ew,
                                "type": ey,
                                "headcount": int(eh),
                                "experience_band": ex.strip() or "Not specified",
                                "hiring_manager": ehm.strip() or "Not assigned",
                                "must_have_skills": emust.strip(),
                                "description": edesc.strip(),
                            })
                            for c in st.session_state.candidates:
                                if c.get("job_id") == jid:
                                    c["job_title"] = job["title"]
                            st.session_state.editing_job_id = None
                            save_workspace_to_disk()
                            st.rerun()
                    if cancel_btn:
                        st.session_state.editing_job_id = None
                        st.rerun()
            else:
                top1, top2 = st.columns([3.8, 1.2])
                with top1:
                    st.markdown(f"### {job['title']}")
                    st.caption(
                        f"{jid} · {job['department']} · {job['location']} ({job['work_mode']}) · "
                        f"{job['type']} · Exp: {job['experience_band']} · HM: {job['hiring_manager']}"
                    )
                    st.caption(
                        f"{len(j_cands)} screened · Avg fit {avg_j}% · Hired {hired_cnt}/{job['headcount']} · "
                        f"Created {job['created_on']}"
                    )
                    if job.get("must_have_skills"):
                        render_chips([s.strip() for s in job["must_have_skills"].split(",") if s.strip()], limit=10)
                with top2:
                    new_stat = st.selectbox(
                        "Status",
                        JOB_STATUSES,
                        index=JOB_STATUSES.index(job["status"]),
                        key=f"job_stat_{jid}",
                    )
                    if new_stat != job["status"]:
                        job["status"] = new_stat
                        save_workspace_to_disk()
                        st.rerun()

                with st.expander("View job description"):
                    st.write(job["description"])

                b1, b2, b3, b4, _ = st.columns([1.4, 0.9, 1.0, 0.9, 2.0])
                if b1.button("✦ Screen resumes", key=f"j_scr_{jid}", type="primary", use_container_width=True):
                    st.session_state.last_screened_job_id = jid
                    st.session_state.page = "Screening"
                    st.rerun()
                if b2.button("Edit", key=f"j_edt_{jid}", use_container_width=True):
                    st.session_state.editing_job_id = jid
                    st.rerun()
                if b3.button("Duplicate", key=f"j_dup_{jid}", use_container_width=True):
                    clone = dict(job)
                    clone["id"] = f"JOB-{len(st.session_state.jobs) + 1:03d}-{uuid.uuid4().hex[:3].upper()}"
                    clone["title"] = f"{job['title']} (Copy)"
                    clone["created_on"] = datetime.now().strftime("%d %b %Y")
                    st.session_state.jobs.append(normalize_job(clone))
                    save_workspace_to_disk()
                    st.rerun()
                if b4.button("Delete", key=f"j_del_{jid}", use_container_width=True):
                    st.session_state.jobs = [x for x in st.session_state.jobs if x["id"] != jid]
                    if st.session_state.editing_job_id == jid:
                        st.session_state.editing_job_id = None
                    save_workspace_to_disk()
                    st.rerun()


def render_screening():
    render_page_header(
        "Screening",
        "AI Resume Screener",
        "Evaluate uploaded resumes, pasted profiles, or re-screen your existing talent pool against any role.",
    )

    jobs = st.session_state.jobs
    selected_job = None
    job_description = ""
    must_have_skills = ""
    custom_role_label = ""

    if jobs:
        job_ids = [j["id"] for j in jobs]
        default_idx = (
            job_ids.index(st.session_state.last_screened_job_id)
            if st.session_state.last_screened_job_id in job_ids
            else 0
        )
        chosen_jid = st.selectbox(
            "Target job opening",
            job_ids,
            index=default_idx,
            format_func=lambda jid: f"{get_job_by_id(jid)['title']} ({get_job_by_id(jid)['department']} · {get_job_by_id(jid)['status']})",
        )
        selected_job = get_job_by_id(chosen_jid)
        job_description = selected_job["description"]
        must_have_skills = selected_job.get("must_have_skills", "")

        with st.expander("Preview selected job description"):
            st.write(job_description)
            if must_have_skills:
                st.caption(f"Priority skills: {must_have_skills}")
    else:
        st.info("No saved jobs yet. Paste a custom job description below or create a role in Jobs.")

    use_custom = st.checkbox("Use a custom / edited job description for this run", value=not bool(jobs))
    if use_custom:
        custom_role_label = st.text_input(
            "Custom role label (optional)",
            placeholder="e.g. Regional Placement Lead",
        ).strip()
        job_description = st.text_area(
            "Job description *",
            value=job_description,
            height=170,
            placeholder="Paste role responsibilities and candidate qualifications...",
        )
        must_have_skills = st.text_input(
            "Priority / must-have skills (optional)",
            value=must_have_skills,
            placeholder="Comma-separated core skills",
        )

    if selected_job and not use_custom:
        target_job_id = selected_job["id"]
        target_job_title = selected_job["title"]
    else:
        jd_hash = hashlib.sha1((custom_role_label + job_description).encode("utf-8")).hexdigest()[:6].upper()
        target_job_id = f"CUSTOM-{jd_hash}"
        target_job_title = custom_role_label or "Custom job description"

    with st.expander("Customize scoring weights (Skills / Experience / Role Alignment)", expanded=False):
        w1, w2, w3 = st.columns(3)
        w_skills = w1.slider("Skills Fit weight", 0, 100, 40, step=5)
        w_exp = w2.slider("Experience Fit weight", 0, 100, 35, step=5)
        w_role = w3.slider("Role Alignment weight", 0, 100, 25, step=5)
        total_w = w_skills + w_exp + w_role
        if total_w == 0:
            st.warning("All weights are 0 — default 40/35/25 weighting will be applied.")
        else:
            st.caption(
                f"Normalized weights: Skills {w_skills/total_w*100:.0f}% · "
                f"Experience {w_exp/total_w*100:.0f}% · Role {w_role/total_w*100:.0f}%"
            )

    unique_pool = build_unique_talent_pool(st.session_state.candidates)
    in_tab_files, in_tab_paste, in_tab_pool = st.tabs([
        "Upload Resumes (PDF / DOCX / TXT)",
        "Paste Resume Text",
        f"Previous Candidates Pool ({len(unique_pool)})",
    ])

    with in_tab_files:
        uploads = st.file_uploader(
            "Drop candidate resumes here",
            type=["pdf", "docx", "txt"],
            accept_multiple_files=True,
            help="Supports text-based PDF, DOCX, and TXT files.",
        )

    with in_tab_paste:
        p1, p2 = st.columns([1, 2])
        pasted_label = p1.text_input("Candidate label", placeholder="e.g. Priya Sharma")
        pasted_text = st.text_area(
            "Paste resume or LinkedIn profile text",
            height=150,
            placeholder="Paste candidate profile text here to evaluate without uploading a file...",
        )

    selected_pool_entries = []
    with in_tab_pool:
        if not unique_pool:
            st.info("Screen candidates on any role first — they will appear here so you can re-screen them against other roles in one click.")
        else:
            pf1, pf2 = st.columns(2)
            with pf1:
                include_all_prev = st.checkbox(
                    "Screen ALL eligible previous candidates",
                    value=False,
                    help="Queues every unique candidate in your workspace pool (respecting the filters below).",
                )
            with pf2:
                is_saved_job = bool(selected_job and not use_custom)
                skip_already_screened = st.checkbox(
                    "Exclude candidates already screened for this target job",
                    value=is_saved_job,
                    disabled=not is_saved_job,
                    help="Avoids re-running candidates who already have a scorecard for the selected job.",
                )

            pf3, pf4 = st.columns(2)
            with pf3:
                prior_roles = sorted({r for e in unique_pool for r in e["roles"]})
                pool_role_filter = st.selectbox("Filter pool by previous role", ["All previous roles"] + prior_roles)
            with pf4:
                pool_stage_filter = st.selectbox("Filter pool by stage", ["All stages"] + CANDIDATE_STAGES)

            eligible_pool = []
            for entry in unique_pool:
                if skip_already_screened and is_saved_job and target_job_id in entry["job_ids"]:
                    continue
                if pool_role_filter != "All previous roles" and pool_role_filter not in entry["roles"]:
                    continue
                if pool_stage_filter != "All stages" and pool_stage_filter not in entry["stages"]:
                    continue
                eligible_pool.append(entry)

            if not eligible_pool:
                st.caption("No candidates match the pool filters above (or all have already been screened for this target job).")
            elif include_all_prev:
                selected_pool_entries = eligible_pool
                st.success(f"{len(selected_pool_entries)} previous candidate(s) queued for screening against **{target_job_title}**.")
            else:
                pool_map = {e["pool_key"]: e for e in eligible_pool}
                chosen_keys = st.multiselect(
                    "Or select specific previous candidates to re-screen for this role",
                    options=[e["pool_key"] for e in eligible_pool],
                    format_func=lambda k: (
                        f"{pool_map[k]['candidate']['candidate_name']} · "
                        f"{pool_map[k]['candidate'].get('current_role', 'Not stated')} "
                        f"(Prior: {', '.join(pool_map[k]['roles'][:2])})"
                        f"{' [Full CV]' if len(str(pool_map[k]['candidate'].get('resume_text') or '')) >= 40 else ' [Profile Summary]'}"
                    ),
                )
                selected_pool_entries = [pool_map[k] for k in chosen_keys]

    # Live queue preview bar
    n_files = len(uploads or [])
    n_paste = 1 if pasted_text.strip() else 0
    n_pool = len(selected_pool_entries)
    total_queued = n_files + n_paste + n_pool
    if total_queued > 0:
        parts = []
        if n_files:
            parts.append(f"{n_files} uploaded file(s)")
        if n_paste:
            parts.append("1 pasted profile")
        if n_pool:
            parts.append(f"{n_pool} previous candidate(s) from pool")
        render_html(
            f'<div class="queue-banner">'
            f'<strong>Ready to screen ({total_queued}):</strong> {esc(" + ".join(parts))} → <strong>{esc(target_job_title)}</strong>'
            f'</div>'
        )

    active_model = get_active_model()
    btn_label = f"✦ Run AI Screening ({total_queued})" if total_queued > 0 else "✦ Run AI Screening"
    run_btn = st.button(btn_label, type="primary", use_container_width=True)

    if run_btn:
        api_key = get_api_key()
        if not api_key:
            st.error("Gemini API key missing. Add `GEMINI_API_KEY` to secrets.toml or enter it in Sidebar → AI Engine & API.")
        elif not job_description.strip():
            st.error("Please select a job or enter a job description.")
        elif total_queued == 0:
            st.error("Upload resumes, paste text, or select previous candidates from the Previous Candidates Pool tab.")
        else:
            queue = []
            seen_names = set()
            extraction_errors = []

            for up in uploads or []:
                try:
                    txt = clean_text(extract_text(up))
                    if len(txt) < 30:
                        extraction_errors.append(f"{up.name}: Insufficient readable text (may be a scanned image PDF).")
                    else:
                        key_name = up.name.strip().lower()
                        if key_name not in seen_names:
                            seen_names.add(key_name)
                            queue.append({"name": up.name, "text": txt, "source_cand": None})
                except Exception as err:
                    extraction_errors.append(f"{up.name}: Could not read file ({err})")

            if n_paste:
                cleaned_paste = clean_text(pasted_text)
                if len(cleaned_paste) < 30:
                    extraction_errors.append("Pasted resume text is too short to evaluate.")
                else:
                    label = (pasted_label.strip() or f"Pasted_Profile_{datetime.now().strftime('%H%M%S')}") + ".txt"
                    key_name = label.strip().lower()
                    if key_name not in seen_names:
                        seen_names.add(key_name)
                        queue.append({"name": label, "text": cleaned_paste, "source_cand": None})

            for entry in selected_pool_entries:
                src_cand = entry["candidate"]
                fname = src_cand.get("filename") or f"{src_cand.get('candidate_name', 'Candidate')}.txt"
                key_name = fname.strip().lower()
                if key_name in seen_names:
                    continue
                reusable_text, _ = get_reusable_resume_text(src_cand)
                if len(clean_text(reusable_text)) < 30:
                    extraction_errors.append(f"{src_cand.get('candidate_name', fname)}: Not enough saved profile text to re-screen.")
                else:
                    seen_names.add(key_name)
                    queue.append({"name": fname, "text": reusable_text, "source_cand": src_cand})

            results = []
            analysis_errors = []
            prog = st.progress(0.0)
            status_slot = st.empty()

            for idx, item in enumerate(queue):
                status_slot.info(f"Evaluating **{item['name']}** ({idx + 1} of {len(queue)})...")
                try:
                    record = assess_resume(
                        job_description=job_description,
                        resume_text=item["text"],
                        filename=item["name"],
                        api_key=api_key,
                        model=active_model,
                        must_have_skills=must_have_skills,
                        weights=(w_skills, w_exp, w_role),
                        auto_fallback=st.session_state.auto_fallback,
                    )
                    if item["source_cand"]:
                        for field in ("email", "phone", "location"):
                            if not record.get(field) or record.get(field) == "Not stated":
                                if item["source_cand"].get(field):
                                    record[field] = item["source_cand"][field]
                    upsert_candidate(record, target_job_id, target_job_title)
                    persisted = next(
                        (
                            c for c in st.session_state.candidates
                            if c["filename"] == record["filename"] and c["job_id"] == target_job_id
                        ),
                        record,
                    )
                    results.append(persisted)
                    time.sleep(0.25)
                except Exception as err:
                    analysis_errors.append(f"{item['name']}: {err}")
                prog.progress((idx + 1) / max(len(queue), 1))

            status_slot.empty()
            prog.empty()
            st.session_state.screening_results = results
            st.session_state.screening_errors = extraction_errors + analysis_errors
            st.session_state.last_screened_job_title = target_job_title
            st.session_state.last_screened_job_id = selected_job["id"] if (selected_job and not use_custom) else ""
            st.rerun()

    for err in st.session_state.screening_errors:
        st.warning(err)

    if st.session_state.screening_results:
        st.divider()
        st.subheader(f"Latest screening batch · {st.session_state.last_screened_job_title}")
        ranked = sorted(st.session_state.screening_results, key=lambda x: x.get("match_score", 0), reverse=True)
        for rank, res in enumerate(ranked, start=1):
            with st.container(border=True):
                c1, c2 = st.columns([4, 1.1])
                with c1:
                    render_html(
                        f'<div class="cand-row-hdr">'
                        f'<div class="cand-avatar">{esc(get_initials(res["candidate_name"]))}</div>'
                        f'<div>'
                        f'<div class="cand-name-line">#{rank} · {esc(res["candidate_name"])}</div>'
                        f'<div class="cand-meta-line">{esc(res.get("current_role", "Not stated"))} · Exp: {esc(res.get("years_experience", "Not stated"))} · {esc(res.get("filename", ""))}</div>'
                        f'</div>'
                        f'</div>'
                    )
                with c2:
                    render_html(f'<div style="text-align:right;">{score_badge_html(res["match_score"])}</div>')
                st.progress(max(0.0, min(1.0, res["match_score"] / 100.0)))
                st.write(res["overall_assessment"])
                render_candidate_details(res, key_prefix="scr")


def render_candidates():
    render_page_header(
        "Candidates",
        "Candidate Pipeline",
        "Filter applicants, manage stages via list or Kanban, draft outreach emails, and compare finalists.",
    )

    candidates = st.session_state.candidates
    if not candidates:
        st.info("No candidates in your workspace yet. Screen resumes or load demo data from the sidebar.")
        return

    tab_list, tab_kanban, tab_compare = st.tabs(["Pipeline List", "Kanban Board", "Side-by-Side Compare"])

    # ---- Tab 1: Filterable List ----
    with tab_list:
        f1, f2, f3, f4 = st.columns([2, 1.2, 1.1, 1.1])
        with f1:
            q = st.text_input("Search candidates", placeholder="Name, email, skill, role, or notes...").strip().lower()
        with f2:
            job_titles = sorted({c.get("job_title", "Unassigned") for c in candidates})
            job_f = st.selectbox("Job", ["All jobs"] + job_titles)
        with f3:
            stage_f = st.selectbox("Stage", ["All stages"] + CANDIDATE_STAGES)
        with f4:
            sort_f = st.selectbox("Sort", ["Highest match", "Highest rating", "Lowest match", "Name (A–Z)", "Newest first"])

        min_score = st.slider("Minimum match score (%)", 0, 100, 0, step=5)

        filtered = []
        for c in candidates:
            blob = " ".join([
                c.get("candidate_name", ""),
                c.get("email", ""),
                c.get("filename", ""),
                c.get("job_title", ""),
                c.get("current_role", ""),
                c.get("notes", ""),
                " ".join(c.get("matching_skills", [])),
            ]).lower()
            if q and q not in blob:
                continue
            if job_f != "All jobs" and c.get("job_title") != job_f:
                continue
            if stage_f != "All stages" and c.get("status") != stage_f:
                continue
            if c.get("match_score", 0) < min_score:
                continue
            filtered.append(c)

        if sort_f == "Highest match":
            filtered.sort(key=lambda x: x.get("match_score", 0), reverse=True)
        elif sort_f == "Highest rating":
            filtered.sort(key=lambda x: (x.get("rating", 0), x.get("match_score", 0)), reverse=True)
        elif sort_f == "Lowest match":
            filtered.sort(key=lambda x: x.get("match_score", 0))
        elif sort_f == "Name (A–Z)":
            filtered.sort(key=lambda x: x.get("candidate_name", "").lower())
        else:
            filtered.reverse()

        st.caption(f"Showing {len(filtered)} of {len(candidates)} candidates")
        if not filtered:
            st.warning("No candidates match these filters.")
        else:
            for cand in filtered:
                cid = cand["id"]
                with st.container(border=True):
                    t1, t2 = st.columns([4, 1.2])
                    with t1:
                        render_html(
                            f'<div class="cand-row-hdr">'
                            f'<div class="cand-avatar">{esc(get_initials(cand["candidate_name"]))}</div>'
                            f'<div>'
                            f'<div class="cand-name-line">{esc(cand["candidate_name"])} '
                            f'<span style="color:#F59E0B;font-size:0.88rem;margin-left:0.35rem;">{stars_html(cand.get("rating", 0))}</span></div>'
                            f'<div class="cand-meta-line">{esc(cand["job_title"])} · {esc(cand.get("current_role", "Not stated"))} · {esc(cand.get("years_experience", "Not stated"))} · Added {esc(cand.get("added_on", ""))}</div>'
                            f'</div>'
                            f'</div>'
                        )
                    with t2:
                        render_html(
                            f'<div style="text-align:right;">'
                            f'{score_badge_html(cand["match_score"])}'
                            f'<div style="margin-top:0.35rem;">{stage_badge_html(cand["status"])}</div>'
                            f'</div>'
                        )

                    st.write("")
                    st.write(cand["overall_assessment"])

                    c_stage, c_rate, c_short, c_int, c_rej, c_del = st.columns([1.4, 1.0, 0.95, 0.95, 0.85, 0.55])
                    with c_stage:
                        new_st = st.selectbox(
                            "Stage",
                            CANDIDATE_STAGES,
                            index=CANDIDATE_STAGES.index(cand["status"]),
                            key=f"cand_stage_{cid}",
                            label_visibility="collapsed",
                        )
                        if new_st != cand["status"]:
                            cand["status"] = new_st
                            save_workspace_to_disk()
                            st.rerun()
                    with c_rate:
                        rating_opts = [0, 1, 2, 3, 4, 5]
                        new_rate = st.selectbox(
                            "Rating",
                            rating_opts,
                            index=rating_opts.index(cand.get("rating", 0)),
                            format_func=lambda r: "Unrated" if r == 0 else f"{r}★ Rating",
                            key=f"cand_rate_{cid}",
                            label_visibility="collapsed",
                        )
                        if new_rate != cand.get("rating", 0):
                            cand["rating"] = new_rate
                            save_workspace_to_disk()
                            st.rerun()
                    with c_short:
                        if st.button("Shortlist", key=f"qs_sh_{cid}", use_container_width=True):
                            cand["status"] = "Shortlisted"
                            save_workspace_to_disk()
                            st.rerun()
                    with c_int:
                        if st.button("Interview", key=f"qs_in_{cid}", use_container_width=True):
                            cand["status"] = "Interviewing"
                            save_workspace_to_disk()
                            st.rerun()
                    with c_rej:
                        if st.button("Reject", key=f"qs_rj_{cid}", use_container_width=True):
                            cand["status"] = "Rejected"
                            save_workspace_to_disk()
                            st.rerun()
                    with c_del:
                        if st.button("✕", key=f"qs_dl_{cid}", help="Remove candidate", use_container_width=True):
                            st.session_state.candidates = [x for x in st.session_state.candidates if x["id"] != cid]
                            st.session_state.screening_results = [x for x in st.session_state.screening_results if x["id"] != cid]
                            save_workspace_to_disk()
                            st.rerun()

                    notes_val = st.text_area(
                        "Recruiter notes & interview feedback",
                        value=cand.get("notes", ""),
                        key=f"cand_notes_{cid}",
                        placeholder="Record call impressions, CTC expectations, notice period, or next steps...",
                        height=76,
                    )
                    if notes_val != cand.get("notes", ""):
                        cand["notes"] = notes_val
                        save_workspace_to_disk()

                    render_candidate_details(cand, key_prefix="pl")

    # ---- Tab 2: Kanban Board ----
    with tab_kanban:
        kb_jobs = ["All jobs"] + sorted({c.get("job_title", "Unassigned") for c in candidates})
        kb_job = st.selectbox("Filter Kanban by role", kb_jobs, key="kanban_job_filter")
        kb_pool = [c for c in candidates if kb_job == "All jobs" or c.get("job_title") == kb_job]

        cols = st.columns(len(ACTIVE_KANBAN_STAGES))
        for col_idx, stage in enumerate(ACTIVE_KANBAN_STAGES):
            stage_cands = sorted(
                [c for c in kb_pool if c.get("status") == stage],
                key=lambda x: x.get("match_score", 0),
                reverse=True,
            )
            with cols[col_idx]:
                render_html(
                    f'<div class="kanban-col-hdr"><span>{esc(stage)}</span>'
                    f'<span class="kanban-count">{len(stage_cands)}</span></div>'
                )
                if not stage_cands:
                    st.caption("Empty")
                for c in stage_cands:
                    cid = c["id"]
                    with st.container(border=True):
                        st.markdown(f"**{c['candidate_name']}**")
                        st.caption(f"{c['job_title']}")
                        render_html(score_badge_html(c["match_score"]))
                        st.write("")
                        k_b1, k_b2 = st.columns(2)
                        next_stage = ACTIVE_KANBAN_STAGES[col_idx + 1] if col_idx + 1 < len(ACTIVE_KANBAN_STAGES) else "Hired"
                        if k_b1.button("→", key=f"kb_adv_{cid}", help=f"Move to {next_stage}", use_container_width=True):
                            c["status"] = next_stage
                            save_workspace_to_disk()
                            st.rerun()
                        if k_b2.button("✕", key=f"kb_rej_{cid}", help="Reject candidate", use_container_width=True):
                            c["status"] = "Rejected"
                            save_workspace_to_disk()
                            st.rerun()

        hired_list = [c for c in kb_pool if c.get("status") == "Hired"]
        rej_list = [c for c in kb_pool if c.get("status") == "Rejected"]
        st.caption(f"Closed stages — Hired: {len(hired_list)} · Rejected: {len(rej_list)}")

    # ---- Tab 3: Compare Finalists ----
    with tab_compare:
        if len(candidates) < 2:
            st.info("Add at least two candidates to compare finalists side by side.")
        else:
            id_map = {c["id"]: c for c in candidates}
            ordered_ids = [c["id"] for c in sorted(candidates, key=lambda x: x["match_score"], reverse=True)]
            chosen = st.multiselect(
                "Select 2 or 3 candidates to compare",
                ordered_ids,
                default=ordered_ids[: min(3, len(ordered_ids))],
                max_selections=3,
                format_func=lambda cid: (
                    f"{id_map[cid]['candidate_name']} — {id_map[cid]['match_score']:.0f}% "
                    f"({id_map[cid]['job_title']} · {id_map[cid]['filename']})"
                ),
            )
            if len(chosen) < 2:
                st.caption("Select at least two candidates above.")
            else:
                selected_list = [id_map[cid] for cid in chosen]
                with st.container(border=True):
                    st.markdown("**Head-to-Head Scorecard**")
                    render_comparison_matrix(selected_list)

                st.write("")
                cols = st.columns(len(selected_list))
                for col, c in zip(cols, selected_list):
                    with col:
                        with st.container(border=True):
                            render_html(
                                f'<div class="cand-row-hdr">'
                                f'<div class="cand-avatar">{esc(get_initials(c["candidate_name"]))}</div>'
                                f'<div>'
                                f'<div class="cand-name-line">{esc(c["candidate_name"])}</div>'
                                f'<div class="cand-meta-line">{esc(c["job_title"])}</div>'
                                f'</div>'
                                f'</div>'
                            )
                            st.caption(f"{c['current_role']} · {c['years_experience']} · {c['filename']}")
                            render_html(
                                f'<div style="display:flex;align-items:center;gap:0.5rem;flex-wrap:wrap;margin:0.35rem 0;">'
                                f'{score_badge_html(c["match_score"])}'
                                f'{stage_badge_html(c["status"])}'
                                f'</div>'
                            )
                            st.caption(f"Recruiter rating: {stars_html(c.get('rating', 0))}")
                            render_subscores(c.get("subscores", {}), compact=True)
                            st.markdown("**Summary**")
                            st.write(c["overall_assessment"])
                            st.markdown("**Matching skills**")
                            render_chips(c.get("matching_skills", []), limit=10)
                            st.markdown("**Potential gaps**")
                            if c.get("potential_gaps"):
                                for g in c["potential_gaps"][:4]:
                                    st.markdown(f"- {g}")
                            else:
                                st.caption("None flagged")
                            st.markdown("**Top interview questions**")
                            for q in c.get("recruiter_questions", [])[:3]:
                                st.markdown(f"- {q}")


def render_reports():
    render_page_header(
        "Reports",
        "Analytics & Exports",
        "Track recruitment conversion metrics, export hiring-manager shortlists, and manage workspace backups.",
    )

    jobs = st.session_state.jobs
    candidates = st.session_state.candidates
    shortlisted = sum(1 for c in candidates if c.get("status") in ("Shortlisted", "Interviewing", "Offer", "Hired"))
    hired = sum(1 for c in candidates if c.get("status") == "Hired")
    conv_rate = round((shortlisted / len(candidates)) * 100, 1) if candidates else 0.0
    avg_match = round(sum(c["match_score"] for c in candidates) / len(candidates), 1) if candidates else 0.0

    r1, r2, r3, r4 = st.columns(4)
    with r1:
        render_kpi("Total Roles", len(jobs), f"{sum(1 for j in jobs if j['status'] == 'Open')} open", "#0B66F0")
    with r2:
        render_kpi("Candidates", len(candidates), f"{hired} hired · {shortlisted} advanced", "#0284C7")
    with r3:
        render_kpi("Shortlist Rate", f"{conv_rate}%", "Shortlisted through hired", "#10B981")
    with r4:
        render_kpi("Avg Fit Score", f"{avg_match}%", "Advisory screening average", "#F59E0B")

    st.write("")
    c_left, c_right = st.columns(2)
    with c_left:
        st.subheader("Stage breakdown")
        with st.container(border=True):
            if candidates:
                stage_colors = {
                    "Needs review": "#94A3B8",
                    "In review": "#F59E0B",
                    "Shortlisted": "#10B981",
                    "Interviewing": "#0B66F0",
                    "Offer": "#0284C7",
                    "Hired": "#059669",
                    "Rejected": "#F43F5E",
                }
                items = []
                for stage in CANDIDATE_STAGES:
                    cnt = sum(1 for c in candidates if c.get("status") == stage)
                    pct = (cnt / len(candidates)) * 100
                    items.append((stage, cnt, f"{cnt} ({pct:.0f}%)"))
                render_bar_list(items, stage_colors)
            else:
                st.caption("Stage analytics will appear once resumes are screened.")

    with c_right:
        st.subheader("Match score distribution")
        with st.container(border=True):
            if candidates:
                strong = sum(1 for c in candidates if c["match_score"] >= 75)
                mod = sum(1 for c in candidates if 50 <= c["match_score"] < 75)
                low = sum(1 for c in candidates if c["match_score"] < 50)
                total = len(candidates)
                dist_items = [
                    ("Strong fit (75–100%)", strong, f"{strong} ({strong/total*100:.0f}%)"),
                    ("Moderate fit (50–74%)", mod, f"{mod} ({mod/total*100:.0f}%)"),
                    ("Low fit (0–49%)", low, f"{low} ({low/total*100:.0f}%)"),
                ]
                dist_colors = {
                    "Strong fit (75–100%)": "#10B981",
                    "Moderate fit (50–74%)": "#F59E0B",
                    "Low fit (0–49%)": "#F43F5E",
                }
                render_bar_list(dist_items, dist_colors)
            else:
                st.caption("Score distribution will appear once resumes are screened.")

    st.subheader("Requisition performance")
    if jobs:
        for job in jobs:
            jc = get_job_candidates(job["id"])
            j_avg = round(sum(x["match_score"] for x in jc) / len(jc), 1) if jc else 0.0
            j_adv = sum(1 for x in jc if x["status"] in ("Shortlisted", "Interviewing", "Offer", "Hired"))
            j_hired = sum(1 for x in jc if x["status"] == "Hired")
            with st.container(border=True):
                rc1, rc2 = st.columns([3.8, 1])
                with rc1:
                    st.markdown(f"**{job['title']}** · {job['department']}")
                    st.caption(
                        f"{len(jc)} screened · {j_adv} shortlisted/active · "
                        f"Hired {j_hired}/{job['headcount']} · Avg fit {j_avg}%"
                    )
                with rc2:
                    render_html(f'<div style="text-align:right;">{stage_badge_html(job["status"])}</div>')
    else:
        st.caption("No roles created yet.")

    st.divider()
    ex_col, bk_col = st.columns(2)

    with ex_col:
        st.subheader("Export recruiter reports")
        if candidates:
            scope_opts = ["All jobs"] + sorted({c.get("job_title", "Unassigned") for c in candidates})
            export_scope = st.selectbox("Filter export scope", scope_opts)
            export_pool = [
                c for c in candidates
                if export_scope == "All jobs" or c.get("job_title") == export_scope
            ]
            date_tag = datetime.now().strftime("%Y%m%d")
            d1, d2 = st.columns(2)
            with d1:
                st.download_button(
                    f"Download CSV ({len(export_pool)})",
                    data=build_candidate_csv(export_pool),
                    file_name=f"resumematch_candidates_{date_tag}.csv",
                    mime="text/csv",
                    type="primary",
                    use_container_width=True,
                )
            with d2:
                st.download_button(
                    "Download HTML Shortlist",
                    data=build_html_shortlist_report(export_pool, export_scope),
                    file_name=f"resumematch_shortlist_{date_tag}.html",
                    mime="text/html",
                    use_container_width=True,
                )
        else:
            st.caption("Screen candidates to unlock CSV and HTML shortlist exports.")

    with bk_col:
        st.subheader("Workspace backup & restore")
        backup_json = json.dumps(
            {
                "version": APP_VERSION,
                "exported_at": datetime.now().isoformat(timespec="seconds"),
                "jobs": st.session_state.jobs,
                "candidates": st.session_state.candidates,
            },
            indent=2,
            ensure_ascii=False,
        )
        st.download_button(
            "Download workspace JSON backup",
            data=backup_json.encode("utf-8"),
            file_name=f"resumematch_backup_{datetime.now().strftime('%Y%m%d')}.json",
            mime="application/json",
            use_container_width=True,
        )
        restore_up = st.file_uploader("Restore from JSON backup", type=["json"], key="restore_backup_up")
        if restore_up is not None:
            if st.button("Restore backup now", use_container_width=True):
                try:
                    restore_up.seek(0)
                    loaded = json.loads(restore_up.read().decode("utf-8"))
                    if not isinstance(loaded.get("jobs"), list) or not isinstance(loaded.get("candidates"), list):
                        raise ValueError("JSON must contain 'jobs' and 'candidates' lists.")
                    st.session_state.jobs = [normalize_job(j) for j in loaded["jobs"] if isinstance(j, dict)]
                    st.session_state.candidates = [normalize_candidate(c) for c in loaded["candidates"] if isinstance(c, dict)]
                    save_workspace_to_disk()
                    st.success("Workspace restored successfully.")
                    st.rerun()
                except Exception as err:
                    st.error(f"Could not restore backup: {err}")


def render_footer():
    render_html(
        f'<div class="saas-footer">'
        f'<div><strong>ResumeMatch</strong> · Advisory AI screening only — missing resume evidence does not prove '
        f'a candidate lacks a capability. Review all evaluations manually.</div>'
        f'<a class="creator-link" href="{CREATOR_LINKEDIN}" target="_blank" rel="noopener noreferrer">'
        f'<span>Created by</span>'
        f'<span class="creator-name">{CREATOR_NAME}</span>'
        f'<span aria-hidden="true">↗</span>'
        f'</a>'
        f'</div>'
    )


# -------------------- Main Entrypoint --------------------

def main():
    configure_page()
    initialise_state()
    inject_styles(st.session_state.theme)
    render_sidebar()

    page = st.session_state.page
    if page == "Dashboard":
        render_dashboard()
    elif page == "Jobs":
        render_jobs()
    elif page == "Screening":
        render_screening()
    elif page == "Candidates":
        render_candidates()
    elif page == "Reports":
        render_reports()
    else:
        render_dashboard()

    render_footer()


if __name__ == "__main__":
    main()
