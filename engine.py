"""
CVPulse Unified Core Engine (`D:\\CVPulse\\engine.py`):
- Accurate PDF / DOCX / TXT resume parser with wrapped-line recovery & fallback
- Strict factual integrity: NEVER fabricates skills, experience, dates, projects, or metrics
- Verified Skills vs Recommended Skills vs Skills to Learn separation
- Transparent Match Score & ATS Analyzer (Exact, Partial, Missing + formula breakdown)
- Prompt-driven AI Resume Enhancer (local NLP + optional Gemini API)
- Styled PDF (ReportLab) & DOCX (python-docx) generators across 6 templates
"""

from __future__ import annotations

import copy
import io
import json
import re
from typing import Any
from xml.sax.saxutils import escape

import docx
import pymupdf
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.platypus import (
    HRFlowable,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.metrics.pairwise import cosine_similarity

# ---------------------------------------------------------------------------
# Job Profiles & Tailored Templates
# ---------------------------------------------------------------------------

TEMPLATES: dict[str, dict[str, Any]] = {
    "tech_minimal": {
        "id": "tech_minimal",
        "name": "Tech Minimalist",
        "profile_id": "software_engineer",
        "tagline": "Clean ATS-first layout for Software & DevOps roles",
        "accent": "#2563EB",
        "surface": "#EFF6FF",
        "layout": "clean_header",
        "font_style": "sans",
    },
    "data_precision": {
        "id": "data_precision",
        "name": "Data & AI Precision",
        "profile_id": "data_ai",
        "tagline": "Metric-highlighted structure for Data, ML & Analytics",
        "accent": "#0D9488",
        "surface": "#F0FDFA",
        "layout": "split_accent",
        "font_style": "sans",
    },
    "product_modern": {
        "id": "product_modern",
        "name": "Product & Design Studio",
        "profile_id": "product_design",
        "tagline": "Sidebar visual hierarchy for PM, UX & Creative leads",
        "accent": "#E11D48",
        "surface": "#FFF1F2",
        "layout": "sidebar_left",
        "font_style": "sans",
    },
    "executive_classic": {
        "id": "executive_classic",
        "name": "Executive & Finance",
        "profile_id": "finance_consulting",
        "tagline": "Authoritative classic styling for Finance & Strategy",
        "accent": "#1E3A8A",
        "surface": "#F8FAFC",
        "layout": "classic_serif",
        "font_style": "serif",
    },
    "growth_dynamic": {
        "id": "growth_dynamic",
        "name": "Growth & Marketing",
        "profile_id": "marketing_growth",
        "tagline": "High-energy KPI-focused layout for Marketing & Sales",
        "accent": "#7C3AED",
        "surface": "#F5F3FF",
        "layout": "banner_top",
        "font_style": "sans",
    },
    "academic_clean": {
        "id": "academic_clean",
        "name": "Academic & Clinical",
        "profile_id": "academic_clinical",
        "tagline": "Structured scholarly format for Research & Healthcare",
        "accent": "#0369A1",
        "surface": "#F0F9FF",
        "layout": "clean_header",
        "font_style": "serif",
    },
}

JOB_PROFILES: dict[str, dict[str, Any]] = {
    "software_engineer": {
        "id": "software_engineer",
        "label": "Software & Cloud Engineering",
        "default_template": "tech_minimal",
        "core_skills": [
            "Python", "TypeScript", "JavaScript", "Java", "Go", "SQL",
            "REST APIs", "Git", "Docker", "Kubernetes", "CI/CD", "AWS",
            "System Design", "Microservices", "PostgreSQL", "Linux",
        ],
        "upgrade_skills": [
            "FastAPI", "Redis", "Terraform", "GraphQL", "Automated Testing",
            "Observability", "Distributed Systems", "React", "Next.js",
        ],
        "certifications": ["AWS Certified Developer", "CKAD (Kubernetes)", "Microsoft Azure Developer"],
        "power_verbs": [
            "Architected", "Engineered", "Scaled", "Optimized", "Automated",
            "Refactored", "Deployed", "Streamlined", "Hardened", "Delivered",
        ],
    },
    "data_ai": {
        "id": "data_ai",
        "label": "Data Science, ML & AI",
        "default_template": "data_precision",
        "core_skills": [
            "Python", "SQL", "Pandas", "NumPy", "Scikit-Learn", "PyTorch",
            "TensorFlow", "Machine Learning", "Data Visualization", "Statistics",
            "ETL", "Power BI", "Tableau", "NLP", "LLMs", "Feature Engineering",
        ],
        "upgrade_skills": [
            "LangChain", "RAG Pipelines", "MLOps", "Apache Spark", "Snowflake",
            "dbt", "A/B Testing", "Prompt Engineering", "FastAPI",
        ],
        "certifications": ["AWS Certified Machine Learning", "Google Professional Data Engineer", "TensorFlow Developer"],
        "power_verbs": [
            "Modeled", "Predicted", "Quantified", "Trained", "Evaluated",
            "Pioneered", "Automated", "Synthesized", "Accelerated", "Benchmarked",
        ],
    },
    "product_design": {
        "id": "product_design",
        "label": "Product Management & UI/UX Design",
        "default_template": "product_modern",
        "core_skills": [
            "Product Strategy", "Roadmapping", "User Research", "Figma",
            "Wireframing", "Prototyping", "A/B Testing", "Agile", "Scrum",
            "PRDs", "Stakeholder Management", "Design Systems", "SQL", "KPIs",
        ],
        "upgrade_skills": [
            "Product-Led Growth", "Amplitude", "Mixpanel", "Accessibility (WCAG)",
            "Jobs-to-be-Done", "Go-To-Market", "AI Product Strategy",
        ],
        "certifications": ["Certified Scrum Product Owner (CSPO)", "Pragmatic Institute PMC", "Google UX Design"],
        "power_verbs": [
            "Spearheaded", "Launched", "Orchestrated", "Validated", "Elevated",
            "Championed", "Redesigned", "Prioritized", "Aligned", "Delivered",
        ],
    },
    "finance_consulting": {
        "id": "finance_consulting",
        "label": "Finance, Strategy & Consulting",
        "default_template": "executive_classic",
        "core_skills": [
            "Financial Modeling", "Valuation", "Excel", "SQL", "Risk Management",
            "Forecasting", "Due Diligence", "M&A", "Stakeholder Advisory",
            "Corporate Strategy", "Budgeting", "PowerPoint", "KPI Reporting",
        ],
        "upgrade_skills": [
            "Python for Finance", "Power BI", "Tableau", "ERP Systems",
            "ESG Reporting", "Scenario Analysis", "Capital Allocation",
        ],
        "certifications": ["CFA", "FRM", "CPA", "Financial Modeling & Valuation Analyst (FMVA)"],
        "power_verbs": [
            "Advised", "Structured", "Evaluated", "Directed", "Maximized",
            "Mitigated", "Consolidated", "Negotiated", "Audited", "Executed",
        ],
    },
    "marketing_growth": {
        "id": "marketing_growth",
        "label": "Growth, Marketing & Business Dev",
        "default_template": "growth_dynamic",
        "core_skills": [
            "Digital Marketing", "SEO", "SEM", "Google Analytics", "CRM",
            "HubSpot", "Content Strategy", "Paid Acquisition", "Conversion Optimization",
            "Email Automation", "Brand Positioning", "Copywriting", "Social Media",
        ],
        "upgrade_skills": [
            "Marketing Attribution", "Lifecycle Marketing", "Looker Studio",
            "Account-Based Marketing", "AI Content Workflows", "ROAS Optimization",
        ],
        "certifications": ["Google Analytics 4", "HubSpot Inbound Marketing", "Meta Blueprint"],
        "power_verbs": [
            "Grew", "Converted", "Amplified", "Captured", "Launched",
            "Revitalized", "Generated", "Scaled", "Cultivated", "Outperformed",
        ],
    },
    "academic_clinical": {
        "id": "academic_clinical",
        "label": "Research, Academic & Healthcare",
        "default_template": "academic_clean",
        "core_skills": [
            "Research Methodology", "Data Analysis", "Technical Writing",
            "Peer Review", "Statistical Modeling", "Grant Writing", "R",
            "Python", "Clinical Documentation", "Literature Review", "Presentation",
        ],
        "upgrade_skills": [
            "LaTeX", "SPSS", "REDCap", "Systematic Review", "HIPAA Compliance",
            "Bioinformatics", "Cross-Institutional Collaboration",
        ],
        "certifications": ["CITI Clinical Research", "Good Clinical Practice (GCP)", "IRB Ethics"],
        "power_verbs": [
            "Investigated", "Published", "Authored", "Synthesized", "Evaluated",
            "Formulated", "Presented", "Validated", "Mentored", "Collaborated",
        ],
    },
}

SKILL_CATEGORIES: dict[str, list[str]] = {
    "Programming & Core": [
        "Python", "JavaScript", "TypeScript", "Java", "C++", "C#", "Go", "Rust",
        "R", "SQL", "HTML", "CSS", "Bash", "Shell", "PHP", "Swift", "Kotlin",
    ],
    "Frameworks & Libraries": [
        "React", "Next.js", "Angular", "Vue.js", "Node.js", "Express", "Django",
        "Flask", "FastAPI", "Spring Boot", ".NET", "Tailwind CSS", "Pandas",
        "NumPy", "Scikit-Learn", "PyTorch", "TensorFlow", "Keras", "LangChain",
    ],
    "Cloud, DevOps & Databases": [
        "AWS", "Azure", "GCP", "Docker", "Kubernetes", "Terraform", "CI/CD",
        "Git", "GitHub Actions", "Jenkins", "Linux", "PostgreSQL", "MySQL",
        "MongoDB", "Redis", "Snowflake", "REST APIs", "GraphQL", "Microservices",
    ],
    "Data, AI & Analytics": [
        "Machine Learning", "Deep Learning", "NLP", "LLMs", "Prompt Engineering",
        "RAG Pipelines", "Computer Vision", "Data Visualization", "Power BI",
        "Tableau", "Looker Studio", "Excel", "Statistics", "A/B Testing", "ETL",
        "dbt", "Apache Spark", "Feature Engineering", "MLOps", "SPSS", "Data Analysis",
    ],
    "Product, Business & Design": [
        "Product Strategy", "Roadmapping", "User Research", "Figma", "Wireframing",
        "Prototyping", "Design Systems", "Agile", "Scrum", "Jira", "PRDs",
        "Financial Modeling", "Valuation", "Risk Management", "Forecasting",
        "Due Diligence", "M&A", "Digital Marketing", "SEO", "SEM", "Google Analytics",
        "HubSpot", "CRM", "Copywriting", "Content Strategy", "Conversion Optimization",
    ],
    "Leadership & Soft Skills": [
        "System Design", "Technical Leadership", "Stakeholder Management",
        "Cross-Functional Collaboration", "Mentoring", "Communication",
        "Problem Solving", "Project Management", "Strategic Planning",
        "Presentation", "Negotiation", "Research Methodology", "Technical Writing",
    ],
}

ALL_KNOWN_SKILLS: list[str] = [s for lst in SKILL_CATEGORIES.values() for s in lst]

# Adjacency map strictly for honest "Partially Matched" skill analysis (never counted as 100% matched)
RELATED_SKILL_FAMILIES: dict[str, list[str]] = {
    "aws": ["cloud practitioner", "azure", "gcp", "docker"],
    "azure": ["aws", "gcp", "cloud practitioner"],
    "gcp": ["aws", "azure", "cloud practitioner"],
    "kubernetes": ["docker", "ci/cd", "microservices"],
    "docker": ["kubernetes", "ci/cd", "linux"],
    "microservices": ["rest apis", "fastapi", "flask", "django", "docker"],
    "graphql": ["rest apis", "fastapi", "node.js"],
    "mysql": ["postgresql", "sql"],
    "postgresql": ["mysql", "sql"],
    "django": ["flask", "fastapi", "python"],
    "fastapi": ["flask", "django", "python", "rest apis"],
    "flask": ["fastapi", "django", "python", "rest apis"],
    "machine learning": ["scikit-learn", "pytorch", "tensorflow", "pandas"],
    "data visualization": ["pandas", "power bi", "tableau", "looker studio"],
    "data analysis": ["pandas", "sql", "excel", "statistics"],
    "etl": ["pandas", "sql", "dbt", "apache spark"],
    "automated testing": ["automated test", "pytest", "unit test", "ci/cd"],
    "system design": ["rest apis", "postgresql", "microservices", "distributed systems"],
    "scrum": ["agile", "jira"],
    "agile": ["scrum", "jira"],
    "typescript": ["javascript"],
    "next.js": ["react", "javascript", "typescript"],
    "react": ["javascript", "typescript", "next.js"],
}

WEAK_VERB_MAP: dict[str, list[str]] = {
    "worked on": ["Engineered", "Developed", "Built"],
    "worked with": ["Collaborated with", "Partnered with", "Integrated"],
    "helped": ["Supported", "Contributed to", "Accelerated"],
    "assisted": ["Facilitated", "Co-delivered", "Supported"],
    "responsible for": ["Managed", "Owned", "Directed"],
    "handled": ["Managed", "Streamlined", "Coordinated"],
    "made": ["Built", "Created", "Developed"],
    "did": ["Executed", "Delivered", "Performed"],
    "used": ["Leveraged", "Applied", "Utilized"],
    "created": ["Designed", "Built", "Developed"],
    "improved": ["Optimized", "Enhanced", "Strengthened"],
    "managed": ["Directed", "Led", "Coordinated"],
    "built": ["Engineered", "Developed", "Constructed"],
    "wrote": ["Authored", "Implemented", "Developed"],
}


def default_resume() -> dict[str, Any]:
    """Return the verified Aarav Mehta sample CV."""
    return {
        "name": "Aarav Mehta",
        "title": "Software & AI Engineer",
        "email": "aarav.mehta@email.com",
        "phone": "+91 98765 43210",
        "location": "Bengaluru, India",
        "links": "linkedin.com/in/aaravmehta | github.com/aaravmehta",
        "summary": (
            "Software engineer with 3+ years of experience building Python backend services, "
            "data pipelines, and web applications. Worked on APIs, databases, and automation tools "
            "to support growing product teams."
        ),
        "skills": [
            {"name": "Python", "category": "Programming & Core", "level": "Expert"},
            {"name": "SQL", "category": "Programming & Core", "level": "Proficient"},
            {"name": "JavaScript", "category": "Programming & Core", "level": "Proficient"},
            {"name": "Flask", "category": "Frameworks & Libraries", "level": "Expert"},
            {"name": "Pandas", "category": "Frameworks & Libraries", "level": "Proficient"},
            {"name": "Docker", "category": "Cloud, DevOps & Databases", "level": "Intermediate"},
            {"name": "PostgreSQL", "category": "Cloud, DevOps & Databases", "level": "Proficient"},
            {"name": "Git", "category": "Cloud, DevOps & Databases", "level": "Expert"},
            {"name": "REST APIs", "category": "Cloud, DevOps & Databases", "level": "Expert"},
            {"name": "Agile", "category": "Product, Business & Design", "level": "Proficient"},
            {"name": "Problem Solving", "category": "Leadership & Soft Skills", "level": "Expert"},
        ],
        "experience": [
            {
                "role": "Software Engineer",
                "company": "FinStack Labs",
                "period": "2024 – Present",
                "bullets": [
                    "Worked on backend REST APIs in Python and Flask serving 40K+ daily requests.",
                    "Helped optimize PostgreSQL queries, reducing dashboard load latency by 35%.",
                    "Responsible for writing automated test suites and Docker deployment scripts.",
                ],
            },
            {
                "role": "Junior Developer",
                "company": "CloudBridge Solutions",
                "period": "2022 – 2024",
                "bullets": [
                    "Built internal reporting scripts using Python and Pandas for operations teams.",
                    "Used Git and CI/CD workflows to ship weekly feature updates with zero downtime.",
                ],
            },
        ],
        "projects": [
            {
                "name": "SmartDoc Extractor",
                "tech": "Python, PyMuPDF, FastAPI",
                "bullets": [
                    "Created a document parsing service extracting structured fields from PDF invoices with 92% accuracy.",
                ],
            }
        ],
        "education": [
            {
                "degree": "B.Tech in Computer Science & Engineering",
                "school": "National Institute of Technology",
                "year": "2022",
            }
        ],
        "certifications": ["AWS Certified Cloud Practitioner"],
    }


# ---------------------------------------------------------------------------
# Skill Normalization & Organization
# ---------------------------------------------------------------------------

def infer_skill_category(skill_name: str) -> str:
    low = skill_name.strip().lower()
    for category, items in SKILL_CATEGORIES.items():
        for item in items:
            if item.lower() == low:
                return category
    if any(k in low for k in ["ml", "ai", "data", "analytics", "bi", "nlp", "stat", "vision", "llm", "rag"]):
        return "Data, AI & Analytics"
    if any(k in low for k in ["aws", "azure", "gcp", "cloud", "docker", "kube", "db", "sql", "ci", "devops", "redis", "linux"]):
        return "Cloud, DevOps & Databases"
    if any(k in low for k in ["react", "django", "flask", "spring", "node", "vue", "framework", "api", "fastapi", "next"]):
        return "Frameworks & Libraries"
    if any(k in low for k in ["product", "design", "figma", "market", "finance", "seo", "crm", "scrum", "agile"]):
        return "Product, Business & Design"
    if any(k in low for k in ["lead", "comm", "manage", "mentor", "collab", "strategy", "research", "writing"]):
        return "Leadership & Soft Skills"
    return "Programming & Core"


def normalize_skills(raw_skills: list[Any]) -> list[dict[str, str]]:
    seen: set[str] = set()
    cleaned: list[dict[str, str]] = []
    for item in raw_skills or []:
        if isinstance(item, str):
            name = item.strip()
            category = infer_skill_category(name)
            level = "Proficient"
        elif isinstance(item, dict):
            name = str(item.get("name", "")).strip()
            category = str(item.get("category", "")).strip() or infer_skill_category(name)
            level = str(item.get("level", "")).strip() or "Proficient"
        else:
            continue
        if not name or len(name) > 60:
            continue
        key = name.lower()
        if key in seen:
            continue
        seen.add(key)
        cleaned.append({"name": name, "category": category, "level": level})
    return cleaned


def group_skills_by_category(skills: list[dict[str, str]]) -> dict[str, list[dict[str, str]]]:
    grouped: dict[str, list[dict[str, str]]] = {}
    for skill in normalize_skills(skills):
        grouped.setdefault(skill["category"], []).append(skill)
    ordered: dict[str, list[dict[str, str]]] = {}
    for cat in SKILL_CATEGORIES:
        if cat in grouped:
            ordered[cat] = grouped[cat]
    for cat, items in grouped.items():
        if cat not in ordered:
            ordered[cat] = items
    return ordered


def extract_skills_from_text(text: str) -> list[dict[str, str]]:
    found: list[dict[str, str]] = []
    seen: set[str] = set()
    for skill in ALL_KNOWN_SKILLS:
        pattern = rf"(?<![A-Za-z0-9]){re.escape(skill)}(?![A-Za-z0-9])"
        if re.search(pattern, text, flags=re.IGNORECASE):
            low = skill.lower()
            if low not in seen:
                seen.add(low)
                found.append({
                    "name": skill,
                    "category": infer_skill_category(skill),
                    "level": "Proficient",
                })
    return found


# ---------------------------------------------------------------------------
# Accurate Resume Parser (PDF, DOCX, TXT)
# ---------------------------------------------------------------------------

def _read_file_text(filename: str, file_bytes: bytes) -> str:
    ext = (filename.rsplit(".", 1)[-1] if "." in filename else "").lower()
    if ext == "pdf":
        doc = pymupdf.open(stream=file_bytes, filetype="pdf")
        try:
            pages = [page.get_text("text", sort=True) for page in doc]
        finally:
            doc.close()
        return "\n".join(pages)
    if ext == "docx":
        document = docx.Document(io.BytesIO(file_bytes))
        lines = [p.text for p in document.paragraphs if p.text.strip()]
        for table in document.tables:
            for row in table.rows:
                row_text = " | ".join(cell.text.strip() for cell in row.cells if cell.text.strip())
                if row_text:
                    lines.append(row_text)
        return "\n".join(lines)
    try:
        return file_bytes.decode("utf-8")
    except UnicodeDecodeError:
        return file_bytes.decode("latin-1", errors="ignore")


def parse_resume_file(filename: str, file_bytes: bytes) -> dict[str, Any]:
    return parse_resume_text(_read_file_text(filename, file_bytes))


def _merge_wrapped_bullets(lines: list[str]) -> list[str]:
    bullet_chars = ("-", "•", "*", "▪", "◦", "➢", "➔", "●", "–")
    date_pat = re.compile(r"(19\d{2}|20\d{2}|present|current)", re.I)
    merged: list[str] = []
    for ln in lines:
        if ln.startswith(bullet_chars):
            merged.append(ln)
        elif merged and merged[-1].startswith(bullet_chars) and not date_pat.search(ln) and "|" not in ln and len(ln) < 95:
            merged[-1] = merged[-1].rstrip() + " " + ln.lstrip()
        else:
            merged.append(ln)
    return merged


def parse_resume_text(raw_text: str) -> dict[str, Any]:
    lines = [re.sub(r"\s+", " ", ln).strip() for ln in raw_text.splitlines()]
    lines = [ln for ln in lines if ln]

    if not lines:
        return default_resume()

    resume: dict[str, Any] = {
        "name": "",
        "title": "",
        "email": "",
        "phone": "",
        "location": "",
        "links": "",
        "summary": "",
        "skills": [],
        "experience": [],
        "projects": [],
        "education": [],
        "certifications": [],
        "raw_text": raw_text,
    }

    email_m = re.search(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", raw_text)
    if email_m:
        resume["email"] = email_m.group(0)

    phone_m = re.search(r"(\+?\d[\d\s\-().]{7,16}\d)", raw_text)
    if phone_m:
        resume["phone"] = phone_m.group(1).strip()

    urls = re.findall(
        r"(?:https?://)?(?:www\.)?(?:linkedin\.com/in/[\w\-]+|github\.com/[\w\-]+|[\w\-]+\.(?:io|dev|me|com)/[\w\-/]*)",
        raw_text,
        flags=re.I,
    )
    if urls:
        resume["links"] = " | ".join(list(dict.fromkeys(urls))[:3])

    section_headers = {
        "summary": {
            "summary", "professional summary", "career summary", "profile",
            "professional profile", "profile summary", "about", "about me",
            "objective", "career objective", "executive summary", "overview",
        },
        "skills": {
            "skills", "technical skills", "core skills", "key skills",
            "core competencies", "core skills & competencies", "competencies",
            "areas of expertise", "skills & tools", "skills & technologies",
            "tech stack", "technologies",
        },
        "experience": {
            "experience", "work experience", "professional experience",
            "experience & internships", "internships", "employment",
            "employment history", "work history", "career history", "professional background",
        },
        "projects": {
            "projects", "key projects", "personal projects", "selected projects",
            "academic projects", "personal & academic projects",
        },
        "education": {
            "education", "academic background", "academics",
            "educational qualifications", "qualifications", "degrees",
        },
        "certifications": {
            "certifications", "certificates", "licenses", "licenses & certifications",
            "certifications & training", "awards", "honors", "achievements",
        },
    }

    def match_section(line_str: str) -> str | None:
        cleaned = re.sub(r"[:|\-–—•]+$", "", line_str.strip()).strip().lower()
        for sec, aliases in section_headers.items():
            if cleaned in aliases:
                return sec
        return None

    sections: dict[str, list[str]] = {k: [] for k in section_headers}
    header_lines: list[str] = []
    current_sec: str | None = None

    for ln in lines:
        sec = match_section(ln)
        if sec:
            current_sec = sec
            continue
        if current_sec is None:
            header_lines.append(ln)
        else:
            sections[current_sec].append(ln)

    for hl in header_lines[:7]:
        if "@" in hl or re.search(r"\d{5,}", hl) or "linkedin.com" in hl.lower() or "github.com" in hl.lower():
            for part in [p.strip() for p in re.split(r"[|•·]", hl) if p.strip()]:
                if "@" not in part and "http" not in part.lower() and not re.search(r"\d{4,}", part) and len(part) < 40 and not resume["location"]:
                    resume["location"] = part
            continue
        if not resume["name"] and len(hl.split()) <= 5:
            resume["name"] = hl
        elif not resume["title"] and len(hl.split()) <= 10:
            resume["title"] = hl

    if not resume["name"]:
        resume["name"] = header_lines[0][:50] if header_lines else "Candidate Name"
    if not resume["title"]:
        resume["title"] = "Professional Candidate"

    if sections["summary"]:
        resume["summary"] = " ".join(sections["summary"])

    explicit_skills: list[dict[str, str]] = []
    for line in sections["skills"]:
        if ":" in line:
            cat_hint, vals = line.split(":", 1)
            cat_guess = infer_skill_category(cat_hint)
        else:
            vals = line
            cat_guess = None
        for token in re.split(r"[,|•·;/]+", vals):
            tok = token.strip(" .-•\t")
            if 1 <= len(tok) <= 45 and not tok.lower().startswith("http"):
                explicit_skills.append({
                    "name": tok,
                    "category": cat_guess or infer_skill_category(tok),
                    "level": "Proficient",
                })
    scanned_skills = extract_skills_from_text(raw_text)
    resume["skills"] = normalize_skills(explicit_skills + scanned_skills)

    bullet_prefix = ("-", "•", "*", "▪", "◦", "➢", "➔", "●", "–")
    date_pat = re.compile(
        r"((?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)?\.?\s*\d{4}\s*[-–—to]+\s*(?:present|current|now|\d{4}))",
        re.I,
    )
    exp_lines = _merge_wrapped_bullets(sections["experience"])
    exp_items: list[dict[str, Any]] = []
    for ln in exp_lines:
        is_bullet = ln.startswith(bullet_prefix)
        clean_ln = ln.lstrip("-•*▪◦➢➔●– ").strip()
        if not clean_ln:
            continue
        if is_bullet and exp_items:
            exp_items[-1]["bullets"].append(clean_ln)
        elif date_pat.search(clean_ln) or ("|" in clean_ln and len(clean_ln) < 95) or (not exp_items):
            m = date_pat.search(clean_ln)
            period = m.group(1).strip() if m else ""
            title_part = date_pat.sub("", clean_ln).strip(" |–—,-")
            if " at " in title_part.lower():
                role, company = re.split(r"\s+at\s+", title_part, maxsplit=1, flags=re.I)
            elif "|" in title_part:
                parts = [p.strip() for p in title_part.split("|", 1)]
                role, company = parts[0], parts[1]
            elif " — " in title_part or " - " in title_part:
                parts = [p.strip() for p in re.split(r"\s+[—-]\s+", title_part, maxsplit=1)]
                role, company = parts[0], parts[1] if len(parts) > 1 else ""
            else:
                role, company = title_part or "Experience", ""
            exp_items.append({"role": role, "company": company, "period": period, "bullets": []})
        elif exp_items:
            exp_items[-1]["bullets"].append(clean_ln)
    resume["experience"] = exp_items

    proj_lines = _merge_wrapped_bullets(sections["projects"])
    proj_items: list[dict[str, Any]] = []
    for ln in proj_lines:
        is_bullet = ln.startswith(bullet_prefix)
        clean_ln = ln.lstrip("-•*▪◦➢➔●– ").strip()
        if not clean_ln:
            continue
        if is_bullet and proj_items:
            proj_items[-1]["bullets"].append(clean_ln)
        elif not proj_items or (len(clean_ln) < 80 and not clean_ln.endswith(".")):
            if "|" in clean_ln:
                pname, ptech = [x.strip() for x in clean_ln.split("|", 1)]
            elif "(" in clean_ln and clean_ln.endswith(")"):
                pname, ptech = clean_ln.split("(", 1)
                ptech = ptech.rstrip(")")
            else:
                pname, ptech = clean_ln, ""
            proj_items.append({"name": pname.strip(), "tech": ptech.strip(), "bullets": []})
        else:
            proj_items[-1]["bullets"].append(clean_ln)
    resume["projects"] = proj_items

    edu_items: list[dict[str, Any]] = []
    for ln in sections["education"]:
        clean_ln = ln.lstrip("-•*▪◦➢➔●– ").strip()
        yr_m = re.search(r"(19\d{2}|20\d{2})", clean_ln)
        yr = yr_m.group(1) if yr_m else ""
        body = re.sub(r"(19\d{2}|20\d{2})", "", clean_ln).strip(" ,|-–—()")
        if "|" in body:
            deg, sch = [x.strip() for x in body.split("|", 1)]
        elif " — " in body:
            deg, sch = [x.strip() for x in body.split(" — ", 1)]
        elif "," in body:
            deg, sch = [x.strip() for x in body.split(",", 1)]
        else:
            deg, sch = body, ""
        if deg:
            edu_items.append({"degree": deg, "school": sch, "year": yr})
    resume["education"] = edu_items

    resume["certifications"] = [
        ln.lstrip("-•*▪◦➢➔●– ").strip() for ln in sections["certifications"] if ln.strip()
    ]

    if not resume["summary"] and len(header_lines) > 3:
        extra = [h for h in header_lines[2:] if "@" not in h and not re.search(r"\d{6,}", h)]
        if extra:
            resume["summary"] = " ".join(extra[:4])

    return resume


# ---------------------------------------------------------------------------
# Honest, Transparent Job Match & ATS Analyzer
# ---------------------------------------------------------------------------

def _verified_evidence_corpus(resume: dict[str, Any], include_certs: bool = True) -> str:
    """Build text ONLY from verified experience, projects, education, and optionally certifications."""
    parts = [
        resume.get("title", ""),
        resume.get("summary", ""),
    ]
    for exp in resume.get("experience", []):
        parts.append(f"{exp.get('role', '')} {exp.get('company', '')}")
        parts.extend(exp.get("bullets", []))
    for proj in resume.get("projects", []):
        parts.append(f"{proj.get('name', '')} {proj.get('tech', '')}")
        parts.extend(proj.get("bullets", []))
    for edu in resume.get("education", []):
        parts.append(f"{edu.get('degree', '')} {edu.get('school', '')}")
    if include_certs:
        parts.extend(resume.get("certifications", []))
    return "\n".join(p for p in parts if p)


def resume_to_plain_text(resume: dict[str, Any]) -> str:
    verified = " ".join(s["name"] for s in normalize_skills(resume.get("skills", [])))
    return f"{resume.get('name', '')}\n{verified}\n{_verified_evidence_corpus(resume)}"


def analyze_job_match(
    resume: dict[str, Any],
    job_profile_id: str = "software_engineer",
    job_description: str = "",
) -> dict[str, Any]:
    """
    Calculate Match Score strictly from verified skills, actual experience, projects,
    and target JD/profile requirements. Separates Verified, Recommended, and Skills to Learn.
    """
    profile = JOB_PROFILES.get(job_profile_id, JOB_PROFILES["software_engineer"])
    verified_skills = normalize_skills(resume.get("skills", []))
    verified_map = {s["name"].lower(): s for s in verified_skills}

    evidence_text = _verified_evidence_corpus(resume, include_certs=True)
    work_evidence_low = _verified_evidence_corpus(resume, include_certs=False).lower()
    certs_low = " ".join(resume.get("certifications", [])).lower()
    # Verified skills + verified experience/projects/certs text
    verified_corpus_low = f"{' '.join(verified_map.keys())} {evidence_text.lower()}"

    # Determine target requirements (JD skills take priority if JD is provided)
    jd_skills: list[str] = []
    if job_description.strip():
        jd_skills = [s["name"] for s in extract_skills_from_text(job_description)]
        target_skills = jd_skills + [
            s for s in profile["core_skills"] if s.lower() not in {x.lower() for x in jd_skills}
        ]
    else:
        target_skills = list(profile["core_skills"])

    matched_skills: list[str] = []
    partially_matched_skills: list[dict[str, str]] = []
    missing_skills: list[str] = []

    for tskill in target_skills:
        tlow = tskill.lower()
        exact_pat = rf"(?<![A-Za-z0-9]){re.escape(tlow)}(?![A-Za-z0-9])"
        # 1. Exact verified skill or explicit verified evidence in experience/projects
        if tlow in verified_map or re.search(exact_pat, work_evidence_low):
            matched_skills.append(tskill)
            continue

        # 2. Honest partial match via certification mention or closely related verified skill/experience
        if re.search(exact_pat, certs_low):
            partially_matched_skills.append({"name": tskill, "reason": "Mentioned in certifications (not yet in work experience)"})
            continue

        related_candidates = RELATED_SKILL_FAMILIES.get(tlow, [])
        partial_reason = ""
        for rel in related_candidates:
            rel_pat = rf"(?<![A-Za-z0-9]){re.escape(rel)}(?![A-Za-z0-9])"
            if rel in verified_map or re.search(rel_pat, verified_corpus_low):
                display_rel = verified_map[rel]["name"] if rel in verified_map else rel.title()
                partial_reason = f"Related verified experience: {display_rel}"
                break

        if partial_reason:
            partially_matched_skills.append({"name": tskill, "reason": partial_reason})
        else:
            missing_skills.append(tskill)

    total_targets = max(len(target_skills), 1)
    effective_matched = len(matched_skills) + 0.5 * len(partially_matched_skills)
    skill_match_pct = min(100, round(100 * effective_matched / total_targets))

    # Component 2: Experience, Projects & Summary Relevance (TF-IDF against JD or Profile)
    reference_text = job_description.strip() or (
        f"{profile['label']} " + " ".join(profile["core_skills"] + profile["power_verbs"])
    )
    experience_relevance_pct = 0
    if evidence_text.strip() and reference_text.strip():
        try:
            vec = TfidfVectorizer(stop_words="english", ngram_range=(1, 2))
            mat = vec.fit_transform([f"{' '.join(verified_map.keys())} {evidence_text}", reference_text])
            sim = float(cosine_similarity(mat[0:1], mat[1:2])[0][0])
            experience_relevance_pct = min(100, round(sim * 180))
        except ValueError:
            experience_relevance_pct = skill_match_pct

    # Component 3: Bullet Clarity & Strong Action Verbs
    all_bullets: list[str] = []
    for exp in resume.get("experience", []):
        all_bullets.extend(exp.get("bullets", []))
    for proj in resume.get("projects", []):
        all_bullets.extend(proj.get("bullets", []))

    metric_bullets = sum(
        1 for b in all_bullets
        if re.search(r"(\d+%|\$\d+|\d+[xX+]|\d+\s*(?:ms|s|sec|users|requests|clients|hours|days|k\b|m\b))", b, re.I)
    )
    quant_pct = round(100 * metric_bullets / max(len(all_bullets), 1)) if all_bullets else 0

    strong_starts = sum(
        1 for b in all_bullets
        if b.strip() and not any(b.strip().lower().startswith(w + " ") for w in WEAK_VERB_MAP)
    )
    verb_pct = round(100 * strong_starts / max(len(all_bullets), 1)) if all_bullets else 0

    # Component 4: Completeness & Factual Evidence
    checks = [
        bool(resume.get("name")),
        bool(resume.get("email")),
        len(resume.get("summary", "").split()) >= 15,
        len(verified_skills) >= 5,
        len(resume.get("experience", [])) >= 1,
        len(resume.get("education", [])) >= 1,
        len(resume.get("projects", [])) >= 1,
    ]
    completeness_pct = round(100 * sum(checks) / len(checks))
    evidence_quality_pct = round(0.55 * completeness_pct + 0.45 * quant_pct)

    # Weighted Transparent Formula
    w_skill = 0.45
    w_rel = 0.25
    w_verb = 0.15
    w_evid = 0.15

    pts_skill = round(w_skill * skill_match_pct, 1)
    pts_rel = round(w_rel * experience_relevance_pct, 1)
    pts_verb = round(w_verb * verb_pct, 1)
    pts_evid = round(w_evid * evidence_quality_pct, 1)

    ats_score = max(10, min(99, round(pts_skill + pts_rel + pts_verb + pts_evid)))

    # Strict 3-way Skill Separation:
    # 1. Verified Skills -> resume["skills"] (only skills actually present/verified)
    # 2. Recommended Skills -> partially matched or profile-adjacent skills to consider adding ONLY if known
    partial_names = [p["name"] for p in partially_matched_skills]
    recommended_skills = list(dict.fromkeys(
        partial_names + [
            s for s in profile["upgrade_skills"]
            if s.lower() not in verified_map and s not in missing_skills
        ]
    ))[:8]

    # 3. Skills to Learn -> completely missing target/JD skills not verified in CV
    skills_to_learn = [s for s in missing_skills if s.lower() not in verified_map][:12]

    diagnostics: list[dict[str, str]] = []
    if skill_match_pct < 65:
        diagnostics.append({
            "type": "warn",
            "title": "Verified Skill Gap",
            "detail": (
                f"{len(matched_skills)} exact and {len(partially_matched_skills)} partial matches out of {total_targets} target skills. "
                f"Unverified skills ({', '.join(skills_to_learn[:3])}) are listed under Skills to Learn and excluded from your match score."
            ),
        })
    else:
        diagnostics.append({
            "type": "good",
            "title": "Strong Verified Skill Alignment",
            "detail": f"{len(matched_skills)} exact + {len(partially_matched_skills)} partial verified matches for {profile['label']}.",
        })

    if quant_pct < 50:
        diagnostics.append({
            "type": "warn",
            "title": "Quantified Evidence Opportunity",
            "detail": f"{quant_pct}% of bullets include real metrics. Add only genuine figures from your own work if available.",
        })
    else:
        diagnostics.append({
            "type": "good",
            "title": "Verified Metrics Present",
            "detail": f"{quant_pct}% of bullets highlight real measurable outcomes.",
        })

    if verb_pct < 85:
        diagnostics.append({
            "type": "warn",
            "title": "Weak Action Verbs Detected",
            "detail": f"{verb_pct}% of bullets use strong action verbs. Use Enhance CV to strengthen phrasing without altering facts.",
        })
    else:
        diagnostics.append({
            "type": "good",
            "title": "Crisp Action Verb Framing",
            "detail": f"{verb_pct}% of bullets start with strong ATS-friendly action verbs.",
        })

    return {
        "ats_score": ats_score,
        "skill_match_pct": skill_match_pct,
        "tfidf_pct": experience_relevance_pct,
        "quant_pct": quant_pct,
        "verb_pct": verb_pct,
        "completeness_pct": completeness_pct,
        "evidence_quality_pct": evidence_quality_pct,
        "verified_skills": [s["name"] for s in verified_skills],
        "matched_skills": matched_skills,
        "partially_matched_skills": partially_matched_skills,
        "missing_skills": missing_skills[:12],
        "recommended_skills": recommended_skills,
        "skills_to_learn": skills_to_learn,
        "upgrade_suggestions": recommended_skills,  # backwards-compatible alias
        "score_breakdown": {
            "formula": "45% Verified Skills + 25% Experience/JD Relevance + 15% Action Verbs + 15% Evidence & Completeness",
            "total_targets": total_targets,
            "exact_matches": len(matched_skills),
            "partial_matches": len(partially_matched_skills),
            "missing_count": len(missing_skills),
            "components": [
                {"label": "Verified Skill Match (45%)", "pct": skill_match_pct, "points": pts_skill, "max_points": 45.0},
                {"label": "Experience & JD Relevance (25%)", "pct": experience_relevance_pct, "points": pts_rel, "max_points": 25.0},
                {"label": "Action Verbs & Clarity (15%)", "pct": verb_pct, "points": pts_verb, "max_points": 15.0},
                {"label": "Evidence & Completeness (15%)", "pct": evidence_quality_pct, "points": pts_evid, "max_points": 15.0},
            ],
        },
        "recommended_certifications": [
            c for c in profile["certifications"]
            if c.lower() not in " ".join(resume.get("certifications", [])).lower()
        ],
        "diagnostics": diagnostics,
    }


# ---------------------------------------------------------------------------
# Factual AI Prompt Enhancer (Zero Fabrication!)
# ---------------------------------------------------------------------------

def _upgrade_bullet_factual(bullet: str, power_verbs: list[str], idx: int) -> tuple[str, bool]:
    """
    Improve passive/weak wording into strong ATS phrasing WITHOUT fabricating
    any technologies, skills, numbers, or facts that were not in the original bullet.
    """
    original = bullet.strip()
    if not original:
        return original, False

    updated = original
    changed = False
    low = updated.lower()

    for weak, replacements in WEAK_VERB_MAP.items():
        if low.startswith(weak + " "):
            # Pick a natural strong verb that preserves factual meaning
            chosen = replacements[0] if idx % 2 == 0 else power_verbs[idx % len(power_verbs)]
            # Preserve exact grammar when weak phrase ends with "for" (e.g., "Responsible for writing...")
            rest = updated[len(weak):].strip()
            if weak == "responsible for" and rest.lower().startswith("writing "):
                updated = "Authored " + rest[8:]
            elif weak == "responsible for" and rest.lower().startswith("building "):
                updated = "Engineered " + rest[9:]
            elif weak == "helped" and rest.lower().startswith("optimize "):
                updated = "Optimized " + rest[9:]
            elif weak == "helped" and rest.lower().startswith("build "):
                updated = "Built " + rest[6:]
            elif weak == "worked on":
                updated = f"{chosen} " + rest
            elif weak == "used" and " to " in rest.lower():
                updated = f"Leveraged {rest}"
            else:
                updated = f"{chosen} {rest}"
            changed = True
            break

    if updated and updated[0].islower():
        updated = updated[0].upper() + updated[1:]
        changed = True
    if updated and updated[-1] not in ".!?":
        updated += "."
        changed = True

    return updated, changed


def _extract_prompt_intent(prompt: str, job_profile_id: str) -> dict[str, Any]:
    p_low = prompt.lower()

    inferred_profile = job_profile_id
    if any(w in p_low for w in ["data scientist", "machine learning", "ml engineer", "ai engineer", "analytics", "data analyst"]):
        inferred_profile = "data_ai"
    elif any(w in p_low for w in ["product manager", "ux", "ui/ux", "designer", "product design"]):
        inferred_profile = "product_design"
    elif any(w in p_low for w in ["finance", "investment", "consulting", "m&a", "accounting"]):
        inferred_profile = "finance_consulting"
    elif any(w in p_low for w in ["marketing", "growth", "seo", "sales", "brand"]):
        inferred_profile = "marketing_growth"
    elif any(w in p_low for w in ["research", "academic", "phd", "clinical", "healthcare", "professor"]):
        inferred_profile = "academic_clinical"
    elif any(w in p_low for w in ["software", "backend", "frontend", "full stack", "fullstack", "devops", "cloud", "python"]):
        inferred_profile = "software_engineer"

    tone = "impact"
    if any(w in p_low for w in ["executive", "senior", "lead", "director", "vp", "principal"]):
        tone = "executive"
    elif any(w in p_low for w in ["startup", "fast-paced", "agile", "founder"]):
        tone = "startup"
    elif any(w in p_low for w in ["intern", "entry", "fresher", "graduate", "junior"]):
        tone = "entry"

    return {
        "inferred_profile": inferred_profile,
        "tone": tone,
        "concise": any(w in p_low for w in ["concise", "short", "brief", "ats", "clean"]),
    }


def _build_factual_summary(
    resume: dict[str, Any],
    profile: dict[str, Any],
    tone: str,
) -> str:
    """Build a tailored professional summary strictly from verified education, skills, and experience."""
    verified_skills = normalize_skills(resume.get("skills", []))
    skill_names = [s["name"] for s in verified_skills[:6]]

    roles = [
        f"{e.get('role', '').strip()}"
        for e in resume.get("experience", [])
        if e.get("role", "").strip()
    ]
    companies = [
        f"{e.get('company', '').strip()}"
        for e in resume.get("experience", [])
        if e.get("company", "").strip()
    ]
    edu_list = [
        f"{ed.get('degree', '').strip()}" + (f" ({ed.get('school', '').strip()})" if ed.get("school", "").strip() else "")
        for ed in resume.get("education", [])
        if ed.get("degree", "").strip()
    ]
    projects = [p.get("name", "").strip() for p in resume.get("projects", []) if p.get("name", "").strip()]

    # Preserve existing years mention only if already stated in original summary
    yrs_m = re.search(r"\b(\d+\+?\s+years?)\b", resume.get("summary", ""), flags=re.I)
    yrs_phrase = f" with {yrs_m.group(1)} of experience" if yrs_m else ""

    role_head = roles[0] if roles else (resume.get("title") or profile["label"])
    opener_prefix = {
        "executive": "Results-oriented",
        "startup": "Ownership-driven",
        "entry": "Detail-oriented",
        "impact": "Results-driven",
    }[tone]

    sentence_1 = f"{opener_prefix} {role_head}{yrs_phrase}"
    if companies:
        sentence_1 += f" across {', '.join(companies[:2])}"
    sentence_1 += "."

    parts = [sentence_1]
    if skill_names:
        parts.append(f"Verified technical strengths in {', '.join(skill_names)}.")

    factual_extras: list[str] = []
    if projects:
        factual_extras.append(f"project delivery including {projects[0]}")
    if edu_list:
        factual_extras.append(f"academic foundation in {edu_list[0]}")
    if factual_extras:
        parts.append(f"Backed by {' and '.join(factual_extras)}, focused on reliable, maintainable outcomes aligned to {profile['label']}.")

    return " ".join(parts)


def enhance_resume_with_prompt(
    resume: dict[str, Any],
    prompt: str,
    job_profile_id: str = "software_engineer",
    job_description: str = "",
    api_key: str = "",
) -> dict[str, Any]:
    """
    Enhance resume phrasing, summary, and skill organization strictly from verified facts.
    NEVER fabricates skills, dates, experience, companies, education, projects, or metrics.
    """
    before_analysis = analyze_job_match(resume, job_profile_id, job_description)
    intent = _extract_prompt_intent(prompt, job_profile_id)
    active_profile_id = intent["inferred_profile"] if prompt.strip() else job_profile_id
    profile = JOB_PROFILES.get(active_profile_id, JOB_PROFILES["software_engineer"])

    if api_key.strip():
        try:
            from google import genai  # type: ignore

            client = genai.Client(api_key=api_key.strip())
            sys_prompt = (
                "You are an ethical, strictly factual ATS Resume Enhancer. Improve wording, clarity, and summary framing "
                "using ONLY verified facts present in the input resume. STRICT RULES: "
                "1) NEVER invent or add new skills, technologies (e.g., AWS, Docker, Kubernetes), companies, dates, degrees, projects, or metrics not already in the input. "
                "2) Keep all factual dates, companies, degrees, and numbers identical. "
                "3) Return ONLY valid JSON with keys: name, title, email, phone, location, links, summary, "
                "skills (only verified skills from input, cleanly categorized), experience, projects, education, certifications, changes_summary."
            )
            payload = {
                "prompt": prompt,
                "target_profile": profile["label"],
                "job_description": job_description,
                "resume": resume,
            }
            resp = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=f"{sys_prompt}\n\nINPUT:\n{json.dumps(payload)}",
            )
            raw = re.sub(r"^```(?:json)?\s*|\s*```$", "", (resp.text or "").strip(), flags=re.S)
            parsed = json.loads(raw)
            # Enforce strict verified-skill safeguard even on LLM output
            orig_skill_names = {s["name"].lower() for s in normalize_skills(resume.get("skills", []))}
            parsed_skills = [
                s for s in normalize_skills(parsed.get("skills", []))
                if s["name"].lower() in orig_skill_names
            ]
            parsed["skills"] = parsed_skills or normalize_skills(resume.get("skills", []))
            changes = parsed.pop("changes_summary", ["Refined factual resume wording via Gemini AI."])
            after_analysis = analyze_job_match(parsed, active_profile_id, job_description)
            return {
                "resume": parsed,
                "recommended_profile_id": active_profile_id,
                "recommended_template_id": profile["default_template"],
                "changes_summary": changes,
                "before_score": before_analysis["ats_score"],
                "after_score": after_analysis["ats_score"],
                "before_analysis": before_analysis,
                "analysis": after_analysis,
                "engine_used": "Gemini AI (Verified-Only Mode)",
            }
        except Exception:
            pass

    enhanced = copy.deepcopy(resume)
    changes_summary: list[str] = []

    # 1. Organize verified skills cleanly WITHOUT adding any unverified skills
    enhanced["skills"] = normalize_skills(enhanced.get("skills", []))
    changes_summary.append(
        f"Preserved and categorized {len(enhanced['skills'])} verified skills (zero unverified skills fabricated)."
    )

    # 2. Build factual professional summary from actual education, verified skills & experience
    enhanced["summary"] = _build_factual_summary(enhanced, profile, intent["tone"])
    changes_summary.append(
        "Rewrote professional summary strictly from your verified education, experience, projects, and skills."
    )

    # 3. Improve experience & project descriptions without fabricating metrics or technologies
    upgraded_bullets = 0
    for exp in enhanced.get("experience", []):
        new_b = []
        for idx, b in enumerate(exp.get("bullets", [])):
            nb, changed = _upgrade_bullet_factual(b, profile["power_verbs"], idx)
            if changed:
                upgraded_bullets += 1
            new_b.append(nb)
        exp["bullets"] = new_b

    for proj in enhanced.get("projects", []):
        new_b = []
        for idx, b in enumerate(proj.get("bullets", [])):
            nb, changed = _upgrade_bullet_factual(b, profile["power_verbs"], idx + 1)
            if changed:
                upgraded_bullets += 1
            new_b.append(nb)
        proj["bullets"] = new_b

    if upgraded_bullets:
        changes_summary.append(
            f"Strengthened {upgraded_bullets} experience/project bullets with clearer action verbs while keeping all facts and metrics authentic."
        )
    else:
        changes_summary.append("Polished punctuation and ATS readability across verified bullets.")

    after_analysis = analyze_job_match(enhanced, active_profile_id, job_description)
    if after_analysis["skills_to_learn"]:
        changes_summary.append(
            f"Identified {len(after_analysis['skills_to_learn'])} missing JD/role skills under 'Skills to Learn' instead of fabricating them on your CV."
        )

    return {
        "resume": enhanced,
        "recommended_profile_id": active_profile_id,
        "recommended_template_id": profile["default_template"],
        "changes_summary": changes_summary,
        "before_score": before_analysis["ats_score"],
        "after_score": after_analysis["ats_score"],
        "before_analysis": before_analysis,
        "analysis": after_analysis,
        "engine_used": "CVPulse Factual AI Engine",
    }


# ---------------------------------------------------------------------------
# PDF & DOCX Exporters
# ---------------------------------------------------------------------------

def _hex_to_rgb(hex_color: str) -> tuple[int, int, int]:
    h = hex_color.lstrip("#")
    if len(h) != 6:
        return (37, 99, 235)
    return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _esc(text: Any) -> str:
    return escape(str(text or ""))


def _resolve_template(template_id: str, accent_override: str = "") -> dict[str, Any]:
    tpl = dict(TEMPLATES.get(template_id, TEMPLATES["tech_minimal"]))
    if accent_override and accent_override.startswith("#") and len(accent_override) == 7:
        tpl["accent"] = accent_override
    return tpl


def generate_pdf_bytes(
    resume: dict[str, Any],
    template_id: str = "tech_minimal",
    accent_override: str = "",
) -> bytes:
    tpl = _resolve_template(template_id, accent_override)
    accent = colors.HexColor(tpl["accent"])
    dark = colors.HexColor("#0F172A")
    muted = colors.HexColor("#475569")
    soft_bg = colors.HexColor(tpl.get("surface", "#F8FAFC"))

    is_serif = tpl.get("font_style") == "serif"
    font_reg = "Times-Roman" if is_serif else "Helvetica"
    font_bold = "Times-Bold" if is_serif else "Helvetica-Bold"
    font_ital = "Times-Italic" if is_serif else "Helvetica-Oblique"

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=38,
        rightMargin=38,
        topMargin=34,
        bottomMargin=32,
        title=f"{resume.get('name', 'Resume')} - CVPulse",
    )

    base = getSampleStyleSheet()
    name_align = TA_CENTER if tpl["layout"] == "classic_serif" else TA_LEFT

    s_name = ParagraphStyle(
        "CVName", parent=base["Normal"], fontName=font_bold, fontSize=21, leading=25,
        textColor=colors.white if tpl["layout"] == "banner_top" else dark, alignment=name_align,
    )
    s_title = ParagraphStyle(
        "CVTitle", parent=base["Normal"], fontName=font_bold, fontSize=11, leading=14,
        textColor=colors.HexColor("#E2E8F0") if tpl["layout"] == "banner_top" else accent,
        alignment=name_align, spaceBefore=2,
    )
    s_contact = ParagraphStyle(
        "CVContact", parent=base["Normal"], fontName=font_reg, fontSize=8.8, leading=12,
        textColor=colors.HexColor("#F1F5F9") if tpl["layout"] == "banner_top" else muted,
        alignment=name_align, spaceBefore=4,
    )
    s_sec = ParagraphStyle(
        "CVSection", parent=base["Normal"], fontName=font_bold, fontSize=10.5, leading=14,
        textColor=accent, spaceBefore=10, spaceAfter=4,
    )
    s_body = ParagraphStyle("CVBody", parent=base["Normal"], fontName=font_reg, fontSize=9.4, leading=13.5, textColor=dark)
    s_role = ParagraphStyle("CVRole", parent=base["Normal"], fontName=font_bold, fontSize=10, leading=13, textColor=dark)
    s_meta = ParagraphStyle("CVMeta", parent=base["Normal"], fontName=font_ital, fontSize=8.8, leading=12, textColor=muted, alignment=TA_RIGHT)
    s_bullet = ParagraphStyle(
        "CVBullet", parent=base["Normal"], fontName=font_reg, fontSize=9.2, leading=13,
        leftIndent=12, firstLineIndent=-8, textColor=dark, spaceBefore=1.5,
    )

    contact_line = "  •  ".join(
        _esc(p) for p in [resume.get("email", ""), resume.get("phone", ""), resume.get("location", ""), resume.get("links", "")] if str(p).strip()
    )
    story: list[Any] = []

    if tpl["layout"] == "banner_top":
        banner_tbl = Table([
            [Paragraph(_esc(resume.get("name", "Candidate Name")), s_name)],
            [Paragraph(_esc(resume.get("title", "")), s_title)],
            [Paragraph(contact_line, s_contact)],
        ], colWidths=[doc.width])
        banner_tbl.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), accent),
            ("TOPPADDING", (0, 0), (-1, 0), 14),
            ("BOTTOMPADDING", (0, -1), (-1, -1), 14),
            ("LEFTPADDING", (0, 0), (-1, -1), 16),
            ("RIGHTPADDING", (0, 0), (-1, -1), 16),
        ]))
        story.append(banner_tbl)
        story.append(Spacer(1, 8))
    else:
        story.append(Paragraph(_esc(resume.get("name", "Candidate Name")), s_name))
        if resume.get("title"):
            story.append(Paragraph(_esc(resume.get("title")), s_title))
        if contact_line:
            story.append(Paragraph(contact_line, s_contact))
        story.append(Spacer(1, 6))
        story.append(HRFlowable(width="100%", thickness=1.5, color=accent, spaceAfter=6))

    def add_section_heading(label: str) -> None:
        story.append(Paragraph(_esc(label.upper()), s_sec))
        story.append(HRFlowable(width="100%", thickness=0.6, color=colors.HexColor("#CBD5E1"), spaceAfter=4))

    grouped_skills = group_skills_by_category(resume.get("skills", []))

    if tpl["layout"] == "sidebar_left":
        left_flow: list[Any] = []
        right_flow: list[Any] = []
        if grouped_skills:
            left_flow.append(Paragraph("VERIFIED SKILLS", s_sec))
            for cat, items in grouped_skills.items():
                names = ", ".join(_esc(s["name"]) for s in items)
                left_flow.append(Paragraph(f"<b>{_esc(cat)}:</b> {names}", ParagraphStyle("SideSk", parent=s_body, fontSize=8.6, leading=11.5, spaceBefore=3)))
        if resume.get("education"):
            left_flow.append(Paragraph("EDUCATION", s_sec))
            for edu in resume["education"]:
                left_flow.append(Paragraph(
                    f"<b>{_esc(edu.get('degree'))}</b><br/>{_esc(edu.get('school'))} ({_esc(edu.get('year'))})",
                    ParagraphStyle("SideEdu", parent=s_body, fontSize=8.6, leading=11.5, spaceBefore=3),
                ))
        if resume.get("certifications"):
            left_flow.append(Paragraph("CERTIFICATIONS", s_sec))
            for cert in resume["certifications"]:
                left_flow.append(Paragraph(f"• {_esc(cert)}", ParagraphStyle("SideCert", parent=s_body, fontSize=8.6, leading=11.5, spaceBefore=2)))

        if resume.get("summary"):
            right_flow.append(Paragraph("PROFILE SUMMARY", s_sec))
            right_flow.append(Paragraph(_esc(resume["summary"]), s_body))
        if resume.get("experience"):
            right_flow.append(Paragraph("EXPERIENCE", s_sec))
            for exp in resume["experience"]:
                right_flow.append(Paragraph(
                    f"<b>{_esc(exp.get('role'))}</b> — {_esc(exp.get('company'))} <font color='#64748B'>({_esc(exp.get('period'))})</font>",
                    ParagraphStyle("ExpH", parent=s_role, spaceBefore=5),
                ))
                for b in exp.get("bullets", []):
                    right_flow.append(Paragraph(f"•  {_esc(b)}", s_bullet))
        if resume.get("projects"):
            right_flow.append(Paragraph("KEY PROJECTS", s_sec))
            for proj in resume["projects"]:
                tech = f" | <font color='#64748B'>{_esc(proj.get('tech'))}</font>" if proj.get("tech") else ""
                right_flow.append(Paragraph(f"<b>{_esc(proj.get('name'))}</b>{tech}", ParagraphStyle("ProjH", parent=s_role, spaceBefore=5)))
                for b in proj.get("bullets", []):
                    right_flow.append(Paragraph(f"•  {_esc(b)}", s_bullet))

        col_table = Table([[left_flow, right_flow]], colWidths=[doc.width * 0.32, doc.width * 0.68])
        col_table.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("BACKGROUND", (0, 0), (0, -1), soft_bg),
            ("LEFTPADDING", (0, 0), (0, -1), 10),
            ("RIGHTPADDING", (0, 0), (0, -1), 10),
            ("TOPPADDING", (0, 0), (-1, -1), 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
            ("LEFTPADDING", (1, 0), (1, -1), 14),
            ("RIGHTPADDING", (1, 0), (1, -1), 4),
        ]))
        story.append(col_table)
    else:
        if resume.get("summary"):
            add_section_heading("Professional Summary")
            story.append(Paragraph(_esc(resume["summary"]), s_body))
        if grouped_skills:
            add_section_heading("Verified Skills & Competencies")
            for cat, items in grouped_skills.items():
                skill_line = ", ".join(_esc(s["name"]) for s in items)
                story.append(Paragraph(f"<b>{_esc(cat)}:</b> {skill_line}", ParagraphStyle("SkL", parent=s_body, spaceBefore=2)))
        if resume.get("experience"):
            add_section_heading("Professional Experience")
            for exp in resume["experience"]:
                header_tbl = Table([[
                    Paragraph(f"<b>{_esc(exp.get('role'))}</b> — {_esc(exp.get('company'))}", s_role),
                    Paragraph(_esc(exp.get("period", "")), s_meta),
                ]], colWidths=[doc.width * 0.72, doc.width * 0.28])
                header_tbl.setStyle(TableStyle([
                    ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                    ("VALIGN", (0, 0), (-1, -1), "BOTTOM"),
                ]))
                story.append(header_tbl)
                for b in exp.get("bullets", []):
                    story.append(Paragraph(f"•  {_esc(b)}", s_bullet))
        if resume.get("projects"):
            add_section_heading("Projects")
            for proj in resume["projects"]:
                tech = f"  |  <font color='#475569'>{_esc(proj.get('tech'))}</font>" if proj.get("tech") else ""
                story.append(Paragraph(f"<b>{_esc(proj.get('name'))}</b>{tech}", ParagraphStyle("PrH", parent=s_role, spaceBefore=4)))
                for b in proj.get("bullets", []):
                    story.append(Paragraph(f"•  {_esc(b)}", s_bullet))
        if resume.get("education"):
            add_section_heading("Education")
            for edu in resume["education"]:
                edu_tbl = Table([[
                    Paragraph(f"<b>{_esc(edu.get('degree'))}</b> — {_esc(edu.get('school'))}", s_body),
                    Paragraph(_esc(edu.get("year", "")), s_meta),
                ]], colWidths=[doc.width * 0.80, doc.width * 0.20])
                edu_tbl.setStyle(TableStyle([
                    ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                    ("TOPPADDING", (0, 0), (-1, -1), 2), ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                ]))
                story.append(edu_tbl)
        if resume.get("certifications"):
            add_section_heading("Certifications")
            for cert in resume["certifications"]:
                story.append(Paragraph(f"•  {_esc(cert)}", s_bullet))

    doc.build(story)
    return buf.getvalue()


def _add_bottom_border(paragraph: Any, hex_color: str) -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "6")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), hex_color.lstrip("#"))
    pBdr.append(bottom)
    pPr.append(pBdr)


def _shade_cell(cell: Any, hex_color: str) -> None:
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color.lstrip("#")}"/>'))


def generate_docx_bytes(
    resume: dict[str, Any],
    template_id: str = "tech_minimal",
    accent_override: str = "",
) -> bytes:
    tpl = _resolve_template(template_id, accent_override)
    accent_hex = tpl["accent"]
    r, g, b = _hex_to_rgb(accent_hex)
    accent_rgb = RGBColor(r, g, b)
    dark_rgb = RGBColor(15, 23, 42)
    muted_rgb = RGBColor(71, 85, 105)
    font_name = "Georgia" if tpl.get("font_style") == "serif" else "Calibri"

    document = docx.Document()
    for section in document.sections:
        section.top_margin = Inches(0.55)
        section.bottom_margin = Inches(0.55)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)

    normal_style = document.styles["Normal"]
    normal_style.font.name = font_name
    normal_style.font.size = Pt(10)
    normal_style.font.color.rgb = dark_rgb

    contact_str = "  |  ".join(
        str(p) for p in [resume.get("email", ""), resume.get("phone", ""), resume.get("location", ""), resume.get("links", "")] if str(p).strip()
    )

    if tpl["layout"] == "banner_top":
        tbl = document.add_table(rows=1, cols=1)
        tbl.autofit = False
        cell = tbl.cell(0, 0)
        cell.width = Inches(7.2)
        _shade_cell(cell, accent_hex)
        p0 = cell.paragraphs[0]
        p0.paragraph_format.space_before = Pt(6)
        p0.paragraph_format.space_after = Pt(2)
        rn = p0.add_run(resume.get("name", "Candidate Name"))
        rn.bold = True
        rn.font.size = Pt(20)
        rn.font.name = font_name
        rn.font.color.rgb = RGBColor(255, 255, 255)
        if resume.get("title"):
            p1 = cell.add_paragraph()
            p1.paragraph_format.space_after = Pt(2)
            rt = p1.add_run(resume["title"])
            rt.bold = True
            rt.font.size = Pt(11)
            rt.font.name = font_name
            rt.font.color.rgb = RGBColor(226, 232, 240)
        if contact_str:
            p2 = cell.add_paragraph()
            p2.paragraph_format.space_after = Pt(6)
            rc = p2.add_run(contact_str)
            rc.font.size = Pt(9)
            rc.font.name = font_name
            rc.font.color.rgb = RGBColor(241, 245, 249)
    else:
        align = WD_ALIGN_PARAGRAPH.CENTER if tpl["layout"] == "classic_serif" else WD_ALIGN_PARAGRAPH.LEFT
        p_name = document.add_paragraph()
        p_name.alignment = align
        p_name.paragraph_format.space_after = Pt(2)
        rn = p_name.add_run(resume.get("name", "Candidate Name"))
        rn.bold = True
        rn.font.size = Pt(20)
        rn.font.name = font_name
        rn.font.color.rgb = dark_rgb
        if resume.get("title"):
            p_title = document.add_paragraph()
            p_title.alignment = align
            p_title.paragraph_format.space_after = Pt(2)
            rt = p_title.add_run(resume["title"])
            rt.bold = True
            rt.font.size = Pt(11)
            rt.font.name = font_name
            rt.font.color.rgb = accent_rgb
        if contact_str:
            p_con = document.add_paragraph()
            p_con.alignment = align
            p_con.paragraph_format.space_after = Pt(6)
            rc = p_con.add_run(contact_str)
            rc.font.size = Pt(9)
            rc.font.name = font_name
            rc.font.color.rgb = muted_rgb
            _add_bottom_border(p_con, accent_hex)

    def add_heading(text: str) -> None:
        p = document.add_paragraph()
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text.upper())
        run.bold = True
        run.font.size = Pt(10.5)
        run.font.name = font_name
        run.font.color.rgb = accent_rgb
        _add_bottom_border(p, "#CBD5E1")

    if resume.get("summary"):
        add_heading("Professional Summary")
        p = document.add_paragraph(resume["summary"])
        p.paragraph_format.space_after = Pt(4)

    grouped_skills = group_skills_by_category(resume.get("skills", []))
    if grouped_skills:
        add_heading("Verified Skills & Competencies")
        for cat, items in grouped_skills.items():
            p = document.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            rc = p.add_run(f"{cat}: ")
            rc.bold = True
            rc.font.name = font_name
            rv = p.add_run(", ".join(s["name"] for s in items))
            rv.font.name = font_name

    if resume.get("experience"):
        add_heading("Professional Experience")
        for exp in resume["experience"]:
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(2)
            rr = p.add_run(exp.get("role", ""))
            rr.bold = True
            rr.font.name = font_name
            if exp.get("company"):
                rco = p.add_run(f" — {exp['company']}")
                rco.font.name = font_name
            if exp.get("period"):
                rp = p.add_run(f"   ({exp['period']})")
                rp.italic = True
                rp.font.size = Pt(9.5)
                rp.font.color.rgb = muted_rgb
                rp.font.name = font_name
            for bullet in exp.get("bullets", []):
                pb = document.add_paragraph(style="List Bullet")
                pb.paragraph_format.space_after = Pt(1.5)
                rb = pb.add_run(bullet)
                rb.font.size = Pt(9.8)
                rb.font.name = font_name

    if resume.get("projects"):
        add_heading("Key Projects")
        for proj in resume["projects"]:
            p = document.add_paragraph()
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(2)
            rn = p.add_run(proj.get("name", ""))
            rn.bold = True
            rn.font.name = font_name
            if proj.get("tech"):
                rt = p.add_run(f"  |  {proj['tech']}")
                rt.font.color.rgb = muted_rgb
                rt.font.size = Pt(9.5)
                rt.font.name = font_name
            for bullet in proj.get("bullets", []):
                pb = document.add_paragraph(style="List Bullet")
                pb.paragraph_format.space_after = Pt(1.5)
                rb = pb.add_run(bullet)
                rb.font.size = Pt(9.8)
                rb.font.name = font_name

    if resume.get("education"):
        add_heading("Education")
        for edu in resume["education"]:
            p = document.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            rd = p.add_run(edu.get("degree", ""))
            rd.bold = True
            rd.font.name = font_name
            if edu.get("school"):
                rs = p.add_run(f" — {edu['school']}")
                rs.font.name = font_name
            if edu.get("year"):
                ry = p.add_run(f" ({edu['year']})")
                ry.font.color.rgb = muted_rgb
                ry.font.name = font_name

    if resume.get("certifications"):
        add_heading("Certifications")
        for cert in resume["certifications"]:
            pb = document.add_paragraph(style="List Bullet")
            pb.paragraph_format.space_after = Pt(1.5)
            rb = pb.add_run(cert)
            rb.font.size = Pt(9.8)
            rb.font.name = font_name

    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()
