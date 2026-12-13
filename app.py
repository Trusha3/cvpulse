"""
CVPulse — AI Resume Enhancer & Skill Studio (`D:\\CVPulse\\app.py`)
Run with: python app.py
"""

from __future__ import annotations

import io
import os
import re
import threading
import webbrowser

from flask import Flask, jsonify, render_template, request, send_file

from engine import (
    JOB_PROFILES,
    SKILL_CATEGORIES,
    TEMPLATES,
    analyze_job_match,
    default_resume,
    enhance_resume_with_prompt,
    generate_docx_bytes,
    generate_pdf_bytes,
    group_skills_by_category,
    normalize_skills,
    parse_resume_file,
)

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 12 * 1024 * 1024  # 12 MB


def _safe_filename(name: str, ext: str) -> str:
    slug = re.sub(r"[^A-Za-z0-9_-]+", "_", (name or "Resume").strip()).strip("_") or "Resume"
    return f"{slug}_Enhanced_CVPulse.{ext}"


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/api/bootstrap")
def bootstrap():
    sample = default_resume()
    analysis = analyze_job_match(sample, "software_engineer", "")
    return jsonify({
        "templates": TEMPLATES,
        "job_profiles": JOB_PROFILES,
        "skill_categories": list(SKILL_CATEGORIES.keys()),
        "resume": sample,
        "analysis": analysis,
    })


@app.post("/api/upload")
def upload_resume():
    if "file" not in request.files:
        return jsonify({"error": "No file provided."}), 400
    f = request.files["file"]
    if not f.filename:
        return jsonify({"error": "Empty filename."}), 400

    ext = (f.filename.rsplit(".", 1)[-1] if "." in f.filename else "").lower()
    if ext not in {"pdf", "docx", "txt", "md"}:
        return jsonify({"error": "Unsupported file type. Upload PDF, DOCX, TXT, or MD."}), 400

    try:
        parsed = parse_resume_file(f.filename, f.read())
    except Exception as exc:
        return jsonify({"error": f"Could not parse file: {exc}"}), 400

    job_profile_id = request.form.get("job_profile_id", "software_engineer")
    job_description = request.form.get("job_description", "")
    analysis = analyze_job_match(parsed, job_profile_id, job_description)
    return jsonify({"filename": f.filename, "resume": parsed, "analysis": analysis})


@app.post("/api/upload-and-enhance")
def upload_and_enhance():
    """Single-step endpoint: upload PDF/DOCX/TXT + prompt -> enhance CV & improve skills."""
    if "file" not in request.files:
        return jsonify({"error": "No file provided."}), 400
    f = request.files["file"]
    if not f.filename:
        return jsonify({"error": "Empty filename."}), 400

    ext = (f.filename.rsplit(".", 1)[-1] if "." in f.filename else "").lower()
    if ext not in {"pdf", "docx", "txt", "md"}:
        return jsonify({"error": "Unsupported file type. Upload PDF, DOCX, TXT, or MD."}), 400

    try:
        parsed = parse_resume_file(f.filename, f.read())
    except Exception as exc:
        return jsonify({"error": f"Could not parse file: {exc}"}), 400

    prompt = request.form.get("prompt", "")
    job_profile_id = request.form.get("job_profile_id", "software_engineer")
    job_description = request.form.get("job_description", "")
    api_key = request.form.get("api_key", "")

    result = enhance_resume_with_prompt(
        resume=parsed,
        prompt=prompt,
        job_profile_id=job_profile_id,
        job_description=job_description,
        api_key=api_key,
    )
    result["filename"] = f.filename
    return jsonify(result)


@app.post("/api/analyze")
def analyze():
    payload = request.get_json(silent=True) or {}
    resume = payload.get("resume") or default_resume()
    job_profile_id = payload.get("job_profile_id", "software_engineer")
    job_description = payload.get("job_description", "")
    return jsonify({"analysis": analyze_job_match(resume, job_profile_id, job_description)})


@app.post("/api/enhance")
def enhance():
    payload = request.get_json(silent=True) or {}
    resume = payload.get("resume") or default_resume()
    result = enhance_resume_with_prompt(
        resume=resume,
        prompt=payload.get("prompt", ""),
        job_profile_id=payload.get("job_profile_id", "software_engineer"),
        job_description=payload.get("job_description", ""),
        api_key=payload.get("api_key", ""),
    )
    return jsonify(result)


@app.post("/api/skills/organize")
def organize_skills():
    payload = request.get_json(silent=True) or {}
    skills = normalize_skills(payload.get("skills", []))
    return jsonify({"skills": skills, "grouped": group_skills_by_category(skills)})


@app.post("/api/export/pdf")
def export_pdf():
    payload = request.get_json(silent=True) or {}
    resume = payload.get("resume") or default_resume()
    pdf_bytes = generate_pdf_bytes(
        resume,
        template_id=payload.get("template_id", "tech_minimal"),
        accent_override=payload.get("accent", ""),
    )
    return send_file(
        io.BytesIO(pdf_bytes),
        mimetype="application/pdf",
        as_attachment=True,
        download_name=_safe_filename(resume.get("name", "Resume"), "pdf"),
    )


@app.post("/api/export/docx")
def export_docx():
    payload = request.get_json(silent=True) or {}
    resume = payload.get("resume") or default_resume()
    docx_bytes = generate_docx_bytes(
        resume,
        template_id=payload.get("template_id", "tech_minimal"),
        accent_override=payload.get("accent", ""),
    )
    return send_file(
        io.BytesIO(docx_bytes),
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        as_attachment=True,
        download_name=_safe_filename(resume.get("name", "Resume"), "docx"),
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5055"))
    url = f"http://127.0.0.1:{port}"
    if os.environ.get("CVPULSE_NO_BROWSER") != "1":
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    print(f"CVPulse running at {url}")
    app.run(host="127.0.0.1", port=port, debug=False)
