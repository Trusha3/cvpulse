"""Comprehensive factual-accuracy and end-to-end tests for D:\\CVPulse."""

from __future__ import annotations

import io
import unittest

from app import app
from engine import TEMPLATES, default_resume, generate_pdf_bytes


class TestCVPulseAccuracy(unittest.TestCase):
    def setUp(self) -> None:
        self.client = app.test_client()

    def test_aarav_mehta_no_fabrication_and_factual_enhancement(self) -> None:
        aarav = default_resume()
        orig_skill_names = {s["name"] for s in aarav["skills"]}
        orig_companies = [e["company"] for e in aarav["experience"]]
        orig_periods = [e["period"] for e in aarav["experience"]]
        orig_edu = aarav["education"]

        res = self.client.post("/api/enhance", json={
            "resume": aarav,
            "prompt": "Tailor my resume for a Senior SWE + Cloud role with AWS, Kubernetes, Terraform, and Microservices.",
            "job_profile_id": "software_engineer",
            "job_description": "Seeking Senior Engineer with Python, AWS, Docker, Kubernetes, Terraform, PostgreSQL, and Microservices.",
        })
        self.assertEqual(res.status_code, 200)
        data = res.get_json()
        enh = data["resume"]

        # 1. Zero fabricated skills: enhanced skills MUST match verified original skills
        enh_skill_names = {s["name"] for s in enh["skills"]}
        self.assertEqual(enh_skill_names, orig_skill_names)

        # 2. Never insert AWS, Kubernetes, Terraform, Microservices into Aarav's work experience
        all_exp_text = " ".join(b for e in enh["experience"] for b in e["bullets"]).lower()
        for forbidden in ["aws", "kubernetes", "terraform", "microservices"]:
            self.assertNotIn(forbidden, all_exp_text, f"Fabricated {forbidden} found in work experience!")

        # 3. Companies, dates, education, and real metrics preserved accurately
        self.assertEqual([e["company"] for e in enh["experience"]], orig_companies)
        self.assertEqual([e["period"] for e in enh["experience"]], orig_periods)
        self.assertEqual(enh["education"], orig_edu)
        self.assertIn("40K+", all_exp_text.upper() if False else " ".join(b for e in enh["experience"] for b in e["bullets"]))
        self.assertIn("35%", all_exp_text)

        # 4. Summary grounded in actual verified education, skills, and experience
        summary_low = enh["summary"].lower()
        self.assertIn("python", summary_low)
        self.assertIn("finstack labs", summary_low)
        self.assertIn("b.tech", summary_low)

        # 5. Weak verbs upgraded cleanly without losing meaning
        for e in enh["experience"]:
            for b in e["bullets"]:
                self.assertFalse(b.lower().startswith("worked on "))
                self.assertFalse(b.lower().startswith("helped "))
                self.assertFalse(b.lower().startswith("responsible for "))

        # 6. Transparent Match Score & 3-way skill separation
        analysis = data["analysis"]
        self.assertIn("matched_skills", analysis)
        self.assertIn("partially_matched_skills", analysis)
        self.assertIn("missing_skills", analysis)
        self.assertIn("recommended_skills", analysis)
        self.assertIn("skills_to_learn", analysis)
        self.assertIn("score_breakdown", analysis)
        self.assertEqual(len(analysis["score_breakdown"]["components"]), 4)
        # Missing/unverified skills must NOT be in matched_skills
        self.assertNotIn("AWS", analysis["matched_skills"])
        self.assertNotIn("Kubernetes", analysis["matched_skills"])
        self.assertNotIn("Terraform", analysis["matched_skills"])
        self.assertIn("AWS", [p["name"] for p in analysis["partially_matched_skills"]])
        self.assertIn("Kubernetes", analysis["missing_skills"] + [p["name"] for p in analysis["partially_matched_skills"]])

    def test_upload_pdf_and_export_all_templates(self) -> None:
        aarav = default_resume()
        pdf_bytes = generate_pdf_bytes(aarav, template_id="tech_minimal")

        up = self.client.post(
            "/api/upload-and-enhance",
            data={
                "file": (io.BytesIO(pdf_bytes), "aarav_mehta.pdf"),
                "prompt": "Optimize for ATS readability and clean engineering phrasing.",
                "job_profile_id": "software_engineer",
            },
            content_type="multipart/form-data",
        )
        self.assertEqual(up.status_code, 200)
        up_data = up.get_json()
        self.assertEqual(up_data["resume"]["name"], "Aarav Mehta")

        for tpl_id in TEMPLATES:
            p = self.client.post("/api/export/pdf", json={"resume": up_data["resume"], "template_id": tpl_id})
            self.assertEqual(p.status_code, 200)
            self.assertTrue(p.data.startswith(b"%PDF"))

            d = self.client.post("/api/export/docx", json={"resume": up_data["resume"], "template_id": tpl_id})
            self.assertEqual(d.status_code, 200)
            self.assertTrue(d.data.startswith(b"PK"))


if __name__ == "__main__":
    unittest.main()
