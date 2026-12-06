"""End-to-end pipeline test without AI API key."""
import sys, base64
sys.path.insert(0, '.')
from unittest.mock import patch

from app.models.schemas import (
    TailoredResult, CandidateInfo, JobInfo, MatchAnalysis,
    ResumeData, EducationEntry, ExperienceEntry, ProjectEntry,
    SkillsSection, OptimizationSummary
)

mock_result = TailoredResult(
    candidate=CandidateInfo(
        name='Alex Johnson', email='alex@email.com',
        phone='+1-415-555-0123', location='San Francisco, CA',
        github='github.com/alexj'
    ),
    job=JobInfo(title='Senior ML Engineer', company='TechCorp AI'),
    match_analysis=MatchAnalysis(
        matched_skills=['Python', 'PyTorch', 'FastAPI', 'Docker'],
        unsupported_requirements=['Kubernetes'],
        alignment_score=85
    ),
    resume=ResumeData(
        summary='Experienced ML Engineer specializing in LLM fine-tuning and production ML systems.',
        education=[EducationEntry(
            degree='M.S. Machine Learning',
            institution='Carnegie Mellon University',
            year='2022'
        )],
        experience=[ExperienceEntry(
            title='ML Research Engineer',
            company='Meta AI',
            dates='2022 - Present',
            bullets=[
                'Fine-tuned LLaMA models on domain-specific datasets using PyTorch',
                'Built real-time inference API with FastAPI achieving 50ms response time',
            ]
        )],
        projects=[ProjectEntry(
            name='LLM Resume Analyzer',
            description='NLP extraction tool',
            bullets=['Achieved 96% accuracy on field extraction'],
            technologies=['Python', 'FastAPI']
        )],
        skills=SkillsSection(
            technical=['Python', 'PyTorch', 'FastAPI', 'Docker', 'SQL']
        )
    ),
    cover_letter=(
        'Dear Hiring Manager at TechCorp AI,\n\n'
        'I am excited to apply for the Senior ML Engineer position.\n\n'
        'With 3+ years building production ML systems at Meta AI, I have deep '
        'experience in LLM fine-tuning using PyTorch and production API development '
        'with FastAPI.\n\n'
        'My work on LLaMA fine-tuning directly aligns with your requirements.\n\n'
        'Sincerely,\nAlex Johnson'
    ),
    optimization_summary=OptimizationSummary(
        ats_alignment=85,
        matched_skills=['Python', 'PyTorch', 'FastAPI', 'Docker'],
        relevant_experience_emphasized=['LLM fine-tuning', 'API development'],
        not_included_unsupported=['Kubernetes']
    )
)

from app.services.resume_generator import generate_resume_docx, generate_resume_pdf, generate_resume_text
from app.services.cover_letter_generator import generate_cover_letter_docx, generate_cover_letter_pdf

r_docx = generate_resume_docx(mock_result)
r_pdf = generate_resume_pdf(mock_result)
preview = generate_resume_text(mock_result)
cl_docx = generate_cover_letter_docx(mock_result)
cl_pdf = generate_cover_letter_pdf(mock_result)

assert len(r_docx) > 5000, "Resume DOCX too small"
assert len(r_pdf) > 1000, "Resume PDF too small"
assert len(preview) > 200, "Preview too small"
assert len(cl_docx) > 5000, "Cover letter DOCX too small"
assert len(cl_pdf) > 1000, "Cover letter PDF too small"

# Verify base64 encoding works
r_pdf_b64 = base64.b64encode(r_pdf).decode()
decoded = base64.b64decode(r_pdf_b64)
assert decoded == r_pdf, "Base64 round-trip failed"

print("Resume DOCX:", len(r_docx), "bytes - PASS")
print("Resume PDF:", len(r_pdf), "bytes - PASS")
print("Preview:", len(preview), "chars - PASS")
print("Cover DOCX:", len(cl_docx), "bytes - PASS")
print("Cover PDF:", len(cl_pdf), "bytes - PASS")
print("Base64 round-trip - PASS")
print("")
print("ALL TESTS PASSED")
