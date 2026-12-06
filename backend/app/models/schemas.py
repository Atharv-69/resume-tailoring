"""
Pydantic models / schemas for AI Resume Tailor.
"""
from __future__ import annotations
from typing import Optional
from pydantic import BaseModel, Field


# ── Candidate information extracted from resume ──────────────────────────────

class CandidateInfo(BaseModel):
    name: str = ""
    email: str = ""
    phone: str = ""
    location: str = ""
    linkedin: str = ""
    github: str = ""
    portfolio: str = ""


# ── Job metadata extracted from JD ──────────────────────────────────────────

class JobInfo(BaseModel):
    title: str = ""
    company: str = ""


# ── Match analysis produced by AI ────────────────────────────────────────────

class MatchAnalysis(BaseModel):
    matched_skills: list[str] = Field(default_factory=list)
    unsupported_requirements: list[str] = Field(default_factory=list)
    relevant_experience: list[str] = Field(default_factory=list)
    alignment_score: int = 0  # 0–100


# ── Resume sections ──────────────────────────────────────────────────────────

class EducationEntry(BaseModel):
    degree: str = ""
    institution: str = ""
    year: str = ""
    details: str = ""


class ExperienceEntry(BaseModel):
    title: str = ""
    company: str = ""
    dates: str = ""
    bullets: list[str] = Field(default_factory=list)


class ProjectEntry(BaseModel):
    name: str = ""
    description: str = ""
    bullets: list[str] = Field(default_factory=list)
    technologies: list[str] = Field(default_factory=list)


class SkillsSection(BaseModel):
    technical: list[str] = Field(default_factory=list)
    other: list[str] = Field(default_factory=list)


class ResumeData(BaseModel):
    summary: str = ""
    education: list[EducationEntry] = Field(default_factory=list)
    experience: list[ExperienceEntry] = Field(default_factory=list)
    projects: list[ProjectEntry] = Field(default_factory=list)
    skills: SkillsSection = Field(default_factory=SkillsSection)
    certifications: list[str] = Field(default_factory=list)


# ── Optimization summary ──────────────────────────────────────────────────────

class OptimizationSummary(BaseModel):
    ats_alignment: int = 0  # 0–100
    matched_skills: list[str] = Field(default_factory=list)
    relevant_experience_emphasized: list[str] = Field(default_factory=list)
    not_included_unsupported: list[str] = Field(default_factory=list)


# ── Top-level AI response ─────────────────────────────────────────────────────

class TailoredResult(BaseModel):
    candidate: CandidateInfo = Field(default_factory=CandidateInfo)
    job: JobInfo = Field(default_factory=JobInfo)
    match_analysis: MatchAnalysis = Field(default_factory=MatchAnalysis)
    resume: ResumeData = Field(default_factory=ResumeData)
    cover_letter: str = ""
    optimization_summary: OptimizationSummary = Field(
        default_factory=OptimizationSummary
    )


# ── API response returned to the frontend ─────────────────────────────────────

class TailorResponse(BaseModel):
    resume_docx_b64: str
    resume_pdf_b64: str
    cover_letter_docx_b64: str
    cover_letter_pdf_b64: str
    preview_resume: str       # Plain-text preview of the resume
    preview_cover_letter: str
    optimization_summary: OptimizationSummary
    candidate_name: str
    job_title: str
    company: str
    template_used: str = "default"


class ErrorResponse(BaseModel):
    detail: str
    code: Optional[str] = None
