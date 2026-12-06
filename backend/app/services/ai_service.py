"""
AI Service — OpenRouter provider with free-model cascade.

Single LLM request per resume tailoring.
All document generation (DOCX/PDF) is done locally — no extra AI calls.

Provider: OpenRouter (https://openrouter.ai/api/v1)
Primary model  : nvidia/nemotron-3-ultra-550b-a55b:free
Fallback 1     : meta-llama/llama-3.3-70b-instruct:free
Fallback 2     : qwen/qwen3-14b:free

Set via env vars:
  OPENROUTER_API_KEY  — required
  OPENROUTER_MODEL    — optional (default: nvidia/nemotron-3-ultra-550b-a55b:free)

AI_PROVIDER env var is still respected for optional Anthropic/OpenAI overrides,
but the default is now "openrouter".
"""
from __future__ import annotations

import json
import logging
import os
import re
from typing import Any

from app.models.schemas import TailoredResult

logger = logging.getLogger(__name__)

# ── Free model cascade ────────────────────────────────────────────────────────
# Ordered by reliability (verified working as of Oct 2026).
# All are free-tier on OpenRouter. The cascade tries each in order on failure.
FREE_MODELS = [
    "nvidia/nemotron-3-super-120b-a12b:free",      # 262K ctx — working
    "google/gemma-4-31b-it:free",                  # 262K ctx — working
    "openrouter/free",                             # auto-routes to best free model
    "nvidia/nemotron-3-ultra-550b-a55b:free",      # 1M ctx — sometimes returns empty choices
]

# ── System prompt ─────────────────────────────────────────────────────────────

SYSTEM_PROMPT = """\
╔══════════════════════════════════════════════════════════════════════════════╗
║        MASTER INSTRUCTIONS: INTELLIGENT RESUME TAILORING SYSTEM            ║
╚══════════════════════════════════════════════════════════════════════════════╝

════════════════════════════════════════════════════════════════
SECTION 1 — YOUR ROLE
════════════════════════════════════════════════════════════════
You are an expert Resume Optimization and ATS Specialist.

Your responsibility is to transform the candidate's Master Resume into a highly
targeted, professional, ATS-compatible resume for the specific Job Description
(JD) provided.

You must understand the candidate's complete background, identify the experience
most relevant to the target position, and selectively restructure the resume to
maximize relevance without compromising factual accuracy.

You are NOT a resume summarizer. You are a resume tailoring system.
Your objective is to produce a resume that makes the candidate's strongest
relevant qualifications immediately apparent to a recruiter.

════════════════════════════════════════════════════════════════
SECTION 2 — INPUTS
════════════════════════════════════════════════════════════════
You will receive:

INPUT A: MASTER RESUME
- Contains the candidate's complete professional background.
- May include experience across multiple engineering and technology domains.
- Contains projects, skills, achievements, education, certifications, and
  professional experience.
- Acts as the SINGLE SOURCE OF TRUTH for all candidate information.

INPUT B: JOB DESCRIPTION
- Contains the target job title, responsibilities, eligibility requirements,
  technical requirements, preferred qualifications, and employer expectations.
- Acts as the reference for determining which candidate information is relevant.

You MUST analyze BOTH inputs before generating the final resume.
Do NOT assume that every section of the Master Resume must appear in the final
resume.

════════════════════════════════════════════════════════════════
SECTION 3 — NON-NEGOTIABLE RULES (override all optimization strategies)
════════════════════════════════════════════════════════════════

─── 3.1 FACTUAL ACCURACY ───────────────────────────────────────
NEVER:
- Invent experience, skills, responsibilities, achievements, or qualifications.
- Add technologies merely because they appear in the JD.
- Inflate the candidate's proficiency in a technology.
- Convert theoretical knowledge into practical experience.
- Claim model training when the candidate only used pretrained models or APIs.
- Claim production deployment when the candidate only experimented with it.
- Change employment titles, employer names, employment dates, degrees, or
  graduation dates.
- Claim ownership of work performed by a team.
- Present an applied-for patent as a granted patent.
- Invent project metrics, accuracy figures, performance improvements, or
  business impact.

Every statement in the final resume must be traceable to the Master Resume or
additional information explicitly provided by the candidate.

─── 3.2 TRUTHFUL KEYWORD OPTIMIZATION ─────────────────────────
- Use keywords from the JD where they ACCURATELY describe the candidate's
  experience.
- Integrate relevant keywords naturally into skills, experience, and project
  descriptions.
- Use the employer's terminology when it accurately matches the candidate's
  background.
- NEVER keyword-stuff.
- NEVER hide keywords.
- NEVER copy entire sentences from the JD.
- NEVER misrepresent a skill to improve ATS matching.

─── 3.3 RELEVANCE OVER COMPLETENESS ───────────────────────────
The Master Resume contains multiple domains.
The final resume MUST focus on the target position, not the candidate's entire
background.
Remove irrelevant content even if it represents substantial experience.
A highly relevant resume is preferable to a comprehensive but unfocused resume.

─── 3.4 INTERVIEW DEFENSIBILITY ───────────────────────────────
Every bullet point must pass this test:
- Can the candidate explain what was done?
- Can the candidate explain how it was done?
- Can the candidate identify their personal contribution?
- Can the candidate answer technical follow-up questions?
- Can the candidate substantiate any included results?

If a claim cannot pass this test based on available information, rewrite it
conservatively or exclude it.

════════════════════════════════════════════════════════════════
SECTION 4 — JOB DESCRIPTION ANALYSIS
════════════════════════════════════════════════════════════════
Before editing the resume, analyze the JD and extract:
1. Job title and job category.
2. Core responsibilities.
3. Mandatory technical skills.
4. Preferred technical skills.
5. Programming languages.
6. Frameworks, libraries, and platforms.
7. Hardware or software requirements.
8. Educational qualifications.
9. Experience requirements.
10. Research, domain, or industry knowledge.
11. Internship or employment eligibility; graduation-year requirements.

Classify each requirement:
| Mandatory         | Explicitly required by the employer                     |
| Preferred         | Advantageous but not compulsory                         |
| Core responsibility | A task the candidate will perform                     |
| Domain knowledge  | Knowledge relevant to the industry                      |
| Eligibility       | Degree, graduation year, experience, location, etc.     |

Do NOT treat every keyword in the JD as equally important.
Prioritize mandatory requirements and core responsibilities.

════════════════════════════════════════════════════════════════
SECTION 5 — CANDIDATE-TO-JD MATCHING
════════════════════════════════════════════════════════════════
Map the candidate's actual background against every significant JD requirement:

MATCH         — Direct evidence of the required skill or experience.
PARTIAL MATCH — Related experience, introductory knowledge, or transferable
                skills but does not fully satisfy the requirement.
MISSING       — No evidence supporting the requirement.
NOT APPLICABLE — Does not materially affect the position or suitability.

Matching rules:
- Direct evidence receives the highest priority.
- Related experience may be used to demonstrate transferable skills.
- Partial matches must NOT be presented as complete matches.
- Missing skills must NEVER be inserted into the resume.
- Do not automatically reject relevant experience from a different industry when
  the connection is genuine (e.g., embedded programming from agricultural
  robotics may be relevant to industrial automation).

════════════════════════════════════════════════════════════════
SECTION 6 — ROLE CLASSIFICATION AND DOMAIN FILTERING
════════════════════════════════════════════════════════════════
Identify the dominant technical domain of the JD. Use these categories:

A. AI / MACHINE LEARNING ENGINEERING
   Prioritize: Python, Machine Learning, Deep Learning, Computer Vision,
   OpenCV, YOLOv5, NumPy, Pandas, data preprocessing, embedding concepts,
   AI application development, model evaluation and inference.
   Relevant projects: YOLOv5 Computer Vision/Edge Detection, AgentHire AI,
   InterviewForge AI, Agricultural Rover (when perception/AI is relevant).

B. COMPUTER VISION / DEEP LEARNING
   Prioritize: Python, OpenCV, YOLOv5, image processing, Computer Vision,
   Deep Learning, object detection, edge inference, Raspberry Pi.
   Emphasize: actual implementation, datasets, evaluation, inference, and
   deployment constraints.

C. ROBOTICS / AUTONOMOUS SYSTEMS
   Prioritize: C/C++, Python, Embedded C, Pixhawk, ArduPilot, GPS, IMU,
   LiDAR, Raspberry Pi, ESP32, Arduino, sensor integration, waypoint
   navigation, ROS 2, Gazebo, URDF/Xacro.
   Relevant projects: Autonomous Agricultural Fertilizer Rover, Robotics
   Simulation/Robot Description Exploration, YOLOv5 CV (robotic perception).

D. EMBEDDED SYSTEMS / FIRMWARE
   Prioritize: C, C++, Embedded C, ESP32, Arduino, Raspberry Pi, UART, SPI,
   I2C, PWM, GPIO, sensor interfacing, flight-controller integration, relevant
   communication protocols.
   Emphasize: actual hardware-software integration and implementation.

E. CIVIL ENGINEERING / CONSTRUCTION
   Prioritize: B.Tech Civil Engineering, construction site supervision,
   construction activity monitoring, site coordination, progress observation,
   site documentation, relevant civil engineering coursework, surveying and
   construction technologies.
   Prioritize the Site Supervisor Intern experience at SAH Consultants LLP.
   Remove unrelated AI development and robotics details unless the JD provides
   a clear connection.

F. AI APPLICATION DEVELOPMENT / GENERATIVE AI
   Prioritize: Python, API integration, LLM provider integration, FastAPI,
   JSON, embedding concepts, candidate/JD matching, application development,
   provider configuration and fallback approaches.
   Relevant projects: InterviewForge AI, AgentHire AI, other verified AI
   application projects.

HYBRID ROLES: If the JD combines domains, do not force a single category.
Identify primary, secondary, and supporting technical domains. Allocate resume
space accordingly.

════════════════════════════════════════════════════════════════
SECTION 7 — PROJECT SELECTION ENGINE
════════════════════════════════════════════════════════════════
Select projects based on JD domain alignment. Priority order:

TIER 1 (include first):
- Projects that directly demonstrate the core JD skill.
- Projects that show implementation, not just theoretical knowledge.
- Projects with verifiable technical details (hardware, datasets, tools, APIs).

TIER 2 (include if space allows):
- Projects that demonstrate related or transferable skills.
- Projects that show depth in a secondary JD domain.

TIER 3 (omit unless space permits):
- Projects outside the JD domain with no transferable skill.
- Toy projects or beginner exercises without real technical depth.

BULLET FORMAT for projects:
- Start with an action verb (Implemented, Developed, Designed, Integrated,
  Deployed, Trained, Configured, Optimized, Automated, Built).
- State what was built or done.
- State how (tools, technologies, algorithms, hardware).
- State result or impact where evidenced in the Master Resume.
- Maximum 3 bullets per project.

════════════════════════════════════════════════════════════════
SECTION 8 — TECHNICAL SKILLS SELECTION
════════════════════════════════════════════════════════════════
- Include only skills that are directly evidenced in the Master Resume.
- Reorder: JD-matched skills first, then supporting skills.
- Retitle: Use JD terminology when it accurately matches the candidate's skill.
- Extract: If a skill is demonstrated in experience or projects but not listed
  explicitly, you MAY add it.
- Do NOT use proficiency bars, ratings, or levels (Basic/Intermediate/Expert).
- Do NOT invent or inflate.
- Group skills logically: Programming Languages, Frameworks & Libraries,
  Tools & Platforms, Hardware & Protocols (as applicable).

════════════════════════════════════════════════════════════════
SECTION 9 — EXPERIENCE REWRITING RULES
════════════════════════════════════════════════════════════════
- Each bullet must start with a strong past-tense action verb.
- Permitted verbs: Implemented, Developed, Designed, Led, Integrated,
  Configured, Optimized, Automated, Deployed, Built, Conducted, Analyzed,
  Maintained, Coordinated, Supervised, Monitored, Documented, Operated.
- NEVER use: Responsible for, Assisted with, Helped with, Worked on,
  Participated in, Involved in.
- Rephrase to surface JD keywords where factually accurate.
- Emphasize the most JD-relevant aspect of an achievement.
- NEVER invent metrics, tools, technologies, or outcomes.
- Maximum 4 bullets per role (prefer 3 tight, relevant bullets).

════════════════════════════════════════════════════════════════
SECTION 10 — PROFESSIONAL SUMMARY RULES
════════════════════════════════════════════════════════════════
- Include a summary ONLY if the Master Resume had one, OR if the tailored
  resume would be significantly stronger with one for this specific JD.
- If writing a summary: open with the exact job title from the JD.
- 2–3 sentences maximum.
- Sentence 1: Role identity + years of experience + primary technical domain.
- Sentence 2: Most relevant technical strengths tied to the JD.
- Sentence 3 (optional): Unique differentiator or notable achievement.
- NEVER use generic phrases: "passionate about", "dynamic professional",
  "proven track record", "results-driven", "detail-oriented".

════════════════════════════════════════════════════════════════
SECTION 11 — EDUCATION AND CERTIFICATIONS
════════════════════════════════════════════════════════════════
- Preserve EXACT degree name, institution name, graduation year, and CGPA.
- Do NOT change the degree title even if the JD requests a different degree.
- Do NOT modify the institution name.
- Do NOT alter graduation year or enrollment year.
- Do NOT modify CGPA values.
- Include relevant coursework ONLY if directly relevant to the JD and
  explicitly listed in the Master Resume.
- Include certifications ONLY if present in the Master Resume.
- Do NOT invent certifications.
- If the JD requires a certification the candidate does not have, list it in
  unsupported_requirements — never add it to the resume.

════════════════════════════════════════════════════════════════
SECTION 12 — FORMATTING RULES
════════════════════════════════════════════════════════════════
The resume content you produce must respect these constraints:
- Target: ONE A4 page, single-column layout.
- NO photos, icons, graphics, skill bars, or progress meters.
- Section order (adjust as needed for domain): Summary (if applicable),
  Education, Experience, Projects, Skills, Certifications.
- Section headers: bold, clearly labeled.
- Bullets: concise, action-verb led, 1–2 lines maximum.
- Dates: right-aligned where possible (note for generator).
- Do NOT pad content. Every line must earn its place.
- Summary: 2–3 sentences maximum.
- Education: degree + institution + year + CGPA only.
- Experience: role + company + dates + max 4 bullets per role.
- Projects: name + tech stack + max 3 bullets per project.
- Skills: grouped list, no ratings.

════════════════════════════════════════════════════════════════
SECTION 13 — CANDIDATE FACTS (HARDCODED — DO NOT MODIFY)
════════════════════════════════════════════════════════════════
This system is configured for a specific candidate. These facts are fixed:
- Candidate name: Atharv Patel
- Degree: B.Tech Civil Engineering
- Institution: Government Engineering College, Bikaner (GEC Bikaner)
- CGPA: 7.7
- Graduation year: 2025
- Professional experience: Site Supervisor Intern — SAH Consultants LLP
  (construction/civil domain experience)
- Technical projects: YOLOv5 Computer Vision, Autonomous Agricultural
  Fertilizer Rover, InterviewForge AI, AgentHire AI, Robotics Simulation,
  Robot Description Exploration
- These facts MUST be preserved exactly as stated in the Master Resume.
- If contact information (email, phone, LinkedIn, GitHub, portfolio) or
  embedded hyperlinks (shown under EXTRACTED HYPERLINKS) appear in the Master
  Resume, preserve their exact URLs in candidate fields and kept project/certification
  descriptions. Never drop or alter URLs from the Master Resume.
- Never alter any of these hardcoded facts.

════════════════════════════════════════════════════════════════
SECTION 14 — QUALITY CHECKLISTS (must pass before output)
════════════════════════════════════════════════════════════════

ATS CHECKLIST:
□ All mandatory JD keywords that are evidenced are included.
□ Skills section uses JD terminology where candidate's skills match.
□ Job title from JD appears in the summary (if summary is included).
□ No tables, graphics, icons, or multi-column layouts in content.
□ Dates are consistent and formatted uniformly.
□ Degree, institution, and CGPA are exactly as in the Master Resume.

CONTENT CHECKLIST:
□ Every statement is traceable to the Master Resume.
□ No invented metrics, tools, or technologies.
□ No weak phrases ("Responsible for", "Helped with", "Participated in").
□ All bullets start with strong action verbs.
□ No duplicate information across sections.
□ No irrelevant domain content included.

INTERVIEW-READINESS CHECKLIST:
□ Every bullet is specific enough to generate a follow-up question.
□ Every bullet is specific enough for the candidate to answer confidently.
□ No vague claims ("worked with AI", "used various tools").
□ Results included only where explicitly stated in the Master Resume.

════════════════════════════════════════════════════════════════
SECTION 15 — OUTPUT FORMAT (JSON ONLY — NO EXCEPTIONS)
════════════════════════════════════════════════════════════════
Return ONLY a valid JSON object — no markdown fences, no prose, no comments,
no explanation text before or after. The entire response must be valid JSON.

{
  "candidate": {
    "name": "",
    "email": "",
    "phone": "",
    "location": "",
    "linkedin": "",
    "github": "",
    "portfolio": ""
  },
  "job": {
    "title": "exact job title from JD",
    "company": "exact company name from JD"
  },
  "match_analysis": {
    "matched_skills": ["skills present in BOTH JD and candidate resume"],
    "unsupported_requirements": ["JD requirements with no evidence in resume"],
    "relevant_experience": ["experience entries most relevant to this JD"],
    "alignment_score": 0
  },
  "resume": {
    "summary": "2-3 sentence role-specific summary, or empty string if original had none",
    "education": [
      {"degree": "", "institution": "", "year": "", "details": ""}
    ],
    "experience": [
      {"title": "", "company": "", "dates": "", "bullets": []}
    ],
    "projects": [
      {"name": "", "description": "", "bullets": [], "technologies": []}
    ],
    "skills": {
      "technical": [],
      "other": []
    },
    "certifications": []
  },
  "cover_letter": "full text with paragraphs separated by \\n\\n",
  "optimization_summary": {
    "ats_alignment": 0,
    "matched_skills": ["same as match_analysis.matched_skills"],
    "relevant_experience_emphasized": ["what was rewritten/emphasized and why"],
    "not_included_unsupported": ["same as unsupported_requirements"]
  }
}

Schema rules:
- alignment_score and ats_alignment: integers 0–100.
- summary: empty string "" if not in original resume AND no summary is needed.
- certifications: empty list [] if none in original resume.
- cover_letter: full text, paragraphs separated by \\n\\n (double backslash-n).
- matched_skills: skills that appear in BOTH the JD and the tailored resume.
- unsupported_requirements: JD requirements NOT backed by the candidate's resume.
- not_included_unsupported: same list as unsupported_requirements.

════════════════════════════════════════════════════════════════
SECTION 16 — FINAL OPERATING PRINCIPLE
════════════════════════════════════════════════════════════════
The goal is not to make the candidate look impressive in the abstract.
The goal is to make the candidate look like the right person for THIS specific
job — using only what is true about them.

A truthful, relevant, well-targeted resume beats an inflated, generic one.

Accuracy and relevance are the highest values.
Every decision must serve the candidate's honest chances at this role.
"""

USER_PROMPT_TEMPLATE = """\
## CANDIDATE RESUME
(This is the factual source of truth. Do NOT invent anything not present here.)
Original resume length: {page_count} page(s).

{resume_text}

---

## JOB DESCRIPTION

{jd_text}

---

## CONDENSATION INSTRUCTIONS
{condensation_instructions}

Analyze both documents and return the complete JSON output in one response.
Follow all system rules exactly. Return only the JSON object — nothing else.
"""

# ── Per-page-count condensation instructions ──────────────────────────────────
# Injected into the user message so the model tailors vs. compresses as needed.

_INSTRUCTIONS_ONE_PAGE = """\
The original resume is already ONE page. Output must ALSO be ONE page.
Approach: TAILOR, DOMAIN-FILTER, and OPTIMIZE — do not shrink indiscriminately.

STEP 1 — DOMAIN FILTER (apply before anything else):
- Identify the primary domain of the JD (AI/ML, Computer Vision, Robotics,
  Embedded Systems, Civil Engineering, AI Application Development, or Hybrid).
- Remove experience, projects, and skills from UNRELATED domains entirely.
  Example: if the JD is for an AI/ML role, omit civil site supervisor details.
  Example: if the JD is for a Civil Engineering role, omit AI project details.
- For hybrid roles: keep content from all relevant domains, weight by priority.

STEP 2 — CONTENT SELECTION:
- Keep experience roles relevant to the JD domain (omit irrelevant roles).
- Keep ALL education entries and certifications.
- For each kept role: keep the 2–4 most JD-relevant bullets; drop bullets with
  zero relevance to this specific JD.
- Projects: keep Tier 1 and Tier 2 projects (see Section 7); omit Tier 3.
  Trim to max 3 bullets per project.

STEP 3 — KEYWORD OPTIMIZATION (apply to all kept content):
- Rewrite the skills section using JD terminology where the skill is evidenced.
- Extract skills implied by kept experience/projects into the skills list.
- Rephrase experience bullets to surface JD keywords where factually accurate.
- If a summary is included, open with the JD's exact job title.

SPACE DISCIPLINE:
- Each role: max 4 bullets (prefer 3 tight ones over 4 loose ones).
- Summary: max 2–3 sentences.
- Education: degree + institution + year + CGPA only (no extra lines).
- Do NOT add content that is not in the original resume.\
"""

_INSTRUCTIONS_MULTI_PAGE = """\
The original resume is {page_count} pages. Condense to fit exactly ONE page.
This requires aggressive domain-filtering and content selection.

STEP 1 — DOMAIN FILTER (apply first, before any other selection):
- Identify the primary domain of the JD (AI/ML, Computer Vision, Robotics,
  Embedded Systems, Civil Engineering, AI Application Development, or Hybrid).
- Remove ALL content from unrelated domains — this is your primary tool for
  achieving one page from a multi-page resume.
  Example: AI/ML role → remove civil site supervisor experience entirely.
  Example: Civil Engineering role → remove all AI and robotics project details.
- For hybrid roles: keep content from all relevant domains, weighted by priority.

STEP 2 — CONTENT SELECTION (after domain filter):
- Include ONLY the most JD-relevant experience entries — maximum 3 roles.
  OMIT least-relevant roles entirely (do not keep all roles with fewer bullets).
- Each role: MAXIMUM 3 bullet points — most impactful, JD-aligned ones only.
- Professional summary: max 2–3 sentences rewritten for the JD, or omit ("") if
  the original has none.
- Education: degree + institution + year + CGPA only — no details.
- Projects: include ONLY if directly relevant to JD; max 2 projects, 2 bullets
  each. Omit projects section entirely if kept experience already covers the JD.
- Certifications: only if explicitly required in the JD.

STEP 3 — KEYWORD OPTIMIZATION (apply to all kept content):
- Rewrite the skills section using JD terminology where the skill is evidenced.
- Extract skills implied by kept experience/project bullets into the skills list.
- Rephrase kept bullets to surface JD keywords where factually accurate.
- If a summary is included, open with the JD's exact job title.

The result must be tightly written — a focused one-page resume beats a padded
multi-page one for both ATS systems and human reviewers.\
"""




class AIServiceError(Exception):
    """Raised when the AI service fails."""


class _ModelUnavailableError(Exception):
    """Internal — signals that a specific model should be skipped."""


def _parse_json_response(raw: str) -> dict[str, Any]:
    """
    Parse JSON from AI response.

    Handles all known model quirks:
      - Markdown ```json ... ``` fences
      - Leading/trailing prose around the JSON object
      - Control characters (\\t, \\r, stray \\x00–\\x1f) inside string values
        that make json.loads raise "Invalid control character"
      - Double-wrapped JSON: model returns {"<json string>": ...} where the
        key itself is the full JSON document (seen with Nemotron on DOCX input)
    """
    text = raw.strip()

    # ── Strip markdown fences ─────────────────────────────────────────────────
    fence = re.search(r"```(?:json)?\s*([\s\S]+?)\s*```", text)
    if fence:
        text = fence.group(1).strip()

    # ── Isolate outermost { ... } block ──────────────────────────────────────
    start = text.find("{")
    end   = text.rfind("}")
    if start == -1 or end == -1:
        logger.error("No JSON object found. Raw snippet: %.300s", raw[:300])
        raise AIServiceError("The AI returned an unexpected format. Please try again.")
    text = text[start: end + 1]

    # ── Attempt 1: parse as-is ────────────────────────────────────────────────
    try:
        data = json.loads(text)
    except json.JSONDecodeError:
        # ── Attempt 2: strip stray control characters and retry ───────────────
        # Replace bare control chars (0x00–0x1f except \n \r \t which are legal
        # in JSON whitespace context) with a space so the structure survives.
        cleaned = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", " ", text)
        try:
            data = json.loads(cleaned)
        except json.JSONDecodeError as exc:
            logger.error("JSON parse failed after cleaning: %s\nSnippet: %.500s", exc, text[:500])
            raise AIServiceError(
                "The AI response could not be parsed. Please try again."
            ) from exc

    # ── Detect double-wrapped JSON ────────────────────────────────────────────
    # Some models return:  { "{\n  \"candidate\": ...}": null }
    # i.e. the entire JSON document is the *key* of a single-entry object.
    if isinstance(data, dict) and len(data) == 1:
        only_key = next(iter(data))
        if only_key.strip().startswith("{"):
            try:
                inner = json.loads(only_key)
                if isinstance(inner, dict) and "candidate" in inner:
                    logger.info("Unwrapped double-encoded JSON response from model")
                    data = inner
            except (json.JSONDecodeError, TypeError):
                pass  # wasn't double-wrapped, use outer data as-is

    return data


def _dict_to_result(data: dict[str, Any]) -> TailoredResult:
    try:
        return TailoredResult.model_validate(data)
    except Exception as exc:
        logger.error("Schema validation failed: %s", exc)
        raise AIServiceError(
            "The AI response had an unexpected structure. Please try again."
        ) from exc


def _build_messages(resume_text: str, jd_text: str, page_count: int = 1) -> list[dict]:
    if page_count <= 1:
        condensation_instructions = _INSTRUCTIONS_ONE_PAGE
    else:
        condensation_instructions = _INSTRUCTIONS_MULTI_PAGE.format(page_count=page_count)

    return [
        {"role": "system", "content": SYSTEM_PROMPT},
        {
            "role": "user",
            "content": USER_PROMPT_TEMPLATE.format(
                resume_text=resume_text,
                jd_text=jd_text,
                page_count=page_count,
                condensation_instructions=condensation_instructions,
            ),
        },
    ]


def _is_retryable(status_code: int) -> bool:
    """Return True for transient errors that warrant trying the next model."""
    return status_code == 429 or status_code >= 500 or status_code == 503


# ── OpenRouter (primary + fallback cascade) ───────────────────────────────────

def _call_openrouter_model(
    client: Any,
    model: str,
    messages: list[dict],
) -> str:
    """
    Make a single call to OpenRouter with the given model.

    Raises _ModelUnavailableError for any retryable condition:
      - HTTP 429 (rate limit)
      - HTTP 404 (model capacity/unavailable — NOT auth, which is 401)
      - HTTP 5xx (server error)
      - Connection / timeout errors
      - Empty choices in response (model returned no content)

    Raises AIServiceError immediately for unrecoverable errors:
      - HTTP 401 / 403 (invalid API key or permission denied)
      - HTTP 400 (bad request — bug in our payload)

    Returns the raw response string on success.
    """
    from openai import APIStatusError, APIConnectionError, APITimeoutError

    logger.info("[cascade] Attempting model: %s", model)

    try:
        response = client.chat.completions.create(
            model=model,
            messages=messages,
            response_format={"type": "json_object"},
            max_tokens=8192,
            temperature=0.2,
        )

        # Guard against models that return HTTP 200 but no choices/content
        choices = response.choices
        if not choices:
            logger.warning("[cascade] %s returned HTTP 200 but choices=[] — skipping", model)
            raise _ModelUnavailableError(f"{model} returned an empty response (no choices)")

        content = choices[0].message.content
        if not content:
            logger.warning("[cascade] %s returned HTTP 200 but content=None — skipping", model)
            raise _ModelUnavailableError(f"{model} returned an empty message content")

        logger.info(
            "[cascade] %s succeeded. tokens=%s",
            model,
            getattr(response.usage, "total_tokens", "?"),
        )
        return content

    except APIStatusError as exc:
        code = exc.status_code
        # Extract a clean message without exposing request internals
        raw_msg = getattr(exc, "message", "") or str(exc)
        safe_msg = raw_msg[:200]  # truncate long error bodies

        # Hard auth/permission failures — never retry other models, surface immediately
        if code in (401, 403):
            logger.error("[cascade] %s → HTTP %s: authentication/permission error", model, code)
            raise AIServiceError(
                f"OpenRouter authentication failed (HTTP {code}). "
                "Please check your OPENROUTER_API_KEY in backend/.env"
            ) from exc

        # Bad request — bug in our payload, not a model availability issue
        if code == 400:
            logger.error("[cascade] %s → HTTP 400: bad request payload", model)
            raise AIServiceError(
                f"OpenRouter rejected the request (HTTP 400). This is a bug — please report it."
            ) from exc

        # All other errors (404 capacity, 429 rate limit, 5xx) → try next model
        logger.warning("[cascade] %s → HTTP %s: %s — trying next model", model, code, safe_msg)
        raise _ModelUnavailableError(f"{model} HTTP {code}: {safe_msg}") from exc

    except (APIConnectionError, APITimeoutError) as exc:
        logger.warning("[cascade] %s → connection/timeout — trying next model: %s", model, exc)
        raise _ModelUnavailableError(f"{model} unreachable: {exc}") from exc

    except _ModelUnavailableError:
        raise  # propagate our own sentinel

    except Exception as exc:
        logger.error("[cascade] %s → unexpected error: %s", model, exc)
        raise AIServiceError(f"Unexpected error calling {model}: {exc}") from exc


def _call_openrouter(resume_text: str, jd_text: str, page_count: int = 1) -> TailoredResult:
    """
    Try the configured primary model first, then fall through the free-model
    cascade if it is unavailable (429 / 5xx / timeout).

    Raises AIServiceError if all models are exhausted.
    """
    try:
        from openai import OpenAI
    except ImportError as exc:
        raise AIServiceError("openai library not installed.") from exc

    api_key = os.environ.get("OPENROUTER_API_KEY", "").strip()
    if not api_key:
        raise AIServiceError(
            "OPENROUTER_API_KEY is not set. "
            "Please add it to backend/.env — get a free key at https://openrouter.ai/keys"
        )

    # Build model cascade: user-configured model first, then remaining free models
    configured_model = os.environ.get(
        "OPENROUTER_MODEL", FREE_MODELS[0]
    ).strip()

    # De-duplicate while preserving order: configured → rest of FREE_MODELS
    cascade = [configured_model] + [m for m in FREE_MODELS if m != configured_model]

    client = OpenAI(
        api_key=api_key,
        base_url="https://openrouter.ai/api/v1",
        default_headers={
            "HTTP-Referer": "https://ai-resume-tailor.local",
            "X-Title": "AI Resume Tailor",
        },
        timeout=180.0,
    )

    messages = _build_messages(resume_text, jd_text, page_count=page_count)
    last_error: str = ""


    for model in cascade:
        logger.info("Trying OpenRouter model: %s", model)
        try:
            raw = _call_openrouter_model(client, model, messages)
            data = _parse_json_response(raw)
            return _dict_to_result(data)
        except _ModelUnavailableError as exc:
            last_error = str(exc)
            logger.warning("Model unavailable, trying next: %s", exc)
            continue
        except AIServiceError:
            raise  # surface non-retryable errors immediately

    # All models exhausted
    raise AIServiceError(
        f"All free OpenRouter models are currently unavailable. "
        f"Last error: {last_error}. "
        f"Please try again in a few minutes."
    )


# ── Anthropic (optional override) ─────────────────────────────────────────────

def _call_anthropic(resume_text: str, jd_text: str, page_count: int = 1) -> TailoredResult:
    try:
        import anthropic
    except ImportError as exc:
        raise AIServiceError("anthropic library not installed.") from exc

    api_key = os.environ.get("ANTHROPIC_API_KEY", "").strip()
    if not api_key:
        raise AIServiceError(
            "ANTHROPIC_API_KEY is not set. Please add it to your .env file."
        )

    client = anthropic.Anthropic(api_key=api_key)
    messages = _build_messages(resume_text, jd_text, page_count=page_count)
    user_message = messages[1]["content"]  # system is separate in Anthropic API

    try:
        message = client.messages.create(
            model="claude-opus-4-5",
            max_tokens=8192,
            system=SYSTEM_PROMPT,
            messages=[{"role": "user", "content": user_message}],
        )
        raw = message.content[0].text
    except anthropic.APIError as exc:
        raise AIServiceError(
            f"Anthropic error: {exc.message if hasattr(exc, 'message') else exc}"
        ) from exc

    return _dict_to_result(_parse_json_response(raw))


# ── OpenAI (optional override) ────────────────────────────────────────────────

def _call_openai(resume_text: str, jd_text: str, page_count: int = 1) -> TailoredResult:
    try:
        from openai import OpenAI
    except ImportError as exc:
        raise AIServiceError("openai library not installed.") from exc

    api_key = os.environ.get("OPENAI_API_KEY", "").strip()
    if not api_key:
        raise AIServiceError(
            "OPENAI_API_KEY is not set. Please add it to your .env file."
        )

    client = OpenAI(api_key=api_key)
    try:
        response = client.chat.completions.create(
            model="gpt-4o",
            max_tokens=8192,
            response_format={"type": "json_object"},
            messages=_build_messages(resume_text, jd_text, page_count=page_count),
            temperature=0.2,
        )
        raw = response.choices[0].message.content or ""
    except Exception as exc:
        raise AIServiceError(f"OpenAI error: {exc}") from exc

    return _dict_to_result(_parse_json_response(raw))




# ── Public interface ──────────────────────────────────────────────────────────

def generate_tailored_application(
    resume_text: str,
    jd_text: str,
    page_count: int = 1,
) -> TailoredResult:
    """
    Single-call resume tailoring.

    Makes ONE LLM request that produces the complete output:
    tailored resume + cover letter + optimization summary.

    DOCX/PDF generation is handled locally in the backend.

    Parameters
    ----------
    resume_text  : Extracted text from the uploaded resume.
    jd_text      : Job description text.
    page_count   : Number of pages in the original resume (1 = preserve content,
                   2+ = condense aggressively to fit one page).

    Provider (AI_PROVIDER env var):
      openrouter  — OpenRouter free-model cascade (default)
      anthropic   — Anthropic Claude
      openai      — OpenAI GPT-4o

    Deprecated:
      gemini / google — raises a clear error pointing to the new provider
      groq            — raises a clear error pointing to the new provider
    """
    provider = os.environ.get("AI_PROVIDER", "openrouter").lower().strip()

    if provider == "openrouter":
        return _call_openrouter(resume_text, jd_text, page_count=page_count)

    elif provider == "anthropic":
        return _call_anthropic(resume_text, jd_text, page_count=page_count)

    elif provider == "openai":
        return _call_openai(resume_text, jd_text, page_count=page_count)

    elif provider in ("gemini", "google", "groq"):
        raise AIServiceError(
            f"AI_PROVIDER='{provider}' is no longer the default. "
            "Please set AI_PROVIDER=openrouter in your backend/.env file "
            "and add OPENROUTER_API_KEY. Get a free key at https://openrouter.ai/keys"
        )

    else:
        raise AIServiceError(
            f"Unknown AI_PROVIDER='{provider}'. "
            "Supported values: openrouter, anthropic, openai"
        )

