# AI Resume Tailor

**Master Resume + Job Description + Choice of Template → One-Page Tailored Resume & Cover Letter.**

A fast, privacy-first application that tailors your Master Resume to a target Job Description and exports ready-to-send **PDF** and **DOCX** files alongside a tailored cover letter and ATS alignment summary.

> **Zero fabrication.** The AI never invents experience, skills, metrics, employers, dates, or certifications that are not supported by your Master Resume.

---

## Key Features

- **Truthful Resume Tailoring & Domain Filtering**: Selects relevant experience/projects for the target role, surfaces truthful JD keywords, and omits unrelated domains.
- **Default Template vs. Custom Template**:
  - **Default Template**: Clean, ATS-ready single-page layout built into the app.
  - **Upload Custom Template**: Independently upload any `.docx` or `.pdf` template (supports both single-column and two-column sidebar layouts, custom section ordering, fonts, colors, and dividers).
- **Strict 1-Page PDF Enforcement**: Automatically verifies rendered PDF page count with PyMuPDF and compacts spacing/margins when needed so the output always fits on 1 page without text overlap.
- **Clickable Hyperlink Preservation**: Extracts embedded hyperlinks (LinkedIn, GitHub, portfolio, email, project/certification links) from uploaded PDF and DOCX resumes and preserves them as real clickable links in both PDF and DOCX outputs.
- **Tailored Cover Letter & ATS Summary**: Generates a matching PDF/DOCX cover letter plus matched skills, emphasized experience, and unsupported requirements.
- **Free-Tier LLM Cascade**: Configured for OpenRouter free models by default, with optional Anthropic or OpenAI overrides.

---

## Quick Start

### 1. Prerequisites
- Python 3.10 or newer — [download](https://python.org/downloads/)
- A free API key from [OpenRouter](https://openrouter.ai/keys) (or an Anthropic / OpenAI API key)

### 2. Configure

**Windows:**
```bat
copy backend\.env.example backend\.env
```

**Linux / macOS:**
```bash
cp backend/.env.example backend/.env
```

Open `backend/.env` and add your API key:

```env
AI_PROVIDER=openrouter
OPENROUTER_API_KEY=your-key-here
```

Supported providers:

| `AI_PROVIDER` | Key variable | Notes |
|---|---|---|
| `openrouter` *(default)* | `OPENROUTER_API_KEY` | Free-tier cascade (`nvidia/nemotron-3-super-120b-a12b:free`, `google/gemma-4-31b-it:free`, `openrouter/free`, `nvidia/nemotron-3-ultra-550b-a55b:free`) |
| `anthropic` | `ANTHROPIC_API_KEY` | Optional override (`claude-opus-4-5`) |
| `openai` | `OPENAI_API_KEY` | Optional override (`gpt-4o`) |

### 3. Run

**Windows:**
```bat
start.bat
```

**Linux / macOS:**
```bash
chmod +x start.sh
./start.sh
```

Then open **http://localhost:8000** in your browser.

---

## Usage

1. **Upload your Master Resume** (`PDF` or `DOCX`) — acts as the factual source of truth.
2. **Provide the Job Description** — paste text or upload a `PDF`, `DOCX`, or `TXT` file.
3. **Choose Resume Format & Template**:
   - **Default Template** — uses the app's built-in clean ATS format.
   - **Upload Custom Template** — independently upload a `PDF` or `DOCX` template to generate the resume in that format only.
4. Click **Generate Tailored Application**.
5. Preview and download your tailored **Resume** (`PDF` / `DOCX`) and **Cover Letter** (`PDF` / `DOCX`).

---

## Project Structure

```
.
├── frontend/
│   ├── index.html                  # Single-page application
│   ├── styles.css                  # UI design system
│   └── app.js                      # Client-side state, uploads & downloads
├── backend/
│   ├── app/
│   │   ├── main.py                 # FastAPI entry point & static serving
│   │   ├── models/schemas.py       # Pydantic request/response schemas
│   │   ├── routes/tailor.py        # POST /api/tailor & GET /api/health
│   │   ├── services/
│   │   │   ├── ai_service.py       # LLM prompt & OpenRouter cascade
│   │   │   ├── resume_parser.py    # PDF/DOCX text & hyperlink extraction
│   │   │   ├── jd_parser.py        # JD text extraction
│   │   │   ├── style_extractor.py  # Template style & layout extractor
│   │   │   ├── resume_generator.py # DOCX (template/style) + 1-page PDF generator
│   │   │   └── cover_letter_generator.py
│   │   └── utils/
│   │       ├── file_utils.py
│   │       ├── link_utils.py       # Hyperlink normalization & DOCX/PDF linking
│   │       └── validators.py
│   ├── test_pipeline.py            # Offline pipeline smoke test
│   ├── requirements.txt
│   └── .env.example
├── start.bat                       # Windows launcher
├── start.sh                        # Linux/macOS launcher
├── .gitignore
└── README.md
```

---

## Running Tests

From the `backend/` directory with your virtual environment active:

```bash
python test_pipeline.py
```

---

## Security Notes

- Uploaded files are processed in memory and never persisted to disk.
- `backend/.env` is excluded via `.gitignore` so API keys are never committed.
- API keys remain strictly server-side and are never sent to the browser.

---

## Tech Stack

| Layer | Technology |
|---|---|
| Frontend | Vanilla HTML, CSS, JavaScript |
| Backend | FastAPI + Uvicorn |
| PDF Parsing & Page Check | PyMuPDF (`fitz`) |
| DOCX Parsing & Generation | `python-docx` + `lxml` |
| PDF Generation | ReportLab |
| AI Providers | OpenRouter (default), Anthropic, OpenAI |
