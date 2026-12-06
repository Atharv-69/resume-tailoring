/**
 * AI Resume Tailor — Frontend Application
 * Pure vanilla JS, no framework dependencies.
 */

'use strict';

// ── State ─────────────────────────────────────────────────────────────────────
const state = {
  resumeFile: null,
  jdFile: null,
  jdMode: 'paste', // 'paste' | 'upload'
  templateMode: 'default', // 'default' | 'custom'
  templateFile: null,
  result: null,
};

// ── DOM refs ──────────────────────────────────────────────────────────────────
const $ = (id) => document.getElementById(id);

const el = {
  // Resume upload
  resumeDropzone:  $('resume-dropzone'),
  resumeInput:     $('resume-input'),
  resumePreview:   $('resume-preview'),
  resumeFilename:  $('resume-filename'),
  resumeRemove:    $('resume-remove'),

  // JD tabs
  tabPaste:  $('tab-paste'),
  tabUpload: $('tab-upload'),
  panelPaste: $('panel-paste'),
  panelUpload: $('panel-upload'),

  // JD paste
  jdTextarea: $('jd-textarea'),
  charCount:  $('char-count'),

  // JD upload
  jdDropzone: $('jd-dropzone'),
  jdInput:    $('jd-input'),
  jdPreview:  $('jd-preview'),
  jdFilename: $('jd-filename'),
  jdRemove:   $('jd-remove'),

  // Template selector & upload
  templateCard:       $('template-card'),
  tplOptDefault:      $('tpl-opt-default'),
  tplOptCustom:       $('tpl-opt-custom'),
  templateUploadWrap: $('template-upload-wrap'),
  templateDropzone:   $('template-dropzone'),
  templateInput:      $('template-input'),
  templatePreview:    $('template-preview'),
  templateFilename:   $('template-filename'),
  templateRemove:     $('template-remove'),

  // Actions
  generateBtn: $('generate-btn'),

  // Loading
  loadingSection: $('loading-section'),
  loadingText:    $('loading-text'),

  // Error
  errorBanner: $('error-banner'),
  errorText:   $('error-text'),
  errorClose:  $('error-close'),

  // Results
  resultsSection: $('results-section'),
  resultsMeta:    $('results-meta'),
  restartBtn:     $('restart-btn'),

  // Doc tabs
  docTabResume: $('doc-tab-resume'),
  docTabCover:  $('doc-tab-cover'),
  docPanelResume: $('doc-panel-resume'),
  docPanelCover:  $('doc-panel-cover'),

  // Preview content
  resumePreviewContent: $('resume-preview-content'),
  coverPreviewContent:  $('cover-preview-content'),

  // Downloads
  dlResumePdf:   $('dl-resume-pdf'),
  dlResumeDocx:  $('dl-resume-docx'),
  dlCoverPdf:    $('dl-cover-pdf'),
  dlCoverDocx:   $('dl-cover-docx'),

  // Summary
  atsBar:                 $('ats-bar'),
  atsScore:               $('ats-score'),
  matchedSkills:          $('matched-skills'),
  experienceEmphasized:   $('experience-emphasized'),
  notIncluded:            $('not-included'),

  // Upload section
  uploadSection: $('upload-section'),
};

// ── Loading step messages ─────────────────────────────────────────────────────
const LOADING_STEPS = [
  { id: 'step-1', text: 'Analyzing your resume and job description…' },
  { id: 'step-2', text: 'Identifying skill matches…' },
  { id: 'step-3', text: 'Tailoring your application…' },
  { id: 'step-4', text: 'Preparing your files…' },
];

// ── Init ───────────────────────────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', init);

function init() {
  setupResumeDropzone();
  setupJDDropzone();
  setupJDTabs();
  setupTemplateSelector();
  setupTemplateDropzone();
  setupTextareaCounter();
  setupGenerateButton();
  setupDocTabs();
  setupRestart();
  el.errorClose.addEventListener('click', hideError);
}

// ── Resume dropzone ───────────────────────────────────────────────────────────
function setupResumeDropzone() {
  const dz = el.resumeDropzone;
  const input = el.resumeInput;

  input.addEventListener('change', () => {
    if (input.files[0]) handleResumeFile(input.files[0]);
  });

  dz.addEventListener('dragover', (e) => {
    e.preventDefault();
    dz.classList.add('drag-over');
  });
  dz.addEventListener('dragleave', () => dz.classList.remove('drag-over'));
  dz.addEventListener('drop', (e) => {
    e.preventDefault();
    dz.classList.remove('drag-over');
    const file = e.dataTransfer?.files[0];
    if (file) handleResumeFile(file);
  });
  dz.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') input.click();
  });

  el.resumeRemove.addEventListener('click', clearResumeFile);
}

function handleResumeFile(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  if (!['pdf', 'docx'].includes(ext)) {
    showError('Please upload your resume as a PDF or DOCX file.');
    return;
  }
  if (file.size > 10 * 1024 * 1024) {
    showError('Resume file is too large. Maximum size is 10 MB.');
    return;
  }
  state.resumeFile = file;
  el.resumeFilename.textContent = file.name;
  el.resumePreview.hidden = false;
  el.resumeDropzone.classList.add('has-file');
  hideError();
}

function clearResumeFile() {
  state.resumeFile = null;
  el.resumeInput.value = '';
  el.resumePreview.hidden = true;
  el.resumeDropzone.classList.remove('has-file');
}

// ── JD dropzone ───────────────────────────────────────────────────────────────
function setupJDDropzone() {
  const dz = el.jdDropzone;
  const input = el.jdInput;

  input.addEventListener('change', () => {
    if (input.files[0]) handleJDFile(input.files[0]);
  });

  dz.addEventListener('dragover', (e) => {
    e.preventDefault();
    dz.classList.add('drag-over');
  });
  dz.addEventListener('dragleave', () => dz.classList.remove('drag-over'));
  dz.addEventListener('drop', (e) => {
    e.preventDefault();
    dz.classList.remove('drag-over');
    const file = e.dataTransfer?.files[0];
    if (file) handleJDFile(file);
  });
  dz.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') input.click();
  });

  el.jdRemove.addEventListener('click', clearJDFile);
}

function handleJDFile(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  if (!['pdf', 'docx', 'txt'].includes(ext)) {
    showError('Please upload the job description as a PDF, DOCX, or TXT file.');
    return;
  }
  if (file.size > 10 * 1024 * 1024) {
    showError('Job description file is too large. Maximum size is 10 MB.');
    return;
  }
  state.jdFile = file;
  el.jdFilename.textContent = file.name;
  el.jdPreview.hidden = false;
  el.jdDropzone.classList.add('has-file');
  hideError();
}

function clearJDFile() {
  state.jdFile = null;
  el.jdInput.value = '';
  el.jdPreview.hidden = true;
  el.jdDropzone.classList.remove('has-file');
}

// ── JD Tabs ───────────────────────────────────────────────────────────────────
function setupJDTabs() {
  el.tabPaste.addEventListener('click', () => switchJDTab('paste'));
  el.tabUpload.addEventListener('click', () => switchJDTab('upload'));
}

function switchJDTab(mode) {
  state.jdMode = mode;
  el.tabPaste.classList.toggle('active', mode === 'paste');
  el.tabUpload.classList.toggle('active', mode === 'upload');
  el.tabPaste.setAttribute('aria-selected', mode === 'paste');
  el.tabUpload.setAttribute('aria-selected', mode === 'upload');
  el.panelPaste.classList.toggle('hidden', mode !== 'paste');
  el.panelUpload.classList.toggle('hidden', mode !== 'upload');
}

// ── Template selector & dropzone ──────────────────────────────────────────────
function setupTemplateSelector() {
  el.tplOptDefault.addEventListener('click', () => switchTemplateMode('default'));
  el.tplOptCustom.addEventListener('click', () => switchTemplateMode('custom'));
}

function switchTemplateMode(mode) {
  state.templateMode = mode;
  el.tplOptDefault.classList.toggle('active', mode === 'default');
  el.tplOptCustom.classList.toggle('active', mode === 'custom');
  el.tplOptDefault.setAttribute('aria-checked', mode === 'default');
  el.tplOptCustom.setAttribute('aria-checked', mode === 'custom');
  el.templateUploadWrap.classList.toggle('hidden', mode !== 'custom');
  hideError();
}

function setupTemplateDropzone() {
  const dz = el.templateDropzone;
  const input = el.templateInput;

  input.addEventListener('change', () => {
    if (input.files[0]) handleTemplateFile(input.files[0]);
  });

  dz.addEventListener('dragover', (e) => {
    e.preventDefault();
    dz.classList.add('drag-over');
  });
  dz.addEventListener('dragleave', () => dz.classList.remove('drag-over'));
  dz.addEventListener('drop', (e) => {
    e.preventDefault();
    dz.classList.remove('drag-over');
    const file = e.dataTransfer?.files[0];
    if (file) handleTemplateFile(file);
  });
  dz.addEventListener('keydown', (e) => {
    if (e.key === 'Enter' || e.key === ' ') input.click();
  });

  el.templateRemove.addEventListener('click', clearTemplateFile);
}

function handleTemplateFile(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  if (!['pdf', 'docx'].includes(ext)) {
    showError('Please upload your template as a PDF or DOCX file.');
    return;
  }
  if (file.size > 10 * 1024 * 1024) {
    showError('Template file is too large. Maximum size is 10 MB.');
    return;
  }
  state.templateFile = file;
  el.templateFilename.textContent = file.name;
  el.templatePreview.hidden = false;
  el.templateDropzone.classList.add('has-file');
  hideError();
}

function clearTemplateFile() {
  state.templateFile = null;
  el.templateInput.value = '';
  el.templatePreview.hidden = true;
  el.templateDropzone.classList.remove('has-file');
}

// ── Textarea counter ──────────────────────────────────────────────────────────
function setupTextareaCounter() {
  el.jdTextarea.addEventListener('input', () => {
    const len = el.jdTextarea.value.length;
    el.charCount.textContent = `${len.toLocaleString()} character${len !== 1 ? 's' : ''}`;
  });
}

// ── Generate ──────────────────────────────────────────────────────────────────
function setupGenerateButton() {
  el.generateBtn.addEventListener('click', handleGenerate);
}

async function handleGenerate() {
  hideError();

  // Client-side validation
  if (!state.resumeFile) {
    showError('Please upload your resume before generating.');
    el.resumeDropzone.scrollIntoView({ behavior: 'smooth', block: 'center' });
    return;
  }

  const jdText = el.jdTextarea.value.trim();
  const hasJDText = jdText.length > 20;
  const hasJDFile = state.jdMode === 'upload' && state.jdFile;

  if (!hasJDText && !hasJDFile) {
    if (state.jdMode === 'paste') {
      showError('Please paste a job description (at least a few sentences).');
    } else {
      showError('Please upload a job description file.');
    }
    el.jdTextarea.scrollIntoView({ behavior: 'smooth', block: 'center' });
    return;
  }

  if (state.templateMode === 'custom' && !state.templateFile) {
    showError('Please upload a custom template file (PDF or DOCX), or select Default Template.');
    el.templateCard.scrollIntoView({ behavior: 'smooth', block: 'center' });
    return;
  }

  // Show loading state
  setUIMode('loading');
  startLoadingAnimation();

  try {
    const formData = new FormData();
    formData.append('resume_file', state.resumeFile);

    if (state.jdMode === 'paste' && hasJDText) {
      formData.append('jd_text', jdText);
    } else if (hasJDFile) {
      formData.append('jd_file', state.jdFile);
    }

    formData.append('template_mode', state.templateMode);
    if (state.templateMode === 'custom' && state.templateFile) {
      formData.append('template_file', state.templateFile);
    }

    const response = await fetch('/api/tailor', {
      method: 'POST',
      body: formData,
    });

    const data = await response.json();

    if (!response.ok) {
      throw new UserFacingError(
        data.detail || 'An error occurred. Please try again.'
      );
    }

    state.result = data;
    renderResults(data);
    setUIMode('results');

  } catch (err) {
    if (err instanceof UserFacingError) {
      showError(err.message);
    } else if (err instanceof TypeError && err.message.includes('fetch')) {
      showError('Could not connect to the server. Is the backend running on port 8000?');
    } else {
      showError('An unexpected error occurred. Please try again.');
      console.error('Generate error:', err);
    }
    setUIMode('input');
  }
}

class UserFacingError extends Error {
  constructor(message) { super(message); this.name = 'UserFacingError'; }
}

// ── Loading animation ─────────────────────────────────────────────────────────
let loadingTimer = null;
let currentStep = 0;

function startLoadingAnimation() {
  currentStep = 0;
  // Reset all steps
  LOADING_STEPS.forEach(({ id }) => {
    const el = $(id);
    if (el) { el.classList.remove('active', 'done'); }
  });
  activateStep(0);
  loadingTimer = setInterval(() => {
    if (currentStep < LOADING_STEPS.length - 1) {
      const prev = $(LOADING_STEPS[currentStep].id);
      if (prev) prev.classList.add('done');
      currentStep++;
      activateStep(currentStep);
    }
  }, 2400);
}

function activateStep(idx) {
  const step = LOADING_STEPS[idx];
  if (!step) return;
  const stepEl = $(step.id);
  if (stepEl) stepEl.classList.add('active');
  el.loadingText.textContent = step.text;
}

function stopLoadingAnimation() {
  clearInterval(loadingTimer);
  loadingTimer = null;
}

// ── UI mode switching ─────────────────────────────────────────────────────────
function setUIMode(mode) {
  // mode: 'input' | 'loading' | 'results'
  el.loadingSection.classList.toggle('hidden', mode !== 'loading');
  el.resultsSection.classList.toggle('hidden', mode !== 'results');
  el.generateBtn.disabled = mode === 'loading';
  el.uploadSection.style.opacity = mode === 'loading' ? '0.5' : '1';
  el.uploadSection.style.pointerEvents = mode === 'loading' ? 'none' : '';
  if (el.templateCard) {
    el.templateCard.style.opacity = mode === 'loading' ? '0.5' : '1';
    el.templateCard.style.pointerEvents = mode === 'loading' ? 'none' : '';
  }

  if (mode !== 'loading') stopLoadingAnimation();

  if (mode === 'results') {
    el.resultsSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
  }
}

// ── Render results ────────────────────────────────────────────────────────────
function renderResults(data) {
  // Meta line
  const parts = [];
  if (data.candidate_name) parts.push(data.candidate_name);
  if (data.job_title && data.company) {
    parts.push(`→ ${data.job_title} at ${data.company}`);
  } else if (data.job_title) {
    parts.push(`→ ${data.job_title}`);
  } else if (data.company) {
    parts.push(`→ ${data.company}`);
  }
  if (data.template_used) {
    parts.push(`· ${data.template_used}`);
  }
  el.resultsMeta.textContent = parts.join('  ');

  // Preview content
  el.resumePreviewContent.textContent = data.preview_resume || '';
  el.coverPreviewContent.textContent = data.preview_cover_letter || '';

  // Downloads — attach handlers using stored b64 data
  attachDownload('dl-resume-pdf',   data.resume_pdf_b64,          'resume.pdf',          'application/pdf');
  attachDownload('dl-resume-docx',  data.resume_docx_b64,         'resume.docx',         'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  attachDownload('dl-cover-pdf',    data.cover_letter_pdf_b64,    'cover_letter.pdf',    'application/pdf');
  attachDownload('dl-cover-docx',   data.cover_letter_docx_b64,   'cover_letter.docx',   'application/vnd.openxmlformats-officedocument.wordprocessingml.document');

  // Optimization summary
  renderSummary(data.optimization_summary);
}

function attachDownload(buttonId, b64, filename, mimeType) {
  const oldBtn = document.getElementById(buttonId);
  if (!oldBtn) return;
  const btn = oldBtn.cloneNode(true);
  oldBtn.parentNode.replaceChild(btn, oldBtn);
  btn.addEventListener('click', () => {
    if (!b64) return;
    try {
      const byteChars = atob(b64);
      const byteArray = new Uint8Array(byteChars.length);
      for (let i = 0; i < byteChars.length; i++) {
        byteArray[i] = byteChars.charCodeAt(i);
      }
      const blob = new Blob([byteArray], { type: mimeType });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (err) {
      console.error('Download failed:', err);
      showError('Download failed. Please try again.');
    }
  });
}

function renderSummary(summary) {
  if (!summary) return;

  // ATS score
  const score = Math.min(100, Math.max(0, summary.ats_alignment || 0));
  el.atsScore.textContent = `${score}%`;
  requestAnimationFrame(() => {
    el.atsBar.style.width = `${score}%`;
  });

  // Matched skills
  renderTags(el.matchedSkills, summary.matched_skills || [], 'tag--green');
  // Experience emphasized
  renderTags(el.experienceEmphasized, summary.relevant_experience_emphasized || [], 'tag--blue');
  // Not included
  renderTags(el.notIncluded, summary.not_included_unsupported || [], 'tag--gray');
}

function renderTags(container, items, tagClass) {
  container.innerHTML = '';
  if (!items || items.length === 0) {
    const empty = document.createElement('span');
    empty.className = 'tag-empty';
    empty.textContent = 'None';
    container.appendChild(empty);
    return;
  }
  items.forEach((item) => {
    const tag = document.createElement('span');
    tag.className = `tag ${tagClass}`;
    tag.textContent = item;
    container.appendChild(tag);
  });
}

// ── Document tabs ─────────────────────────────────────────────────────────────
function setupDocTabs() {
  el.docTabResume.addEventListener('click', () => switchDocTab('resume'));
  el.docTabCover.addEventListener('click', () => switchDocTab('cover'));
}

function switchDocTab(tab) {
  el.docTabResume.classList.toggle('active', tab === 'resume');
  el.docTabCover.classList.toggle('active', tab === 'cover');
  el.docTabResume.setAttribute('aria-selected', tab === 'resume');
  el.docTabCover.setAttribute('aria-selected', tab === 'cover');
  el.docPanelResume.classList.toggle('hidden', tab !== 'resume');
  el.docPanelCover.classList.toggle('hidden', tab !== 'cover');
}

// ── Restart ───────────────────────────────────────────────────────────────────
function setupRestart() {
  el.restartBtn.addEventListener('click', restartApp);
}

function restartApp() {
  // Clear state
  state.resumeFile = null;
  state.jdFile = null;
  state.result = null;

  // Reset UI
  clearResumeFile();
  clearJDFile();
  clearTemplateFile();
  switchTemplateMode('default');
  el.jdTextarea.value = '';
  el.charCount.textContent = '0 characters';
  switchJDTab('paste');
  switchDocTab('resume');
  setUIMode('input');
  hideError();

  // Scroll to top
  window.scrollTo({ top: 0, behavior: 'smooth' });
}

// ── Error handling ────────────────────────────────────────────────────────────
function showError(message) {
  el.errorText.textContent = message;
  el.errorBanner.classList.remove('hidden');
  el.errorBanner.scrollIntoView({ behavior: 'smooth', block: 'center' });
}

function hideError() {
  el.errorBanner.classList.add('hidden');
  el.errorText.textContent = '';
}
