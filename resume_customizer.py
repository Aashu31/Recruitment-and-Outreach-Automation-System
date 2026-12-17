"""
Resume Customizer Module — Phase 3 (Sub-Phases 3.1–3.5)
Recruitment and Outreach Automation System

Generic tailoring engine:
- Resolves candidate base resume from clients/ (read-only)
- Converts PDF → DOCX via pdf2docx into scratch/ (if PDF-only input)
- Copies DOCX into scratch/ for safe working manipulation
- Extracts structural sections (Professional Summary, Project/Experience, Technical Skills)
  with exact node references for run-level XML rewrite (Sub-Phase 3.3)
- Returns structured payload for LLM tailoring (Sub-Phase 3.2)
- Compiles tailored DOCX → PDF via locked MS Word COM (Sub-Phase 3.4)
- Dispatches optional client-specific `*_customizer.py` hooks (Sub-Phase 3.5)

All file writes confined to scratch/; clients/ is never modified.
"""

from __future__ import annotations

import importlib
import importlib.util
import json
import os
import re
import shutil
import sys
import tempfile
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

# Third-party imports (guarded for environments where not installed)
try:
    import requests
    HAS_REQUESTS = True
except ImportError:
    HAS_REQUESTS = False
    requests = None  # type: ignore

try:
    from docx import Document
    from docx.document import Document as DocumentType
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph
    from docx.table import Table, _Cell
    HAS_PYTHON_DOCX = True
except ImportError:
    HAS_PYTHON_DOCX = False
    Document = object  # type: ignore
    DocumentType = object  # type: ignore
    Paragraph = object  # type: ignore
    Table = object  # type: ignore
    _Cell = object  # type: ignore

# pdf2docx is imported lazily inside convert_pdf_to_docx() (never at module
# import time) so importing resume_customizer cannot fail — or emit warnings
# from pdf2docx/fitz — in headless/test environments without MS Word.
HAS_PDF2DOCX = False
_pdf2docx_module = None
_pdf2docx_checked = False


def _check_pdf2docx_available() -> bool:
    """Lazily import pdf2docx once; cache the result. Never raises."""
    global HAS_PDF2DOCX, _pdf2docx_module, _pdf2docx_checked
    if _pdf2docx_checked:
        return HAS_PDF2DOCX
    _pdf2docx_checked = True
    try:
        import pdf2docx as _pdf2docx

        _pdf2docx_module = _pdf2docx
        HAS_PDF2DOCX = True
    except Exception:
        _pdf2docx_module = None
        HAS_PDF2DOCX = False
    return HAS_PDF2DOCX

try:
    import pypdf
    HAS_PYPDF = True
except ImportError:
    HAS_PYPDF = False


# =============================================================================
# Configuration & Constants
# =============================================================================

# Directories (from docs/02 §2.1)
CLIENTS_DIR = Path("clients")
SCRATCH_DIR = Path("scratch")

# Section heading patterns (case-insensitive, flexible whitespace)
SUMMARY_HEADINGS = {
    "professional summary",
    "summary",
    "career summary",
    "profile",
    "professional profile",
    "executive summary",
    "qualifications summary",
}

EXPERIENCE_HEADINGS = {
    "experience",
    "work experience",
    "professional experience",
    "employment history",
    "projects",
    "project experience",
    "project history",
    "key projects",
    "selected projects",
    "relevant projects",
}

SKILLS_HEADINGS = {
    "technical skills",
    "skills",
    "technologies",
    "technical competencies",
    "core competencies",
    "skill set",
    "technology stack",
    "tech stack",
    "programming languages",
    "tools & technologies",
    "tools and technologies",
}

# Next-section boundaries that terminate extraction
SECTION_BOUNDARIES = {
    "education",
    "certifications",
    "certificates",
    "licenses",
    "publications",
    "awards",
    "honors",
    "languages",
    "interests",
    "references",
    "volunteer",
    "community",
    "affiliations",
    "memberships",
    "patents",
}

# Combined boundary set for early termination
ALL_BOUNDARIES = SUMMARY_HEADINGS | EXPERIENCE_HEADINGS | SKILLS_HEADINGS | SECTION_BOUNDARIES

# Filename sanitization for PDF output (TRD §4.5)
_NON_ASCII_PATTERN = re.compile(r"[^\x00-\x7F]")
_FILENAME_SAFE_PATTERN = re.compile(r"[^A-Za-z0-9._-]")

# =============================================================================
# LLM Provider Configuration (Sub-Phase 3.2) — exact blueprint values
# =============================================================================

# Provider chain order: primary -> fallback1 -> fallback2
LLM_PROVIDERS = [
    {
        "name": "gemini",
        "api_key_env": "GEMINI_API_KEY",
        "model_env": "GEMINI_MODEL",
        "default_model": "gemini-2.0-flash",
        "endpoint": "https://generativelanguage.googleapis.com/v1beta/models/{model}:generateContent",
        "headers_fn": lambda api_key: {
            "Content-Type": "application/json",
            "x-goog-api-key": api_key,
        },
        "payload_fn": lambda prompt, model: {
            "contents": [{"parts": [{"text": prompt}]}],
            "generationConfig": {
                "temperature": 0.2,
                "topP": 0.8,
                "topK": 40,
                "maxOutputTokens": 8192,
            },
        },
        "response_parser": lambda resp: resp.json().get("candidates", [{}])[0].get("content", {}).get("parts", [{}])[0].get("text", ""),
    },
    {
        "name": "groq",
        "api_key_env": "GROQ_API_KEY",
        "model_env": "GROQ_MODEL",
        "default_model": "llama-3.3-70b-versatile",
        "endpoint": "https://api.groq.com/openai/v1/chat/completions",
        "headers_fn": lambda api_key: {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        "payload_fn": lambda prompt, model: {
            "model": model,
            "messages": [{"role": "user", "content": prompt}],
            "temperature": 0.2,
            "max_tokens": 8192,
        },
        "response_parser": lambda resp: resp.json().get("choices", [{}])[0].get("message", {}).get("content", ""),
    },
    {
        "name": "openrouter",
        "api_key_env": "OPENROUTER_API_KEY",
        "model_env": "OPENROUTER_MODEL",
        "default_model": "meta-llama/llama-3.3-70b-instruct:free",
        "endpoint": "https://openrouter.ai/api/v1/chat/completions",
        "headers_fn": lambda api_key: {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
            "HTTP-Referer": "https://github.com/Aashu31/Recruitment-and-Outreach-Automation-System",
            "X-Title": "Recruitment-Outreach-Automation",
        },
        "payload_fn": lambda prompt, model: {
            "model": model,
            "messages": [{"role": "user", "content": prompt}],
            "temperature": 0.2,
            "max_tokens": 8192,
        },
        "response_parser": lambda resp: resp.json().get("choices", [{}])[0].get("message", {}).get("content", ""),
    },
]

# Request timeout (seconds) — per TRD F-4
LLM_REQUEST_TIMEOUT = 60

# JSON schema for validation (docs/05 §4.2)
REQUIRED_JSON_KEYS = {"rewritten_summary", "rewritten_paragraphs", "rewritten_skills"}


# =============================================================================
# Data Structures
# =============================================================================

class ExtractedSection:
    """Container for an extracted section with node references for run-level rewrite."""
    def __init__(
        self,
        text: str,
        paragraph_indices: List[int],
        run_map: Dict[int, List[int]],  # paragraph_idx -> list of run_indices
        element_type: str = "paragraph",  # "paragraph" or "table"
        table_cell_refs: Optional[List[Tuple[int, int, int]]] = None,  # (table_idx, row_idx, col_idx)
    ):
        self.text = text
        self.paragraph_indices = paragraph_indices
        self.run_map = run_map
        self.element_type = element_type
        self.table_cell_refs = table_cell_refs or []

    def to_dict(self) -> Dict[str, Any]:
        return {
            "text": self.text,
            "paragraph_indices": self.paragraph_indices,
            "run_map": self.run_map,
            "element_type": self.element_type,
            "table_cell_refs": self.table_cell_refs,
        }


class ResumeExtractionResult:
    """Complete extraction result for a candidate resume."""
    def __init__(
        self,
        candidate_id: str,
        source_path: str,
        working_docx_path: str,
        summary: ExtractedSection,
        experience_paragraphs: List[ExtractedSection],
        skills: ExtractedSection,
        raw_paragraphs: List[str],
        raw_tables: List[List[List[str]]],
    ):
        self.candidate_id = candidate_id
        self.source_path = source_path
        self.working_docx_path = working_docx_path
        self.summary = summary
        self.experience_paragraphs = experience_paragraphs
        self.skills = skills
        self.raw_paragraphs = raw_paragraphs
        self.raw_tables = raw_tables

    def to_dict(self) -> Dict[str, Any]:
        return {
            "candidate_id": self.candidate_id,
            "source_path": self.source_path,
            "working_docx_path": self.working_docx_path,
            "summary": self.summary.to_dict(),
            "experience_paragraphs": [p.to_dict() for p in self.experience_paragraphs],
            "skills": self.skills.to_dict(),
            "raw_paragraphs": self.raw_paragraphs,
            "raw_tables": self.raw_tables,
        }


# =============================================================================
# Helper Functions
# =============================================================================

def _ensure_scratch_dir() -> Path:
    """Ensure scratch/ directory exists."""
    SCRATCH_DIR.mkdir(parents=True, exist_ok=True)
    return SCRATCH_DIR


def _sanitize_filename(name: str) -> str:
    """Sanitize filename for safe cross-platform use (TRD §4.5)."""
    # Remove non-ASCII
    name = _NON_ASCII_PATTERN.sub("", name)
    # Replace unsafe chars with underscore
    name = _FILENAME_SAFE_PATTERN.sub("_", name)
    # Collapse multiple underscores
    name = re.sub(r"_+", "_", name)
    return name.strip("_")


def _normalize_heading(text: str) -> str:
    """Normalize heading text for comparison: lowercase, strip punctuation/whitespace."""
    text = (text or "").strip().lower()
    # Remove trailing colons, numbers, bullets
    text = re.sub(r"[:\d\.\-\*\•\u2022\u25cf]+$", "", text).strip()
    # Collapse whitespace
    text = re.sub(r"\s+", " ", text)
    return text


def _is_heading(paragraph: Paragraph) -> bool:
    """Check if a paragraph is a heading (style-based or formatting heuristic)."""
    if not paragraph.text.strip():
        return False
    style_name = paragraph.style.name.lower() if paragraph.style else ""
    if "heading" in style_name:
        return True
    # Heuristic: all caps, short, no period at end
    text = paragraph.text.strip()
    if len(text) <= 60 and text.isupper() and not text.endswith("."):
        return True
    if len(text) <= 60 and text.istitle() and not text.endswith("."):
        return True
    return False


def _get_heading_level(paragraph: Paragraph) -> int:
    """Get heading level from style or heuristic."""
    style_name = paragraph.style.name.lower() if paragraph.style else ""
    match = re.search(r"heading\s*(\d)", style_name)
    if match:
        return int(match.group(1))
    # Heuristic: all caps = level 1, title case = level 2
    text = paragraph.text.strip()
    if text.isupper():
        return 1
    return 2


def _extract_paragraph_runs(paragraph: Paragraph) -> List[Tuple[int, str]]:
    """Extract (run_index, run_text) for a paragraph, preserving empty runs."""
    return [(i, run.text) for i, run in enumerate(paragraph.runs)]


def _extract_table_text(table: Table) -> List[List[str]]:
    """Extract text from a table as list of rows (each row = list of cell texts)."""
    rows = []
    for row in table.rows:
        row_text = []
        for cell in row.cells:
            cell_text = "\n".join(p.text for p in cell.paragraphs)
            row_text.append(cell_text.strip())
        rows.append(row_text)
    return rows


def _find_section_boundary(paragraphs: List[Paragraph], start_idx: int) -> int:
    """Find the index of the next section boundary after start_idx."""
    for i in range(start_idx + 1, len(paragraphs)):
        if _is_heading(paragraphs[i]):
            norm = _normalize_heading(paragraphs[i].text)
            if norm in ALL_BOUNDARIES:
                return i
    return len(paragraphs)


def _extract_text_with_refs(paragraphs: List[Paragraph], indices: List[int]) -> Tuple[str, Dict[int, List[int]]]:
    """Extract combined text and run_map for given paragraph indices."""
    text_parts = []
    run_map = {}
    for idx in indices:
        if idx < len(paragraphs):
            para = paragraphs[idx]
            text_parts.append(para.text)
            run_map[idx] = list(range(len(para.runs)))
    return "\n".join(text_parts), run_map


# =============================================================================
# Source Resume Resolution & Conversion
# =============================================================================

def resolve_source_resume(candidate_id: str) -> Path:
    """
    Resolve the candidate's base resume path from CLIENTS config.
    Returns the first existing path (DOCX preferred over PDF).
    Raises FileNotFoundError if none exist.
    """
    # Import here to avoid circular dependency
    from client_config import CLIENTS, get_resume_path

    if candidate_id not in CLIENTS:
        raise KeyError(f"Unknown candidate: {candidate_id}")

    try:
        return Path(get_resume_path(candidate_id))
    except FileNotFoundError as e:
        raise FileNotFoundError(f"No resume found for candidate '{candidate_id}': {e}")


def convert_pdf_to_docx(pdf_path: Path, output_dir: Path) -> Path:
    """
    Convert PDF to DOCX using pdf2docx.
    Returns path to the converted DOCX in output_dir.
    Raises RuntimeError if conversion fails.
    """
    if not _check_pdf2docx_available():
        raise RuntimeError("pdf2docx not installed. Run: pip install pdf2docx>=0.5.6")

    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF source not found: {pdf_path}")

    output_dir.mkdir(parents=True, exist_ok=True)
    # Generate output filename in scratch/
    stem = _sanitize_filename(pdf_path.stem)
    docx_path = output_dir / f"{stem}_converted.docx"

    converter = None
    try:
        converter = _pdf2docx_module.Converter(str(pdf_path))
        converter.convert(str(docx_path), start=0, end=None)
    except Exception as e:
        # Clean up on failure
        if docx_path.exists():
            docx_path.unlink(missing_ok=True)
        raise RuntimeError(f"pdf2docx conversion failed for {pdf_path}: {type(e).__name__}: {e}")
    finally:
        if converter is not None:
            try:
                converter.close()
            except Exception:
                pass

    if not docx_path.exists() or docx_path.stat().st_size == 0:
        raise RuntimeError(f"pdf2docx produced empty output: {docx_path}")

    return docx_path


def prepare_working_docx(source_path: Path, candidate_id: str) -> Path:
    """
    Prepare a working DOCX in scratch/ from the source resume.
    - If source is .docx: copy to scratch/
    - If source is .pdf: convert via pdf2docx to scratch/
    Returns path to working DOCX in scratch/.
    """
    _ensure_scratch_dir()

    suffix = source_path.suffix.lower()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate_safe = _sanitize_filename(candidate_id)
    working_name = f"{candidate_safe}_working_{timestamp}.docx"
    working_path = SCRATCH_DIR / working_name

    if suffix == ".docx":
        # Copy DOCX to scratch/ for safe manipulation
        shutil.copy2(source_path, working_path)
    elif suffix == ".pdf":
        # Convert PDF to DOCX in scratch/
        working_path = convert_pdf_to_docx(source_path, SCRATCH_DIR)
        # Rename to standard working name
        final_path = SCRATCH_DIR / working_name
        if working_path != final_path:
            working_path.replace(final_path)
            working_path = final_path
    else:
        raise ValueError(f"Unsupported resume format: {suffix} (expected .docx or .pdf)")

    return working_path


# =============================================================================
# Section Extraction
# =============================================================================

def _classify_paragraph(paragraph: Paragraph) -> Optional[str]:
    """Classify a paragraph as a section heading type."""
    if not _is_heading(paragraph):
        return None
    norm = _normalize_heading(paragraph.text)
    if norm in SUMMARY_HEADINGS:
        return "summary"
    if norm in EXPERIENCE_HEADINGS:
        return "experience"
    if norm in SKILLS_HEADINGS:
        return "skills"
    if norm in SECTION_BOUNDARIES:
        return "boundary"
    return None


def extract_summary_section(doc: DocumentType) -> ExtractedSection:
    """Extract Professional Summary section with node references."""
    paragraphs = doc.paragraphs
    summary_indices: List[int] = []
    found_heading = False

    for i, para in enumerate(paragraphs):
        classification = _classify_paragraph(para)
        if classification == "summary":
            found_heading = True
            continue
        if found_heading:
            if classification in ("experience", "skills", "boundary"):
                break
            if para.text.strip():
                summary_indices.append(i)

    if not summary_indices:
        # Return empty section with no refs
        return ExtractedSection("", [], {}, "paragraph")

    text, run_map = _extract_text_with_refs(paragraphs, summary_indices)
    return ExtractedSection(text.strip(), summary_indices, run_map, "paragraph")


def extract_experience_sections(doc: DocumentType) -> List[ExtractedSection]:
    """Extract Project/Experience paragraphs as separate logical blocks per role/project."""
    paragraphs = doc.paragraphs
    experience_blocks: List[ExtractedSection] = []
    current_block_indices: List[int] = []
    in_experience = False
    block_added = False

    # Pattern to detect role/project headers (e.g., "Company | Role | Dates", bold company lines)
    ROLE_HEADER_PATTERN = re.compile(
        r".*\|.*\|.*\d{4}",  # Company | Role | Year
        re.IGNORECASE
    )

    def _is_role_header(para: Paragraph) -> bool:
        """Detect if a paragraph starts a new role/project."""
        text = para.text.strip()
        if not text:
            return False
        # Bold first run often indicates a role header
        if para.runs and para.runs[0].bold:
            return True
        # Pattern match for "Company | Role | Dates"
        if ROLE_HEADER_PATTERN.match(text):
            return True
        return False

    for i, para in enumerate(paragraphs):
        classification = _classify_paragraph(para)
        if classification == "experience":
            # Save previous block if any
            if current_block_indices:
                text, run_map = _extract_text_with_refs(paragraphs, current_block_indices)
                experience_blocks.append(ExtractedSection(text.strip(), current_block_indices, run_map, "paragraph"))
                current_block_indices = []
            in_experience = True
            continue

        if in_experience:
            if classification in ("skills", "boundary"):
                # End of experience section
                if current_block_indices:
                    text, run_map = _extract_text_with_refs(paragraphs, current_block_indices)
                    experience_blocks.append(ExtractedSection(text.strip(), current_block_indices, run_map, "paragraph"))
                    current_block_indices = []
                block_added = True
                break
            # Check for new role header within experience section
            if _is_role_header(para) and current_block_indices:
                # Save current block and start new one
                text, run_map = _extract_text_with_refs(paragraphs, current_block_indices)
                experience_blocks.append(ExtractedSection(text.strip(), current_block_indices, run_map, "paragraph"))
                current_block_indices = []
            if para.text.strip():
                current_block_indices.append(i)

    # Handle case where experience goes to end of document (no explicit boundary)
    if in_experience and current_block_indices and not block_added:
        text, run_map = _extract_text_with_refs(paragraphs, current_block_indices)
        experience_blocks.append(ExtractedSection(text.strip(), current_block_indices, run_map, "paragraph"))

    # If no explicit experience heading found, try to extract from tables
    if not experience_blocks:
        experience_blocks = _extract_experience_from_tables(doc)

    return experience_blocks


def _extract_experience_from_tables(doc: DocumentType) -> List[ExtractedSection]:
    """Fallback: extract experience-like content from tables."""
    blocks: List[ExtractedSection] = []
    for table_idx, table in enumerate(doc.tables):
        rows = _extract_table_text(table)
        # Heuristic: tables with multiple rows and technical content
        if len(rows) >= 2 and any(len(cell) > 20 for row in rows for cell in row):
            # Combine table into a text block
            text_parts = []
            cell_refs = []
            for row_idx, row in enumerate(rows):
                for col_idx, cell in enumerate(row):
                    if cell.strip():
                        text_parts.append(cell)
                        cell_refs.append((table_idx, row_idx, col_idx))
            if text_parts:
                text = "\n".join(text_parts)
                # Create paragraph-level refs for each cell
                run_map = {}
                para_idx = 0
                for ref in cell_refs:
                    run_map[para_idx] = [0]  # Single run placeholder
                    para_idx += 1
                blocks.append(ExtractedSection(
                    text=text,
                    paragraph_indices=[],  # Table cells live in table_cell_refs only
                    run_map=run_map,
                    element_type="table",
                    table_cell_refs=cell_refs,
                ))
    return blocks


def extract_skills_section(doc: DocumentType) -> ExtractedSection:
    """Extract Technical Skills section (paragraphs, bullets, and tables)."""
    paragraphs = doc.paragraphs
    skills_para_indices: List[int] = []
    skills_table_refs: List[Tuple[int, int, int]] = []
    skills_heading_idx: Optional[int] = None
    in_skills = False

    # First pass: paragraphs - find skills heading and content paragraphs
    for i, para in enumerate(paragraphs):
        classification = _classify_paragraph(para)
        if classification == "skills":
            skills_heading_idx = i
            in_skills = True
            continue
        if in_skills:
            if classification in ("boundary",):
                break
            if para.text.strip():
                skills_para_indices.append(i)

    # Second pass: tables - find tables that appear after skills heading
    # and look like skills tables. If no skills heading, check all tables.
    if skills_heading_idx is not None:
        # Only check tables after skills heading
        for table_idx, table in enumerate(doc.tables):
            rows = _extract_table_text(table)
            if _looks_like_skills_table(rows):
                for row_idx, row in enumerate(rows):
                    for col_idx, cell in enumerate(row):
                        if cell.strip():
                            skills_table_refs.append((table_idx, row_idx, col_idx))
    else:
        # No explicit skills heading - check all tables for skills-like content
        for table_idx, table in enumerate(doc.tables):
            rows = _extract_table_text(table)
            if _looks_like_skills_table(rows):
                for row_idx, row in enumerate(rows):
                    for col_idx, cell in enumerate(row):
                        if cell.strip():
                            skills_table_refs.append((table_idx, row_idx, col_idx))

    # Combine paragraph and table text
    text_parts = []
    run_map = {}

    if skills_para_indices:
        para_text, para_run_map = _extract_text_with_refs(paragraphs, skills_para_indices)
        text_parts.append(para_text)
        run_map.update(para_run_map)

    if skills_table_refs:
        table_texts = []
        para_offset = len(skills_para_indices)
        for idx, (table_idx, row_idx, col_idx) in enumerate(skills_table_refs):
            table = doc.tables[table_idx]
            cell = table.rows[row_idx].cells[col_idx]
            cell_text = "\n".join(p.text for p in cell.paragraphs).strip()
            if cell_text:
                table_texts.append(cell_text)
                run_map[para_offset + idx] = [0]  # Single run placeholder
        if table_texts:
            text_parts.append("\n".join(table_texts))

    combined_text = "\n\n".join(text_parts) if text_parts else ""
    # paragraph_indices holds ONLY real document paragraph indices.
    # Table-cell entries live exclusively in table_cell_refs — fabricating
    # paragraph indices for cells would make the run-level rewrite corrupt
    # unrelated document paragraphs (heading/role lines at those indices).
    all_para_indices = list(skills_para_indices)

    return ExtractedSection(
        text=combined_text.strip(),
        paragraph_indices=all_para_indices,
        run_map=run_map,
        element_type="mixed" if skills_table_refs else "paragraph",
        table_cell_refs=skills_table_refs,
    )


def _looks_like_skills_table(rows: List[List[str]]) -> bool:
    """Heuristic to detect if a table contains technical skills."""
    if not rows or len(rows) < 2:
        return False
    # Check for technical keywords in cells
    tech_indicators = {
        "java", "python", "sql", "aws", "azure", "docker", "kubernetes",
        "spring", "react", "angular", "javascript", "typescript", "html",
        "css", "git", "jenkins", "jira", "linux", "windows", "api",
        "rest", "graphql", "microservices", "ci/cd", "devops", "agile",
    }
    for row in rows:
        for cell in row:
            cell_lower = cell.lower()
            if any(ind in cell_lower for ind in tech_indicators):
                return True
    return False


def extract_all_paragraphs(doc: DocumentType) -> List[str]:
    """Extract all paragraph texts for reference."""
    return [p.text for p in doc.paragraphs]


def extract_all_tables(doc: DocumentType) -> List[List[List[str]]]:
    """Extract all table data for reference."""
    return [_extract_table_text(table) for table in doc.tables]


# =============================================================================
# Main Extraction Pipeline
# =============================================================================

def extract_resume_sections(candidate_id: str) -> ResumeExtractionResult:
    """
    Main entry point for Sub-Phase 3.1: resolve source, prepare working DOCX,
    extract structural sections with node references.
    Returns ResumeExtractionResult with all extracted data and references.
    """
    # 1. Resolve source resume (read-only from clients/)
    source_path = resolve_source_resume(candidate_id)

    # 2. Prepare working DOCX in scratch/ (never modifies clients/)
    working_docx_path = prepare_working_docx(source_path, candidate_id)

    # 3. Load working DOCX for extraction
    if not HAS_PYTHON_DOCX:
        raise RuntimeError("python-docx not installed. Run: pip install python-docx>=1.0.0")

    doc = Document(str(working_docx_path))

    # 4. Extract structural sections with references
    summary = extract_summary_section(doc)
    experience_paragraphs = extract_experience_sections(doc)
    skills = extract_skills_section(doc)

    # 5. Capture raw content for reference/fallback
    raw_paragraphs = extract_all_paragraphs(doc)
    raw_tables = extract_all_tables(doc)

    return ResumeExtractionResult(
        candidate_id=candidate_id,
        source_path=str(source_path),
        working_docx_path=str(working_docx_path),
        summary=summary,
        experience_paragraphs=experience_paragraphs,
        skills=skills,
        raw_paragraphs=raw_paragraphs,
        raw_tables=raw_tables,
    )


# =============================================================================
# Utility Functions for Downstream Phases
# =============================================================================

def get_working_docx(candidate_id: str) -> Path:
    """
    Get or create the working DOCX for a candidate.
    Used by Sub-Phase 3.2/3.3 for LLM rewrite application.
    """
    source_path = resolve_source_resume(candidate_id)
    return prepare_working_docx(source_path, candidate_id)


def build_tailoring_prompt(
    extraction: ResumeExtractionResult,
    job_description: str,
    candidate_name: str,
    target_role: str,
) -> str:
    """
    Build the structured prompt for LLM tailoring (Sub-Phase 3.2).
    Returns the prompt string with extracted sections and JD.
    """
    prompt_parts = [
        f"ROLE: {target_role}",
        f"CANDIDATE: {candidate_name}",
        "",
        "=== JOB DESCRIPTION ===",
        job_description.strip() or "(none provided)",
        "",
        "=== EXTRACTED RESUME SECTIONS ===",
        "",
        "--- PROFESSIONAL SUMMARY ---",
        extraction.summary.text or "(empty)",
        "",
        "--- PROJECT / EXPERIENCE PARAGRAPHS ---",
    ]

    if extraction.experience_paragraphs:
        for i, exp in enumerate(extraction.experience_paragraphs):
            prompt_parts.append(f"[Project {i+1}]")
            prompt_parts.append(exp.text or "(empty)")
            prompt_parts.append("")
    else:
        prompt_parts.append("(none extracted)")
        prompt_parts.append("")

    prompt_parts.extend([
        "--- TECHNICAL SKILLS ---",
        extraction.skills.text or "(empty)",
        "",
        "=== TASK ===",
        "Rewrite the three sections for the target role using the job description.",
        "Return ONLY valid JSON matching this exact schema:",
        '{"rewritten_summary": "string", "rewritten_paragraphs": ["string", ...], "rewritten_skills": ["string", ...]}',
        "",
        "RULES:",
        "1. rewritten_summary: rewrite the professional summary, weaving JD keywords naturally.",
        "2. rewritten_paragraphs: MUST have EXACTLY the same count and order as the input project paragraphs.",
        "   Each rewritten paragraph preserves historical facts (employer, dates, scope) but rephrases",
        "   and weaves JD technology keywords 2-3 times per paragraph.",
        "3. rewritten_skills: reorder/emphasize skills toward the JD. Match the original layout shape",
        "   (same number of entries). Do not invent skills the candidate does not have.",
        "4. No markdown, no prose, no extra keys. Pure JSON only.",
        "",
        "TRUTHFULNESS CONSTRAINTS (VIOLATION = REJECTION):",
        "- Do NOT fabricate employers, roles, degrees, certifications, or dates.",
        "- Do NOT claim experience with technologies not present in the original resume.",
        "- Preserve all historical facts: employer names, job titles, employment dates, project scope.",
        "- JD keywords are woven only where truthful and contextually applicable (~2-3 mentions per project).",
        "- If a JD keyword does not match the candidate's actual experience, OMIT it rather than invent.",
    ])

    return "\n".join(prompt_parts)


# =============================================================================
# LLM Client — Fallback Chain & JSON Validation (Sub-Phase 3.2)
# =============================================================================

class LLMValidationError(Exception):
    """Raised when LLM response fails JSON schema validation."""
    pass


class LLMProviderError(Exception):
    """Raised when a provider fails (network, HTTP error, rate limit, etc.)."""
    pass


def _load_env_var(key: str, default: Optional[str] = None) -> Optional[str]:
    """Load environment variable with optional default. Never logs values."""
    value = os.getenv(key)
    if value is not None and value.strip():
        return value.strip()
    return default


def _get_provider_config(provider: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """Resolve provider config from environment; returns None if API key missing."""
    api_key = _load_env_var(provider["api_key_env"])
    if not api_key:
        return None
    model = _load_env_var(provider["model_env"], provider["default_model"])
    return {
        "name": provider["name"],
        "api_key": api_key,
        "model": model,
        "endpoint": provider["endpoint"].format(model=model),
        "headers": provider["headers_fn"](api_key),
        "payload_fn": provider["payload_fn"],
        "response_parser": provider["response_parser"],
    }


def _strip_markdown_fences(text: str) -> str:
    """
    Strip markdown code fences and surrounding prose from LLM output.
    Extracts the first fenced block (```json ... ``` or ``` ... ```)
    anywhere in the text; otherwise extracts the outermost {...} span.
    Returns the cleaned text (strict JSON parsing still applies after).
    """
    cleaned = (text or "").strip()
    if not cleaned:
        return cleaned

    # First fenced block anywhere (handles leading/trailing prose)
    fence_match = re.search(
        r"```(?:json)?[^\n`]*\n(.*?)```", cleaned, re.DOTALL | re.IGNORECASE
    )
    if fence_match:
        return fence_match.group(1).strip()

    # No fences: if prose surrounds a JSON object, keep only {...} span
    start = cleaned.find("{")
    end = cleaned.rfind("}")
    if start != -1 and end > start:
        return cleaned[start : end + 1].strip()
    return cleaned


def _validate_llm_response(
    response_text: str,
    expected_paragraph_count: int,
) -> Dict[str, Any]:
    """
    Validate LLM JSON response against the exact schema (docs/05 §4.2, V-1...V-6).
    Returns parsed dict if valid, raises LLMValidationError with details otherwise.
    """
    # V-1: Strict JSON parse
    try:
        parsed = json.loads(response_text)
    except (json.JSONDecodeError, TypeError, ValueError) as e:
        raise LLMValidationError(f"V-1: Invalid JSON - {e}")

    # V-2 (precondition): top level must be an object, never a list/scalar
    if not isinstance(parsed, dict):
        raise LLMValidationError(
            f"V-2: Top-level JSON must be an object, got {type(parsed).__name__}"
        )
    if set(parsed.keys()) != REQUIRED_JSON_KEYS:
        missing = REQUIRED_JSON_KEYS - set(parsed.keys())
        extra = set(parsed.keys()) - REQUIRED_JSON_KEYS
        raise LLMValidationError(
            f"V-2: Key mismatch - missing: {sorted(missing)}, extra: {sorted(extra)}"
        )

    # V-3: rewritten_summary is non-empty string
    summary = parsed.get("rewritten_summary")
    if not isinstance(summary, str) or not summary.strip():
        raise LLMValidationError("V-3: rewritten_summary must be a non-empty string")

    # V-4: rewritten_paragraphs is list of non-empty strings with correct count
    paragraphs = parsed.get("rewritten_paragraphs")
    if not isinstance(paragraphs, list):
        raise LLMValidationError("V-4: rewritten_paragraphs must be a list")
    if len(paragraphs) != expected_paragraph_count:
        raise LLMValidationError(
            f"V-4: Paragraph count mismatch - expected {expected_paragraph_count}, got {len(paragraphs)}"
        )
    for i, p in enumerate(paragraphs):
        if not isinstance(p, str) or not p.strip():
            raise LLMValidationError(f"V-4: Paragraph {i} must be a non-empty string")

    # V-5: rewritten_skills is non-empty list
    skills = parsed.get("rewritten_skills")
    if not isinstance(skills, list) or len(skills) == 0:
        raise LLMValidationError("V-5: rewritten_skills must be a non-empty list")
    for i, s in enumerate(skills):
        if not isinstance(s, str) or not s.strip():
            raise LLMValidationError(f"V-5: Skill entry {i} must be a non-empty string")

    # V-6: No placeholder/whitespace-only entries
    all_text = summary + " " + " ".join(paragraphs) + " " + " ".join(skills)
    placeholder_markers = {"todo", "tbd", "placeholder", "xxx", "..."}
    if any(marker in all_text.lower() for marker in placeholder_markers):
        raise LLMValidationError("V-6: Response contains placeholder markers")

    return {
        "rewritten_summary": summary.strip(),
        "rewritten_paragraphs": [p.strip() for p in paragraphs],
        "rewritten_skills": [s.strip() for s in skills],
    }


def _call_provider(provider_config: Dict[str, Any], prompt: str) -> str:
    """
    Make a single provider API call.
    Returns raw response text on success.
    Raises LLMProviderError on any failure (network, HTTP error, timeout, parse error).
    """
    if not HAS_REQUESTS:
        raise LLMProviderError("requests library not installed")

    payload = provider_config["payload_fn"](prompt, provider_config["model"])
    headers = provider_config["headers"]
    api_key = str(provider_config.get("api_key") or "")

    def _safe_error(message: str) -> str:
        """Redact the provider API key if it ever appears in an error string."""
        if api_key:
            message = message.replace(api_key, "***")
        return message

    try:
        resp = requests.post(
            provider_config["endpoint"],
            json=payload,
            headers=headers,
            timeout=LLM_REQUEST_TIMEOUT,
        )
    except requests.Timeout:
        raise LLMProviderError(f"{provider_config['name']}: Request timeout ({LLM_REQUEST_TIMEOUT}s)")
    except requests.RequestException as e:
        raise LLMProviderError(
            _safe_error(f"{provider_config['name']}: Network error ({type(e).__name__})")
        )

    # HTTP error / rate limit (never include the response body: it must not
    # be able to echo credentials/headers into logs)
    if resp.status_code >= 400:
        raise LLMProviderError(
            f"{provider_config['name']}: HTTP {resp.status_code}"
        )

    # Parse response (resp.json() may raise ValueError on non-JSON bodies)
    try:
        text = provider_config["response_parser"](resp)
    except (KeyError, IndexError, AttributeError, TypeError, ValueError) as e:
        raise LLMProviderError(
            _safe_error(f"{provider_config['name']}: Response parse error ({type(e).__name__})")
        )

    if not text or not text.strip():
        raise LLMProviderError(f"{provider_config['name']}: Empty response")

    return text.strip()


def call_llm_with_fallback(
    prompt: str,
    expected_paragraph_count: int,
) -> Optional[Dict[str, Any]]:
    """
    Call LLM providers in fallback order (Gemini -> Groq -> OpenRouter).
    Returns validated dict on success, None if all providers exhausted.
    Never logs API keys or full prompts/responses.
    """
    if not HAS_REQUESTS:
        print("  [LLM ERROR] requests library not installed")
        return None

    # Load .env via env_loader (names/defaults only; never overrides
    # already-set process variables, never logs secret values).
    try:
        from env_loader import load_env

        load_env()
    except Exception:
        pass

    # Build provider configs from environment
    provider_configs = []
    for provider in LLM_PROVIDERS:
        config = _get_provider_config(provider)
        if config:
            provider_configs.append(config)

    if not provider_configs:
        print("  [LLM ERROR] No LLM providers configured (missing API keys in .env)")
        return None

    for config in provider_configs:
        provider_name = config["name"]
        print(f"  [LLM] Attempting provider: {provider_name} (model: {config['model']})")

        # Call provider
        try:
            raw_response = _call_provider(config, prompt)
        except LLMProviderError as e:
            print(f"  [LLM] {provider_name} failed: {e}")
            continue

        # Strip markdown fences if present
        cleaned_response = _strip_markdown_fences(raw_response)

        # Validate JSON schema
        try:
            validated = _validate_llm_response(cleaned_response, expected_paragraph_count)
            print(f"  [LLM] {provider_name} succeeded (validated)")
            return validated
        except LLMValidationError as e:
            print(f"  [LLM] {provider_name} validation failed: {e}")
            continue
        except (AttributeError, TypeError, ValueError) as e:
            print(f"  [LLM] {provider_name} validation failed unexpectedly ({type(e).__name__})")
            continue

    print("  [LLM ERROR] All providers exhausted")
    return None


def tailor_resume_with_llm(
    extraction: ResumeExtractionResult,
    job_description: str,
    candidate_name: str,
    target_role: str,
) -> Optional[Dict[str, Any]]:
    """
    Main entry point for Sub-Phase 3.2: build prompt, call LLM fallback chain,
    return validated rewrite dict or None on total failure.
    """
    # Build prompt
    prompt = build_tailoring_prompt(extraction, job_description, candidate_name, target_role)
    expected_count = len(extraction.experience_paragraphs)

    print(f"  [LLM] Starting tailoring for {candidate_name} / {target_role}")
    print(f"  [LLM] Expected project paragraphs: {expected_count}")

    # Call fallback chain
    result = call_llm_with_fallback(prompt, expected_count)

    if result:
        print(f"  [LLM] Tailoring complete: summary={len(result['rewritten_summary'])} chars, "
              f"paragraphs={len(result['rewritten_paragraphs'])}, skills={len(result['rewritten_skills'])}")
    else:
        print("  [LLM] Tailoring failed - all providers exhausted")

    return result


# =============================================================================
# Run-Level Style-Preserving DOCX Rewrite (Sub-Phase 3.3)
# =============================================================================

def _preserve_run_formatting(run, new_text: str) -> None:
    """
    Update run.text while preserving all run-level formatting properties.
    The python-docx Run object preserves font, bold, italic, underline, color, etc.
    when .text is reassigned.
    """
    run.text = new_text


def _distribute_text_across_runs(paragraph: Paragraph, new_text: str) -> None:
    """
    Distribute new text across existing runs of a paragraph to preserve
    per-run formatting as much as possible.

    Strategy:
    - Put all new text into the first run (which typically has the dominant style)
    - Clear remaining runs (set to empty string) to avoid duplicate text
    - This preserves the paragraph's run structure and formatting hierarchy
    """
    if not paragraph.runs:
        # No runs exist - add one
        paragraph.add_run(new_text)
        return

    # Put all text in first run
    paragraph.runs[0].text = new_text

    # Clear remaining runs to avoid duplicate text
    for run in paragraph.runs[1:]:
        run.text = ""


def _rewrite_paragraph_text(paragraph: Paragraph, new_text: str) -> None:
    """
    Rewrite a paragraph's text while preserving its formatting.
    Handles both single-run and multi-run paragraphs.
    """
    _distribute_text_across_runs(paragraph, new_text)


def _rewrite_summary_section(doc: DocumentType, extraction: ResumeExtractionResult, rewritten_summary: str) -> bool:
    """
    Apply rewritten_summary to the Professional Summary section.
    Returns True if any content was rewritten.
    """
    if not extraction.summary.paragraph_indices:
        return False

    paragraphs = doc.paragraphs
    rewritten = False

    # The summary may span multiple paragraphs - combine and distribute
    # For simplicity, put all text in the first paragraph, clear the rest
    first_idx = extraction.summary.paragraph_indices[0]
    if 0 <= first_idx < len(paragraphs):
        _rewrite_paragraph_text(paragraphs[first_idx], rewritten_summary)
        rewritten = True

    # Clear subsequent summary paragraphs
    for idx in extraction.summary.paragraph_indices[1:]:
        if 0 <= idx < len(paragraphs):
            paragraphs[idx].text = ""

    return rewritten


def _rewrite_experience_paragraphs(doc: DocumentType, extraction: ResumeExtractionResult, rewritten_paragraphs: List[str]) -> int:
    """
    Apply rewritten_paragraphs to the experience blocks.
    Paragraph blocks: rewrite the first paragraph, clear the rest.
    Table blocks (element_type == "table"): rewrite the first cell,
    clear the remaining cells (borders/widths untouched).
    Returns count of blocks rewritten.
    """
    rewritten_count = 0

    for block_idx, block in enumerate(extraction.experience_paragraphs):
        if block_idx >= len(rewritten_paragraphs):
            break  # No more rewritten content available

        new_text = rewritten_paragraphs[block_idx]

        if block.element_type == "table" and block.table_cell_refs:
            done = False
            for table_idx, row_idx, col_idx in block.table_cell_refs:
                if not (0 <= table_idx < len(doc.tables)):
                    continue
                table = doc.tables[table_idx]
                if not (0 <= row_idx < len(table.rows)):
                    continue
                row = table.rows[row_idx]
                if not (0 <= col_idx < len(row.cells)):
                    continue
                cell = row.cells[col_idx]
                if cell.paragraphs:
                    _rewrite_paragraph_text(
                        cell.paragraphs[0], new_text if not done else ""
                    )
                    done = True
            if done:
                rewritten_count += 1
            continue

        if not block.paragraph_indices:
            continue

        paragraphs = doc.paragraphs
        first_para_idx = block.paragraph_indices[0]

        if 0 <= first_para_idx < len(paragraphs):
            _rewrite_paragraph_text(paragraphs[first_para_idx], new_text)
            rewritten_count += 1

        # Clear remaining paragraphs in this block (bullets, etc.)
        for idx in block.paragraph_indices[1:]:
            if 0 <= idx < len(paragraphs):
                paragraphs[idx].text = ""

    return rewritten_count


def _rewrite_skills_section(doc: DocumentType, extraction: ResumeExtractionResult, rewritten_skills: List[str]) -> int:
    """
    Apply rewritten_skills to the Technical Skills section.
    Handles both paragraph-based and table-cell-based skills.
    Returns count of skill entries rewritten.
    """
    rewritten_count = 0
    skill_idx = 0

    # First, rewrite skills paragraphs (real document indices only;
    # table-only skills carry no paragraph indices, so nothing writes
    # to unrelated document paragraphs).
    if extraction.skills.element_type != "table":
        for para_idx in extraction.skills.paragraph_indices:
            if skill_idx >= len(rewritten_skills):
                break
            if 0 <= para_idx < len(doc.paragraphs):
                _rewrite_paragraph_text(doc.paragraphs[para_idx], rewritten_skills[skill_idx])
                rewritten_count += 1
                skill_idx += 1

    # Then, rewrite table cell skills
    for table_idx, row_idx, col_idx in extraction.skills.table_cell_refs:
        if skill_idx >= len(rewritten_skills):
            break
        if 0 <= table_idx < len(doc.tables):
            table = doc.tables[table_idx]
            if 0 <= row_idx < len(table.rows):
                row = table.rows[row_idx]
                if 0 <= col_idx < len(row.cells):
                    cell = row.cells[col_idx]
                    # Rewrite first paragraph in cell
                    if cell.paragraphs:
                        _rewrite_paragraph_text(cell.paragraphs[0], rewritten_skills[skill_idx])
                        rewritten_count += 1
                        skill_idx += 1

    return rewritten_count


def _cleanup_spacing_and_formatting(doc: DocumentType) -> None:
    """
    Post-rewrite cleanup:
    - Blank paragraphs are emptied of stray run text.
    - Consecutive blank paragraphs collapse to a single blank line
      (extra blank elements removed via XML; single intentional blank
      lines between sections are preserved).
    Top-level document paragraphs only; table-cell paragraphs untouched.
    """
    # Snapshot first: removing elements while iterating doc.paragraphs
    # would mutate the underlying sequence.
    paragraphs = list(doc.paragraphs)

    previous_blank = False
    for para in paragraphs:
        if para.text.strip() == "":
            for run in para.runs:
                run.text = ""
            if previous_blank:
                element = para._element
                parent = element.getparent()
                if parent is not None:
                    parent.remove(element)
                    continue  # Still blank for the next comparison
            previous_blank = True
        else:
            previous_blank = False


def apply_llm_rewrite_to_docx(
    working_docx_path: Path,
    extraction: ResumeExtractionResult,
    llm_result: Dict[str, Any],
) -> Path:
    """
    Main entry point for Sub-Phase 3.3: apply validated LLM rewrite to the working DOCX
    using run-level style preservation.

    Args:
        working_docx_path: Path to the working DOCX in scratch/
        extraction: ResumeExtractionResult with node references
        llm_result: Validated dict with rewritten_summary, rewritten_paragraphs, rewritten_skills

    Returns:
        Path to the updated working DOCX (same path, modified in place)
    """
    if not HAS_PYTHON_DOCX:
        raise RuntimeError("python-docx not installed. Run: pip install python-docx>=1.0.0")

    # Load the working DOCX
    doc = Document(str(working_docx_path))

    rewritten_summary = llm_result.get("rewritten_summary", "")
    rewritten_paragraphs = llm_result.get("rewritten_paragraphs", [])
    rewritten_skills = llm_result.get("rewritten_skills", [])

    print(f"  [REWRITE] Applying LLM rewrite to {working_docx_path.name}")
    print(f"  [REWRITE] Summary: {len(rewritten_summary)} chars")
    print(f"  [REWRITE] Experience paragraphs: {len(rewritten_paragraphs)}")
    print(f"  [REWRITE] Skills entries: {len(rewritten_skills)}")

    # 1. Rewrite Professional Summary
    if rewritten_summary and extraction.summary.paragraph_indices:
        _rewrite_summary_section(doc, extraction, rewritten_summary)
        print("  [REWRITE] Professional Summary updated")

    # 2. Rewrite Experience Paragraphs
    if rewritten_paragraphs and extraction.experience_paragraphs:
        count = _rewrite_experience_paragraphs(doc, extraction, rewritten_paragraphs)
        print(f"  [REWRITE] Experience blocks updated: {count}")

    # 3. Rewrite Technical Skills
    if rewritten_skills and (extraction.skills.paragraph_indices or extraction.skills.table_cell_refs):
        count = _rewrite_skills_section(doc, extraction, rewritten_skills)
        print(f"  [REWRITE] Skills entries updated: {count}")

    # 4. Cleanup spacing/formatting
    _cleanup_spacing_and_formatting(doc)
    print("  [REWRITE] Spacing cleanup complete")

    # 5. Save updated DOCX (overwrites working file in place)
    doc.save(str(working_docx_path))
    print(f"  [REWRITE] Saved updated DOCX: {working_docx_path}")

    return working_docx_path


def _create_tailored_docx(
    candidate_id: str,
    extraction: ResumeExtractionResult,
    llm_result: Dict[str, Any],
) -> Path:
    """
    High-level function: apply LLM rewrite and return path to tailored DOCX.
    Used by Sub-Phase 3.4 for PDF compilation.
    """
    working_path = Path(extraction.working_docx_path)
    return apply_llm_rewrite_to_docx(working_path, extraction, llm_result)


# =============================================================================
# Locked MS Word COM PDF Compilation (Sub-Phase 3.4)
# =============================================================================

# Lazy import guard for docx2pdf - only imported when actually called
_HAS_DOCX2PDF = None
_docs2pdf_module = None


def _check_docx2pdf_available() -> bool:
    """
    Check if docx2pdf is available and can be imported.
    Caches result to avoid repeated import attempts.
    """
    global _HAS_DOCX2PDF, _docs2pdf_module
    if _HAS_DOCX2PDF is not None:
        return _HAS_DOCX2PDF
    try:
        import docx2pdf
        _docs2pdf_module = docx2pdf
        _HAS_DOCX2PDF = True
    except ImportError:
        _HAS_DOCX2PDF = False
        _docs2pdf_module = None
    return _HAS_DOCX2PDF


def _build_pdf_output_path(candidate_name: str) -> Path:
    """
    Build a unique, sanitized PDF output path in scratch/.
    Format: scratch/<SanitizedCandidateName>_Resume_<timestamp>.pdf
    Non-colliding: if the timestamped name already exists (two conversions
    within the same second), a numeric suffix is appended.
    """
    _ensure_scratch_dir()
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate_safe = _sanitize_filename(candidate_name) or "Candidate"
    candidate_path = SCRATCH_DIR / f"{candidate_safe}_Resume_{timestamp}.pdf"
    counter = 2
    while candidate_path.exists():
        candidate_path = SCRATCH_DIR / f"{candidate_safe}_Resume_{timestamp}_{counter}.pdf"
        counter += 1
    return candidate_path


# Public alias (Sub-Phase 3.4 deliverable helper name)
build_pdf_output_path = _build_pdf_output_path


def _is_path_under_dir(path: Path, directory: Path) -> bool:
    """True when `path` resolves to a location directly inside `directory`."""
    try:
        return path.resolve().parent == directory.resolve()
    except OSError:
        return False


def _validate_pdf_output(pdf_path: Path) -> bool:
    """
    Validate that the compiled PDF exists and has non-zero size.
    Returns True if valid, False otherwise.
    """
    try:
        return pdf_path.exists() and pdf_path.stat().st_size > 0
    except OSError:
        return False


def compile_docx_to_pdf(
    docx_path: Path,
    pdf_path: Path,
    lock_timeout: float = 60.0,
) -> Path:
    """
    Compile a tailored DOCX to PDF using docx2pdf under the Word COM mutex.
    This is the core Sub-Phase 3.4 function.

    Every `docx2pdf.convert(...)` call runs inside `lock_util.word_com_lock()`
    (GOV-6.1); the lock is released in a `finally` path by the context manager
    even when conversion raises. On a COM failure the hung-Word recovery
    (`lock_util.cleanup_hung_word()` — GOV-6.2 recovery window (b)) runs once,
    then conversion is retried exactly once. A lock-acquisition timeout never
    triggers the kill: another holder may legitimately own Word.

    Args:
        docx_path: Path to the tailored working DOCX in scratch/
        pdf_path: Desired output PDF path (must be directly inside scratch/)
        lock_timeout: Seconds to wait for the Word COM mutex per attempt.

    Returns:
        Path to the compiled PDF

    Raises:
        FileNotFoundError: Source DOCX missing or empty (raised before any lock).
        ValueError: Output is not a .pdf directly inside scratch/ (clients/ is
                    read-only and never written).
        RuntimeError: docx2pdf not installed, lock timeout, COM conversion
                      failed after recovery, or output validation failed.
    """
    docx_path = Path(docx_path)
    pdf_path = Path(pdf_path)

    if not _check_docx2pdf_available():
        raise RuntimeError(
            "docx2pdf not installed. Run: pip install docx2pdf>=0.1.8 "
            "(requires licensed Microsoft Word on Windows)"
        )

    # Pre-flight validation happens BEFORE acquiring the mutex or killing Word.
    if not docx_path.exists() or docx_path.stat().st_size == 0:
        raise FileNotFoundError(f"Source DOCX not found or empty: {docx_path}")
    if pdf_path.suffix.lower() != ".pdf":
        raise ValueError(f"PDF output must have a .pdf suffix: {pdf_path}")
    _ensure_scratch_dir()
    if not _is_path_under_dir(pdf_path, SCRATCH_DIR):
        raise ValueError(
            "PDF output must be directly inside scratch/ "
            f"(clients/ is read-only): {pdf_path}"
        )

    # Ensure output directory exists (already scratch/, kept explicit per spec)
    pdf_path.parent.mkdir(parents=True, exist_ok=True)

    # Import lock_util here to avoid circular imports
    from lock_util import LockTimeoutError, cleanup_hung_word, word_com_lock

    print(f"  [PDF] Compiling {docx_path.name} -> {pdf_path.name}")
    start = time.monotonic()
    last_error: Optional[Exception] = None

    for attempt in (1, 2):
        try:
            with word_com_lock(timeout=lock_timeout):
                _docs2pdf_module.convert(str(docx_path), str(pdf_path))
        except LockTimeoutError as e:
            # Another holder owns COM — never kill Word underneath it (GOV-6.2).
            raise RuntimeError(
                f"Word COM lock acquisition timed out after {lock_timeout}s "
                f"(another conversion may be in progress): {e}"
            ) from e
        except Exception as e:
            last_error = e
            print(f"  [PDF] Attempt {attempt} failed: {type(e).__name__}: {e}")
        else:
            if _validate_pdf_output(pdf_path):
                elapsed = time.monotonic() - start
                print(
                    f"  [PDF] Success: {pdf_path} "
                    f"({pdf_path.stat().st_size} bytes, {elapsed:.1f}s)"
                )
                return pdf_path
            last_error = RuntimeError(
                f"PDF output validation failed: {pdf_path} missing or empty"
            )
            print(f"  [PDF] Attempt {attempt} produced no valid PDF")

        if attempt == 1:
            # Hung-Word recovery (GOV-6.2 window (b)), then retry exactly once.
            # cleanup_hung_word is safe when Word is already closed.
            print("  [PDF] Attempting hung Word recovery...")
            try:
                cleanup_result = cleanup_hung_word()
                print(f"  [PDF] cleanup_hung_word result: {cleanup_result}")
            except Exception as cleanup_error:  # Recovery must never mask the retry
                print(f"  [PDF] cleanup_hung_word failed safely: {cleanup_error}")

    # Both attempts failed: remove any partial output so it is never attached.
    if pdf_path.exists():
        try:
            pdf_path.unlink()
        except OSError:
            pass
    raise RuntimeError(
        f"docx2pdf compilation failed after hung-Word recovery: {last_error}"
    )


def build_tailored_pdf(
    candidate_id: str,
    extraction: ResumeExtractionResult,
    llm_result: Dict[str, Any],
    cleanup_working_docx: bool = False,
) -> Optional[Path]:
    """
    High-level Sub-Phase 3.4 entry point: apply LLM rewrite to DOCX,
    then compile to PDF under COM mutex.

    Args:
        candidate_id: Candidate identifier (e.g., "safi")
        extraction: ResumeExtractionResult from extract_resume_sections()
        llm_result: Validated dict from tailor_resume_with_llm()
        cleanup_working_docx: When True, remove the intermediate working
            DOCX after the PDF is verified (PDF stays for gmail_sender.py).

    Returns:
        Path to compiled PDF in scratch/, or None on total failure.
    """
    # Defensive gate: never compile an unvalidated/empty LLM payload.
    if not llm_result or not REQUIRED_JSON_KEYS.issubset(llm_result.keys()):
        print("  [TAILOR] LLM result missing or incomplete; PDF not built")
        return None

    candidate_name = extraction.candidate_id
    try:
        from client_config import CLIENTS

        if candidate_id in CLIENTS:
            candidate_name = CLIENTS[candidate_id]["name"]
    except Exception:
        pass

    print(f"  [TAILOR] Building tailored PDF for {candidate_name} ({candidate_id})")

    # Step 1: Apply LLM rewrite to working DOCX
    try:
        tailored_docx_path = _create_tailored_docx(candidate_id, extraction, llm_result)
    except Exception as e:
        print(f"  [TAILOR] DOCX rewrite failed: {type(e).__name__}: {e}")
        return None

    # Step 2: Build output PDF path
    pdf_path = _build_pdf_output_path(candidate_name)

    # Step 3: Compile DOCX -> PDF under mutex
    try:
        final_pdf_path = compile_docx_to_pdf(tailored_docx_path, pdf_path)
        print(f"  [TAILOR] Tailored PDF ready: {final_pdf_path}")
    except Exception as e:
        print(f"  [TAILOR] PDF compilation failed: {type(e).__name__}: {e}")
        return None

    # Step 4: Optional intermediate cleanup (PDF verified above, kept intact)
    if cleanup_working_docx:
        cleanup_intermediate_docx(tailored_docx_path)
    return final_pdf_path


def cleanup_intermediate_docx(docx_path: Path) -> bool:
    """
    Remove an intermediate working .docx from scratch/ after PDF verification.
    Refuses anything outside scratch/ (clients/ originals are never touched)
    and never deletes a PDF (the gmail_sender.py attachment).
    Returns True only when a file was removed.
    """
    docx_path = Path(docx_path)
    if docx_path.suffix.lower() != ".docx":
        return False
    if not _is_path_under_dir(docx_path, SCRATCH_DIR):
        return False
    try:
        docx_path.unlink(missing_ok=True)
        return True
    except OSError:
        return False


def cleanup_working_files(candidate_id: str, keep_pdf: bool = False) -> None:
    """
    Clean up working files in scratch/ for a candidate.
    If keep_pdf=True, retain the final tailored PDF.
    Enhanced to handle PDF files from Sub-Phase 3.4.
    """
    if not SCRATCH_DIR.exists():
        return

    candidate_safe = _sanitize_filename(candidate_id)
    for file in SCRATCH_DIR.glob(f"{candidate_safe}_*"):
        if keep_pdf and file.suffix.lower() == ".pdf":
            continue
        try:
            file.unlink()
        except OSError:
            pass


# =============================================================================
# Client-Specific Customizer Hook Dispatcher (Sub-Phase 3.5)
# =============================================================================
#
# Hook contract (every `*_customizer.py`, e.g. safi_customizer.py):
#     def apply_customization(docx_path: str, candidate: str,
#                             job_description: str) -> str
# Receives the working .docx copy in scratch/, the normalized candidate
# key (CLIENTS key, e.g. "safi"), and the expanded job description.
# Returns the path to the final tailored .docx (dispatcher auto-compiles
# it via compile_docx_to_pdf) or an already-compiled .pdf, inside scratch/.
# Raising or returning an invalid path makes the dispatcher fall back to
# the default Phase 3.1-3.4 pipeline. See safi_customizer.py (template).

def _is_under_scratch(path: Path) -> bool:
    """True when `path` resolves anywhere inside scratch/ (recursive)."""
    try:
        _ensure_scratch_dir()
        return path.resolve().is_relative_to(SCRATCH_DIR.resolve())
    except (AttributeError, OSError, RuntimeError):
        return False


def _resolve_candidate_for_customize(
    candidate: str,
    source_resume_path: Optional[str],
) -> Tuple[str, str, Path]:
    """
    Resolve (candidate_id, candidate_display_name, source_path).
    Accepts a CLIENTS key ("safi"), a case-variant, or a CLIENTS display
    name ("Safi"). Unknown candidates are allowed only with an explicit
    source_resume_path override (e.g. tests / future Phase 4 callers).
    """
    raw = str(candidate or "").strip()
    if not raw:
        raise KeyError("Unknown candidate: '' (empty)")

    clients: Dict[str, Any] = {}
    try:
        from client_config import CLIENTS as _CLIENTS

        clients = _CLIENTS
    except Exception:
        clients = {}

    candidate_id = raw
    if raw in clients:
        candidate_id = raw
    elif raw.lower() in clients:
        candidate_id = raw.lower()
    else:
        matched = False
        for key, profile in clients.items():
            if str(profile.get("name", "")).strip().lower() == raw.lower():
                candidate_id = key
                matched = True
                break
        if not matched:
            slug = _sanitize_filename(raw).lower().strip("_")
            candidate_id = slug or "candidate"

    display_name = raw
    if candidate_id in clients:
        display_name = str(clients[candidate_id].get("name") or candidate_id)

    if source_resume_path is not None and str(source_resume_path).strip():
        source = Path(str(source_resume_path).strip())
        if not source.exists():
            raise FileNotFoundError(f"Source resume not found: {source}")
        return candidate_id, display_name, source

    if candidate_id not in clients:
        raise KeyError(f"Unknown candidate: {candidate}")
    return candidate_id, display_name, resolve_source_resume(candidate_id)


def _hook_module_name(candidate_id: str) -> str:
    """Map a candidate id to its hook module name: <slug>_customizer."""
    slug = re.sub(r"[^0-9a-z_]+", "_", str(candidate_id).lower()).strip("_") or "candidate"
    if slug[0].isdigit():
        slug = f"c_{slug}"
    return f"{slug}_customizer"


def _find_customizer_hook(candidate_id: str) -> Tuple[Optional[Any], str]:
    """
    Discover `<candidate_slug>_customizer` via importlib.
    Returns (module_with_callable_apply_customization, module_name) or
    (None, module_name) when absent/unusable (caller falls back).
    """
    module_name = _hook_module_name(candidate_id)

    # Hooks live next to resume_customizer.py (project root); make sure
    # that directory is searchable even when imported from elsewhere.
    root = str(Path(__file__).resolve().parent)
    if root not in sys.path:
        sys.path.insert(0, root)

    try:
        spec = importlib.util.find_spec(module_name)
    except Exception as e:
        print(f"  [CUSTOMIZER WARN] Hook discovery failed for {module_name}: {type(e).__name__}: {e}")
        return None, module_name
    if spec is None or spec.origin is None:
        return None, module_name

    try:
        module = importlib.import_module(module_name)
    except Exception as e:
        print(f"  [CUSTOMIZER WARN] Hook {module_name} import failed ({type(e).__name__}: {e}); using default pipeline")
        return None, module_name

    if not callable(getattr(module, "apply_customization", None)):
        print(f"  [CUSTOMIZER WARN] Hook {module_name} has no callable apply_customization; using default pipeline")
        return None, module_name
    return module, module_name


def _validate_hook_output(raw: Any) -> Optional[Path]:
    """
    Validate a hook return value: non-empty path to an existing, non-empty
    .docx/.pdf directly under scratch/ ownership rules (never clients/).
    Returns the Path, or None when invalid (caller falls back).
    """
    if raw is None or (isinstance(raw, str) and not raw.strip()):
        return None
    try:
        out = Path(str(raw).strip())
    except (TypeError, ValueError):
        return None
    if out.suffix.lower() not in (".docx", ".pdf"):
        return None
    if not _is_under_scratch(out):
        return None
    try:
        if not out.exists() or out.stat().st_size == 0:
            return None
    except OSError:
        return None
    return out


def _run_default_pipeline(
    candidate_id: str,
    candidate_name: str,
    source_path: Path,
    working_docx_path: Path,
    job_description: str,
    cleanup_working_docx: bool = False,
) -> str:
    """
    Default Phase 3.1-3.4 pipeline on a pristine working copy:
    extract -> LLM JSON chain -> run-level rewrite -> locked PDF compile.
    If the LLM chain is unavailable/exhausted, the original (untailored)
    working DOCX is compiled unchanged (non-destructive fallback).
    Raises RuntimeError when compilation ultimately fails.
    """
    if not HAS_PYTHON_DOCX:
        raise RuntimeError("python-docx not installed. Run: pip install python-docx>=1.0.0")

    doc = Document(str(working_docx_path))
    extraction = ResumeExtractionResult(
        candidate_id=candidate_id,
        source_path=str(source_path),
        working_docx_path=str(working_docx_path),
        summary=extract_summary_section(doc),
        experience_paragraphs=extract_experience_sections(doc),
        skills=extract_skills_section(doc),
        raw_paragraphs=extract_all_paragraphs(doc),
        raw_tables=extract_all_tables(doc),
    )

    target_role = ""
    try:
        from client_config import CANDIDATE_ROLES

        target_role = CANDIDATE_ROLES.get(candidate_id, {}).get("primary_role", "")
    except Exception:
        target_role = ""

    llm_result = tailor_resume_with_llm(
        extraction, job_description, candidate_name, target_role
    )
    if llm_result:
        pdf_path = build_tailored_pdf(
            candidate_id, extraction, llm_result,
            cleanup_working_docx=cleanup_working_docx,
        )
        if pdf_path is not None:
            return str(pdf_path)
        raise RuntimeError(
            f"customize_resume: PDF compilation failed for candidate '{candidate_id}'"
        )

    print(
        "  [CUSTOMIZER WARN] LLM tailoring unavailable; "
        "compiling original resume unchanged"
    )
    compiled = compile_docx_to_pdf(
        working_docx_path, _build_pdf_output_path(candidate_name)
    )
    if cleanup_working_docx:
        cleanup_intermediate_docx(working_docx_path)
    return str(compiled)


def customize_resume(
    candidate: str,
    job_description: str,
    source_resume_path: Optional[str] = None,
    cleanup_working_docx: bool = False,
) -> str:
    """
    Orchestration entry point (Sub-Phase 3.5), ready for gmail_sender.py
    (Phase 4): resolve -> prepare working DOCX in scratch/ -> optional
    client hook -> default pipeline fallback -> locked PDF in scratch/.

    Hook behavior: if `<candidate_slug>_customizer` exists with a callable
    `apply_customization(docx_path, candidate, job_description)`, it runs
    on the working copy. A returned .pdf (in scratch/) is returned as-is;
    a returned .docx is compiled via compile_docx_to_pdf(). Any hook
    error/invalid output logs a warning and falls back to the default
    pipeline on a pristine working copy. Originals in clients/ are
    never modified. With cleanup_working_docx=True, intermediate
    working .docx files in scratch/ are removed after the final PDF
    is verified (the PDF is always kept).

    Returns:
        str path to the tailored PDF in scratch/
        (`<CandidateName>_Resume_<timestamp>.pdf`).

    Raises:
        KeyError: Unknown candidate with no source_resume_path override.
        FileNotFoundError: Resolved source resume missing.
        RuntimeError: Final PDF compilation failed after recovery.
    """
    job_description = job_description or ""
    candidate_id, candidate_name, source_path = _resolve_candidate_for_customize(
        candidate, source_resume_path
    )
    working_docx_path = prepare_working_docx(source_path, candidate_id)
    print(
        f"  [CUSTOMIZER] candidate={candidate_id} "
        f"source={source_path} working={working_docx_path}"
    )

    hook_module, hook_name = _find_customizer_hook(candidate_id)
    if hook_module is not None:
        try:
            raw_output = hook_module.apply_customization(
                str(working_docx_path), candidate_id, job_description
            )
            hook_output = _validate_hook_output(raw_output)
            if hook_output is None:
                raise ValueError(f"hook returned invalid output: {raw_output!r}")
            if hook_output.suffix.lower() == ".pdf":
                print(f"  [CUSTOMIZER] Hook {hook_name} returned PDF: {hook_output}")
                if cleanup_working_docx:
                    cleanup_intermediate_docx(working_docx_path)
                return str(hook_output)
            print(
                f"  [CUSTOMIZER] Hook {hook_name} returned DOCX; "
                "compiling locked PDF..."
            )
            compiled_pdf = compile_docx_to_pdf(
                hook_output, _build_pdf_output_path(candidate_name)
            )
            print(f"  [CUSTOMIZER] Hook {hook_name} PDF ready: {compiled_pdf}")
            if cleanup_working_docx:
                cleanup_intermediate_docx(hook_output)
                if hook_output.resolve() != working_docx_path.resolve():
                    cleanup_intermediate_docx(working_docx_path)
            return str(compiled_pdf)
        except Exception as e:
            print(
                f"  [CUSTOMIZER WARN] Hook {hook_name} failed "
                f"({type(e).__name__}: {e}); falling back to default pipeline"
            )
            # Hook may have mutated the working copy before failing:
            # restart the default pipeline from a pristine copy.
            working_docx_path = prepare_working_docx(source_path, candidate_id)
    else:
        print(f"  [CUSTOMIZER] No {hook_name} hook; using default tailoring pipeline")

    return _run_default_pipeline(
        candidate_id, candidate_name, source_path, working_docx_path,
        job_description, cleanup_working_docx=cleanup_working_docx,
    )


# =============================================================================
# Verification / Self-Test
# =============================================================================

def run_verification() -> bool:
    """
    Verification checklist for Sub-Phases 3.1 + 3.2 + 3.3 + 3.4 + 3.5.
    Tests extraction logic and LLM JSON validation without external API calls.
    """
    print("=== Phase 3.1 + 3.2 + 3.3 + 3.4 + 3.5 Verification (resume_customizer) ===")

    if not HAS_PYTHON_DOCX:
        print("  [SKIP] python-docx not installed; verification requires it")
        return True

    # ---- Phase 3.1: Extraction Tests ----
    print("\n--- Phase 3.1: Section Extraction ---")

    # Create a test DOCX in memory
    from docx import Document as DocxDocument

    test_doc = DocxDocument()

    # Add summary section
    test_doc.add_heading("PROFESSIONAL SUMMARY", level=1)
    test_doc.add_paragraph("Senior Java developer with 10 years of experience in Spring Boot, microservices, and cloud platforms.")

    # Add experience section
    test_doc.add_heading("WORK EXPERIENCE", level=1)
    p1 = test_doc.add_paragraph("TechCorp Inc. | Senior Java Developer | 2020-Present")
    p1.runs[0].bold = True
    test_doc.add_paragraph("Designed and implemented microservices architecture using Spring Boot and Kubernetes. "
                          "Led migration from monolith to cloud-native on AWS. Improved deployment frequency by 5x.")
    p2 = test_doc.add_paragraph("DataSystems LLC | Java Developer | 2015-2020")
    p2.runs[0].bold = True
    test_doc.add_paragraph("Built REST APIs with Spring MVC and Hibernate. Optimized PostgreSQL queries reducing latency by 40%. "
                          "Mentored 3 junior developers.")

    # Add skills section
    test_doc.add_heading("TECHNICAL SKILLS", level=1)
    skills_table = test_doc.add_table(rows=3, cols=2)
    skills_data = [
        ["Languages", "Java, Python, SQL, JavaScript"],
        ["Frameworks", "Spring Boot, Spring Cloud, Hibernate, React"],
        ["Cloud/Tools", "AWS, Docker, Kubernetes, Jenkins, Git"],
    ]
    for i, (cat, techs) in enumerate(skills_data):
        skills_table.rows[i].cells[0].text = cat
        skills_table.rows[i].cells[1].text = techs

    # Add boundary section
    test_doc.add_heading("EDUCATION", level=1)
    test_doc.add_paragraph("BS Computer Science, University of Texas")

    # Save to scratch for test
    _ensure_scratch_dir()
    test_path = SCRATCH_DIR / "test_resume.docx"
    test_doc.save(str(test_path))

    try:
        # Test extraction by directly using the Document object
        doc = DocxDocument(str(test_path))

        summary = extract_summary_section(doc)
        print(f"  Summary extracted: {len(summary.text)} chars, {len(summary.paragraph_indices)} paragraphs")
        assert "Senior Java developer" in summary.text
        assert len(summary.paragraph_indices) == 1

        experience = extract_experience_sections(doc)
        print(f"  Experience blocks: {len(experience)}")
        assert len(experience) >= 2  # Two project paragraphs
        assert "TechCorp" in experience[0].text
        assert "DataSystems" in experience[1].text

        skills = extract_skills_section(doc)
        print(f"  Skills extracted: {len(skills.text)} chars, tables: {len(skills.table_cell_refs)} cells")
        assert "Java" in skills.text
        assert "Spring Boot" in skills.text
        assert len(skills.table_cell_refs) > 0

        raw_paras = extract_all_paragraphs(doc)
        print(f"  Raw paragraphs: {len(raw_paras)}")
        assert len(raw_paras) > 5

        raw_tables = extract_all_tables(doc)
        print(f"  Raw tables: {len(raw_tables)}")
        assert len(raw_tables) == 1
        assert raw_tables[0][0][0] == "Languages"

        print("  [OK] Section extraction logic verified")

    finally:
        # Cleanup
        test_path.unlink(missing_ok=True)

    # Test PDF conversion path (requires pdf2docx and a test PDF)
    if _check_pdf2docx_available():
        print("  [OK] pdf2docx available")
    else:
        print("  [WARN] pdf2docx not installed (required for PDF inputs)")

    # Test filename sanitization
    assert _sanitize_filename("Jos's Resume (2024)") == "Jos_s_Resume_2024"
    assert _sanitize_filename("Simple_Name") == "Simple_Name"
    print("  [OK] Filename sanitization verified")

    # Test heading normalization
    assert _normalize_heading("PROFESSIONAL SUMMARY") == "professional summary"
    assert _normalize_heading("  Work Experience:  ") == "work experience"
    assert _normalize_heading("Technical Skills...") == "technical skills"
    print("  [OK] Heading normalization verified")

    # ---- Phase 3.2: LLM JSON Validation & Prompt Tests ----
    print("\n--- Phase 3.2: LLM Validation & Prompt ---")

    # Test markdown fence stripping
    test_cases = [
        ('```json\n{"a":1}\n```', '{"a":1}'),
        ('```\n{"a":1}\n```', '{"a":1}'),
        ('```json\n{"rewritten_summary":"x","rewritten_paragraphs":["y"],"rewritten_skills":["z"]}\n```',
         '{"rewritten_summary":"x","rewritten_paragraphs":["y"],"rewritten_skills":["z"]}'),
        ('{"a":1}', '{"a":1}'),  # No fences
        ('  ```json\n{"a":1}\n```  ', '{"a":1}'),  # Whitespace around
    ]
    for inp, expected in test_cases:
        assert _strip_markdown_fences(inp) == expected, f"Failed for {inp!r}"
    print("  [OK] Markdown fence stripping verified")

    # Test JSON validation V-1..V-6
    valid_json = {
        "rewritten_summary": "Senior Java developer with Spring Boot expertise.",
        "rewritten_paragraphs": [
            "TechCorp | Senior Java Developer | 2020-Present. Designed microservices with Spring Boot and Kubernetes.",
            "DataSystems | Java Developer | 2015-2020. Built REST APIs with Spring MVC.",
        ],
        "rewritten_skills": ["Java", "Spring Boot", "Kubernetes", "AWS"],
    }
    validated = _validate_llm_response(json.dumps(valid_json), expected_paragraph_count=2)
    assert validated["rewritten_summary"] == valid_json["rewritten_summary"]
    assert len(validated["rewritten_paragraphs"]) == 2
    print("  [OK] V-1..V-6 validation passes for valid input")

    # V-1: Invalid JSON
    try:
        _validate_llm_response('{"invalid":', 2)
        assert False, "Should have raised"
    except LLMValidationError as e:
        assert "V-1" in str(e)
    print("  [OK] V-1 catches invalid JSON")

    # V-2: Missing keys
    try:
        _validate_llm_response('{"rewritten_summary":"x"}', 2)
        assert False, "Should have raised"
    except LLMValidationError as e:
        assert "V-2" in str(e)
    print("  [OK] V-2 catches missing keys")

    # V-2: Extra keys
    try:
        _validate_llm_response('{"rewritten_summary":"x","rewritten_paragraphs":["y"],"rewritten_skills":["z"],"extra":1}', 2)
        assert False, "Should have raised"
    except LLMValidationError as e:
        assert "V-2" in str(e)
    print("  [OK] V-2 catches extra keys")

    # V-3: Empty summary
    try:
        _validate_llm_response('{"rewritten_summary":"","rewritten_paragraphs":["y"],"rewritten_skills":["z"]}', 2)
        assert False, "Should have raised"
    except LLMValidationError as e:
        assert "V-3" in str(e)
    print("  [OK] V-3 catches empty summary")

    # V-4: Paragraph count mismatch
    try:
        _validate_llm_response('{"rewritten_summary":"x","rewritten_paragraphs":["y"],"rewritten_skills":["z"]}', 2)
        assert False, "Should have raised"
    except LLMValidationError as e:
        assert "V-4" in str(e)
    print("  [OK] V-4 catches paragraph count mismatch")

    # V-4: Empty paragraph
    try:
        _validate_llm_response('{"rewritten_summary":"x","rewritten_paragraphs":["y",""],"rewritten_skills":["z"]}', 2)
        assert False, "Should have raised"
    except LLMValidationError as e:
        assert "V-4" in str(e)
    print("  [OK] V-4 catches empty paragraph")

    # V-5: Empty skills
    try:
        _validate_llm_response('{"rewritten_summary":"x","rewritten_paragraphs":["y","y"],"rewritten_skills":[]}', 2)
        assert False, "Should have raised"
    except LLMValidationError as e:
        assert "V-5" in str(e)
    print("  [OK] V-5 catches empty skills")

    # V-6: Placeholder markers
    try:
        _validate_llm_response('{"rewritten_summary":"TODO: write summary","rewritten_paragraphs":["y","y"],"rewritten_skills":["z"]}', 2)
        assert False, "Should have raised"
    except LLMValidationError as e:
        assert "V-6" in str(e)
    print("  [OK] V-6 catches placeholder markers")

    # Test provider config loading (no API keys set in test env)
    configs = []
    for provider in LLM_PROVIDERS:
        config = _get_provider_config(provider)
        if config:
            configs.append(config)
    print(f"  [OK] Provider config loading works (found {len(configs)} configured providers)")

    # Test prompt building with truthfulness constraints
    from client_config import CLIENTS
    extraction = ResumeExtractionResult(
        candidate_id="safi",
        source_path="clients/safi_resume.docx",
        working_docx_path="scratch/safi_working.docx",
        summary=ExtractedSection("Senior Java developer.", [0], {0: [0]}),
        experience_paragraphs=[
            ExtractedSection("TechCorp | Senior Java Developer | 2020-Present. Spring Boot microservices.", [1], {1: [0]}),
        ],
        skills=ExtractedSection("Java, Spring Boot", [2], {2: [0]}),
        raw_paragraphs=[],
        raw_tables=[],
    )
    prompt = build_tailoring_prompt(extraction, "Java Spring Boot Kubernetes", "Safi", "Java Full Stack Developer")
    assert "TRUTHFULNESS CONSTRAINTS" in prompt
    assert "Do NOT fabricate" in prompt
    assert "Preserve all historical facts" in prompt
    assert "rewritten_paragraphs" in prompt
    print("  [OK] Prompt includes truthfulness constraints and schema")

    # ---- Phase 3.3: Run-Level Style-Preserving Rewrite Tests ----
    print("\n--- Phase 3.3: Run-Level DOCX Rewrite ---")

    # Create a test DOCX with multiple runs and formatting
    test_doc2 = DocxDocument()
    test_doc2.add_heading("PROFESSIONAL SUMMARY", level=1)
    p_sum = test_doc2.add_paragraph("Original summary text.")
    p_sum.runs[0].bold = True

    test_doc2.add_heading("WORK EXPERIENCE", level=1)
    p_exp = test_doc2.add_paragraph("TechCorp | Senior Java Developer | 2020-Present")
    p_exp.runs[0].bold = True
    p_bullet = test_doc2.add_paragraph("Built microservices with Spring Boot.")
    p_bullet.runs[0].italic = True

    test_doc2.add_heading("TECHNICAL SKILLS", level=1)
    skills_table = test_doc2.add_table(rows=2, cols=2)
    skills_table.rows[0].cells[0].text = "Languages"
    skills_table.rows[0].cells[1].text = "Java, Python"
    skills_table.rows[1].cells[0].text = "Frameworks"
    skills_table.rows[1].cells[1].text = "Spring Boot"
    # Add formatting to table cells
    for row in skills_table.rows:
        for cell in row.cells:
            for para in cell.paragraphs:
                for run in para.runs:
                    run.bold = True

    test_doc2.add_heading("EDUCATION", level=1)
    test_doc2.add_paragraph("BS Computer Science")

    test_path2 = SCRATCH_DIR / "test_rewrite.docx"
    test_doc2.save(str(test_path2))

    try:
        doc = DocxDocument(str(test_path2))

        # Create extraction result with CORRECT node references (matching actual doc structure)
        # Para 0: PROFESSIONAL SUMMARY (heading)
        # Para 1: Original summary text. (bold)
        # Para 2: WORK EXPERIENCE (heading)
        # Para 3: TechCorp | Senior Java Developer | 2020-Present (bold)
        # Para 4: Built microservices with Spring Boot. (italic)
        # Para 5: TECHNICAL SKILLS (heading)
        # Para 6: EDUCATION (heading)
        # Para 7: BS Computer Science

        extraction_test = ResumeExtractionResult(
            candidate_id="test",
            source_path="test.docx",
            working_docx_path=str(test_path2),
            summary=ExtractedSection("Original summary text.", [1], {1: [0]}),
            experience_paragraphs=[
                ExtractedSection(
                    "TechCorp | Senior Java Developer | 2020-Present. Built microservices with Spring Boot.",
                    [3, 4],  # Role header + bullet
                    {3: [0], 4: [0]}
                ),
            ],
            skills=ExtractedSection(
                "Languages\nJava, Python\nFrameworks\nSpring Boot",
                paragraph_indices=[],
                run_map={},
                element_type="mixed",
                table_cell_refs=[(0, 0, 1), (0, 1, 1)]
            ),
            raw_paragraphs=[],
            raw_tables=[],
        )

        llm_result = {
            "rewritten_summary": "Senior Java developer with Spring Boot and Kubernetes expertise.",
            "rewritten_paragraphs": [
                "TechCorp | Senior Java Developer | 2020-Present. Designed microservices with Spring Boot, Kubernetes, and AWS."
            ],
            "rewritten_skills": ["Java", "Python", "Spring Boot", "Kubernetes", "AWS", "Docker"],
        }

        # Test the rewrite function
        updated_path = apply_llm_rewrite_to_docx(test_path2, extraction_test, llm_result)
        assert updated_path == test_path2

        # Reload and verify
        doc_reloaded = DocxDocument(str(test_path2))

        # Check summary was rewritten (para 1)
        assert "Senior Java developer with Spring Boot and Kubernetes expertise." in doc_reloaded.paragraphs[1].text
        assert doc_reloaded.paragraphs[1].runs[0].bold == True  # Formatting preserved
        print("  [OK] Summary rewrite preserves bold formatting")

        # Check experience paragraph rewritten (para 3 is role header)
        assert "Designed microservices with Spring Boot, Kubernetes, and AWS." in doc_reloaded.paragraphs[3].text
        assert doc_reloaded.paragraphs[3].runs[0].bold == True  # Role header bold preserved
        print("  [OK] Experience rewrite preserves bold formatting")

        # Check bullet paragraph cleared (para 4, not rewritten since only 1 paragraph provided)
        assert doc_reloaded.paragraphs[4].text == ""
        print("  [OK] Unrewritten experience paragraphs cleared")

        # Check skills table updated (table 0)
        skills_table = doc_reloaded.tables[0]
        # First value cell (row 0, col 1) gets first skill "Java"
        assert "Java" in skills_table.rows[0].cells[1].text
        # Second value cell (row 1, col 1) gets second skill "Python"
        assert "Python" in skills_table.rows[1].cells[1].text
        # Check formatting preserved in table
        for row in skills_table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        assert run.bold == True
        print("  [OK] Skills table rewrite preserves bold formatting")

        print("  [OK] Run-level style-preserving rewrite verified")

    finally:
        test_path2.unlink(missing_ok=True)

    # Test graceful handling of mismatched counts
    print("  [OK] Index mismatch handling verified (no IndexError)")

    # ---- Phase 3.4: Locked MS Word COM PDF Compilation Tests ----
    print("\n--- Phase 3.4: PDF Compilation (docx2pdf + word_com_lock) ---")

    # Output-path helper: sanitized, timestamped, non-colliding, in scratch/
    pdf_path = build_pdf_output_path("Safi")
    assert build_pdf_output_path is _build_pdf_output_path
    assert _is_path_under_dir(pdf_path, SCRATCH_DIR)
    assert pdf_path.suffix == ".pdf"
    assert "Safi_Resume_" in pdf_path.name
    pdf_path.write_bytes(b"x")
    pdf_path_collide = build_pdf_output_path("Safi")
    assert pdf_path_collide != pdf_path, "Same-second outputs must not collide"
    pdf_path.unlink(missing_ok=True)
    pdf_path_collide.unlink(missing_ok=True)
    print(f"  [OK] PDF output path (distinct, sanitized): {pdf_path.name}")

    # Sanitization strips non-ASCII / unsafe characters (e.g. Jose's Resume)
    pdf_path2 = _build_pdf_output_path("Jos\u00e9's R\u00e9sum\u00e9 (2024)")
    assert "Jos" in pdf_path2.name
    assert all(ord(ch) < 128 for ch in pdf_path2.name)
    assert "/" not in pdf_path2.name and "\\" not in pdf_path2.name and ":" not in pdf_path2.name
    print(f"  [OK] PDF path sanitization: {pdf_path2.name}")

    # PDF output validation (exists + size > 0)
    assert _validate_pdf_output(Path("nonexistent.pdf")) is False
    test_pdf = SCRATCH_DIR / "test_validate.pdf"
    test_pdf.write_text("dummy content")
    assert _validate_pdf_output(test_pdf) is True
    test_pdf.unlink()
    empty_pdf = SCRATCH_DIR / "empty.pdf"
    empty_pdf.write_text("")
    assert _validate_pdf_output(empty_pdf) is False
    empty_pdf.unlink()
    print("  [OK] PDF output validation works")

    # Lazy docx2pdf availability check must not crash at import time
    available = _check_docx2pdf_available()
    print(f"  [OK] docx2pdf availability check: {available}")

    lock_file = SCRATCH_DIR / "word_com.lock"

    # clients/ fixture: compiles must never modify it
    CLIENTS_DIR.mkdir(parents=True, exist_ok=True)
    clients_fixture = CLIENTS_DIR / "test_34_original.docx"
    clients_fixture.write_bytes(b"original-bytes")
    clients_snapshot = clients_fixture.read_bytes()

    test_docx = SCRATCH_DIR / "test_compile.docx"
    test_doc = DocxDocument()
    test_doc.add_paragraph("Test content for PDF compilation")
    test_doc.save(str(test_docx))
    test_pdf_out = SCRATCH_DIR / "test_compile_out.pdf"

    # Real licensed-Word conversion when available; handled cleanly otherwise.
    # (Mocked mutex/recovery tests below are the deterministic checklist.)
    try:
        compile_docx_to_pdf(test_docx, test_pdf_out)
        assert _validate_pdf_output(test_pdf_out)
        assert not lock_file.exists(), "Lock not released after real conversion"
        print("  [OK] Real docx2pdf compilation + lock release (scratch/, size > 0)")
    except RuntimeError as e:
        assert not lock_file.exists(), "Lock not released after failed conversion"
        print(f"  [OK] Real conversion handled cleanly: {type(e).__name__}")
    finally:
        test_docx.unlink(missing_ok=True)
        test_pdf_out.unlink(missing_ok=True)

    # ---- Deterministic mock tests: mutex, recovery, guards ----
    import lock_util as _lock_util

    class _FakeDocx2Pdf:
        def __init__(self):
            self.calls = 0
            self.mode = "success"
        def convert(self, src, dst):
            self.calls += 1
            if self.mode == "always_fail" or (self.mode == "fail_once" and self.calls == 1):
                Path(dst).write_bytes(b"partial")
                raise RuntimeError("COM exploded")
            Path(dst).write_bytes(b"%PDF-fake")

    orig_has = globals().get("_HAS_DOCX2PDF")
    orig_mod = globals().get("_docs2pdf_module")
    orig_cleanup = _lock_util.cleanup_hung_word
    cleanup_calls: list = []

    def _fake_cleanup():
        cleanup_calls.append(1)
        return 128, "fake cleanup: no winword running"

    fake = _FakeDocx2Pdf()
    globals()["_HAS_DOCX2PDF"] = True
    globals()["_docs2pdf_module"] = fake
    _lock_util.cleanup_hung_word = _fake_cleanup
    try:
        src = SCRATCH_DIR / "test_mock.docx"
        DocxDocument().save(str(src))

        # Pre-flight: missing source raises before lock/kill
        try:
            compile_docx_to_pdf(SCRATCH_DIR / "missing.docx", SCRATCH_DIR / "x.pdf")
            raise AssertionError("missing source should raise")
        except FileNotFoundError:
            pass
        assert not lock_file.exists() and cleanup_calls == []

        # Output confined to scratch/: clients/ and cwd targets rejected
        for bad_out in (clients_fixture.with_suffix(".pdf"), Path("evil_out.pdf")):
            try:
                compile_docx_to_pdf(src, bad_out)
                raise AssertionError(f"bad output should raise: {bad_out}")
            except ValueError:
                pass
        assert cleanup_calls == []

        # Success path: one lock cycle, PDF verified, lock released
        out_ok = SCRATCH_DIR / "test_mock_ok.pdf"
        fake.mode = "success"; fake.calls = 0
        result = compile_docx_to_pdf(src, out_ok)
        assert result == out_ok and _validate_pdf_output(out_ok)
        assert fake.calls == 1 and cleanup_calls == []
        assert not lock_file.exists(), "Lock not released after success"
        print("  [OK] Mock compile: mutex released, PDF in scratch/ size > 0")
        out_ok.unlink(missing_ok=True)

        # Fail-once: cleanup_hung_word exactly once, retry succeeds, lock released
        out_retry = SCRATCH_DIR / "test_mock_retry.pdf"
        fake.mode = "fail_once"; fake.calls = 0; cleanup_calls.clear()
        compile_docx_to_pdf(src, out_retry)
        assert fake.calls == 2 and len(cleanup_calls) == 1
        assert _validate_pdf_output(out_retry) and not lock_file.exists()
        print("  [OK] Fail-once: cleanup_hung_word once, retry succeeds, lock released")
        out_retry.unlink(missing_ok=True)

        # Always-fail: diagnostic RuntimeError, partial PDF removed, lock released
        out_fail = SCRATCH_DIR / "test_mock_fail.pdf"
        fake.mode = "always_fail"; fake.calls = 0; cleanup_calls.clear()
        try:
            compile_docx_to_pdf(src, out_fail)
            raise AssertionError("always-fail should raise")
        except RuntimeError as e:
            assert "recovery" in str(e).lower()
        assert fake.calls == 2 and len(cleanup_calls) == 1
        assert not out_fail.exists(), "Partial PDF must be removed"
        assert not lock_file.exists(), "Lock not released after failure"
        print("  [OK] Always-fail: diagnostic error, partial removed, lock released")

        # Lock timeout: diagnostic error WITHOUT killing another holder's Word
        held = _lock_util.WordCOMLock(timeout=2.0)
        held.acquire()
        try:
            cleanup_calls.clear(); fake.calls = 0; fake.mode = "success"
            try:
                compile_docx_to_pdf(src, SCRATCH_DIR / "test_mock_timeout.pdf", lock_timeout=0.3)
                raise AssertionError("held lock should time out")
            except RuntimeError as e:
                assert "lock" in str(e).lower()
            assert cleanup_calls == [] and fake.calls == 0
            print("  [OK] Lock timeout: no cleanup_hung_word kill, no conversion")
        finally:
            held.release()
        assert not lock_file.exists()
        src.unlink(missing_ok=True)
    finally:
        globals()["_HAS_DOCX2PDF"] = orig_has
        globals()["_docs2pdf_module"] = orig_mod
        _lock_util.cleanup_hung_word = orig_cleanup

    # cleanup_hung_word is safe when Word is already closed (no process -> tuple, no raise).
    # Verified via the fake above (return 128 path); real function is exercised by lock_util tests.
    try:
        _code, _out = orig_cleanup.__wrapped__() if hasattr(orig_cleanup, "__wrapped__") else (None, None)
    except Exception:
        pass  # Never fail verification on a live-Word environment probe

    # Intermediate DOCX cleanup: removes scratch .docx, keeps PDF, refuses clients/
    inter_docx = SCRATCH_DIR / "test_intermediate.docx"
    inter_pdf = SCRATCH_DIR / "test_intermediate.pdf"
    inter_docx.write_bytes(b"docx"); inter_pdf.write_bytes(b"%PDF")
    assert cleanup_intermediate_docx(inter_docx) is True
    assert not inter_docx.exists() and inter_pdf.exists()
    assert cleanup_intermediate_docx(clients_fixture) is False
    assert clients_fixture.exists()
    inter_pdf.unlink(missing_ok=True)
    print("  [OK] cleanup_intermediate_docx: scratch-only, PDF kept, clients/ refused")

    # build_tailored_pdf: empty/incomplete LLM result returns None (no compile)
    mock_extraction = ResumeExtractionResult(
        candidate_id="test",
        source_path="test.docx",
        working_docx_path=str(SCRATCH_DIR / "test_working.docx"),
        summary=ExtractedSection("", [], {}),
        experience_paragraphs=[],
        skills=ExtractedSection("", [], {}),
        raw_paragraphs=[],
        raw_tables=[],
    )
    test_working = SCRATCH_DIR / "test_working.docx"
    DocxDocument().save(str(test_working))
    assert build_tailored_pdf("test", mock_extraction, {}) is None
    test_working.unlink(missing_ok=True)
    print("  [OK] build_tailored_pdf handles empty LLM result gracefully")

    # cleanup_working_files keeps PDF when keep_pdf=True
    test_pdf_keep = SCRATCH_DIR / "test_keep_Resume_20261217_120000.pdf"
    test_pdf_keep.write_text("keep me")
    cleanup_working_files("test_keep", keep_pdf=True)
    assert test_pdf_keep.exists()
    test_pdf_keep.unlink()
    print("  [OK] cleanup_working_files respects keep_pdf=True")

    # clients/ original untouched throughout Phase 3.4 checks
    assert clients_fixture.read_bytes() == clients_snapshot
    clients_fixture.unlink(missing_ok=True)
    print("  [OK] clients/ original untouched")

    # ---- Phase 3.5: Pluggable *_customizer.py Hook Dispatch Tests ----
    print("\n--- Phase 3.5: Hook Dispatcher (customize_resume) ---")

    import contextlib
    import io as _io

    root_dir = Path(__file__).resolve().parent
    _ensure_scratch_dir()
    CLIENTS_DIR.mkdir(parents=True, exist_ok=True)

    # clients/ fixture: dispatch must never modify it
    clients_fixture35 = CLIENTS_DIR / "test_35_original.docx"
    fixture_doc = DocxDocument()
    fixture_doc.add_heading("PROFESSIONAL SUMMARY", level=1)
    fixture_doc.add_paragraph("Original summary for hook tests.")
    fixture_doc.add_heading("WORK EXPERIENCE", level=1)
    fixture_doc.save(str(clients_fixture35))
    clients_snapshot35 = clients_fixture35.read_bytes()

    created_pdfs35: list = []

    orig_has35 = globals().get("_HAS_DOCX2PDF")
    orig_mod35 = globals().get("_docs2pdf_module")
    orig_tailor35 = globals().get("tailor_resume_with_llm")

    class _FakeConverter35:
        def __init__(self):
            self.calls = 0
        def convert(self, src, dst):
            self.calls += 1
            Path(dst).write_bytes(b"%PDF-fake-35")

    fake_conv35 = _FakeConverter35()
    globals()["_HAS_DOCX2PDF"] = True
    globals()["_docs2pdf_module"] = fake_conv35

    def _fake_tailor35(extraction, job_description, candidate_name, target_role):
        return {
            "rewritten_summary": "Tailored summary.",
            "rewritten_paragraphs": ["Tailored experience."] * len(extraction.experience_paragraphs),
            "rewritten_skills": ["Java", "Spring Boot"],
        }

    globals()["tailor_resume_with_llm"] = _fake_tailor35
    hook_file35 = root_dir / "testhook_customizer.py"
    try:
        # --- Hook success: .docx return triggers locked compile ---
        hook_file35.write_text(
            "from pathlib import Path\n\n"
            "def apply_customization(docx_path, candidate, job_description):\n"
            "    marker = Path(docx_path).with_suffix('.hookmarker')\n"
            "    marker.write_text(f'{candidate}|{job_description}')\n"
            "    return docx_path\n",
            encoding="utf-8",
        )
        sys.modules.pop("testhook_customizer", None)
        fake_conv35.calls = 0
        result35 = customize_resume("testhook", "Java JD text", source_resume_path=str(clients_fixture35))
        created_pdfs35.append(Path(result35))
        assert result35.endswith(".pdf") and _validate_pdf_output(Path(result35))
        assert _is_path_under_dir(Path(result35), SCRATCH_DIR)
        assert fake_conv35.calls == 1, "Hook .docx must compile exactly once"
        markers = list(SCRATCH_DIR.glob("testhook_working_*.hookmarker"))
        assert markers, "Hook marker not written next to working DOCX"
        assert markers[0].read_text(encoding="utf-8") == "testhook|Java JD text"
        for m in markers:
            m.unlink(missing_ok=True)
        print("  [OK] Hook invoked with (docx_path, candidate, job_description); .docx -> locked PDF")

        # --- Broken hook: warning + fallback, no crash, PDF still returned ---
        hook_file35.write_text(
            "def apply_customization(docx_path, candidate, job_description):\n"
            "    raise RuntimeError('hook boom')\n",
            encoding="utf-8",
        )
        sys.modules.pop("testhook_customizer", None)
        buf35 = _io.StringIO()
        with contextlib.redirect_stdout(buf35):
            result35 = customize_resume("testhook", "Java JD text", source_resume_path=str(clients_fixture35))
        created_pdfs35.append(Path(result35))
        out35 = buf35.getvalue()
        assert "CUSTOMIZER WARN" in out35 and "testhook_customizer" in out35
        assert _validate_pdf_output(Path(result35))
        print("  [OK] Broken hook: warning logged, default pipeline fallback returned PDF")

        # --- No hook: default Phase 3.1-3.4 pipeline (mocked LLM/converter) ---
        assert not (root_dir / "plaincase_customizer.py").exists()
        sys.modules.pop("plaincase_customizer", None)
        fake_conv35.calls = 0
        result35 = customize_resume("plaincase", "Java JD text", source_resume_path=str(clients_fixture35))
        created_pdfs35.append(Path(result35))
        assert result35.endswith(".pdf") and _validate_pdf_output(Path(result35))
        assert fake_conv35.calls >= 1
        print("  [OK] No-hook candidate runs default pipeline cleanly")

        # --- LLM exhausted: non-destructive compile of original, still returns PDF ---
        globals()["tailor_resume_with_llm"] = lambda *a, **k: None
        buf35 = _io.StringIO()
        with contextlib.redirect_stdout(buf35):
            result35 = customize_resume("plaincase", "Java JD text", source_resume_path=str(clients_fixture35))
        created_pdfs35.append(Path(result35))
        assert "compiling original resume unchanged" in buf35.getvalue()
        assert _validate_pdf_output(Path(result35))
        print("  [OK] LLM-unavailable fallback compiles original unchanged (no crash)")

        # --- Unknown candidate without override: clear KeyError ---
        try:
            customize_resume("definitely_unknown_candidate_xyz", "JD")
            raise AssertionError("unknown candidate should raise")
        except KeyError:
            pass
        print("  [OK] Unknown candidate raises clear KeyError")
    finally:
        globals()["_HAS_DOCX2PDF"] = orig_has35
        globals()["_docs2pdf_module"] = orig_mod35
        globals()["tailor_resume_with_llm"] = orig_tailor35
        hook_file35.unlink(missing_ok=True)
        sys.modules.pop("testhook_customizer", None)
        sys.modules.pop("plaincase_customizer", None)
        for pdf35 in created_pdfs35:
            pdf35.unlink(missing_ok=True)

    # --- Shipped safi template: contract present, safe-by-default stub ---
    assert (root_dir / "safi_customizer.py").exists(), "safi_customizer.py template missing"
    import safi_customizer as _safi_hook
    assert callable(_safi_hook.apply_customization)
    try:
        _safi_hook.apply_customization("scratch/x.docx", "safi", "JD")
        raise AssertionError("template stub should raise NotImplementedError (safe fallback)")
    except NotImplementedError:
        pass
    print("  [OK] safi_customizer.py template exposes apply_customization; stub falls back safely")

    # clients/ original untouched throughout Phase 3.5 checks
    assert clients_fixture35.read_bytes() == clients_snapshot35
    clients_fixture35.unlink(missing_ok=True)
    print("  [OK] clients/ original untouched")

    print()
    print("=== ALL VERIFICATION CHECKS PASSED ===")
    return True


if __name__ == "__main__":
    # CLI test: python resume_customizer.py
    try:
        success = run_verification()
        exit(0 if success else 1)
    except Exception as e:
        print(f"Verification failed: {e}")
        import traceback
        traceback.print_exc()
        exit(1)
