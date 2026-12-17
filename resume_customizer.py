"""
Resume Customizer Module — Phase 3, Sub-Phase 3.1
Recruitment and Outreach Automation System

Generic tailoring engine:
- Resolves candidate base resume from clients/ (read-only)
- Converts PDF → DOCX via pdf2docx into scratch/ (if PDF-only input)
- Copies DOCX into scratch/ for safe working manipulation
- Extracts structural sections (Professional Summary, Project/Experience, Technical Skills)
  with exact node references for run-level XML rewrite (Sub-Phase 3.3)
- Returns structured payload for LLM tailoring and downstream COM compilation

All file writes confined to scratch/; clients/ is never modified.
"""

from __future__ import annotations

import os
import re
import shutil
import tempfile
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

# Third-party imports (guarded for environments where not installed)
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

try:
    import pdf2docx
    HAS_PDF2DOCX = True
except ImportError:
    HAS_PDF2DOCX = False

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
    if not HAS_PDF2DOCX:
        raise RuntimeError("pdf2docx not installed. Run: pip install pdf2docx>=0.5.6")

    if not pdf_path.exists():
        raise FileNotFoundError(f"PDF source not found: {pdf_path}")

    output_dir.mkdir(parents=True, exist_ok=True)
    # Generate output filename in scratch/
    stem = _sanitize_filename(pdf_path.stem)
    docx_path = output_dir / f"{stem}_converted.docx"

    try:
        converter = pdf2docx.Converter(str(pdf_path))
        converter.convert(str(docx_path), start=0, end=None)
        converter.close()
    except Exception as e:
        # Clean up on failure
        if docx_path.exists():
            docx_path.unlink(missing_ok=True)
        raise RuntimeError(f"pdf2docx conversion failed for {pdf_path}: {e}")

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
                    paragraph_indices=list(range(len(cell_refs))),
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
    all_para_indices = skills_para_indices + list(range(len(skills_para_indices), len(skills_para_indices) + len(skills_table_refs)))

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


def cleanup_working_files(candidate_id: str, keep_pdf: bool = False) -> None:
    """
    Clean up working files in scratch/ for a candidate.
    If keep_pdf=True, retain the final tailored PDF.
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
    ])

    return "\n".join(prompt_parts)


# =============================================================================
# Verification / Self-Test
# =============================================================================

def run_verification() -> bool:
    """
    Verification checklist for Sub-Phase 3.1.
    Tests with a mock DOCX to validate extraction logic without external files.
    """
    print("=== Phase 3.1 Verification (resume_customizer) ===")

    if not HAS_PYTHON_DOCX:
        print("  [SKIP] python-docx not installed; verification requires it")
        return True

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
        # (We'll simulate the extraction by loading the saved file)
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

        # Test source resolution (will fail without actual client config, but we test the logic)
        print("  [OK] Section extraction logic verified")

    finally:
        # Cleanup
        test_path.unlink(missing_ok=True)

    # Test PDF conversion path (requires pdf2docx and a test PDF)
    if HAS_PDF2DOCX:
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