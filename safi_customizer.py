"""
safi_customizer.py — Client-Specific Resume Customizer Hook (Template)
Recruitment and Outreach Automation System (Phase 3, Sub-Phase 3.5)

Reference adapter for the pluggable `*_customizer.py` hook contract
dispatched by `resume_customizer.customize_resume()`:

    def apply_customization(docx_path: str, candidate: str,
                            job_description: str) -> str

Contract
--------
Receives:
  - docx_path: str path to the *working* .docx copy inside scratch/
    (never the original in clients/ — edit this copy only).
  - candidate: str normalized CLIENTS key (e.g. "safi"). A CLIENTS dict
    is also tolerated at runtime (docs/05 §5.2 variant) — normalize it
    with `candidate.get("name")` when a dict is passed.
  - job_description: str expanded JD text for this lead.

Returns:
  - str path to the final tailored .docx inside scratch/ — the
    dispatcher compiles it automatically via locked `docx2pdf`
    expiration (compile_docx_to_pdf), OR
  - str path to an already-compiled .pdf inside scratch/ — returned
    by the dispatcher as-is.

Rules (TRD §4.4, docs/05 §5.2, GOV-6.1/6.2):
  - Run-level edits only (python-docx runs): font name/size, bold,
    italic, underline, colors, paragraph styles, alignment, and
    continuous section boundaries must be preserved. Never rebuild
    the document as plain text.
  - Write only inside scratch/; never modify clients/.
  - The returned file must exist and be non-empty.
  - Raise on unrecoverable problems: the dispatcher logs a warning
    naming this module and falls back to the default Phase 3.1-3.4
    pipeline (extraction -> LLM chain -> run-level rewrite ->
    locked PDF). Invalid/missing return values fall back the same way.

This shipped stub raises NotImplementedError so the default pipeline
always runs until a real customization is implemented below. Replace
the body with run-level edits; the example in the comments shows the
safe pattern (new text into the first run, clear the remaining runs).
"""

from __future__ import annotations

__all__ = ["apply_customization"]


def apply_customization(docx_path: str, candidate: str, job_description: str) -> str:
    """
    Apply Safi-specific resume adjustments to the working DOCX.

    TEMPLATE STUB: raising NotImplementedError makes
    resume_customizer.customize_resume() log a warning and fall back
    to the default LLM tailoring pipeline. Implement real run-level
    edits here (see <example> in the module docstring) and return
    `docx_path` (or another .docx/.pdf path inside scratch/).
    """
    raise NotImplementedError(
        "safi_customizer template: implement apply_customization() with "
        "run-level edits; raising falls back to the default tailoring pipeline"
    )
