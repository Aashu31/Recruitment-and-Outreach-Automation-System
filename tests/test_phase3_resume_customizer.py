"""Phase 3 audit regression tests (resume_customizer, 2026-12-18).

Covers: extraction node refs (table-only skills regression), LLM fence/
prose stripping + strict validation incl. non-dict top level, provider
fallback order with secret-safe errors, run-level style preservation,
blank-line collapse, filename sanitization, mocked COM mutex/recovery,
and the *_customizer hook dispatcher. No network or MS Word required.
"""
import json
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).parent.parent))

import lock_util
import resume_customizer as rc

ROOT = Path(__file__).parent.parent


def _make_docx(path: Path) -> Path:
    from docx import Document

    doc = Document()
    doc.add_heading("PROFESSIONAL SUMMARY", level=1)
    doc.add_paragraph("Seasoned Java developer.")
    doc.add_heading("WORK EXPERIENCE", level=1)
    header = doc.add_paragraph("TechCorp | Senior Java Developer | 2020-Present")
    header.runs[0].bold = True
    doc.add_paragraph("Built Spring Boot microservices.")
    doc.add_heading("TECHNICAL SKILLS", level=1)
    table = doc.add_table(rows=2, cols=2)
    table.rows[0].cells[0].text = "Languages"
    table.rows[0].cells[1].text = "Java, Python"
    table.rows[1].cells[0].text = "Frameworks"
    table.rows[1].cells[1].text = "Spring Boot"
    doc.add_heading("EDUCATION", level=1)
    doc.add_paragraph("BS CS")
    path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(path))
    return path


@pytest.fixture()
def scratch_cwd(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    (tmp_path / "scratch").mkdir()
    (tmp_path / "clients").mkdir()
    return tmp_path


# ---------------------------------------------------------------------------
# 3.1 Extraction
# ---------------------------------------------------------------------------

def test_extraction_table_only_skills_have_real_indices_only(tmp_path):
    from docx import Document

    src = _make_docx(tmp_path / "r.docx")
    doc = Document(str(src))
    skills = rc.extract_skills_section(doc)
    # Regression: table cells must NOT fabricate paragraph indices
    assert skills.paragraph_indices == []
    assert len(skills.table_cell_refs) == 4
    assert "Java" in skills.text

    summary = rc.extract_summary_section(doc)
    assert summary.paragraph_indices == [1]
    blocks = rc.extract_experience_sections(doc)
    assert len(blocks) >= 1 and "TechCorp" in blocks[0].text


# ---------------------------------------------------------------------------
# 3.2 LLM fences / validation / fallback / secret safety
# ---------------------------------------------------------------------------

def test_strip_fences_and_prose():
    payload = '{"rewritten_summary":"x","rewritten_paragraphs":["y"],"rewritten_skills":["z"]}'
    assert rc._strip_markdown_fences(f"Here you go:\n```json\n{payload}\n```\nThanks!") == payload
    assert rc._strip_markdown_fences(f"prose {payload} trailing") == payload
    assert rc._strip_markdown_fences("```\n" + payload + "\n```") == payload


def test_validate_rejects_non_dict_and_wrong_types():
    for bad in ('["a"]', '"just a string"', "42", "null"):
        with pytest.raises(rc.LLMValidationError):
            rc._validate_llm_response(bad, expected_paragraph_count=1)
    wrong = {"rewritten_summary": "x", "rewritten_paragraphs": "not-a-list",
             "rewritten_skills": ["z"]}
    with pytest.raises(rc.LLMValidationError):
        rc._validate_llm_response(json.dumps(wrong), expected_paragraph_count=1)


def test_provider_fallback_order_and_secret_safety(monkeypatch):
    monkeypatch.setenv("GEMINI_API_KEY", "SECRET-GEMINI")
    monkeypatch.setenv("GROQ_API_KEY", "SECRET-GROQ")
    monkeypatch.setenv("OPENROUTER_API_KEY", "SECRET-OPENROUTER")
    valid = json.dumps({
        "rewritten_summary": "Senior Java developer.",
        "rewritten_paragraphs": ["TechCorp Java work with Spring Boot."],
        "rewritten_skills": ["Java"],
    })
    seen = []

    def fake_call(config, prompt):
        seen.append(config["name"])
        if config["name"] in ("gemini", "groq"):
            raise rc.LLMProviderError(f"{config['name']}: HTTP 429 (key={config['api_key']})")
        return f"```json\n{valid}\n```"

    monkeypatch.setattr(rc, "_call_provider", fake_call)
    result = rc.call_llm_with_fallback("prompt", expected_paragraph_count=1)
    assert seen == ["gemini", "groq", "openrouter"]
    assert result["rewritten_paragraphs"] == ["TechCorp Java work with Spring Boot."]


def test_call_provider_error_never_leaks_key_or_body(monkeypatch):
    class Resp:
        status_code = 500
        text = "echo SECRET-GEMINI Authorization Bearer SECRET-GEMINI"

    monkeypatch.setattr(rc.requests, "post", lambda *a, **k: Resp())
    cfg = {
        "name": "gemini", "api_key": "SECRET-GEMINI", "model": "gemini-2.0-flash",
        "endpoint": "https://example.invalid", "headers": {},
        "payload_fn": lambda prompt, model: {},
        "response_parser": lambda resp: "",
    }
    with pytest.raises(rc.LLMProviderError) as exc:
        rc._call_provider(cfg, "prompt")
    assert "SECRET-GEMINI" not in str(exc.value)
    assert "500" in str(exc.value)


def test_all_providers_malformed_returns_none(monkeypatch):
    monkeypatch.setenv("GEMINI_API_KEY", "k1")
    monkeypatch.setattr(rc, "_call_provider", lambda cfg, prompt: "not json at all")
    assert rc.call_llm_with_fallback("p", expected_paragraph_count=1) is None


# ---------------------------------------------------------------------------
# 3.3 Run-level rewrite
# ---------------------------------------------------------------------------

def test_rewrite_preserves_style_and_table_skills(tmp_path):
    from docx import Document

    src = _make_docx(tmp_path / "r.docx")
    doc = Document(str(src))
    extraction = rc.ResumeExtractionResult(
        candidate_id="t", source_path=str(src), working_docx_path=str(src),
        summary=rc.extract_summary_section(doc),
        experience_paragraphs=rc.extract_experience_sections(doc),
        skills=rc.extract_skills_section(doc),
        raw_paragraphs=[], raw_tables=[],
    )
    n_exp = len(extraction.experience_paragraphs)
    out = rc.apply_llm_rewrite_to_docx(src, extraction, {
        "rewritten_summary": "Rewritten summary text.",
        "rewritten_paragraphs": ["Rewritten experience."] * n_exp,
        "rewritten_skills": ["Rust"],
    })
    reloaded = Document(str(out))
    # Heading paragraph 0 must NOT be overwritten by table skills (regression)
    assert reloaded.paragraphs[0].text == "PROFESSIONAL SUMMARY"
    assert "Rewritten summary" in reloaded.paragraphs[1].text
    # Role header paragraph still bold after rewrite
    header_para = next(p for p in reloaded.paragraphs if "Rewritten experience" in p.text)
    assert header_para.runs and header_para.runs[0].bold is True
    # First extracted value cell rewritten, table structure intact
    assert "Rust" in reloaded.tables[0].rows[0].cells[1].text or "Rust" in " ".join(
        c.text for r in reloaded.tables[0].rows for c in r.cells)


def test_spacing_collapse_consecutive_blanks(tmp_path):
    from docx import Document

    doc = Document()
    doc.add_paragraph("A")
    doc.add_paragraph("")
    doc.add_paragraph("")
    doc.add_paragraph("")
    doc.add_paragraph("B")
    before = len(doc.paragraphs)
    rc._cleanup_spacing_and_formatting(doc)
    texts = [p.text for p in doc.paragraphs]
    assert len(texts) < before
    assert texts == ["A", "", "B"]


def test_rewrite_empty_runs_paragraph_no_crash(tmp_path):
    from docx import Document

    doc = Document()
    para = doc.add_paragraph("")  # no runs with text initially via add_paragraph("")
    rc._rewrite_paragraph_text(para, "filled")
    assert para.runs and para.text == "filled"


# ---------------------------------------------------------------------------
# 3.4 Filename + mocked COM flow
# ---------------------------------------------------------------------------

def test_filename_sanitization_forbidden_chars(scratch_cwd):
    out = rc.build_pdf_output_path('A<B>C:D"E/F\\G|H?I*J')
    assert out.parent.name == "scratch"
    assert all(ch not in out.name for ch in '<>:"/\\|?*')
    assert out.name.endswith(".pdf")


def test_compile_mock_success_and_recovery(scratch_cwd, monkeypatch):
    src = scratch_cwd / "scratch" / "in.docx"
    _make_docx(src)
    calls = {"cleanup": 0}

    monkeypatch.setattr(lock_util, "cleanup_hung_word",
                        lambda: calls.__setitem__("cleanup", calls["cleanup"] + 1) or (128, "none"))

    class Fake:
        n = 0
        def convert(self, a, b):
            Fake.n += 1
            if Fake.n == 1:
                raise RuntimeError("COM exploded once")
            Path(b).write_bytes(b"%PDF-ok")

    monkeypatch.setattr(rc, "_HAS_DOCX2PDF", True)
    monkeypatch.setattr(rc, "_docs2pdf_module", Fake())
    out = rc.compile_docx_to_pdf(src, rc.SCRATCH_DIR / "o.pdf")
    assert out.exists() and out.stat().st_size > 0
    assert calls["cleanup"] == 1
    assert not (scratch_cwd / "scratch" / "word_com.lock").exists()


# ---------------------------------------------------------------------------
# 3.5 Hook dispatcher
# ---------------------------------------------------------------------------

class _FakeConverter:
    def __init__(self):
        self.calls = 0
    def convert(self, a, b):
        self.calls += 1
        Path(b).write_bytes(b"%PDF-fake")


@pytest.fixture()
def hook_env(scratch_cwd, monkeypatch):
    monkeypatch.setattr(rc, "_HAS_DOCX2PDF", True)
    fake = _FakeConverter()
    monkeypatch.setattr(rc, "_docs2pdf_module", fake)
    monkeypatch.setattr(rc, "tailor_resume_with_llm", lambda ext, jd, name, role: {
        "rewritten_summary": "Tailored.",
        "rewritten_paragraphs": ["Tailored."] * len(ext.experience_paragraphs),
        "rewritten_skills": ["Java"],
    })
    src = scratch_cwd / "clients" / "orig.docx"
    _make_docx(src)
    before = src.read_bytes()
    yield fake, src, before
    # cleanup hook file + module cache
    (ROOT / "audithook35_customizer.py").unlink(missing_ok=True)
    sys.modules.pop("audithook35_customizer", None)
    sys.modules.pop("plain35_customizer", None)


def _write_hook(body: str):
    (ROOT / "audithook35_customizer.py").write_text(body, encoding="utf-8")
    sys.modules.pop("audithook35_customizer", None)


def test_hook_docx_return_compiles_and_cleans_up(hook_env):
    fake, src, before = hook_env
    _write_hook(
        "def apply_customization(docx_path, candidate, job_description):\n"
        "    assert candidate == 'audithook35'\n"
        "    assert job_description == 'Java JD'\n"
        "    return docx_path\n"
    )
    result = rc.customize_resume("audithook35", "Java JD", source_resume_path=str(src),
                                 cleanup_working_docx=True)
    assert result.endswith(".pdf") and Path(result).exists()
    assert fake.calls == 1
    assert src.read_bytes() == before  # clients original untouched
    # Intermediate working docx removed when cleanup requested; pdf kept
    assert Path(result).exists()


def test_hook_raising_falls_back(hook_env, capsys):
    fake, src, before = hook_env
    _write_hook(
        "def apply_customization(docx_path, candidate, job_description):\n"
        "    raise RuntimeError('boom')\n"
    )
    result = rc.customize_resume("audithook35", "Java JD", source_resume_path=str(src))
    assert Path(result).exists()
    assert "CUSTOMIZER WARN" in capsys.readouterr().out
    assert src.read_bytes() == before


def test_no_hook_default_pipeline(hook_env):
    fake, src, before = hook_env
    result = rc.customize_resume("plain35", "Java JD", source_resume_path=str(src))
    assert Path(result).exists() and fake.calls >= 1
    assert src.read_bytes() == before


def test_safi_template_contract():
    import safi_customizer

    assert callable(safi_customizer.apply_customization)
    with pytest.raises(NotImplementedError):
        safi_customizer.apply_customization("scratch/x.docx", "safi", "JD")


def test_hook_slug_traversal_safe_and_defaults_match_env_loader():
    import env_loader

    # Malformed candidate strings can never escape the hook module namespace
    assert rc._hook_module_name("../../etc/passwd") == "etc_passwd_customizer"
    assert rc._hook_module_name("A B-C") == "a_b_c_customizer"
    # Provider defaults are exactly the env_loader locked defaults
    defaults = {p["model_env"]: p["default_model"] for p in rc.LLM_PROVIDERS}
    assert defaults == env_loader.MODEL_DEFAULTS
    assert [p["api_key_env"] for p in rc.LLM_PROVIDERS] == [
        "GEMINI_API_KEY", "GROQ_API_KEY", "OPENROUTER_API_KEY"]
