from __future__ import annotations

from pathlib import Path
from typing import Dict, List, Optional

from .checkers import (
    check_bilingual_alignment,
    check_direction_and_logic,
    check_narrative_numbers_against_sources,
    check_narrative_against_excel_context,
    check_pdf_text_extractability,
    check_pdf_visual_numbers_against_excel,
    check_pdf_ocr_availability,
    check_terminology,
    check_text_quality,
    load_terms,
)
from .extractors import load_inputs
from .models import Finding, TextBlock
from .report import export_html, export_xlsx


def run_pipeline(
    id_docx: str,
    en_docx: Optional[str],
    pdf: Optional[str],
    xlsx: Optional[str],
    config_path: str,
    output_dir: str,
) -> Dict[str, object]:
    terms_config = load_terms(config_path)
    blocks = load_inputs(id_docx, en_docx, pdf, xlsx)

    findings: List[Finding] = []
    all_doc_blocks: List[TextBlock] = blocks.get("id", []) + blocks.get("en", []) + blocks.get("pdf", [])

    findings.extend(check_text_quality(all_doc_blocks, terms_config))
    findings.extend(check_terminology(all_doc_blocks, terms_config))
    findings.extend(check_direction_and_logic(all_doc_blocks))

    # Compare short press release narrative against PDF and Excel sources.
    source_blocks: List[TextBlock] = blocks.get("pdf", []) + blocks.get("xlsx", [])
    if source_blocks:
        findings.extend(check_narrative_numbers_against_sources(blocks.get("id", []), source_blocks))
        if blocks.get("en"):
            findings.extend(check_narrative_numbers_against_sources(blocks.get("en", []), source_blocks))

    # Stronger contextual check: indicator + period + angka from Word/PDF against Excel.
    # This catches cases where a wrong narrative number still exists elsewhere in Excel
    # and v3 also checks the final PDF narrative, not only the Word draft.
    if xlsx:
        findings.extend(check_narrative_against_excel_context(blocks.get("id", []), xlsx))
        if blocks.get("en"):
            findings.extend(check_narrative_against_excel_context(blocks.get("en", []), xlsx))
        if blocks.get("pdf"):
            findings.extend(check_narrative_against_excel_context(blocks.get("pdf", []), xlsx))

    if blocks.get("pdf"):
        findings.extend(check_pdf_ocr_availability(blocks.get("pdf", [])))
        if xlsx:
            findings.extend(check_pdf_visual_numbers_against_excel(blocks.get("pdf", []), xlsx))
        findings.extend(check_pdf_text_extractability(blocks.get("pdf", [])))

    if blocks.get("id") and blocks.get("en"):
        findings.extend(check_bilingual_alignment(blocks["id"], blocks["en"], terms_config))

    output_dir_path = Path(output_dir)
    xlsx_report = export_xlsx(findings, blocks, output_dir_path / "qa_report.xlsx")
    html_report = export_html(findings, output_dir_path / "qa_report.html")

    return {
        "findings": findings,
        "blocks": blocks,
        "xlsx_report": str(xlsx_report),
        "html_report": str(html_report),
    }
