from __future__ import annotations

import argparse
from pathlib import Path

from qa_checker.pipeline import run_pipeline
from qa_checker.checkers import summarize_findings
from qa_checker.report import publication_status


def parse_args():
    p = argparse.ArgumentParser(description="AI-Assisted Publication Quality Checker for Statistical Releases")
    p.add_argument("--id-docx", required=True, help="Path dokumen narasi Bahasa Indonesia (.docx)")
    p.add_argument("--en-docx", required=False, help="Path dokumen narasi Bahasa Inggris (.docx)")
    p.add_argument("--pdf", required=False, help="Path publikasi final PDF")
    p.add_argument("--xlsx", required=False, help="Path Excel sumber data")
    p.add_argument("--config", default="config/terms.json", help="Path konfigurasi istilah")
    p.add_argument("--out", default="output", help="Folder output report")
    return p.parse_args()


def main():
    args = parse_args()
    result = run_pipeline(
        id_docx=args.id_docx,
        en_docx=args.en_docx,
        pdf=args.pdf,
        xlsx=args.xlsx,
        config_path=args.config,
        output_dir=args.out,
    )
    summary = summarize_findings(result["findings"])
    print("\n=== AI Publication QA Checker ===")
    print(f"Score : {summary['score']}/100")
    print(f"Status: {publication_status(summary['score'], summary['HIGH'])}")
    print(f"High  : {summary['HIGH']}")
    print(f"Medium: {summary['MEDIUM']}")
    print(f"Low   : {summary['LOW']}")
    print(f"Excel : {result['xlsx_report']}")
    print(f"HTML  : {result['html_report']}")


if __name__ == "__main__":
    main()
