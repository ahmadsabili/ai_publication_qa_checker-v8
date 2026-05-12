from qa_checker.checkers import check_narrative_against_excel_context
from qa_checker.models import TextBlock


def test_pdf_context_checker_detects_wrong_pdf_number():
    block = TextBlock(
        file_name="wrong.pdf",
        file_type="pdf",
        language="id",
        location="Halaman 1",
        page=1,
        text=(
            "Survei Konsumen April 2026 mengindikasikan Indeks Keyakinan Konsumen "
            "(IKK) April 2026 sebesar 999,0, meningkat dibandingkan bulan sebelumnya "
            "sebesar 122,9."
        ),
    )
    findings = check_narrative_against_excel_context(
        [block], "input/Tabel Series Survei Konsumen April 2026.xlsx"
    )
    assert any(f.severity == "HIGH" and "PDF vs Excel" in f.category for f in findings)
