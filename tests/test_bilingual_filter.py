from qa_checker.checkers import _bilingual_relevant_numbers, check_bilingual_alignment
from qa_checker.models import TextBlock


def test_bilingual_ignores_six_month_horizon_digit_vs_word():
    id_text = "Ekspektasi konsumen terhadap kondisi ekonomi enam bulan ke depan sebesar 115,4 dan bulan sebelumnya 130,4."
    en_text = "Consumer expectations for economic conditions six months ahead stood at 115.4, compared with 130.4 in the previous month."
    assert _bilingual_relevant_numbers(id_text) == _bilingual_relevant_numbers(en_text)


def test_bilingual_ignores_digit_6_month_horizon():
    id_text = "Ekspektasi konsumen terhadap kondisi ekonomi 6 bulan ke depan sebesar 115,4 dan bulan sebelumnya 130,4."
    en_text = "Consumer expectations for economic conditions six months ahead stood at 115.4, compared with 130.4 in the previous month."
    assert _bilingual_relevant_numbers(id_text) == _bilingual_relevant_numbers(en_text)


def test_bilingual_still_detects_wrong_decimal_value():
    idb = TextBlock("id.docx", "docx", "id", "Paragraf 1", "IKK sebesar 123,0, meningkat dibandingkan bulan sebelumnya sebesar 122,9.")
    enb = TextBlock("en.docx", "docx", "en", "Paragraph 1", "CCI of 999.0, up from 122.9 in the previous month.")
    findings = check_bilingual_alignment([idb], [enb], {"bilingual_map": {}})
    assert any(f.category == "Keselarasan Bilingual - Angka" for f in findings)
