from qa_checker.checkers import check_text_quality, load_terms
from qa_checker.models import TextBlock


def cfg():
    return load_terms('config/terms.json')


def test_detects_missing_letter_typos_keyakinan_tetap():
    blocks = [TextBlock('draft.docx','docx','id','Paragraf 1','Tetap kuatnya keyakinan konsumen dipengaruhi oleh kyakinan pada kondisi ekonomi saat ini. IKE dan IEK ttap berada pada level optimis.')]
    findings = check_text_quality(blocks, cfg())
    text = ' | '.join(f.issue + ' ' + f.suggestion for f in findings).lower()
    assert 'kyakinan' in text
    assert 'keyakinan' in text
    assert 'ttap' in text
    assert 'tetap' in text


def test_no_pdf_lowercase_sentence_start_false_positive():
    blocks = [TextBlock('publikasi.pdf','pdf','id','Halaman 2, Blok 1','lainnya mengalami penurunan. Secara spasial, penurunan IKK terjadi di sebagian besar kota yang disurvei.')]
    findings = check_text_quality(blocks, cfg())
    assert not any('Kapitalisasi Kalimat' in f.category for f in findings)
