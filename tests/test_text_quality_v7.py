from qa_checker.checkers import check_text_quality, check_terminology, load_terms
from qa_checker.models import TextBlock


def cfg():
    return load_terms('config/terms.json')


def test_detects_indonesian_typos_punctuation_and_capitalization():
    blocks = [TextBlock('draft.docx','docx','id','Paragraf 1','survei komsumen Bank indonesia pada April 2026 menunjukkan Indeks Keyakina Konsumen sebesar 123,0,,meningkat.')]
    findings = check_text_quality(blocks, cfg()) + check_terminology(blocks, cfg())
    text = ' | '.join(f.issue for f in findings)
    cats = ' | '.join(f.category for f in findings)
    assert 'komsumen' in text.lower() or 'survei komsumen' in text.lower()
    assert 'Indeks Keyakina Konsumen' in text
    assert 'Kapitalisasi' in cats
    assert 'Tanda Baca' in cats


def test_detects_english_typos_and_abbreviation_case():
    blocks = [TextBlock('draft_en.docx','docx','en','Paragraph 1','The Consumer Confidance Index (cci) was maintaned at 123.0,up from 122.9.')]
    findings = check_text_quality(blocks, cfg()) + check_terminology(blocks, cfg())
    combined = ' | '.join(f.issue + ' ' + f.suggestion for f in findings)
    assert 'confidance' in combined.lower()
    assert 'maintaned' in combined.lower()
    assert 'CCI' in combined
