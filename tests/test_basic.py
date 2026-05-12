from decimal import Decimal

from qa_checker.utils import normalize_number, extract_numbers
from qa_checker.checkers import _sentence_direction_check
from qa_checker.models import TextBlock


def test_number_normalization():
    assert normalize_number("123,0") == Decimal("123.0")
    assert normalize_number("123.0") == Decimal("123.0")


def test_direction_pass_id():
    block = TextBlock("x.docx", "docx", "id", "Paragraf 1", "dummy")
    findings = _sentence_direction_check(block, "IKK sebesar 123,0, meningkat dibandingkan bulan sebelumnya sebesar 122,9.")
    assert findings == []


def test_direction_fail_id():
    block = TextBlock("x.docx", "docx", "id", "Paragraf 1", "dummy")
    findings = _sentence_direction_check(block, "IKK sebesar 122,0, meningkat dibandingkan bulan sebelumnya sebesar 123,0.")
    assert len(findings) == 1
    assert findings[0].severity == "HIGH"
