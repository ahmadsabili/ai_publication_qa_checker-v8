from decimal import Decimal

from qa_checker.utils import normalize_ws, extract_numbers, normalize_number
from qa_checker.checkers import _extract_claimed_numbers_after_value_marker


def test_repair_fragmented_123_9_from_word_pdf_extraction():
    text = "IKK Maret 2026 yang berada pada level optimis sebesar 12 3,9, meningkat dibandingkan bulan sebelumnya sebesar 122,9."
    fixed = normalize_ws(text)
    assert "123,9" in fixed
    nums = _extract_claimed_numbers_after_value_marker(fixed)
    assert nums[0] == Decimal("123.9")
    assert nums[1] == Decimal("122.9")


def test_repair_space_around_decimal_separator():
    assert normalize_number("123 , 9") == Decimal("123.9")
    assert extract_numbers("sebesar 123 , 9")[0] == Decimal("123.9")
