from __future__ import annotations

import re
from decimal import Decimal, InvalidOperation
from typing import Iterable, List, Optional

NUMBER_RE = re.compile(r"(?<![\w])(?:\d{1,4}(?:\s*[.,]\s*\d+)?)(?![\w])")
SENTENCE_RE = re.compile(r"(?<=[.!?])\s+|\n+")


def repair_fragmented_numbers(text: str) -> str:
    """Repair common extraction/OCR splits inside decimal numbers.

    Examples:
    - "12 3,9" -> "123,9"
    - "1 23.9" -> "123.9"
    - "123 , 9" -> "123,9"

    This is deliberately conservative: it only joins digit fragments when the
    second fragment contains an explicit decimal separator, so normal phrases
    like "April 2026 123,9" are not collapsed into a wrong number.
    """
    t = text or ""
    # Remove invisible characters that can split numbers in docx/pdf extraction.
    t = re.sub(r"[\u200b\u200c\u200d\ufeff]", "", t)
    # Normalize odd spaces used by PDFs/Word.
    t = t.replace("\xa0", " ")
    # Join a decimal separator separated by spaces: 123 , 9 -> 123,9.
    t = re.sub(r"(?<=\d)\s+([,.])\s+(?=\d)", r"\1", t)
    t = re.sub(r"(?<=\d)([,.])\s+(?=\d)", r"\1", t)
    t = re.sub(r"(?<=\d)\s+([,.])(?=\d)", r"\1", t)
    # Join digit groups only when the second group is the decimal tail.
    # 12 3,9 -> 123,9 ; 1 23,9 -> 123,9.
    t = re.sub(r"(?<!\d)(\d{1,2})\s+(\d{1,2}[,.]\d+)(?!\d)", r"\1\2", t)
    return t


def normalize_ws(text: str) -> str:
    return re.sub(r"\s+", " ", repair_fragmented_numbers(text)).strip()


def split_sentences(text: str) -> List[str]:
    return [normalize_ws(s) for s in SENTENCE_RE.split(text or "") if normalize_ws(s)]


def normalize_number(raw: str) -> Optional[Decimal]:
    """Normalize Indonesian or English decimal string to Decimal.

    Examples: 123,0 -> Decimal('123.0'), 123.0 -> Decimal('123.0').
    Years such as 2026 are still returned; callers can filter them.
    """
    if not raw:
        return None
    cleaned = repair_fragmented_numbers(raw).strip().replace("%", "")
    cleaned = re.sub(r"\s+", "", cleaned)
    # If both separators exist, assume the right-most separator is decimal.
    if "," in cleaned and "." in cleaned:
        if cleaned.rfind(",") > cleaned.rfind("."):
            cleaned = cleaned.replace(".", "").replace(",", ".")
        else:
            cleaned = cleaned.replace(",", "")
    else:
        cleaned = cleaned.replace(",", ".")
    try:
        return Decimal(cleaned)
    except InvalidOperation:
        return None


def extract_numbers(text: str, ignore_years: bool = True, ignore_threshold_100: bool = False) -> List[Decimal]:
    nums: List[Decimal] = []
    for m in NUMBER_RE.finditer(text or ""):
        val = normalize_number(m.group(0))
        if val is None:
            continue
        if ignore_years and 1900 <= val <= 2100 and val == val.to_integral_value():
            continue
        if ignore_threshold_100 and val == Decimal("100"):
            continue
        nums.append(val)
    return nums


def extract_number_strings(text: str) -> List[str]:
    return [m.group(0) for m in NUMBER_RE.finditer(text or "")]


def decimal_key(value: Decimal, places: int = 1) -> str:
    q = Decimal(10) ** -places
    return str(value.quantize(q))


def excerpt(text: str, n: int = 220) -> str:
    t = normalize_ws(text)
    return t if len(t) <= n else t[: n - 3] + "..."


def contains_any(text: str, words: Iterable[str]) -> bool:
    t = (text or "").lower()
    return any(w.lower() in t for w in words)
