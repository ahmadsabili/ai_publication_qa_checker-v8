from __future__ import annotations

from dataclasses import dataclass, asdict
from typing import Any, Dict, Optional


@dataclass
class TextBlock:
    file_name: str
    file_type: str
    language: str
    location: str
    text: str
    page: Optional[int] = None
    paragraph: Optional[int] = None
    sheet: Optional[str] = None
    row: Optional[int] = None


@dataclass
class Finding:
    severity: str  # PASS, LOW, MEDIUM, HIGH
    category: str
    file_name: str
    location: str
    text_excerpt: str
    issue: str
    suggestion: str
    evidence: str = ""
    status: str = "WARNING"  # PASS, WARNING, FAIL

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)
