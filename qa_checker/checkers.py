from __future__ import annotations

import json
import re
from collections import Counter, defaultdict
from decimal import Decimal
from pathlib import Path
from typing import Dict, Iterable, List, Tuple, Optional, Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from rapidfuzz import fuzz

from .models import Finding, TextBlock
from .utils import (
    contains_any,
    decimal_key,
    excerpt,
    extract_number_strings,
    extract_numbers,
    normalize_number,
    normalize_ws,
    split_sentences,
)

UP_WORDS_ID = ["meningkat", "lebih tinggi", "kenaikan", "naik", "bertambah"]
DOWN_WORDS_ID = ["menurun", "lebih rendah", "penurunan", "turun", "melemah"]
STABLE_WORDS_ID = ["stabil", "relatif stabil", "terjaga", "tetap kuat"]
UP_WORDS_EN = ["increased", "higher", "up from", "increase"]
DOWN_WORDS_EN = ["lower", "retreating", "down from", "decreased", "decline"]
STABLE_WORDS_EN = ["maintained", "stable", "remained"]


def load_terms(config_path: str | Path) -> dict:
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)



# -----------------------------------------------------------------------------
# Enhanced text-quality, typo, punctuation, capitalization, and terminology QA
# -----------------------------------------------------------------------------

_WORD_RE = re.compile(r"\b[\wÀ-ÿ]+(?:[-'][\wÀ-ÿ]+)?\b", flags=re.UNICODE)
URL_RE = re.compile(r"https?://\S+|www\.\S+", flags=re.IGNORECASE)

# Conservative typo dictionary. This intentionally focuses on common publication
# and central-bank statistical terms, so the checker is useful without creating
# too many false positives from names, cities, or technical abbreviations.
DEFAULT_COMMON_TYPOS_ID: Dict[str, str] = {
    "kyakinan": "keyakinan", "keyaknan": "keyakinan", "keyakina": "keyakinan",
    "ttap": "tetap", "tetaap": "tetap", "tetp": "tetap",
    "konsummen": "konsumen", "komsumen": "konsumen", "kosumen": "konsumen",
    "keyakinan konsummen": "keyakinan konsumen", "survey konsumen": "survei konsumen",
    "survei komsumen": "survei konsumen", "indek": "indeks", "indeksnya": "indeksnya",
    "ekspektasi konsummen": "ekspektasi konsumen", "ekpektasi": "ekspektasi",
    "ekspektas": "ekspektasi", "penghasillan": "penghasilan", "penghasilan saatni": "penghasilan saat ini",
    "lapangan kerjaa": "lapangan kerja", "ketersedian": "ketersediaan",
    "pembelian barang tahanlama": "pembelian barang tahan lama",
    "dibanding kan": "dibandingkan", "dibandingakan": "dibandingkan",
    "dibandingakn": "dibandingkan", "di bandingkan": "dibandingkan",
    "di banding": "dibanding", "lebih tingggi": "lebih tinggi", "lebihtinggi": "lebih tinggi",
    "lebih renda": "lebih rendah", "lebih rendahh": "lebih rendah",
    "tercatat sebsar": "tercatat sebesar", "sebsar": "sebesar", "sebesa r": "sebesar",
    "tecermin": "tecermin",  # accepted BI style; kept as no-op to prevent flagging
    "tercemin": "tecermin", "tercermin": "tecermin",
    "optimiss": "optimis", "optmis": "optimis", "pesimisx": "pesimis",
    "masing masing": "masing-masing", "antara lain": "antara lain",
}

DEFAULT_COMMON_TYPOS_EN: Dict[str, str] = {
    "consummer": "consumer", "consumersurvey": "consumer survey", "costumer": "consumer",
    "confidance": "confidence", "convidence": "confidence", "maintaned": "maintained",
    "maintainned": "maintained", "mantained": "maintained", "econommic": "economic",
    "econmic": "economic", "conditon": "condition", "conditionss": "conditions",
    "curent": "current", "expectationn": "expectation", "expectaion": "expectation",
    "previuos": "previous", "previos": "previous", "montly": "monthly",
    "increasd": "increased", "increaseed": "increased", "decreasd": "decreased",
    "retre ating": "retreating", "accesible": "accessible", "availabe": "available",
    "offical": "official", "indonesia bank": "Bank Indonesia",
}

ID_FUNCTION_WORDS = {
    "dan", "atau", "yang", "di", "ke", "dari", "pada", "dengan", "untuk", "dalam", "oleh",
    "ini", "itu", "bulan", "tahun", "sebesar", "lebih", "tinggi", "rendah", "tetap", "terjaga",
    "meningkat", "menurun", "dibandingkan", "sebelumnya", "sementara", "itu", "terutama",
    "seluruh", "sebagian", "besar", "kecil", "antara", "lain", "masing", "masing-masing",
}

EN_FUNCTION_WORDS = {
    "the", "and", "or", "of", "in", "on", "to", "from", "with", "by", "for", "a", "an",
    "this", "that", "was", "were", "is", "are", "remained", "maintained", "increased",
    "lower", "higher", "previous", "month", "meanwhile", "primarily", "supported",
}


def _canonical_terms_for_language(terms_config: dict, language: str) -> List[str]:
    if language == "id":
        terms = list(terms_config.get("id_terms", {}).keys())
    elif language == "en":
        terms = list(terms_config.get("en_terms", {}).keys())
    else:
        terms = []
    # Bank Indonesia is canonical in both languages.
    if "Bank Indonesia" not in terms:
        terms.append("Bank Indonesia")
    return terms


def _abbreviations_for_language(terms_config: dict, language: str) -> List[str]:
    key = "id_terms" if language == "id" else "en_terms" if language == "en" else None
    if not key:
        return []
    out: List[str] = []
    for aliases in terms_config.get(key, {}).values():
        for a in aliases:
            if a.isupper() and len(a) <= 6:
                out.append(a)
    return sorted(set(out), key=len, reverse=True)


def _find_case_insensitive_variant(text: str, canonical: str) -> bool:
    return canonical.lower() in text.lower() and canonical not in text


def _detect_technical_term_typos(text: str, canonical_terms: List[str]) -> List[Tuple[str, str]]:
    """Return [(suspect phrase, canonical)] for likely misspelled technical terms.

    We compare token n-grams to the official glossary. The threshold is high and
    terms shorter than two tokens are skipped, which avoids noisy generic spell
    checking while still catching cases such as "Indeks Keyakina Konsumen" or
    "Consumer Confidance Index".
    """
    findings: List[Tuple[str, str]] = []
    tokens = _WORD_RE.findall(text or "")
    lowered_tokens = [t.lower() for t in tokens]
    for canonical in canonical_terms:
        canon_tokens = _WORD_RE.findall(canonical)
        n = len(canon_tokens)
        if n < 2 or len(lowered_tokens) < n:
            continue
        canon_low = " ".join(t.lower() for t in canon_tokens)
        for i in range(0, len(tokens) - n + 1):
            phrase = " ".join(tokens[i:i+n])
            phrase_tokens = lowered_tokens[i:i+n]
            phrase_low = " ".join(phrase_tokens)
            if phrase_low == canon_low:
                continue
            # Avoid false positives where a normal phrase is close to a term
            # only because token_sort ignores missing/extra words, e.g.
            # "consumer confidence in" vs "Consumer Confidence Index" or
            # "ketersediaan lapangan kerja dan" vs "Indeks Ketersediaan ...".
            first_ok = fuzz.ratio(phrase_tokens[0], canon_tokens[0].lower()) >= 70
            last_ok = fuzz.ratio(phrase_tokens[-1], canon_tokens[-1].lower()) >= 70
            if not (first_ok and last_ok):
                continue
            # If a canonical token is substantial, the suspect token at the same
            # position must not be only a tiny preposition/article fragment.
            too_short = any(len(ct) >= 4 and len(pt) <= 2 for pt, ct in zip(phrase_tokens, [x.lower() for x in canon_tokens]))
            if too_short:
                continue
            score = fuzz.ratio(phrase_low, canon_low)
            if score >= 86:
                findings.append((phrase, canonical))
                break
    return findings


def _detect_common_typos(text: str, language: str, terms_config: dict) -> List[Tuple[str, str]]:
    typo_map = dict(DEFAULT_COMMON_TYPOS_ID if language == "id" else DEFAULT_COMMON_TYPOS_EN if language == "en" else {})
    typo_map.update(terms_config.get(f"common_typos_{language}", {}))
    hits: List[Tuple[str, str]] = []
    low = (text or "").lower()
    for wrong, correct in typo_map.items():
        if not wrong or wrong == correct:
            continue
        # Multiword phrase: substring with word-ish boundaries.
        pattern = rf"(?<!\w){re.escape(wrong.lower())}(?!\w)"
        if re.search(pattern, low):
            hits.append((wrong, correct))
    return hits




def _domain_lexicon_for_language(terms_config: dict, language: str) -> set[str]:
    """Small domain lexicon for conservative single-word typo detection.

    The checker is not intended to be a general Indonesian/English spellchecker.
    It focuses on words that commonly appear in BI statistical releases so it can
    catch edits such as "kyakinan" and "ttap" without flagging names/cities.
    """
    lex = set(ID_FUNCTION_WORDS if language == "id" else EN_FUNCTION_WORDS if language == "en" else set())
    key = "id_terms" if language == "id" else "en_terms" if language == "en" else None
    if key:
        for term, aliases in terms_config.get(key, {}).items():
            lex.update(w.lower() for w in _WORD_RE.findall(term) if len(w) >= 3)
            for alias in aliases:
                lex.update(w.lower() for w in _WORD_RE.findall(alias) if len(w) >= 3)
    typo_map = DEFAULT_COMMON_TYPOS_ID if language == "id" else DEFAULT_COMMON_TYPOS_EN if language == "en" else {}
    lex.update(v.lower() for v in typo_map.values() if isinstance(v, str))
    if language == "id":
        lex.update({
            "siaran", "pers", "survei", "konsumen", "bank", "indonesia", "maret", "april",
            "januari", "februari", "mei", "juni", "juli", "agustus", "september", "oktober",
            "november", "desember", "mengindikasikan", "kondisi", "ekonomi", "kuat", "optimis", "optimisme",
            "pesimis", "pesimisme", "tecermin", "indeks", "keyakinan", "ekspektasi", "penghasilan", "saat",
            "ketersediaan", "lapangan", "kerja", "pembelian", "barang", "tahan", "lama",
            "dipengaruhi", "ditopang", "terutama", "tercatat", "masing", "sebelumnya", "hasil",
            "lengkap", "dapat", "dilihat", "website", "responden", "kelompok", "pengeluaran",
            "usia", "spasial", "kota", "bulan", "depan", "tetap", "current", "durable", "goods",
        })
    elif language == "en":
        lex.update({
            "press", "release", "consumer", "survey", "confidence", "maintained", "solid", "bank",
            "indonesia", "march", "april", "economic", "conditions", "optimistic", "index", "current",
            "condition", "expectation", "income", "employment", "availability", "durable", "goods",
            "previous", "month", "information", "available", "official", "website", "conducted", "latest",
            "reflected", "primarily", "supported", "meanwhile", "remained", "lower", "higher",
        })
    return lex


def _detect_domain_word_typos(text: str, language: str, terms_config: dict) -> List[Tuple[str, str]]:
    lex = _domain_lexicon_for_language(terms_config, language)
    if not lex:
        return []
    findings: List[Tuple[str, str]] = []
    seen: set[str] = set()
    ignore = {
        "rp", "pdf", "docx", "xlsx", "www", "http", "https", "html", "grafik", "tabel",
        "jakarta", "bandung", "bodebek", "semarang", "surabaya", "medan", "makassar",
        "pontianak", "mataram", "banjarmasin", "lampung", "padang", "denpasar", "ambon",
    }
    for word in _WORD_RE.findall(text or ""):
        raw = word.strip()
        low = raw.lower()
        if low in seen or low in lex or low in ignore:
            continue
        seen.add(low)
        if len(low) < 4 or any(ch.isdigit() for ch in low) or raw.isupper():
            continue
        # Do not flag normal title-case unknown proper nouns unless they are very close to a domain word.
        best_word = ""
        best_score = 0
        for cand in lex:
            if abs(len(cand) - len(low)) > 2:
                continue
            # keep comparisons local enough to reduce false positives
            if cand[0] != low[0] and fuzz.ratio(low[:2], cand[:2]) < 50:
                continue
            score = fuzz.ratio(low, cand)
            if score > best_score:
                best_score = score
                best_word = cand
        # threshold catches kyakinan~keyakinan and ttap~tetap, while avoiding many unrelated words
        threshold = 84 if len(low) <= 5 else 87
        if best_word and best_score >= threshold:
            findings.append((raw, best_word))
    return findings

def _sentence_start_capitalization_issues(text: str) -> List[str]:
    issues: List[str] = []
    # Beginning of block and text after . ! ? should normally start uppercase,
    # unless it starts with a number, abbreviation, or known lowercase unit.
    for m in re.finditer(r"(?:^|[.!?]\s+)([a-zà-ÿ])", text or ""):
        issues.append(m.group(1))
    return issues


def _punctuation_quality_findings(block: TextBlock) -> List[Finding]:
    findings: List[Finding] = []
    text = URL_RE.sub("", block.text)
    checks = [
        (r"[ \t]{2,}", "Spasi ganda terdeteksi.", "Rapikan menjadi satu spasi."),
        (r"\s+([,.;:!?])", "Ada spasi sebelum tanda baca.", "Hapus spasi sebelum tanda baca."),
        (r"([,.;:!?])\1+", "Tanda baca berulang terdeteksi.", "Gunakan satu tanda baca saja."),
        (r"\(\s+", "Ada spasi setelah kurung buka.", "Hapus spasi setelah kurung buka."),
        (r"\s+\)", "Ada spasi sebelum kurung tutup.", "Hapus spasi sebelum kurung tutup."),
        (r"(?<=[A-Za-zÀ-ÿ])[,;:!?](?=[A-Za-zÀ-ÿ])", "Tidak ada spasi setelah tanda baca.", "Tambahkan satu spasi setelah tanda baca."),
        (r"(?<=[.!?])(?=[A-Za-zÀ-ÿ])", "Tidak ada spasi setelah akhir kalimat.", "Tambahkan spasi setelah titik/tanda tanya/tanda seru."),
        (r"\s+-\s+", "Penggunaan tanda hubung berjarak terdeteksi.", "Untuk rentang, gunakan tanda hubung tanpa spasi, misalnya Rp4,1-5 juta."),
    ]
    for pattern, issue, suggestion in checks:
        if re.search(pattern, text):
            findings.append(Finding("LOW", "Ketelitian Teks - Tanda Baca", block.file_name, block.location, excerpt(text), issue, suggestion))
    if text.count("(") != text.count(")"):
        findings.append(Finding("MEDIUM", "Ketelitian Teks - Tanda Baca", block.file_name, block.location, excerpt(text), "Jumlah kurung buka dan kurung tutup tidak seimbang.", "Lengkapi pasangan tanda kurung."))
    if text.count('"') % 2 == 1:
        findings.append(Finding("LOW", "Ketelitian Teks - Tanda Baca", block.file_name, block.location, excerpt(text), "Jumlah tanda kutip ganda tidak seimbang.", "Lengkapi pasangan tanda kutip."))
    return findings


def _decimal_style_findings(block: TextBlock) -> List[Finding]:
    findings: List[Finding] = []
    for raw in extract_number_strings(block.text):
        if block.language == "id" and re.match(r"^\d{1,3}\.\d{1,2}$", raw):
            findings.append(Finding("MEDIUM", "Format Angka", block.file_name, block.location, excerpt(block.text), f"Format desimal '{raw}' memakai titik pada teks Indonesia.", "Gunakan koma desimal, contoh 123,0."))
        if block.language == "en" and re.match(r"^\d{1,3},\d+$", raw):
            findings.append(Finding("MEDIUM", "Format Angka", block.file_name, block.location, excerpt(block.text), f"Format desimal '{raw}' memakai koma pada teks Inggris.", "Gunakan titik desimal, contoh 123.0."))
    return findings


def _capitalization_findings(block: TextBlock, terms_config: dict) -> List[Finding]:
    findings: List[Finding] = []
    text = URL_RE.sub("", block.text)
    # Skip page-side labels/headings from PDFs; line breaks in PDF extraction often
    # make them look like lowercase sentence starts, but they are not prose.
    is_pdf_label = block.file_type == "pdf" and ("Judul/Label" in block.location or len(text) < 35)
    is_all_caps_heading = text.isupper() and len(text) < 80
    canonical_terms = _canonical_terms_for_language(terms_config, block.language)
    for term in canonical_terms:
        if is_all_caps_heading:
            continue
        if _find_case_insensitive_variant(text, term):
            findings.append(Finding(
                "MEDIUM", "Ketelitian Teks - Kapitalisasi Istilah", block.file_name, block.location, excerpt(text),
                f"Kapitalisasi istilah tidak konsisten untuk '{term}'.",
                f"Gunakan bentuk baku: {term}.", evidence=f"canonical={term}", status="WARNING"
            ))
    # Abbreviation case: IKK, IEK, CCI, etc.
    for abbr in _abbreviations_for_language(terms_config, block.language):
        for m in re.finditer(rf"\b{re.escape(abbr)}\b", text, flags=re.IGNORECASE):
            found = m.group(0)
            if found != abbr:
                findings.append(Finding(
                    "MEDIUM", "Ketelitian Teks - Kapitalisasi Singkatan", block.file_name, block.location, excerpt(text),
                    f"Singkatan '{found}' tidak memakai kapitalisasi baku.",
                    f"Gunakan bentuk baku: {abbr}.", evidence=f"found={found}; canonical={abbr}", status="WARNING"
                ))
    # Sentence starts lowercase. Only apply to full DOCX prose paragraphs.
    # PDF extraction often starts blocks in the middle of a sentence, so applying
    # this rule to PDF created false positives.
    if block.file_type == "docx" and not is_pdf_label and _sentence_start_capitalization_issues(text):
        findings.append(Finding(
            "LOW", "Ketelitian Teks - Kapitalisasi Kalimat", block.file_name, block.location, excerpt(text),
            "Ada kalimat yang kemungkinan diawali huruf kecil.",
            "Cek kapitalisasi awal kalimat setelah titik/tanda tanya/tanda seru.", status="WARNING"
        ))
    # Weird mixed-case word, excluding acronyms.
    for w in _WORD_RE.findall(text):
        if len(w) >= 4 and any(c.islower() for c in w) and any(c.isupper() for c in w[1:]) and not w.isupper():
            # Allow camel-ish official product names rarely; flag as low.
            if w not in {"Bank", "Indonesia"}:
                findings.append(Finding(
                    "LOW", "Ketelitian Teks - Kapitalisasi", block.file_name, block.location, excerpt(text),
                    f"Kata '{w}' memiliki kapitalisasi campuran yang tidak lazim.",
                    "Cek apakah kapitalisasi kata tersebut sudah sesuai pedoman redaksi.", evidence=f"word={w}", status="WARNING"
                ))
                break
    return findings


def _typo_findings(block: TextBlock, terms_config: dict) -> List[Finding]:
    findings: List[Finding] = []
    text = URL_RE.sub("", block.text)
    seen_typos: set[tuple[str, str]] = set()

    def add_typo(wrong: str, correct: str) -> None:
        key = (wrong.lower(), correct.lower())
        if key in seen_typos:
            return
        seen_typos.add(key)
        findings.append(Finding(
            "MEDIUM", "Ketelitian Teks - Typo", block.file_name, block.location, excerpt(text),
            f"Kemungkinan typo: '{wrong}'.", f"Ganti menjadi: '{correct}'.", evidence=f"wrong={wrong}; suggestion={correct}", status="WARNING"
        ))

    # 1) common typo dictionary
    for wrong, correct in _detect_common_typos(text, block.language, terms_config):
        add_typo(wrong, correct)
    # 2) conservative domain-word typo detection
    for wrong, correct in _detect_domain_word_typos(text, block.language, terms_config):
        add_typo(wrong, correct)
    # 3) near-miss official terms
    for suspect, canonical in _detect_technical_term_typos(text, _canonical_terms_for_language(terms_config, block.language)):
        findings.append(Finding(
            "HIGH", "Ketelitian Teks - Typo Istilah Teknis", block.file_name, block.location, excerpt(text),
            f"Istilah teknis kemungkinan salah ketik: '{suspect}'.",
            f"Gunakan istilah baku: '{canonical}'.", evidence=f"suspect={suspect}; canonical={canonical}", status="FAIL"
        ))
    # 4) repeated characters in alphabetic words, e.g. konsumen -> konsumennn.
    for w in _WORD_RE.findall(text):
        if len(w) >= 5 and re.search(r"([A-Za-zÀ-ÿ])\1{2,}", w) and not w.isupper():
            findings.append(Finding(
                "LOW", "Ketelitian Teks - Typo", block.file_name, block.location, excerpt(text),
                f"Kata '{w}' memiliki pengulangan huruf yang tidak lazim.",
                "Cek apakah kata tersebut salah ketik.", evidence=f"word={w}", status="WARNING"
            ))
            break
    return findings


def check_text_quality(blocks: Iterable[TextBlock], terms_config: dict) -> List[Finding]:
    findings: List[Finding] = []
    for b in blocks:
        if b.file_type == "pdf_meta" or b.language == "meta":
            continue
        # OCR text can be noisy; still check punctuation/number style only on non-OCR,
        # and apply terminology typo checks carefully to OCR/selectable PDF. This avoids
        # flooding the report with OCR artifacts.
        is_ocr = "OCR" in b.location
        if not is_ocr:
            findings.extend(_punctuation_quality_findings(b))
            findings.extend(_decimal_style_findings(b))
            findings.extend(_capitalization_findings(b, terms_config))
            findings.extend(_typo_findings(b, terms_config))

        # Preferred phrases for English central-bank style.
        if b.language == "en":
            for phrase, replacement in terms_config.get("preferred_en_phrases", {}).items():
                if phrase.lower() in b.text.lower():
                    findings.append(Finding("LOW", "Bilingual / Gaya Bahasa", b.file_name, b.location, excerpt(b.text), f"Frasa '{phrase}' benar secara makna, tetapi dapat terdengar kurang netral untuk publikasi statistik.", f"Pertimbangkan: {replacement}."))
    return findings


def check_terminology(blocks: Iterable[TextBlock], terms_config: dict) -> List[Finding]:
    """Check term consistency inside each block and across all documents.

    This version catches:
    - official term written with inconsistent capitalization;
    - abbreviation capitalization such as ikk/IkK instead of IKK;
    - typo/near-miss of technical terms;
    - inconsistent use of two competing variants across documents.
    """
    findings: List[Finding] = []
    blocks_list = [b for b in blocks if b.file_type != "pdf_meta" and b.language != "meta"]

    # Per-block abbreviation introduction and case consistency.
    for b in blocks_list:
        if "OCR" in b.location:
            continue
        text = URL_RE.sub("", b.text)
        if b.language == "id":
            terms = terms_config.get("id_terms", {})
        elif b.language == "en":
            terms = terms_config.get("en_terms", {})
        else:
            continue
        for long_term, aliases in terms.items():
            for alias in aliases:
                # If abbreviation appears but long form never appears nearby in the opening blocks.
                if re.search(rf"\b{re.escape(alias)}\b", text) and long_term.lower() not in text.lower():
                    if b.file_type == "docx" and (b.paragraph or 999) <= 3:
                        findings.append(Finding("LOW", "Konsistensi Istilah", b.file_name, b.location, excerpt(text), f"Singkatan '{alias}' muncul tanpa istilah lengkap '{long_term}' pada blok yang sama.", "Pastikan istilah lengkap sudah diperkenalkan sebelum singkatan digunakan."))
                # Case-insensitive abbreviation form.
                for m in re.finditer(rf"\b{re.escape(alias)}\b", text, flags=re.IGNORECASE):
                    found = m.group(0)
                    if found != alias:
                        findings.append(Finding("MEDIUM", "Konsistensi Istilah - Singkatan", b.file_name, b.location, excerpt(text), f"Singkatan teknis '{found}' tidak konsisten dengan bentuk baku '{alias}'.", f"Gunakan '{alias}' secara konsisten di seluruh dokumen.", evidence=f"found={found}; canonical={alias}"))
        for term in terms.keys():
            if text.isupper() and len(text) < 80:
                continue
            if term.lower() in text.lower() and term not in text:
                findings.append(Finding("MEDIUM", "Konsistensi Istilah - Kapitalisasi", b.file_name, b.location, excerpt(text), f"Kapitalisasi istilah kemungkinan tidak konsisten untuk '{term}'.", f"Gunakan bentuk baku: {term}."))

    # Cross-document term variant inventory.
    variant_hits: Dict[str, List[Tuple[str, str, str]]] = defaultdict(list)
    for b in blocks_list:
        if b.language not in {"id", "en"} or "OCR" in b.location:
            continue
        for term in _canonical_terms_for_language(terms_config, b.language):
            # Any case-insensitive occurrence contributes to inventory.
            clean_b_text = URL_RE.sub("", b.text)
            if clean_b_text.isupper() and len(clean_b_text) < 80:
                continue
            for m in re.finditer(re.escape(term), clean_b_text, flags=re.IGNORECASE):
                variant = m.group(0)
                variant_hits[term].append((variant, b.file_name, b.location))

    for canonical, hits in variant_hits.items():
        variants = sorted(set(v for v, _, _ in hits))
        noncanonical = [v for v in variants if v != canonical]
        if noncanonical:
            examples = []
            for v, fn, loc in hits:
                if v != canonical:
                    examples.append(f"{v} ({fn} | {loc})")
                    if len(examples) >= 3:
                        break
            findings.append(Finding(
                "MEDIUM", "Konsistensi Istilah - Lintas Dokumen", "Semua dokumen", "Terminologi global", canonical,
                f"Istilah '{canonical}' ditulis dalam beberapa variasi kapitalisasi/penulisan: {', '.join(variants)}.",
                f"Samakan penulisan menjadi '{canonical}' di seluruh Word/PDF.", evidence="; ".join(examples), status="WARNING"
            ))

    # Bilingual map sanity: if an Indonesian technical term appears, expected English term should appear in EN docs.
    id_text = "\n".join(b.text for b in blocks_list if b.language == "id")
    en_text = "\n".join(b.text for b in blocks_list if b.language == "en")
    for id_term, en_term in terms_config.get("bilingual_map", {}).items():
        if "/" in en_term or id_term in ["meningkat", "lebih tinggi", "lebih rendah", "terjaga", "optimis"]:
            continue
        if id_term in id_text and en_text and en_term not in en_text:
            findings.append(Finding(
                "MEDIUM", "Konsistensi Istilah - Bilingual", "Dokumen Inggris", "Seluruh dokumen", id_term,
                f"Istilah Indonesia '{id_term}' ada, tetapi padanan Inggris '{en_term}' tidak ditemukan.",
                f"Gunakan padanan resmi: {en_term}.", evidence=f"ID={id_term}; EN_expected={en_term}", status="WARNING"
            ))
    return findings

def _parse_num(raw: str) -> Decimal:
    val = normalize_number(raw)
    return val if val is not None else Decimal("NaN")


def _compare_current_previous(block: TextBlock, sentence: str, current: Decimal, previous: Decimal, direction: str) -> List[Finding]:
    findings: List[Finding] = []
    if direction == "up" and current <= previous:
        findings.append(Finding("HIGH", "Data vs Narasi - Arah", block.file_name, block.location, excerpt(sentence), f"Narasi menyatakan meningkat/lebih tinggi, tetapi angka {current} tidak lebih besar dari {previous}.", "Perbaiki kata arah perubahan atau angka acuannya.", evidence=f"current={current}; previous={previous}", status="FAIL"))
    if direction == "down" and current >= previous:
        findings.append(Finding("HIGH", "Data vs Narasi - Arah", block.file_name, block.location, excerpt(sentence), f"Narasi menyatakan menurun/lebih rendah, tetapi angka {current} tidak lebih kecil dari {previous}.", "Perbaiki kata arah perubahan atau angka acuannya.", evidence=f"current={current}; previous={previous}", status="FAIL"))
    return findings


def _sentence_direction_check(block: TextBlock, sentence: str) -> List[Finding]:
    """Check only high-confidence current-vs-previous patterns.

    This avoids false positives from age ranges (20-30), chart numbers (Grafik 4),
    expenditure ranges (Rp4,1-5 juta), and list sentences using "masing-masing".
    """
    findings: List[Finding] = []
    s = normalize_ws(sentence)
    low = s.lower()

    # Pattern: sebesar 123,0, meningkat/lebih tinggi ... sebesar 122,9
    patterns = [
        (r"sebesar\s+(\d{1,4}[,.]\d+)\D{0,120}(meningkat|lebih tinggi|naik)\D{0,120}sebesar\s+(\d{1,4}[,.]\d+)", "up"),
        (r"sebesar\s+(\d{1,4}[,.]\d+)\D{0,120}(lebih rendah|menurun|turun)\D{0,120}sebesar\s+(\d{1,4}[,.]\d+)", "down"),
        (r"tercatat\s+(?:sebesar\s+)?(\d{1,4}[,.]\d+)\D{0,120}(lebih tinggi|meningkat)\D{0,120}(?:sebesar\s+)?(\d{1,4}[,.]\d+)", "up"),
        (r"tercatat\s+(?:sebesar\s+)?(\d{1,4}[,.]\d+)\D{0,120}(lebih rendah|menurun)\D{0,120}(?:sebesar\s+)?(\d{1,4}[,.]\d+)", "down"),
        (r"of\s+(\d{1,4}\.\d+)\D{0,80}(up from|higher than|increased from)\D{0,80}(\d{1,4}\.\d+)", "up"),
        (r"to\s+(\d{1,4}\.\d+)\D{0,80}from\s+(\d{1,4}\.\d+)", "up"),
        (r"of\s+(\d{1,4}\.\d+)\D{0,80}(lower than|retreating from|down from)\D{0,80}(\d{1,4}\.\d+)", "down"),
    ]
    for pattern, direction in patterns:
        for m in re.finditer(pattern, low, flags=re.IGNORECASE):
            # In some patterns group 2 is direction, in others group 2 is previous.
            nums = re.findall(r"\d{1,4}[,.]\d+", m.group(0))
            if len(nums) >= 2:
                current, previous = _parse_num(nums[0]), _parse_num(nums[1])
                findings.extend(_compare_current_previous(block, s, current, previous, direction))

    # Pattern for paired lists using masing-masing: current list and previous list.
    # Example: masing-masing sebesar 108,8 dan 112,6, lebih tinggi dari bulan sebelumnya sebesar 107,8 dan 109,2
    if "masing-masing" in low and ("lebih tinggi" in low or "lebih rendah" in low):
        parts = re.findall(r"sebesar\s+((?:\d{1,4}[,.]\d+)(?:\s*(?:,|dan)\s*\d{1,4}[,.]\d+)*)", low)
        if len(parts) >= 2:
            current_nums = [_parse_num(x) for x in re.findall(r"\d{1,4}[,.]\d+", parts[0])]
            previous_nums = [_parse_num(x) for x in re.findall(r"\d{1,4}[,.]\d+", parts[1])]
            direction = "up" if "lebih tinggi" in low else "down"
            for cur, prev in zip(current_nums, previous_nums):
                findings.extend(_compare_current_previous(block, s, cur, prev, direction))

    # Stable claims only when current and previous are explicit in the same sentence.
    if "relatif stabil" in low and "dibanding" in low:
        nums = re.findall(r"\d{1,4}[,.]\d+", low)
        if len(nums) >= 2:
            current, previous = _parse_num(nums[0]), _parse_num(nums[1])
            if abs(current - previous) > Decimal("1.0"):
                findings.append(Finding("MEDIUM", "Logika Narasi", block.file_name, block.location, excerpt(sentence), f"Narasi menyatakan relatif stabil, namun perubahan {current} vs {previous} lebih dari 1 poin.", "Pastikan threshold 'relatif stabil' sesuai pedoman redaksi/statistik.", evidence=f"selisih={abs(current-previous)}"))
    return findings


def check_direction_and_logic(blocks: Iterable[TextBlock]) -> List[Finding]:
    findings: List[Finding] = []
    for b in blocks:
        if b.file_type not in {"docx", "pdf"}:
            continue
        for sent in split_sentences(b.text):
            findings.extend(_sentence_direction_check(b, sent))

            # Optimistic/pessimistic logic only for likely index values (100-200 with decimal).
            # This avoids misreading page/chart numbers, age ranges, and expenditure ranges as index values.
            s = sent.lower()
            likely_index_values = []
            for raw in re.findall(r"\d{1,4}[,.]\d+", sent):
                val = normalize_number(raw)
                if val is not None and Decimal("50") <= val <= Decimal("200") and val != Decimal("100"):
                    likely_index_values.append(val)
            if contains_any(s, ["level optimis", "zona optimis", "optimistic level", "optimistic"]):
                for n in likely_index_values:
                    if n < Decimal("100"):
                        findings.append(Finding("HIGH", "Logika Indeks", b.file_name, b.location, excerpt(sent), f"Kalimat menyatakan optimis, tetapi ada angka indeks {n} di bawah 100.", "Cek ulang klaim optimis/pesimis atau angka indeks terkait.", status="FAIL"))
            if contains_any(s, ["zona pesimis", "level pesimis", "pessimistic"]):
                for n in likely_index_values:
                    if n > Decimal("100"):
                        findings.append(Finding("HIGH", "Logika Indeks", b.file_name, b.location, excerpt(sent), f"Kalimat menyatakan pesimis, tetapi ada angka indeks {n} di atas 100.", "Cek ulang klaim optimis/pesimis atau angka indeks terkait.", status="FAIL"))
    return findings


def build_number_inventory(blocks: Iterable[TextBlock]) -> Dict[str, List[TextBlock]]:
    inv: Dict[str, List[TextBlock]] = defaultdict(list)
    for b in blocks:
        for n in extract_numbers(b.text, ignore_years=True, ignore_threshold_100=False):
            # Ignore small integers that often refer to grafik/table/page numbers.
            if n == n.to_integral_value() and n < Decimal("20"):
                continue
            inv[decimal_key(n)].append(b)
    return inv


def check_narrative_numbers_against_sources(narrative_blocks: Iterable[TextBlock], source_blocks: Iterable[TextBlock]) -> List[Finding]:
    findings: List[Finding] = []
    source_inv = build_number_inventory(source_blocks)
    for b in narrative_blocks:
        for n in extract_numbers(b.text, ignore_years=True, ignore_threshold_100=False):
            # Skip threshold 100 and small graph refs.
            if n == Decimal("100") or (n == n.to_integral_value() and n < Decimal("20")):
                continue
            key = decimal_key(n)
            if key not in source_inv:
                findings.append(Finding("MEDIUM", "Data vs Narasi - Angka", b.file_name, b.location, excerpt(b.text), f"Angka {n} muncul di narasi tetapi tidak ditemukan pada sumber pembanding yang diekstrak.", "Cek kembali angka pada Excel/PDF atau tambahkan toleransi jika angka berasal dari grafik visual yang tidak terbaca teks.", evidence=f"number={n}"))
    return findings


def _numbers_equivalent(a: List[Decimal], b: List[Decimal]) -> bool:
    return [decimal_key(x) for x in a] == [decimal_key(x) for x in b]


def _bilingual_relevant_numbers(text: str) -> List[Decimal]:
    """Extract numbers that are likely to be publication data values.

    Earlier versions compared every number in an aligned ID/EN paragraph. That
    created false positives when Indonesian text used a digit for a time horizon
    such as "6 bulan" while English used words such as "six months".

    For bilingual QA, the high-risk items are the statistical values: indices,
    ratios, percentages, and month-to-month comparison values. Therefore this
    function removes: years, threshold 100, page/chart/table numbers, small
    integer horizons/ranges, and Rp/age range artifacts. Decimal values are kept,
    including small percentages such as 9,7/9.7.
    """
    relevant: List[Decimal] = []
    for raw in extract_number_strings(text):
        n = normalize_number(raw)
        if n is None:
            continue
        # Years are not bilingual data values for this check.
        if 1900 <= n <= 2100 and n == n.to_integral_value():
            continue
        # "indeks >100" is a threshold, not a reported observation.
        if n == Decimal("100"):
            continue
        # Small integers usually represent Grafik/Tabel numbers, page numbers,
        # horizons such as 6 bulan/six months, or age/rupiah ranges. Keep small
        # decimals because percentages like 9.7 are real publication values.
        is_integer = n == n.to_integral_value()
        has_decimal_marker = ("," in raw) or ("." in raw)
        if is_integer and n < Decimal("20") and not has_decimal_marker:
            continue
        relevant.append(n)
    return relevant


def check_bilingual_alignment(id_blocks: List[TextBlock], en_blocks: List[TextBlock], terms_config: dict) -> List[Finding]:
    findings: List[Finding] = []
    max_len = max(len(id_blocks), len(en_blocks))
    for i in range(max_len):
        idb = id_blocks[i] if i < len(id_blocks) else None
        enb = en_blocks[i] if i < len(en_blocks) else None
        if not idb or not enb:
            block = idb or enb
            if block:
                findings.append(Finding("MEDIUM", "Keselarasan Bilingual", block.file_name, block.location, excerpt(block.text), "Jumlah blok/paragraf Indonesia dan Inggris tidak sama.", "Cek apakah ada paragraf yang hilang/berlebih di salah satu bahasa."))
            continue
        id_nums2 = _bilingual_relevant_numbers(idb.text)
        en_nums2 = _bilingual_relevant_numbers(enb.text)
        if not _numbers_equivalent(id_nums2, en_nums2):
            findings.append(Finding("HIGH", "Keselarasan Bilingual - Angka", enb.file_name, enb.location, excerpt(enb.text), "Urutan atau nilai angka data/statistik pada versi Inggris tidak sama dengan versi Indonesia.", "Samakan angka data, periode, dan urutan informasi dengan versi Indonesia. Angka non-data seperti horizon 6 bulan, nomor grafik/tabel, dan ambang indeks >100 diabaikan otomatis.", evidence=f"ID={id_nums2}; EN={en_nums2}", status="FAIL"))

        id_dir = (contains_any(idb.text, UP_WORDS_ID), contains_any(idb.text, DOWN_WORDS_ID))
        en_dir = (contains_any(enb.text, UP_WORDS_EN), contains_any(enb.text, DOWN_WORDS_EN))
        if id_dir != en_dir:
            findings.append(Finding("MEDIUM", "Keselarasan Bilingual - Arah", enb.file_name, enb.location, excerpt(enb.text), "Arah perubahan pada versi Inggris berpotensi tidak sama dengan versi Indonesia.", "Cek kata increased/higher/lower/decreased agar sesuai dengan meningkat/lebih tinggi/lebih rendah pada versi Indonesia.", evidence=f"ID_direction={id_dir}; EN_direction={en_dir}"))

    # Term mapping across full docs.
    id_text = "\n".join(b.text for b in id_blocks)
    en_text = "\n".join(b.text for b in en_blocks)
    for id_term, en_term in terms_config.get("bilingual_map", {}).items():
        # Only check technical noun terms, not direction aliases.
        if "/" in en_term or id_term in ["meningkat", "lebih tinggi", "lebih rendah", "terjaga", "optimis"]:
            continue
        if id_term in id_text and en_term not in en_text:
            findings.append(Finding("MEDIUM", "Keselarasan Bilingual - Terminologi", "Dokumen Inggris", "Seluruh dokumen", id_term, f"Istilah Indonesia '{id_term}' ada, tetapi padanan Inggris '{en_term}' tidak ditemukan.", f"Gunakan padanan: {en_term}."))
    return findings



# -----------------------------------------------------------------------------
# Contextual Excel-vs-Narrative checker
# -----------------------------------------------------------------------------
# The first MVP only checked whether an angka from the narrative existed anywhere
# in PDF/Excel. That can miss errors when the wrong number is still present in the
# workbook for another period/indicator. The functions below compare angka by
# context: indicator + period + location in narrative.

MONTHS_ID_EN = {
    "januari": 1, "jan": 1, "january": 1,
    "februari": 2, "feb": 2, "february": 2,
    "maret": 3, "mar": 3, "march": 3,
    "april": 4, "apr": 4,
    "mei": 5, "may": 5,
    "juni": 6, "jun": 6, "june": 6,
    "juli": 7, "jul": 7, "july": 7,
    "agustus": 8, "agu": 8, "aug": 8, "august": 8,
    "september": 9, "sep": 9,
    "oktober": 10, "okt": 10, "oct": 10, "october": 10,
    "november": 11, "nov": 11,
    "desember": 12, "des": 12, "dec": 12, "december": 12,
}
MONTH_NAMES_ID = {1:"Januari",2:"Februari",3:"Maret",4:"April",5:"Mei",6:"Juni",7:"Juli",8:"Agustus",9:"September",10:"Oktober",11:"November",12:"Desember"}

INDICATOR_ALIASES: Dict[str, List[str]] = {
    "IKK": ["indeks keyakinan konsumen", "ikk", "consumer confidence index", "cci"],
    "IKE": ["indeks kondisi ekonomi saat ini", "ike", "current economic condition index", "ceci"],
    "IEK": ["indeks ekspektasi konsumen", "iek", "consumer expectation index", "cei"],
    "IPSI": ["indeks penghasilan saat ini", "ipsi", "current income index"],
    "IKLK": ["indeks ketersediaan lapangan kerja", "iklk", "job availability index"],
    "IPDG": ["indeks pembelian barang tahan lama", "durable goods", "ipdg"],
}


def _norm_text(s: Any) -> str:
    return normalize_ws(str(s or "")).lower()


def _period_key(year: int, month: int) -> str:
    return f"{year:04d}-{month:02d}"


def _prev_period(period: str) -> str:
    year, month = [int(x) for x in period.split("-")]
    if month == 1:
        return _period_key(year - 1, 12)
    return _period_key(year, month - 1)


def _period_label(period: str) -> str:
    year, month = [int(x) for x in period.split("-")]
    return f"{MONTH_NAMES_ID.get(month, str(month))} {year}"


def _parse_period_from_value(value: Any, fallback_year: Optional[int] = None) -> Optional[str]:
    """Parse Excel/date/header values into YYYY-MM.

    Handles actual Excel dates, strings like Apr-26, April 2026, 2026-04,
    202604, and Indonesian month names.
    """
    if value is None:
        return None
    if hasattr(value, "year") and hasattr(value, "month"):
        try:
            y = int(value.year)
            if 1900 <= y <= 2100:
                return _period_key(y, int(value.month))
        except Exception:
            pass
    s = _norm_text(value)
    if not s:
        return None

    # 2026-04 or 2026/04
    m = re.search(r"\b(20\d{2})[-/](0?[1-9]|1[0-2])\b", s)
    if m:
        return _period_key(int(m.group(1)), int(m.group(2)))

    # 202604
    m = re.search(r"\b(20\d{2})(0[1-9]|1[0-2])\b", s)
    if m:
        return _period_key(int(m.group(1)), int(m.group(2)))

    # Apr-26, Apr 2026, April 2026, April'26
    for name, month in MONTHS_ID_EN.items():
        if re.search(rf"\b{re.escape(name)}\b", s):
            y = None
            ym = re.search(r"\b(20\d{2})\b", s)
            if ym:
                y = int(ym.group(1))
            else:
                ym = re.search(r"(?:-|\s|')([0-9]{2})\b", s)
                if ym:
                    yy = int(ym.group(1))
                    y = 2000 + yy if yy < 70 else 1900 + yy
            if y is None:
                y = fallback_year
            if y:
                return _period_key(y, month)
    return None


def _detect_doc_period(blocks: Iterable[TextBlock]) -> Optional[str]:
    joined = "\n".join(b.text for b in blocks[:8] if getattr(b, "text", None)) if isinstance(blocks, list) else ""
    p = _parse_period_from_value(joined)
    if p:
        return p
    # Fallback: any Month Year anywhere near the beginning.
    for b in list(blocks)[:10] if isinstance(blocks, list) else []:
        p = _parse_period_from_value(b.text)
        if p:
            return p
    return None


def _detect_indicators_in_text(text: str) -> List[Tuple[str, int]]:
    low = _norm_text(text)
    found: List[Tuple[str, int]] = []
    for code, aliases in INDICATOR_ALIASES.items():
        best = None
        for alias in aliases:
            # Word boundary for short abbreviations, substring for long technical terms.
            if len(alias) <= 4:
                m = re.search(rf"\b{re.escape(alias)}\b", low)
            else:
                m = re.search(re.escape(alias), low)
            if m:
                best = m.start() if best is None else min(best, m.start())
        if best is not None:
            found.append((code, best))
    return sorted(found, key=lambda x: x[1])


def _cell_numeric(value: Any) -> Optional[Decimal]:
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float, Decimal)):
        try:
            d = Decimal(str(value))
            if Decimal("-10000") <= d <= Decimal("10000"):
                return d
        except Exception:
            return None
    # Avoid taking numbers embedded in long labels unless value is mostly numeric.
    s = str(value).strip()
    if re.fullmatch(r"[-+]?\d{1,4}(?:[,.]\d+)?%?", s):
        return normalize_number(s)
    return None


def _find_year_near_header(rows: List[Tuple[Any, ...]], row_idx0: int, col_idx0: int) -> Optional[int]:
    """Find the nearest year header for a month header cell.

    Many BI Excel tables use merged-looking year headers: one year cell above the
    first month, followed by 12 month columns. openpyxl reads only the first cell
    of a merged region, so we scan upward and left to find the nearest year.
    """
    best: Optional[Tuple[int, int]] = None  # distance, year
    for rr in range(max(0, row_idx0 - 5), row_idx0 + 1):
        row = rows[rr]
        for cc in range(max(0, col_idx0 - 12), col_idx0 + 1):
            if cc >= len(row):
                continue
            v = row[cc]
            year: Optional[int] = None
            if isinstance(v, int) and 1900 <= v <= 2100:
                year = int(v)
            elif isinstance(v, str):
                m = re.search(r"\b(20\d{2})\b", v)
                if m:
                    year = int(m.group(1))
            if year:
                dist = abs(row_idx0 - rr) * 20 + abs(col_idx0 - cc)
                if best is None or dist < best[0]:
                    best = (dist, year)
    return best[1] if best else None


def _month_from_value(value: Any) -> Optional[int]:
    s = _norm_text(value)
    if not s:
        return None
    # Exact-ish month cell. Avoid matching long narrative text as a header.
    if len(s) > 12:
        return None
    for name, month in MONTHS_ID_EN.items():
        if re.fullmatch(rf"{re.escape(name)}\.?", s):
            return month
    return None


def build_excel_context_index(xlsx_path: str | Path) -> Dict[Tuple[str, str], List[Tuple[Decimal, str]]]:
    """Build index {(indicator, YYYY-MM): [(value, location), ...]} from Excel.

    It searches rows containing known indicator names/abbreviations and aligns
    numeric cells to month/date headers above the row. This catches wrong numbers
    even when the wrong number appears elsewhere in the workbook.
    """
    index: Dict[Tuple[str, str], List[Tuple[Decimal, str]]] = defaultdict(list)
    if not xlsx_path:
        return index
    path = Path(xlsx_path)
    if not path.exists():
        return index

    wb = load_workbook(str(path), data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            max_cols = max(len(r) for r in rows)
            col_period: List[Optional[str]] = [None] * max_cols

            for r_idx0, row in enumerate(rows):
                padded = list(row) + [None] * (max_cols - len(row))

                # Update period map from header rows/cells.
                for c_idx0, v in enumerate(padded):
                    p = _parse_period_from_value(v)
                    if p:
                        col_period[c_idx0] = p
                        continue
                    month = _month_from_value(v)
                    if month:
                        year = _find_year_near_header(rows, r_idx0, c_idx0)
                        if year:
                            col_period[c_idx0] = _period_key(year, month)

                # Detect indicator only from the label area, not the entire row,
                # so row titles/sheet titles don't contaminate all numeric cells.
                label_area = " | ".join(str(v) for v in padded[:8] if v is not None)
                indicators = _detect_indicators_in_text(label_area)
                if not indicators:
                    continue
                code = indicators[0][0]

                for c_idx0, v in enumerate(padded):
                    val = _cell_numeric(v)
                    period = col_period[c_idx0] if c_idx0 < len(col_period) else None
                    if val is None or period is None:
                        continue
                    if val == Decimal("100") or (val == val.to_integral_value() and val < Decimal("20")):
                        continue
                    loc = f"{path.name} | Sheet '{ws.title}' | Cell {get_column_letter(c_idx0 + 1)}{r_idx0 + 1} | {code} {_period_label(period)}"
                    index[(code, period)].append((val, loc))
    finally:
        wb.close()
    return index


def _get_expected_values(excel_index: Dict[Tuple[str, str], List[Tuple[Decimal, str]]], code: str, period: str, sentence: str) -> List[Tuple[Decimal, str]]:
    """Return context-appropriate Excel candidates.

    For headline/general narrative, prefer Sheet 'Tabel 1' (aggregate/national
    series). If the sentence mentions city/group dimensions, keep all candidates.
    """
    vals = excel_index.get((code, period), [])
    if not vals:
        return []
    low = _norm_text(sentence)
    subgroup_terms = [
        "kota", "spasial", "kelompok", "usia", "pengeluaran", "pendidikan",
        "city", "spatial", "age", "expenditure", "education", "group",
        "jakarta", "bandung", "surabaya", "medan", "pontianak", "mataram",
    ]
    if not any(t in low for t in subgroup_terms):
        t1 = [x for x in vals if "Sheet 'Tabel 1'" in x[1]]
        if t1:
            return t1
    return vals

def _value_matches(a: Decimal, b: Decimal, tolerance: Decimal = Decimal("0.05")) -> bool:
    return abs(a - b) <= tolerance


def _excel_expected_text(values: List[Tuple[Decimal, str]]) -> str:
    if not values:
        return "tidak ditemukan"
    # De-duplicate while preserving first locations.
    seen = []
    for val, loc in values:
        key = (decimal_key(val), loc)
        if key not in seen:
            seen.append(key)
    return "; ".join(f"{v} ({loc})" for v, loc in seen[:5])


def _narrative_numbers_for_context(sentence: str) -> List[Decimal]:
    nums = []
    for n in extract_numbers(sentence, ignore_years=True, ignore_threshold_100=False):
        # Remove threshold 100 and small integers that are usually chart/table refs.
        if n == Decimal("100") or (n == n.to_integral_value() and n < Decimal("20")):
            continue
        nums.append(n)
    return nums


def check_narrative_against_excel_context(narrative_blocks: Iterable[TextBlock], xlsx_path: str | Path) -> List[Finding]:
    """High-confidence context check between Word narrative and Excel source.

    Supported patterns cover the common central-bank press-release style:
    - single indicator sentence: IKK April 2026 ... 123,0 ... bulan sebelumnya 122,9
    - paired/current list: IKE dan IEK masing-masing 116,5 dan 129,6
    - English equivalents with CCI/CECI/CEI and previous month.
    """
    blocks = list(narrative_blocks or [])
    findings: List[Finding] = []
    if not blocks or not xlsx_path:
        return findings
    excel_index = build_excel_context_index(xlsx_path)
    if not excel_index:
        findings.append(Finding(
            "MEDIUM", "Data vs Excel - Setup", Path(str(xlsx_path)).name, "Workbook",
            "", "Program belum berhasil membangun index indikator-periode dari Excel.",
            "Pastikan sheet Excel punya baris header periode/bulan dan baris indikator seperti IKK/IKE/IEK. Jika format Excel berbeda, tambahkan mapping manual.",
            status="WARNING",
        ))
        return findings

    doc_period = _detect_doc_period(blocks)
    for b in blocks:
        for sent in split_sentences(b.text):
            indicators = _detect_indicators_in_text(sent)
            if not indicators:
                continue
            if not _is_high_confidence_aggregate_sentence(sent):
                continue
            nums = _extract_claimed_numbers_after_value_marker(sent)
            if not nums:
                continue

            # Current period: explicit in sentence; otherwise use doc title period.
            current_period = _parse_period_from_value(sent) or doc_period
            if not current_period:
                continue
            previous_period = _prev_period(current_period)

            low = _norm_text(sent)
            category_prefix = "PDF vs Excel" if b.file_type == "pdf" else "Data vs Excel"
            # Case A: multiple indicators with "masing-masing" / "respectively".
            # If only one indicator survived extraction but there are multiple values,
            # skip because the PDF text extraction probably split the sentence.
            if len(indicators) < 2 and ("masing-masing" in low or "respectively" in low) and len(nums) > 1:
                continue
            if len(indicators) >= 2 and ("masing-masing" in low or "respectively" in low):
                marker = "masing-masing" if "masing-masing" in low else "respectively"
                marker_pos = low.find(marker)
                current_segment = sent[:]
                # Use the part of the sentence before the comparison to previous month.
                for cut in ["lebih tinggi", "lebih rendah", "dibanding", "from the previous", "previous month"]:
                    cut_pos = _norm_text(current_segment).find(cut)
                    if cut_pos > 0:
                        current_segment = current_segment[:cut_pos]
                        break
                # If the sentence says a parent indicator is supported by components,
                # map only the component indicators after "ditopang/bersumber".
                seg_low = _norm_text(current_segment)
                for trigger in ["ditopang oleh", "bersumber dari", "supported by"]:
                    pos = seg_low.find(trigger)
                    if pos >= 0:
                        current_segment = current_segment[pos + len(trigger):]
                        break
                map_indicators = _detect_indicators_in_text(current_segment)
                current_nums = _extract_claimed_numbers_after_value_marker(current_segment)
                # High-confidence only: the number of indicators and current values must align.
                if len(map_indicators) != len(current_nums):
                    continue
                for idx, (code, _) in enumerate(map_indicators):
                    claimed = current_nums[idx]
                    expected_values = _get_expected_values(excel_index, code, current_period, sent)
                    if expected_values and not any(_value_matches(claimed, exp) for exp, _ in expected_values):
                        findings.append(Finding(
                            "HIGH", f"{category_prefix} - Angka Kontekstual", b.file_name, b.location, excerpt(sent),
                            f"Angka narasi untuk {code} {_period_label(current_period)} adalah {claimed}, tetapi Excel menunjukkan {_excel_expected_text(expected_values)}.",
                            "Perbaiki angka narasi atau cek kembali Excel sumber jika data terbaru belum dimasukkan.",
                            evidence=f"indicator={code}; period={current_period}; claimed={claimed}; expected={_excel_expected_text(expected_values)}",
                            status="FAIL",
                        ))
                continue

            # Case B: one indicator in a sentence.
            # Skip explanatory support/source sentences where the numeric values refer
            # to components not represented by the parent indicator.
            if any(x in low for x in ["ditopang oleh", "bersumber dari", "supported by"]):
                continue
            code = indicators[0][0]
            # First number is usually current value.
            claimed_current = nums[0]
            expected_current = _get_expected_values(excel_index, code, current_period, sent)
            if expected_current and not any(_value_matches(claimed_current, exp) for exp, _ in expected_current):
                findings.append(Finding(
                    "HIGH", f"{category_prefix} - Angka Kontekstual", b.file_name, b.location, excerpt(sent),
                    f"Angka narasi untuk {code} {_period_label(current_period)} adalah {claimed_current}, tetapi Excel menunjukkan {_excel_expected_text(expected_current)}.",
                    "Perbaiki angka narasi atau cek kembali Excel sumber jika data terbaru belum dimasukkan.",
                    evidence=f"indicator={code}; period={current_period}; claimed={claimed_current}; expected={_excel_expected_text(expected_current)}",
                    status="FAIL",
                ))

            # Previous-month number if sentence explicitly compares to previous month.
            has_previous_phrase = any(x in low for x in ["bulan sebelumnya", "previous month", "from", "dibandingkan bulan sebelumnya", "indeks bulan sebelumnya"])
            if has_previous_phrase and len(nums) >= 2:
                claimed_prev = nums[1]
                expected_prev = _get_expected_values(excel_index, code, previous_period, sent)
                if expected_prev and not any(_value_matches(claimed_prev, exp) for exp, _ in expected_prev):
                    findings.append(Finding(
                        "HIGH", f"{category_prefix} - Angka Kontekstual", b.file_name, b.location, excerpt(sent),
                        f"Angka narasi untuk {code} bulan sebelumnya ({_period_label(previous_period)}) adalah {claimed_prev}, tetapi Excel menunjukkan {_excel_expected_text(expected_prev)}.",
                        "Perbaiki angka pembanding bulan sebelumnya atau cek kembali Excel sumber.",
                        evidence=f"indicator={code}; period={previous_period}; claimed={claimed_prev}; expected={_excel_expected_text(expected_prev)}",
                        status="FAIL",
                    ))
    return findings


def _is_high_confidence_aggregate_sentence(sentence: str) -> bool:
    """Return True for sentences that are safe to compare directly to Excel national series.

    We intentionally skip subgroup/city/age/expenditure sentences in v3 because
    they need dimension-aware mapping. This prevents false positives such as
    treating "Rp4,1-5 juta" or "20-30 tahun" as index values.
    """
    low = _norm_text(sentence)
    if not low:
        return False
    # Skip chart/table references or subgroup narratives unless they are only
    # national component sentences.
    subgroup_patterns = [
        "kelompok pengeluaran", "kelompok usia", "tingkat pendidikan",
        "berdasarkan kelompok", "berdasarkan usia", "berdasarkan tingkat",
        "secara spasial", "kota", "responden usia", "responden kelompok",
        "pengeluaran rp", "rp", "juta", "tahun (", "tertinggi", "terendah",
        "jakarta", "bandung", "bodebek", "semarang", "surabaya", "medan",
        "makassar", "bandar lampung", "palembang", "banjarmasin", "padang",
        "pontianak", "samarinda", "manado", "denpasar", "mataram",
        "pangkal pinang", "ambon", "banten",
        "age", "expenditure", "education", "city", "spatial", "respondents aged",
    ]
    if any(x in low for x in subgroup_patterns):
        return False
    # Keep sentences with explicit indicator and value language.
    has_indicator = bool(_detect_indicators_in_text(sentence))
    value_markers = ["sebesar", "tercatat", "mencapai", "menjadi", "of ", "to ", "increased to", "stood at"]
    return has_indicator and any(m in low for m in value_markers)


def _extract_claimed_numbers_after_value_marker(sentence: str) -> List[Decimal]:
    """Extract likely claimed indicator values, excluding threshold and ranges.

    We prefer numbers after words such as sebesar/tercatat/of/to instead of all
    numbers in the sentence. This is safer for publication text because the same
    sentence can contain page/chart numbers, thresholds, or non-index ranges.
    """
    low = sentence
    # Capture up to two numeric values after common value markers.
    patterns = [
        r"(?:sebesar|tercatat sebesar|tercatat|mencapai|menjadi sebesar|menjadi)\s+((?:\d{1,4}[,.]\d+)(?:\s*(?:,|dan)\s*\d{1,4}[,.]\d+)*)",
        r"(?:of|to|at)\s+((?:\d{1,4}\.\d+)(?:\s*(?:,|and)\s*\d{1,4}\.\d+)*)",
    ]
    found: List[Decimal] = []
    for pat in patterns:
        for m in re.finditer(pat, low, flags=re.IGNORECASE):
            for raw in re.findall(r"\d{1,4}[,.]\d+", m.group(1)):
                n = normalize_number(raw)
                if n is not None and n != Decimal("100"):
                    found.append(n)
        if found:
            return found
    return _narrative_numbers_for_context(sentence)


def check_pdf_text_extractability(pdf_blocks: Iterable[TextBlock]) -> List[Finding]:
    """Warn only when a visual PDF page remains unread after OCR fallback.

    v4 changes the behavior from "this page has too few selectable numbers" to
    "this page still has too few numbers after selectable-text extraction + OCR".
    Therefore the old warning should no longer appear merely because a table or
    chart is image-based; it appears only when the program could not read it well.
    """
    findings: List[Finding] = []
    by_page: Dict[int, List[TextBlock]] = defaultdict(list)
    for b in pdf_blocks or []:
        if b.page:
            by_page[int(b.page)].append(b)
    for page, blocks in sorted(by_page.items()):
        readable_blocks = [b for b in blocks if b.file_type == "pdf"]
        meta_blocks = [b for b in blocks if b.file_type == "pdf_meta"]
        text = " ".join(b.text for b in readable_blocks)
        meta_text = " ".join(b.text for b in meta_blocks)
        low = _norm_text(text + " " + meta_text)
        if any(label in low for label in ["lampiran tabel", "tabel 1", "tabel 2", "tabel 3", "tabel 4", "tabel 5", "tabel 6", "tabel 7", "grafik"]):
            nums = extract_numbers(text, ignore_years=True, ignore_threshold_100=False)
            has_ocr = any("ocr" in b.location.lower() for b in readable_blocks)
            ocr_failed = "[ocr_warning]" in low
            if ocr_failed or (not has_ocr and len(nums) < 8 and page >= 8):
                findings.append(Finding(
                    "LOW", "PDF - Keterbacaan Tabel/Grafik", blocks[0].file_name, f"Halaman {page}", excerpt(text or meta_text),
                    "Halaman tabel/grafik PDF belum memiliki cukup angka yang berhasil dibaca setelah ekstraksi teks/OCR.",
                    "Cek halaman PDF secara manual atau tingkatkan kualitas PDF/scan. Jika memakai Windows, pastikan Tesseract OCR terinstall dan tersedia di PATH.",
                    evidence=f"readable_numbers={len(nums)}; has_ocr={has_ocr}; ocr_failed={ocr_failed}", status="WARNING"
                ))
    return findings


def summarize_findings(findings: List[Finding]) -> Dict[str, int]:
    counter = Counter(f.severity for f in findings if f.status != "PASS")
    score = 100 - counter.get("HIGH", 0) * 20 - counter.get("MEDIUM", 0) * 8 - counter.get("LOW", 0) * 2
    score = max(0, score)
    return {
        "HIGH": counter.get("HIGH", 0),
        "MEDIUM": counter.get("MEDIUM", 0),
        "LOW": counter.get("LOW", 0),
        "score": score,
    }


# -----------------------------------------------------------------------------
# v4: OCR-aware PDF visual number checker
# -----------------------------------------------------------------------------

def _excel_global_number_keys(xlsx_path: str | Path) -> set[str]:
    keys: set[str] = set()
    path = Path(str(xlsx_path))
    if not path.exists():
        return keys
    wb = load_workbook(str(path), data_only=True, read_only=True)
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows(values_only=True):
                for v in row:
                    val = _cell_numeric(v)
                    if val is None:
                        continue
                    # Keep likely publication values only: indices/percentages with one decimal.
                    if Decimal("0") <= val <= Decimal("300"):
                        keys.add(decimal_key(val))
    finally:
        wb.close()
    return keys


def check_pdf_visual_numbers_against_excel(pdf_blocks: Iterable[TextBlock], xlsx_path: str | Path) -> List[Finding]:
    """Detect OCR/extracted PDF numbers that do not exist in Excel.

    This is intentionally conservative and focuses on decimal index/percentage-like
    values. It is useful for scanned/image-based PDF pages where contextual row/col
    mapping is not possible yet. Contextual narrative checks still run separately.
    """
    findings: List[Finding] = []
    blocks = list(pdf_blocks or [])
    if not blocks or not xlsx_path:
        return findings
    excel_keys = _excel_global_number_keys(xlsx_path)
    if not excel_keys:
        return findings

    seen: set[tuple[str, str]] = set()
    for b in blocks:
        if b.file_type != "pdf":
            continue
        # Skip OCR metadata/warnings.
        if "OCR Confidence" in b.location or "[OCR_WARNING]" in b.text:
            continue
        location_low = b.location.lower()
        # Apply primarily to OCR blocks and table/chart pages. Selectable narrative
        # is handled by contextual checker, so we avoid duplicate findings.
        text_low = _norm_text(b.text)
        is_visual_context = "ocr" in location_low or any(x in text_low for x in ["grafik", "tabel", "lampiran", "chart", "table"])
        if not is_visual_context:
            continue
        for raw in re.findall(r"\b\d{2,3}[,.]\d\b", b.text):
            val = normalize_number(raw)
            if val is None:
                continue
            if not (Decimal("50") <= val <= Decimal("200")):
                continue
            key = decimal_key(val)
            dedup = (b.location, key)
            if dedup in seen:
                continue
            seen.add(dedup)
            if key not in excel_keys:
                findings.append(Finding(
                    "HIGH", "PDF Visual/OCR vs Excel - Angka Tidak Ditemukan", b.file_name, b.location, excerpt(b.text),
                    f"Angka {val} terbaca dari PDF visual/OCR, tetapi tidak ditemukan di Excel sumber.",
                    "Cek angka pada PDF final. Jika ini angka yang benar-benar ada di grafik/tabel, pastikan Excel sumber sudah final; jika hasil OCR keliru, cek halaman PDF secara manual.",
                    evidence=f"pdf_number={val}; rounded_key={key}; source=OCR/selectable PDF visual",
                    status="FAIL",
                ))
    return findings


def check_pdf_ocr_availability(pdf_blocks: Iterable[TextBlock]) -> List[Finding]:
    findings: List[Finding] = []
    for b in pdf_blocks or []:
        if "[OCR_WARNING]" in b.text:
            findings.append(Finding(
                "LOW", "PDF OCR - Setup", b.file_name, b.location, b.text,
                "Program perlu OCR untuk membaca halaman PDF ini, tetapi OCR engine belum tersedia atau gagal dijalankan.",
                "Install Tesseract OCR dan pastikan command 'tesseract' bisa dipanggil dari terminal, lalu jalankan ulang program.",
                evidence=b.text,
                status="WARNING",
            ))
    return findings
