from pathlib import Path
import fitz
from PIL import Image, ImageDraw, ImageFont

from qa_checker.extractors import extract_pdf


def test_extract_pdf_ocr_reads_image_pdf(tmp_path: Path):
    img = Image.new("RGB", (1800, 600), "white")
    d = ImageDraw.Draw(img)
    font = ImageFont.truetype("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf", 44)
    d.text((60, 80), "Indeks Keyakinan Konsumen April 2026 sebesar 123,0", fill="black", font=font)
    img_path = tmp_path / "page.png"
    img.save(img_path)

    pdf_path = tmp_path / "scan.pdf"
    doc = fitz.open()
    page = doc.new_page(width=900, height=300)
    page.insert_image(page.rect, filename=str(img_path))
    doc.save(pdf_path)
    doc.close()

    blocks = extract_pdf(pdf_path, enable_ocr=True)
    text = " ".join(b.text for b in blocks)
    assert "123" in text
