# Google Colab Quickstart

1. Upload file `ai_publication_qa_checker.zip` ke Colab.
2. Jalankan:

```python
!unzip -q ai_publication_qa_checker.zip
%cd ai_publication_qa_checker
!pip install -r requirements.txt
```

3. Upload dokumen ke folder `input/` atau gunakan sample yang sudah disertakan.
4. Jalankan:

```python
!python main.py \
  --id-docx "input/Narasi SK April 2026.docx" \
  --en-docx "input/Narasi SK April 2026_English.docx" \
  --pdf "input/SK-April-2026.pdf" \
  --xlsx "input/Tabel Series Survei Konsumen April 2026.xlsx" \
  --out "output"
```

5. Download hasil:

```python
from google.colab import files
files.download("output/qa_report.xlsx")
files.download("output/qa_report.html")
```

## OCR PDF scan/gambar di Google Colab

Jika PDF berupa gambar/scan, install Tesseract di Colab:

```bash
!apt-get update -qq
!apt-get install -y tesseract-ocr tesseract-ocr-ind tesseract-ocr-eng
!pip install -r requirements.txt
```

Lalu jalankan program seperti biasa.
