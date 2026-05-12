# AI-Assisted Publication Quality Checker for Statistical Releases

Project ini adalah MVP untuk otomatisasi pengecekan kualitas publikasi statistik, terutama dokumen seperti **Survei Konsumen Bank Indonesia**. Fokus pengecekan:

1. **Ketelitian teks**: typo dasar, tanda baca, kapitalisasi, format angka, konsistensi istilah.
2. **Data dan narasi sinkron**: angka dan arah perubahan dalam narasi dibandingkan dengan sumber PDF/Excel yang diekstrak.
3. **Keselarasan bilingual Indonesia-Inggris**: angka, arah perubahan, dan terminologi.
4. **Elaborasi dan logika penyampaian**: klaim optimis/pesimis, meningkat/menurun, terjaga/stabil.

> Catatan penting: sistem ini adalah alat bantu reviewer. Keputusan final kelayakan publikasi tetap perlu validasi manusia.

---

## Struktur Folder

```text
ai_publication_qa_checker/
  main.py
  app_streamlit.py
  requirements.txt
  README.md
  config/
    terms.json
  qa_checker/
    __init__.py
    models.py
    utils.py
    extractors.py
    checkers.py
    report.py
    pipeline.py
  input/
    .gitkeep
  output/
    .gitkeep
```

---

## Cara Install

### Opsi A — Google Colab

Upload folder project atau zip ke Google Colab, lalu jalankan:

```bash
!pip install -r requirements.txt
```

### Opsi B — Laptop / local Python

```bash
python -m venv .venv
# Windows
.venv\Scripts\activate
# Mac/Linux
source .venv/bin/activate

pip install -r requirements.txt
```

---

## Cara Pakai CLI

Letakkan file input di folder `input/`, lalu jalankan:

```bash
python main.py \
  --id-docx "input/Narasi SK April 2026.docx" \
  --en-docx "input/Narasi SK April 2026_English.docx" \
  --pdf "input/SK-April-2026.pdf" \
  --xlsx "input/Tabel Series Survei Konsumen April 2026.xlsx" \
  --out "output"
```

Output:

```text
output/qa_report.xlsx
output/qa_report.html
```

---

## Cara Pakai Streamlit UI

```bash
streamlit run app_streamlit.py
```

Lalu upload file melalui sidebar:

- Narasi Indonesia `.docx`
- Narasi Inggris `.docx`
- Publikasi final `.pdf`
- Data sumber `.xlsx`

Klik **Jalankan QA** dan download hasilnya.

---

## Penjelasan Modul

### 1. Extractors

File: `qa_checker/extractors.py`

Fungsi:

- `extract_docx()` membaca paragraf dan tabel Word.
- `extract_pdf()` membaca teks PDF per halaman.
- `extract_xlsx()` membaca semua baris Excel sebagai sumber angka.

Setiap hasil ekstraksi disimpan sebagai `TextBlock` yang punya metadata:

```text
file_name, file_type, language, location, page, paragraph, sheet, row, text
```

Metadata ini membuat report dapat menampilkan lokasi error secara spesifik.

### 2. Checkers

File: `qa_checker/checkers.py`

Modul pengecekan:

- `check_text_quality()` untuk spasi, tanda baca, format angka, dan style phrase.
- `check_terminology()` untuk konsistensi istilah.
- `check_direction_and_logic()` untuk arah naik/turun dan klaim optimis/pesimis.
- `check_narrative_numbers_against_sources()` untuk membandingkan angka narasi vs PDF/Excel.
- `check_bilingual_alignment()` untuk membandingkan paragraf Indonesia dan Inggris.

### 3. Report

File: `qa_checker/report.py`

Menghasilkan:

- `qa_report.xlsx`: Summary, Findings, Extracted_Text.
- `qa_report.html`: versi mudah dibaca di browser.

---

## Kustomisasi Istilah

Edit file:

```text
config/terms.json
```

Contoh:

```json
{
  "id_terms": {
    "Indeks Keyakinan Konsumen": ["IKK"]
  },
  "en_terms": {
    "Consumer Confidence Index": ["CCI"]
  },
  "bilingual_map": {
    "Indeks Keyakinan Konsumen": "Consumer Confidence Index",
    "IKK": "CCI"
  }
}
```

Tambahkan istilah teknis lain sesuai kebutuhan departemen.

---

## Interpretasi Score

| Score | Status |
|---:|---|
| 90–100 | Layak publikasi dengan minor edit |
| 75–89 | Perlu revisi terbatas sebelum publikasi |
| <75 | Belum layak publikasi - perlu revisi mayor |

High finding otomatis membuat status menjadi perlu revisi mayor.

---

## Batasan MVP

1. Belum membaca angka dari grafik sebagai gambar/OCR secara penuh.
2. Validasi grafik visual masih berbasis teks yang bisa diekstrak dari PDF dan angka Excel.
3. Grammar checker masih berbasis rule sederhana, bukan LLM.
4. Pairing bilingual masih berdasarkan urutan paragraf. Untuk dokumen panjang, disarankan menambahkan nomor section agar pairing lebih akurat.
5. Untuk data statistik kompleks, perlu mapping indikator Excel yang lebih spesifik sesuai format tabel resmi.

---

## Upgrade Lanjutan

Setelah MVP stabil, fitur yang bisa ditambahkan:

1. OCR grafik/tabel visual menggunakan Tesseract atau model vision.
2. LLM optional untuk grammar dan bilingual alignment.
3. Mapping otomatis indikator-periode dari Excel.
4. UI approval workflow: Reviewer → Approver → Final.
5. Log audit setiap perubahan narasi.
6. Export Word berisi komentar revisi otomatis.


## Update v3 - PDF Consistency Checker

Versi v3 menambahkan pengecekan PDF final terhadap Excel sumber. Program sekarang tidak hanya mengecek Word Indonesia/Inggris, tetapi juga membaca teks PDF dan membandingkan angka narasi PDF dengan Excel berdasarkan konteks `indikator + periode`.

Pengecekan baru:

1. **PDF vs Excel - Angka Kontekstual**
   - Contoh: IKK April 2026 di PDF harus sama dengan IKK April 2026 di Excel.
   - Jika angka PDF salah tetapi angka tersebut ada di bagian lain Excel, program tetap menandai error karena pengecekan sudah berbasis konteks.

2. **PDF - Keterbacaan Tabel/Grafik**
   - Jika halaman tabel/grafik PDF tidak memiliki angka yang bisa diekstrak sebagai teks, program memberi warning.
   - Ini penting karena sebagian tabel/grafik PDF bisa berupa gambar, sehingga validasi visual langsung butuh OCR atau file Excel sumber.

3. **Pengurangan false positive**
   - Program menghindari membaca rentang seperti `Rp4,1-5 juta` atau `20-30 tahun` sebagai angka indikator.
   - Kalimat subgroup/kota/usia/pengeluaran tidak dipaksakan dibandingkan dengan angka nasional Excel.

## Update v4 - PDF OCR untuk PDF gambar/scan

Versi v4 menambahkan mode hybrid PDF reader:

1. Membaca text selectable dari PDF dengan PyMuPDF.
2. Jika halaman PDF berupa scan/gambar, tabel/grafik tidak selectable, atau angka yang terbaca terlalu sedikit, program otomatis menjalankan OCR.
3. Hasil OCR ditandai di report pada lokasi `Halaman X, OCR ...`, sehingga reviewer tahu angka berasal dari pembacaan visual.
4. Angka decimal yang terbaca dari halaman visual/OCR juga dibandingkan dengan Excel sumber.

### Instalasi OCR di Windows

Library Python `pytesseract` membutuhkan aplikasi Tesseract OCR di Windows.

1. Install Tesseract OCR untuk Windows.
2. Pastikan folder instalasi Tesseract masuk ke `PATH` Windows.
3. Tutup dan buka lagi VS Code.
4. Cek dari terminal:

```powershell
tesseract --version
```

Jika command tersebut berhasil, jalankan ulang:

```powershell
python -m pip install -r requirements.txt
python -m streamlit run app_streamlit.py
```

Catatan: OCR tetap bisa salah membaca angka pada PDF yang buram, miring, atau resolusinya rendah. Karena itu report v4 menampilkan lokasi dan evidence agar reviewer bisa memverifikasi halaman terkait.

## Update v5 - Perbaikan Bilingual Number Detection

Versi v5 memperbaiki false positive pada modul bilingual ketika angka non-data seperti `6 bulan`, nomor grafik/tabel, ambang `indeks >100`, atau nomor halaman ikut dibandingkan dengan versi Inggris. Sekarang modul bilingual hanya membandingkan angka data/statistik yang relevan, seperti nilai indeks, rasio, persentase, dan angka pembanding bulan sebelumnya.


## Update v6 - Perbaikan pembacaan angka terfragmentasi

Versi v6 memperbaiki kasus angka indeks yang terpotong saat diekstrak dari Word/PDF/OCR, misalnya `123,9` terbaca menjadi `12.9` karena ada hidden character/spasi di tengah angka.

Perbaikan utama:
- Menghapus zero-width/invisible characters dari teks hasil ekstraksi.
- Menggabungkan kembali angka yang terfragmentasi seperti `12 3,9` menjadi `123,9`.
- Mengoreksi spasi di sekitar pemisah desimal seperti `123 , 9` menjadi `123,9`.
- Regex angka diperluas agar tidak kehilangan digit pertama pada nilai indeks.
- Test baru ditambahkan untuk memastikan `123,9` tidak lagi terbaca sebagai `12,9`.

## v7 - Enhanced Text Quality Checker

Versi ini memperkuat modul ketelitian teks:

- Deteksi typo Bahasa Indonesia dan Inggris berbasis kamus typo umum + fuzzy matching terhadap istilah teknis resmi.
- Deteksi kesalahan tanda baca: spasi ganda, spasi sebelum tanda baca, tanda baca berulang, tidak ada spasi setelah tanda baca, kurung/kutip tidak seimbang.
- Deteksi inkonsistensi kapitalisasi istilah teknis, singkatan seperti IKK/IKE/IEK/CCI/CECI/CEI, dan awal kalimat.
- Deteksi konsistensi istilah lintas dokumen Word Indonesia, Word Inggris, dan PDF.
- Mengurangi false positive dari URL, heading PDF, label grafik/tabel, dan teks OCR yang noisy.

Catatan: untuk dokumen hasil scan/OCR, hasil typo OCR tidak dipaksakan sebagai temuan karena OCR bisa salah membaca huruf. Pengecekan typo tetap berjalan kuat pada Word dan PDF text-based/selectable.

## v8 update - Text Quality Fix

Perbaikan utama:
- Menangkap typo kata domain Bahasa Indonesia seperti `kyakinan` → `keyakinan` dan `ttap` → `tetap`.
- Menambahkan typo detection berbasis kamus domain + fuzzy matching yang konservatif.
- Menghilangkan false positive `Ada kalimat yang kemungkinan diawali huruf kecil` pada PDF, karena blok PDF sering dimulai dari potongan kalimat akibat ekstraksi layout.
- Mengurangi duplikasi temuan typo di report.

Test internal: `14 passed`.
