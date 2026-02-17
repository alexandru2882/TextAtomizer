# TextAtomizer

Extracts clean, sentence-level text from files in `Source/` and writes one `.txt` output per source file into `Export/`.

Supported inputs:
- `.pdf`
- `.docx`
- `.doc` (via LibreOffice conversion)

## What the tool does

For each source file, the program:
- reads the document content;
- removes likely noise such as titles/headings, page numbers, numbering-only lines, and signature-like lines;
- splits paragraph text into sentences;
- treats table rows as sentence-like units;
- writes each sentence on its own line with one empty line between sentences.

Output format example:

```text
First sentence.

Second sentence.

Third sentence.
```

If `Export/<name>.txt` already exists, it creates `Export/<name>_1.txt`, then `_2`, etc.

## OCR behavior for scanned PDFs

For PDFs:
- the tool first attempts direct text extraction;
- default OCR mode is `auto`, which runs OCR only when:
  - extracted text is below the threshold (`--min-pdf-text-chars`, default `80`), and
  - no sentences were parsed from direct extraction;
- OCR backend order:
  - `tesseract` (if installed),
  - `rapidocr-onnxruntime` fallback (only if backend health check passes).

Additional OCR controls:
- `--ocr-mode auto|off|always` (default: `auto`)
- `--ocr-timeout-sec <seconds>` per OCR backend attempt (default: `45`)

Default OCR languages: `ron+eng` (Romanian + English).

## Requirements

- Python 3.10+
- Python packages from `requirements.txt`
- Optional for best OCR quality on image-only PDFs: Tesseract OCR
- Optional for `.doc`: LibreOffice (`soffice`) for conversion to `.docx`

## Installation

1. Create and activate a virtual environment (recommended):

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

2. Install Python dependencies:

```powershell
pip install -r requirements.txt
```

3. (Optional) Install Tesseract OCR (recommended for OCR quality):
- Windows: install Tesseract and ensure `tesseract.exe` is on `PATH`.

## Usage

Default directories:
- input: `Source/`
- output: `Export/`

Run:

```powershell
python extractor.py
```

Custom directories:

```powershell
python extractor.py --source Source --export Export
```

Adjust OCR language:

```powershell
python extractor.py --ocr-lang ron+eng
```

Adjust OCR trigger threshold:

```powershell
python extractor.py --min-pdf-text-chars 120
```

Disable OCR completely:

```powershell
python extractor.py --ocr-mode off
```

## Project structure

```text
.
├── Source/
├── Export/
├── extractor.py
├── requirements.txt
└── README.md
```

## Notes on filtering heuristics

The cleanup uses practical heuristics (not strict document semantics), including:
- dropping very short or numeric-only lines;
- dropping probable heading patterns and page counters;
- dropping signature-like markers (`semnatura`, `signature`, long underscore lines).

Because document layouts vary, you may occasionally want to tune heuristics in `extractor.py`.

## Exit behavior

- Each processed file prints `[OK] ...` and sentence count.
- Failures for individual files print `[ERROR] ...` and processing continues for the rest.
