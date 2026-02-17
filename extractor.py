#!/usr/bin/env python3
"""
TextAtomizer: extract clean, sentence-level text from PDF and Word files.
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
from pathlib import Path
from typing import Iterable, List, Sequence

import fitz  # PyMuPDF
from docx import Document

try:
    import pytesseract
    from PIL import Image
except Exception:  # pragma: no cover - optional at runtime
    pytesseract = None
    Image = None

SUPPORTED_EXTENSIONS = {".pdf", ".docx", ".doc"}
ABBREVIATIONS = ("nr", "no", "art", "pct", "alin", "cpv", "etc")
_RAPIDOCR_AVAILABLE: bool | None = None


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Extract sentence-level text from files in a source directory and "
            "write one TXT file per source file."
        )
    )
    parser.add_argument(
        "--source",
        default="Source",
        help="Directory containing input files (.pdf, .docx, .doc). Default: Source",
    )
    parser.add_argument(
        "--export",
        default="Export",
        help="Directory where TXT files will be written. Default: Export",
    )
    parser.add_argument(
        "--ocr-lang",
        default="ron+eng",
        help="Tesseract OCR language code(s). Default: ron+eng",
    )
    parser.add_argument(
        "--min-pdf-text-chars",
        type=int,
        default=80,
        help=(
            "In auto OCR mode, OCR runs only when extracted PDF text chars are below this "
            "threshold and no sentences were parsed. Default: 80"
        ),
    )
    parser.add_argument(
        "--ocr-mode",
        choices=("auto", "off", "always"),
        default="auto",
        help=(
            "OCR mode: auto (only when direct PDF text is weak), "
            "off (never OCR), always (always try OCR). Default: auto"
        ),
    )
    parser.add_argument(
        "--ocr-timeout-sec",
        type=int,
        default=45,
        help="Timeout for each OCR backend attempt in seconds. Default: 45",
    )
    return parser.parse_args()


def next_available_txt_path(export_dir: Path, stem: str) -> Path:
    target = export_dir / f"{stem}.txt"
    if not target.exists():
        return target
    index = 1
    while True:
        candidate = export_dir / f"{stem}_{index}.txt"
        if not candidate.exists():
            return candidate
        index += 1


def normalize_text_key(text: str) -> str:
    lowered = text.lower()
    decomposed = unicodedata.normalize("NFKD", lowered)
    ascii_only = decomposed.encode("ascii", "ignore").decode("ascii")
    return re.sub(r"\s+", " ", ascii_only).strip()


def is_heading_like(line: str) -> bool:
    text = line.strip()
    normalized = normalize_text_key(text)
    if not text:
        return False
    if "caiet de sarcini" in normalized:
        return True
    if (
        normalized.startswith("privind ")
        and "acordului cadru" in normalized
        and "asigur" in normalized
        and not re.search(r"[.!?]$", text)
    ):
        return True
    if len(text) <= 4:
        return True
    if re.match(r"^(nr\.?|no\.?)\s*[:\-]?\s*[\w./-]+$", text.lower()):
        return True
    if re.fullmatch(r"\d+([./-]\d+)*", text):
        return True
    if re.fullmatch(r"(page|pag\.?)\s*\d+(\s*(din|of)\s*\d+)?", text.lower()):
        return True
    if re.fullmatch(r"[ivxlcdm]+", text.lower()):
        return True
    if re.fullmatch(r"[_\-.]{3,}", text):
        return True
    if sum(1 for c in text if c.isalpha() and c.isupper()) >= max(6, int(len(text) * 0.7)):
        return True
    if len(text) < 80 and text.endswith(":"):
        return True
    if re.match(r"^\d+(\.\d+)*\s+[A-ZĂÂÎȘȚ]", text):
        return True
    # Short all-caps fragments are often section labels.
    alpha = [c for c in text if c.isalpha()]
    if alpha and all(c.isupper() for c in alpha) and len(text.split()) <= 6:
        return True
    return False


def is_signature_like(line: str) -> bool:
    text = line.strip().lower()
    signature_markers = [
        "semnatura",
        "signature",
        "digitally signed by",
        "signed by",
        "comisar",
        "inspector sef",
        "aprobat",
        "intocmit",
        "elaborat",
        "vizat",
    ]
    if any(marker in text for marker in signature_markers) and len(text) < 320:
        return True
    if re.fullmatch(r"[_\s.]{6,}", line):
        return True
    if re.match(r"^date\s*:\s*\d{4}[./-]\d{2}[./-]\d{2}", text):
        return True
    # Typical signature name-only line: up to 4 capitalized words.
    parts = [p for p in re.split(r"\s+", line.strip()) if p]
    name_token_pattern = r"[A-ZĂÂÎȘȚ][a-zăâîșț]+(?:-[A-ZĂÂÎȘȚ][a-zăâîșț]+)*"
    if 1 <= len(parts) <= 4 and all(re.fullmatch(name_token_pattern, p) for p in parts):
        return True
    return False


def clean_line(line: str) -> str:
    text = re.sub(r"\s+", " ", line).strip()
    text = text.strip("-•* \t")
    return text


def split_text_to_sentences(text: str) -> List[str]:
    text = text.strip()
    if not text:
        return []
    text = re.sub(r"\s+", " ", text)
    # Keep semicolon as boundary for long official/legal sentences.
    parts = re.split(r"(?<=[.!?;])\s+(?=[A-ZĂÂÎȘȚ0-9])", text)
    return [p.strip() for p in parts if p.strip()]


def stitch_broken_lines(raw_items: Iterable[str]) -> List[str]:
    stitched: List[str] = []
    buffer = ""
    for item in raw_items:
        line = clean_line(item)
        if not line:
            continue
        if not buffer:
            buffer = line
            continue
        previous_ends = bool(re.search(r"[.!?;:]$", buffer))
        line_starts_lower = bool(re.match(r"^[a-zăâîșț]", line))
        if is_heading_like(buffer) or is_signature_like(buffer) or is_heading_like(line) or is_signature_like(line):
            stitched.append(buffer)
            buffer = line
            continue
        if (not previous_ends or line_starts_lower) and len(buffer) < 260:
            buffer = f"{buffer} {line}"
        else:
            stitched.append(buffer)
            buffer = line
    if buffer:
        stitched.append(buffer)
    return stitched


def normalize_and_filter_sentences(raw_items: Iterable[str]) -> List[str]:
    sentences: List[str] = []
    for item in stitch_broken_lines(raw_items):
        line = clean_line(item)
        if not line:
            continue
        if is_heading_like(line):
            continue
        if is_signature_like(line):
            continue
        if len(line) < 2:
            continue
        # Numeric-only or mostly numeric fragments are usually non-content.
        if re.fullmatch(r"[\d\s.,/-]+", line):
            continue
        for sentence in split_text_to_sentences(line):
            if len(sentence) < 2:
                continue
            if re.fullmatch(r"[\d\s.,/-]+", sentence):
                continue
            sentences.append(sentence)
    return sentences


def extract_docx_sentences(path: Path) -> List[str]:
    doc = Document(str(path))
    raw_items: List[str] = []

    for paragraph in doc.paragraphs:
        txt = paragraph.text.strip()
        if not txt:
            continue
        style_name = (paragraph.style.name or "").lower() if paragraph.style else ""
        if "title" in style_name or "heading" in style_name:
            continue
        raw_items.append(txt)

    # Treat each table row as one sentence-like unit.
    for table in doc.tables:
        for row in table.rows:
            row_cells = [clean_line(cell.text) for cell in row.cells if clean_line(cell.text)]
            if row_cells:
                raw_items.append(" | ".join(row_cells))

    return normalize_and_filter_sentences(raw_items)


def convert_doc_to_docx(doc_path: Path) -> Path | None:
    soffice = shutil.which("soffice")
    if not soffice:
        return None

    out_dir = doc_path.parent
    cmd = [
        soffice,
        "--headless",
        "--convert-to",
        "docx",
        str(doc_path),
        "--outdir",
        str(out_dir),
    ]
    try:
        subprocess.run(cmd, check=True, capture_output=True, text=True)
    except Exception:
        return None

    converted = out_dir / f"{doc_path.stem}.docx"
    return converted if converted.exists() else None


def extract_doc_sentences(path: Path) -> List[str]:
    converted = convert_doc_to_docx(path)
    if converted is None:
        raise RuntimeError(
            f"Cannot process .doc file '{path.name}'. Install LibreOffice (soffice) "
            "or convert the file to .docx."
        )
    return extract_docx_sentences(converted)


def extract_pdf_lines_direct(path: Path) -> List[str]:
    lines: List[str] = []
    with fitz.open(path) as doc:
        for page in doc:
            page_dict = page.get_text("dict")
            for block in page_dict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                for line in block.get("lines", []):
                    chunks = []
                    for span in line.get("spans", []):
                        span_text = span.get("text", "").strip()
                        if span_text:
                            chunks.append(span_text)
                    if chunks:
                        merged = " ".join(chunks)
                        lines.append(merged)
    return lines


def extract_pdf_with_ocr_tesseract(path: Path, ocr_lang: str) -> List[str]:
    if pytesseract is None or Image is None:
        raise RuntimeError("pytesseract/Pillow are not available.")
    if not shutil.which("tesseract"):
        raise RuntimeError("Tesseract binary not found in PATH.")
    lines: List[str] = []
    with fitz.open(path) as doc:
        for page in doc:
            # 2x matrix gives better OCR accuracy on typical scanned PDFs.
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            image = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            text = pytesseract.image_to_string(image, lang=ocr_lang)
            lines.extend(text.splitlines())
    return lines


def extract_pdf_with_ocr_rapidocr(path: Path, timeout_sec: int) -> List[str]:
    script = """
import json
import sys
import fitz
import numpy as np
from rapidocr_onnxruntime import RapidOCR

pdf_path = sys.argv[1]
out_path = sys.argv[2]
engine = RapidOCR()
lines = []

with fitz.open(pdf_path) as doc:
    for page in doc:
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
        arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
        result, _ = engine(arr)
        if not result:
            continue
        for item in result:
            if len(item) >= 2 and isinstance(item[1], str):
                lines.append(item[1])

with open(out_path, "w", encoding="utf-8") as f:
    json.dump(lines, f, ensure_ascii=False)
"""

    with tempfile.NamedTemporaryFile(prefix="rapidocr_", suffix=".json", delete=False) as tmp:
        output_path = Path(tmp.name)

    try:
        try:
            completed = subprocess.run(
                [sys.executable, "-c", script, str(path), str(output_path)],
                capture_output=True,
                text=True,
                timeout=max(1, timeout_sec),
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            raise RuntimeError(f"rapidocr timed out after {timeout_sec}s") from exc

        if completed.returncode != 0:
            stderr = completed.stderr.strip()
            summary = stderr[-500:] if stderr else "rapidocr subprocess failed without stderr."
            raise RuntimeError(summary)

        if not output_path.exists():
            return []
        payload = output_path.read_text(encoding="utf-8").strip()
    finally:
        output_path.unlink(missing_ok=True)

    if not payload:
        return []
    try:
        data = json.loads(payload)
    except json.JSONDecodeError as exc:
        raise RuntimeError("rapidocr returned invalid JSON payload.") from exc

    return [line.strip() for line in data if isinstance(line, str) and line.strip()]


def is_rapidocr_available(check_timeout_sec: int = 8) -> bool:
    global _RAPIDOCR_AVAILABLE
    if _RAPIDOCR_AVAILABLE is not None:
        return _RAPIDOCR_AVAILABLE

    check_script = "from rapidocr_onnxruntime import RapidOCR; print('ok')"
    try:
        completed = subprocess.run(
            [sys.executable, "-c", check_script],
            capture_output=True,
            text=True,
            timeout=max(1, check_timeout_sec),
            check=False,
        )
    except subprocess.TimeoutExpired:
        _RAPIDOCR_AVAILABLE = False
        return False

    _RAPIDOCR_AVAILABLE = completed.returncode == 0
    return _RAPIDOCR_AVAILABLE


def extract_pdf_with_ocr(path: Path, ocr_lang: str, ocr_timeout_sec: int) -> List[str]:
    errors: List[str] = []
    backends = [("tesseract", lambda: extract_pdf_with_ocr_tesseract(path, ocr_lang))]
    if is_rapidocr_available():
        backends.append(("rapidocr", lambda: extract_pdf_with_ocr_rapidocr(path, timeout_sec=ocr_timeout_sec)))
    else:
        errors.append("rapidocr: backend unavailable or unstable in this environment.")

    for backend_name, backend in backends:
        try:
            lines = backend()
        except Exception as exc:
            errors.append(f"{backend_name}: {exc}")
            continue
        if lines:
            return lines
    raise RuntimeError("All OCR backends failed: " + " | ".join(errors))


def should_run_ocr(
    direct_text_chars: int, direct_sentence_count: int, min_pdf_text_chars: int, ocr_mode: str
) -> bool:
    if ocr_mode == "off":
        return False
    if ocr_mode == "always":
        return True
    return direct_text_chars < max(0, min_pdf_text_chars) and direct_sentence_count == 0


def extract_pdf_sentences(
    path: Path, ocr_lang: str, min_pdf_text_chars: int, ocr_mode: str, ocr_timeout_sec: int
) -> List[str]:
    direct_lines = extract_pdf_lines_direct(path)
    direct_text_chars = sum(len(line) for line in direct_lines)
    direct_sentences = normalize_and_filter_sentences(direct_lines)

    if not should_run_ocr(direct_text_chars, len(direct_sentences), min_pdf_text_chars, ocr_mode):
        return direct_sentences

    # If direct extraction is weak (or OCR is forced), try OCR.
    try:
        ocr_lines = extract_pdf_with_ocr(path, ocr_lang=ocr_lang, ocr_timeout_sec=ocr_timeout_sec)
        ocr_sentences = normalize_and_filter_sentences(ocr_lines)
        if ocr_sentences:
            return ocr_sentences
    except Exception as exc:
        print(f"[WARN] OCR failed for '{path.name}', using direct extraction: {exc}")

    return direct_sentences


def extract_sentences(
    file_path: Path, ocr_lang: str, min_pdf_text_chars: int, ocr_mode: str, ocr_timeout_sec: int
) -> List[str]:
    suffix = file_path.suffix.lower()
    if suffix == ".pdf":
        return extract_pdf_sentences(
            file_path,
            ocr_lang=ocr_lang,
            min_pdf_text_chars=min_pdf_text_chars,
            ocr_mode=ocr_mode,
            ocr_timeout_sec=ocr_timeout_sec,
        )
    if suffix == ".docx":
        return extract_docx_sentences(file_path)
    if suffix == ".doc":
        return extract_doc_sentences(file_path)
    raise RuntimeError(f"Unsupported file type: {file_path.suffix}")


def write_sentences(output_path: Path, sentences: Sequence[str]) -> None:
    with output_path.open("w", encoding="utf-8") as f:
        for sentence in sentences:
            f.write(sentence.strip())
            f.write("\n\n")


def find_source_files(source_dir: Path) -> List[Path]:
    files = []
    for path in sorted(source_dir.iterdir()):
        if path.is_file() and path.suffix.lower() in SUPPORTED_EXTENSIONS:
            files.append(path)
    return files


def main() -> int:
    args = parse_args()
    source_dir = Path(args.source).resolve()
    export_dir = Path(args.export).resolve()
    export_dir.mkdir(parents=True, exist_ok=True)

    if not source_dir.exists():
        raise RuntimeError(f"Source directory does not exist: {source_dir}")

    source_files = find_source_files(source_dir)
    if not source_files:
        print(f"No supported files found in {source_dir}")
        return 0

    for src in source_files:
        try:
            sentences = extract_sentences(
                src,
                ocr_lang=args.ocr_lang,
                min_pdf_text_chars=args.min_pdf_text_chars,
                ocr_mode=args.ocr_mode,
                ocr_timeout_sec=args.ocr_timeout_sec,
            )
            out_path = next_available_txt_path(export_dir, src.stem)
            write_sentences(out_path, sentences)
            print(f"[OK] {src.name} -> {out_path.name} ({len(sentences)} sentences)")
        except Exception as exc:
            print(f"[ERROR] {src.name}: {exc}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
