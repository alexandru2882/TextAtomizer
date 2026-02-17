#!/usr/bin/env python3
"""
TextAtomizer: extract clean, sentence-level text from PDF and Word files.
"""

from __future__ import annotations

import argparse
import re
import shutil
import subprocess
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

try:
    import numpy as np
    from rapidocr_onnxruntime import RapidOCR
except Exception:  # pragma: no cover - optional at runtime
    np = None
    RapidOCR = None


SUPPORTED_EXTENSIONS = {".pdf", ".docx", ".doc"}
ABBREVIATIONS = ("nr", "no", "art", "pct", "alin", "cpv", "etc")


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
        help="If extracted PDF text chars are below this, OCR is used. Default: 80",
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


def extract_pdf_with_ocr_rapidocr(path: Path) -> List[str]:
    if RapidOCR is None or np is None:
        raise RuntimeError("rapidocr-onnxruntime is not available.")
    engine = RapidOCR()
    lines: List[str] = []
    with fitz.open(path) as doc:
        for page in doc:
            pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
            # RapidOCR accepts numpy arrays in BGR/RGB.
            arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
            result, _ = engine(arr)
            if not result:
                continue
            for item in result:
                # item format: [box_points, text, confidence]
                if len(item) >= 2 and isinstance(item[1], str):
                    lines.append(item[1])
    return lines


def extract_pdf_with_ocr(path: Path, ocr_lang: str) -> List[str]:
    errors: List[str] = []
    for backend in (
        lambda: extract_pdf_with_ocr_tesseract(path, ocr_lang),
        lambda: extract_pdf_with_ocr_rapidocr(path),
    ):
        try:
            lines = backend()
            if lines:
                return lines
        except Exception as exc:
            errors.append(str(exc))
    raise RuntimeError("All OCR backends failed: " + " | ".join(errors))


def extract_pdf_sentences(path: Path, ocr_lang: str, min_pdf_text_chars: int) -> List[str]:
    direct_lines = extract_pdf_lines_direct(path)
    direct_text_chars = sum(len(line) for line in direct_lines)
    direct_sentences = normalize_and_filter_sentences(direct_lines)

    if direct_text_chars >= min_pdf_text_chars:
        return direct_sentences

    # If direct extraction is weak, try OCR.
    try:
        ocr_lines = extract_pdf_with_ocr(path, ocr_lang)
        ocr_sentences = normalize_and_filter_sentences(ocr_lines)
        if ocr_sentences:
            return ocr_sentences
    except Exception as exc:
        if direct_sentences:
            print(f"[WARN] OCR unavailable for '{path.name}', using direct extraction: {exc}")
            return direct_sentences
        raise

    return direct_sentences


def extract_sentences(file_path: Path, ocr_lang: str, min_pdf_text_chars: int) -> List[str]:
    suffix = file_path.suffix.lower()
    if suffix == ".pdf":
        return extract_pdf_sentences(file_path, ocr_lang=ocr_lang, min_pdf_text_chars=min_pdf_text_chars)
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
                src, ocr_lang=args.ocr_lang, min_pdf_text_chars=args.min_pdf_text_chars
            )
            out_path = next_available_txt_path(export_dir, src.stem)
            write_sentences(out_path, sentences)
            print(f"[OK] {src.name} -> {out_path.name} ({len(sentences)} sentences)")
        except Exception as exc:
            print(f"[ERROR] {src.name}: {exc}")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
