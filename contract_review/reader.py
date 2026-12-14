"""Document reader for DOCX and PDF contracts with page/block readability checks."""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Callable, Literal

import pymupdf
from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph

OcrFn = Callable[[bytes, int], str]

PageStatus = Literal["readable", "partially_readable", "unreadable"]
TextSource = Literal["text", "ocr", "mixed", "none"]

_HEADING_RE = re.compile(r"^(MADDE\s+\d+|EK[-\s]?\d+)\b", re.IGNORECASE)
_CLEAN_PDF_SPACE_RE = re.compile(r"[ \t]+")


@dataclass
class TableBlock:
    index: int
    section_hint: str
    page: int | None
    headers: list[str]
    rows: list[list[str]]


@dataclass
class ImageBlock:
    page: int | None
    width: int
    height: int
    area_ratio: float
    sha256: str
    significant: bool


@dataclass
class PageReadResult:
    page: int
    status: PageStatus
    text: str
    source: TextSource
    reasons: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    readable_block_count: int = 0
    corrupted_block_count: int = 0
    images: list[ImageBlock] = field(default_factory=list)
    ocr_text: str | None = None


@dataclass
class ParsedDocument:
    path: str
    file_type: Literal["docx", "pdf"]
    sha256: str
    paragraphs: list[str] = field(default_factory=list)
    tables: list[TableBlock] = field(default_factory=list)
    pages: list[PageReadResult] = field(default_factory=list)
    images: list[ImageBlock] = field(default_factory=list)
    unreadable_pages: list[dict[str, Any]] = field(default_factory=list)
    partially_readable_pages: list[dict[str, Any]] = field(default_factory=list)
    coverage_complete: bool = True

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def _sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _clean_text(text: str) -> str:
    cleaned = text.replace("\xa0", " ").replace("\xad", "-")
    lines = [_CLEAN_PDF_SPACE_RE.sub(" ", line).strip() for line in cleaned.splitlines()]
    return "\n".join(line for line in lines if line)


def _block_corruption_ratio(text: str) -> float:
    """Return ratio of corrupted/unreadable characters (PUA, U+FFFD, control chars)."""
    chars = [ch for ch in text if not ch.isspace()]
    if not chars:
        return 0.0

    bad = 0
    for ch in chars:
        code = ord(ch)
        is_pua = (0xE000 <= code <= 0xF8FF) or (0xF0000 <= code <= 0xFFFFD)
        is_control = code < 32 and ch not in ("\n", "\r", "\t")
        if ch == "\ufffd" or is_pua or is_control:
            bad += 1
    return bad / len(chars)


def _is_block_corrupted(text: str, threshold: float = 0.30) -> bool:
    return _block_corruption_ratio(text) >= threshold


def _read_docx(path: Path, raw_bytes: bytes) -> ParsedDocument:
    doc = Document(path)
    paragraphs: list[str] = []
    tables: list[TableBlock] = []
    images: list[ImageBlock] = []

    last_heading = ""
    table_idx = 0

    for child in doc.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            para = Paragraph(child, doc)
            text = _clean_text(para.text)
            if not text:
                continue
            paragraphs.append(text)
            style_name = (para.style.name if para.style else "") or ""
            if style_name.startswith("Heading") or _HEADING_RE.match(text):
                last_heading = text
        elif tag == "tbl":
            table_idx += 1
            tbl = Table(child, doc)
            matrix = [
                [_clean_text(cell.text) for cell in row.cells]
                for row in tbl.rows
            ]
            if not matrix:
                continue
            headers = matrix[0]
            rows = matrix[1:] if len(matrix) > 1 else []
            tables.append(
                TableBlock(
                    index=table_idx,
                    section_hint=last_heading,
                    page=None,
                    headers=headers,
                    rows=rows,
                )
            )

    for rel in doc.part.rels.values():
        if "image" in rel.reltype:
            blob = rel.target_part.blob
            images.append(
                ImageBlock(
                    page=None,
                    width=0,
                    height=0,
                    area_ratio=0.0,
                    sha256=_sha256_bytes(blob),
                    significant=False,
                )
            )

    return ParsedDocument(
        path=str(path),
        file_type="docx",
        sha256=_sha256_bytes(raw_bytes),
        paragraphs=paragraphs,
        tables=tables,
        pages=[],
        images=images,
        unreadable_pages=[],
        partially_readable_pages=[],
        coverage_complete=True,
    )


def _extract_pdf_images(
    pdf_doc: pymupdf.Document,
    page: pymupdf.Page,
    page_no: int,
    min_image_area_ratio: float,
) -> list[ImageBlock]:
    page_area = max(page.rect.get_area(), 1.0)
    results: list[ImageBlock] = []
    seen_xrefs: set[int] = set()

    for img_info in page.get_images(full=True):
        xref = img_info[0]
        if xref in seen_xrefs:
            continue
        seen_xrefs.add(xref)

        rects = page.get_image_rects(xref)
        if rects:
            covered = sum(r.get_area() for r in rects)
            area_ratio = min(1.0, covered / page_area)
        else:
            area_ratio = 0.0

        width = int(img_info[2] or 0)
        height = int(img_info[3] or 0)
        img_hash = ""
        try:
            extracted = pdf_doc.extract_image(xref)
            if extracted and extracted.get("image"):
                img_hash = _sha256_bytes(extracted["image"])
        except Exception:
            img_hash = ""

        results.append(
            ImageBlock(
                page=page_no,
                width=width,
                height=height,
                area_ratio=round(area_ratio, 4),
                sha256=img_hash,
                significant=area_ratio >= min_image_area_ratio,
            )
        )

    return results


def _read_pdf(
    path: Path,
    raw_bytes: bytes,
    *,
    min_image_area_ratio: float = 0.15,
    ocr_fn: OcrFn | None = None,
    ocr_dpi: int = 300,
) -> ParsedDocument:
    pdf_doc = pymupdf.open(path)
    pages: list[PageReadResult] = []
    all_paragraphs: list[str] = []
    all_tables: list[TableBlock] = []
    all_images: list[ImageBlock] = []
    unreadable_pages: list[dict[str, Any]] = []
    partially_readable_pages: list[dict[str, Any]] = []
    table_idx = 0

    try:
        for idx, page in enumerate(pdf_doc):
            page_no = idx + 1
            blocks = page.get_text("blocks")
            readable_blocks: list[str] = []
            corrupted_count = 0

            for block in blocks:
                block_type = block[6]
                if block_type != 0:
                    continue
                raw_block_text = block[4] or ""
                if not raw_block_text.strip():
                    continue
                if _is_block_corrupted(raw_block_text):
                    corrupted_count += 1
                else:
                    cleaned = _clean_text(raw_block_text)
                    if cleaned:
                        readable_blocks.append(cleaned)

            page_images = _extract_pdf_images(pdf_doc, page, page_no, min_image_area_ratio)
            all_images.extend(page_images)
            significant_images = [img for img in page_images if img.significant]

            page_text = "\n".join(readable_blocks)
            reasons: list[str] = []
            warnings: list[str] = []
            status: PageStatus
            source: TextSource

            if not readable_blocks:
                source = "none"
                if corrupted_count > 0:
                    status = "unreadable"
                    reasons.append("corrupted_font_encoding")
                    warnings.append(
                        f"Sayfa {page_no} okunamadı (bozuk font kodlaması, OCR veya manuel inceleme gerekir)."
                    )
                elif significant_images or page_images:
                    status = "unreadable"
                    reasons.append("no_text_layer")
                    warnings.append(
                        f"Sayfa {page_no} okunamadı (metin katmanı yok / taranmış sayfa, OCR veya manuel inceleme gerekir)."
                    )
                else:
                    status = "unreadable"
                    reasons.append("empty_page")
                    warnings.append(
                        f"Sayfa {page_no} boş veya okunabilir metin içermiyor (manuel kontrol gerekir)."
                    )
            elif corrupted_count > 0 or significant_images:
                status = "partially_readable"
                source = "text"
                if corrupted_count > 0:
                    reasons.append("partial_corrupted_blocks")
                    warnings.append(
                        f"Sayfa {page_no} kısmen okundu ({corrupted_count} metin bloğu bozuk fontlu, OCR veya manuel kontrol gerekir)."
                    )
                if significant_images:
                    reasons.append("significant_image_content")
                    max_cov = max(img.area_ratio for img in significant_images)
                    warnings.append(
                        f"Sayfa {page_no} kısmen okundu (metne ek olarak sayfanın %{max_cov * 100:.0f}'ini kaplayan görsel/tarama alanı var, OCR veya manuel kontrol gerekir)."
                    )
            else:
                status = "readable"
                source = "text"

            ocr_text: str | None = None
            if ocr_fn is not None and status in {"unreadable", "partially_readable"}:
                png_bytes = page.get_pixmap(dpi=ocr_dpi).tobytes("png")
                extracted_ocr = _clean_text(ocr_fn(png_bytes, page_no) or "")
                if extracted_ocr:
                    ocr_text = extracted_ocr
                    source = "ocr" if not readable_blocks else "mixed"
                    warnings.append(
                        f"Sayfa {page_no} OCR ile okundu (manuel teyit önerilir)."
                    )

            if readable_blocks:
                all_paragraphs.extend(readable_blocks)

            if status in {"readable", "partially_readable"}:
                try:
                    found_tables = page.find_tables()
                    for tbl in found_tables.tables:
                        raw_rows = tbl.extract() or []
                        cleaned_rows = [
                            [_clean_text(cell or "") for cell in row]
                            for row in raw_rows
                            if any((cell or "").strip() for cell in row)
                        ]
                        if len(cleaned_rows) >= 2 and len(cleaned_rows[0]) >= 2:
                            table_idx += 1
                            all_tables.append(
                                TableBlock(
                                    index=table_idx,
                                    section_hint=f"Sayfa {page_no}",
                                    page=page_no,
                                    headers=cleaned_rows[0],
                                    rows=cleaned_rows[1:],
                                )
                            )
                except Exception:
                    pass

            page_res = PageReadResult(
                page=page_no,
                status=status,
                text=page_text,
                source=source,
                reasons=reasons,
                warnings=warnings,
                readable_block_count=len(readable_blocks),
                corrupted_block_count=corrupted_count,
                images=page_images,
                ocr_text=ocr_text,
            )
            pages.append(page_res)

            if status == "unreadable":
                unreadable_pages.append(
                    {
                        "page": page_no,
                        "reason": reasons[0] if reasons else "unreadable",
                        "reasons": reasons,
                        "warning": " ".join(warnings),
                    }
                )
            elif status == "partially_readable":
                partially_readable_pages.append(
                    {
                        "page": page_no,
                        "reasons": reasons,
                        "warning": " ".join(warnings),
                    }
                )
    finally:
        pdf_doc.close()

    coverage_complete = not unreadable_pages and not partially_readable_pages
    return ParsedDocument(
        path=str(path),
        file_type="pdf",
        sha256=_sha256_bytes(raw_bytes),
        paragraphs=all_paragraphs,
        tables=all_tables,
        pages=pages,
        images=all_images,
        unreadable_pages=unreadable_pages,
        partially_readable_pages=partially_readable_pages,
        coverage_complete=coverage_complete,
    )


def read_document(
    path: str | Path,
    *,
    min_image_area_ratio: float = 0.15,
    ocr_fn: OcrFn | None = None,
    ocr_dpi: int = 300,
) -> ParsedDocument:
    """Read a DOCX or PDF contract file into a structured ParsedDocument."""
    file_path = Path(path)
    if not file_path.exists():
        raise FileNotFoundError(f"File not found: {file_path}")

    raw_bytes = file_path.read_bytes()
    suffix = file_path.suffix.lower()
    if suffix == ".docx":
        return _read_docx(file_path, raw_bytes)
    if suffix == ".pdf":
        return _read_pdf(
            file_path,
            raw_bytes,
            min_image_area_ratio=min_image_area_ratio,
            ocr_fn=ocr_fn,
            ocr_dpi=ocr_dpi,
        )
    raise ValueError(f"Unsupported file format '{suffix}'. Supported: .docx, .pdf")


def _print_summary(doc: ParsedDocument, show_full: bool = False) -> None:
    print(f"Dosya            : {doc.path}")
    print(f"Tip              : {doc.file_type.upper()}")
    print(f"SHA-256          : {doc.sha256[:16]}...")
    print(f"Kapsam Tam mi?   : {'EVET' if doc.coverage_complete else 'HAYIR (eksik/okunamayan kisim var)'}")
    print(f"Paragraf/Blok    : {len(doc.paragraphs)}")
    print(f"Tablo Sayisi     : {len(doc.tables)}")
    if doc.file_type == "pdf":
        print(f"Sayfa Sayisi     : {len(doc.pages)}")

    if doc.pages:
        print("\n--- Sayfa Durumlari ---")
        for p in doc.pages:
            sig_imgs = sum(1 for img in p.images if img.significant)
            print(
                f"Sayfa {p.page}: {p.status} | kaynak={p.source} | "
                f"karakter={len(p.text)} | okunan_blok={p.readable_block_count} | "
                f"bozuk_blok={p.corrupted_block_count} | buyuk_gorsel={sig_imgs}"
            )
            for w in p.warnings:
                print(f"   UYARI: {w}")
            if p.ocr_text:
                print("   --- OCR Metni ---")
                for line in p.ocr_text.splitlines():
                    print(f"   {line}")

    if doc.tables:
        print("\n--- Tablolar ---")
        for t in doc.tables:
            print(f"Tablo #{t.index} ({t.section_hint or 'Baslik yok'}):")
            print(f"  Basliklar: {t.headers}")
            for row in t.rows:
                print(f"  Satir    : {row}")

    if show_full:
        print("\n--- Okunan Metin ---")
        for i, p in enumerate(doc.paragraphs, start=1):
            print(f"[{i}] {p}")


def main(argv: list[str] | None = None) -> None:
    parser = argparse.ArgumentParser(description="Read DOCX or PDF contract file.")
    parser.add_argument("path", help="Path to a .docx or .pdf file")
    parser.add_argument("--json", action="store_true", help="Print full JSON output")
    parser.add_argument("--full", action="store_true", help="Print all extracted paragraphs")
    parser.add_argument(
        "--ocr",
        action="store_true",
        help="Run local OCR on unreadable or partially readable PDF pages",
    )
    parser.add_argument(
        "--min-image-ratio",
        type=float,
        default=0.15,
        help="Minimum page area ratio to treat an image as significant (default: 0.15)",
    )
    args = parser.parse_args(argv)

    ocr_fn: OcrFn | None = None
    if args.ocr:
        if __package__:
            from .ocr import ocr_image_bytes
        else:
            from ocr import ocr_image_bytes
        ocr_fn = ocr_image_bytes

    doc = read_document(
        args.path,
        min_image_area_ratio=args.min_image_ratio,
        ocr_fn=ocr_fn,
    )
    if args.json:
        print(json.dumps(doc.to_dict(), ensure_ascii=False, indent=2))
    else:
        _print_summary(doc, show_full=args.full)


if __name__ == "__main__":
    main(sys.argv[1:])
