# -*- coding: utf-8 -*-
"""Leitor demonstrativo de Pré-DANFE: texto nativo + OCR por página.

Uso:
    py -3 LeitorNF.py "entrada.pdf" "saida.txt"

Requisitos:
    py -3 -m pip install --upgrade pymupdf
    Tesseract OCR para Windows com idioma Portuguese (por).
    English (eng) é opcional.
"""
from __future__ import annotations

import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

import fitz  # PyMuPDF

MIN_NATIVE_CHARS = 100
IMAGE_COVERAGE_FOR_OCR = 0.08
OCR_TIMEOUT_SECONDS = 180


def compact_alnum(text: str) -> str:
    return re.sub(r"[^\w]", "", text or "", flags=re.UNICODE)


def image_coverage(page: fitz.Page) -> float:
    page_area = max(float(page.rect.width * page.rect.height), 1.0)
    area = 0.0
    try:
        for item in page.get_image_info(xrefs=True):
            bbox = item.get("bbox")
            if bbox:
                rect = fitz.Rect(bbox) & page.rect
                if not rect.is_empty:
                    area += rect.get_area()
    except Exception:
        return 0.0
    return min(area / page_area, 1.0)


def get_tesseract() -> tuple[str, str]:
    exe = shutil.which("tesseract")
    if not exe:
        raise RuntimeError("Tesseract OCR não encontrado no PATH.")
    result = subprocess.run(
        [exe, "--list-langs"], capture_output=True, text=True,
        encoding="utf-8", errors="replace", timeout=30
    )
    langs = (result.stdout or "") + (result.stderr or "")
    if not re.search(r"(?m)^por\s*$", langs):
        raise RuntimeError("Idioma Portuguese (por) não instalado no Tesseract.")
    lang = "por+eng" if re.search(r"(?m)^eng\s*$", langs) else "por"
    return exe, lang


def run_ocr(page: fitz.Page, exe: str, lang: str) -> str:
    pix = page.get_pixmap(matrix=fitz.Matrix(3, 3), alpha=False)
    with tempfile.TemporaryDirectory(prefix="pre_danfe_") as folder:
        image_path = Path(folder) / "page.png"
        pix.save(str(image_path))
        result = subprocess.run(
            [exe, str(image_path), "stdout", "-l", lang, "--psm", "6"],
            capture_output=True, text=True, encoding="utf-8",
            errors="replace", timeout=OCR_TIMEOUT_SECONDS
        )
        if result.returncode:
            detail = (result.stderr or result.stdout or "Falha no OCR").strip()
            raise RuntimeError(detail[-1000:])
        return (result.stdout or "").replace("\x0c", "\n").strip()


def read_pdf(pdf: Path) -> tuple[str, list[str]]:
    if not pdf.is_file():
        raise FileNotFoundError(f"PDF não encontrado: {pdf}")
    pages: list[str] = []
    diagnostics: list[str] = []
    ocr_engine = None

    with fitz.open(pdf) as document:
        if document.page_count == 0:
            raise RuntimeError("O PDF não possui páginas.")
        for number, page in enumerate(document, start=1):
            native = (page.get_text("text", sort=True) or "").strip()
            coverage = image_coverage(page)
            selected, method = native, "texto nativo"

            if len(compact_alnum(native)) < MIN_NATIVE_CHARS or coverage >= IMAGE_COVERAGE_FOR_OCR:
                if ocr_engine is None:
                    ocr_engine = get_tesseract()
                exe, lang = ocr_engine
                ocr_text = run_ocr(page, exe, lang)
                # Em páginas digitalizadas/mistas, compara tamanho e preserva a leitura
                # mais informativa como texto bruto; a exatidão fiscal exige revisão.
                if len(compact_alnum(ocr_text)) > len(compact_alnum(native)):
                    selected, method = ocr_text, f"OCR ({lang})"
                elif native:
                    method = "texto nativo (OCR comparado)"
                else:
                    selected, method = ocr_text, f"OCR ({lang})"

            if not selected.strip():
                raise RuntimeError(f"Página {number}: não foi possível extrair texto.")
            pages.append(f"===== PÁGINA {number} | {method} =====\n{selected}")
            diagnostics.append(f"Página {number}: {method}; {len(selected)} caracteres; imagem {coverage:.0%}")

    return "\n\n".join(pages), diagnostics


def main() -> int:
    if len(sys.argv) != 3:
        print('Uso: py -3 LeitorNF.py "entrada.pdf" "saida.txt"', file=sys.stderr)
        return 2
    source, destination = Path(sys.argv[1]), Path(sys.argv[2])
    try:
        text, diagnostics = read_pdf(source)
        destination.parent.mkdir(parents=True, exist_ok=True)
        destination.write_text(text, encoding="utf-8")
        print("\n".join(diagnostics))
        return 0 if text.strip() else 3
    except Exception as error:
        try:
            destination.parent.mkdir(parents=True, exist_ok=True)
            destination.write_text("", encoding="utf-8")
        except Exception:
            pass
        print(f"ERRO LEITOR NF: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
