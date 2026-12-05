"""
Generates 2 preloaded sample PDF bills in D:/Tally/voice_ledger/samples/
so reviewers/judges can test 1-click extraction & voice correction immediately:
  1) sample_clean_purchase.pdf  -> Clean Purchase invoice (Sharma Traders)
  2) sample_unclear_rate.pdf    -> Purchase invoice with smudged/missing unit rate (Metro Hardware)
"""

from __future__ import annotations

from pathlib import Path

try:
    import pymupdf as fitz
except ImportError:
    import fitz  # type: ignore[no-redef]


SAMPLES_DIR = Path(__file__).resolve().parent / "samples"


def _render_invoice_pdf(out_path: Path, lines: list[tuple[str, int, tuple[float, float, float]]], smudge_rect: tuple[float, float, float, float] | None = None) -> None:
    doc = fitz.open()
    page = doc.new_page(width=595, height=460)
    # Header bar
    page.draw_rect(fitz.Rect(36, 32, 559, 84), color=(0.06, 0.25, 0.45), fill=(0.06, 0.25, 0.45))
    page.insert_text((50, 64), "TAX INVOICE / STOCK BILL", fontsize=18, color=(1, 1, 1))

    y = 115
    for text, size, color in lines:
        page.insert_text((50, y), text, fontsize=size, color=color)
        y += size + 10

    if smudge_rect is not None:
        r = fitz.Rect(*smudge_rect)
        page.draw_rect(r, color=(0.75, 0.25, 0.15), fill=(0.95, 0.85, 0.80))
        page.insert_text((r.x0 + 6, r.y0 + 14), "[INK SMUDGE / UNCLEAR]", fontsize=10, color=(0.65, 0.1, 0.1))

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    doc.close()


def ensure_sample_pdfs(force: bool = False) -> tuple[Path, Path]:
    SAMPLES_DIR.mkdir(parents=True, exist_ok=True)
    clean_pdf = SAMPLES_DIR / "sample_clean_purchase.pdf"
    unclear_pdf = SAMPLES_DIR / "sample_unclear_rate.pdf"

    if force or not clean_pdf.exists() or clean_pdf.stat().st_size == 0:
        _render_invoice_pdf(
            clean_pdf,
            [
                ("Voucher Type: Purchase", 12, (0.1, 0.1, 0.1)),
                ("Supplier (Party): Sharma Traders", 12, (0.1, 0.1, 0.1)),
                ("Invoice No: ST-2026-101", 12, (0.1, 0.1, 0.1)),
                ("Date: 14-12-2026", 12, (0.1, 0.1, 0.1)),
                ("-----------------------------------------------------------------------", 11, (0.5, 0.5, 0.5)),
                ("Stock Item: Copper Wire 2mm", 12, (0.05, 0.05, 0.05)),
                ("Quantity: 10 Boxes", 12, (0.05, 0.05, 0.05)),
                ("Unit Rate: Rs. 1,250.00 / Box", 12, (0.05, 0.05, 0.05)),
                ("Total Amount: Rs. 12,500.00", 13, (0.06, 0.25, 0.45)),
                ("-----------------------------------------------------------------------", 11, (0.5, 0.5, 0.5)),
                ("Narration: Copper Wire 2mm batch procurement", 10, (0.3, 0.3, 0.3)),
            ],
        )

    if force or not unclear_pdf.exists() or unclear_pdf.stat().st_size == 0:
        _render_invoice_pdf(
            unclear_pdf,
            [
                ("Voucher Type: Purchase", 12, (0.1, 0.1, 0.1)),
                ("Supplier (Party): Metro Hardware", 12, (0.1, 0.1, 0.1)),
                ("Invoice No: MH-2026-204", 12, (0.1, 0.1, 0.1)),
                ("Date: 18-12-2026", 12, (0.1, 0.1, 0.1)),
                ("-----------------------------------------------------------------------", 11, (0.5, 0.5, 0.5)),
                ("Stock Item: Copper Wire", 12, (0.05, 0.05, 0.05)),
                ("Quantity: 20 Nos", 12, (0.05, 0.05, 0.05)),
                ("Unit Rate:", 12, (0.05, 0.05, 0.05)),
                ("Total Amount: Rs. 9,000.00", 13, (0.06, 0.25, 0.45)),
                ("-----------------------------------------------------------------------", 11, (0.5, 0.5, 0.5)),
                ("Narration: Electrical wire restock (verify unit rate before Tally export)", 10, (0.3, 0.3, 0.3)),
            ],
            smudge_rect=(125, 250, 290, 270),
        )

    return clean_pdf, unclear_pdf


if __name__ == "__main__":
    p1, p2 = ensure_sample_pdfs()
    print("Generated samples:", p1, p2)
