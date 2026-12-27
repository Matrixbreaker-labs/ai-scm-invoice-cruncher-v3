import io
from dataclasses import dataclass, field
from typing import List, Optional

import fitz
import numpy as np
from PIL import Image, ImageEnhance, ImageFilter


@dataclass
class ReconciliationResult:
    subtotal_usd: float
    tax_usd: float
    items_sum_usd: float
    total_amount_usd: float
    reconciled_total_usd: Optional[float]
    is_blurry_scan: bool
    blur_score: float
    flags: List[str] = field(default_factory=list)
    audit_notes: List[str] = field(default_factory=list)

    @property
    def auto_approve_allowed(self) -> bool:
        return not self.flags


def measure_pdf_blur(pdf_bytes: bytes, dpi: int = 150) -> tuple[bool, float, int]:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page_count = len(doc)
    scores = []
    text_chars = 0

    for page in doc[:3]:
        text_chars += len((page.get_text("text") or "").strip())
        pix = page.get_pixmap(dpi=dpi)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples).convert("L")
        arr = np.asarray(img, dtype=np.float32)
        gx = np.diff(arr, axis=1, prepend=arr[:, :1])
        gy = np.diff(arr, axis=0, prepend=arr[:1, :])
        scores.append(float(np.var(gx + gy)))

    doc.close()
    avg_score = round(sum(scores) / len(scores), 2) if scores else 0.0
    is_scanned_no_text = text_chars < 25
    is_blurry = avg_score < 120.0
    return (is_scanned_no_text or is_blurry), avg_score, page_count


def render_enhanced_page_png(
    pdf_bytes: bytes,
    page_index: int = 0,
    dpi: int = 260,
    crop_box: Optional[tuple[float, float, float, float]] = None,
) -> bytes:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page = doc[min(page_index, len(doc) - 1)]
    rect = page.rect

    if crop_box:
        x0, y0, x1, y1 = crop_box
        clip = fitz.Rect(
            rect.x0 + x0 * rect.width,
            rect.y0 + y0 * rect.height,
            rect.x0 + x1 * rect.width,
            rect.y0 + y1 * rect.height,
        )
        pix = page.get_pixmap(dpi=dpi, clip=clip)
    else:
        pix = page.get_pixmap(dpi=dpi)

    doc.close()

    img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples).convert("L")
    img = ImageEnhance.Contrast(img).enhance(1.65)
    img = ImageEnhance.Sharpness(img).enhance(2.0)
    img = img.filter(ImageFilter.SHARPEN)

    buf = io.BytesIO()
    img.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def reconcile_invoice_math(
    line_items_amounts: List[float],
    subtotal_usd: float,
    tax_usd: float,
    total_amount_usd: float,
    fx_rate_to_usd: float,
    original_total: float,
    is_duplicate_batch: bool,
    blur_score: float,
    is_blurry_scan: bool,
    tolerance: float = 0.5,
) -> ReconciliationResult:
    items_sum = round(sum(max(0.0, float(x or 0.0)) for x in line_items_amounts), 2)
    tax = round(max(0.0, float(tax_usd or 0.0)), 2)
    subtotal = round(max(0.0, float(subtotal_usd or 0.0)), 2)
    total = round(max(0.0, float(total_amount_usd or 0.0)), 2)
    fx = float(fx_rate_to_usd) if (fx_rate_to_usd and fx_rate_to_usd > 0) else 1.0

    flags: List[str] = []
    notes: List[str] = []
    reconciled_total: Optional[float] = None

    if is_duplicate_batch:
        flags.append("DUPLICATE")
        notes.append("Duplicate vendor + invoice number within current batch.")

    if is_blurry_scan:
        flags.append("LOW_CONFIDENCE_SCAN")
        notes.append(f"Scanned/blurry PDF detected (sharpness={blur_score}). Manual check required.")

    if total == 0.0 and original_total > 0:
        reconciled_total = round(float(original_total) * fx, 2)
        flags.append("FX_RECONCILED_SUGGESTION")
        notes.append(f"Suggested USD total from original_total*fx: {reconciled_total:.2f}")

    expected_total = round(items_sum + tax, 2)
    active_total = total if total > 0 else (reconciled_total or 0.0)

    if items_sum > 0 and abs(expected_total - active_total) > tolerance:
        flags.append(f"MATH_MISMATCH(items+tax={expected_total:.2f})")
        notes.append(
            f"Math gap: items_sum({items_sum:.2f}) + tax({tax:.2f}) = {expected_total:.2f} vs total({active_total:.2f})."
        )

    return ReconciliationResult(
        subtotal_usd=subtotal,
        tax_usd=tax,
        items_sum_usd=items_sum,
        total_amount_usd=total,
        reconciled_total_usd=reconciled_total,
        is_blurry_scan=is_blurry_scan,
        blur_score=blur_score,
        flags=flags,
        audit_notes=notes,
    )