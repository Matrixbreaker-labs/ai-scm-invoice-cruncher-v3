import fitz
from PIL import Image

try:
    from pyzbar.pyzbar import decode as zbar_decode
    HAS_PYZBAR = True
except ImportError:
    HAS_PYZBAR = False


def extract_barcodes_from_pdf(pdf_bytes: bytes, dpi: int = 250, max_pages: int = 2) -> list[dict]:
    if not HAS_PYZBAR:
        return []

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    findings = []
    seen = set()

    for page_idx in range(min(len(doc), max_pages)):
        page = doc[page_idx]
        pix = page.get_pixmap(dpi=dpi)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples).convert("L")

        for angle in (0, 90, 180, 270):
            rotated = img if angle == 0 else img.rotate(angle, expand=True)
            for sym in zbar_decode(rotated):
                val = sym.data.decode("utf-8", errors="ignore").strip()
                kind = sym.type
                key = (kind, val)
                if val and key not in seen:
                    seen.add(key)
                    findings.append({
                        "page": page_idx + 1,
                        "type": kind,
                        "value": val,
                        "angle": angle,
                    })
    doc.close()
    return findings