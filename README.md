# AI-Powered SCM Invoice Cruncher v3.2

Audit-ready logistics invoice extraction, reconciliation, and sync pipeline built with **Streamlit**, **Google Gemini**, **n8n**, **Google Sheets**, and **Power BI**.

## Key Features
- **PDF & JSON Guardrails:** Validates `%PDF` headers, file size limits, and recovers structured JSON safely.
- **Tax-Aware & FX Reconciliation:** Tracks `Currency`, `FX Rate to USD`, `Subtotal`, `Tax`, `Items Sum`, and `Total Amount (USD)`.
- **Scanned & Blurry PDF Handling:** Detects low-text/blurry scans, renders enhanced crops (`PyMuPDF` + `Pillow`), and defaults `Approved = False`.
- **Barcode Cross-Check:** Decodes 1D/QR barcodes (`pyzbar` + `libzbar0`) and flags `BARCODE_MISMATCH`.
- **Human-in-the-Loop Gate:** Inline review via `st.data_editor` with row-level `Sync Status`, `Synced At`, and `Sync Info`.
- **Idempotent n8n Sync & Excel Export:** Sends `batch_id`, `Idempotency-Key`, and `X-Webhook-Secret`; exports formula-injection-safe `.xlsx`.

## Quick Start (Local)
```bash
python -m venv .venv
source .venv/bin/activate  # Windows PowerShell: .venv\Scripts\Activate.ps1
pip install -r requirements.txt
cp .env.example .env
streamlit run app.py
