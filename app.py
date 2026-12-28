import io
import json
import os
import re
import uuid
from datetime import datetime, timezone
from typing import Any, List, Optional

import pandas as pd
import requests
import streamlit as st
from google import genai
from google.genai import types
from openpyxl import Workbook
from pydantic import BaseModel, Field, field_validator

st.set_page_config(page_title="SCM Invoice Cruncher v3.2", layout="wide")


def _clean_number(value: Any, default: float) -> float:
    if value is None or value == "":
        return default
    if isinstance(value, (int, float)):
        val = float(value)
        return default if pd.isna(val) else val
    cleaned = re.sub(r"[^0-9.\-]", "", str(value))
    if not cleaned or cleaned in {".", "-", "-."}:
        return default
    try:
        return float(cleaned)
    except ValueError:
        return default


class LineItem(BaseModel):
    description: str = Field(default="Line Item")
    amount_usd: float = Field(default=0.0)

    @field_validator("description", mode="before")
    @classmethod
    def _coerce_desc(cls, v: Any) -> str:
        return "Line Item" if v is None or str(v).strip() == "" else str(v).strip()

    @field_validator("amount_usd", mode="before")
    @classmethod
    def _coerce_item_amount(cls, v: Any) -> float:
        return _clean_number(v, 0.0)


class InvoiceExtraction(BaseModel):
    invoice_number: str = Field(default="UNKNOWN")
    vendor_name: str = Field(default="UNKNOWN")
    invoice_date: str = Field(default="")
    container_number: Optional[str] = None
    port_of_discharge: Optional[str] = None
    currency: str = Field(default="USD")
    fx_rate_to_usd: float = Field(default=1.0)
    original_total: float = Field(default=0.0)
    subtotal_usd: float = Field(default=0.0)
    tax_usd: float = Field(default=0.0)
    total_amount_usd: float = Field(default=0.0)
    line_items: List[LineItem] = Field(default_factory=list)

    @field_validator("invoice_number", "vendor_name", mode="before")
    @classmethod
    def _coerce_required_str(cls, v: Any) -> str:
        return "UNKNOWN" if v is None or str(v).strip() == "" else str(v).strip()

    @field_validator("invoice_date", mode="before")
    @classmethod
    def _coerce_date(cls, v: Any) -> str:
        return "" if v is None else str(v).strip()

    @field_validator("currency", mode="before")
    @classmethod
    def _coerce_currency(cls, v: Any) -> str:
        return "USD" if v is None or str(v).strip() == "" else str(v).strip().upper()

    @field_validator("fx_rate_to_usd", mode="before")
    @classmethod
    def _coerce_fx(cls, v: Any) -> float:
        val = _clean_number(v, 1.0)
        return 1.0 if val <= 0 else val

    @field_validator("original_total", "subtotal_usd", "tax_usd", "total_amount_usd", mode="before")
    @classmethod
    def _coerce_money(cls, v: Any) -> float:
        return _clean_number(v, 0.0)

    @field_validator("line_items", mode="before")
    @classmethod
    def _coerce_items(cls, v: Any) -> List[Any]:
        return [] if not isinstance(v, list) else v


def safe_excel_cell(value: Any) -> Any:
    if isinstance(value, str) and value.startswith(("=", "+", "-", "@", "\t", "\r")):
        return "'" + value
    return value


def extract_json_block(text: str) -> dict:
    cleaned = re.sub(r"```(?:json)?|```", "", text or "", flags=re.IGNORECASE).strip()
    match = re.search(r"\{.*\}", cleaned, flags=re.DOTALL)
    raw_json = match.group(0) if match else cleaned
    return json.loads(raw_json) if raw_json else {}


def build_xlsx_bytes(summary_df: pd.DataFrame, items_df: pd.DataFrame) -> bytes:
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "invoices_summary"

    ws_sum.append(list(summary_df.columns))
    for row in summary_df.itertuples(index=False):
        ws_sum.append([safe_excel_cell(v) for v in row])

    ws_items = wb.create_sheet("invoice_line_items")
    ws_items.append(list(items_df.columns))
    for row in items_df.itertuples(index=False):
        ws_items.append([safe_excel_cell(v) for v in row])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def get_secret_or_env(key: str, default: str = "") -> str:
    env_val = os.getenv(key)
    if env_val:
        return env_val.strip()
    try:
        secret_val = st.secrets.get(key, default)
        return str(secret_val).strip() if secret_val is not None else default
    except Exception:
        return default


def extract_invoice_with_gemini(api_key: str, pdf_bytes: bytes, filename: str) -> InvoiceExtraction:
    model_name = get_secret_or_env("GEMINI_MODEL", "gemini-3.5-flash-lite")
    client = genai.Client(api_key=api_key)
    prompt = (
        "Extract logistics invoice fields as strictly valid JSON with keys: "
        "invoice_number, vendor_name, invoice_date, container_number, port_of_discharge, "
        "currency, fx_rate_to_usd, original_total, subtotal_usd, tax_usd, total_amount_usd, "
        "line_items (array of {description, amount_usd}). "
        "Never use null for numeric fields; use 0.0 if missing, and 1.0 for fx_rate_to_usd if missing. "
        f"Filename context: {filename}"
    )
    response = client.models.generate_content(
        model=model_name,
        contents=[
            types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"),
            prompt,
        ],
    )
    data = extract_json_block(response.text or "{}")
    return InvoiceExtraction.model_validate(data)


st.title("AI-Powered SCM Invoice Cruncher v3.2")
st.caption("PDF Extraction → Audit Review → Excel Export → n8n Guarded Sync")

api_key = get_secret_or_env("GEMINI_API_KEY", "")
webhook_url = get_secret_or_env("N8N_WEBHOOK_URL", "")
webhook_secret = get_secret_or_env("N8N_WEBHOOK_SECRET", "")

uploaded_files = st.file_uploader(
    "Upload logistics invoice PDFs",
    type=["pdf"],
    accept_multiple_files=True,
)

if "batch_id" not in st.session_state:
    st.session_state.batch_id = f"BATCH-{datetime.now(timezone.utc).strftime('%Y%m%d%H%M%S')}"
if "summary_df" not in st.session_state:
    st.session_state.summary_df = pd.DataFrame()
if "items_df" not in st.session_state:
    st.session_state.items_df = pd.DataFrame()
if "raw_items_map" not in st.session_state:
    st.session_state.raw_items_map = {}

if st.button("Process PDFs", type="primary", disabled=not uploaded_files):
    if not api_key:
        st.error("GEMINI_API_KEY is missing. Set it in .env or Streamlit secrets.")
        st.stop()

    batch_id = f"BATCH-{uuid.uuid4().hex[:8].upper()}"
    st.session_state.batch_id = batch_id
    summary_rows = []
    item_rows = []
    items_map = {}
    seen_keys = set()

    for f in uploaded_files:
        raw_bytes = f.getvalue()
        if not raw_bytes.startswith(b"%PDF"):
            st.warning(f"Skipped {f.name}: invalid PDF header.")
            continue

        try:
            inv = extract_invoice_with_gemini(api_key, raw_bytes, f.name)
            items_sum = round(sum(max(0.0, float(x.amount_usd or 0.0)) for x in inv.line_items), 2)
            expected_total = round(items_sum + float(inv.tax_usd or 0.0), 2)

            flags = []
            if items_sum > 0 and abs(expected_total - float(inv.total_amount_usd or 0.0)) > 0.5:
                flags.append(f"MATH_MISMATCH({expected_total:.2f})")

            idem_key = f"{inv.vendor_name.strip().upper()}::{inv.invoice_number.strip().upper()}"
            if idem_key in seen_keys:
                flags.append("DUPLICATE")
            seen_keys.add(idem_key)

            row = {
                "Approved": False if flags else True,
                "Idempotency Key": idem_key,
                "Batch ID": batch_id,
                "File Name": f.name,
                "Invoice Number": inv.invoice_number,
                "Vendor Name": inv.vendor_name,
                "Invoice Date": inv.invoice_date,
                "Container ID": inv.container_number or "N/A",
                "Port of Discharge": inv.port_of_discharge or "N/A",
                "Currency": inv.currency,
                "FX Rate to USD": float(inv.fx_rate_to_usd or 1.0),
                "Original Total": float(inv.original_total or 0.0),
                "Subtotal (USD)": float(inv.subtotal_usd or 0.0),
                "Tax (USD)": float(inv.tax_usd or 0.0),
                "Items Sum (USD)": items_sum,
                "Total Amount (USD)": float(inv.total_amount_usd or 0.0),
                "Flags": ", ".join(flags) if flags else "OK",
                "Sync Status": "Pending",
                "Synced At": "",
                "Sync Info": "",
            }
            summary_rows.append(row)

            serialized_items = [x.model_dump() for x in inv.line_items]
            items_map[idem_key] = serialized_items
            for idx, it in enumerate(serialized_items, start=1):
                item_rows.append(
                    {
                        "Idempotency Key": idem_key,
                        "Batch ID": batch_id,
                        "Line No": idx,
                        "Description": it["description"],
                        "Amount (USD)": float(it["amount_usd"]),
                    }
                )
        except Exception as exc:
            st.error(f"Failed {f.name}: {exc}")

    st.session_state.summary_df = pd.DataFrame(summary_rows)
    st.session_state.items_df = pd.DataFrame(item_rows)
    st.session_state.raw_items_map = items_map

summary_df = st.session_state.summary_df
items_df = st.session_state.items_df

if not summary_df.empty:
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Invoices", len(summary_df))
    c2.metric("Flagged", int((summary_df["Flags"] != "OK").sum()))
    c3.metric("Approved", int(summary_df["Approved"].sum()))
    c4.metric("Total (USD)", f"{summary_df['Total Amount (USD)'].sum():,.2f}")

    edited_df = st.data_editor(
        summary_df,
        width="stretch",
        num_rows="fixed",
        disabled=["Idempotency Key", "Batch ID", "File Name", "Items Sum (USD)", "Synced At"],
    )
    st.session_state.summary_df = edited_df

    col_dl, col_sync = st.columns(2)
    with col_dl:
        xlsx_bytes = build_xlsx_bytes(
            edited_df,
            items_df if not items_df.empty else pd.DataFrame(columns=["Idempotency Key"]),
        )
        st.download_button(
            "Download .xlsx Report",
            data=xlsx_bytes,
            file_name=f"{st.session_state.batch_id}_invoices.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    with col_sync:
        if st.button("Sync Approved to n8n"):
            if not webhook_url:
                st.error("N8N_WEBHOOK_URL is not configured.")
            else:
                updated = edited_df.copy()
                for idx, r in updated.iterrows():
                    if not bool(r["Approved"]):
                        continue
                    idem_key = r["Idempotency Key"]
                    payload = {
                        "version": "3.2",
                        "batch_id": r["Batch ID"],
                        "idempotency_key": idem_key,
                        "invoice": r.to_dict(),
                        "line_items": st.session_state.raw_items_map.get(idem_key, []),
                    }
                    headers = {
                        "Content-Type": "application/json",
                        "Idempotency-Key": idem_key,
                    }
                    if webhook_secret:
                        headers["X-Webhook-Secret"] = webhook_secret
                    try:
                        resp = requests.post(webhook_url, json=payload, headers=headers, timeout=30)
                        if resp.ok:
                            updated.at[idx, "Sync Status"] = "Synced"
                            updated.at[idx, "Synced At"] = datetime.now(timezone.utc).isoformat()
                            updated.at[idx, "Sync Info"] = f"HTTP {resp.status_code}"
                        else:
                            updated.at[idx, "Sync Status"] = "Failed"
                            updated.at[idx, "Sync Info"] = f"HTTP {resp.status_code}: {resp.text[:120]}"
                    except Exception as exc:
                        updated.at[idx, "Sync Status"] = "Failed"
                        updated.at[idx, "Sync Info"] = str(exc)[:120]

                st.session_state.summary_df = updated
                st.rerun()
