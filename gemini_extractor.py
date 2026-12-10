"""
Dual-Input Gemini Extraction (Flow A: PDF Upload, Flow B: Voice/Text Entry)
plus spoken/text correction parsing using google-genai structured Pydantic output.
"""

from __future__ import annotations

import json
import os
from typing import Optional

from google import genai
from google.genai import types
from pydantic import BaseModel, Field

from tally_engine import VoucherDraft, ValidationResult


EXTRACTION_MODEL = "gemini-3.5-flash-lite"
EXTRACTION_MODEL_CANDIDATES = [
    "gemini-3.5-flash-lite",
    "gemini-3.5-flash",
    "gemini-2.5-pro",
    "gemini-2.5-flash-lite",
]


def _generate_with_failsafe(client: genai.Client, contents: list, response_schema: type[BaseModel]):
    last_exc: Optional[Exception] = None
    for model_name in EXTRACTION_MODEL_CANDIDATES:
        try:
            return client.models.generate_content(
                model=model_name,
                contents=contents,
                config=types.GenerateContentConfig(
                    temperature=0.0,
                    response_mime_type="application/json",
                    response_schema=response_schema,
                ),
            )
        except Exception as exc:
            last_exc = exc
            msg = str(exc).lower()
            if any(tok in msg for tok in ("404", "not_found", "no longer available", "503", "unavailable", "429", "resource_exhausted")):
                continue
            raise
    raise RuntimeError(f"All Gemini models failed: {last_exc}")


class CorrectionPatch(BaseModel):
    approved: bool = Field(default=False, description="True ONLY if the user explicitly confirms/approves ('yes', 'approve', 'confirm', 'push')")
    voucher_type: Optional[str] = Field(default=None, description="Updated voucher_type ('Purchase' or 'Sales') if corrected")
    date: Optional[str] = Field(default=None, description="Updated date if corrected")
    invoice_no: Optional[str] = Field(default=None, description="Updated invoice_no if corrected")
    party_name: Optional[str] = Field(default=None, description="Updated party_name if corrected")
    item_name: Optional[str] = Field(default=None, description="Updated item_name if corrected")
    qty: Optional[float] = Field(default=None, description="Updated qty if corrected")
    unit: Optional[str] = Field(default=None, description="Updated unit if corrected")
    rate: Optional[float] = Field(default=None, description="Updated rate if corrected")
    amount: Optional[float] = Field(default=None, description="Updated amount if corrected")
    transcript: str = Field(default="", description="Transcript of what the user said or typed")


def get_genai_client(api_key: Optional[str] = None) -> genai.Client:
    key = api_key or os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if not key:
        raise ValueError("Missing GEMINI_API_KEY or GOOGLE_API_KEY.")
    return genai.Client(api_key=key)


def extract_voucher_from_pdf(
    pdf_bytes: bytes,
    *,
    api_key: Optional[str] = None,
    masters_hint: Optional[str] = None,
) -> VoucherDraft:
    """Flow A: Extract structured voucher fields and confidence_flags from an invoice PDF."""
    client = get_genai_client(api_key)
    prompt = (
        "Extract ALL stock purchase or sales line items from this invoice PDF into JSON.\n"
        "Rules:\n"
        "- voucher_type must be 'Purchase' or 'Sales'.\n"
        "- Put EVERY stock/security line item into `items` (`voucher_type`, `item_name`, `hsn_sac`, `qty`, `unit`, `rate`, `amount`).\n"
        "- If it is a single-item invoice, ALSO populate top-level `item_name`, `qty`, `unit`, `rate`, `amount` (or leave summary when multiple items).\n"
        "- Put taxes, GST, brokerage, STT, or extra levies into `charges` (0.0 if none) and bill total into `amount`.\n"
        "- If ANY field (rate, qty, amount, date, invoice_no, party_name, item_name) is missing, "
        "smudged, illegible, or marked '--'/'TBD'/'UNCLEAR', set that field to null and add its field name "
        "to confidence_flags. NEVER guess or calculate a missing rate or amount.\n"
        "- Extract the exact numbers printed on the bill."
    )
    if masters_hint:
        prompt += f"\nKnown masters for reference: {masters_hint}"

    response = _generate_with_failsafe(
        client,
        [
            types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"),
            prompt,
        ],
        VoucherDraft,
    )
    return VoucherDraft.model_validate_json(response.text)


def extract_voucher_from_voice_or_text(
    *,
    text: Optional[str] = None,
    audio_bytes: Optional[bytes] = None,
    audio_mime: str = "audio/wav",
    api_key: Optional[str] = None,
    masters_hint: Optional[str] = None,
) -> tuple[VoucherDraft, str]:
    """Flow B: Parse spoken audio or typed natural language into VoucherDraft."""
    client = get_genai_client(api_key)
    prompt = (
        "Parse this spoken or typed Tally stock transaction into structured JSON.\n"
        "Rules:\n"
        "- voucher_type must be 'Purchase' or 'Sales'.\n"
        "- If any key field (rate, qty, amount, invoice_no, party_name, item_name) is not mentioned, "
        "leave it null and add the field name to confidence_flags.\n"
        "- Do NOT invent missing prices or invoice numbers."
    )
    if masters_hint:
        prompt += f"\nKnown masters: {masters_hint}"

    contents: list = []
    if audio_bytes:
        contents.append(types.Part.from_bytes(data=audio_bytes, mime_type=audio_mime))
    if text:
        contents.append(f"User input: {text}")
    contents.append(prompt)

    response = _generate_with_failsafe(client, contents, VoucherDraft)
    draft = VoucherDraft.model_validate_json(response.text)
    transcript = text or f"[Voice audio parsed: {draft.voucher_type} {draft.qty} {draft.unit} {draft.item_name}]"
    return draft, transcript


def parse_correction_or_approval(
    current_voucher: VoucherDraft,
    validation: ValidationResult,
    *,
    text: Optional[str] = None,
    audio_bytes: Optional[bytes] = None,
    audio_mime: str = "audio/wav",
    api_key: Optional[str] = None,
) -> CorrectionPatch:
    """Interpret a spoken or typed correction/approval reply from the user."""
    client = get_genai_client(api_key)
    prompt = (
        "The user is reviewing a Tally voucher draft.\n"
        f"Current draft: {current_voucher.model_dump_json()}\n"
        f"Validation alerts: {json.dumps(validation.alerts)}\n"
        f"Missing fields: {json.dumps(validation.missing_fields)}\n\n"
        "Transcribe what the user spoke or typed verbatim into `transcript`.\n"
        "Extract any field corrections the user provided (set unchanged fields to null).\n"
        "Normalize any spoken or written date into YYYY-MM-DD format (for example '2nd of December 2026' -> '2026-12-02').\n"
        "If only one field is listed in Missing fields (for example ['rate']) and the user simply "
        "says a number or value (like '450' or 'four hundred fifty'), assign it to that missing field.\n"
        "Set approved=true ONLY if the user clearly says Yes, Approve, Confirm, Save, or Go ahead."
    )

    contents: list = []
    if audio_bytes:
        contents.append(types.Part.from_bytes(data=audio_bytes, mime_type=audio_mime))
    if text:
        contents.append(f"User reply: {text}")
    contents.append(prompt)

    response = _generate_with_failsafe(client, contents, CorrectionPatch)
    return CorrectionPatch.model_validate_json(response.text)
