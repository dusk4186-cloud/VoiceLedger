"""
Google ADK orchestration agent (root_agent) with typed Python tools
and a hard session-state human approval gate (tool_context.state["approved"]).
Compatible with `adk web` from D:/Tally and programmatic InMemoryRunner calls.
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv
from google.adk.agents import Agent
from google.adk.tools import ToolContext

_PKG_DIR = Path(__file__).resolve().parent
if str(_PKG_DIR) not in sys.path:
    sys.path.insert(0, str(_PKG_DIR))
load_dotenv(_PKG_DIR / ".env")

from gemini_extractor import extract_voucher_from_pdf, extract_voucher_from_voice_or_text
from tally_engine import (
    DEFAULT_AUDIT_LOG_PATH,
    DEFAULT_MASTERS_PATH,
    VoucherDraft,
    load_masters,
    push_to_tally,
    validate_voucher,
)


def _masters_hint() -> str:
    m = load_masters(DEFAULT_MASTERS_PATH)
    parties = [p["name"] for p in m.get("party_ledgers", [])]
    items = [f"{i['name']} ({i.get('unit', 'Nos')})" for i in m.get("stock_items", [])]
    return f"Parties={parties}; StockItems={items}"


def extract_voucher(raw_input: str, input_kind: str, tool_context: ToolContext) -> dict:
    """
    Extract a structured Tally voucher draft from either a PDF file path ('pdf')
    or a spoken/typed transaction string ('voice' or 'text').
    Resets tool_context.state['approved'] to False.
    """
    tool_context.state["approved"] = False
    tool_context.state["fields_corrected"] = 0
    hint = _masters_hint()

    if input_kind.lower() == "pdf":
        pdf_path = Path(raw_input)
        if not pdf_path.exists():
            return {"ok": False, "error": f"PDF not found: {raw_input}"}
        draft = extract_voucher_from_pdf(pdf_path.read_bytes(), masters_hint=hint)
    else:
        draft, _ = extract_voucher_from_voice_or_text(text=raw_input, masters_hint=hint)

    tool_context.state["voucher"] = draft.model_dump()
    return {"ok": True, "voucher": tool_context.state["voucher"], "approved": False}


def validate_voucher_tool(tool_context: ToolContext) -> dict:
    """
    Run deterministic Python guardrails on the current voucher draft:
    - Normalizes date to 1st/2nd/31st for Educational Mode
    - Fuzzy-matches party, stock item, and unit against masters.json
    - Verifies qty * rate == amount in Python
    - Checks audit_log.xlsx for duplicate invoice numbers
    """
    raw = tool_context.state.get("voucher")
    if not raw:
        return {"valid": False, "alerts": ["No voucher loaded in session state."]}

    draft = VoucherDraft.model_validate(raw)
    res = validate_voucher(draft, masters_path=DEFAULT_MASTERS_PATH, audit_path=DEFAULT_AUDIT_LOG_PATH, edu_mode=True)
    tool_context.state["voucher"] = res.normalized_voucher.model_dump()
    tool_context.state["validation"] = res.to_dict()
    return res.to_dict()


def apply_voice_correction(
    field_updates_json: str,
    confirm_approve: bool,
    tool_context: ToolContext,
) -> dict:
    """
    Apply user corrections (JSON dict of VoucherDraft fields, e.g. '{"rate": 450}')
    and/or set explicit human approval (confirm_approve=True ONLY when user says Yes/Approve).
    Re-runs deterministic validation automatically.
    """
    raw = tool_context.state.get("voucher")
    if not raw:
        return {"ok": False, "error": "No voucher draft in session state."}

    draft = VoucherDraft.model_validate(raw)
    updates: dict = {}
    if field_updates_json and field_updates_json.strip() not in ("", "{}"):
        updates = json.loads(field_updates_json)

    corrected = int(tool_context.state.get("fields_corrected", 0))
    for key, val in updates.items():
        if hasattr(draft, key) and val is not None:
            old_val = getattr(draft, key)
            if old_val != val:
                setattr(draft, key, val)
                corrected += 1
            if key in draft.confidence_flags:
                draft.confidence_flags = [f for f in draft.confidence_flags if f != key]

    # Recompute amount if qty and rate were updated/present and amount wasn't explicitly fixed
    if "rate" in updates or "qty" in updates:
        if "amount" not in updates and draft.qty and draft.rate:
            draft.amount = round(float(draft.qty) * float(draft.rate), 2)

    tool_context.state["fields_corrected"] = corrected
    res = validate_voucher(draft, masters_path=DEFAULT_MASTERS_PATH, audit_path=DEFAULT_AUDIT_LOG_PATH, edu_mode=True)
    tool_context.state["voucher"] = res.normalized_voucher.model_dump()
    tool_context.state["validation"] = res.to_dict()

    if confirm_approve and res.valid:
        tool_context.state["approved"] = True
    elif confirm_approve and not res.valid:
        tool_context.state["approved"] = False

    return {
        "ok": True,
        "approved": tool_context.state.get("approved", False),
        "fields_corrected": corrected,
        "validation": res.to_dict(),
    }


def approve_and_push_tally(company: str, tool_context: ToolContext) -> dict:
    """
    Export TallyPrime XML, append to audit_log.xlsx, and POST to http://localhost:9000.
    BLOCKED unless tool_context.state['approved'] is explicitly True and validation passes.
    """
    if not tool_context.state.get("approved", False):
        return {
            "blocked": True,
            "error": "Approval gate locked: tool_context.state['approved'] is False. Ask the user to confirm with 'Yes' or 'Approve' first.",
        }

    raw = tool_context.state.get("voucher")
    if not raw:
        return {"blocked": True, "error": "No voucher draft in session state."}

    draft = VoucherDraft.model_validate(raw)
    res = validate_voucher(draft, masters_path=DEFAULT_MASTERS_PATH, audit_path=DEFAULT_AUDIT_LOG_PATH, edu_mode=True)
    if not res.valid:
        tool_context.state["approved"] = False
        return {"blocked": True, "error": "Validation failed; cannot push.", "alerts": res.alerts}

    corrected = int(tool_context.state.get("fields_corrected", 0))
    result = push_to_tally(
        res.normalized_voucher,
        company=company or "TEST2",
        edu_mode=True,
        fields_corrected=corrected,
    )
    tool_context.state["last_push"] = result
    return {"blocked": False, **result}


root_agent = Agent(
    name="voice_ledger_agent",
    model="gemini-3.5-flash-lite",
    description="Voice-driven agentic TallyPrime stock entry orchestrator with deterministic guardrails and human approval gate.",
    instruction=(
        "You are VoiceLedger, an accounting assistant for TallyPrime.\n"
        "Always follow this strict sequence:\n"
        "1. Call extract_voucher ONLY when given a new PDF path or a new spoken/text transaction.\n"
        "2. Immediately call validate_voucher_tool to check missing fields, Python math (qty*rate==amount), "
        "fuzzy master matches, and duplicate invoice checks.\n"
        "3. Read back a concise 1-2 sentence summary. If any field is flagged or mismatched, ask the user for it.\n"
        "4. When the user supplies a correction or says 'Yes'/'Approve', call apply_voice_correction.\n"
        "5. NEVER call approve_and_push_tally until the user explicitly confirms ('Yes' or 'Approve') "
        "and validation is valid. If the user says 'retry' or 'check again' on an already-approved draft, "
        "call validate_voucher_tool and approve_and_push_tally rather than re-extracting."
    ),
    tools=[extract_voucher, validate_voucher_tool, apply_voice_correction, approve_and_push_tally],
)
