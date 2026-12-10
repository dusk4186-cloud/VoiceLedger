"""
VoiceLedger — Voice-Driven Agentic TallyPrime Stock Entry App
Built with Gemini (google-genai + Live API), Google ADK guardrails,
and automatic Cloud Preview fallback when TallyPrime localhost:9000 is unreachable.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import sys
import time
from pathlib import Path

import pandas as pd
import streamlit as st
from dotenv import load_dotenv

APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

load_dotenv(APP_DIR / ".env")

from gemini_extractor import (  # noqa: E402
    extract_voucher_from_pdf,
    extract_voucher_from_voice_or_text,
    parse_correction_or_approval,
)
from gemini_live import generate_live_voice_readback  # noqa: E402
from sample_bills import ensure_sample_pdfs  # noqa: E402
from sync_masters import merge_into_masters_json  # noqa: E402
from tally_engine import (  # noqa: E402
    DEFAULT_AUDIT_LOG_PATH,
    DEFAULT_MASTERS_PATH,
    DEFAULT_TALLY_URL,
    DEFAULT_VOUCHER_XML_PATH,
    VoucherDraft,
    build_masters_xml,
    check_tally_connectivity,
    load_masters,
    push_to_tally,
    validate_voucher,
)


st.set_page_config(
    page_title="VoiceLedger — TallyPrime Voice Agent",
    page_icon=":material/receipt_long:",
    layout="wide",
)


def _resolve_api_key(sidebar_key: str) -> str:
    if sidebar_key.strip():
        return sidebar_key.strip()
    try:
        secret_key = st.secrets.get("GEMINI_API_KEY", "") or st.secrets.get("GOOGLE_API_KEY", "")
        if secret_key:
            return str(secret_key).strip()
    except Exception:
        pass
    return os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY") or ""


def _masters_hint() -> str:
    m = load_masters(DEFAULT_MASTERS_PATH)
    parties = [p["name"] for p in m.get("party_ledgers", [])]
    items = [f"{i['name']} ({i.get('unit', 'Nos')})" for i in m.get("stock_items", [])]
    return f"Parties={parties}; StockItems={items}"


def _init_state() -> None:
    defaults = {
        "draft": None,
        "validation": None,
        "approved": False,
        "fields_corrected": 0,
        "start_ts": None,
        "elapsed_sec": 0.0,
        "trace_log": [],
        "live_voice": None,
        "last_transcript": None,
        "push_result": None,
        "source_label": "",
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v


def _log_trace(tool_name: str, detail: str, status: str = "done") -> None:
    st.session_state.trace_log.append(
        {
            "time": dt.datetime.now().strftime("%H:%M:%S"),
            "tool": tool_name,
            "detail": detail,
            "status": status,
        }
    )


def _begin_new_entry(draft: VoucherDraft, source_label: str, api_key: str, edu_mode: bool) -> None:
    st.session_state.start_ts = time.perf_counter()
    st.session_state.elapsed_sec = 0.0
    st.session_state.approved = False
    st.session_state.fields_corrected = 0
    st.session_state.push_result = None
    st.session_state.live_voice = None
    st.session_state.last_transcript = None
    st.session_state.trace_log = []
    st.session_state.source_label = source_label

    _log_trace("extract_voucher", f"Extracted from {source_label} ({draft.voucher_type})")
    val = validate_voucher(
        draft,
        masters_path=DEFAULT_MASTERS_PATH,
        audit_path=DEFAULT_AUDIT_LOG_PATH,
        edu_mode=edu_mode,
    )
    st.session_state.draft = val.normalized_voucher
    st.session_state.validation = val
    _log_trace(
        "validate_voucher_tool",
        f"Valid={val.valid}; Date={val.normalized_date}; Alerts={len(val.alerts)}",
        status="ok" if val.valid else "warn",
    )
    st.session_state.live_voice = generate_live_voice_readback(
        val.normalized_voucher, val, api_key=api_key
    )
    _log_trace(
        "gemini_live_readback",
        f"Model={st.session_state.live_voice.model_used}; Audio={'Yes' if st.session_state.live_voice.wav_bytes else 'Text'}",
    )


def _apply_updates(updates: dict, approve_requested: bool, api_key: str, edu_mode: bool) -> None:
    draft: VoucherDraft = st.session_state.draft
    if draft is None:
        return

    corrected = st.session_state.fields_corrected
    changed_fields: list[str] = []
    for field_name, new_val in updates.items():
        if new_val is not None and hasattr(draft, field_name):
            old_val = getattr(draft, field_name)
            if old_val != new_val:
                setattr(draft, field_name, new_val)
                corrected += 1
                changed_fields.append(f"{field_name}={new_val}")
            if field_name in draft.confidence_flags:
                draft.confidence_flags = [f for f in draft.confidence_flags if f != field_name]

    if ("rate" in updates or "qty" in updates) and "amount" not in updates:
        if draft.qty and draft.rate:
            draft.amount = round(float(draft.qty) * float(draft.rate), 2)

    st.session_state.fields_corrected = corrected
    val = validate_voucher(
        draft,
        masters_path=DEFAULT_MASTERS_PATH,
        audit_path=DEFAULT_AUDIT_LOG_PATH,
        edu_mode=edu_mode,
    )
    st.session_state.draft = val.normalized_voucher
    st.session_state.validation = val

    if approve_requested and val.valid:
        st.session_state.approved = True
        _log_trace(
            "apply_voice_correction",
            f"Changes={changed_fields or ['none']}; Gate UNLOCKED (approved=True)",
        )
    else:
        st.session_state.approved = False
        _log_trace(
            "apply_voice_correction",
            f"Changes={changed_fields or ['none']}; Valid={val.valid}; Gate LOCKED",
            status="ok" if val.valid else "warn",
        )

    st.session_state.live_voice = generate_live_voice_readback(
        val.normalized_voucher, val, api_key=api_key
    )


def _execute_tally_push(company: str, tally_url: str, edu_mode: bool) -> None:
    if not st.session_state.approved:
        _log_trace("approve_and_push_tally", "BLOCKED: approved=False", status="warn")
        return
    if st.session_state.start_ts:
        st.session_state.elapsed_sec = time.perf_counter() - st.session_state.start_ts

    res = push_to_tally(
        st.session_state.draft,
        company=company,
        tally_url=tally_url,
        edu_mode=edu_mode,
        duration_sec=st.session_state.elapsed_sec,
        fields_corrected=st.session_state.fields_corrected,
        xml_out_path=DEFAULT_VOUCHER_XML_PATH,
        audit_path=DEFAULT_AUDIT_LOG_PATH,
        masters_path=DEFAULT_MASTERS_PATH,
    )
    st.session_state.push_result = res
    _log_trace("approve_and_push_tally", f"{res['status']} (REMOTEID={res['remote_id'][:12]}...)")


_init_state()
clean_sample_path, unclear_sample_path = ensure_sample_pdfs()

# Sidebar Configuration
with st.sidebar:
    st.subheader(":material/settings: Configuration")
    sidebar_api_key = st.text_input(
        "Gemini API key",
        type="password",
        placeholder="Uses GEMINI_API_KEY / Secrets if blank",
        help="Required for live Gemini PDF, voice extraction, and Gemini Live audio read-back.",
    )
    api_key = _resolve_api_key(sidebar_api_key)

    tally_url = st.text_input("TallyPrime endpoint", value=os.getenv("TALLY_URL", DEFAULT_TALLY_URL))
    company_name = st.text_input("Tally company name", value=os.getenv("TALLY_COMPANY", "TEST2"))
    edu_mode = st.toggle("Educational Mode date normalization (1st / 2nd / 31st)", value=True)

    if st.button(":material/refresh: Recheck TallyPrime connection", width="stretch"):
        st.rerun()

    conn_status = check_tally_connectivity(tally_url)
    if conn_status.mode == "live":
        st.success(f"Connected: {conn_status.message}", icon=":material/check_circle:")
    elif conn_status.mode == "edu_local":
        st.info(conn_status.message, icon=":material/info:")
    else:
        st.warning(
            "Cloud Preview Mode: localhost:9000 unreachable. Live Gemini extraction, "
            "Excel audit log, and TallyPrime XML output remain fully active.",
            icon=":material/cloud:",
        )

    with st.expander("TallyPrime setup & masters sync"):
        st.caption("Sync from your own TallyPrime All Masters XML (`Alt+E -> Masters`), or download sample masters:")
        sync_xml = st.file_uploader("Sync from Tally All Masters XML", type=["xml"], key="sync_masters_xml")
        if sync_xml is not None and st.button(":material/sync: Sync masters into VoiceLedger", width="stretch"):
            summary = merge_into_masters_json(sync_xml.read(), masters_path=DEFAULT_MASTERS_PATH)
            st.success(
                f"Synced {summary['party_ledgers']} parties, {summary['stock_items']} items, {summary['units']} units.",
                icon=":material/check_circle:",
            )
        masters_xml_text = build_masters_xml(company_name, DEFAULT_MASTERS_PATH)
        st.download_button(
            "Download masters.xml",
            data=masters_xml_text.encode("utf-8"),
            file_name="masters.xml",
            mime="application/xml",
            width="stretch",
        )


# Header & Metrics Bar
st.title(":material/record_voice_over: VoiceLedger — TallyPrime Voice Agent")
st.caption("Dual-input Gemini extraction · Deterministic Python guardrails · ADK human approval gate")

current_elapsed = (
    st.session_state.elapsed_sec
    if st.session_state.push_result
    else ((time.perf_counter() - st.session_state.start_ts) if st.session_state.start_ts else 0.0)
)
manual_baseline_sec = 450.0  # 7.5 min midpoint of 5-15 min manual baseline
time_saved_pct = max(0.0, (1.0 - (current_elapsed / manual_baseline_sec)) * 100.0) if current_elapsed > 0 else 0.0

m1, m2, m3, m4 = st.columns(4)
m1.metric(
    "Entry stopwatch",
    f"{current_elapsed:.1f}s",
    delta=f"{time_saved_pct:.0f}% faster vs 5-15m manual" if current_elapsed > 0 else "Starts on capture",
)
m2.metric("Fields corrected", st.session_state.fields_corrected)
m3.metric(
    "Approval gate",
    "APPROVED" if st.session_state.approved else "LOCKED",
)
m4.metric(
    "Tally mode",
    {"live": "Live HTTP 9000", "edu_local": "Local XML (Edu 403)", "cloud_preview": "Cloud Preview"}[conn_status.mode],
)

st.divider()

# Step 1: Dual-Input Capture
left_col, right_col = st.columns([1.15, 1.0], gap="large")

with left_col:
    with st.container(border=True):
        st.subheader("1. Capture voucher (PDF or voice/text)")

        st.caption("Quick 1-click sample bills for instant evaluation:")
        s_col1, s_col2 = st.columns(2)
        load_clean = s_col1.button(
            ":material/description: Sample 1: Clean Purchase",
            width="stretch",
        )
        load_unclear = s_col2.button(
            ":material/warning: Sample 2: Missing Rate",
            width="stretch",
        )

        tab_pdf, tab_voice = st.tabs(["Flow A: Upload Invoice PDF", "Flow B: Direct Voice / Text Entry"])

        with tab_pdf:
            uploaded_pdf = st.file_uploader("Upload purchase or sales invoice PDF", type=["pdf"])
            if uploaded_pdf is not None and st.button(":material/auto_awesome: Extract from uploaded PDF", type="primary", width="stretch"):
                if not api_key:
                    st.error("Add GEMINI_API_KEY in the sidebar or environment to run Gemini extraction.")
                else:
                    with st.spinner("Extracting structured fields with Gemini..."):
                        extracted = extract_voucher_from_pdf(
                            uploaded_pdf.read(), api_key=api_key, masters_hint=_masters_hint()
                        )
                    _begin_new_entry(extracted, f"PDF: {uploaded_pdf.name}", api_key, edu_mode)
                    st.rerun()

        with tab_voice:
            mic_audio = st.audio_input("Speak a stock entry (16 kHz WAV)", key="capture_mic")
            typed_entry = st.text_input(
                "Or type a transaction (mic fallback)",
                placeholder="Record a sale to Metro Hardware for 20 units of Copper Wire at 450",
            )
            if st.button(":material/mic: Parse voice / text entry", type="primary", width="stretch"):
                if not api_key:
                    st.error("Add GEMINI_API_KEY in the sidebar or environment to parse voice/text.")
                elif mic_audio is None and not typed_entry.strip():
                    st.warning("Record audio or type a transaction first.")
                else:
                    with st.spinner("Parsing transaction with Gemini..."):
                        audio_bytes = mic_audio.read() if mic_audio is not None else None
                        extracted, transcript = extract_voucher_from_voice_or_text(
                            text=typed_entry.strip() or None,
                            audio_bytes=audio_bytes,
                            api_key=api_key,
                            masters_hint=_masters_hint(),
                        )
                    _begin_new_entry(extracted, f"Voice/Text: {transcript[:48]}", api_key, edu_mode)
                    st.rerun()

        if load_clean:
            if not api_key:
                st.error("Add GEMINI_API_KEY in the sidebar or environment to run live Gemini extraction on Sample 1.")
            else:
                with st.spinner("Extracting Sample 1 (Clean Purchase) with Gemini..."):
                    extracted = extract_voucher_from_pdf(
                        clean_sample_path.read_bytes(), api_key=api_key, masters_hint=_masters_hint()
                    )
                _begin_new_entry(extracted, "Sample 1: Clean Purchase PDF", api_key, edu_mode)
                st.rerun()

        if load_unclear:
            if not api_key:
                st.error("Add GEMINI_API_KEY in the sidebar or environment to run live Gemini extraction on Sample 2.")
            else:
                with st.spinner("Extracting Sample 2 (Missing Rate) with Gemini..."):
                    extracted = extract_voucher_from_pdf(
                        unclear_sample_path.read_bytes(), api_key=api_key, masters_hint=_masters_hint()
                    )
                _begin_new_entry(extracted, "Sample 2: Missing Rate PDF", api_key, edu_mode)
                st.rerun()

    # Step 2: Validation & Review
    if st.session_state.draft is not None and st.session_state.validation is not None:
        draft: VoucherDraft = st.session_state.draft
        val = st.session_state.validation

        with st.container(border=True):
            st.subheader("2. Deterministic Python guardrails & draft")
            st.caption(f"Source: {st.session_state.source_label} · Normalized Edu Date: `{val.normalized_date}`")

            if val.alerts:
                for alert in val.alerts:
                    st.error(alert, icon=":material/error:")
            else:
                st.success("All guardrails passed (fields complete, qty x rate == amount, no duplicate invoice).", icon=":material/verified:")

            if val.fuzzy_notes:
                st.info("Masters resolution: " + " | ".join(val.fuzzy_notes), icon=":material/link:")

            c1, c2 = st.columns(2)
            c1.text_input("Voucher type", value=draft.voucher_type, disabled=True)
            c2.text_input("Invoice no.", value=draft.invoice_no or "MISSING", disabled=True)
            c1.text_input("Party ledger", value=draft.party_name or "MISSING", disabled=True)
            c2.text_input("Stock item", value=draft.item_name or "MISSING", disabled=True)
            draft_items = getattr(draft, "items", []) or []
            c1.text_input("Quantity & unit", value=f"{draft.qty if draft.qty is not None else 'MISSING'} {draft.unit}", disabled=True)
            c2.text_input(
                "Unit rate",
                value=f"{draft.rate:.2f}" if draft.rate is not None else ("MULTI-LINE" if draft_items else "NEEDS VOICE CHECK"),
                disabled=True,
            )
            st.text_input("Total amount (Rs.)", value=f"{draft.amount:,.2f}" if draft.amount is not None else "MISSING", disabled=True)
            if draft_items:
                st.caption(f"Extracted line items ({len(draft_items)}):")
                st.dataframe(
                    pd.DataFrame(
                        [
                            {
                                "Type": li.voucher_type,
                                "Item": li.item_name,
                                "HSN/SAC": li.hsn_sac or "-",
                                "Qty": li.qty,
                                "Unit": li.unit,
                                "Rate": li.rate,
                                "Amount": li.amount,
                            }
                            for li in draft_items
                        ]
                    ),
                    width="stretch",
                    hide_index=True,
                )

# Right Column: Gemini Live Voice Loop, Approval Gate & ADK Waterfall
with right_col:
    with st.container(border=True):
        st.subheader("3. Gemini Live voice review & approval gate")

        if st.session_state.draft is None:
            st.info("Capture a PDF or voice entry on the left to start Gemini Live verification.")
        else:
            lv = st.session_state.live_voice
            if lv is not None:
                with st.chat_message("assistant"):
                    st.write(lv.summary_text)
                    if lv.wav_bytes:
                        st.audio(lv.wav_bytes, format="audio/wav", autoplay=True)
                        st.caption(f"Spoken via Gemini Live API (`{lv.model_used}`)")
                    else:
                        spoken_json = json.dumps(lv.summary_text)
                        st.html(
                            f"""
                            <script>
                            (function() {{
                              if ('speechSynthesis' in window) {{
                                window.speechSynthesis.cancel();
                                var u = new SpeechSynthesisUtterance({spoken_json});
                                u.rate = 1.02;
                                window.speechSynthesis.speak(u);
                              }}
                            }})();
                            </script>
                            """,
                            unsafe_allow_javascript=True,
                        )
                        st.caption("Spoken via browser Web Speech fallback (WebSocket Live unavailable on current key).")

            if st.session_state.last_transcript:
                with st.chat_message("user"):
                    st.write(f"Heard: {st.session_state.last_transcript}")

            reply_mic = st.audio_input("Speak correction or say 'Yes' / 'Approve'", key="reply_mic")
            reply_text = st.text_input(
                "Or type correction / approval (mic fallback)",
                placeholder="e.g. 'The rate is 450' or 'Approve'",
            )

            b_col1, b_col2 = st.columns(2)
            if b_col1.button(":material/send: Apply voice / text reply", width="stretch"):
                if not api_key:
                    st.error("Add GEMINI_API_KEY to parse spoken/text replies.")
                elif reply_mic is None and not reply_text.strip():
                    st.warning("Speak or type a correction/confirmation first.")
                else:
                    with st.spinner("Processing reply with Gemini..."):
                        audio_bytes = reply_mic.read() if reply_mic is not None else None
                        patch = parse_correction_or_approval(
                            st.session_state.draft,
                            st.session_state.validation,
                            text=reply_text.strip() or None,
                            audio_bytes=audio_bytes,
                            api_key=api_key,
                        )
                    updates = patch.model_dump(exclude={"approved", "transcript"}, exclude_none=True)
                    st.session_state.last_transcript = patch.transcript or reply_text.strip() or "[No speech detected]"
                    _log_trace("mic_transcript", f"Heard: {st.session_state.last_transcript}")
                    _apply_updates(updates, patch.approved, api_key, edu_mode)
                    if st.session_state.approved:
                        _execute_tally_push(company_name, tally_url, edu_mode)
                    st.rerun()

            can_approve = bool(st.session_state.validation and st.session_state.validation.valid)
            if b_col2.button(
                ":material/check_circle: Approve & push to Tally",
                type="primary",
                disabled=not can_approve,
                width="stretch",
            ):
                st.session_state.approved = True
                _log_trace("apply_voice_correction", "Explicit UI confirmation; Gate UNLOCKED (approved=True)")
                _execute_tally_push(company_name, tally_url, edu_mode)
                st.rerun()

    # ADK Execution Waterfall
    with st.container(border=True):
        st.subheader("4. ADK agent-to-tool execution trace")
        if not st.session_state.trace_log:
            st.caption("No steps executed yet.")
        else:
            st.dataframe(pd.DataFrame(st.session_state.trace_log), width="stretch", hide_index=True)

# Step 5: Outputs (XML Preview, Tally Response, Excel Audit Log)
if st.session_state.push_result is not None:
    pr = st.session_state.push_result
    st.divider()
    with st.container(border=True):
        st.subheader("5. Verified TallyPrime XML & Excel audit log")
        st.success(f"Status: {pr['status']} · RemoteID: `{pr['remote_id']}` · Date: `{pr['normalized_date']}`")

        dl1, dl2 = st.columns(2)
        dl1.download_button(
            ":material/download: Download voucher.xml",
            data=pr["xml"].encode("utf-8"),
            file_name="voucher.xml",
            mime="application/xml",
            width="stretch",
        )
        audit_path = Path(pr["audit_path"])
        if audit_path.exists():
            dl2.download_button(
                ":material/table_view: Download audit_log.xlsx",
                data=audit_path.read_bytes(),
                file_name="audit_log.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch",
            )

        out_tab1, out_tab2 = st.tabs(["TallyPrime XML Preview", "audit_log.xlsx"])
        with out_tab1:
            st.code(pr["xml"], language="xml")
        with out_tab2:
            if audit_path.exists():
                st.dataframe(pd.read_excel(audit_path), width="stretch", hide_index=True)
