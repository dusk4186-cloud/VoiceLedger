"""
Gemini Live Voice Loop helper:
Connects to Gemini Live API (client.aio.live.connect) to speak concise
1-2 sentence voucher read-backs and ask about flagged fields, returning
playable WAV audio + transcript (with clean text fallback if audio model
is unavailable on the caller's key tier).
"""

from __future__ import annotations

import asyncio
import io
import os
import wave
from dataclasses import dataclass
from typing import Optional

from google import genai
from google.genai import types

from tally_engine import ValidationResult, VoucherDraft


LIVE_MODEL_CANDIDATES = (
    "gemini-2.5-flash-native-audio-preview-12-2025",
    "gemini-2.0-flash-live-001",
)


@dataclass
class LiveVoiceResult:
    summary_text: str
    wav_bytes: Optional[bytes]
    used_live_api: bool
    model_used: str
    error_note: Optional[str] = None


def build_review_prompt(voucher: VoucherDraft, validation: ValidationResult) -> str:
    qty_s = f"{voucher.qty:g}" if voucher.qty is not None else "missing quantity"
    rate_s = f"{voucher.rate:g}" if voucher.rate is not None else "missing rate"
    amt_s = f"{voucher.amount:,.2f}" if voucher.amount is not None else "missing total"

    if validation.alerts:
        first_alert = validation.alerts[0]
        return (
            f"Draft {voucher.voucher_type} voucher for {voucher.party_name or 'unknown party'}: "
            f"{qty_s} {voucher.unit} of {voucher.item_name or 'unknown item'} at rate {rate_s}, total {amt_s}. "
            f"Flagged issue: {first_alert}. Please provide the corrected value."
        )
    return (
        f"Ready to post {voucher.voucher_type} voucher {voucher.invoice_no or ''} for "
        f"{voucher.party_name}: {qty_s} {voucher.unit} of {voucher.item_name} at {rate_s}, "
        f"totaling {amt_s} rupees on {validation.normalized_date}. Say Yes or Approve to push to Tally."
    )


def _pcm_to_wav(pcm_bytes: bytes, sample_rate: int = 24000) -> bytes:
    buf = io.BytesIO()
    with wave.open(buf, "wb") as wf:
        wf.setnchannels(1)
        wf.setsampwidth(2)  # 16-bit PCM
        wf.setframerate(sample_rate)
        wf.writeframes(pcm_bytes)
    return buf.getvalue()


async def _run_live_readback_async(
    prompt_text: str,
    api_key: str,
    user_audio_pcm: Optional[bytes] = None,
) -> LiveVoiceResult:
    client = genai.Client(api_key=api_key)
    last_err: Optional[str] = None

    for model_id in LIVE_MODEL_CANDIDATES:
        try:
            config = types.LiveConnectConfig(
                response_modalities=[types.Modality.AUDIO],
                output_audio_transcription=types.AudioTranscriptionConfig(),
                system_instruction=(
                    "You are VoiceLedger, a concise Tally accounting voice assistant. "
                    "Speak only 1-2 short, clear sentences reading back the voucher summary "
                    "and asking for any flagged missing/mismatched field, or asking for 'Yes' to approve."
                ),
            )
            async with client.aio.live.connect(model=model_id, config=config) as session:
                if user_audio_pcm:
                    await session.send_realtime_input(
                        audio=types.Blob(data=user_audio_pcm, mime_type="audio/pcm;rate=16000")
                    )
                await session.send_client_content(
                    turns=types.Content(
                        role="user",
                        parts=[types.Part(text=f"Read this aloud concisely (1-2 sentences): {prompt_text}")],
                    ),
                    turn_complete=True,
                )

                pcm_chunks: list[bytes] = []
                transcript_parts: list[str] = []
                async for msg in session.receive():
                    sc = msg.server_content
                    if sc is None:
                        continue
                    if sc.output_transcription and sc.output_transcription.text:
                        transcript_parts.append(sc.output_transcription.text)
                    if sc.model_turn and sc.model_turn.parts:
                        for part in sc.model_turn.parts:
                            if part.inline_data and part.inline_data.data:
                                pcm_chunks.append(part.inline_data.data)
                    if sc.turn_complete:
                        break

                if pcm_chunks:
                    wav = _pcm_to_wav(b"".join(pcm_chunks), sample_rate=24000)
                    spoken_text = "".join(transcript_parts).strip() or prompt_text
                    return LiveVoiceResult(
                        summary_text=spoken_text,
                        wav_bytes=wav,
                        used_live_api=True,
                        model_used=model_id,
                    )
        except Exception as exc:
            last_err = f"{model_id}: {exc}"
            continue

    return LiveVoiceResult(
        summary_text=prompt_text,
        wav_bytes=None,
        used_live_api=False,
        model_used="text-fallback",
        error_note=last_err,
    )


def generate_live_voice_readback(
    voucher: VoucherDraft,
    validation: ValidationResult,
    *,
    api_key: Optional[str] = None,
) -> LiveVoiceResult:
    """Synchronous wrapper for Streamlit to generate Gemini Live spoken read-back audio."""
    prompt_text = build_review_prompt(voucher, validation)
    key = api_key or os.getenv("GEMINI_API_KEY") or os.getenv("GOOGLE_API_KEY")
    if not key:
        return LiveVoiceResult(
            summary_text=prompt_text,
            wav_bytes=None,
            used_live_api=False,
            model_used="no-api-key",
            error_note="No GEMINI_API_KEY set; showing deterministic read-back text.",
        )

    try:
        return asyncio.run(_run_live_readback_async(prompt_text, key))
    except RuntimeError:
        # Fallback if an event loop is already running in the current thread
        loop = asyncio.new_event_loop()
        try:
            return loop.run_until_complete(_run_live_readback_async(prompt_text, key))
        finally:
            loop.close()
